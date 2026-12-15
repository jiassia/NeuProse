import { EventEmitter } from 'node:events'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { WebContents } from 'electron'
import {
  registerNativeSaveIdentity,
  reserveNativeDocumentSave,
} from '../../../packages/electron-utils/src/agent-native-save-main'
import { ConversationIndex } from '@neuprose/project-store'
import type { AgentNativeSaveCapture } from '../../../packages/electron-utils/src/agent-workspace-save-wire'
import { pdfSourceSha256 } from '../src/main/pdf-native-source'
import {
  PDF_CHANNELS,
  PDF_READ_CHUNK_BYTES,
  type SavePdfRequest,
  type SavePdfResult,
} from '../src/shared/ipc'

type Handler = (event: { sender: FakeContents }, ...args: any[]) => any
const handlers = new Map<string, Handler>()
const contents: FakeContents[] = []
class FakeContents extends EventEmitter {
  id = 2000 + contents.length
  private destroyed = false
  destroy() {
    if (this.destroyed) return
    this.destroyed = true
    this.emit('destroyed')
  }
  setWindowOpenHandler = vi.fn()
  loadURL = vi.fn()
  loadFile = vi.fn()
  isDestroyed = () => this.destroyed
  constructor() {
    super()
    contents.push(this)
  }
}
vi.mock('electron', () => ({
  app: { on: vi.fn(), whenReady: () => new Promise(() => {}) },
  dialog: {},
  shell: {},
  BrowserWindow: class {},
  WebContentsView: class {
    webContents = new FakeContents()
  },
  ipcMain: {
    handle: (channel: string, action: Handler) => handlers.set(channel, action),
    on: (channel: string, action: Handler) => handlers.set(channel, action),
    removeHandler: vi.fn(),
  },
}))
import { createPdfView, preparePdfAgentSave } from '../src/main/pdf-main'

const dirs: string[] = []
let unregisterIdentity: (() => void) | undefined
afterEach(() => {
  unregisterIdentity?.()
  unregisterIdentity = undefined
  for (const wc of contents.splice(0)) wc.destroy()
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true })
})

async function fixture() {
  const dir = mkdtempSync(join(tmpdir(), 'pdf-save-ipc-'))
  dirs.push(dir)
  const path = join(dir, 'opened.pdf'),
    pdf = await PDFDocument.create()
  pdf.addPage([300, 400])
  const bytes = await pdf.save()
  writeFileSync(path, bytes)
  createPdfView(path)
  const wc = contents[contents.length - 1]!
  const call = (channel: string, ...args: unknown[]) =>
    handlers.get(channel)!({ sender: wc }, ...args)
  await call(PDF_CHANNELS.readFileChunk, path, 0, PDF_READ_CHUNK_BYTES, true)
  const request: SavePdfRequest = {
    path,
    sourceSha256: pdfSourceSha256(bytes),
    markups: [],
    drawings: [],
    formValues: [],
    stamps: [],
    metadata: { title: 'GUI saved' },
  }
  return { path, wc, call, request }
}

describe('PDF ordinary same-path native identity', () => {
  it.each([true, false])(
    'keeps document and chat after versioned=%s ordinary save',
    async (versioned) => {
      const f = await fixture()
      const before = readFileSync(f.path)
      const metadata = join(dirname(f.path), 'identity')
      const index = new ConversationIndex(metadata)
      const document = index.openDocument({
        accountScope: 'local',
        kind: 'pdf',
        title: 'PDF',
        location: f.path,
        creationKey: 'opened',
      })
      const conversation = index.createConversation({
        accountScope: 'local',
        documentId: document.documentId,
        title: 'Original PDF history',
        creationKey: 'chat',
      })
      const order: string[] = []
      unregisterIdentity = registerNativeSaveIdentity((contents, path) => {
        expect(contents).toBe(f.wc)
        expect(path).toBe(f.path)
        expect(readFileSync(path)).toEqual(before)
        const captured = new ConversationIndex(metadata).openDocument({
          accountScope: 'local',
          kind: 'pdf',
          title: 'PDF',
          location: path,
          creationKey: 'first-client-bind-before-save',
        })
        expect(captured.documentId).toBe(document.documentId)
        order.push('prepare')
        return () => {
          expect(readFileSync(path)).not.toEqual(before)
          index.bindLocation({
            accountScope: 'local',
            documentId: captured.documentId,
            location: path,
          })
          order.push('commit')
        }
      })
      const saved = (await f.call(PDF_CHANNELS.save, {
        ...f.request,
        sourceSha256: versioned ? f.request.sourceSha256 : undefined,
      })) as SavePdfResult
      expect(saved).toMatchObject({ ok: true, nativeSaveToken: expect.any(String) })
      expect(order).toEqual(['prepare', 'commit'])
      const fresh = new ConversationIndex(metadata)
      const reopened = fresh.openDocument({
        accountScope: 'local',
        kind: 'pdf',
        title: 'PDF',
        location: f.path,
        creationKey: 'restart',
      })
      expect(reopened.documentId).toBe(document.documentId)
      expect(reopened.workspaceId).toBe(document.workspaceId)
      expect(
        fresh.getConversation({
          accountScope: 'local',
          documentId: reopened.documentId,
          conversationId: conversation.conversationId,
        }),
      ).toEqual(conversation)
      expect((await PDFDocument.load(new Uint8Array(readFileSync(f.path)))).getTitle()).toBe(
        'GUI saved',
      )
      if (saved.ok) await f.call(PDF_CHANNELS.releaseNativeSave, saved.nativeSaveToken)
    },
  )

  it.each(['close', 'reload', 'frame', 'external'] as const)(
    'does not write after %s changes while identity preparation waits',
    async (change) => {
      const f = await fixture()
      const before = readFileSync(f.path)
      let enter!: () => void, release!: () => void
      const entered = new Promise<void>((resolve) => {
        enter = resolve
      })
      const held = new Promise<void>((resolve) => {
        release = resolve
      })
      const commit = vi.fn()
      unregisterIdentity = registerNativeSaveIdentity(async () => {
        enter()
        await held
        return commit
      })
      const saving = f.call(PDF_CHANNELS.save, f.request) as Promise<SavePdfResult>
      await entered
      let expected = before
      if (change === 'close') f.wc.destroy()
      if (change === 'reload') f.wc.emit('did-start-loading')
      if (change === 'frame') (f.wc as FakeContents & { mainFrame?: unknown }).mainFrame = {}
      if (change === 'external') {
        const external = await PDFDocument.create()
        external.addPage([200, 300])
        external.setTitle('External bytes remain')
        expected = Buffer.from(await external.save())
        writeFileSync(f.path, expected)
      }
      release()
      expect(await saving).toMatchObject({
        ok: false,
        error: expect.stringMatching(
          change === 'external' ? /EXTERNAL_MODIFICATION/ : /WRITE_EPOCH_REVOKED/,
        ),
      })
      expect(commit).not.toHaveBeenCalled()
      expect(readFileSync(f.path)).toEqual(expected)
      const unlock = reserveNativeDocumentSave(f.path, 'after-rejected-identity-wait')
      unlock()
    },
  )

  it('does not write when identity preparation fails', async () => {
    const f = await fixture(),
      before = readFileSync(f.path)
    unregisterIdentity = registerNativeSaveIdentity(() => {
      throw new Error('IDENTITY_PREPARE_FAILED')
    })
    expect(await f.call(PDF_CHANNELS.save, f.request)).toMatchObject({
      ok: false,
      error: expect.stringContaining('IDENTITY_PREPARE_FAILED'),
    })
    expect(readFileSync(f.path)).toEqual(before)
    const unlock = reserveNativeDocumentSave(f.path, 'after-identity-prepare-failure')
    unlock()
  })

  it('does not acknowledge a clean save when post-write identity commit fails', async () => {
    const f = await fixture()
    unregisterIdentity = registerNativeSaveIdentity(() => () => {
      throw new Error('IDENTITY_COMMIT_FAILED')
    })
    expect(await f.call(PDF_CHANNELS.save, f.request)).toMatchObject({
      ok: false,
      error: expect.stringContaining('IDENTITY_COMMIT_FAILED'),
    })
    expect((await PDFDocument.load(new Uint8Array(readFileSync(f.path)))).getTitle()).toBe(
      'GUI saved',
    )
    const unlock = reserveNativeDocumentSave(f.path, 'after-identity-commit-failure')
    unlock()
  })
})

describe('PDF GUI and agent native save reservations', () => {
  it('reads existing static-form metadata from the exact live source version while a newer native file is on disk', async () => {
    const f = await fixture(),
      record = {
        id: 'native-fill',
        kind: 'text',
        pageIndex: 0,
        rect: [30, 30, 120, 50],
        text: 'new saved value',
      }
    const saved = (await f.call(PDF_CHANNELS.save, {
      ...f.request,
      staticFormFills: [record],
    })) as SavePdfResult
    if (!saved.ok || !saved.nativeSaveToken) throw new Error('Missing GUI save receipt')
    const persisted = pdfSourceSha256(new Uint8Array(readFileSync(f.path)))
    expect(await f.call(PDF_CHANNELS.listStaticFormFills, f.path, f.request.sourceSha256)).toEqual(
      [],
    )
    expect(await f.call(PDF_CHANNELS.listStaticFormFills, f.path, persisted)).toEqual([record])
    await expect(f.call(PDF_CHANNELS.listStaticFormFills, f.path, 'f'.repeat(64))).rejects.toThrow(
      'SOURCE_VERSION_UNAVAILABLE',
    )
    await f.call(PDF_CHANNELS.releaseNativeSave, saved.nativeSaveToken)
  })

  it('does not treat a read-only disk snapshot as adoption of externally modified native bytes', async () => {
    const f = await fixture(),
      changed = await PDFDocument.create()
    changed.addPage([400, 500])
    changed.setTitle('External edit')
    writeFileSync(f.path, await changed.save())
    await f.call(PDF_CHANNELS.readFile, f.path)
    await f.call(PDF_CHANNELS.readFileChunk, f.path, 0, PDF_READ_CHUNK_BYTES)
    const capture: AgentNativeSaveCapture = {
      status: 'captured',
      captureId: 'external-baseline',
      revision: 'native-original',
      nativePayload: f.request,
    }
    await expect(
      preparePdfAgentSave(f.wc as unknown as WebContents, capture, new AbortController().signal),
    ).rejects.toThrow('EXTERNAL_MODIFICATION')
    const release = reserveNativeDocumentSave(f.path, 'after-external-rejection')
    release()
  })
  it('holds the GUI reservation through renderer reload and releases only the owning view token', async () => {
    const f = await fixture(),
      saved = (await f.call(PDF_CHANNELS.save, f.request)) as SavePdfResult
    expect(saved).toMatchObject({ ok: true, nativeSaveToken: expect.any(String) })
    if (!saved.ok || !saved.nativeSaveToken) throw new Error('Missing GUI save token')
    expect(() => reserveNativeDocumentSave(f.path, 'other-gui')).toThrow('SAVE_BUSY')
    const duplicate = (await f.call(PDF_CHANNELS.save, f.request)) as SavePdfResult
    expect(duplicate).toMatchObject({ ok: false, error: expect.stringContaining('SAVE_BUSY') })
    createPdfView(f.path)
    const other = contents[contents.length - 1]!
    handlers.get(PDF_CHANNELS.releaseNativeSave)!({ sender: other }, saved.nativeSaveToken)
    expect(() => reserveNativeDocumentSave(f.path, 'still-locked')).toThrow('SAVE_BUSY')
    await f.call(PDF_CHANNELS.releaseNativeSave, saved.nativeSaveToken)
    const release = reserveNativeDocumentSave(f.path, 'gui-after-release')
    release()

    const capture: AgentNativeSaveCapture = {
      status: 'captured',
      captureId: 'agent-capture',
      revision: 'pdf-live-r',
      nativePayload: f.request,
    }
    const prepared = await preparePdfAgentSave(
      f.wc as unknown as WebContents,
      capture,
      new AbortController().signal,
    )
    expect(() => reserveNativeDocumentSave(f.path, 'gui-during-agent')).toThrow('SAVE_BUSY')
    await prepared.discard?.()
    const after = reserveNativeDocumentSave(f.path, 'gui-after-agent')
    after()
  })

  it('releases GUI locks on a serializer failure and renderer destruction', async () => {
    const f = await fixture()
    const bad = (await f.call(PDF_CHANNELS.save, {
      ...f.request,
      rotations: [{ pageIndex: 0, delta: 45 }],
    })) as SavePdfResult
    expect(bad).toMatchObject({ ok: false })
    const available = reserveNativeDocumentSave(f.path, 'gui-after-error')
    available()
    const saved = (await f.call(PDF_CHANNELS.save, f.request)) as SavePdfResult
    expect(saved.ok).toBe(true)
    expect(() => reserveNativeDocumentSave(f.path, 'still-owned')).toThrow('SAVE_BUSY')
    f.wc.destroy()
    const released = reserveNativeDocumentSave(f.path, 'gui-after-destroy')
    released()
  })
})
