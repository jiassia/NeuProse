// @vitest-environment node
import {
  mkdirSync,
  mkdtempSync,
  readFileSync,
  renameSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import type { WebContents } from 'electron'
import { ConversationIndex } from '@neuprose/project-store'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'

type Handler = (...args: any[]) => any
const state = vi.hoisted(() => ({
  root: '',
  handlers: new Map<string, Handler>(),
  destroyed: false,
  sender: undefined as WebContents | undefined,
}))
vi.mock('electron', () => ({
  app: {
    isPackaged: true,
    whenReady: () => new Promise<void>(() => {}),
    getPath: (name: string) => join(state.root, name),
    getAppPath: () => state.root,
    getVersion: () => '0.1',
    getName: () => 'Neuprose',
    on: vi.fn(),
  },
  BrowserWindow: class {
    static getFocusedWindow() {
      return null
    }
    static fromWebContents() {
      return null
    }
    static getAllWindows() {
      return []
    }
  },
  WebContentsView: class {},
  Menu: { buildFromTemplate: () => ({}), setApplicationMenu: vi.fn() },
  dialog: { showMessageBox: vi.fn(async () => ({ response: 0 })) },
  ipcMain: {
    handle: (name: string, handler: Handler) => state.handlers.set(name, handler),
    on: (name: string, handler: Handler) => state.handlers.set(name, handler),
    removeHandler: vi.fn(),
  },
  shell: {},
  clipboard: {},
  nativeImage: {},
  net: {},
  session: {},
  webContents: { fromId: (id: number) => state.sender?.id === id ? state.sender : undefined },
  protocol: { registerSchemesAsPrivileged: vi.fn() },
}))

let main: typeof import('../src/main/docs-main')
let identity: typeof import('../../../packages/electron-utils/src/agent-native-save-main')
let passwords: typeof import('../src/main/docx-encryption')
let unregisterIdentity: (() => void) | undefined
beforeEach(async () => {
  vi.resetModules()
  state.root = mkdtempSync(join(tmpdir(), 'docs-same-path-identity-'))
  for (const dir of ['userData', 'documents', 'temp']) mkdirSync(join(state.root, dir))
  state.destroyed = false
  state.handlers.clear()
  ;[main, identity, passwords] = await Promise.all([
    import('../src/main/docs-main'),
    import('../../../packages/electron-utils/src/agent-native-save-main'),
    import('../src/main/docx-encryption'),
  ])
  main.registerDocsIpc()
}, 30_000)
afterEach(() => {
  unregisterIdentity?.()
  unregisterIdentity = undefined
  rmSync(state.root, { recursive: true, force: true })
})

const fileIdentity = (path: string) => {
  const info = statSync(path, { bigint: true })
  return [info.dev, info.ino, info.birthtimeNs].map(String)
}
function deferred() {
  let resolve!: () => void
  const promise = new Promise<void>((done) => {
    resolve = done
  })
  return { promise, resolve }
}
async function openAndAccept(event: { sender: WebContents; senderFrame: unknown }, path: string) {
  const opened = await state.handlers.get('docs:open-path')!(event, path)
  expect(opened).toMatchObject({ path })
  expect(await state.handlers.get('docs:confirm-document-replace')!(event, opened.dataUrl)).toBe(true)
  const ack = { ...event, returnValue: false }
  state.handlers.get('docs:finish-open')!(ack, opened.dataUrl, true)
  expect(ack.returnValue).toBe(true)
}
async function fixture() {
  const path = join(state.root, 'current.docx')
  const original = await buildDocx({
    bodyXml: '<w:p><w:r><w:t>Original GUI document</w:t></w:r></w:p>',
  })
  const saved = await buildDocx({ bodyXml: '<w:p><w:r><w:t>Saved GUI document</w:t></w:r></w:p>' })
  writeFileSync(path, original)
  const sender = {
    id: 91,
    mainFrame: { processId: 101, routingId: 201 },
    send: (channel: string) => {
      if (channel === 'docs:close-check') state.handlers.get('docs:close-check-result')!({ sender }, { dirty: false, autoSave: false })
    },
    isDestroyed: () => state.destroyed,
    getOwnerBrowserWindow: () => null,
  } as unknown as WebContents
  state.sender = sender
  const event = { sender, senderFrame: sender.mainFrame }
  await openAndAccept(event, path)
  const indexDirectory = join(state.root, 'metadata')
  const index = new ConversationIndex(indexDirectory)
  const document = index.openDocument({
    accountScope: 'local',
    kind: 'docs',
    title: 'Current',
    location: path,
    creationKey: 'initial-open',
  })
  const chat = index.createConversation({
    accountScope: 'local',
    documentId: document.documentId,
    title: 'GUI save chat',
    creationKey: 'initial-chat',
  })
  const scope = {
    accountScope: 'local',
    documentId: document.documentId,
    workspaceId: document.workspaceId,
    conversationId: chat.conversationId,
  }
  const order: string[] = []
  const originalIdentity = fileIdentity(path)
  const commit = vi.fn(() => {
    order.push('identity-commit')
    expect(readFileSync(path)).toEqual(Buffer.from(saved))
    expect(fileIdentity(path)).not.toEqual(originalIdentity)
    index.bindLocation({ accountScope: 'local', documentId: document.documentId, location: path })
  })
  let hold: Promise<void> | undefined
  const entered = deferred()
  const prepare = vi.fn(async (wc: WebContents, savedPath: string) => {
    order.push('identity-prepare')
    expect(wc).toBe(sender)
    expect(savedPath).toBe(path)
    expect(readFileSync(path)).toEqual(Buffer.from(original))
    entered.resolve()
    await hold
    return commit
  })
  unregisterIdentity = identity.registerNativeSaveIdentity(prepare)
  return {
    path,
    original,
    saved,
    sender,
    event,
    document,
    chat,
    scope,
    indexDirectory,
    order,
    commit,
    prepare,
    entered: entered.promise,
    hold(promise: Promise<void>) {
      hold = promise
    },
    async save() {
      const result = await state.handlers.get('docs:save')!(
        event,
        path,
        saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength),
      )
      order.push('save-reply')
      return result
    },
  }
}

it('records the old document identity after the real same-path GUI atomic write and before its success reply', async () => {
  const f = await fixture()
  expect(await f.save()).toMatchObject({ ok: true })
  expect(f.order).toEqual(['identity-prepare', 'identity-commit', 'save-reply'])
  expect(f.commit).toHaveBeenCalledTimes(1)
  const restarted = new ConversationIndex(f.indexDirectory)
  const reopened = restarted.openDocument({
    accountScope: 'local',
    kind: 'docs',
    title: 'Current',
    location: f.path,
    creationKey: 'restart-new-open',
  })
  expect(reopened.documentId).toBe(f.document.documentId)
  expect(reopened.workspaceId).toBe(f.document.workspaceId)
  expect(restarted.getConversation(f.scope)).toEqual(f.chat)
})

it.each(['teardown', 'destroyed', 'frame', 'reopened', 'external', 'password'] as const)(
  'rejects the old save without writing or committing identity when %s changes during identity preparation',
  async (change) => {
    const f = await fixture()
    const hold = deferred()
    f.hold(hold.promise)
    const pending = f.save()
    await Promise.race([f.entered, pending.then(result => { throw new Error('Save returned before preparing identity: ' + JSON.stringify(result)) })])
    let expectedDisk = Buffer.from(f.original)
    try {
      if (change === 'teardown') main.teardownDocsRenderer(f.sender)
      if (change === 'destroyed') state.destroyed = true
      if (change === 'frame')
        (f.sender as unknown as { mainFrame: object }).mainFrame = {
          processId: 102,
          routingId: 202,
        }
      if (change === 'reopened') {
        const other = join(state.root, 'other.docx')
        writeFileSync(other, f.original)
        await openAndAccept(f.event, other)
        expect(main.docsFilePath(f.sender.id)).toBe(other)
      }
      if (change === 'external') {
        const external = join(state.root, 'external.docx')
        expectedDisk = Buffer.from(
          await buildDocx({ bodyXml: '<w:p><w:r><w:t>External writer</w:t></w:r></w:p>' }),
        )
        writeFileSync(external, expectedDisk)
        renameSync(external, f.path)
      }
      if (change === 'password') {
        expect(
          state.handlers.get('docs:set-password')!(f.event, f.path, 'new-local-intent'),
        ).toEqual({ ok: true })
      }
    } finally {
      hold.resolve()
    }
    const result = await pending
    expect(result).toMatchObject({ ok: false })
    expect(result.error).toContain(
      change === 'external'
        ? 'EXTERNAL_MODIFICATION'
        : change === 'password'
          ? 'SAVE_CONFLICT'
          : 'WRITE_EPOCH_REVOKED',
    )
    expect(f.commit).not.toHaveBeenCalled()
    expect(readFileSync(f.path)).toEqual(expectedDisk)
    if (change === 'password')
      expect(passwords.snapshotDocPassword(f.sender.id, f.path).password).toBe('new-local-intent')
  },
)

it('returns failure after an identity commit error instead of acknowledging the written snapshot as clean', async () => {
  const f = await fixture()
  f.commit.mockImplementationOnce(() => {
    throw new Error('IDENTITY_INDEX_UNAVAILABLE')
  })
  expect(await f.save()).toMatchObject({
    ok: false,
    error: expect.stringContaining('IDENTITY_INDEX_UNAVAILABLE'),
  })
  expect(readFileSync(f.path)).toEqual(Buffer.from(f.saved))
  expect(f.commit).toHaveBeenCalledTimes(1)
})
