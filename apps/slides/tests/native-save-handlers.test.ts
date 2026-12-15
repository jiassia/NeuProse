import { existsSync, mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { atomicWriteVia } from '@neuprose/electron-utils/atomic-write'
import { createHash, randomUUID } from 'node:crypto'
import { join, resolve } from 'node:path'
import ts from 'typescript'
import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  addElement,
  createBlankPptx,
  openPptx,
  savePptx,
  savePptxToFile,
  type OpenedPptx,
  type TextElement,
} from '@neuprose/pptx-engine'
import {
  prepareNativeSaveIdentity,
  registerNativeSaveIdentity,
  reserveNativeDocumentSave,
} from '../../../packages/electron-utils/src/agent-native-save-main'
import {
  assertSlidesNativeIdentityCurrent,
  beginSlidesIdentityTransition,
} from '../src/main/agent-workspace'
import { captureSlidesSaveSnapshot } from '../src/main/agent-save-snapshot'
import { recordSlidesNativeDiskBaseline, slidesDiskGuard, slidesFileDigest, slidesCommittedNeedsReopen } from '../src/main/native-save-baseline'
import { editorAttachedIds, sessions, viewerWcIds, type Session } from '../src/main/session-state'

vi.mock('electron', () => ({
  BrowserWindow: { getFocusedWindow: () => null },
  ipcMain: { on: vi.fn() },
  webContents: { fromId: () => undefined },
}))
vi.mock('../src/main/fonts', () => ({
  createSystemFontMetrics: () => ({}),
  resetFontRegistry: vi.fn(),
}))
vi.mock('../src/main/slides-main', () => ({ applySessionTxn: vi.fn() }))

type NativeResult = { ok: boolean; error?: string; path?: string; stillDirty?: boolean }
type NativeEvent = {
  sender: { id: number; mainFrame: object; isDestroyed(): boolean }
  senderFrame: object
}
const cleanup: Array<() => void> = []
afterEach(() => {
  for (const release of cleanup.splice(0).reverse()) release()
  sessions.clear()
  viewerWcIds.clear()
})

function handler(
  dependencies: Record<string, unknown>,
  channel = 'slides:save',
): (event: NativeEvent, defaultName?: string) => Promise<NativeResult> {
  const source = readFileSync(resolve(import.meta.dirname, '../src/main/slides-main.ts'), 'utf8')
  const tree = ts.createSourceFile('slides-main.ts', source, ts.ScriptTarget.ES2022, true)
  let callback: ts.Expression | undefined
  const visit = (node: ts.Node) => {
    if (
      ts.isCallExpression(node) &&
      ts.isPropertyAccessExpression(node.expression) &&
      node.expression.expression.getText(tree) === 'ipcMain' &&
      node.expression.name.text === 'handle' &&
      ts.isStringLiteral(node.arguments[0]!) &&
      node.arguments[0]!.text === channel
    )
      callback = node.arguments[1]
    ts.forEachChild(node, visit)
  }
  visit(tree)
  if (!callback) throw new Error('The native slides:save callback was not found')
  const compiled = ts.transpileModule(`const nativeSave = ${callback.getText(tree)};`, {
    compilerOptions: { target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.CommonJS },
  }).outputText
  return new Function(...Object.keys(dependencies), `${compiled}\nreturn nativeSave;`)(
    ...Object.values(dependencies),
  ) as (event: NativeEvent, defaultName?: string) => Promise<NativeResult>
}
function deferred() {
  let resolve!: () => void
  const promise = new Promise<void>((done) => {
    resolve = done
  })
  return { promise, resolve }
}
let nextId = 700
async function fixture(
  options: {
    firstSave?: boolean
    copy?: boolean
    prepare?: () => Promise<void>
    write?: () => Promise<void>
    recent?: () => Promise<void>
    commit?: () => void
  } = {},
) {
  const opened = await openPptx(await createBlankPptx())
  const element = addElement(opened.deck.slides[0]!, {
    kind: 'textbox',
    offset: { x: 0, y: 0, cx: 1000000, cy: 500000 },
    paragraphs: [{ runs: [{ text: 'Saved R' }] }],
  }) as TextElement
  const dir = mkdtempSync(join(tmpdir(),'slides-native-contract-'))
  cleanup.push(()=>rmSync(dir,{recursive:true,force:true}))
  const sourcePath = join(dir,'synthetic.pptx')
  const target = options.copy ? join(dir,'copy.pptx') : sourcePath
  const session: Session = {
    path: options.firstSave ? '' : sourcePath,
    opened,
    fitWidthPx: 1280,
    undoStack: [],
    redoStack: [],
    metaDirty: true,
  }
  const original = await savePptx(opened)
  if (!options.firstSave) {
    await writeFile(sourcePath,original)
    recordSlidesNativeDiskBaseline(session,sourcePath,original)
  }
  const frame = {},
    state = { destroyed: false }
  const event: NativeEvent = {
    sender: { id: ++nextId, mainFrame: frame, isDestroyed: () => state.destroyed },
    senderFrame: frame,
  }
  sessions.set(event.sender.id, session)
  const events: string[] = []
  const started = deferred()
  let written: Uint8Array | undefined
  cleanup.push(
    registerNativeSaveIdentity(async (wc, path) => {
      expect(wc).toBe(event.sender)
      expect(path).toBe(target)
    if (options.firstSave) expect(session.path).toBe('')
      events.push('identity-prepare')
      started.resolve()
      await options.prepare?.()
      return () => {
        events.push('identity-commit')
        options.commit?.()
      }
    }),
  )
  const source = readFileSync(resolve(import.meta.dirname,'../src/main/slides-main.ts'),'utf8')
  const tree = ts.createSourceFile('slides-main.ts',source,ts.ScriptTarget.ES2022,true)
  const nativeWriter = tree.statements.find((n):n is ts.FunctionDeclaration=>
    ts.isFunctionDeclaration(n)&&n.name?.text==='writeDeckFile')!
  const js=ts.transpileModule('('+nativeWriter.getText(tree)+')',{compilerOptions:{target:ts.ScriptTarget.ES2022}}).outputText
  const writeNative=new Function('atomicWriteVia','savePptxToFile','slidesFileDigest','return '+js)(
    atomicWriteVia,async (snapshot:OpenedPptx,stage:string)=>{
      expect(stage).not.toBe(target)
      await options.write?.()
      await savePptxToFile(snapshot,stage)
      written=await readFile(stage)
    },slidesFileDigest)
  const save = handler({
    sessions,
    editorAttachedIds,
    assertSlidesNativeIdentityCurrent,
    slidesDiskGuard,
    slidesCommittedNeedsReopen,
    prepareNativeSaveIdentity,
    reserveNativeDocumentSave(path: string, owner: string) {
      const release = reserveNativeDocumentSave(path, owner)
      events.push('reserve')
      return () => {
        events.push('release')
        release()
      }
    },
    captureSlidesSaveSnapshot(current: Session) {
      const snapshot = captureSlidesSaveSnapshot(current)
      events.push('snapshot')
      return {
        opened: snapshot.opened,
        finish() {
          events.push('finish')
          return snapshot.finish()
        },
      }
    },
    async writeDeckFile(snapshot: OpenedPptx, path: string, guard: () => Promise<void>, exclusive = false) {
      expect(path).toBe(target)
      events.push('write')
      const digest = await writeNative(snapshot,path,guard,exclusive)
      events.push('write-complete')
      return digest
    },
    recordSlidesNativeDiskBaseline(current: Session, path: string, digest: string) {
      recordSlidesNativeDiskBaseline(current, path, digest)
      events.push('baseline')
    },
    async pushRecent(path: string) {
      expect(path).toBe(target)
      events.push('recent')
      await options.recent?.()
    },
    slidesOpenedHook() {
      events.push('opened')
    },
    buildAllRenderSlides() {
      events.push('render')
      return []
    },
    autosaveBackoff: new Map(),
    rm: async () => {},
    autosavePathFor: (path: string) => `${path}.recovery`,
    dropUntitledRecovery: () => events.push('recovery-cleanup'),
    getDraftsDir: () => dir,
    dialogParent: () => null,
    dialog: {},
    saveAsSuggestion: () => target,
    showSaveDialogWithMemory: async () => ({canceled:false,filePath:target}),
    prepareSlidesCopyIdentity: async () => undefined,
    syncAttachedPaths: () => {},
    existsSync,
    mkdirSync: vi.fn(),
    pickDraftPath: () => target,
    tm: () => 'Untitled',
    resolve,
    randomUUID,
  }, options.copy ? 'slides:save-as' : undefined)
  return {
    save: () => save(event,'Copy'),
    sourcePath,
    session,
    event,
    state,
    element,
    target,
    events,
    started,
    written: () => written,
  }
}

describe('Slides native GUI save identity', () => {
  it('commits same-path identity immediately after the successful native write and before dirty cleanup', async () => {
    const state = await fixture()
    const result = await state.save()
    expect(result).toMatchObject({ ok: true, path: state.target, stillDirty: false })
    expect(await readFile(state.target)).toEqual(Buffer.from(state.written()!))
    expect(state.events.indexOf('baseline')).toBe(state.events.indexOf('write-complete') + 1)
    expect(state.events.indexOf('identity-commit')).toBe(state.events.indexOf('baseline') + 1)
    expect(state.session.nativeDiskBaseline).toEqual({
      path: resolve(state.target),
      sha256: createHash('sha256').update(state.written()!).digest('hex'),
    })
    expect(state.events.indexOf('finish')).toBeGreaterThan(state.events.indexOf('identity-commit'))
    expect(state.events.filter((event) => event === 'identity-commit')).toHaveLength(1)
    expect(state.events).not.toContain('opened')
    expect(state.events.at(-1)).toBe('release')
    expect(state.session.metaDirty).toBe(false)
  })

  it('uses the trusted first-save path and delays the existing opened hook until write and identity commit succeed', async () => {
    const state = await fixture({ firstSave: true })
    expect(await state.save()).toMatchObject({ ok: true, path: state.target })
    expect(state.events.indexOf('opened')).toBeGreaterThan(state.events.indexOf('identity-commit'))
    expect(state.events.indexOf('recent')).toBeGreaterThan(state.events.indexOf('write-complete'))
  })

  it.each([
    'session-close',
    'path-change',
    'main-frame-change',
    'identity-transition',
    'editor-revoked',
    'view-destroyed',
  ] as const)(
    'does not write after %s during asynchronous identity preparation',
    async (change) => {
      const pause = deferred()
      const state = await fixture({ prepare: () => pause.promise })
      const saving = state.save()
      await state.started.promise
      if (change === 'session-close') sessions.delete(state.event.sender.id)
      if (change === 'path-change') state.session.path = resolve('.task/a-different-copy.pptx')
      if (change === 'main-frame-change') state.event.sender.mainFrame = {}
      if (change === 'identity-transition')
        cleanup.push(beginSlidesIdentityTransition(state.session).release)
      if (change === 'editor-revoked') viewerWcIds.add(state.event.sender.id)
      if (change === 'view-destroyed') state.state.destroyed = true
      pause.resolve()
      expect(await saving).toMatchObject({ ok: false })
      expect(state.events).not.toContain('write')
      expect(state.events).not.toContain('identity-commit')
      expect(state.events).not.toContain('finish')
      expect(state.events.at(-1)).toBe('release')
    },
  )

  it('keeps newer native R+1 dirty while writing the R captured before identity preparation', async () => {
    const pause = deferred()
    const state = await fixture({ prepare: () => pause.promise })
    const saving = state.save()
    await state.started.promise
    state.element.text!.paragraphs[0]!.runs[0]!.text = 'Live R+1'
    state.element.dirty = true
    state.session.agentRevision = (state.session.agentRevision ?? 0) + 1
    pause.resolve()
    expect(await saving).toMatchObject({ ok: true, stillDirty: true })
    expect(state.session.metaDirty).toBe(true)
    const reopened = await openPptx(state.written()!)
    expect(
      reopened.deck.slides[0]!.elements.some((element) =>
        (element as TextElement).text?.paragraphs.some((paragraph) =>
          paragraph.runs.some((run) => run.text === 'Saved R'),
        ),
      ),
    ).toBe(true)
    expect(state.element.text!.paragraphs[0]!.runs[0]!.text).toBe('Live R+1')
  })

  it('does not commit identity or clean dirty state when native writing fails', async () => {
    const state = await fixture({
      firstSave: true,
      write: async () => {
        throw new Error('Disk write failed')
      },
    })
    expect(await state.save()).toMatchObject({
      ok: false,
      error: expect.stringContaining('Disk write failed'),
    })
    expect(state.events).not.toContain('identity-commit')
    expect(state.events).not.toContain('finish')
    expect(state.events).not.toContain('opened')
    expect(state.session.metaDirty).toBe(true)
    expect(state.session.path).toBe('')
  })

  it('does not write when identity preparation fails and releases the same-path save reservation', async () => {
    const state = await fixture({
      prepare: async () => {
        throw new Error('Identity preparation failed')
      },
    })
    expect(await state.save()).toMatchObject({ ok: false })
    expect(state.events).not.toContain('write')
    const release = reserveNativeDocumentSave(state.target, 'reservation-probe')
    release()
  })

  it('keeps successful native output dirty and returns no success ACK if identity commit fails', async () => {
    const state = await fixture({
      commit: () => {
        throw new Error('Identity commit failed')
      },
    })
    expect(await state.save()).toMatchObject({
      ok: false,
      error: expect.stringContaining('Identity commit failed'),
    })
    expect(state.events).toContain('write-complete')
    expect(state.events).not.toContain('finish')
    expect(state.session.metaDirty).toBe(true)
    expect(await readFile(state.target)).toEqual(Buffer.from(state.written()!))
    expect(await state.save()).toMatchObject({ok:false,error:expect.stringContaining('SAVE_COMMITTED_REOPEN')})
    expect(state.events.filter(event=>event==='write-complete')).toHaveLength(1)
  })

  it('leaves the external replacement and pending edits intact when disk changes after serialization starts',async()=>{
    let target:string
    const state=await fixture({write:async()=>{await writeFile(target,'external')}})
    target=state.target
    expect(await state.save()).toMatchObject({ok:false,error:expect.stringContaining('SAVE_CONFLICT')})
    expect(await readFile(target,'utf8')).toBe('external')
    expect(state.events).not.toContain('identity-commit')
    expect(state.session.metaDirty).toBe(true)
  })

  it('does not publish after the source editor closes while a complete stage is being written',async()=>{
    const pause=deferred(), serializing=deferred()
    const state=await fixture({write:async()=>{serializing.resolve();await pause.promise}})
    const old=await readFile(state.target)
    const saving=state.save()
    await serializing.promise
    sessions.delete(state.event.sender.id)
    pause.resolve()
    expect(await saving).toMatchObject({ok:false,error:expect.stringContaining('HOST_EPOCH_STALE')})
    expect(await readFile(state.target)).toEqual(old)
    expect(state.events).not.toContain('identity-commit')
  })
})


it('Save As leaves an externally replaced source alone and writes a separate valid presentation', async()=>{
  const f=await fixture({copy:true})
  await writeFile(f.sourcePath,'external source')
  expect(await f.save()).toMatchObject({ok:true,path:f.target})
  expect(await readFile(f.sourcePath,'utf8')).toBe('external source')
  expect((await openPptx(await readFile(f.target))).deck.slides).toHaveLength(1)
})
it('Save As preserves a changed copy destination instead of overwriting it',async()=>{
  let target:string
  const f=await fixture({copy:true,write:async()=>{await writeFile(target,'later external version')}})
  target=f.target
  await writeFile(target,'previous target')
  expect(await f.save()).toMatchObject({ok:false,error:expect.stringContaining('SAVE_CONFLICT')})
  expect(await readFile(target,'utf8')).toBe('later external version')
  expect(f.session.path).toBe(f.sourcePath)
})

it('can recover newer in-memory text via a distinct GUI Save As after a commit acknowledgement failed',async()=>{
  const f=await fixture({copy:true})
  slidesCommittedNeedsReopen(f.session,f.sourcePath,Error('rebind failed after commit'))
  const bytes=await readFile(f.sourcePath)
  f.element.text!.paragraphs[0]!.runs[0]!.text='Late rescue edit'
  f.element.dirty=true
  expect(await f.save()).toMatchObject({ok:true,path:f.target})
  expect((await openPptx(await readFile(f.target))).deck.slides[0]?.elements.some(e=>
    (e as TextElement).text?.paragraphs.some(p=>p.runs.some(r=>r.text==='Late rescue edit')),
  )).toBe(true)
  expect(await readFile(f.sourcePath)).toEqual(bytes)
  expect(f.session.nativeSaveNeedsReopen).toBeUndefined()
})
