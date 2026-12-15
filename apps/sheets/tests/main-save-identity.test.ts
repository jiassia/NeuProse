import { afterEach, describe, expect, it, vi } from 'vitest'
import { createHash } from 'node:crypto'
import {
  createReadStream,
  existsSync,
  mkdtempSync,
  readFileSync,
  renameSync,
  rmSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, isAbsolute, join } from 'node:path'
import ts from 'typescript'
import JSZip from 'jszip'
import { z } from 'zod'
import { ConversationIndex } from '@neuprose/project-store'
import { atomicWriteFile, atomicWriteVia } from '../../../packages/electron-utils/src/atomic-write'
import {
  decryptOoxml,
  encryptOoxml,
  isEncryptedOoxml,
} from '../../../packages/electron-utils/src/ooxml-encryption'
import {
  prepareNativeSaveIdentity,
  registerNativeSaveIdentity,
  reserveNativeDocumentSave,
} from '../../../packages/electron-utils/src/agent-native-save-main'
import { workbookSaveRequestSchema } from '../src/shared/desktop-api'
import { sameCsvTarget } from '../src/main/csv-digest'
import { buildEditFixture } from './fixture-builder'

const sourcePath = join(__dirname, '../src/main/sheets-main.ts')
const source = ts.createSourceFile(
  sourcePath,
  readFileSync(sourcePath, 'utf8'),
  ts.ScriptTarget.Latest,
  true,
  ts.ScriptKind.TS,
)
type SaveKind = 'regular' | 'password'
type Handler = (event: any, input: unknown) => Promise<any>

function handler(kind: SaveKind, dependencies: Record<string, unknown>): Handler {
  const channel = `IPC_CHANNELS.${kind === 'regular' ? 'saveWorkbook' : 'updateWorkbookPassword'}`
  const found: ts.ArrowFunction[] = []
  const visit = (node: ts.Node) => {
    if (
      ts.isCallExpression(node) &&
      node.expression.getText(source) === 'ipcMain.handle' &&
      node.arguments[0]?.getText(source) === channel
    ) {
      const callback = node.arguments[1]
      if (callback && ts.isArrowFunction(callback)) found.push(callback)
    }
    ts.forEachChild(node, visit)
  }
  visit(source)
  expect(found).toHaveLength(1)
  const javascript = ts.transpileModule(`(${found[0]!.getText(source)})`, {
    compilerOptions: { target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.CommonJS },
  }).outputText
  return new Function(...Object.keys(dependencies), `return ${javascript}`)(
    ...Object.values(dependencies),
  ) as Handler
}

const digestNode = source.statements.find(
  (node): node is ts.FunctionDeclaration =>
    ts.isFunctionDeclaration(node) && node.name?.text === 'sha256File',
)!
const digestJavascript = ts.transpileModule(`(${digestNode.getText(source)})`, {
  compilerOptions: { target: ts.ScriptTarget.ES2022 },
}).outputText
const sha256File = new Function('createHash', 'createReadStream', `return ${digestJavascript}`)(
  createHash,
  createReadStream,
) as (path: string) => Promise<string>
const sha = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex')
const fileIdentity = (path: string) => {
  const info = statSync(path, { bigint: true })
  return [info.dev, info.ino, info.birthtimeNs].map(String)
}
const disposers: Array<() => void> = []
afterEach(() => {
  for (const dispose of disposers.splice(0).reverse()) dispose()
})

it('uses an existing workbook path during native startup and withholds an unsaved workbook backing path', () => {
  const definition = source.statements.find((node): node is ts.FunctionDeclaration =>
    ts.isFunctionDeclaration(node) && node.name?.text === 'sheetsFilePath')!
  const javascript = ts.transpileModule(`(${definition.getText(source).replace(/^export /, '')})`, {
    compilerOptions: { target: ts.ScriptTarget.ES2022 },
  }).outputText
  const opened = join(tmpdir(), 'existing.xlsx'), draft = join(tmpdir(), 'unsaved-backing.xlsx')
  const sheetsTabs = new Map<number, { currentPath: string | null; sessions: Map<string, { path: string; unsavedNew?: boolean }> }>()
  const unsavedNewWorkbooks = new Set([draft])
  const filePath = new Function('sheetsTabs', 'unsavedNewWorkbooks', `return ${javascript}`)(
    sheetsTabs, unsavedNewWorkbooks,
  ) as (id: number, openingPath?: string) => string | undefined
  expect(filePath(1, opened)).toBe(opened)
  expect(filePath(1, draft)).toBeUndefined()
  sheetsTabs.set(1, { currentPath: null, sessions: new Map([['native-draft', { path: draft, unsavedNew: true }]]) })
  unsavedNewWorkbooks.delete(draft)
  expect(filePath(1, draft)).toBeUndefined()
  sheetsTabs.set(1, { currentPath: opened, sessions: new Map() })
  expect(filePath(1, draft)).toBe(opened)
})

function deferred() {
  let resolve!: () => void
  const promise = new Promise<void>((done) => {
    resolve = done
  })
  return { promise, resolve }
}

async function fixture(kind: SaveKind) {
  const directory = mkdtempSync(join(tmpdir(), 'sheets-main-save-identity-'))
  disposers.push(() => rmSync(directory, { recursive: true, force: true }))
  const path = join(directory, 'current.xlsx')
  const snapshotPath = join(directory, 'immutable-snapshot.xlsx')
  const plain = await buildEditFixture()
  const modified = await JSZip.loadAsync(plain)
  modified.file(
    'xl/sharedStrings.xml',
    (await modified.file('xl/sharedStrings.xml')!.async('string')).replace(
      'Hello',
      'Saved native XLSX',
    ),
  )
  const saved = await modified.generateAsync({ type: 'nodebuffer' })

  const original =
    kind === 'password' ? Buffer.from(encryptOoxml(plain, 'old-fixture-password')) : plain
  writeFileSync(path, original)
  writeFileSync(snapshotPath, plain)
  const originalIdentity = fileIdentity(path)
  const indexDirectory = join(directory, 'metadata')
  const index = new ConversationIndex(indexDirectory)
  const document = index.openDocument({
    accountScope: 'local',
    kind: 'sheets',
    title: 'Current',
    location: path,
    creationKey: 'initial-open',
  })
  const chat = index.createConversation({
    accountScope: 'local',
    documentId: document.documentId,
    title: 'Workbook history',
    creationKey: 'chat',
  })
  const scope = {
    accountScope: 'local',
    documentId: document.documentId,
    workspaceId: document.workspaceId,
    conversationId: chat.conversationId,
  }
  const sessionId = '5d4f6f7a-1c2b-4e3d-9a8f-0b1c2d3e4f5a'
  const session = {
    path,
    snapshotPath,
    sha256: sha(original),
    sheetNames: new Map([['s1', 'Data']]),
    automaticRecoveryDisabled: false,
    ...(kind === 'password' ? { password: 'old-fixture-password' } : {}),
  }
  const sender = { id: 52, mainFrame: {}, isDestroyed: () => destroyed }
  let destroyed = false
  const event = { sender, senderFrame: sender.mainFrame }
  const client = { close: vi.fn(async () => {}) }
  const entry = {
    client,
    sessions: new Map<string, any>([[sessionId, session]]),
    currentPath: path,
  }
  const sheetsTabs = new Map([[sender.id, entry]])
  const order: string[] = []
  const prepareEntered = deferred()
  let hold: Promise<void> | undefined
  const commit = vi.fn(() => {
    order.push('identity-commit')
    expect(fileIdentity(path)).not.toEqual(originalIdentity)
    if (kind === 'regular') expect(readFileSync(path)).toEqual(saved)
    else expect(isEncryptedOoxml(readFileSync(path))).toBe(true)

    expect(entry.sessions.get(sessionId)).toBe(session)
    index.bindLocation({ accountScope: 'local', documentId: document.documentId, location: path })
  })
  const prepare = vi.fn(async (_wc: unknown, receivedPath: string) => {
    expect(_wc).toBe(sender)
    expect(receivedPath).toBe(path)
    if (existsSync(path)) expect(readFileSync(path)).toEqual(original)
    order.push('identity-prepare')
    prepareEntered.resolve()
    await hold
    return commit
  })
  disposers.push(registerNativeSaveIdentity(prepare))
  const writer = vi.fn(
    async (_client: unknown, receivedSession: unknown, _request: unknown, target: string) => {
      expect(receivedSession).toBe(session)
      order.push('native-write')
      await atomicWriteFile(target, saved)
      return { touchedEntries: ['xl/sharedStrings.xml'] }
    },
  )
  const reopened = vi.fn(async (_client: unknown, target: string, sessions: Map<string, any>) => {
    order.push('native-reopen')
    const bytes = readFileSync(target)
    const workbook = await JSZip.loadAsync(bytes)
    expect(await workbook.file('xl/sharedStrings.xml')!.async('string')).toContain(
      'Saved native XLSX',
    )
    const nextId = '11111111-1111-4111-8111-111111111111'
    sessions.set(nextId, { ...session, sha256: sha(bytes) })
    return { sessionId: nextId, path: target }
  })
  let readHold: Promise<void> | undefined
  const snapshotReadEntered = deferred()
  const dependencies = {
    z,
    workbookSaveRequestSchema,
    reserveNativeDocumentSave,
    prepareNativeSaveIdentity,
    sessionFor: () => entry,
    sheetsTabs,
    resolveTransferredEdits: (_entry: unknown, request: unknown) => request,
    sha256File,
    createHash,
    readFileSync,
    existsSync,
    isAbsolute,
    dirname,
    join,
    encryptOoxml,
    atomicWriteFile,
    async readFile(file: string) {
      const bytes = await readFile(file)
      if (file === snapshotPath) {
        snapshotReadEntered.resolve()
        await readHold
      }
      return bytes
    },
    writeFile,
    mkdir,
    tm: (key: string) => key,
    sameCsvTarget,
    async publishWorkbookSnapshot(c: unknown, sess: unknown, req: unknown, target: string, guard?: () => void) {
      await atomicWriteVia(target, async stage => { await writer(c,sess,req,stage) }, guard)
      return { touchedEntries: ['xl/sharedStrings.xml'], sha256: sha(saved) }
    },
    rm: async () => {},
    cleanupSessionResources: vi.fn(async () => {
      order.push('session-cleanup')
    }),
    openWorkbookSession: reopened,
    app: { getPath: () => directory },
    clearWorkbookRecovery: vi.fn(),
    workbookOpenedHook: null,
    saveFileDialog: async () => {
      throw new Error('Unexpected Save As dialog')
    },
    sanitizeAutoRenameBase: () => {
      throw new Error('Unexpected Save As rename')
    },
    canMcpSheetWrite: () => false,
    recoveryDir: () => join(directory, 'recovery'),
    recoveryPathFor: (target: string) => target + '.recovery',
    rememberUnsavedNewRecovery: vi.fn(),
    forgetUnsavedNewRecovery: vi.fn(),
  }
  const execute = handler(kind, dependencies)
  const request = {
    sessionId,
    mode: 'save',
    edits: [{ sheetId: 's1', row: 0, column: 0, writeValue: true, value: 'Saved native XLSX' }],
    ...Object.fromEntries(
      [
        'structuralOps',
        'chartEdits',
        'visualEdits',
        'visualAdditions',
        'tableAdditions',
        'pivotAdditions',
        'sheetOps',
        'sheetOrder',
        'filterStates',
        'hyperlinkEdits',
        'cfStates',
        'dvStates',
        'pageSetupStates',
        'noteStates',
        'formulaValues',
        'pivotCacheRefreshPaths',
        'pivotRefreshUpdates',
        'sheetProtections',
        'sparklineAdditions',
      ].map((name) => [name, []]),
    ),
    definedNamesState: null,
  }
  return {
    directory,
    path,
    plain,
    original,
    session,
    sessionId,
    entry,
    event,
    sender,
    sheetsTabs,
    document,
    chat,
    scope,
    indexDirectory,
    order,
    prepare,
    commit,
    writer,
    reopened,
    entered: prepareEntered.promise,
    snapshotReadEntered: snapshotReadEntered.promise,
    hold(value: Promise<void>) {
      hold = value
    },
    holdSnapshot(value: Promise<void>) {
      readHold = value
    },
    destroy() {
      destroyed = true
    },
    async save() {
      const result = await execute(
        event,
        kind === 'regular' ? request : { sessionId, newPassword: 'new-fixture-password' },
      )
      order.push('success-reply')
      return result
    },
  }
}

describe('Sheets actual main save handler identity publication', () => {
  it.each(['regular', 'password'] as const)(
    'keeps history through the %s same-path write before its session acknowledgement',
    async (kind) => {
      const f = await fixture(kind)
      const result = await f.save()
      expect(f.commit).toHaveBeenCalledTimes(1)
      const beforeReply = f.order.indexOf('success-reply')
      expect(f.order.indexOf('identity-commit')).toBeGreaterThan(
        f.order.indexOf('identity-prepare'),
      )
      expect(f.order.indexOf('identity-commit')).toBeLessThan(beforeReply)
      if (kind === 'regular')
        expect(f.order.indexOf('identity-commit')).toBeLessThan(f.order.indexOf('native-reopen'))
      else {
        expect(result.passwordProtected).toBe(true)
        expect(
          Buffer.from(await decryptOoxml(readFileSync(f.path), 'new-fixture-password')),
        ).toEqual(f.plain)
        expect(f.entry.sessions.get(f.sessionId).password).toBe('new-fixture-password')
      }
      const fresh = new ConversationIndex(f.indexDirectory)
      const document = fresh.openDocument({
        accountScope: 'local',
        kind: 'sheets',
        title: 'Current',
        location: f.path,
        creationKey: 'restart-open',
      })
      expect(document.documentId).toBe(f.document.documentId)
      expect(document.workspaceId).toBe(f.document.workspaceId)
      expect(fresh.getConversation(f.scope)).toEqual(f.chat)
    },
  )

  describe.each(['regular', 'password'] as const)('%s preparation races', (kind) => {
    it.each(['closed', 'session', 'save-as', 'destroyed', 'frame', 'external'] as const)(
      'rejects %s changes before any target write or identity commit',
      async (change) => {
        const f = await fixture(kind)
        const hold = deferred()
        f.hold(hold.promise)
        const outcome = f.save().then(
          (value) => ({ value }),
          (error: unknown) => ({ error }),
        )
        await Promise.race([
          f.entered,
          outcome.then((result) => {
            throw 'error' in result
              ? result.error
              : new Error('Save returned before identity preparation')
          }),
        ])
        let expected = f.original
        try {
          if (change === 'closed') f.sheetsTabs.delete(f.sender.id)
          if (change === 'session') f.entry.sessions.set(f.sessionId, { ...f.session })
          if (change === 'save-as') f.entry.currentPath = join(f.directory, 'saved-as.xlsx')
          if (change === 'destroyed') f.destroy()
          if (change === 'frame') f.sender.mainFrame = {}
          if (change === 'external') {
            const external = join(f.directory, 'external.xlsx')
            expected = await buildEditFixture()

            const zip = await JSZip.loadAsync(expected)
            zip.file('customXml/external.xml', '<external/>')
            expected = await zip.generateAsync({ type: 'nodebuffer' })
            writeFileSync(external, expected)
            renameSync(external, f.path)
          }
        } finally {
          hold.resolve()
        }
        const result = await outcome
        expect(result).toHaveProperty('error')
        expect(String((result as { error: unknown }).error)).toContain(
          change === 'external' ? 'errDiskChanged' : 'DOCUMENT_CLOSED',
        )
        expect(f.writer).not.toHaveBeenCalled()
        expect(f.commit).not.toHaveBeenCalled()
        expect(readFileSync(f.path)).toEqual(expected)
      },
    )
  })

  it('rechecks password session ownership after the real snapshot read before preparing identity', async () => {
    const f = await fixture('password')
    const hold = deferred()
    f.holdSnapshot(hold.promise)
    const outcome = f.save().catch((error: unknown) => error)
    await f.snapshotReadEntered
    f.sheetsTabs.delete(f.sender.id)
    hold.resolve()
    expect(String(await outcome)).toContain('DOCUMENT_CLOSED')
    expect(f.prepare).not.toHaveBeenCalled()
    expect(f.commit).not.toHaveBeenCalled()
    expect(readFileSync(f.path)).toEqual(f.original)
  })

  it('rejects deletion before preparing identity and never recreates the source on Save', async()=>{
    const f = await fixture('regular')
    unlinkSync(f.path)
    await expect(f.save()).rejects.toThrow('errDiskChanged')
    expect(f.prepare).not.toHaveBeenCalled()
    expect(f.writer).not.toHaveBeenCalled()
    expect(existsSync(f.path)).toBe(false)
  })
})
