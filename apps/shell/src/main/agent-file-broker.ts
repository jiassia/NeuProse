import { createHash, randomUUID } from 'node:crypto'
import { mkdir, mkdtemp, opendir, open, rm, rmdir, unlink, type FileHandle } from 'node:fs/promises'
import {
  closeSync,
  constants,
  copyFileSync,
  existsSync,
  fsyncSync,
  linkSync,
  lstatSync,
  mkdirSync,
  openSync,
  readFileSync,
  renameSync,
  rmdirSync,
  unlinkSync,
  type BigIntStats,
  writeFileSync,
} from 'node:fs'
import { basename, dirname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import {
  RuntimeError,
  scopeKey,
  type ConversationScope,
  type ResolvedScope,
  type RuntimeToolContext,
  type RuntimeToolDefinition,
} from '../../../../packages/agent-runtime/src/types'
import { canonicalPath, type AccessPolicy, type AccessRight } from './agent-access-policy'

const MAX_FILE_BYTES = 512 * 1024 * 1024
const MAX_IMPORT_FILES = 1000
const MAX_IMPORT_BYTES = 2 * 1024 * 1024 * 1024

export interface FileBrokerOptions {

  snapshotRoot: string
  policyFor(scope: ConversationScope): AccessPolicy
  workspaceFor(scope: ConversationScope): string
  projectDirectory?(scope: ConversationScope): string | undefined

  openDocumentPaths?(): Promise<readonly string[]> | readonly string[]
  openDocumentPathsSnapshot?(): readonly string[]
  isAborted(context: RuntimeToolContext): boolean
}

interface SnapshotMeta {
  snapshotId: string
  conversation: string
  originalPath: string

  previousSha256: string

  committedSha256: string
  createdAt: string
  stagedIdentity?: { dev: string; ino: string }
}

const sha256File = (path: string) => createHash('sha256').update(readFileSync(path)).digest('hex')
const same = (a: string, b: string) => (process.platform === 'win32' ? a.toLowerCase() === b.toLowerCase() : a === b)

function objectInput(input: Record<string, unknown>, allowed: string[]): void {
  if (!input || typeof input !== 'object' || Array.isArray(input) || Object.keys(input).some((k) => !allowed.includes(k)))
    throw new RuntimeError('INVALID_ARGUMENT', 'Unexpected tool argument')
}

function stringArg(value: unknown, name: string): string {
  if (typeof value !== 'string' || !value.trim()) throw new RuntimeError('INVALID_ARGUMENT', `${name} must be a non-empty string.`)
  return value.trim()
}

function assertPlainFile(path: string, purpose: string): void {
  const info = lstatSync(path)
  if (info.isSymbolicLink()) throw new RuntimeError('CAPABILITY_DENIED', `${purpose}: links are not followed.`)
  if (!info.isFile()) throw new RuntimeError('INVALID_ARGUMENT', `${purpose}: not a regular file.`)
  if (info.nlink > 1) throw new RuntimeError('CAPABILITY_DENIED', `${purpose}: the file has other hard links.`)
  if (info.size > MAX_FILE_BYTES) throw new RuntimeError('PAYLOAD_LIMIT', `${purpose}: larger than 512 MB.`)
}

const maxSnapshotMetaBytes = 16 * 1024
const hashPattern = /^[0-9a-f]{64}$/i
const snapshotIdPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i
const identityOf = (s: BigIntStats) => ({ dev: String(s.dev), ino: String(s.ino) })
function discardOwnedStage(path: string, identity: BigIntStats | undefined): void {
  if (!identity) return
  try {
    const current = lstatSync(path, { bigint: true })
    if (current.isFile() && current.dev === identity.dev && current.ino === identity.ino &&
        same(canonicalPath(path), path)) unlinkSync(path)
  } catch { /* Never delete a different file or a redirected path when cleanup races. */ }
}
function sameVersion(a: BigIntStats, b: BigIntStats): boolean {
  return a.dev === b.dev && a.ino === b.ino && a.nlink === b.nlink && a.size === b.size &&
    a.mtimeNs === b.mtimeNs && a.ctimeNs === b.ctimeNs
}
function plainVersion(path: string, purpose: string): BigIntStats {
  const s = lstatSync(path, { bigint: true })
  if (s.isSymbolicLink() || s.nlink !== 1n) throw new RuntimeError('CAPABILITY_DENIED', purpose + ': links are not followed.')
  if (!s.isFile()) throw new RuntimeError('INVALID_ARGUMENT', purpose + ': not a regular file.')
  if (s.size > BigInt(MAX_FILE_BYTES)) throw new RuntimeError('PAYLOAD_LIMIT', purpose + ': larger than 512 MB.')
  return s
}
function verifyVersion(path: string, expected: BigIntStats, purpose: string): void {
  let actual: BigIntStats
  try { actual = plainVersion(path, purpose) } catch (error) {
    if ((error as NodeJS.ErrnoException)?.code === 'ENOENT')
      throw new RuntimeError('CONFLICT', purpose + ' disappeared; prepare the file again.')
    throw error
  }
  if (!sameVersion(actual, expected)) throw new RuntimeError('CONFLICT', purpose + ' changed; prepare the file again.')
}
async function ownedOutput(path: string): Promise<FileHandle> { return open(path, 'wx', 0o600) }
type FileVersion = { version: BigIntStats; sha256: string; bytes: number }
async function readVersion(path: string, purpose: string, guard: () => void, writer?: FileHandle): Promise<FileVersion> {
  guard()
  const version = plainVersion(path, purpose)
  const reader = await open(path, 'r')
  try {
    if (!sameVersion(version, await reader.stat({ bigint: true }))) throw new RuntimeError('CONFLICT', purpose + ' changed before reading.')
    const sha = createHash('sha256'), chunk = Buffer.allocUnsafe(256 * 1024)
    let bytes = 0
    for (;;) {
      guard()
      const result = await reader.read(chunk, 0, chunk.length, null)
      if (!result.bytesRead) break
      bytes += result.bytesRead
      if (bytes > MAX_FILE_BYTES) throw new RuntimeError('PAYLOAD_LIMIT', purpose + ': larger than 512 MB.')
      const data = chunk.subarray(0, result.bytesRead)
      sha.update(data)
      if (writer) await writer.writeFile(data)
    }
    if (version.size !== BigInt(bytes) || !sameVersion(version, await reader.stat({ bigint: true })))
      throw new RuntimeError('CONFLICT', purpose + ' changed while reading.')
    verifyVersion(path, version, purpose)
    return { version, sha256: sha.digest('hex'), bytes }
  } finally { await reader.close() }
}
async function stageFile(input: string, output: string, purpose: string, guard: () => void): Promise<FileVersion & { staged: BigIntStats }> {
  const writer = await ownedOutput(output)
  let owned: BigIntStats | undefined
  try {
    try {
      owned = await writer.stat({ bigint: true })
      const result = await readVersion(input, purpose, guard, writer)
      await writer.sync()
      const staged = await writer.stat({ bigint: true })
      verifyVersion(output, staged, 'Staging file')
      return { ...result, staged }
    } finally { await writer.close() }
  } catch (error) {
    discardOwnedStage(output, owned)
    throw error
  }
}
function commitFailure(error: unknown, mode: 'create' | 'replace' | 'restore'): never {
  if (error instanceof RuntimeError) throw error
  const code = (error as NodeJS.ErrnoException)?.code
  if (mode === 'create' && code === 'EEXIST') throw new RuntimeError('ALREADY_EXISTS', 'Destination already exists; nothing was replaced.')
  const previous = mode === 'restore' ? 'The restore snapshot is still available.' : 'The result is still in the task workspace.'
  const reason = code === 'ENOSPC' ? 'No space left on device' : code || 'I/O error'
  throw new RuntimeError('SAVE_FAILED', `Could not publish the file (${reason}). ${previous}`)
}
function snapshotFolder(root: string, scope: ConversationScope): string {
  return join(root, createHash('sha256').update(scopeKey(scope)).digest('hex'))
}
function readSnapshotMetadata(dir: string, id: string, scope: ConversationScope): { meta: SnapshotMeta; pending: boolean } {
  const published = join(dir, 'meta.json')
  const pending = !existsSync(published)
  const path = pending ? join(dir, 'pending.json') : published
  if (!existsSync(path)) throw new RuntimeError('RESOURCE_NOT_FOUND', 'No such snapshot for this conversation.')
  try {
    if (!same(canonicalPath(dir), resolve(dir)) || !same(canonicalPath(path), resolve(path)) ||
        plainVersion(path, 'Restore snapshot metadata').size > BigInt(maxSnapshotMetaBytes))
      throw new RuntimeError('CONFLICT', 'Snapshot metadata cannot be verified.')
    const meta = JSON.parse(readFileSync(path, 'utf8')) as SnapshotMeta
    if (meta.conversation !== scopeKey(scope) || meta.snapshotId !== id) throw new RuntimeError('CAPABILITY_DENIED', 'Snapshot belongs to another conversation.')
    if (typeof meta.originalPath !== 'string' || !isAbsolute(meta.originalPath) ||
        typeof meta.committedSha256 !== 'string' || !hashPattern.test(meta.committedSha256) ||
        typeof meta.previousSha256 !== 'string' || !hashPattern.test(meta.previousSha256))
      throw new RuntimeError('CONFLICT', 'Snapshot metadata cannot be verified.')
    return { meta, pending }
  } catch (error) {
    if (error instanceof RuntimeError) throw error
    throw new RuntimeError('CONFLICT', 'Snapshot metadata cannot be verified.')
  }
}

/** Install a staged candidate only if the on-disk base still matches, retaining the previous bytes. */
export function replaceFileWithSnapshot(snapshotRoot: string, scope: ConversationScope, destination: string,
  temp: string, expected: string, sha256: string, beforeReplace?: (snapshotId: string) => void): string {
  const base = plainVersion(destination, 'Replace target'), staged = plainVersion(temp, 'Staged review output')
  const current = sha256File(destination)
  if (current !== expected)
    throw new RuntimeError('CONFLICT', 'The destination changed after it was read; reopen the review.')
  if (sha256File(temp) !== sha256)
    throw new RuntimeError('CONFLICT', 'The staged review output no longer matches the proposed result.')
  const snapshotId = randomUUID()
  const folder = snapshotFolder(snapshotRoot, scope)
  mkdirSync(folder, { recursive: true, mode: 0o700 })
  const snapshotDir = join(folder, snapshotId)
  mkdirSync(snapshotDir, { mode: 0o700 })
  const previous = join(snapshotDir, 'previous'), pending = join(snapshotDir, 'pending.json')
  let receiptMayExist = false
  try {
    copyFileSync(destination, previous, constants.COPYFILE_EXCL)
    const fd = openSync(previous, 'r+')
    try { fsyncSync(fd) } finally { closeSync(fd) }
    if (sha256File(previous) !== current) throw new RuntimeError('CONFLICT', 'The destination changed during snapshot creation.')
    const meta: SnapshotMeta = {
      snapshotId, conversation: scopeKey(scope), originalPath: destination,
      previousSha256: current, committedSha256: sha256, createdAt: new Date().toISOString(),
      stagedIdentity: identityOf(staged),
    }
    writeFileSync(pending, JSON.stringify(meta), { flag: 'wx', mode: 0o600, flush: true })
    // A callback can persist an applying receipt before throwing. Preserve the verified
    // snapshot if a receipt might now refer to it; pending alone does not prove publication.
    receiptMayExist = beforeReplace !== undefined
    beforeReplace?.(snapshotId)
    verifyVersion(destination, base, 'Review target')
    verifyVersion(temp, staged, 'Staged review output')
    renameSync(temp, destination)
    try { renameSync(pending, join(snapshotDir, 'meta.json')) } catch { /* the verified pending journal survives the commit */ }
    return snapshotId
  } catch (error) {
    if (!receiptMayExist) {
      for (const owned of [pending, previous]) try { unlinkSync(owned) } catch {}
      try { rmdirSync(snapshotDir) } catch {}
    }
    throw error
  }
}

export function createFileBroker(options: FileBrokerOptions) {

  const imported = new Map<string, Map<string, string>>()
  const importsOf = (scope: ConversationScope) => {
    const k = scopeKey(scope)
    let map = imported.get(k)
    if (!map) imported.set(k, (map = new Map()))
    return map
  }
  const pathKey = (path: string) => (process.platform === 'win32' ? path.toLowerCase() : path)

  const assertActive = (context: RuntimeToolContext, action: string) => {
    if (options.isAborted(context) || context.signal.aborted)
      throw new RuntimeError('TASK_STOPPING', `Task is stopping; refused to ${action}.`)
  }

  function workspaceTarget(scope: ConversationScope, relativePath: string): string {
    const workspace = options.workspaceFor(scope)
    mkdirSync(workspace, { recursive: true })
    if (isAbsolute(relativePath)) {
      const decision = options.policyFor(scope).check(relativePath, 'create')
      if (decision.grant.kind !== 'workspace') throw new RuntimeError('CAPABILITY_DENIED', 'Import destinations must be inside the task workspace.')
      return decision.path
    }
    const target = resolve(workspace, relativePath)
    const decision = options.policyFor(scope).check(target, 'create')
    if (decision.grant.kind !== 'workspace') throw new RuntimeError('CAPABILITY_DENIED', 'Import destinations must be inside the task workspace.')
    return decision.path
  }

  async function stageImport(source: string, destination: string, context: RuntimeToolContext, directory: boolean) {
    const policy = options.policyFor(context.scope)
    const targetKey = pathKey(destination)
    const relativeTarget = relative(source, destination)
    if (directory && (!relativeTarget || (!isAbsolute(relativeTarget) && relativeTarget !== '..' && !relativeTarget.startsWith('..' + sep)))) {
      throw new RuntimeError('INVALID_ARGUMENT', 'Choose an import destination outside the source directory.')
    }
    if (existsSync(destination)) throw new RuntimeError('ALREADY_EXISTS', 'Import destination exists. Choose a new workspace name.')
    await mkdir(dirname(destination), { recursive: true })
    const stageDir = await mkdtemp(join(dirname(destination), '.neuprose-import-'))
    const stage = join(stageDir, 'content')
    const files: Array<{source: string; path: string; bytes: number; sha256: string}> = []
    const skippedLinks: string[] = []
    let total = 0
    const copy = async (src: string, out: string, final: string) => {
      assertActive(context, 'import files')
      policy.check(src, 'read')
      if (files.length >= MAX_IMPORT_FILES) throw new RuntimeError('PAYLOAD_LIMIT', 'Too many files to import.')
      assertPlainFile(src, 'Import source')
      const reader = await open(src, 'r')
      try {
        const info = await reader.stat()
        if (!info.isFile() || info.nlink > 1 || info.size > MAX_FILE_BYTES || total + info.size > MAX_IMPORT_BYTES)
          throw new RuntimeError('PAYLOAD_LIMIT', 'Unsupported file or import size limit reached.')
        const writer = await open(out, 'wx', 0o600)
        try {
          const hash = createHash('sha256')
          let bytes = 0
          // Bounded chunks leave the main event loop free for cancel requests and desktop events.
          const chunk = Buffer.allocUnsafe(256 * 1024)
          for (;;) {
            assertActive(context, 'import files')
            const { bytesRead } = await reader.read(chunk, 0, chunk.length, null)
            if (!bytesRead) break
            bytes += bytesRead; total += bytesRead
            if (bytes > MAX_FILE_BYTES || total > MAX_IMPORT_BYTES) throw new RuntimeError('PAYLOAD_LIMIT', 'Import size limit reached.')
            const valid = chunk.subarray(0, bytesRead)
            hash.update(valid)
            await writer.writeFile(valid)
          }
          await writer.sync()
          files.push({ source: src, path: final, bytes, sha256: hash.digest('hex') })
        } finally { await writer.close() }
      } finally { await reader.close() }
    }
    const walk = async (src: string, out: string, final: string) => {
      await mkdir(out)
      for await (const ent of await opendir(src)) {
        assertActive(context, 'import files')
        const child = join(src, ent.name)
        if (ent.isSymbolicLink()) { skippedLinks.push(child); continue }
        const checked = policy.check(child, 'read').path
        if (!same(checked, child)) throw new RuntimeError('CONFLICT', 'An import source moved.')
        if (ent.isDirectory()) await walk(checked, join(out, ent.name), join(final, ent.name))
        else if (ent.isFile()) await copy(checked, join(out, ent.name), join(final, ent.name))
      }
    }
    try {
      if (directory) await walk(source, stage, destination)
      else await copy(source, stage, destination)
      assertActive(context, 'import files')
      if (pathKey(workspaceTarget(context.scope, destination)) !== targetKey)
        throw new RuntimeError('CONFLICT', 'Import destination moved.')
      if (existsSync(destination)) throw new RuntimeError('ALREADY_EXISTS', 'Import destination already exists.')
      // No awaits between final conflict check and publication; no partial individual files are exposed.
      if (directory) renameSync(stage, destination)
      else linkSync(stage, destination)
      for (const f of files) importsOf(context.scope).set(pathKey(f.source), f.sha256)
      return { operationId: `import:${randomUUID()}`, files, ...(skippedLinks.length ? { skippedLinks } : {}) }
    } finally {
      // Only this invocation's uniquely created directory: never remove a published destination.
      await rm(stageDir, { recursive: true, force: true }).catch(() => {})
    }
  }

  const publishingPaths = new Set<string>()
  async function withPublication<T>(destination: string, run: () => Promise<T>): Promise<T> {
    const key = pathKey(destination)
    if (publishingPaths.has(key)) throw new RuntimeError('CONFLICT', 'Another publication for this target is in progress.')
    publishingPaths.add(key)
    try { return await run() } finally { publishingPaths.delete(key) }
  }

  function assertClosed(open: readonly string[] | undefined, destination: string, verb: 'commit' | 'restore'): void {
    if (open?.some(path => {
      try { return same(canonicalPath(path), destination) } catch { return false }
    })) throw new RuntimeError('CAPABILITY_DENIED', 'This document is open in an editor; ' +
      (verb === 'commit' ? 'save it with office_save.' : 'restore through the editor.'))
  }

  async function requireClosed(destination: string, verb: 'commit' | 'restore'): Promise<void> {
    assertClosed(options.openDocumentPathsSnapshot?.() ?? await options.openDocumentPaths?.(), destination, verb)
  }

  function checkAllowed(context: RuntimeToolContext, file: string, expected: string, right: AccessRight): void {
    const checked = options.policyFor(context.scope).check(file, right).path
    if (!same(checked, expected)) throw new RuntimeError('CONFLICT', 'The file location changed before publication.')
  }

  async function prepareSnapshot(context: RuntimeToolContext, destination: string, expected: string,
    committed: FileVersion & { staged: BigIntStats }, guard: () => void) {
    guard()
    await mkdir(options.snapshotRoot, { recursive: true })
    const folder = snapshotFolder(canonicalPath(options.snapshotRoot), context.scope)
    await mkdir(folder, { recursive: true })
    if (!same(canonicalPath(folder), folder)) throw new RuntimeError('CAPABILITY_DENIED', 'Snapshot storage must not follow links.')
    const snapshotId = randomUUID(), dir = join(folder, snapshotId)
    await mkdir(dir, { mode: 0o700 })
    const previous = join(dir, 'previous'), pending = join(dir, 'pending.json'), metaPath = join(dir, 'meta.json')
    const cleanup = async () => {
      await unlink(pending).catch(() => {})
      await unlink(previous).catch(() => {})
      await rmdir(dir).catch(() => {})
    }
    try {
      checkAllowed(context, destination, destination, 'replace')
      const base = await stageFile(destination, previous, 'Replace target', guard)
      if (base.sha256 !== expected) throw new RuntimeError('CONFLICT', 'The destination changed after it was imported; import it again and reapply.')
      const meta: SnapshotMeta = {
        snapshotId, conversation: scopeKey(context.scope), originalPath: destination,
        previousSha256: base.sha256, committedSha256: committed.sha256, createdAt: new Date().toISOString(),
        stagedIdentity: identityOf(committed.staged),
      }
      const journal = await ownedOutput(pending)
      try { await journal.writeFile(JSON.stringify(meta)); await journal.sync() } finally { await journal.close() }
      return { snapshotId, base, cleanup, finalize: () => renameSync(pending, metaPath) }
    } catch (error) {
      await cleanup()
      throw error
    }
  }

  function tools(_target: ResolvedScope): RuntimeToolDefinition[] {
    return [
      {
        name: 'files_list_grants',
        effect: 'read',
        description:
          'List the locations host file services may use for this task: the sandbox workspace (scripts may write only here), folders the user authorized on the home screen, and the open document. Each entry lists its separate rights: read, create, replace, delete.',
        inputSchema: { type: 'object', additionalProperties: false, properties: {} },
        async execute(input, context) {
          objectInput(input, [])
          return {
            workspace: options.workspaceFor(context.scope),
            grants: options.policyFor(context.scope).grants().map((g) => ({ path: g.root, kind: g.kind, rights: [...g.rights] })),
          }
        },
      },
      {
        name: 'files_import',
        effect: 'write',
        description:
          'Copy a granted file or folder into the task workspace for script processing. Opening a document alone does not grant its folder. For source text prefer folder_read when available. Creates a new independent workspace copy; rejects existing destinations. Records the file version so files_commit can detect later external changes.',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          required: ['source'],
          properties: {
            source: { type: 'string', minLength: 1, maxLength: 4096, description: 'Absolute path of the file or folder to import.' },
            destination: { type: 'string', minLength: 1, maxLength: 4096, description: 'Path inside the workspace (relative to it). Default: imports/<name>.' },
          },
        },
        async execute(input, context) {
          objectInput(input, ['source', 'destination'])
          assertActive(context, 'import files')
          const policy = options.policyFor(context.scope)
          const source = policy.check(stringArg(input.source, 'source'), 'read').path
          if (!existsSync(source)) throw new RuntimeError('RESOURCE_UNAVAILABLE', `Source does not exist: ${source}`)
          const name = basename(source)
          const destinationRoot = workspaceTarget(
            context.scope,
            input.destination === undefined ? join('imports', name) : stringArg(input.destination, 'destination'),
          )
          const info = lstatSync(source)
          if (info.isSymbolicLink()) throw new RuntimeError('CAPABILITY_DENIED', 'Links are not followed.')
          if (!info.isFile() && !info.isDirectory()) throw new RuntimeError('INVALID_ARGUMENT', 'Only files and folders can be imported.')
          return stageImport(source, destinationRoot, context, info.isDirectory())
        },
      },
      {
        name: 'files_commit',
        effect: 'write',
        description:
          'Save a result file from the task workspace to an authorized location. mode "create" writes a new file and never overwrites; mode "replace" overwrites an existing file after checking it has not changed since files_import (or since expectedSha256), and keeps a restorable snapshot of the old version. Documents open in an editor must be saved with office_save instead.',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          required: ['source', 'mode'],
          properties: {
            source: { type: 'string', minLength: 1, maxLength: 4096, description: 'File in the workspace (absolute or relative to it).' },
            destination: { type: 'string', minLength: 1, maxLength: 4096, description: 'In a folder conversation, use a path relative to its root. Omit it to create a file named after the source in the root. Otherwise supply an absolute path.' },
            mode: { type: 'string', enum: ['create', 'replace'] },
            expectedSha256: { type: 'string', pattern: '^[0-9a-fA-F]{64}$', description: 'For replace when the file was not imported: SHA-256 of the version you expect to overwrite.' },
          },
        },
        async execute(input, context) {
          objectInput(input, ['source', 'destination', 'mode', 'expectedSha256'])
          assertActive(context, 'commit files')
          const policy = options.policyFor(context.scope)
          const workspace = options.workspaceFor(context.scope)
          const rawSource = stringArg(input.source, 'source')
          const sourceDecision = policy.check(isAbsolute(rawSource) ? rawSource : resolve(workspace, rawSource), 'read')
          if (sourceDecision.grant.kind !== 'workspace') throw new RuntimeError('CAPABILITY_DENIED', 'Commit sources must be files in the task workspace.')
          const source = sourceDecision.path
          if (!existsSync(source)) throw new RuntimeError('RESOURCE_UNAVAILABLE', `Source does not exist: ${source}`)
          assertPlainFile(source, 'Commit source')
          const mode = input.mode
          if (mode !== 'create' && mode !== 'replace') throw new RuntimeError('INVALID_ARGUMENT', 'mode must be "create" or "replace".')
          const project = options.projectDirectory?.(context.scope)
          const name = project && mode === 'create' && input.destination === undefined ? basename(source) : stringArg(input.destination, 'destination')
          const location = project ? resolve(project, name) : name
          const checkDestination = () => {
            const decision = policy.check(location, mode)
            if (project) {
              const relativeToProject = relative(canonicalPath(project), decision.path)
              if (decision.grant.kind !== 'authorized-folder' || !relativeToProject || relativeToProject === '..' ||
                relativeToProject.startsWith('..' + sep) || isAbsolute(relativeToProject))
                throw new RuntimeError('CAPABILITY_DENIED', 'Final documents must be saved inside the selected folder.')
            }
            return decision.path
          }
          const destination = checkDestination()
          const expectedArg = input.expectedSha256
          if (expectedArg !== undefined && (typeof expectedArg !== 'string' || !hashPattern.test(expectedArg)))
            throw new RuntimeError('INVALID_ARGUMENT', 'expectedSha256 must be a 64-character hexadecimal SHA-256.')
          const expected = mode === 'replace'
            ? (typeof expectedArg === 'string' ? expectedArg.toLowerCase() : importsOf(context.scope).get(pathKey(destination))) : undefined
          if (mode === 'replace' && !expected)
            throw new RuntimeError('PRECONDITION_REQUIRED', 'Import the file with files_import first, or pass expectedSha256 of the version you intend to replace.')

          const guard = () => assertActive(context, 'commit files')
          return withPublication(destination, async () => {
            let ownedStage: BigIntStats | undefined, published = false
            let snapshot: Awaited<ReturnType<typeof prepareSnapshot>> | undefined
            const temp = join(dirname(destination), `.neuprose-commit-${randomUUID()}.tmp`)
            try {
              await requireClosed(destination, 'commit')
              guard()
              checkAllowed(context, location, destination, mode)
              checkAllowed(context, source, source, 'read')
              if (!existsSync(dirname(destination))) throw new RuntimeError('RESOURCE_UNAVAILABLE', 'Destination folder does not exist.')
              if (mode === 'replace' && !existsSync(destination))
                throw new RuntimeError('RESOURCE_UNAVAILABLE', 'Nothing to replace at this destination.')
              const staged = await stageFile(source, temp, 'Commit source', guard)
              ownedStage = staged.staged
              if (mode === 'replace') snapshot = await prepareSnapshot(context, destination, expected!, staged, guard)
              await requireClosed(destination, 'commit')

              // Final authorization and identity checks, with no yield before publication.
              guard()
              if (!same(checkDestination(), destination)) throw new RuntimeError('CONFLICT', 'Destination moved during commit.')
              const latestSource = options.policyFor(context.scope).check(source, 'read')
              if (latestSource.grant.kind !== 'workspace' || !same(latestSource.path, source))
                throw new RuntimeError('CAPABILITY_DENIED', 'Commit sources must remain in the task workspace.')
              verifyVersion(source, staged.version, 'Commit source')
              verifyVersion(temp, staged.staged, 'Staging file')
              assertClosed(options.openDocumentPathsSnapshot?.(), destination, 'commit')
              if (snapshot) {
                verifyVersion(destination, snapshot.base.version, 'Replace target')
                renameSync(temp, destination)
                ownedStage = undefined  // The temporary name no longer belongs to this operation.
              } else {
                // Exclusive hard link publishes complete bytes, or fails without creating a partial file.
                linkSync(temp, destination)
              }
              published = true
              let snapshotPending = false
              if (snapshot) {
                importsOf(context.scope).set(pathKey(destination), staged.sha256)
                try { snapshot.finalize() } catch { snapshotPending = true }
              }
              return {
                operationId: `commit:${randomUUID()}`, mode, destination, savedPath: destination,
                sha256: staged.sha256, bytes: staged.bytes,
                ...(snapshot ? { snapshotId: snapshot.snapshotId, ...(snapshotPending ? { snapshotPending } : {}) } : {}),
              }
            } catch (error) { return commitFailure(error, mode) }
            finally {
              discardOwnedStage(temp, ownedStage)
              if (snapshot && !published) await snapshot.cleanup()
            }
          })
        },
      },
      {
        name: 'files_restore',
        effect: 'write',
        description:
          'Restore the version a files_commit replaced, using its snapshotId. Refuses when the file changed again after that commit.',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          required: ['snapshotId'],
          properties: { snapshotId: { type: 'string', pattern: '^[0-9a-f-]{36}$' } },
        },
        async execute(input, context) {
          objectInput(input, ['snapshotId'])
          assertActive(context, 'restore files')
          const id = stringArg(input.snapshotId, 'snapshotId')
          if (!snapshotIdPattern.test(id)) throw new RuntimeError('INVALID_ARGUMENT', 'Invalid snapshotId.')
          const dir = join(snapshotFolder(canonicalPath(options.snapshotRoot), context.scope), id)
          const { meta, pending } = readSnapshotMetadata(dir, id, context.scope)
          const destination = options.policyFor(context.scope).check(meta.originalPath, 'replace').path
          const source = join(dir, 'previous')
          const guard = () => assertActive(context, 'restore files')
          return withPublication(destination, async () => {
            let ownedStage: BigIntStats | undefined
            const temp = join(dirname(destination), `.neuprose-restore-${randomUUID()}.tmp`)
            try {
              await requireClosed(destination, 'restore')
              guard()
              checkAllowed(context, meta.originalPath, destination, 'replace')
              const current = await readVersion(destination, 'Restore target', guard)
              const identity = identityOf(current.version)
              if (current.sha256 !== meta.committedSha256 || (pending &&
                  (!meta.stagedIdentity || identity.ino === '0' ||
                    identity.dev !== meta.stagedIdentity.dev || identity.ino !== meta.stagedIdentity.ino)))
                throw new RuntimeError('CONFLICT', 'The current file cannot be verified as this snapshot’s committed version.')
              if (!same(canonicalPath(source), source)) throw new RuntimeError('CAPABILITY_DENIED', 'Restore snapshots cannot follow links.')
              const staged = await stageFile(source, temp, 'Restore snapshot', guard)
              ownedStage = staged.staged
              if (staged.sha256 !== meta.previousSha256) throw new RuntimeError('CONFLICT', 'The saved snapshot bytes do not match its metadata.')
              await requireClosed(destination, 'restore')

              // Never restore over an edit, revoked target, or stale snapshot.
              guard()
              checkAllowed(context, meta.originalPath, destination, 'replace')
              verifyVersion(destination, current.version, 'Restore target')
              verifyVersion(source, staged.version, 'Restore snapshot')
              verifyVersion(temp, staged.staged, 'Staging file')
              assertClosed(options.openDocumentPathsSnapshot?.(), destination, 'restore')
              renameSync(temp, destination)
              ownedStage = undefined
              importsOf(context.scope).set(pathKey(destination), meta.previousSha256)
              return { operationId: `restore:${randomUUID()}`, restored: destination, sha256: meta.previousSha256 }
            } catch (error) { return commitFailure(error, 'restore') }
            finally { discardOwnedStage(temp, ownedStage) }
          })
        },
      },
    ]
  }

  return { tools, workspaceTarget }
}
