import { createHash, randomUUID } from 'node:crypto'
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
  readdirSync,
  readFileSync,
  renameSync,
  statSync,
  unlinkSync,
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
import { canonicalPath, type AccessPolicy } from './agent-access-policy'

const MAX_FILE_BYTES = 512 * 1024 * 1024
const MAX_IMPORT_FILES = 1000
const MAX_IMPORT_BYTES = 2 * 1024 * 1024 * 1024

export interface FileBrokerOptions {

  snapshotRoot: string
  policyFor(scope: ConversationScope): AccessPolicy
  workspaceFor(scope: ConversationScope): string
  projectDirectory?(scope: ConversationScope): string | undefined

  openDocumentPaths?(): Promise<readonly string[]> | readonly string[]
  isAborted(context: RuntimeToolContext): boolean
}

interface SnapshotMeta {
  snapshotId: string
  conversation: string
  originalPath: string

  previousSha256: string

  committedSha256: string
  createdAt: string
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

function fsyncPath(path: string): void {
  const fd = openSync(path, 'r+')
  try {
    fsyncSync(fd)
  } finally {
    closeSync(fd)
  }
}

/** Install a staged candidate only if the on-disk base still matches, retaining the previous bytes. */
export function replaceFileWithSnapshot(snapshotRoot: string, scope: ConversationScope, destination: string,
  temp: string, expected: string, sha256: string, beforeReplace?: (snapshotId: string) => void): string {
  assertPlainFile(destination, 'Replace target')
  const current = sha256File(destination)
  if (current !== expected)
    throw new RuntimeError('CONFLICT', 'The destination changed after it was imported; import it again and reapply your changes.')
  const snapshotId = randomUUID()
  const snapshotDir = join(snapshotRoot, createHash('sha256').update(scopeKey(scope)).digest('hex'), snapshotId)
  mkdirSync(snapshotDir, { recursive: true })
  copyFileSync(destination, join(snapshotDir, 'previous'), constants.COPYFILE_EXCL)
  const meta: SnapshotMeta = {
    snapshotId,
    conversation: scopeKey(scope),
    originalPath: destination,
    previousSha256: current,
    committedSha256: sha256,
    createdAt: new Date().toISOString(),
  }
  writeFileSync(join(snapshotDir, 'meta.json'), JSON.stringify(meta), { flag: 'wx' })

  beforeReplace?.(snapshotId)
  assertPlainFile(destination, 'Replace target')
  if (sha256File(destination) !== current) throw new RuntimeError('CONFLICT', 'The destination changed during the commit.')
  renameSync(temp, destination)
  return snapshotId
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

  function importFile(scope: ConversationScope, source: string, destination: string): { source: string; path: string; bytes: number; sha256: string } {
    assertPlainFile(source, 'Import source')
    mkdirSync(dirname(destination), { recursive: true })
    if (existsSync(destination)) assertPlainFile(destination, 'Import destination')

    copyFileSync(source, destination)
    const sha256 = sha256File(destination)
    importsOf(scope).set(pathKey(source), sha256)
    return { source, path: destination, bytes: statSync(destination).size, sha256 }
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
        effect: 'read',
        description:
          'Copy a file or folder from an authorized location (home-screen folders, the open document or its folder) into the task workspace so scripts can process it. Always an independent copy, never a link. Records the file version so files_commit can detect later external changes.',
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
          if (info.isFile()) return { operationId: `import:${randomUUID()}`, files: [importFile(context.scope, source, destinationRoot)] }
          if (!info.isDirectory()) throw new RuntimeError('INVALID_ARGUMENT', 'Only files and folders can be imported.')
          const files: ReturnType<typeof importFile>[] = []
          const skipped: string[] = []
          let total = 0
          const walk = (dir: string) => {
            for (const entry of readdirSync(dir, { withFileTypes: true })) {
              assertActive(context, 'import files')
              const full = join(dir, entry.name)
              if (entry.isSymbolicLink()) {
                skipped.push(full)
                continue
              }
              if (entry.isDirectory()) walk(full)
              else if (entry.isFile()) {

                const checked = policy.check(full, 'read').path
                if (files.length >= MAX_IMPORT_FILES) throw new RuntimeError('PAYLOAD_LIMIT', `Folder has more than ${MAX_IMPORT_FILES} files.`)
                total += lstatSync(checked).size
                if (total > MAX_IMPORT_BYTES) throw new RuntimeError('PAYLOAD_LIMIT', 'Folder is larger than 2 GB.')
                files.push(importFile(context.scope, checked, join(destinationRoot, relative(source, checked))))
              }
            }
          }
          walk(source)
          return { operationId: `import:${randomUUID()}`, files, ...(skipped.length ? { skippedLinks: skipped } : {}) }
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
          if ((options.openDocumentPaths ? await options.openDocumentPaths() : []).some((p) => { try { return same(canonicalPath(p), destination) } catch { return false } }))
            throw new RuntimeError('CAPABILITY_DENIED', 'This document is open in an editor; save it with office_save.')
          if (!existsSync(dirname(destination))) throw new RuntimeError('RESOURCE_UNAVAILABLE', `Destination folder does not exist: ${dirname(destination)}`)
          assertActive(context, 'commit files')
          if (checkDestination() !== destination) throw new RuntimeError('CONFLICT', 'Destination moved during commit.')
          const temp = join(dirname(destination), `.neuprose-commit-${randomUUID()}.tmp`)
          try {
            copyFileSync(source, temp, constants.COPYFILE_EXCL)
            fsyncPath(temp)
            const sha256 = sha256File(temp)
            if (mode === 'create') {
              if (existsSync(destination)) throw new RuntimeError('ALREADY_EXISTS', `Destination already exists: ${destination}. Use mode "replace".`)

              try {
                linkSync(temp, destination)
              } catch (error) {
                if ((error as NodeJS.ErrnoException).code === 'EEXIST') throw new RuntimeError('ALREADY_EXISTS', `Destination already exists: ${destination}`)
                copyFileSync(temp, destination, constants.COPYFILE_EXCL)
              }
              return { operationId: `commit:${randomUUID()}`, mode, destination, savedPath: destination, sha256, bytes: statSync(destination).size }
            }
            if (!existsSync(destination)) throw new RuntimeError('RESOURCE_UNAVAILABLE', `Nothing to replace at ${destination}. Use mode "create".`)
            assertPlainFile(destination, 'Replace target')
            const expected =
              typeof input.expectedSha256 === 'string' ? input.expectedSha256.toLowerCase() : importsOf(context.scope).get(pathKey(destination))
            if (!expected)
              throw new RuntimeError('PRECONDITION_REQUIRED', 'Import the file with files_import first, or pass expectedSha256 of the version you intend to replace.')
            const snapshotId = replaceFileWithSnapshot(options.snapshotRoot, context.scope, destination, temp, expected, sha256)
            importsOf(context.scope).set(pathKey(destination), sha256)
            return { operationId: `commit:${randomUUID()}`, mode, destination, savedPath: destination, sha256, bytes: statSync(destination).size, snapshotId }
          } finally {
            if (existsSync(temp)) {
              try {
                unlinkSync(temp)
              } catch {

              }
            }
          }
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
          if (!/^[0-9a-f-]{36}$/.test(id)) throw new RuntimeError('INVALID_ARGUMENT', 'Invalid snapshotId.')
          const dir = join(options.snapshotRoot, createHash('sha256').update(scopeKey(context.scope)).digest('hex'), id)
          if (!existsSync(join(dir, 'meta.json'))) throw new RuntimeError('RESOURCE_NOT_FOUND', 'No such snapshot for this conversation.')
          const meta = JSON.parse(readFileSync(join(dir, 'meta.json'), 'utf8')) as SnapshotMeta
          if (meta.conversation !== scopeKey(context.scope)) throw new RuntimeError('CAPABILITY_DENIED', 'Snapshot belongs to another conversation.')
          const destination = options.policyFor(context.scope).check(meta.originalPath, 'replace').path
          if ((await options.openDocumentPaths?.())?.some(path => same(canonicalPath(path), destination)))
            throw new RuntimeError('CAPABILITY_DENIED', 'This document is open in an editor; restore through the editor.')
          assertActive(context, 'restore files')
          if (options.policyFor(context.scope).check(meta.originalPath, 'replace').path !== destination)
            throw new RuntimeError('CONFLICT', 'Restore destination moved.')
          assertPlainFile(destination, 'Restore target')
          if (sha256File(destination) !== meta.committedSha256)
            throw new RuntimeError('CONFLICT', 'The file changed after the commit; restore refused to avoid losing those changes.')
          const temp = join(dirname(destination), `.neuprose-restore-${randomUUID()}.tmp`)
          copyFileSync(join(dir, 'previous'), temp, constants.COPYFILE_EXCL)
          renameSync(temp, destination)
          importsOf(context.scope).set(pathKey(destination), meta.previousSha256)
          return { operationId: `restore:${randomUUID()}`, restored: destination, sha256: meta.previousSha256 }
        },
      },
    ]
  }

  return { tools, workspaceTarget }
}
