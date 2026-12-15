import { createHash } from 'node:crypto'
import { lstat, mkdir, readdir } from 'node:fs/promises'
import { basename, dirname, extname, relative, resolve, sep } from 'node:path'
import type { ConversationIndex, DocumentIdentity } from '@neuprose/project-store'
import type { ControlLedger } from '../../../../packages/agent-runtime/src/ledger'
import type { ConversationScope } from '../../../../packages/agent-runtime/src/types'
import {
  projectCitationHref, projectCitationScheme, workspaceFactSourceKey, type AgentMessageProjection,
} from '../../../../packages/agent-runtime/src/ui-contracts'
import type { ContinuityImportResult } from '../shared/project-continuity'
import { canonicalPath, createAccessPolicy } from './agent-access-policy'
import { createNewFile } from './atomic-write'
import { readSavedProjectFile } from './project-saved-file'

export const CONTINUITY_EXTENSION = '.neuprose-handoff.json'
const FORMAT = 'neuprose-project-continuity'
const PURPOSE = 'Project continuation history'
const MAX_FILES = 50
const MAX_FILE_BYTES = 25 * 1024 * 1024
const MAX_MESSAGES = 2000
const MAX_HISTORY_BYTES = 4 * 1024 * 1024
const MAX_PACKAGE_BYTES = 50 * 1024 * 1024
const HASH = /^[a-f0-9]{64}$/
const ID = /^[a-f0-9-]{36}$/
const MATERIAL_EXTENSIONS = new Set([
  '.docx', '.doc', '.odt', '.hwpx', '.hwp', '.xlsx', '.xlsm', '.xls', '.ods', '.csv', '.tsv',
  '.pptx', '.odp', '.pdf', '.md', '.markdown', '.txt', '.tex', '.bib', '.png', '.jpg', '.jpeg',
  '.webp', '.svg', '.gif', '.tif', '.tiff', '.cls', '.sty', '.bst',
])
const sha256 = (value: Buffer | string) => createHash('sha256').update(value).digest('hex')
const codeOf = (error: unknown) => (error as NodeJS.ErrnoException).code

export type ContinuityMessage = Pick<AgentMessageProjection, 'text'> & { role: 'user' | 'assistant' }
interface ContinuityCitation {
  name: string
  version: string
  anchor: string
}
interface ContinuationHistory {
  messages: ContinuityMessage[]
  citations: ContinuityCitation[]
}
interface ContinuitySource {
  workspaceId: string
  conversationId: string
  title: string
}
interface ContinuityFile {
  path: string
  sha256: string
  contents: string
}
interface ContinuityPackage {
  format: typeof FORMAT
  version: 1
  source: ContinuitySource
  brief?: string
  messages: ContinuityMessage[]
  files: ContinuityFile[]
}
type ProjectWorkspace = ReturnType<ConversationIndex['getWorkspace']>

function entries(value: unknown, fields: string[]): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) ||
      Object.keys(value).some(key => !fields.includes(key))) throw new Error('Invalid continuation package fields.')
  return value as Record<string, unknown>
}

function materialPath(value: unknown): string {
  if (typeof value !== 'string' || !value || value.length > 1024) throw new Error('Select a project-relative file path.')
  const path = value.replaceAll('\\', '/')
  const parts = path.split('/')
  if (parts.some(part => !part || part.length > 180 || part.startsWith('.') || part.startsWith('~$') ||
      // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
      /[<>:"|?*\x00-\x1f]/.test(part) || /[. ]$/.test(part) ||
      /^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)/i.test(part) ||
      /^(?:node_modules|credentials?|secrets?|tokens?|api[-_]?keys?|private[-_]?keys?)(?:\.|$)/i.test(part)) ||
      !MATERIAL_EXTENSIONS.has(extname(path).toLowerCase()))
    throw new Error('Unsupported continuation material path: ' + path)
  return path
}

function orderedPaths(paths: unknown) {
  if (!Array.isArray(paths) || paths.length > MAX_FILES) throw new Error('Select up to 50 project files.')
  const clean = Array.from(paths, materialPath).sort()
  const keys = new Set(clean.map(path => path.normalize('NFC').toLowerCase()))
  if (keys.size !== clean.length || [...keys].some(path => {
    const parts = path.split('/')
    return parts.slice(1).some((_, i) => keys.has(parts.slice(0, i + 1).join('/')))
  })) throw new Error('The selected paths overlap or differ only by case.')
  return clean
}

function checkedHistory(messages: unknown): ContinuityMessage[] {
  if (!Array.isArray(messages) || !messages.length || messages.length > MAX_MESSAGES)
    throw new Error('Select a conversation with 1 to 2,000 completed user or assistant messages.')
  let bytes = 0
  return messages.map(item => {
    const { role, text } = entries(item, ['role', 'text'])
    if ((role !== 'user' && role !== 'assistant') || typeof text !== 'string' || !text.trim() ||
        (bytes += Buffer.byteLength(text)) > MAX_HISTORY_BYTES) throw new Error('Invalid or oversized conversation history.')
    return { role, text }
  })
}

function checkedSource(value: unknown): ContinuitySource {
  const { workspaceId, conversationId, title } = entries(value, ['workspaceId', 'conversationId', 'title'])
  if (typeof workspaceId !== 'string' || !ID.test(workspaceId) ||
      typeof conversationId !== 'string' || !ID.test(conversationId) ||
      typeof title !== 'string' || !title.trim() || title.length > 512 || title.includes('\0')) {
    throw new Error('Invalid continuation conversation identity.')
  }
  return { workspaceId, conversationId, title }
}

function checkedBrief(brief: unknown): string | undefined {
  if (brief === undefined) return
  if (typeof brief !== 'string' || brief.length > 6000 || brief.includes('\0')) throw new Error('Invalid continuation brief.')
  return brief
}

function checkedFolder(index: ConversationIndex, workspace: ProjectWorkspace, isCancelled: () => boolean) {
  const root = workspace.directory
  const policy = createAccessPolicy({ authorizedRoots: () => [root] })
  const verify = () => {
    if (isCancelled()) throw new Error('Continuation operation cancelled.')
    index.taskDirectory(workspace.accountScope, workspace.projectWorkspaceId, workspace.locationVersion)
  }
  const pathOf = (path: string, right: 'create' | 'read') => {
    verify()
    const actual = policy.check(resolve(root, path), right).path
    const actualRelative = relative(root, actual).split(sep).join('/')
    const equals = process.platform === 'win32' ? actualRelative.toLowerCase() === path.toLowerCase() : actualRelative === path
    if (!equals) throw new Error('A project path was redirected: ' + path)
    return actual
  }
  return { root, verify, pathOf }
}

export async function buildProjectContinuity(
  index: ConversationIndex,
  workspace: ProjectWorkspace,
  input: { conversationId: string; title: string; messages: ContinuityMessage[]; files: unknown; includeBrief: boolean },
  isCancelled: () => boolean,
): Promise<Buffer> {
  const folder = checkedFolder(index, workspace, isCancelled)
  const source = checkedSource({ workspaceId: workspace.projectWorkspaceId, conversationId: input.conversationId, title: input.title })
  const messages = checkedHistory(input.messages)
  const brief = input.includeBrief ? checkedBrief(workspace.brief) : undefined
  const files: ContinuityFile[] = []
  let total = 0
  for (const path of orderedPaths(input.files)) {
    const actual = folder.pathOf(path, 'read')
    let bytes: Buffer
    try {
      bytes = await readSavedProjectFile(actual, () => { folder.pathOf(path, 'read') })
    } catch (error) {
      throw new Error('The selected material could not be read: ' + path, { cause: error })
    }
    total += bytes.length
    if (total > MAX_FILE_BYTES) throw new Error('Select up to 25 MiB of saved project files.')
    files.push({ path, sha256: sha256(bytes), contents: bytes.toString('base64') })
  }
  folder.verify()
  const bytes = Buffer.from(JSON.stringify({ format: FORMAT, version: 1, source, ...(brief !== undefined ? { brief } : {}), messages, files } satisfies ContinuityPackage, null, 2) + '\n')
  if (bytes.length > MAX_PACKAGE_BYTES) throw new Error('The selected material and history exceed the continuation package limit.')
  return bytes
}

export function openProjectContinuity(bytes: Buffer) {
  if (bytes.length > MAX_PACKAGE_BYTES) throw new Error('The continuation package exceeds the 50 MiB limit.')
  const data = entries(JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes)), ['format', 'version', 'source', 'brief', 'messages', 'files'])
  if (data.format !== FORMAT || data.version !== 1 || !Array.isArray(data.files) || data.files.length > MAX_FILES)
    throw new Error('Unsupported continuation package version.')
  const source = checkedSource(data.source)
  const brief = checkedBrief(data.brief)
  const messages = checkedHistory(data.messages)
  let total = 0
  const files = data.files.map(item => {
    const { path, contents, sha256: hash } = entries(item, ['path', 'contents', 'sha256'])
    const name = materialPath(path)
    if (name !== path || typeof hash !== 'string' || !HASH.test(hash) || typeof contents !== 'string' ||
        contents.length > Math.ceil(MAX_FILE_BYTES / 3) * 4)
      throw new Error('Invalid continuation material: ' + name)
    const file = Buffer.from(contents, 'base64')
    total += file.length
    if (total > MAX_FILE_BYTES || file.toString('base64') !== contents || sha256(file) !== hash)
      throw new Error('Continuation material is missing, too large, or changed: ' + name)
    return { path: name, hash, bytes: file }
  }).sort((a, b) => a.path < b.path ? -1 : a.path > b.path ? 1 : 0)
  orderedPaths(files.map(file => file.path))
  const id = sha256(JSON.stringify({ source, brief, messages, files: files.map(({ path, hash }) => ({ path, hash })) }))
  return { id, source, brief, messages, files }
}

type LoadedPackage = ReturnType<typeof openProjectContinuity>
type FolderCheck = ReturnType<typeof checkedFolder>

async function ensureParent(folder: FolderCheck, path: string) {
  const segments = path.split('/').slice(0, -1)
  let prefix = ''
  for (const segment of segments) {
    prefix = prefix ? prefix + '/' + segment : segment
    const target = folder.pathOf(prefix, 'create')
    try { await mkdir(target) }
    catch (error) { if (codeOf(error) !== 'EEXIST') throw error }
    if (!(await lstat(target)).isDirectory()) return false
  }
  return true
}

function conflictPath(file: LoadedPackage['files'][number], directory: string, attempt: number) {
  const ext = extname(file.path)
  const name = basename(file.path, ext).slice(0, 100)
  const suffix = attempt > 1 ? '-' + attempt : ''
  return (directory === '.' ? '' : directory + '/') + name + ' (continued ' +
    sha256(file.path + ':' + file.hash).slice(0, 16) + suffix + ')' + ext
}

async function restoreMaterial(folder: FolderCheck, file: LoadedPackage['files'][number]) {
  const parentAvailable = await ensureParent(folder, file.path)
  const directory = parentAvailable ? dirname(file.path).split(sep).join('/') : '.'
  for (let attempt = parentAvailable ? 0 : 1, races = 0; attempt < 101; attempt++) {
    const path = attempt ? conflictPath(file, directory, attempt) : file.path
    const actual = folder.pathOf(path, 'create')
    const saved = await lstat(actual).catch(error => {
      if (codeOf(error) !== 'ENOENT') throw error
    })
    if (saved) {
      if (saved.isFile() && saved.size === file.bytes.length && sha256(await readSavedProjectFile(actual, () => {
        folder.pathOf(path, 'read')
      })) === file.hash) return path
      continue
    }
    try {
      await createNewFile(actual, file.bytes, () => { folder.pathOf(path, 'create') })
      return path
    } catch (error) {
      if (codeOf(error) !== 'EEXIST' || ++races > 3) throw error
      // Recheck the file installed by the concurrent writer before choosing a copy.
      attempt--
    }
  }
  throw new Error('The continuation material has too many local versions: ' + file.path)
}

export function putConversationContext(
  ledger: ControlLedger, sourceScope: ConversationScope, text: string, history?: ContinuationHistory,
) {
  if (Buffer.byteLength(text) > 8 * 1024 * 1024) throw new Error('Conversation context exceeds the resource budget.')
  const contentHash = sha256(text)
  const resourceId = 'excerpt:' + sha256(JSON.stringify(sourceScope) + contentHash)
  if (!ledger.getControl('context-resources', resourceId))
    ledger.putControl('context-resources', resourceId, {
      sourceScope, text, contentHash, ...(history ? { history } : {}), createdAt: new Date().toISOString(), readOnly: true,
    })
  return { resourceId, contentHash, version: contentHash }
}

export function continuationReference(index: ConversationIndex, scope: ConversationScope) {
  return index.listReferences(scope).find(item => item.status === 'active' && item.purpose === PURPOSE)
}

function storedHistory(index: ConversationIndex, ledger: ControlLedger, scope: ConversationScope) {
  const ref = continuationReference(index, scope)
  if (!ref) return
  const resource = ledger.getControl<{ history?: ContinuationHistory; contentHash: string }>('context-resources', ref.source.resourceId)
  if (resource?.contentHash === ref.source.contentHash && resource.history)
    return { ...resource.history, resourceId: ref.source.resourceId }
}

export function readContinuationHistory(index: ConversationIndex, ledger: ControlLedger, scope: ConversationScope): AgentMessageProjection[] {
  const history = storedHistory(index, ledger, scope)
  if (!history) return []
  return history.messages.map((message, index) => ({
    ...message, completed: true, messageId: history.resourceId + ':' + index,
  }))
}

export function findContinuationCitation(index: ConversationIndex, ledger: ControlLedger, scope: ConversationScope, key: string) {
  return storedHistory(index, ledger, scope)?.citations.find(file => workspaceFactSourceKey(file) === key)
}

function rebindCitations(messages: ContinuityMessage[], files: ContinuityImportResult['files']): ContinuationHistory {
  const citations = new Map<string, ContinuityCitation>()
  const materials = new Map(files.map(file => [file.originalPath, file]))
  const mapped = messages.map(message => ({
    ...message,
    text: message.text.replace(/projectcite:[^)\s<>]+/g, href => {
      let original: unknown
      try { original = JSON.parse(decodeURIComponent(href.slice(projectCitationScheme.length))) }
      catch { return href }
      if (!Array.isArray(original) || original.length !== 3) return href
      const [originalPath, version, anchor] = original
      const file = typeof originalPath === 'string' ? materials.get(originalPath) : undefined
      if (!file || file.version !== version || typeof anchor !== 'string' || !anchor || anchor.length > 1007) return href
      const citation = { name: file.path, version: file.version, anchor }
      citations.set(workspaceFactSourceKey(citation), citation)
      return projectCitationHref(citation.name, citation.version, citation.anchor)
    }),
  }))
  return { messages: mapped, citations: [...citations.values()] }
}

export async function restoreProjectContinuity(
  index: ConversationIndex,
  ledger: ControlLedger,
  owner: Pick<DocumentIdentity, 'accountScope' | 'documentId' | 'workspaceId'>,
  target: { existing: ProjectWorkspace } | { newDirectory: string },
  bundle: LoadedPackage,
  isCancelled: () => boolean,
): Promise<ContinuityImportResult> {
  const { accountScope } = owner
  let workspace: ProjectWorkspace
  if ('existing' in target) {
    workspace = target.existing
  } else {
    const directory = canonicalPath(target.newDirectory)
    const copyKey = sha256(JSON.stringify([accountScope, directory, bundle.id]))
    const pending = ledger.getControl<{ id: string; locationVersion?: string }>('continuity-copy', copyKey)
    if (pending) {
      workspace = index.getWorkspace(accountScope, pending.id)
      if (workspace.directory !== directory || workspace.locationVersion !== pending.locationVersion)
        throw new Error('The independent continuation folder changed.')
    } else {
      if ((await readdir(directory)).length || index.listWorkspaces(accountScope).some(item => item.directory === directory))
        throw new Error('Choose an empty folder that is not already a workspace.')
      if (isCancelled()) throw new Error('Continuation operation cancelled.')
      workspace = index.createWorkspace({ accountScope, directory })
      ledger.putControl('continuity-copy', copyKey, { id: workspace.projectWorkspaceId, locationVersion: workspace.locationVersion })
    }
  }
  const { projectWorkspaceId, directory, name } = workspace
  const folder = checkedFolder(index, workspace, isCancelled)
  folder.verify()
  const receiptKey = sha256(JSON.stringify([accountScope, projectWorkspaceId, bundle.id]))
  const receipt = ledger.getControl<ContinuityImportResult>('continuity-receipts', receiptKey)
  if (receipt) {
    const unavailableFiles: NonNullable<ContinuityImportResult['unavailableFiles']> = []
    for (const file of receipt.files) {
      const expected = bundle.files.find(item => item.path === file.originalPath)!
      const actual = folder.pathOf(file.path, 'read')
      const status = await lstat(actual).catch(error => {
        if (codeOf(error) !== 'ENOENT') throw error
      })
      if (!status) unavailableFiles.push({ path: file.path, reason: 'missing' })
      else if (!status.isFile() || status.size !== expected.bytes.length ||
          sha256(await readSavedProjectFile(actual, () => { folder.pathOf(file.path, 'read') })) !== expected.hash)
        unavailableFiles.push({ path: file.path, reason: 'changed' })
    }
    return { ...receipt, workspace: { projectWorkspaceId, directory, name }, ...(unavailableFiles.length ? { unavailableFiles } : {}) }
  }

  const files: ContinuityImportResult['files'] = []
  for (const file of bundle.files) {
    const path = await restoreMaterial(folder, file)
    files.push({ originalPath: file.path, path, version: 'disk:' + file.hash })
  }
  folder.verify()
  const conversation = index.createConversation({
    ...owner, projectWorkspaceId, title: bundle.source.title, creationKey: 'continuity:' + receiptKey, background: true,
  })
  const scope = { ...owner, projectWorkspaceId, conversationId: conversation.conversationId }
  const materialInfo = files.map(file => file.originalPath + ' → ' + file.path + ' (' + file.version + ')').join('\n')
  const history = rebindCitations(bundle.messages, files)
  const transcript = history.messages.map(message => message.role + ': ' + message.text).join('\n\n')
  const context = [
    bundle.brief && 'Imported writing brief\n\n' + bundle.brief,
    materialInfo && 'Imported materials (project-relative paths and saved versions)\n\n' + materialInfo,
    'Imported conversation\n\n' + transcript,
  ].filter(Boolean).join('\n\n')
  const resource = putConversationContext(ledger, scope, context, history)
  if (!index.listReferences(scope).some(item => item.purpose === PURPOSE && item.source.resourceId === resource.resourceId))
    index.attachReference(scope, {
      source: { kind: 'conversation-excerpt', ...resource },
      purpose: PURPOSE,
      scopeDescription: 'Imported conversation history and material versions',
      providerDisclosure: 'allowed-by-task-policy',
    })
  let briefConflict = false
  if (bundle.brief) {
    const current = index.getWorkspace(accountScope, projectWorkspaceId).brief ?? ''
    if (current) briefConflict = current !== bundle.brief
    else {
      try { index.saveWorkspaceBrief(accountScope, projectWorkspaceId, bundle.brief, '') }
      catch (error) {
        if (!(error instanceof Error) || !error.message.startsWith('REVISION_CONFLICT')) throw error
        briefConflict = index.getWorkspace(accountScope, projectWorkspaceId).brief !== bundle.brief
      }
    }
  }
  index.selectConversation(scope)
  const result = { workspace: { projectWorkspaceId, directory, name }, conversationId: scope.conversationId, files, briefConflict }
  ledger.putControl('continuity-receipts', receiptKey, result)
  return result
}
