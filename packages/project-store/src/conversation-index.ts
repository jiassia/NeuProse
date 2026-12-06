import { createHash, randomUUID } from 'node:crypto'
import {
  closeSync,
  existsSync,
  fsyncSync,
  mkdirSync,
  openSync,
  readFileSync,
  renameSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { basename, isAbsolute, join, relative, sep } from 'node:path'
import { canonicalPathKey } from './store.js'

export type DocumentKind = 'docs' | 'slides' | 'sheets' | 'markdown' | 'pdf' | 'latex'
export interface WorkspaceFact {
  passages?: { path: string; offset: number; endOffset?: number | null; paragraphs: number[]; revision: string; version: string }[]
  storyKind?: 'character' | 'relationship' | 'place' | 'event'
  storyOrder?: number
  label: string
  value: string
  appliesTo: string
  exceptions?: string
  revision: string
  source?: { path: string; version: string; anchor: string }
}
export interface ConversationScope {
  accountScope: string
  documentId: string
  conversationId: string
  workspaceId?: string
  projectWorkspaceId?: string
}
export interface ProjectReviewItem {
  id: string
  revision: string
  conversationId: string
  runId: string
  path: string
  version: string
  locationVersion: string
  before: string
  proposal: string
  reason: string
  status: 'pending' | 'applying' | 'accepted' | 'rejected' | 'restoring' | 'restored'
  replacement?: string
  resultVersion?: string
  snapshotId?: string
  origin?: { path: string; version: string; commentId: string; author: string; text: string; date?: string }
  restoredFromSnapshotId?: string
  restoreVersion?: string
}
export interface ProjectWorkspace {
  accountScope: string
  projectWorkspaceId: string
  name: string
  directory: string
  directoryIdentity?: string | undefined
  locationVersion?: string
  brief?: string
  writingStyles?: { revision: string; active: string; profiles: { name: string; rules: string }[] }
  facts?: WorkspaceFact[]
  reviewItems?: ProjectReviewItem[]
  createdAt: string
  updatedAt: string
}
export interface DocumentIdentity {
  accountScope: string
  documentId: string
  workspaceId: string
  kind: DocumentKind
  title: string
  lifecycle: 'untitled' | 'known' | 'missing' | 'pending-history-link'
  createdAt: string
  updatedAt: string
  historyLinkCandidateDocumentId?: string
}
export interface ConversationMetadata extends ConversationScope {
  sourceSelection?: { projectWorkspaceId: string; paths: string[] }
  title: string
  status: 'active' | 'archived' | 'deleting' | 'deleted'
  createdAt: string
  updatedAt: string

  titleEditedByUser?: boolean

  autoTitled?: boolean
  parentConversationId?: string
  branchThroughMessageId?: string
  currentSegmentId?: string
  deletionState?: 'pending-fence' | 'pending-purge' | 'deleted'
}
export const INITIAL_DOCUMENT_CONVERSATION = 'initial-conversation'
export interface ConversationSegment extends ConversationScope {
  segmentId: string
  storageHomeId: string
  sessionId?: string
  runtimeInstanceId?: string
  provisioningKey: string
  state: 'provisioning' | 'ready' | 'needs-reconciliation' | 'retired'
  rootOnly: true
}
export interface ContextReferenceRecord {
  referenceId: string
  ownerAccountScope: string
  target: ConversationScope
  source: {
    kind: 'document-snapshot' | 'conversation-excerpt' | 'shared-preference'
    resourceId: string
    contentHash: string
    version: string
  }
  purpose: string
  scopeDescription: string
  canRead: true
  canWrite: false
  providerDisclosure: 'allowed-by-task-policy' | 'requires-approval' | 'denied'
  status: 'active' | 'revoked' | 'expired'
  expiresAt?: string
}
export interface LegacyHistoryLink extends ConversationScope {
  resourceId: string
  sourceHash: string
  linkedAt: string
  readOnly: true
}
export interface WorkflowTargetMetadata {
  accountScope: string
  workflowId: string
  targetCreationKey: string
  source: ConversationScope
  target: ConversationScope
  targetWorkspaceId: string
  targetKind: DocumentKind
  sourceResourceIds: string[]
  userIntentEvidenceRef: string
  state: 'created' | 'running' | 'completed' | 'partial' | 'cancelled' | 'failed'
  receiptIds: string[]
}
interface IndexState {
  version: 1
  revision: number
  documents: Record<string, DocumentIdentity>
  locations: Record<string, string>
  locationEvidence: Record<string, string>
  documentCreations: Record<string, { digest: string; documentId: string }>
  conversations: Record<string, ConversationMetadata>
  creations: Record<string, { digest: string; conversationId: string }>
  selected: Record<string, string>
  segments: Record<string, ConversationSegment>
  references: Record<string, ContextReferenceRecord>
  legacy: Record<string, LegacyHistoryLink>
  workflows: Record<string, { digest: string; target: WorkflowTargetMetadata }>
  projectWorkspaces: Record<string, ProjectWorkspace>
  workspaceDocuments: Record<string, true>
  workspaceConversations: Record<string, string>
  documentConversations: Record<string, true>
}
const fresh = (): IndexState => ({
  version: 1,
  revision: 0,
  documents: {},
  locations: {},
  locationEvidence: {},
  documentCreations: {},
  conversations: {},
  creations: {},
  selected: {},
  segments: {},
  references: {},
  legacy: {},
  workflows: {},
  projectWorkspaces: {},
  workspaceDocuments: {},
  workspaceConversations: {},
  documentConversations: {},
})
const clone = <T>(value: T): T => structuredClone(value)
const key = (...parts: string[]) => JSON.stringify(parts)
const digest = (value: unknown) => createHash('sha256').update(JSON.stringify(value)).digest('hex')
function text(value: unknown, label: string, max = 512): asserts value is string {
  if (typeof value !== 'string' || !value.trim() || value.length > max || value.includes('\0'))
    throw new Error(`INVALID_${label}`)
}
function scopeFields(scope: ConversationScope): void {
  text(scope.accountScope, 'ACCOUNT')
  text(scope.documentId, 'DOCUMENT')
  text(scope.conversationId, 'CONVERSATION')
  if (scope.workspaceId !== undefined) text(scope.workspaceId, 'WORKSPACE')
  if (scope.projectWorkspaceId !== undefined) text(scope.projectWorkspaceId, 'PROJECT_WORKSPACE')
}
function documentOf(state: IndexState, accountScope: string, documentId: string): DocumentIdentity {
  text(accountScope, 'ACCOUNT')
  text(documentId, 'DOCUMENT')
  const doc = state.documents[key(accountScope, documentId)]
  if (!doc) throw new Error('DOCUMENT_NOT_FOUND')
  return doc
}
function workspaceOf(
  state: IndexState,
  accountScope: string,
  projectWorkspaceId: string,
): ProjectWorkspace {
  text(accountScope, 'ACCOUNT')
  text(projectWorkspaceId, 'PROJECT_WORKSPACE')
  const workspace = state.projectWorkspaces[key(accountScope, projectWorkspaceId)]
  if (!workspace) throw new Error('PROJECT_WORKSPACE_NOT_FOUND')
  return workspace
}
function workspaceDirectory(directory: string): string {
  text(directory, 'DIRECTORY', 32768)
  if (!isAbsolute(directory)) throw new Error('INVALID_PROJECT_WORKSPACE_DIRECTORY')
  const path = canonicalPathKey(directory)
  if (!statSync(path, { throwIfNoEntry: false })?.isDirectory())
    throw new Error('INVALID_PROJECT_WORKSPACE_DIRECTORY')
  return path
}
function workspaceAt(
  state: IndexState,
  accountScope: string,
  directory: string,
): ProjectWorkspace | undefined {
  const compare =
    process.platform === 'win32' ? (path: string) => path.toLowerCase() : (path: string) => path
  const matches = Object.values(state.projectWorkspaces).filter(
    (workspace) =>
      workspace.accountScope === accountScope &&
      compare(workspace.directory) === compare(directory),
  )
  const identity = fileIdentityEvidence(directory, true)
  return matches.find(item => identity && item.directoryIdentity === identity) ?? matches.at(-1)
}
function fileIdentityEvidence(location: string | undefined, directory = false): string | undefined {
  if (!location) return undefined
  try {
    const stat = statSync(location, { bigint: true })
    if (!(directory ? stat.isDirectory() : stat.isFile()) || stat.ino === 0n) return undefined
    return JSON.stringify([String(stat.dev), String(stat.ino), String(stat.birthtimeNs)])
  } catch {
    return undefined
  }
}
function accessibleConversation(
  state: IndexState,
  scope: ConversationScope,
): ConversationMetadata | undefined {
  const result = state.conversations[key(scope.accountScope, scope.conversationId)]
  if (!result || result.status === 'deleted') return undefined
  const doc = state.documents[key(scope.accountScope, scope.documentId)]
  if (!doc || (scope.workspaceId !== undefined && scope.workspaceId !== doc.workspaceId))
    return undefined
  const { accountScope, documentId, conversationId, projectWorkspaceId } = scope
  if (projectWorkspaceId !== undefined) {
    return state.workspaceDocuments[key(accountScope, projectWorkspaceId, documentId)] &&
      state.workspaceConversations[key(accountScope, conversationId)] === projectWorkspaceId
      ? result
      : undefined
  }
  if (
    result.documentId === documentId ||
    state.documentConversations[key(accountScope, documentId, conversationId)]
  )
    return result
  return undefined
}
function conversationOf(state: IndexState, scope: ConversationScope): ConversationMetadata {
  scopeFields(scope)
  const conversation = accessibleConversation(state, scope)
  if (!conversation) throw new Error('CONVERSATION_NOT_FOUND')
  return conversation
}
function ownerScope(conversation: ConversationMetadata): ConversationScope {
  const { accountScope, documentId, conversationId } = conversation
  return { accountScope, documentId, conversationId }
}

export class ConversationIndex {
  private readonly file: string
  private readonly lock: string
  constructor(readonly directory: string) {
    mkdirSync(directory, { recursive: true })
    this.file = join(directory, 'conversation-index.v1.json')
    this.lock = join(directory, 'conversation-index.lock')
    this.read()
  }
  private read(): IndexState {
    if (!existsSync(this.file)) return fresh()
    const bytes = readFileSync(this.file)
    if (bytes.length > 32 * 1024 * 1024) throw new Error('CONVERSATION_INDEX_TOO_LARGE')
    const state = JSON.parse(bytes.toString('utf8')) as IndexState
    if (
      state.version !== 1 ||
      !Number.isSafeInteger(state.revision) ||
      !state.documents ||
      !state.locations ||
      !state.documentCreations ||
      !state.conversations ||
      !state.creations ||
      !state.selected ||
      !state.segments ||
      !state.references ||
      !state.legacy
    )
      throw new Error('CONVERSATION_INDEX_CORRUPT')
    state.workflows ??= {}
    state.locationEvidence ??= {}
    state.projectWorkspaces ??= {}
    state.workspaceDocuments ??= {}
    state.workspaceConversations ??= {}
    state.documentConversations ??= {}
    return state
  }
  private mutate<T>(operation: (state: IndexState) => T): T {
    let fd: number
    try {
      fd = openSync(this.lock, 'wx')
    } catch {
      throw new Error('CONVERSATION_INDEX_LOCKED')
    }
    const temp = `${this.file}.${randomUUID()}.tmp`
    try {
      writeFileSync(fd, JSON.stringify({ pid: process.pid, createdAt: new Date().toISOString() }))
      fsyncSync(fd)
      const state = this.read()
      const result = operation(state)
      state.revision++
      const snapshot = JSON.stringify(state)
      if (Buffer.byteLength(snapshot) > 32 * 1024 * 1024)
        throw new Error('CONVERSATION_INDEX_TOO_LARGE')
      const output = openSync(temp, 'wx', 0o600)
      try {
        writeFileSync(output, snapshot)
        fsyncSync(output)
      } finally {
        closeSync(output)
      }
      const delays = [10, 25, 50, 100, 150, 250]
      for (let attempt = 0; ; attempt++) {
        try { renameSync(temp, this.file); break } catch (error) {
          const code = (error as NodeJS.ErrnoException).code
          if (process.platform !== 'win32' || (code !== 'EPERM' && code !== 'EBUSY') || attempt >= delays.length) throw error
          Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, delays[attempt]!)
        }
      }
      return clone(result)
    } finally {
      closeSync(fd)
      if (existsSync(temp)) unlinkSync(temp)
      unlinkSync(this.lock)
    }
  }

  recoverAbandonedLock(): boolean {
    if (!existsSync(this.lock)) return false
    const owner = JSON.parse(readFileSync(this.lock, 'utf8')) as { pid: number }
    if (!Number.isInteger(owner.pid) || owner.pid < 1)
      throw new Error('CONVERSATION_INDEX_LOCK_UNKNOWN')
    try {
      process.kill(owner.pid, 0)
      throw new Error('CONVERSATION_INDEX_LOCKED')
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'ESRCH') throw error
    }
    unlinkSync(this.lock)
    return true
  }
  openDocument(input: {
    accountScope: string
    kind: DocumentKind
    title: string
    creationKey: string
    location?: string
    copy?: boolean
    adoptSavedLocation?: boolean
  }): DocumentIdentity {
    text(input.accountScope, 'ACCOUNT')
    text(input.title, 'TITLE')
    text(input.creationKey, 'CREATION_KEY')
    if (!['docs', 'slides', 'sheets', 'markdown', 'pdf', 'latex'].includes(input.kind))
      throw new Error('INVALID_DOCUMENT_KIND')
    if (input.location !== undefined) text(input.location, 'LOCATION', 32768)
    const location = input.location ? canonicalPathKey(input.location) : undefined
    const evidence = fileIdentityEvidence(location)
    const creation = key(input.accountScope, input.creationKey)
    const requestDigest = digest({
      kind: input.kind,
      title: input.title,
      location,
      copy: input.copy === true,
    })
    return this.mutate((state) => {
      const previous = state.documentCreations[creation]
      if (previous) {
        if (previous.digest !== requestDigest) throw new Error('IDEMPOTENCY_CONFLICT')
        return documentOf(state, input.accountScope, previous.documentId)
      }
      const existing =
        location && !input.copy ? state.locations[key(input.accountScope, location)] : undefined
      const locationKey = location ? key(input.accountScope, location) : undefined
      const ambiguousReplacement =
        existing &&
        locationKey &&
        evidence &&
        state.locationEvidence[locationKey] &&
        state.locationEvidence[locationKey] !== evidence && !input.adoptSavedLocation
      if (existing && !ambiguousReplacement) {
        const doc = documentOf(state, input.accountScope, existing)
        if (doc.kind !== input.kind) throw new Error('DOCUMENT_KIND_CONFLICT')
        if (input.adoptSavedLocation && locationKey && evidence) {
          state.locationEvidence[locationKey] = evidence
          doc.title = input.title
          doc.updatedAt = new Date().toISOString()
        }
        state.documentCreations[creation] = { digest: requestDigest, documentId: doc.documentId }
        return doc
      }
      if (location && input.copy && state.locations[key(input.accountScope, location)])
        throw new Error('COPY_LOCATION_CONFLICT')
      const now = new Date().toISOString()
      const doc: DocumentIdentity = {
        accountScope: input.accountScope,
        documentId: randomUUID(),
        workspaceId: randomUUID(),
        kind: input.kind,
        title: input.title,
        lifecycle: location ? 'known' : 'untitled',
        createdAt: now,
        updatedAt: now,
      }
      if (ambiguousReplacement) {
        doc.lifecycle = 'pending-history-link'
        doc.historyLinkCandidateDocumentId = existing
      }
      state.documents[key(doc.accountScope, doc.documentId)] = doc
      if (location) {
        state.locations[key(input.accountScope, location)] = doc.documentId
        if (evidence) state.locationEvidence[key(input.accountScope, location)] = evidence
      }
      state.documentCreations[creation] = { digest: requestDigest, documentId: doc.documentId }
      return doc
    })
  }
  getDocument(accountScope: string, documentId: string): DocumentIdentity {
    return clone(documentOf(this.read(), accountScope, documentId))
  }

  listWorkspaces(accountScope: string): ProjectWorkspace[] {
    text(accountScope, 'ACCOUNT')
    return clone(
      Object.values(this.read().projectWorkspaces)
        .filter((workspace) => workspace.accountScope === accountScope)
        .sort(
          (a, b) =>
            a.name.localeCompare(b.name) ||
            a.projectWorkspaceId.localeCompare(b.projectWorkspaceId),
        ),
    )
  }

  getWorkspace(accountScope: string, projectWorkspaceId: string): ProjectWorkspace {
    return clone(workspaceOf(this.read(), accountScope, projectWorkspaceId))
  }

  activeWorkspace(accountScope: string): ProjectWorkspace | undefined {
    const state = this.read()
    const id = state.selected[key(accountScope, 'active-folder')]
    return id ? clone(workspaceOf(state, accountScope, id)) : undefined
  }

  selectWorkspace(accountScope: string, id?: string): void {
    this.mutate((state) => {
      const selection = key(accountScope, 'active-folder')
      if (id) state.selected[selection] = workspaceOf(state, accountScope, id).projectWorkspaceId
      else delete state.selected[selection]
    })
  }

  updateWritingStyle(accountScope: string, id: string, previous: string, action: 'save' | 'activate' | 'remove', name: string, rules?: string): void {
    if (!['save', 'activate', 'remove'].includes(action) || name.length > 80 || name.includes('\0') ||
        (action !== 'activate' && !name.trim()) || (action === 'save' && (!rules?.trim() || rules.length > 3000 || rules.includes('\0'))))
      throw new Error('INVALID_WRITING_STYLE')
    this.mutate(state => {
      const folder = workspaceOf(state, accountScope, id)
      const next = folder.writingStyles ?? { revision: '', active: '', profiles: [] as { name: string; rules: string }[] }
      if (next.revision !== previous) throw new Error('REVISION_CONFLICT')
      const index = next.profiles.findIndex(style => style.name === name)
      if (action === 'save') {
        if (index < 0 && next.profiles.length >= 12) throw new Error('PAYLOAD_LIMIT')
        const style = { name, rules: rules! }
        if (index < 0) next.profiles.push(style)
        else next.profiles[index] = style
        next.active = name
      } else if (action === 'activate') {
        if (name && index < 0) throw new Error('UNKNOWN_WRITING_STYLE')
        next.active = name
      } else {
        if (index < 0) throw new Error('UNKNOWN_WRITING_STYLE')
        next.profiles.splice(index, 1)
        if (next.active === name) next.active = ''
      }
      folder.writingStyles = { ...next, revision: randomUUID() }
      folder.updatedAt = new Date().toISOString()
    })
  }

  saveWorkspaceBrief(accountScope: string, id: string, brief: string, previous: string): void {
    if (typeof brief !== 'string' || brief.length > 6000 || brief.includes('\0')) throw new Error('INVALID_WORKSPACE_BRIEF')
    this.mutate(state => {
      const folder = workspaceOf(state, accountScope, id)
      if ((folder.brief ?? '') !== previous) throw new Error('REVISION_CONFLICT: 写作要求已在另一个窗口更新。')
      folder.brief = brief
      folder.updatedAt = new Date().toISOString()
    })
  }

  putWorkspaceReview(accountScope: string, workspaceId: string, item: ProjectReviewItem, previous?: string,
    advanceUnchangedExcerpts?: ReadonlySet<string>): ProjectReviewItem {
    return this.mutate(state => {
      const folder = workspaceOf(state, accountScope, workspaceId)
      const items = folder.reviewItems ??= []
      const pos = items.findIndex(existing => existing.id === item.id)
      if (items[pos]?.revision !== previous)
        throw new Error('REVISION_CONFLICT: 审阅项已更新，请重新查看。')
      const saved = { ...clone(item), revision: randomUUID() }
      if (pos < 0) items.push(saved)
      else items[pos] = saved
      if (saved.status === 'accepted' && saved.resultVersion && advanceUnchangedExcerpts?.size) {
        for (const pending of items) {
          if (pending.status === 'pending' && pending.conversationId === saved.conversationId && pending.path === saved.path &&
              pending.version === saved.version && advanceUnchangedExcerpts.has(pending.id)) {
            pending.version = saved.resultVersion
            pending.revision = randomUUID()
          }
        }
      }
      return clone(saved)
    })
  }

  updateWorkspaceFact(accountScope: string, id: string, label: string, previous: string,
    change?: Pick<WorkspaceFact, 'value' | 'appliesTo' | 'source' | 'exceptions' | 'storyKind' | 'storyOrder'>,
    newLabel?: string): void {
    const nextLabel = newLabel === undefined ? label : newLabel.trim().normalize('NFC')
    if (!nextLabel || nextLabel.length > 120 || nextLabel.includes('\0')) throw new Error('INVALID_WORKSPACE_FACT')
    if (change?.storyKind && !['character', 'relationship', 'place', 'event'].includes(change.storyKind)) throw new Error('INVALID_WORKSPACE_FACT')
    if (change?.storyOrder !== undefined && (change.storyKind !== 'event' || !Number.isSafeInteger(change.storyOrder) || change.storyOrder < 1 || change.storyOrder > 1_000_000)) throw new Error('INVALID_WORKSPACE_FACT')
    if (!label.trim() || label.length > 120 || label.includes('\0') ||
        (change && (!change.value.trim() || change.value.length > 600 || change.appliesTo.length > 240 ||
         (change.exceptions?.length ?? 0) > 6000 || [change.value, change.appliesTo, change.exceptions ?? ''].some(text => text.includes('\0'))))) throw new Error('INVALID_WORKSPACE_FACT')
    this.mutate(state => {
      const folder = workspaceOf(state, accountScope, id)
      const facts = folder.facts ??= []
      const index = facts.findIndex(item => item.label === label)
      if ((facts[index]?.revision ?? '') !== previous) throw new Error('REVISION_CONFLICT: 事实卡已更新，请重新核对。')
      if (newLabel !== undefined) {
        if (facts[index]?.storyKind !== 'character' || change?.storyKind !== 'character') throw new Error('INVALID_WORKSPACE_FACT')
        if (facts.some((item, i) => i !== index && item.label === nextLabel)) throw new Error('REVISION_CONFLICT: 名称已被其他卡片使用。')
      }
      if (change) {
        if (index < 0 && facts.length >= 40) throw new Error('PAYLOAD_LIMIT: 工作区最多保存 40 张事实卡。')
        const item = { ...clone(change), label: nextLabel, revision: randomUUID(), ...(facts[index]?.passages ? { passages: facts[index]!.passages } : {}) }
        if (index < 0) facts.push(item)
        else facts[index] = item
      } else if (index >= 0) facts.splice(index, 1)
      folder.updatedAt = new Date().toISOString()
    })
  }

  recordFactPassages(accountScope: string, id: string, label: string, passage: NonNullable<WorkspaceFact['passages']>[number]): void {
    this.mutate(state => {
      const fact = workspaceOf(state, accountScope, id).facts?.find(item => item.label === label)
      if (!fact || fact.revision !== passage.revision) throw new Error('REVISION_CONFLICT: 事实卡已更新，请重新核对。')
      const previous = fact.passages ?? []
      const kept = previous.flatMap(item => {
        if (item.path !== passage.path) return [item]
        if (passage.endOffset === undefined) return item.offset === passage.offset ? [] : [item]
        const end = passage.endOffset ?? Infinity
        const paragraphs = item.paragraphs.filter(line => line <= passage.offset || line > end)
        return paragraphs.length ? [{ ...item, paragraphs, offset: paragraphs[0]! - 1 }] : []
      })
      if (passage.paragraphs.length) kept.push(clone(passage))
      if (kept.length > 160) throw new Error('PAYLOAD_LIMIT: 事实卡关联的稿件范围已达上限。')
      fact.passages = kept
    })
  }

  // Retain the original conversation, segments and message storage. Only associate
  // unambiguous single-document histories after the user has chosen a folder.
  linkFolderHistories(workspace: ProjectWorkspace, hasRuntimeHistory?: (scope: ConversationScope & { workspaceId: string }) => boolean): void {
    this.mutate((state) => {
      const { accountScope, projectWorkspaceId, directory } = workspaceOf(state, workspace.accountScope, workspace.projectWorkspaceId)
      const eligible = new Set<string>()
      const ambiguous = new Set<string>()
      const roots = Object.values(state.projectWorkspaces).filter(item => item.accountScope === accountScope)
      for (const [location, documentId] of Object.entries(state.locations)) {
        const [account, path] = JSON.parse(location) as [string, string]
        if (account !== accountScope) continue
        const canonical = canonicalPathKey(path)
        const rel = relative(directory, canonical)
        const multipleRoots = roots.some(other => {
          if (other.projectWorkspaceId === projectWorkspaceId) return false
          const fromOther = relative(other.directory, canonical)
          return fromOther !== '..' && !fromOther.startsWith('..' + sep) && !isAbsolute(fromOther)
        })
        const evidence = fileIdentityEvidence(path)
        if (multipleRoots || !rel || rel === '..' || rel.startsWith('..' + sep) || isAbsolute(rel) ||
            !evidence || state.locationEvidence[location] !== evidence) ambiguous.add(documentId)
        else eligible.add(documentId)
      }
      const sharedThreads = new Set(Object.keys(state.documentConversations).map((entry) => JSON.parse(entry)[2] as string))
      const retainedThreads = new Set([
        ...Object.values(state.legacy).filter(link => link.accountScope === accountScope).map(link => link.conversationId),
        ...Object.values(state.references).filter(ref => ref.target.accountScope === accountScope).map(ref => ref.target.conversationId),
      ])
      for (const thread of Object.values(state.conversations)) {
        if (thread.accountScope !== accountScope || thread.status === 'deleted' || thread.status === 'deleting' ||
            !eligible.has(thread.documentId) || ambiguous.has(thread.documentId) || sharedThreads.has(thread.conversationId)) continue
        const owner = key(accountScope, thread.conversationId)
        if (state.workspaceConversations[owner]) continue
        const initial = state.creations[key(accountScope, thread.documentId, INITIAL_DOCUMENT_CONVERSATION)]?.conversationId
        // Opening an editor can provision an empty session before any user activity.
        if (initial === thread.conversationId && thread.status === 'active' && !thread.titleEditedByUser && !thread.autoTitled &&
          !retainedThreads.has(thread.conversationId) && !hasRuntimeHistory?.({ ...ownerScope(thread),
            workspaceId: documentOf(state, accountScope, thread.documentId).workspaceId })) continue
        state.workspaceDocuments[key(accountScope, projectWorkspaceId, thread.documentId)] = true
        state.workspaceConversations[owner] = projectWorkspaceId
      }
    })
  }

  pendingFolderHistories(accountScope: string, projectWorkspaceId: string,
    hasRuntimeHistory?: (scope: ConversationScope & { workspaceId: string }) => boolean,
  ): { conversationId: string; documentId: string; title: string; paths: string[] }[] {
    const state = this.read()
    const folder = workspaceOf(state, accountScope, projectWorkspaceId)
    const otherRoots = Object.values(state.projectWorkspaces)
      .filter(root => root.accountScope === accountScope && root.projectWorkspaceId !== projectWorkspaceId)
    if (!otherRoots.length) return []
    const within = (root: string, path: string) => {
      const rel = relative(root, path)
      return rel && rel !== '..' && !rel.startsWith('..' + sep) && !isAbsolute(rel) ? rel : undefined
    }
    const pendingPaths = new Map<string, string[]>()
    for (const [location, documentId] of Object.entries(state.locations)) {
      const [account, path] = JSON.parse(location) as [string, string]
      if (account !== accountScope) continue
      const inFolder = within(folder.directory, path)
      if (!inFolder || !otherRoots.some(root => within(root.directory, path))) continue
      // Recorded paths identify which workspaces can display the pending history.
      // They grant no access to a file and remain useful if the file disappeared.
      const historicDocumentId = state.documents[key(accountScope, documentId)]?.historyLinkCandidateDocumentId ?? documentId
      const paths = pendingPaths.get(historicDocumentId) ?? []
      paths.push(inFolder)
      pendingPaths.set(historicDocumentId, paths)
    }
    const retainedThreads = new Set([
      ...Object.values(state.legacy).filter(link => link.accountScope === accountScope).map(link => link.conversationId),
      ...Object.values(state.references).filter(ref => ref.target.accountScope === accountScope).map(ref => ref.target.conversationId),
    ])
    return Object.values(state.conversations).flatMap(thread => {
      const { conversationId, documentId, title } = thread
      const paths = pendingPaths.get(documentId)
      if (thread.accountScope !== accountScope || thread.status !== 'active' || !paths ||
          state.workspaceConversations[key(accountScope, conversationId)]) return []
      const initial = state.creations[key(accountScope, documentId, INITIAL_DOCUMENT_CONVERSATION)]?.conversationId
      if (initial === conversationId && !thread.titleEditedByUser && !thread.autoTitled && !retainedThreads.has(conversationId) &&
          !hasRuntimeHistory?.({ ...ownerScope(thread), workspaceId: documentOf(state, accountScope, documentId).workspaceId })) return []
      return [{ conversationId, documentId, title, paths }]
    })
  }

  taskDirectory(accountScope: string, id: string, version: string | undefined): string {
    const workspace = this.getWorkspace(accountScope, id)
    if (!version || version !== workspace.locationVersion ||
        !this.directoryAvailable(workspace))
      throw new Error('WORKSPACE_UNAVAILABLE: 工作区目录已移动或无法确认，请重新打开文件夹。')
    return workspace.directory
  }

  directoryAvailable(workspace: ProjectWorkspace): boolean {
    return !!workspace.directoryIdentity && workspace.directoryIdentity === fileIdentityEvidence(workspace.directory, true)
  }

  createWorkspace(input: { accountScope: string; directory: string }): ProjectWorkspace {
    text(input.accountScope, 'ACCOUNT')
    const directory = workspaceDirectory(input.directory)
    const directoryIdentity = fileIdentityEvidence(directory, true)
    return this.mutate((state) => {
      const existing = workspaceAt(state, input.accountScope, directory)
      if (existing && (!existing.directoryIdentity || existing.directoryIdentity === directoryIdentity)) {
        existing.directoryIdentity = directoryIdentity
        existing.locationVersion ??= randomUUID()
        return existing
      }
      const moved = directoryIdentity && Object.values(state.projectWorkspaces).find((item) =>
        item.accountScope === input.accountScope && item.directoryIdentity === directoryIdentity)
      if (moved) {
        moved.directory = directory
        moved.locationVersion = randomUUID()
        moved.updatedAt = new Date().toISOString()
        return moved
      }
      const now = new Date().toISOString()
      const workspace: ProjectWorkspace = {
        accountScope: input.accountScope,
        projectWorkspaceId: randomUUID(),
        name: basename(directory) || directory,
        directory,
        directoryIdentity,
        locationVersion: randomUUID(),
        createdAt: now,
        updatedAt: now,
      }
      state.projectWorkspaces[key(input.accountScope, workspace.projectWorkspaceId)] = workspace
      return workspace
    })
  }

  relinkWorkspace(input: {
    accountScope: string
    projectWorkspaceId: string
    directory: string
  }): ProjectWorkspace {
    const directory = workspaceDirectory(input.directory)
    return this.mutate((state) => {
      const workspace = workspaceOf(state, input.accountScope, input.projectWorkspaceId)
      const existing = workspaceAt(state, input.accountScope, directory)
      if (existing && existing.projectWorkspaceId !== workspace.projectWorkspaceId)
        throw new Error('PROJECT_WORKSPACE_DIRECTORY_CONFLICT')
      const identity = fileIdentityEvidence(directory, true)
      if (workspace.directory !== directory || workspace.directoryIdentity !== identity || !workspace.locationVersion) {
        workspace.directory = directory
        workspace.directoryIdentity = identity
        workspace.locationVersion = randomUUID()
        workspace.updatedAt = new Date().toISOString()
      }
      return workspace
    })
  }

  listDocumentWorkspaces(accountScope: string, documentId: string): ProjectWorkspace[] {
    const state = this.read()
    documentOf(state, accountScope, documentId)
    return clone(
      Object.values(state.projectWorkspaces)
        .filter(
          (workspace) =>
            workspace.accountScope === accountScope &&
            state.workspaceDocuments[key(accountScope, workspace.projectWorkspaceId, documentId)],
        )
        .sort(
          (a, b) =>
            a.name.localeCompare(b.name) ||
            a.projectWorkspaceId.localeCompare(b.projectWorkspaceId),
        ),
    )
  }

  associateDocumentWorkspace(input: {
    accountScope: string
    documentId: string
    projectWorkspaceId: string
  }): ProjectWorkspace {
    const { accountScope, documentId, projectWorkspaceId } = input
    return this.mutate((state) => {
      const workspace = workspaceOf(state, accountScope, projectWorkspaceId)
      documentOf(state, accountScope, documentId)
      state.workspaceDocuments[key(accountScope, projectWorkspaceId, documentId)] = true
      return workspace
    })
  }

  associateConversation(input: {
    scope: ConversationScope
    documentId: string
    projectWorkspaceId?: string
  }): ConversationMetadata {
    const { scope, documentId, projectWorkspaceId } = input
    return this.mutate((state) => {
      const conversation = conversationOf(state, scope)
      const { accountScope, conversationId } = conversation
      documentOf(state, accountScope, documentId)
      if (conversation.status === 'deleting') throw new Error('CONVERSATION_DELETING')
      if (projectWorkspaceId !== undefined) {
        workspaceOf(state, accountScope, projectWorkspaceId)
        const conversationKey = key(accountScope, conversationId)
        const existingWorkspace = state.workspaceConversations[conversationKey]
        if (existingWorkspace !== undefined && existingWorkspace !== projectWorkspaceId)
          throw new Error('CONVERSATION_PROJECT_WORKSPACE_CONFLICT')
        state.workspaceDocuments[key(accountScope, projectWorkspaceId, documentId)] = true
        state.workspaceConversations[conversationKey] = projectWorkspaceId
      }
      if (documentId !== conversation.documentId) {
        state.documentConversations[key(accountScope, documentId, conversationId)] = true
      }
      return conversation
    })
  }

  bindLocation(input: {
    accountScope: string
    documentId: string
    location: string
    title?: string
    previousLocation?: string
  }): DocumentIdentity {
    text(input.location, 'LOCATION', 32768)
    if (input.title !== undefined) text(input.title, 'TITLE')
    return this.mutate((state) => {
      const doc = documentOf(state, input.accountScope, input.documentId)
      const location = key(input.accountScope, canonicalPathKey(input.location))
      if (state.locations[location] && state.locations[location] !== doc.documentId)
        throw new Error('DOCUMENT_LOCATION_CONFLICT')
      if (input.previousLocation) {
        const previous = key(input.accountScope, canonicalPathKey(input.previousLocation))
        if (state.locations[previous] === doc.documentId) {
          delete state.locations[previous]
          delete state.locationEvidence[previous]
        }
      }
      state.locations[location] = doc.documentId
      const evidence = fileIdentityEvidence(input.location)
      if (evidence) state.locationEvidence[location] = evidence
      doc.lifecycle = 'known'
      doc.updatedAt = new Date().toISOString()
      if (input.title) doc.title = input.title
      return doc
    })
  }
  createConversation(input: {
    accountScope: string
    documentId: string
    title: string
    creationKey: string
    parentConversationId?: string
    branchThroughMessageId?: string
    projectWorkspaceId?: string
    background?: boolean
    sourcePaths?: string[]
  }): ConversationMetadata {
    text(input.title, 'TITLE')
    text(input.creationKey, 'CREATION_KEY')
    const sourceSelection = input.sourcePaths && input.projectWorkspaceId
      ? { projectWorkspaceId: input.projectWorkspaceId, paths: [...new Set(input.sourcePaths)].sort() } : undefined
    if (input.sourcePaths && (!sourceSelection || !sourceSelection.paths.length || sourceSelection.paths.length > 20 ||
        input.parentConversationId || sourceSelection.paths.some(path => typeof path !== 'string' || path.length > 4096 ||
          path.includes('\0') || /[:\\]/.test(path) || path.split('/').some(part => !part || part.startsWith('.') || part.startsWith('~$') || part === 'node_modules'))))
      throw new Error('INVALID_SOURCE_SELECTION')
    if (input.parentConversationId !== undefined) text(input.parentConversationId, 'PARENT')
    if (input.branchThroughMessageId !== undefined) text(input.branchThroughMessageId, 'MESSAGE')
    return this.mutate((state) => {
      documentOf(state, input.accountScope, input.documentId)
      if (input.projectWorkspaceId !== undefined)
        workspaceOf(state, input.accountScope, input.projectWorkspaceId)
      const creation = key(input.accountScope, input.documentId, input.creationKey)
      const requestDigest = digest({
        title: input.title,
        ...(sourceSelection ? { sourceSelection } : {}),
        ...(input.background ? { background: true } : {}),
        parent: input.parentConversationId ?? null,
        through: input.branchThroughMessageId ?? null,
        ...(input.projectWorkspaceId !== undefined
          ? { projectWorkspaceId: input.projectWorkspaceId }
          : {}),
      })
      const previous = state.creations[creation]
      if (previous) {
        if (previous.digest !== requestDigest) throw new Error('IDEMPOTENCY_CONFLICT')
        return conversationOf(state, { ...input, conversationId: previous.conversationId })
      }
      if (input.parentConversationId) {
        conversationOf(state, { ...input, conversationId: input.parentConversationId })
        if (!input.branchThroughMessageId) throw new Error('BRANCH_MESSAGE_REQUIRED')
      } else if (input.branchThroughMessageId) throw new Error('BRANCH_PARENT_REQUIRED')
      const now = new Date().toISOString()
      const conversation: ConversationMetadata = {
        accountScope: input.accountScope,
        documentId: input.documentId,
        conversationId: randomUUID(),
        title: input.title,
        status: 'active',
        createdAt: now,
        updatedAt: now,
      }
      if (sourceSelection) conversation.sourceSelection = sourceSelection
      if (input.parentConversationId) conversation.parentConversationId = input.parentConversationId
      if (input.branchThroughMessageId)
        conversation.branchThroughMessageId = input.branchThroughMessageId
      state.conversations[key(input.accountScope, conversation.conversationId)] = conversation
      if (input.projectWorkspaceId !== undefined) {
        state.workspaceDocuments[
          key(input.accountScope, input.projectWorkspaceId, input.documentId)
        ] = true
        state.workspaceConversations[key(input.accountScope, conversation.conversationId)] =
          input.projectWorkspaceId
        if (!input.background) state.selected[key(input.accountScope, 'folder-thread', input.projectWorkspaceId)] =
          conversation.conversationId
      }
      state.creations[creation] = {
        digest: requestDigest,
        conversationId: conversation.conversationId,
      }
      if (!input.background) state.selected[key(input.accountScope, input.documentId)] = conversation.conversationId
      return conversation
    })
  }
  listConversations(input: {
    accountScope: string
    documentId: string
    projectWorkspaceId?: string
    includeArchived?: boolean
    titleQuery?: string
    cursor?: string
    limit?: number
  }): { items: ConversationMetadata[]; nextCursor?: string; selectedConversationId?: string; workspaceByConversationId?: Record<string, string> } {
    const state = this.read()
    const { accountScope, documentId, projectWorkspaceId } = input
    documentOf(state, accountScope, documentId)
    if (projectWorkspaceId !== undefined) {
      workspaceOf(state, accountScope, projectWorkspaceId)
      if (!state.workspaceDocuments[key(accountScope, projectWorkspaceId, documentId)])
        throw new Error('DOCUMENT_NOT_IN_PROJECT_WORKSPACE')
    }
    const limit = input.limit ?? 50
    if (!Number.isSafeInteger(limit) || limit < 1 || limit > 200)
      throw new Error('INVALID_PAGE_LIMIT')
    const query = input.titleQuery?.toLocaleLowerCase() ?? ''
    const items = Object.values(state.conversations)
      .filter(
        (c) =>
          c.accountScope === accountScope &&
          (projectWorkspaceId !== undefined
            ? state.workspaceConversations[key(accountScope, c.conversationId)] ===
              projectWorkspaceId
            : c.documentId === documentId ||
              state.documentConversations[key(accountScope, documentId, c.conversationId)]) &&
          c.status !== 'deleted' &&
          (input.includeArchived || c.status !== 'archived') &&
          c.title.toLocaleLowerCase().includes(query),
      )
      .sort(
        (a, b) =>
          b.updatedAt.localeCompare(a.updatedAt) ||
          a.conversationId.localeCompare(b.conversationId),
      )
    const listScope = digest({
      accountScope,
      documentId,
      projectWorkspaceId,
      includeArchived: input.includeArchived === true,
      query,
    })
    let offset = 0
    if (input.cursor) {
      let cursor: { scope: string; revision: number; offset: number }
      try {
        cursor = JSON.parse(Buffer.from(input.cursor, 'base64url').toString('utf8'))
      } catch {
        throw new Error('INVALID_CURSOR')
      }
      if (cursor.scope !== listScope) throw new Error('CURSOR_SCOPE_MISMATCH')
      if (cursor.revision !== state.revision) throw new Error('CURSOR_EXPIRED')
      if (!Number.isSafeInteger(cursor.offset) || cursor.offset < 0)
        throw new Error('INVALID_CURSOR')
      offset = cursor.offset
    }
    const page = clone(items.slice(offset, offset + limit))
    const nextCursor =
      offset + limit < items.length
        ? Buffer.from(
            JSON.stringify({
              scope: listScope,
              revision: state.revision,
              offset: offset + limit,
            }),
          ).toString('base64url')
        : undefined
    const currentSelection = state.selected[key(accountScope, documentId)]
    const selectedConversationId =
      projectWorkspaceId === undefined
        ? currentSelection
        : (state.selected[key(accountScope, 'folder-thread', projectWorkspaceId)] ??
           state.selected[key(accountScope, documentId, projectWorkspaceId)] ?? currentSelection)
    return {
      items: page,
      ...(page.some((item) => state.workspaceConversations[key(accountScope, item.conversationId)]) ? {
        workspaceByConversationId: Object.fromEntries(page.flatMap(({ conversationId }) => {
          const workspace = state.workspaceConversations[key(accountScope, conversationId)]
          return workspace ? [[conversationId, workspace]] : []
        })),
      } : {}),
      ...(nextCursor ? { nextCursor } : {}),
      ...(selectedConversationId &&
      (projectWorkspaceId === undefined ||
        state.workspaceConversations[key(accountScope, selectedConversationId)] ===
          projectWorkspaceId)
        ? { selectedConversationId }
        : {}),
    }
  }
  conversationProjectWorkspaceId(scope: ConversationScope): string | undefined {
    const state = this.read()
    conversationOf(state, scope)
    return state.workspaceConversations[key(scope.accountScope, scope.conversationId)]
  }
  getConversation(scope: ConversationScope): ConversationMetadata {
    return clone(conversationOf(this.read(), scope))
  }
  selectConversation(scope: ConversationScope): void {
    this.mutate((state) => {
      const c = conversationOf(state, scope)
      if (c.status !== 'active') throw new Error('CONVERSATION_NOT_ACTIVE')
      const { accountScope, documentId, projectWorkspaceId } = scope
      const selection =
        projectWorkspaceId === undefined
          ? key(accountScope, documentId)
          : key(accountScope, 'folder-thread', projectWorkspaceId)
      state.selected[selection] = c.conversationId
    })
  }
  renameConversation(scope: ConversationScope, title: string): ConversationMetadata {
    text(title, 'TITLE')
    return this.mutate((state) => {
      const c = conversationOf(state, scope)
      c.title = title
      c.titleEditedByUser = true
      c.updatedAt = new Date().toISOString()
      return c
    })
  }

  applyAutoConversationTitle(
    scope: ConversationScope,
    title: string,
  ): ConversationMetadata | undefined {
    text(title, 'TITLE')
    const current = accessibleConversation(this.read(), scope)
    if (
      !current ||
      current.status !== 'active' ||
      current.titleEditedByUser ||
      current.autoTitled
    ) {
      return undefined
    }
    return this.mutate((state) => {
      const c = accessibleConversation(state, scope)
      if (!c || c.status !== 'active' || c.titleEditedByUser || c.autoTitled) return undefined
      c.title = title
      c.autoTitled = true
      c.updatedAt = new Date().toISOString()
      return c
    })
  }
  archiveConversation(scope: ConversationScope, archived: boolean): ConversationMetadata {
    if (typeof archived !== 'boolean') throw new Error('INVALID_ARCHIVED')
    return this.mutate((state) => {
      const c = conversationOf(state, scope)
      if (c.status === 'deleting') throw new Error('CONVERSATION_DELETING')
      c.status = archived ? 'archived' : 'active'
      c.updatedAt = new Date().toISOString()
      return c
    })
  }
  ensureSegment(
    scope: ConversationScope,
    input: { provisioningKey: string; storageHomeId: string },
  ): ConversationSegment {
    text(input.provisioningKey, 'PROVISIONING_KEY')
    text(input.storageHomeId, 'STORAGE_HOME')
    return this.mutate((state) => {
      const c = conversationOf(state, scope)
      if (c.status !== 'active') throw new Error('CONVERSATION_NOT_ACTIVE')
      const existing = Object.values(state.segments).find(
        (s) =>
          s.accountScope === scope.accountScope &&
          s.conversationId === scope.conversationId &&
          s.provisioningKey === input.provisioningKey,
      )
      if (existing) {
        if (existing.storageHomeId !== input.storageHomeId) throw new Error('IDEMPOTENCY_CONFLICT')
        return existing
      }
      if (
        Object.values(state.segments).some(
          (s) =>
            s.accountScope === scope.accountScope &&
            s.conversationId === scope.conversationId &&
            s.state !== 'retired',
        )
      )
        throw new Error('ROOT_SEGMENT_ALREADY_EXISTS')
      const segment: ConversationSegment = {
        ...ownerScope(c),
        segmentId: randomUUID(),
        storageHomeId: input.storageHomeId,
        provisioningKey: input.provisioningKey,
        state: 'provisioning',
        rootOnly: true,
      }
      state.segments[key(scope.accountScope, segment.segmentId)] = segment
      c.currentSegmentId = segment.segmentId
      return segment
    })
  }
  bindSegment(
    scope: ConversationScope,
    input: { segmentId: string; sessionId: string; runtimeInstanceId: string },
  ): ConversationSegment {
    text(input.sessionId, 'SESSION')
    text(input.runtimeInstanceId, 'RUNTIME')
    return this.mutate((state) => {
      const c = conversationOf(state, scope)
      const segment = state.segments[key(scope.accountScope, input.segmentId)]
      if (
        !segment ||
        segment.conversationId !== scope.conversationId ||
        segment.documentId !== c.documentId
      )
        throw new Error('SEGMENT_NOT_FOUND')
      if (segment.state === 'retired') throw new Error('SEGMENT_RETIRED')
      if (segment.sessionId && segment.sessionId !== input.sessionId)
        throw new Error('SESSION_BINDING_CONFLICT')
      if (
        Object.values(state.segments).some(
          (s) =>
            s.segmentId !== segment.segmentId &&
            s.accountScope === scope.accountScope &&
            s.storageHomeId === segment.storageHomeId &&
            s.sessionId === input.sessionId,
        )
      )
        throw new Error('SESSION_ALREADY_BOUND')
      segment.sessionId = input.sessionId
      segment.runtimeInstanceId = input.runtimeInstanceId
      segment.state = 'ready'
      return segment
    })
  }
  markSegment(
    scope: ConversationScope,
    segmentId: string,
    status: 'needs-reconciliation' | 'retired',
  ): ConversationSegment {
    if (status !== 'needs-reconciliation' && status !== 'retired')
      throw new Error('INVALID_SEGMENT_STATE')
    return this.mutate((state) => {
      const c = conversationOf(state, scope)
      const s = state.segments[key(scope.accountScope, segmentId)]
      if (!s || s.documentId !== c.documentId || s.conversationId !== scope.conversationId)
        throw new Error('SEGMENT_NOT_FOUND')
      s.state = status
      return s
    })
  }
  getSegment(scope: ConversationScope, segmentId?: string): ConversationSegment | undefined {
    const state = this.read(),
      c = conversationOf(state, scope),
      id = segmentId ?? c.currentSegmentId
    if (!id) return undefined
    const s = state.segments[key(scope.accountScope, id)]
    if (!s || s.documentId !== c.documentId || s.conversationId !== scope.conversationId)
      throw new Error('SEGMENT_NOT_FOUND')
    return clone(s)
  }
  resolveScope(scope: ConversationScope): {
    documentKind: DocumentKind
    workspaceId: string
    sessionId?: string
    segmentId?: string
    runtimeInstanceId?: string
  } {
    const state = this.read()
    const c = conversationOf(state, scope)
    const doc = documentOf(state, c.accountScope, c.documentId)
    if (c.status !== 'active') throw new Error('CONVERSATION_NOT_ACTIVE')
    const segment = c.currentSegmentId
      ? state.segments[key(scope.accountScope, c.currentSegmentId)]
      : undefined
    if (segment && segment.state !== 'ready') throw new Error('SESSION_NEEDS_RECONCILIATION')
    return {
      documentKind: doc.kind,
      workspaceId: doc.workspaceId,
      ...(segment
        ? {
            segmentId: segment.segmentId,
            sessionId: segment.sessionId,
            runtimeInstanceId: segment.runtimeInstanceId,
          }
        : {}),
    }
  }

  attachReference(
    scope: ConversationScope,
    input: Omit<
      ContextReferenceRecord,
      'referenceId' | 'ownerAccountScope' | 'target' | 'canRead' | 'canWrite' | 'status'
    >,
  ): ContextReferenceRecord {
    text(input.source.resourceId, 'RESOURCE')
    text(input.source.version, 'VERSION')
    text(input.purpose, 'PURPOSE')
    text(input.scopeDescription, 'REFERENCE_SCOPE', 4000)
    if (!/^[a-f0-9]{64}$/.test(input.source.contentHash)) throw new Error('INVALID_SOURCE_HASH')
    if (
      !['document-snapshot', 'conversation-excerpt', 'shared-preference'].includes(
        input.source.kind,
      ) ||
      !['allowed-by-task-policy', 'requires-approval', 'denied'].includes(input.providerDisclosure)
    )
      throw new Error('INVALID_REFERENCE')
    if (
      input.expiresAt &&
      (!Number.isFinite(Date.parse(input.expiresAt)) || Date.parse(input.expiresAt) <= Date.now())
    )
      throw new Error('REFERENCE_EXPIRED')
    return this.mutate((state) => {
      const c = conversationOf(state, scope)
      const ref: ContextReferenceRecord = {
        ...clone(input),
        target: ownerScope(c),
        referenceId: randomUUID(),
        ownerAccountScope: scope.accountScope,
        canRead: true,
        canWrite: false,
        status: 'active',
      }
      state.references[key(scope.accountScope, ref.referenceId)] = ref
      return ref
    })
  }
  listReferences(scope: ConversationScope): ContextReferenceRecord[] {
    const state = this.read()
    const c = conversationOf(state, scope)
    return clone(
      Object.values(state.references)
        .filter(
          (r) =>
            r.ownerAccountScope === scope.accountScope &&
            r.target.documentId === c.documentId &&
            r.target.conversationId === scope.conversationId,
        )
        .map((r) =>
          r.expiresAt && Date.parse(r.expiresAt) <= Date.now() && r.status === 'active'
            ? { ...r, status: 'expired' as const }
            : r,
        ),
    )
  }
  revokeReference(scope: ConversationScope, referenceId: string): ContextReferenceRecord {
    return this.mutate((state) => {
      const c = conversationOf(state, scope)
      const r = state.references[key(scope.accountScope, referenceId)]
      if (
        !r ||
        r.target.documentId !== c.documentId ||
        r.target.conversationId !== scope.conversationId
      )
        throw new Error('REFERENCE_NOT_FOUND')
      r.status = 'revoked'
      return r
    })
  }
  linkLegacyHistory(
    scope: ConversationScope,
    input: { resourceId: string; sourceHash: string },
  ): LegacyHistoryLink {
    text(input.resourceId, 'LEGACY_RESOURCE')
    if (!/^[a-f0-9]{64}$/.test(input.sourceHash)) throw new Error('INVALID_SOURCE_HASH')
    return this.mutate((state) => {
      const c = conversationOf(state, scope)
      const id = key(scope.accountScope, input.resourceId)
      const old = state.legacy[id]
      if (old) {
        if (
          old.documentId !== c.documentId ||
          old.conversationId !== scope.conversationId ||
          old.sourceHash !== input.sourceHash
        )
          throw new Error('LEGACY_LINK_CONFLICT')
        return old
      }
      const link: LegacyHistoryLink = {
        ...ownerScope(c),
        ...input,
        linkedAt: new Date().toISOString(),
        readOnly: true,
      }
      state.legacy[id] = link
      return link
    })
  }
  listLegacyHistory(scope: ConversationScope): LegacyHistoryLink[] {
    const state = this.read()
    const c = conversationOf(state, scope)
    return clone(
      Object.values(state.legacy).filter(
        (r) =>
          r.accountScope === scope.accountScope &&
          r.documentId === c.documentId &&
          r.conversationId === scope.conversationId,
      ),
    )
  }

  ensureWorkflowTarget(
    scope: ConversationScope,
    input: {
      workflowId: string
      targetCreationKey: string
      targetKind: DocumentKind
      title: string
      sourceResourceIds: string[]
      userIntentEvidenceRef: string
      existingTarget?: ConversationScope
    },
  ): WorkflowTargetMetadata {
    text(input.workflowId, 'WORKFLOW')
    text(input.targetCreationKey, 'CREATION_KEY')
    text(input.title, 'TITLE')
    text(input.userIntentEvidenceRef, 'USER_INTENT')
    if (!['docs', 'slides', 'sheets', 'markdown', 'pdf', 'latex'].includes(input.targetKind))
      throw new Error('INVALID_DOCUMENT_KIND')
    if (!Array.isArray(input.sourceResourceIds) || input.sourceResourceIds.length > 100)
      throw new Error('INVALID_SOURCE_RESOURCES')
    input.sourceResourceIds.forEach((id) => text(id, 'RESOURCE'))
    const requestDigest = digest(input)
    return this.mutate((state) => {
      conversationOf(state, scope)
      const identity = key(scope.accountScope, input.workflowId, input.targetCreationKey)
      const previous = state.workflows[identity]
      if (previous) {
        if (
          previous.digest !== requestDigest ||
          previous.target.source.documentId !== scope.documentId ||
          previous.target.source.conversationId !== scope.conversationId
        )
          throw new Error('IDEMPOTENCY_CONFLICT')
        return previous.target
      }
      let target: ConversationScope
      let workspaceId: string
      if (input.existingTarget) {
        if (input.existingTarget.accountScope !== scope.accountScope)
          throw new Error('CROSS_ACCOUNT_TARGET_DENIED')
        conversationOf(state, input.existingTarget)
        const doc = documentOf(state, scope.accountScope, input.existingTarget.documentId)
        if (doc.kind !== input.targetKind) throw new Error('DOCUMENT_KIND_CONFLICT')
        workspaceId = doc.workspaceId
        target = clone(input.existingTarget)
      } else {
        const now = new Date().toISOString()
        const document: DocumentIdentity = {
          accountScope: scope.accountScope,
          documentId: randomUUID(),
          workspaceId: randomUUID(),
          kind: input.targetKind,
          title: input.title,
          lifecycle: 'untitled',
          createdAt: now,
          updatedAt: now,
        }
        const conversation: ConversationMetadata = {
          accountScope: scope.accountScope,
          documentId: document.documentId,
          conversationId: randomUUID(),
          title: input.title,
          status: 'active',
          createdAt: now,
          updatedAt: now,
        }
        state.documents[key(scope.accountScope, document.documentId)] = document
        state.conversations[key(scope.accountScope, conversation.conversationId)] = conversation
        state.selected[key(scope.accountScope, document.documentId)] = conversation.conversationId
        workspaceId = document.workspaceId
        target = {
          accountScope: scope.accountScope,
          documentId: document.documentId,
          conversationId: conversation.conversationId,
        }
      }
      const result: WorkflowTargetMetadata = {
        accountScope: scope.accountScope,
        workflowId: input.workflowId,
        targetCreationKey: input.targetCreationKey,
        source: clone(scope),
        target,
        targetWorkspaceId: workspaceId,
        targetKind: input.targetKind,
        sourceResourceIds: clone(input.sourceResourceIds),
        userIntentEvidenceRef: input.userIntentEvidenceRef,
        state: 'created',
        receiptIds: [],
      }
      state.workflows[identity] = { digest: requestDigest, target: result }
      return result
    })
  }
  listWorkflowTargets(accountScope: string, workflowId: string): WorkflowTargetMetadata[] {
    text(accountScope, 'ACCOUNT')
    text(workflowId, 'WORKFLOW')
    return clone(
      Object.values(this.read().workflows)
        .map((w) => w.target)
        .filter((w) => w.accountScope === accountScope && w.workflowId === workflowId),
    )
  }
  updateWorkflowTarget(
    accountScope: string,
    workflowId: string,
    targetCreationKey: string,
    status: WorkflowTargetMetadata['state'],
    receiptIds: string[],
  ): WorkflowTargetMetadata {
    if (!['created', 'running', 'completed', 'partial', 'cancelled', 'failed'].includes(status))
      throw new Error('INVALID_WORKFLOW_STATE')
    if (!Array.isArray(receiptIds) || receiptIds.length > 10000) throw new Error('INVALID_RECEIPTS')
    receiptIds.forEach((id) => text(id, 'RECEIPT'))
    return this.mutate((state) => {
      const entry = state.workflows[key(accountScope, workflowId, targetCreationKey)]
      if (!entry) throw new Error('WORKFLOW_TARGET_NOT_FOUND')
      entry.target.state = status
      entry.target.receiptIds = [...new Set([...entry.target.receiptIds, ...receiptIds])]
      return entry.target
    })
  }
  requestDelete(scope: ConversationScope): ConversationMetadata {
    return this.mutate((state) => {
      const c = conversationOf(state, scope)
      c.status = 'deleting'
      c.deletionState = 'pending-fence'
      c.updatedAt = new Date().toISOString()
      return c
    })
  }

  acknowledgeDeletionFence(scope: ConversationScope): ConversationMetadata {
    return this.mutate((state) => {
      const c = conversationOf(state, scope)
      if (c.status !== 'deleting') throw new Error('DELETE_NOT_REQUESTED')
      c.deletionState = 'pending-purge'
      for (const ref of Object.values(state.references))
        if (
          ref.ownerAccountScope === scope.accountScope &&
          ref.target.conversationId === scope.conversationId
        )
          ref.status = 'revoked'
      return c
    })
  }

  acknowledgePurged(scope: ConversationScope): ConversationMetadata {
    return this.mutate((state) => {
      const c = conversationOf(state, scope)
      if (c.deletionState !== 'pending-purge') throw new Error('DELETE_FENCE_REQUIRED')
      c.status = 'deleted'
      c.deletionState = 'deleted'
      c.updatedAt = new Date().toISOString()
      return c
    })
  }
}
