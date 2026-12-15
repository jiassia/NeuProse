export const AGENT_UI_CHANNELS = {
  invoke: 'neuprose:runtime:invoke',
  event: 'neuprose:runtime:event',
  pasteImage: 'neuprose:runtime:paste-image',
} as const

export const AGENT_ATTACHMENT_MAX_BYTES = 50 * 1024 * 1024
export const AGENT_ATTACHMENT_MAX_FILES = 32
export interface AgentAttachmentFile {
  name: string
  bytes: Uint8Array
}

export function isAgentAttachmentBatch(files: unknown): files is AgentAttachmentFile[] {
  if (!Array.isArray(files) || !files.length || files.length > AGENT_ATTACHMENT_MAX_FILES ||
      Object.keys(files).length !== files.length) return false
  let total = 0, retained = 0
  const buffers = new Set<ArrayBuffer>()
  for (const file of files) {
    if (!file || typeof file !== 'object' || Array.isArray(file) ||
        !Object.hasOwn(file, 'name') || !Object.hasOwn(file, 'bytes') || Object.keys(file).length !== 2) return false
    const { name, bytes } = file
    if (typeof name !== 'string' || !name || name.length > 255 || name.trim() !== name || name.endsWith('.') ||
        /[\\/:*?"<>|\u0000-\u001f\u007f-\u009f\u202a-\u202e\u2066-\u2069]/u.test(name) ||
        /^(?:con|prn|aux|nul|com[0-9¹²³]|lpt[0-9¹²³]|conin\$|conout\$) *(?:\.|$)/i.test(name)) return false
    if (!(bytes instanceof Uint8Array) || !ArrayBuffer.isView(bytes) ||
        !(bytes.buffer instanceof ArrayBuffer) || !bytes.byteLength) return false
    total += bytes.byteLength
    // IPC can clone the entire backing store of a short subarray.
    if (!buffers.has(bytes.buffer)) {
      buffers.add(bytes.buffer)
      retained += bytes.buffer.byteLength
    }
    if (total > AGENT_ATTACHMENT_MAX_BYTES || retained > AGENT_ATTACHMENT_MAX_BYTES) return false
  }
  return true
}

export type AgentDocumentKind = 'docs' | 'slides' | 'sheets' | 'markdown' | 'pdf' | 'latex'
export interface AgentDocumentProjection {
  documentId: string
  workspaceId: string
  kind: AgentDocumentKind | 'workspace'
  title: string
  revision: string
  authorityError?: { code: string; message: string }
}
export interface AgentConversationProjection {
  sourceSelection?: { projectWorkspaceId: string; paths: string[] }
  conversationId: string
  title: string
  status: 'active' | 'archived' | 'deleting' | 'deleted'
  createdAt: string
  updatedAt: string
  parentConversationId?: string
  projectWorkspaceId?: string
}
export interface AgentMessageProjection {
  messageId: string
  role: 'user' | 'assistant' | 'system' | 'tool'
  text: string

  scopeQuote?: AgentSelectionQuote
  completed: boolean
  runId?: string
  toolName?: string
  toolCallId?: string
  toolArguments?: string
  isError?: boolean
  toolCalls?: { toolCallId: string; toolName: string; arguments: string }[]
  streamingMessageId?: string
  streamChunkSeq?: number
}
export type AgentToolCallPhase = 'preparing' | 'running' | 'done' | 'failed'
export interface AgentToolCallItem {
  toolCallId: string
  toolName: string
  phase: AgentToolCallPhase
  argsSummary?: string
  resultSummary?: string
  error?: string
  startedAt?: string
  endedAt?: string
}
export interface AgentSubtaskTranscript {
  childSessionId: string
  messages: AgentMessageProjection[]
  nextCursor?: string
  highWater?: string
}
export type AgentRunStatus =
  | 'queued'
  | 'running'
  | 'waiting'
  | 'fencing'
  | 'stopped'
  | 'completed'
  | 'partial'
  | 'failed'
  | 'interrupted'
  | 'unknown'
export interface AgentTaskProjection {
  runtimePhase?: 'preparing' | 'waiting' | 'generating' | 'retrying' | 'verifying'
  taskId: string
  runId: string
  parentTaskId?: string
  title: string
  role?: string
  goal?: string
  progressText?: string
  error?: string
  status: AgentRunStatus
  detail?: string
  receiptIds: string[]
  projectFiles?: { path: string; name: string; saved: boolean; version: string; anchor: string }[]
  artifactState?: 'draft' | 'preview' | 'partial' | 'ready' | 'saved'
  quality?: { checked: string[]; notRun: string[]; failed?: string[] }
  savedRevision?: string
  stillDirty?: boolean

  childSessionId?: string
  cancellable?: boolean
  startedAt?: string
  endedAt?: string
  activeTurnStartedAt?: string
  lastTurnCompleted?: boolean
  finalSummary?: string
  tokenUsage?: AgentTokenUsage
  toolCalls?: AgentToolCallItem[]
  wordReview?: { reviewed: number; total: number; nativeAuditPassed?: true; auditDetail?: string }
  wordReviewProgressAt?: string
  wordFormatMutated?: boolean
  wordTemplateDraft?: string
  wordChatTemplateDraft?: string
}
export interface AgentTokenUsage {
  inputTokens?: number
  outputTokens?: number
  totalTokens?: number
  cacheReadTokens?: number
  cacheWriteTokens?: number
  reasoningTokens?: number
}
export interface AgentUsageModel {
  id: string
  connection?: string
  vision?: boolean
  requests: number
}
export interface AgentUsageProjection {
  runId: string
  budgetGroupId: string
  source: 'sdk'
  modelRequests: number
  reportedRequests: number
  unknownRequests: number
  pendingRequests: number
  models?: AgentUsageModel[]

  reported: AgentTokenUsage

  fieldReportedRequests: Partial<Record<keyof AgentTokenUsage, number>>
}
export interface AgentToolArgumentProjection {
  runId: string
  sessionId: string
  streamMessageId: string
  attemptId: string
  toolCallId: string
  blockIndex: number
  toolName?: string
  chunkSeq: number
  argumentsText: string
  status: 'streaming' | 'complete'
  truncated: boolean
}
export type AgentToolArgumentUpdate =
  | {
      kind: 'delta'
      argumentsDelta: string
      truncated: boolean
    }
  | {
      kind: 'complete'

      argumentsText: string
      truncated: boolean
    }
  | {
      kind: 'settled'
      outcome: 'committed' | 'abandoned'
      committedMessageId?: string
    }
export interface AgentSkillProjection {
  skillId: string
  name: string
  description: string
  version?: string
  hash?: string
  enabled: boolean
  source?: 'builtin' | 'imported'
  trust?: 'content-only'
  preflight: 'ready' | 'partial' | 'blocked' | 'unknown'
  notice?: string
}
export interface AgentInteractionQuestionOption {
  label: string
  description?: string
}
export interface AgentInteractionQuestion {
  id: string
  header?: string
  label: string
  description?: string
  multi?: boolean
  options: AgentInteractionQuestionOption[]
}
export interface AgentInteractionProjection {
  interactionId: string
  runId: string
  sessionId?: string
  kind: 'question' | 'approval'
  prompt: string
  options?: string[]
  questions?: AgentInteractionQuestion[]
  allowTask?: boolean
  expiresAt: string
}
export interface AgentCheckpointProjection {
  checkpointId: string
  operationId: string
  runId: string
  revision: string
  previousRevision: string
  adapterVersion: string
  createdAt: string
  components: readonly string[]
}
export type AgentReviewDecisionKind = 'accept' | 'revert'
export interface AgentReviewDecisionProjection {
  decisionId: string
  conversationId: string
  runId?: string
  decision: AgentReviewDecisionKind
  operationId?: string
  summary?: string
  decidedAt: string
}
export interface AgentCheckpointInspectionProjection {
  status: 'already-applied' | 'base-matches' | 'conflict' | 'unsupported' | 'unknown'
  checkpointId?: string
  currentRevision: string
  currentFingerprint?: string
  reason?: string
}
export type AgentConversationView = 'document' | 'workspace'
export interface AgentEditTarget { documentId: string; title: string }
export interface AgentWorkspaceReview {
  id: string; revision: string; runId: string; taskTitle?: string; path: string; before: string; proposal: string; reason: string;
  status: 'pending' | 'applying' | 'accepted' | 'rejected' | 'restoring' | 'restored'; replacement?: string
  origin?: { path: string; version: string; commentId: string; author: string; text: string; date?: string }
}
export interface AgentWorkspaceFact {
  passages?: { path: string; offset: number; endOffset?: number | null; paragraphs: number[]; revision: string; version: string }[]
  storyKind?: 'character' | 'relationship' | 'place' | 'event'
  storyOrder?: number
  label: string; value: string; appliesTo: string; exceptions?: string; revision: string
  source?: { path: string; version: string; anchor: string }
}
export function workspaceFactSourceKey(file: { name: string; version: string; anchor: string }): string {
  return JSON.stringify([file.name, file.version, file.anchor])
}
export const projectCitationScheme = 'projectcite:'
export function projectCitationHref(name: string, version: string, anchor: string): string {
  const key = workspaceFactSourceKey({ name, version, anchor })
  return projectCitationScheme + encodeURIComponent(key).replace(/[()]/g, char => char === '(' ? '%28' : '%29')
}
export function parseProjectCitation(href: unknown): { name: string; version: string; anchor: string } | undefined {
  if (typeof href !== 'string' || href.length > 32000 || !href.startsWith(projectCitationScheme)) return
  try {
    const data = JSON.parse(decodeURIComponent(href.slice(projectCitationScheme.length)))
    if (!Array.isArray(data) || data.length !== 3 || data.some(value => typeof value !== 'string' || !value || value.includes('\0'))) return
    const [name, version, anchor] = data as [string, string, string]
    if (name.length > 4096 || /[\\:]/.test(name) || name.split('/').some(part => !part || part === '.' || part === '..') ||
        version.length > 512 || !/^(disk|editor):/.test(version) || anchor.length > 1200) return
    return { name, version, anchor }
  } catch { return }
}
export interface AgentWorkspaceProjection { projectWorkspaceId: string; title: string; directory: string; brief?: string; facts?: AgentWorkspaceFact[]; reviewItems?: AgentWorkspaceReview[]; unavailable?: boolean
  writingStyles?: { revision: string; active: string; profiles: { name: string; rules: string }[] }
  pendingConversations?: { conversationId: string; title: string; paths: string[] }[]
}

export interface AgentRuntimeSnapshot {
  protocolVersion: 2
  projectionRevision?: number
  document: AgentDocumentProjection
  workspaces?: AgentWorkspaceProjection[]
  projectWorkspaceId?: string
  conversationView?: AgentConversationView
  editTarget?: AgentEditTarget
  activeEditTarget?: AgentEditTarget
  conversations: AgentConversationProjection[]
  selectedConversationId?: string
  messages: AgentMessageProjection[]
  tasks: AgentTaskProjection[]
  skills: AgentSkillProjection[]
  interactions: AgentInteractionProjection[]
  toolArgumentStreams?: AgentToolArgumentProjection[]
  usage?: AgentUsageProjection[]
  reviewDecisions?: AgentReviewDecisionProjection[]
  references?: {
    referenceId: string
    title: string
    kind: string
    status: 'active' | 'revoked' | 'expired'
    attachment?: {
      name: string
      size: number
      image: boolean
      runId?: string
      parseStatus?: 'ready' | 'no-text' | 'unsupported' | 'failed'
    }
  }[]
  legacyHistories?: { resourceId: string; title: string; readOnly: true; sourceHash: string }[]
  cursor?: string
  nextHistoryCursor?: string
  nextConversationCursor?: string
  nextSkillOffset?: number
  settledStreams?: { streamMessageId: string; committedMessageId?: string; outcome: string }[]
  commandMode?: 'ask' | 'auto' | 'full'
  runtime: { state: 'ready' | 'starting' | 'unavailable'; detail?: string }
}

export interface AgentSelectionQuote {
  label: string
  excerpt?: string | undefined
}

export const AGENT_SELECTION_QUOTE_MAX_CHARACTERS = 16_000
const AGENT_SELECTION_LABEL_MAX_CHARACTERS = 512
const selectionTruncationNotice = '\n（引用内容仅包含前 16,000 个字符）'

function takeCharacters(value: string, limit: number): { text: string; truncated: boolean } {
  let text = ''
  let count = 0
  for (const character of value) {
    if (count === limit) return { text, truncated: true }
    text += character
    count++
  }
  return { text, truncated: false }
}

export function prepareAgentSelectionQuote(quote: AgentSelectionQuote): AgentSelectionQuote {
  const rawLabel = quote.label.replaceAll('\0', '\uFFFD')
  const label = takeCharacters(rawLabel, AGENT_SELECTION_LABEL_MAX_CHARACTERS)
  const rawExcerpt = quote.excerpt?.replaceAll('\0', '\uFFFD')
  const excerpt = rawExcerpt === undefined
    ? undefined
    : takeCharacters(rawExcerpt, AGENT_SELECTION_QUOTE_MAX_CHARACTERS)
  return {
    label: label.text.trim() ? label.text : '选区',
    ...(excerpt ? { excerpt: excerpt.text + (excerpt.truncated ? selectionTruncationNotice : '') } : {}),
  }
}

export function isAgentSelectionQuote(value: unknown): value is AgentSelectionQuote {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false
  const quote = value as Record<string, unknown>
  if (Object.keys(quote).some((key) => key !== 'label' && key !== 'excerpt')) return false
  if (typeof quote.label !== 'string' || !quote.label.trim() || quote.label.includes('\0')) return false
  if (takeCharacters(quote.label, AGENT_SELECTION_LABEL_MAX_CHARACTERS).truncated) return false
  if (quote.excerpt === undefined) return true
  if (typeof quote.excerpt !== 'string' || quote.excerpt.includes('\0')) return false
  return !takeCharacters(quote.excerpt, AGENT_SELECTION_QUOTE_MAX_CHARACTERS + Array.from(selectionTruncationNotice).length).truncated
}

export type AgentUiCommand =
  | { type: 'bootstrap' }
  | { type: 'workspace.create' }
  | { type: 'workspace.relink'; projectWorkspaceId: string }
  | { type: 'workspace.brief'; projectWorkspaceId: string; brief: string; previous: string }
  | { type: 'workspace.style'; projectWorkspaceId: string; action: 'save' | 'activate' | 'remove'; name: string; rules?: string; previous: string }
  | { type: 'workspace.review'; projectWorkspaceId: string; conversationId: string; id: string; revision: string; action: 'open' | 'accept' | 'reject' | 'restore'; replacement?: string }
  | { type: 'workspace.fact'; projectWorkspaceId: string; label: string; previous: string; value?: string; newLabel?: string; appliesTo?: string; exceptions?: string; sourceKey?: string; storyKind?: AgentWorkspaceFact['storyKind']; storyOrder?: number }
  | { type: 'workspace.openSource'; projectWorkspaceId: string; conversationId: string; sourceKey: string }
  | { type: 'workspace.openAuthoredCitation'; href: string }
  | { type: 'workspace.select'; projectWorkspaceId?: string; view: AgentConversationView }
  | { type: 'workspace.attachConversation'; projectWorkspaceId: string; conversationId: string }
  | { type: 'workspace.claimPendingConversation'; projectWorkspaceId: string; pendingConversationId: string }
  | {
      type: 'conversations.list'
      includeArchived?: boolean
      query?: string
      cursor?: string
      limit?: number
    }
  | { type: 'workspace.pickSources'; projectWorkspaceId: string }
  | { type: 'conversations.create'; creationKey: string; title: string; background?: boolean; sourcePaths?: string[]; projectWorkspaceId?: string }
  | { type: 'conversations.select'; conversationId: string }
  | { type: 'conversations.rename'; conversationId: string; title: string }
  | { type: 'conversations.archive'; conversationId: string; archived: boolean }
  | {
      type: 'conversations.branch'
      conversationId: string
      throughMessageId: string
      creationKey: string
      title: string
    }
  | {
      type: 'conversations.export'
      conversationId: string
      format: 'markdown' | 'json'
      includeToolDetails: boolean
    }
  | { type: 'conversations.delete'; conversationId: string; confirmed: true }
  | { type: 'history'; conversationId: string; cursor?: string; limit?: number }
  | {
      type: 'run.start'
      conversationId: string
      editTargetDocumentId?: string
      requestId: string
      prompt: string
      presentationMode?: 'auto' | 'image-guided' | 'native'
      taskModel?: 'writing' | 'planning'
      skillIds?: string[]
      focusToken?: string
      scopeQuote?: AgentSelectionQuote
    }
  | { type: 'run.status'; conversationId: string; runId: string }
  | { type: 'run.stop'; conversationId: string; runId?: string; requestId?: string }
  | { type: 'subtask.stop'; conversationId: string; runId: string; childSessionId: string }
  | {
      type: 'subtask.transcript'
      conversationId: string
      runId: string
      childSessionId: string
      cursor?: string
      limit?: number
    }
  | { type: 'run.steer'; conversationId: string; editTargetDocumentId?: string; runId: string; message: string; scopeQuote?: AgentSelectionQuote; focusToken?: string }
  | {
      type: 'run.resume'
      conversationId: string
      previousRunId: string
      requestId: string
      prompt?: string
    }
  | { type: 'events.replay'; conversationId: string; cursor?: string }
  | { type: 'skills.list'; query?: string; offset?: number; limit?: number }
  | { type: 'tools.list'; conversationId: string }
  | { type: 'skills.load'; conversationId: string; skillId: string }
  | { type: 'resources.pick'; conversationId: string; selection?:'files'|'directory' }
  | { type: 'resources.import'; conversationId: string; files: AgentAttachmentFile[] }
  | { type: 'resources.open'; conversationId: string; referenceId: string }
  | { type: 'resources.preview'; conversationId: string; referenceId: string }
  | { type: 'checkpoints.list'; conversationId: string }
  | { type: 'checkpoints.inspect'; conversationId: string; checkpointId: string }
  | {
      type: 'checkpoints.restore'
      conversationId: string
      checkpointId: string
      expectedFingerprintHash: string
    }
  | { type: 'references.revoke'; conversationId: string; referenceId: string }
  | {
      type: 'legacy.read'
      conversationId: string
      resourceId: string
      cursor?: string
      limit?: number
    }
  | {
      type: 'interaction.answer'
      conversationId: string
      runId: string
      interactionId: string
      answer: string
      decision?: 'allow' | 'allow-task' | 'deny' | 'cancel'
    }
  | {
      type: 'review.decision'
      conversationId: string
      runId?: string
      decision: AgentReviewDecisionKind
      operationId?: string
      summary?: string
    }
  | { type: 'settings.commandMode'; commandMode: 'ask' | 'auto' | 'full' }

export type AgentToolCategory =
  | 'content'
  | 'format'
  | 'insert'
  | 'review'
  | 'slides'
  | 'sheets'
  | 'pdf'
  | 'files'
  | 'run'
  | 'search'
  | 'media'
  | 'agents'
  | 'tools'
  | 'system'

export interface AgentToolPaletteEntry {
  toolId: string

  name: string

  summary: string
  category: AgentToolCategory
  effect: 'read' | 'write'

  origin: 'host' | 'module' | 'user' | 'runtime'

  inputSchema?: Record<string, unknown>
}

export type AgentUiReply =
  | {
      ok: true
      snapshot?: AgentRuntimeSnapshot
      runId?: string
      conversationId?: string
      workflowTask?: AgentTaskProjection
      reviewDecision?: AgentReviewDecisionProjection
      replayEvents?: {
        eventId: string
        cursor: string
        runId: string
        kind: string
        payload: unknown
        createdAt: string
      }[]
      stoppedSubtasks?: { childSessionIds: string[]; confirmed: true }
      subtaskTranscript?: AgentSubtaskTranscript
      exportText?: string
      exportFormat?: 'markdown' | 'json'
      notice?: string
      selectedSourcePaths?: string[]
      resourcePreview?:
        | { referenceId: string; mime: string; dataUrl: string; title: string }
        | { referenceId: string; title: string; text: string; truncated: boolean; dataUrl?: never }
      checkpoints?: AgentCheckpointProjection[]
      checkpointInspection?: AgentCheckpointInspectionProjection
      toolPalette?: AgentToolPaletteEntry[]
      legacyPage?: {
        resourceId: string
        sourceHash: string
        readOnly: true
        records: Readonly<Record<string, unknown>>[]
        diagnostics: { lineNumber: number; code: string }[]
        complete: boolean
        nextCursor?: string
        missingFieldsNotice: string
      }
    }
  | {
      ok: false
      error: { code: string; message: string; sideEffect: 'none' | 'may-have-occurred' }
    }

export type AgentUiEvent =
  | {
      type: 'snapshot'
      documentId: string
      replacesDocumentId?: string
      replacesConversationId?: string
      conversationId?: string
      snapshot: AgentRuntimeSnapshot
    }
  | {
      type: 'message.delta'
      documentId: string
      conversationId: string
      runId: string
      messageId: string
      chunkSeq: number
      text: string
    }
  | { type: 'reset'; documentId: string; conversationId: string; reason: string }
  | ({
      type: 'tool.arguments'
      documentId: string
      conversationId: string
      runId: string
      sessionId: string
      streamMessageId: string
      attemptId: string
      toolCallId: string
      blockIndex: number
      toolName?: string
      chunkSeq: number
    } & AgentToolArgumentUpdate)

export interface AgentRuntimeBridge {
  invoke(command: AgentUiCommand): Promise<AgentUiReply>
  subscribe(listener: (event: AgentUiEvent) => void): () => void
  onConfigurationChanged?(listener: () => void): () => void
}

export function parseAgentUiCommand(value: unknown): AgentUiCommand {
  const fail = (): never => {
    throw new Error('INVALID_ARGUMENT: invalid Agent command')
  }
  if (!value || typeof value !== 'object' || Array.isArray(value)) return fail()
  const input = value as Record<string, unknown>
  const fields: Record<AgentUiCommand['type'], readonly string[]> = {
    bootstrap: [],
    'workspace.create': [],
    'workspace.relink': ['projectWorkspaceId'],
    'workspace.brief': ['projectWorkspaceId', 'brief', 'previous'],
    'workspace.style': ['projectWorkspaceId', 'action', 'name', 'rules', 'previous'],
    'workspace.review': ['projectWorkspaceId', 'conversationId', 'id', 'revision', 'action', 'replacement'],
    'workspace.fact': ['projectWorkspaceId', 'label', 'previous', 'value', 'newLabel', 'appliesTo', 'exceptions', 'sourceKey', 'storyKind', 'storyOrder'],
    'workspace.openSource': ['projectWorkspaceId', 'conversationId', 'sourceKey'],
    'workspace.openAuthoredCitation': ['href'],
    'workspace.select': ['projectWorkspaceId', 'view'],
    'workspace.attachConversation': ['projectWorkspaceId', 'conversationId'],
    'workspace.claimPendingConversation': ['projectWorkspaceId', 'pendingConversationId'],
    'conversations.list': ['includeArchived', 'query', 'cursor', 'limit'],
    'workspace.pickSources': ['projectWorkspaceId'],
    'conversations.create': ['creationKey', 'title', 'background', 'sourcePaths', 'projectWorkspaceId'],
    'conversations.select': ['conversationId'],
    'conversations.rename': ['conversationId', 'title'],
    'conversations.archive': ['conversationId', 'archived'],
    'conversations.branch': ['conversationId', 'throughMessageId', 'creationKey', 'title'],
    'conversations.export': ['conversationId', 'format', 'includeToolDetails'],
    'conversations.delete': ['conversationId', 'confirmed'],
    history: ['conversationId', 'cursor', 'limit'],
    'run.start': [
      'conversationId',
      'editTargetDocumentId',
      'requestId',
      'prompt',
      'presentationMode',
      'taskModel',
      'skillIds',
      'focusToken',
      'scopeQuote',
    ],
    'run.status': ['conversationId', 'runId'],
    'run.stop': ['conversationId', 'runId', 'requestId'],
    'subtask.stop': ['conversationId', 'runId', 'childSessionId'],
    'subtask.transcript': ['conversationId', 'runId', 'childSessionId', 'cursor', 'limit'],
    'run.steer': ['conversationId', 'runId', 'message', 'scopeQuote', 'focusToken', 'editTargetDocumentId'],
    'run.resume': ['conversationId', 'previousRunId', 'requestId', 'prompt'],
    'events.replay': ['conversationId', 'cursor'],
    'skills.list': ['query', 'offset', 'limit'],
    'tools.list': ['conversationId'],
    'skills.load': ['conversationId', 'skillId'],
    'resources.pick': ['conversationId','selection'],
    'resources.import': ['conversationId', 'files'],
    'resources.open': ['conversationId', 'referenceId'],
    'resources.preview': ['conversationId', 'referenceId'],
    'checkpoints.list': ['conversationId'],
    'checkpoints.inspect': ['conversationId', 'checkpointId'],
    'checkpoints.restore': ['conversationId', 'checkpointId', 'expectedFingerprintHash'],
    'references.revoke': ['conversationId', 'referenceId'],
    'legacy.read': ['conversationId', 'resourceId', 'cursor', 'limit'],
    'interaction.answer': ['conversationId', 'runId', 'interactionId', 'answer', 'decision'],
    'review.decision': ['conversationId', 'runId', 'decision', 'operationId', 'summary'],
    'settings.commandMode': ['commandMode'],
  }
  if (typeof input.type !== 'string' || !Object.hasOwn(fields, input.type)) return fail()
  const type = input.type as AgentUiCommand['type']
  if (Object.keys(input).some((key) => key !== 'type' && !fields[type].includes(key))) return fail()
  const string = (key: string, max = 512, required = true) => {
    if (!required && input[key] === undefined) return
    if (
      typeof input[key] !== 'string' ||
      !(input[key] as string).trim() ||
      (input[key] as string).length > max ||
      (input[key] as string).includes('\0')
    )
      fail()
  }
  if (fields[type].includes('conversationId')) string('conversationId')
  if (type === 'workspace.claimPendingConversation') string('pendingConversationId')
  if (fields[type].includes('projectWorkspaceId'))
    string('projectWorkspaceId', 512, type === 'conversations.create' ? input.sourcePaths !== undefined : type !== 'workspace.select' || input.view === 'workspace')
  if (type === 'workspace.select' && input.view !== 'document' && input.view !== 'workspace') return fail()
  if (type === 'workspace.brief' && [input.brief, input.previous].some(value => typeof value !== 'string' || value.length > 6000 || value.includes('\0'))) return fail()
  if (type === 'workspace.openSource') string('sourceKey', 5500)
  if (type === 'workspace.openAuthoredCitation' && !parseProjectCitation(input.href)) return fail()
  if (type === 'workspace.style') {
    if (!['save', 'activate', 'remove'].includes(String(input.action)) || typeof input.name !== 'string' ||
        input.name.length > 80 || input.name.includes('\0') || (!input.name.trim() && input.action !== 'activate') ||
        typeof input.previous !== 'string' || input.previous.length > 64) return fail()
    if (input.action === 'save') string('rules', 3000)
    else if (input.rules !== undefined) return fail()
  }
  if (type === 'workspace.review') {
    string('id', 64)
    string('revision', 64)
    if (!['accept', 'reject', 'open', 'restore'].includes(String(input.action)) ||
      (input.replacement !== undefined && (input.action !== 'accept' || typeof input.replacement !== 'string' ||
        input.replacement.length > 8000 || input.replacement.includes('\0')))) return fail()
  }
  if (type === 'workspace.fact') {
    string('label', 120)
    string('newLabel', 120, false)
    if (input.newLabel !== undefined && (!input.previous || !input.value || input.storyKind !== 'character')) return fail()
    string('value', 600, false)
    string('appliesTo', 240, false)
    string('exceptions', 6000, false)
    string('sourceKey', 5500, false)
    if (input.storyKind !== undefined && (!input.value || !['character', 'relationship', 'place', 'event'].includes(String(input.storyKind)))) return fail()
    if (input.storyOrder !== undefined && (input.storyKind !== 'event' || typeof input.storyOrder !== 'number' || !Number.isSafeInteger(input.storyOrder) || input.storyOrder < 1 || input.storyOrder > 1_000_000)) return fail()
    if (typeof input.previous !== 'string' || input.previous.length > 64 ||
        (!input.value && (!input.previous || input.sourceKey || input.appliesTo || input.exceptions))) return fail()
  }
  if (fields[type].includes('editTargetDocumentId')) string('editTargetDocumentId', 512, false)
  for (const key of [
    'runId',
    'childSessionId',
    'previousRunId',
    'creationKey',
    'requestId',
    'throughMessageId',
    'skillId',
    'interactionId',
    'referenceId',
    'resourceId',
    'checkpointId',
  ]) {
    if (key === 'runId' && type === 'review.decision') continue
    if ((key === 'runId' || key === 'requestId') && type === 'run.stop') continue
    if (fields[type].includes(key)) string(key)
  }
  if (type === 'run.stop') {
    string('runId', 512, false)
    string('requestId', 512, false)
  }
  if (fields[type].includes('title')) string('title', 200)
  if (
    fields[type].includes('query') &&
    input.query !== undefined &&
    (typeof input.query !== 'string' || input.query.length > 200 || input.query.includes('\0'))
  )
    return fail()
  if (fields[type].includes('cursor')) string('cursor', 4096, false)
  if (type === 'run.start') string('prompt', 256_000)
  if (type === 'run.resume') string('prompt', 256_000, false)
  if (type === 'run.steer') string('message', 32_000)
  if ((type === 'run.start' || type === 'run.steer') && input.scopeQuote !== undefined && !isAgentSelectionQuote(input.scopeQuote)) return fail()
  if (type === 'run.steer') string('focusToken', 512, false)
  if(type==='resources.pick'&&input.selection!==undefined&&!['files','directory'].includes(input.selection as string))return fail()
  if (type === 'resources.import' && !isAgentAttachmentBatch(input.files)) return fail()
  if (type === 'interaction.answer') string('answer', 32_000)
  if (type === 'settings.commandMode' && !['ask', 'auto', 'full'].includes(input.commandMode as string))
    return fail()
  if (type === 'conversations.create' && input.sourcePaths !== undefined &&
      (!Array.isArray(input.sourcePaths) || !input.sourcePaths.length || input.sourcePaths.length > 20 ||
      input.sourcePaths.some(path => typeof path !== 'string' || !path.trim() || path.length > 4096 || path.includes('\0')))) return fail()
  if (type === 'conversations.create' && input.background !== undefined && typeof input.background !== 'boolean') return fail()
  if (type === 'conversations.archive' && typeof input.archived !== 'boolean') return fail()
  if (
    type === 'conversations.list' &&
    input.includeArchived !== undefined &&
    typeof input.includeArchived !== 'boolean'
  )
    return fail()
  if (type === 'conversations.delete' && input.confirmed !== true) return fail()
  if (
    type === 'conversations.export' &&
    (!['markdown', 'json'].includes(input.format as string) ||
      typeof input.includeToolDetails !== 'boolean')
  )
    return fail()
  if (
    fields[type].includes('limit') &&
    input.limit !== undefined &&
    (!Number.isSafeInteger(input.limit) ||
      (input.limit as number) < 1 ||
      (input.limit as number) > 200)
  )
    return fail()
  if (
    type === 'skills.list' &&
    input.offset !== undefined &&
    (!Number.isSafeInteger(input.offset) ||
      (input.offset as number) < 0 ||
      (input.offset as number) > 1_000_000)
  )
    return fail()
  if (type === 'run.start') {
    string('focusToken', 512, false)
    if (input.taskModel !== undefined && input.taskModel !== 'writing' && input.taskModel !== 'planning') return fail()
    if (
      input.presentationMode !== undefined &&
      !['auto', 'image-guided', 'native'].includes(input.presentationMode as string)
    )
      return fail()
    if (
      input.skillIds !== undefined &&
      (!Array.isArray(input.skillIds) ||
        input.skillIds.length > 32 ||
        input.skillIds.some((id) => typeof id !== 'string' || !id || id.length > 512))
    )
      return fail()
  }
  if (
    type === 'interaction.answer' &&
    input.decision !== undefined &&
    !['allow', 'allow-task', 'deny', 'cancel'].includes(input.decision as string)
  )
    return fail()
  if (type === 'review.decision') {
    string('runId', 512, false)
    string('operationId', 512, false)
    string('summary', 2000, false)
    if (input.decision !== 'accept' && input.decision !== 'revert') return fail()
  }
  if (
    type === 'checkpoints.restore' &&
    (typeof input.expectedFingerprintHash !== 'string' ||
      !/^[a-f0-9]{64}$/.test(input.expectedFingerprintHash))
  )
    return fail()
  return input as unknown as AgentUiCommand
}

declare global {
  interface Window {
    agentRuntime?: AgentRuntimeBridge
  }
}
