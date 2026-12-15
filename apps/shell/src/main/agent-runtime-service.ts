import { cancelledStart, waitForRuntime } from '../../../../packages/agent-runtime/src/runtime-start-control'
import { randomUUID } from 'node:crypto'
import { basename, normalize, resolve } from 'node:path'
import type { WebContents } from 'electron'
import { canonicalPathKey, ConversationIndex, INITIAL_DOCUMENT_CONVERSATION, type DocumentIdentity } from '@neuprose/project-store'
import {
  parseAgentUiCommand,
  parseProjectCitation,
  workspaceFactSourceKey,
  prepareAgentSelectionQuote,
  type AgentAttachmentFile,
  type AgentUiCommand,
  type AgentToolPaletteEntry,
  type AgentUiReply,
  type AgentUiEvent,
  type AgentDocumentKind,
  type AgentRuntimeSnapshot,
  type AgentMessageProjection,
  type AgentTaskProjection,
  type AgentSubtaskTranscript,
  type AgentToolCallItem,
  type AgentTokenUsage,
  type AgentInteractionProjection,
  type AgentToolArgumentProjection,
  type AgentUsageProjection,
  type AgentSelectionQuote,
  type AgentConversationView,
  type AgentEditTarget,
  type AgentReviewDecisionKind,
  type AgentReviewDecisionProjection,
} from '../../../../packages/agent-runtime/src/ui-contracts'
import {
  RuntimeError,
  scopeKey,
  type ConversationScope,
  type DocumentKind,
  type ResolvedScope,
  type RuntimeEvent,
  type RuntimeRun,
  type RuntimeStartInput,
  type RuntimeToolArgumentEvent,
} from '../../../../packages/agent-runtime/src/types'
import type { CommandMode } from '../shared/home-api'
import type { ContinuityMessage } from './project-continuity'
import type { SkillCatalog } from './skill-catalog'
import { formatAgentConversationExport } from './agent-conversation-export'
import { correlateHistoryMessageRuns } from './agent-message-run-correlation'
import { HOME_KNOWLEDGE_WORKSPACE_KEY } from './home-agent-workspace'
import { isInsideRoot } from './folder-tree'
import { wordTemplateDraftContextMarker } from '../../../docs/src/shared/word-templates'
import { formatTaskDisplayPrompt } from '../../../docs/src/shared/format-task'
import type { SlideEvidenceStatus } from '../../../slides/src/shared/ipc'
import { readResearchLocation } from '../../../../packages/pipelines/src/slides/slide-evidence'

export interface RuntimeDocumentDescriptor {
  kind: DocumentKind
  title: string
  filePath?: string
  nativeOpenEpoch?: number
  projectDirectory?: string
  stableCreationKey?: string
}

export type ShellRuntimeSnapshot = Omit<AgentRuntimeSnapshot, 'document'> & {
  document: Omit<AgentRuntimeSnapshot['document'], 'kind'> & { kind: DocumentKind }
}
type ShellRuntimeReply = Exclude<AgentUiReply, { ok: true }> |
  (Omit<Extract<AgentUiReply, { ok: true }>, 'snapshot'> & { snapshot?: ShellRuntimeSnapshot })
type SnapshotEvent = Extract<AgentUiEvent, { snapshot: AgentRuntimeSnapshot }>
export type ShellRuntimeEvent = Exclude<AgentUiEvent, SnapshotEvent> |
  (Omit<SnapshotEvent, 'snapshot'> & { snapshot: ShellRuntimeSnapshot })

export interface RuntimeHistoryPage {
  messages: AgentMessageProjection[]
  nextCursor?: string
  highWater?: string
}
export interface AgentRuntimeFacade {
  start(input: RuntimeStartInput, signal?: AbortSignal): Promise<RuntimeRun>
  cancel(input: { scope: ConversationScope; runId?: string; requestId?: string }): Promise<unknown>
  cancelSubtask?(input: {
    scope: ConversationScope
    runId: string
    childSessionId: string
  }): Promise<{ childSessionIds: string[]; confirmed: true }>
  toolArgumentStreams?(scope: ConversationScope): AgentToolArgumentProjection[]
  usage?(scope: ConversationScope, runId: string): AgentUsageProjection | undefined
  steer(input: { scope: ConversationScope; runId: string; text: string; scopeQuote?: AgentSelectionQuote }): Promise<unknown>
  history(scope: ConversationScope, options: { cursor?: string; limit: number }): Promise<unknown>
  subtaskHistory?(input: {
    scope: ConversationScope
    runId: string
    childSessionId: string
    cursor?: string
    limit?: number
  }): Promise<AgentSubtaskTranscript>
  subscribe(scope: ConversationScope, listener: (event: RuntimeEvent) => void): () => void
  reconcile?(input: { scope: ConversationScope; runId: string }): Promise<RuntimeRun>
  getRun(scope: ConversationScope, runId: string): RuntimeRun
  getInputByRequest?(scope: ConversationScope, requestId: string): { scopeQuote?: AgentSelectionQuote } | undefined
  replay(
    scope: ConversationScope,
    cursor?: string,
    limit?: number,
  ): { events: RuntimeEvent[]; highWater: string; reset: boolean; runs: RuntimeRun[] }
  answer?(input: {
    scope: ConversationScope
    runId: string
    interactionId: string
    answer: string
    decision?: 'allow' | 'allow-task' | 'deny' | 'cancel'
  }): Promise<unknown>
  pendingInteractions?(scope: ConversationScope): AgentInteractionProjection[]

  prewarm?(scope: ConversationScope): Promise<void>

  hasPendingNewSessionAdmission?(scope: ConversationScope): boolean
  close(): Promise<void>
}
export interface AgentRuntimeServiceHost {
  index: ConversationIndex
  skills: SkillCatalog
  isSkillEnabled?(skillId: string): boolean

  listTools?(target: ResolvedScope): Promise<AgentToolPaletteEntry[]>
  describe(wc: WebContents): RuntimeDocumentDescriptor | undefined
  isForeground?(wc: WebContents): boolean
  prewarmHost?(): void
  canPrewarm?(): boolean
  retireIdleWorkers?(): Promise<void>
  prepareDocument?(wc: WebContents): Promise<void>
  bind(wc: WebContents, document: DocumentIdentity, hostEpoch: number): void
  shareAuthority?(first: WebContents, second: WebContents): boolean
  readWorkspace(wc: WebContents): Promise<{ revision: string; value: unknown }>
  readSelectionQuote?(wc: WebContents, focusToken: string, expected: { documentId: string; workspaceId: string; hostEpoch: number; kind: AgentDocumentKind }): Promise<unknown>
  runtime(): AgentRuntimeFacade
  runtimeAvailability(): { state: 'ready' | 'starting' | 'unavailable'; detail?: string }
  commandMode?(): CommandMode
  setCommandMode?(mode: CommandMode): void | Promise<void>
  admittedInput?(scope: ConversationScope, runId: string): { prompt: string; userPrompt?: string; scopeQuote?: AgentSelectionQuote } | undefined
  publish(wc: WebContents, event: ShellRuntimeEvent): void
  putContextResource?(input: {
    sourceScope: ConversationScope
    messages: AgentMessageProjection[]
  }): { resourceId: string; contentHash: string; version: string }
  continuationHistory?(scope: ConversationScope): AgentMessageProjection[]
  continuationCitation?(scope: ConversationScope, key: string): { name: string; version: string; anchor: string } | undefined
  openProjectSource?(path: string, version: string, anchor: string, directory: string, origin?: WebContents, checkScope?: () => boolean): Promise<void>
  decideProjectReview?(scope: ConversationScope, command: Extract<AgentUiCommand, { type: 'workspace.review' }>): Promise<void>
  pickSourcePaths?(wc: WebContents, directory: string): Promise<string[]>
  pickWorkspaceDirectory?(wc: WebContents): Promise<string | undefined>
  sharesWindow?(first: WebContents, second: WebContents): boolean
  attachmentPresentation?(scope: ConversationScope, ref: ReturnType<ConversationIndex['listReferences']>[number]): NonNullable<AgentRuntimeSnapshot['references']>[number]['attachment']
  pickResources?(
    wc: WebContents,
    scope: ConversationScope,
    selection?: 'files' | 'directory',
  ): Promise<{ attached: number; notices: string[] }>
  importResources?(
    wc: WebContents,
    scope: ConversationScope,
    files: AgentAttachmentFile[],
  ): Promise<{ attached: number; notices: string[] }>
  openResource?(
    scope: ConversationScope,
    referenceId: string,
  ): Promise<Extract<AgentUiReply, { ok: true }>['resourcePreview']>
  previewResource?(
    scope: ConversationScope,
    referenceId: string,
  ): Promise<NonNullable<Extract<AgentUiReply, { ok: true }>['resourcePreview']>>
  detachSourceRun?(wc: WebContents, run: RuntimeRun): Promise<boolean>
  attachLegacy?(
    wc: WebContents,
    document: DocumentIdentity,
    path: string | undefined,
    conversationId: string | undefined,
  ): void
  legacyList?(scope: ConversationScope): NonNullable<AgentRuntimeSnapshot['legacyHistories']>
  legacyRead?(
    scope: ConversationScope,
    resourceId: string,
    cursor?: string,
    limit?: number,
  ): NonNullable<Extract<AgentUiReply, { ok: true }>['legacyPage']>
  listCheckpoints?(
    wc: WebContents,
    scope: ConversationScope,
  ): Promise<NonNullable<Extract<AgentUiReply, { ok: true }>['checkpoints']>>
  inspectCheckpoint?(
    wc: WebContents,
    scope: ConversationScope,
    checkpointId: string,
  ): Promise<NonNullable<Extract<AgentUiReply, { ok: true }>['checkpointInspection']>>
  restoreCheckpoint?(
    wc: WebContents,
    scope: ConversationScope,
    input: { checkpointId: string; expectedFingerprintHash: string },
  ): Promise<void>
  recordReviewDecision?(input: {
    scope: ConversationScope
    runId?: string
    decision: AgentReviewDecisionKind
    operationId?: string
    summary?: string
  }): Promise<AgentReviewDecisionProjection> | AgentReviewDecisionProjection
  listReviewDecisions?(scope: ConversationScope): readonly AgentReviewDecisionProjection[]

  generateConversationTitle?(input: {
    prompt: string
    response: string
    documentKind: DocumentKind
    documentTitle: string
  }): Promise<string | undefined>
}

export const REVIEW_DECISION_PROMPT_MARKER = '\n\n[Neuprose 宿主审阅反馈]\n'

export function formatReviewDecisionPromptSuffix(
  decisions: readonly AgentReviewDecisionProjection[],
): string {
  if (!decisions.length) return ''
  const lines = decisions.map((item) => {
    const meta = [
      item.runId ? `runId=${item.runId}` : '',
      item.operationId ? `operationId=${item.operationId}` : '',
    ]
      .filter(Boolean)
      .join(', ')
    const metaTag = meta ? ` (${meta})` : ''
    const summaryTag = item.summary ? `：${item.summary}` : ''
    if (item.decision === 'revert') {
      return `- 用户已在编辑器中点击“撤销”（revert）${metaTag}${summaryTag}，上一轮 AI 对文档所做的改动已被回退且不再存在于当前文档中。继续操作前请重新读取最新文档内容（get_document_context / read_blocks / read_source），切勿假设上一轮改动仍在文档内。`
    }
    return `- 用户已在编辑器中点击“保留”（accept）${metaTag}${summaryTag}，已确认保留上一轮 AI 对文档所做的改动。`
  })
  return `${REVIEW_DECISION_PROMPT_MARKER}${lines.join('\n')}`
}

export function stripReviewDecisionPromptSuffix(text: string): string {
  const idx = text.indexOf(REVIEW_DECISION_PROMPT_MARKER)
  return idx >= 0 ? text.slice(0, idx) : text
}
interface ClientBinding {
  wc: WebContents
  document: DocumentIdentity
  nativeOpenEpoch?: number
  firstSavedPath?: string
  pendingCopyPath?: string
  path?: string
  projectDirectory?: string
  stableCreationKey?: string
  epoch: number
  workspaceInvalidated?: boolean
  workspaceFence?: Promise<void>
  selectedConversationId?: string
  projectWorkspaceId?: string
  initialProjectWorkspaceId?: string
  conversationView?: AgentConversationView
  unsubscribe?: () => void
  pendingEvents: RuntimeEvent[]
  refreshTimer?: ReturnType<typeof setTimeout>
  streamFallbackTimer?: ReturnType<typeof setTimeout>
  prewarmTimer?: ReturnType<typeof setTimeout>
  refreshing: boolean
  refreshPending: boolean
  refreshImmediate?: boolean
  lastSnapshot?: ShellRuntimeSnapshot
  replacesDocumentId?: string
  replacesConversationId?: string
  streams: Map<string, { runId: string; chunks: string[]; length: number; chunkSeq: number }>
  streamLength: number
  lostStreamRuns?: Set<string>
}
const ACCOUNT = 'local'
const savedProjectFiles = new Set([
  'folder_export_slide_sources',
  'folder_create_format_copy',
  'folder_merge_word_reviews', 'folder_create_text', 'folder_create_pptx', 'folder_create_interview_notes', 'folder_create_workflow',
  'folder_save_workflow_step', 'folder_save_evidence_list', 'folder_create_source_basket', 'folder_save_excerpt', 'folder_reuse_excerpt', 'folder_create_table_report',
  'folder_create_periodic_table_report',
  'folder_create_delivery', 'folder_create_presentation_variant', 'folder_save_outline_options', 'files_commit', 'pdf_extract_pages',
])
const singleProjectSources = new Set([
  'folder_preview_format_copy',
  'folder_read', 'folder_table_summary', 'folder_check_facts', 'folder_read_selected', 'folder_presentation_outline', 'folder_review_draft',
])
const multipleProjectSources = new Set([
  'folder_check_slide_sources', 'folder_export_slide_sources',
  'folder_create_format_copy',
  'folder_compare_tables', 'folder_search', 'folder_merge_word_reviews', 'folder_check_claim', 'folder_save_evidence_list',
  'folder_recheck_evidence_list', 'folder_recheck_table_report', 'folder_create_source_basket', 'folder_save_excerpt', 'folder_reuse_excerpt', 'folder_save_outline_options',
  'folder_create_periodic_table_report',
])
const terminal = new Set(['completed', 'partial', 'cancelled', 'interrupted', 'failed'])
function runtimePhase(run: RuntimeRun, events: RuntimeEvent[]): AgentTaskProjection['runtimePhase'] {
  if (run.status === 'queued') return 'preparing'
  if (run.status !== 'running') return
  for (let i = events.length - 1; i >= 0; i--) {
    const event = events[i]!
    if (event.runId !== run.runId) continue
    const body = event.payload as { sessionId?: string; event?: { type?: string } } | undefined
    if (body?.sessionId && run.sessionId && body.sessionId !== run.sessionId) continue
    if (event.kind === 'delta' || event.kind === 'tool-arguments') return 'generating'
    switch (body?.event?.type) {
      case 'turn/end': return 'verifying'
      case 'llm/retry':
      case 'llm/retry-started': return 'retrying'
      case 'tool/call': return
      case 'tool/result':
      case 'step/start':
      case 'request/header': return 'waiting'
    }
  }
  return 'preparing'
}

function projectedRunStatus(status: string): AgentTaskProjection['status'] | undefined {
  if (status === 'cancelling') return 'fencing'
  if (status === 'cancelled') return 'stopped'
  if (status === 'waiting_tool' || status === 'waiting_user') return 'waiting'
  if (status === 'verifying') return 'running'
  return [
    'queued',
    'running',
    'waiting',
    'fencing',
    'stopped',
    'completed',
    'partial',
    'failed',
    'interrupted',
    'unknown',
  ].includes(status)
    ? (status as AgentTaskProjection['status'])
    : undefined
}
const readOnlyCommands = new Set<AgentUiCommand['type']>([
  'bootstrap',
  'conversations.list',
  'conversations.export',
  'history',
  'events.replay',
  'skills.list',
  'skills.load',
  'resources.preview',
  'checkpoints.list',
  'checkpoints.inspect',
  'legacy.read',
])

function errorReply(error: unknown): Exclude<AgentUiReply, { ok: true }> {
  const detail = error instanceof Error ? error.message : 'Agent runtime failed'
  const code =
    error && typeof error === 'object' && 'code' in error && typeof error.code === 'string'
      ? error.code
      : (/^[A-Z][A-Z0-9_]+(?=:|$)/.exec(detail)?.[0] ?? 'INTERNAL_ERROR')

  const safe =
    code === 'CANCELLED' ||
    /^(?:INVALID_|CAPABILITY_|CONVERSATION_|DOCUMENT_|HOST_|SESSION_|RUN_|SUBTASK_|REVISION_|WRITE_|FENCE_|COMMIT_|CURSOR_|SKILL_|MODEL_|BUDGET_|PROTOCOL_|IDEMPOTENCY_|RUNTIME_|REFERENCE_|FOCUS_|HANDLE_)/.test(
      code,
    )
  return {
    ok: false,
    error: {
      code,
      message: safe ? detail.slice(0, 2000) : 'Agent 服务未完成请求。',
      sideEffect:
        code === 'COMMIT_OUTCOME_UNKNOWN' ||
        (error &&
          typeof error === 'object' &&
          'sideEffect' in error &&
          error.sideEffect === 'may-have-occurred')
          ? 'may-have-occurred'
          : 'none',
    },
  }
}

interface PendingShellStart {
  wc: WebContents
  conversationId: string
  requestId: string
  abort: AbortController
  scope?: ConversationScope
}

export class AgentRuntimeService {
  private readonly pendingStarts = new Set<PendingShellStart>()
  private readonly clients = new Map<number, ClientBinding>()
  private readonly pendingWorkflowBindings = new WeakMap<WebContents, Promise<void>>()
  private readonly observedContents = new WeakSet<WebContents>()
  private commandModeWriteTail: Promise<void> = Promise.resolve()
  private homeWorkspaceDocumentId?: string

  private runtimeDocumentKind(document: DocumentIdentity): DocumentKind {
    return document.accountScope === ACCOUNT && document.documentId === this.homeWorkspaceDocumentId
      ? 'workspace'
      : document.kind
  }
  private readonly bootId = randomUUID()
  private readonly autoTitleAttempted = new Set<string>()
  private readonly fallbackReviewDecisions = new Map<
    string,
    Array<AgentReviewDecisionProjection & { deliveredToRunId?: string }>
  >()
  private readonly fallbackReviewEvents = new Map<string, RuntimeEvent[]>()
  private fallbackSequence = 0
  // 同一界面重新绑定到已有会话时，投影序号仍不能倒退。
  private projectionSequence = 0
  private epoch = 0
  private closing = false
  constructor(private readonly host: AgentRuntimeServiceHost) {}

  private normalizeAutoTitle(raw: string): string | undefined {
    const firstLine = (
      raw
        .replace(/\r/g, '\n')
        .split('\n')
        .find((line) => line.trim().length > 0) ?? ''
    ).trim()
    const cleaned = firstLine
      .replace(/^(?:标题|title|会话标题)\s*[:：]\s*/i, '')
      .replace(/^["'“”‘’《》【】「」]+|["'“”‘’《》【】「」。.!！?？:：]+$/g, '')
      .replace(/\s+/g, ' ')
      .trim()
    if (!cleaned) return undefined
    return cleaned.length > 48 ? `${cleaned.slice(0, 47)}…` : cleaned
  }

  private maybeAutoGenerateConversationTitle(
    client: ClientBinding,
    scope: ConversationScope,
    document: DocumentIdentity,
    conversation: { status?: string; titleEditedByUser?: boolean; autoTitled?: boolean } | undefined,
    runs: readonly RuntimeRun[],
    messages: readonly AgentMessageProjection[],
  ): void {
    if (!this.host.generateConversationTitle || this.closing) return
    if (!conversation || conversation.status !== 'active' || conversation.titleEditedByUser || conversation.autoTitled)
      return
    const key = JSON.stringify([scope.accountScope, scope.documentId, scope.conversationId])
    if (this.autoTitleAttempted.has(key)) return
    if (!runs.some((run) => run.status === 'completed' || run.status === 'partial')) return
    const userMessages = messages.filter((msg) => msg.role === 'user' && msg.text.trim().length > 0)
    if (userMessages.length !== 1) return
    const firstAssistant = messages.find(
      (msg) => msg.role === 'assistant' && msg.completed && msg.text.trim().length > 0,
    )
    if (!firstAssistant) return
    this.autoTitleAttempted.add(key)
    const prompt = userMessages[0]!.text
    const response = firstAssistant.text
    void (async () => {
      try {
        const rawTitle = await this.host.generateConversationTitle!({
          prompt,
          response,
          documentKind: this.runtimeDocumentKind(document),
          documentTitle: document.title,
        })
        if (this.closing || typeof rawTitle !== 'string') return
        const normalized = this.normalizeAutoTitle(rawTitle)
        if (!normalized) return
        const updated = this.host.index.applyAutoConversationTitle(scope, normalized)
        if (
          updated &&
          !this.closing &&
          !client.wc.isDestroyed() &&
          client.document.documentId === scope.documentId
        ) {
          void this.refresh(client).catch(() => {

          })
        }
      } catch {

      }
    })()
  }

  private async client(
    wc: WebContents,
    bindExisting = true,
    signal?: AbortSignal,
    copySource?: ConversationScope,
  ): Promise<ClientBinding> {
    if (signal?.aborted) throw cancelledStart()
    if (this.closing || wc.isDestroyed()) throw new Error('HOST_UNAVAILABLE: editor is closing')
    await this.host.prepareDocument?.(wc)
    // Activation or preload can enter client() before the target handoff reserves this view.
    const workflowBinding = this.pendingWorkflowBindings.get(wc)
    if (workflowBinding) await workflowBinding
    if (signal?.aborted) throw cancelledStart()
    if (this.closing || wc.isDestroyed())
      throw new Error('DOCUMENT_CLOSED: editor closed before becoming ready')
    const descriptor = this.host.describe(wc)
    if (!descriptor) throw new Error('CAPABILITY_DENIED: sender is not a document editor')
    const isHomeWorkspace = descriptor.kind === 'workspace'
    if (
      isHomeWorkspace &&
      (descriptor.stableCreationKey !== HOME_KNOWLEDGE_WORKSPACE_KEY || descriptor.filePath !== undefined)
    )
      throw new Error('CAPABILITY_DENIED: invalid knowledge workspace identity')
    const previous = this.clients.get(wc.id)
    // Docs commits its native identity synchronously, before the deferred open
    // notification. Bootstrap can observe either side of that transition.
    const openingSavedCopy = previous?.pendingCopyPath && previous.pendingCopyPath === descriptor.filePath
    if (previous && descriptor.nativeOpenEpoch !== previous.nativeOpenEpoch && !openingSavedCopy) {
      await this.fenceWorkspaceClient(previous)
      const next = await this.client(wc, bindExisting, signal, copySource)
      if (previous.document.documentId !== next.document.documentId)
        next.replacesDocumentId = previous.document.documentId
      return next
    }
    if (
      previous &&
      this.runtimeDocumentKind(previous.document) === descriptor.kind &&
      !previous.workspaceInvalidated &&
      previous.path === descriptor.filePath &&
      previous.stableCreationKey === descriptor.stableCreationKey
    ) {
      if (bindExisting) this.host.bind(wc, previous.document, previous.epoch)
      return previous
    }
    if (
      previous &&
      !copySource &&
      !previous.workspaceInvalidated &&
      !previous.path &&
      descriptor.filePath &&
      (previous.stableCreationKey === descriptor.stableCreationKey || descriptor.stableCreationKey === undefined) &&
      this.runtimeDocumentKind(previous.document) === descriptor.kind
    ) {
      if (bindExisting) this.host.bind(wc, previous.document, previous.epoch)
      previous.document = this.host.index.bindLocation({
        accountScope: ACCOUNT,
        documentId: previous.document.documentId,
        location: descriptor.filePath,
        title: descriptor.title,
      })
      previous.firstSavedPath = descriptor.filePath
      previous.path = descriptor.filePath
      previous.nativeOpenEpoch = descriptor.nativeOpenEpoch
      delete previous.pendingCopyPath
      previous.stableCreationKey = descriptor.stableCreationKey
      this.joinProjectOnFirstSave(previous)
      return previous
    }
    if (previous) {
      if (this.runtimeDocumentKind(previous.document) === 'latex')
        await this.fenceWorkspaceClient(previous)
      else await this.closeClient(previous)
      // 等待围栏期间可能再次切换工作区，或由另一个调用完成绑定。
      return this.client(wc, bindExisting, signal, copySource)
    }
    if (descriptor.kind === 'docs' && descriptor.filePath) {
      const location = canonicalPathKey(descriptor.filePath)
      for (const peer of this.clients.values()) {
        if (peer.document.kind === 'docs' && peer.path && !peer.wc.isDestroyed() &&
            canonicalPathKey(peer.path) === location && !this.host.shareAuthority?.(wc, peer.wc))
          throw new Error('DOCUMENT_LOCATION_CONFLICT')
      }
    }
    const hostEpoch = ++this.epoch
    const document = this.host.index.openDocument({
      accountScope: ACCOUNT,

      kind: descriptor.kind === 'workspace' ? 'markdown' : descriptor.kind,
      title: descriptor.title || '未命名文档',
      creationKey: descriptor.stableCreationKey ?? `${this.bootId}:${wc.id}:${hostEpoch}`,
      ...(descriptor.filePath ? { location: descriptor.filePath } : {}),
      ...(copySource ? { adoptSavedLocation: true } : {}),
    })
    if (isHomeWorkspace) this.homeWorkspaceDocumentId = document.documentId
    const client: ClientBinding = {
      wc,
      document,
      nativeOpenEpoch: descriptor.nativeOpenEpoch,
      path: descriptor.filePath,
      projectDirectory: descriptor.projectDirectory,
      stableCreationKey: descriptor.stableCreationKey,
      epoch: hostEpoch,
      pendingEvents: [],
      refreshing: false,
      refreshPending: false,
      streams: new Map(),
      streamLength: 0,
    }
    this.host.bind(wc, document, client.epoch)
    this.clients.set(wc.id, client)
    const memberships = this.host.index.listDocumentWorkspaces(ACCOUNT, document.documentId)
    const activeFolder = this.host.index.activeWorkspace(ACCOUNT)
    const projectPath = client.path ?? client.projectDirectory
    if (!copySource && activeFolder && (isHomeWorkspace || (projectPath && isInsideRoot(activeFolder.directory, projectPath)))) {
      this.enterFolder(client, activeFolder.projectWorkspaceId)
      this.host.attachLegacy?.(wc, document, descriptor.filePath, client.selectedConversationId)
      this.observeClientContents(wc)
      return client
    }
    if (!copySource && activeFolder && !projectPath) client.initialProjectWorkspaceId = activeFolder.projectWorkspaceId
    if (memberships.length === 1) client.projectWorkspaceId = memberships[0]!.projectWorkspaceId
    if (copySource) this.continueInCopy(copySource, client)
    const listed = this.host.index.listConversations({
      accountScope: ACCOUNT,
      documentId: document.documentId,
      limit: 200,
    })
    if (!listed.items.length) {
      try {
        const created = this.host.index.createConversation({
          accountScope: ACCOUNT,
          documentId: document.documentId,
          creationKey: INITIAL_DOCUMENT_CONVERSATION,
          title: '新会话',
        })
        client.selectedConversationId = created.conversationId
      } catch (error) {

        if (!(error instanceof Error && error.message === 'CONVERSATION_NOT_FOUND')) throw error
      }
    } else {
      client.selectedConversationId =
        listed.items.find(
          (c) => c.conversationId === listed.selectedConversationId && c.status === 'active',
        )?.conversationId ?? listed.items.find((c) => c.status === 'active')?.conversationId
    }
    this.host.attachLegacy?.(wc, document, descriptor.filePath, client.selectedConversationId)
    this.observeClientContents(wc)
    return client
  }

  private observeClientContents(wc: WebContents): void {
    if (this.observedContents.has(wc)) return
    this.observedContents.add(wc)
    wc.once('destroyed', () => {
      const client = this.clients.get(wc.id)
      const closed = client ? client.workspaceFence ?? this.closeClient(client) : Promise.resolve()
      void closed.then(() => {
        // A new view may have attached while the old run was being fenced.
        if (!this.closing && !this.clients.size) this.releaseIdleWorkers()
      }).catch(() => {})
    })
  }

  private releaseIdleWorkers(): void {
    void this.host.retireIdleWorkers?.().catch(error => console.warn('回收空闲工具进程失败', error))
  }

  private scope(client: ClientBinding, conversationId: string): ConversationScope {
    const scope = {
      accountScope: ACCOUNT,
      documentId: client.document.documentId,
      workspaceId: client.document.workspaceId,
      conversationId,
    }
    try {
      const owner = this.host.index.getConversation(scope)
      return this.withConversationOwner(scope, owner)
    } catch (error) {
      if (!client.projectWorkspaceId || !(error instanceof Error) || error.message !== 'CONVERSATION_NOT_FOUND')
        throw error
      const workspaceScope = { ...scope, projectWorkspaceId: client.projectWorkspaceId }
      return this.withConversationOwner(workspaceScope, this.host.index.getConversation(workspaceScope))
    }
  }

  async continuityOwner(wc: WebContents) {
    if (this.host.describe(wc)?.kind !== 'workspace') throw new Error('Open the Home project folder view.')
    const { document } = await this.client(wc)
    return { accountScope: ACCOUNT, documentId: document.documentId, workspaceId: document.workspaceId }
  }

  async activateContinuity(wc: WebContents, projectWorkspaceId: string, conversationId: string): Promise<void> {
    const owner = await this.continuityOwner(wc)
    const client = this.clients.get(wc.id)
    if (!client || wc.isDestroyed()) throw new Error('Open the Home project folder view.')
    const scope = { ...owner, projectWorkspaceId, conversationId }
    if (!this.host.continuationHistory?.(scope).length) throw new Error('The continued conversation is unavailable.')
    const workspace = this.host.index.getWorkspace(owner.accountScope, projectWorkspaceId)
    this.host.index.taskDirectory(owner.accountScope, projectWorkspaceId, workspace.locationVersion)
    this.host.index.selectConversation(scope)
    this.enterFolder(client, projectWorkspaceId)
    this.host.index.selectWorkspace(owner.accountScope, projectWorkspaceId)
    this.syncFolderTabs(client)
    this.queueRefresh(client, true)
  }

  async continuityHistory(owner: Awaited<ReturnType<AgentRuntimeService['continuityOwner']>>, projectWorkspaceId: string, conversationId: string, cancelled: () => boolean) {
    const folderScope = { ...owner, projectWorkspaceId, conversationId }
    const conversation = this.host.index.getConversation(folderScope)
    if (conversation.status !== 'active' && conversation.status !== 'archived')
      throw new Error('The selected conversation is unavailable.')
    const scope = this.withConversationOwner(folderScope, conversation)
    const runtime = this.host.runtime()
    const runs = runtime.replay(scope).runs
    const saved: ContinuityMessage[] = []
    let cursor: string | undefined, bytes = 0
    const append = (messages: AgentMessageProjection[]) => {
      for (const message of messages) {
        if (!message.completed || (message.role !== 'user' && message.role !== 'assistant') || !message.text.trim()) continue
        const text = message.role === 'user' ? formatTaskDisplayPrompt(message.text).split(/\n+(?:\[Workspace writing brief · defaults for this request\]|Project folder: ")/, 1)[0]! : message.text
        if (!text.trim()) continue
        saved.push({ role: message.role, text })
        bytes += Buffer.byteLength(text)
        if (saved.length > 2000 || bytes > 4 * 1024 * 1024) throw new Error('The selected conversation exceeds the continuation budget.')
      }
    }
    append(this.host.continuationHistory?.(scope) ?? [])
    for (let pageNumber = 0; ; pageNumber++) {
      if (cancelled()) throw new Error('Continuation export cancelled.')
      if (pageNumber >= 500) throw new Error('The selected conversation exceeds the continuation budget.')
      const page = (await runtime.history(scope, { cursor, limit: 200 })) as RuntimeHistoryPage
      append(this.displayFolderPrompts(scope, page.messages ?? [], runs))
      if (!page.nextCursor) break
      if (page.nextCursor === cursor) throw new Error('The selected conversation history changed.')
      cursor = page.nextCursor
    }
    return { conversation, messages: saved }
  }

  private enterFolder(client: ClientBinding, id: string): void {
    const view = { accountScope: ACCOUNT, documentId: client.document.documentId, projectWorkspaceId: id }
    this.host.index.associateDocumentWorkspace(view)
    const page = this.host.index.listConversations({ ...view, limit: 200 })
    let remembered = page.items.find(item => item.conversationId === page.selectedConversationId)
    let cursor = page.nextCursor
    while (page.selectedConversationId && !remembered && cursor) {
      const more = this.host.index.listConversations({ ...view, limit: 200, cursor })
      remembered = more.items.find(item => item.conversationId === page.selectedConversationId)
      cursor = more.nextCursor
    }
    const selected = (remembered?.status === 'active' ? remembered : undefined)
      ?? page.items.find(item => item.status === 'active')
      ?? this.host.index.createConversation({ ...view, creationKey: randomUUID(), title: '新会话' })
    client.projectWorkspaceId = id
    client.conversationView = 'workspace'
    if (client.selectedConversationId !== selected.conversationId) client.replacesConversationId = client.selectedConversationId
    client.selectedConversationId = selected.conversationId
    this.host.index.selectConversation({ ...view, conversationId: selected.conversationId })
    this.watch(client, selected.conversationId)
  }

  private pendingFolderHistories(projectWorkspaceId: string) {
    return this.host.index.pendingFolderHistories(ACCOUNT, projectWorkspaceId,
      scope => this.host.runtime().replay(scope, undefined, 1).runs.length > 0)
  }

  homeWorkspaceDirectory(wc: WebContents): string | undefined {
    const client = this.clients.get(wc.id)
    const id = client?.projectWorkspaceId
    if (!client || client.conversationView !== 'workspace' || !id || this.runtimeDocumentKind(client.document) !== 'workspace') return
    const workspace = this.host.index.getWorkspace(ACCOUNT, id)
    return this.host.index.directoryAvailable(workspace) ? workspace.directory : undefined
  }

  private joinProjectOnFirstSave(client: ClientBinding): void {
    const initialProject = client.initialProjectWorkspaceId
    delete client.initialProjectWorkspaceId
    if (!initialProject || !client.path || client.conversationView || client.projectWorkspaceId) return
    const active = this.host.index.activeWorkspace(ACCOUNT)
    if (active?.projectWorkspaceId !== initialProject || !isInsideRoot(active.directory, client.path)) return
    if (client.selectedConversationId && ([...this.pendingStarts].some(start => start.wc === client.wc) ||
      this.host.runtime().replay(this.scope(client, client.selectedConversationId)).runs.length)) return
    this.enterFolder(client, initialProject)
  }

  private syncFolderTabs(client: ClientBinding): void {
    const id = client.projectWorkspaceId
    if (!id || client.conversationView !== 'workspace') return
    const folder = this.host.index.getWorkspace(ACCOUNT, id)
    for (const peer of this.clients.values()) {
      if (peer === client || peer.wc.isDestroyed() || !this.host.sharesWindow?.(client.wc, peer.wc)) continue
      const projectPath = peer.path ?? peer.projectDirectory
      if (this.runtimeDocumentKind(peer.document) !== 'workspace' && !(projectPath && isInsideRoot(folder.directory, projectPath))) continue
      this.enterFolder(peer, id)
      this.queueRefresh(peer, true)
    }
  }

  private withConversationOwner(
    scope: ConversationScope,
    owner: ReturnType<ConversationIndex['getConversation']>,
  ): ConversationScope {
    if (owner.documentId === scope.documentId) {
      const { conversationDocumentId: _document, conversationWorkspaceId: _workspace, ...identity } = scope
      return identity
    }
    const ownerDocument = this.host.index.getDocument(scope.accountScope, owner.documentId)
    return {
      ...scope,
      conversationDocumentId: owner.documentId,
      conversationWorkspaceId: ownerDocument.workspaceId,
    }
  }

  private editScope(client: ClientBinding, scope: ConversationScope, expected?: string): ConversationScope {
    if (expected && expected !== client.document.documentId)
      throw new Error('EDIT_TARGET_CHANGED: 当前文件已切换，请确认本轮编辑目标后重新发送。')
    const projectWorkspaceId = this.host.index.conversationProjectWorkspaceId(scope)
    if (client.conversationView === 'workspace' && projectWorkspaceId !== client.projectWorkspaceId)
      throw new Error('EDIT_TARGET_CHANGED: 当前会话已切换，请重新发送。')
    const version = projectWorkspaceId ? this.host.index.getWorkspace(ACCOUNT, projectWorkspaceId).locationVersion : undefined
    return { ...scope, ...(projectWorkspaceId ? { projectWorkspaceId } : {}), ...(version ? { projectLocationVersion: version } : {}), editTargetPath: client.path ?? null }
  }

  hasActiveEditorRun(wc: WebContents): boolean {
    const client = this.clients.get(wc.id)
    if (!client) return false
    if ([...this.pendingStarts].some((pending) => pending.wc === wc && !pending.abort.signal.aborted))
      return true
    let cursor: string | undefined
    do {
      const page = this.host.index.listConversations({
        accountScope: ACCOUNT, documentId: client.document.documentId, limit: 200, includeArchived: true, cursor,
      })
      if (page.items.some((item) => this.host.runtime().replay(this.scope(client, item.conversationId)).runs
        .some((run) => run.scope.documentId === client.document.documentId && !terminal.has(run.status))))
        return true
      cursor = page.nextCursor
    } while (cursor)
    return false
  }

  async binding(
    wc: WebContents,
    conversationId?: string,
  ): Promise<{ document: DocumentIdentity; scope?: ConversationScope }> {

    const client = await this.client(wc, false)
    const selected = conversationId ?? client.selectedConversationId
    return {
      document: client.document,
      ...(selected ? { scope: this.scope(client, selected) } : {}),
    }
  }

  async openVerifiedSource(deckPath: string, source: unknown, sender: WebContents): Promise<SlideEvidenceStatus> {
    const location = readResearchLocation(source)
    if (!location || !this.host.openProjectSource) return 'unavailable'
    const index = this.host.index
    const boundId = this.clients.get(sender.id)?.projectWorkspaceId
    const workspaces = index.listWorkspaces(ACCOUNT).filter(workspace =>
      index.directoryAvailable(workspace) && isInsideRoot(workspace.directory, deckPath))
    const activeId = index.activeWorkspace(ACCOUNT)?.projectWorkspaceId
    const workspace = workspaces.find(item => item.projectWorkspaceId === (boundId ?? activeId)) ??
      (!boundId && workspaces.length === 1 ? workspaces[0] : undefined)
    if (!workspace) return 'unbound'

    const directory = workspace.directory
    const path = resolve(directory, location.sourcePath)
    const checkScope = () => {
      if (sender.isDestroyed()) return false
      const origin = this.host.describe(sender)
      if (!origin?.filePath || origin.kind !== 'slides' || resolve(origin.filePath) !== resolve(deckPath)) return false
      const currentBinding = this.clients.get(sender.id)?.projectWorkspaceId
      if (currentBinding && currentBinding !== workspace.projectWorkspaceId) return false
      try {
        return index.taskDirectory(ACCOUNT, workspace.projectWorkspaceId, workspace.locationVersion) === directory &&
          isInsideRoot(directory, deckPath)
      } catch { return false }
    }
    if (!checkScope()) return 'unbound'
    if (!isInsideRoot(directory, path)) return 'outside-project'
    try {
      await this.host.openProjectSource(path, 'bytes:' + location.sha256, location.anchor, directory, undefined, checkScope)
      return 'opened'
    } catch (error) {
      if (!checkScope()) return 'unbound'
      if (error instanceof RuntimeError) {
        switch (error.code) {
          case 'CAPABILITY_DENIED': return 'outside-project'
          case 'REVISION_CONFLICT': return 'changed'
          case 'RESOURCE_UNAVAILABLE': return 'missing'
          case 'CAPABILITY_UNSUPPORTED': return 'position-unavailable'
        }
      }
      if ((error as NodeJS.ErrnoException | undefined)?.code === 'ENOENT') return 'missing'
      return 'unavailable'
    }
  }

  private readonly pendingNavigationPrewarms = new WeakSet<WebContents>()

  notifyActiveView(wc: WebContents): void {
    if (this.closing || wc.isDestroyed()) return
    if (this.host.isForeground && !this.host.isForeground(wc)) return
    // A bound view warms its own session below. Spawning an extra spare on
    // every return to a warm tab would leave an unused process beside it.
    if (!this.clients.has(wc.id) && this.host.prewarmHost &&
        this.host.canPrewarm?.() !== false && this.host.runtimeAvailability().state === 'ready') {
      this.observeClientContents(wc)
      this.host.prewarmHost()
    }

    if (typeof wc.getURL === 'function' && !wc.getURL()) {
      if (!this.pendingNavigationPrewarms.has(wc)) {
        this.pendingNavigationPrewarms.add(wc)
        wc.once('did-navigate', () => {
          this.pendingNavigationPrewarms.delete(wc)
          this.notifyActiveView(wc)
        })
      }
      return
    }
    void (async () => {
      try {
        // Do not allocate an untitled identity just to prewarm a loading tab.
        if (!this.clients.has(wc.id) && this.host.describe(wc)?.nativeOpenEpoch === 0) return
        const client = await this.client(wc, true)
        if (
          this.closing ||
          wc.isDestroyed() ||
          this.clients.get(wc.id) !== client ||
          !client.selectedConversationId
        )
          return
        if (this.host.isForeground && !this.host.isForeground(wc)) return
        this.schedulePrewarm(client)
      } catch {

      }
    })()
  }

  private fenceWorkspaceClient(client: ClientBinding): Promise<void> {
    if (client.workspaceFence) return client.workspaceFence
    client.workspaceInvalidated = true
    for (const pending of this.pendingStarts) {
      if (pending.wc === client.wc) pending.abort.abort()
    }
    const fence = this.closeClient(client).finally(() => {
      // 围栏尚未确认时保持旧绑定失效，允许后续请求重新确认。
      client.workspaceFence = undefined
    })
    client.workspaceFence = fence
    return fence
  }

  async notifyWorkspaceChanged(wc: WebContents): Promise<void> {
    const previous = this.clients.get(wc.id)
    if (!previous || this.closing || wc.isDestroyed()) return
    // 即使重新打开同一目录，编辑器的运行态项目和源文件令牌也会更新。
    await this.fenceWorkspaceClient(previous)
    const client = await this.client(wc)
    await this.refreshOpenedClient(wc, previous, client)
  }

  async notifyOpened(wc: WebContents, path: string): Promise<void> {
    const previous = this.clients.get(wc.id)
    if (!previous || this.closing || wc.isDestroyed() || this.host.describe(wc)?.filePath !== path) return
    const client = await this.client(wc)
    if (client.path !== path) return
    await this.refreshOpenedClient(wc, previous, client)
  }

  private async refreshOpenedClient(wc: WebContents, previous: ClientBinding, client: ClientBinding): Promise<void> {
    if (this.closing || wc.isDestroyed() || this.clients.get(wc.id) !== client || client.workspaceInvalidated)
      return
    if (client.document.documentId !== previous.document.documentId)
      client.replacesDocumentId = previous.document.documentId
    if ((client !== previous || !client.unsubscribe) && client.selectedConversationId) {
      this.watch(client, client.selectedConversationId)
      if (!this.host.isForeground || this.host.isForeground(wc)) this.schedulePrewarm(client)
    }
    await this.refresh(client)
  }

  async notifySaved(
    wc: WebContents,
    path: string,
    options: { preserveConversation?: boolean } = {},
  ): Promise<void> {
    const previous = this.clients.get(wc.id)
    if (!previous || previous.workspaceInvalidated) return
    const descriptor = this.host.describe(wc)
    if (previous.nativeOpenEpoch !== undefined) {
      if (descriptor?.filePath !== path) return
      if (descriptor.nativeOpenEpoch !== previous.nativeOpenEpoch) return this.notifyOpened(wc, path)
    }
    const moved = Boolean(previous.path && previous.path !== path)
    const source = previous.path !== path && options.preserveConversation && previous.selectedConversationId
      ? this.scope(previous, previous.selectedConversationId)
      : undefined
    if (!moved) {
      const nextTitle = descriptor?.title ?? previous.document.title
      const firstSave = previous.path === undefined
      const unchanged = previous.path === path && previous.document.title === nextTitle
      try {
        previous.document = this.host.index.bindLocation({
          accountScope: ACCOUNT,
          documentId: previous.document.documentId,
          ...(moved && previous.path ? { previousLocation: previous.path } : {}),
          location: path,
          title: nextTitle,
        })
        previous.path = path
        if (firstSave) {
          previous.firstSavedPath = path
          if (descriptor?.filePath === path) previous.stableCreationKey = descriptor.stableCreationKey
          this.joinProjectOnFirstSave(previous)
        }
        if (!unchanged || previous.unsubscribe) await this.refresh(previous)
        return
      } catch (error) {
        // A different tracked file owns the destination. Keep its history separate.
        if (!source || !(error instanceof Error) || error.message !== 'DOCUMENT_LOCATION_CONFLICT')
          throw error
      }
    }
    const next = await this.client(wc, true, undefined, source)
    if (source && next.selectedConversationId !== source.conversationId)
      this.continueInCopy(source, next)
    if (previous.document.documentId !== next.document.documentId)
      next.replacesDocumentId = previous.document.documentId
    if (next.selectedConversationId) {
      this.watch(next, next.selectedConversationId)
      this.schedulePrewarm(next)
    }
    await this.refresh(next)
  }

  private continueInCopy(source: ConversationScope, target: ClientBinding): void {
    if (target.path) target.document = this.host.index.bindLocation({
      accountScope: ACCOUNT, documentId: target.document.documentId, location: target.path,
    })
    const sourceProject = this.host.index.conversationProjectWorkspaceId(source)
    this.host.index.associateConversation({
      scope: source,
      documentId: target.document.documentId,
      ...(sourceProject ? { projectWorkspaceId: sourceProject } : {}),
    })
    if (sourceProject) target.projectWorkspaceId = sourceProject
    target.selectedConversationId = source.conversationId
    this.host.index.selectConversation(this.scope(target, source.conversationId))
  }

  async linkSavedCopy(sourceWc: WebContents, targetWc: WebContents, path: string): Promise<void> {
    const previous = this.clients.get(sourceWc.id)
    if (!previous?.selectedConversationId) return
    const source = this.scope(previous, previous.selectedConversationId)
    const target = await this.client(targetWc, true, undefined, source)
    if (!target.path) target.pendingCopyPath = path
    const replaced = target.selectedConversationId
    if (replaced !== source.conversationId) {
      this.continueInCopy(source, target)
      if (replaced) target.replacesConversationId = replaced
    }
    this.watch(target, source.conversationId)
    await this.refresh(target)
  }

  async bindWorkflowTarget(wc: WebContents, scope: ConversationScope): Promise<void> {
    if (this.pendingWorkflowBindings.has(wc))
      throw new Error('FENCE_PENDING: workflow target binding is already in progress')
    const binding = Promise.resolve().then(() => this.installWorkflowTarget(wc, scope))
    this.pendingWorkflowBindings.set(wc, binding)
    try {
      await binding
    } finally {
      this.pendingWorkflowBindings.delete(wc)
    }
  }

  private async installWorkflowTarget(wc: WebContents, scope: ConversationScope): Promise<void> {
    await this.host.prepareDocument?.(wc)
    if (this.closing || wc.isDestroyed())
      throw new Error('DOCUMENT_CLOSED: workflow target closed before becoming ready')
    const document = this.host.index.getDocument(scope.accountScope, scope.documentId)
    this.host.index.getConversation(scope)
    const descriptor = this.host.describe(wc)
    if (
      !descriptor ||
      descriptor.kind !== document.kind ||
      document.workspaceId !== scope.workspaceId
    )
      throw new Error('CAPABILITY_DENIED: workflow target is not the created editor')
    const previous = this.clients.get(wc.id)
    if (previous) {
      if (previous.document.documentId === scope.documentId) {
        previous.selectedConversationId = scope.conversationId
        return
      }
      await this.closeClient(previous)
    }
    const bound = descriptor.filePath
      ? this.host.index.bindLocation({
          accountScope: scope.accountScope,
          documentId: document.documentId,
          location: descriptor.filePath,
          title: document.title,
        })
      : document
    const client: ClientBinding = {
      wc,
      document: bound,
      nativeOpenEpoch: descriptor.nativeOpenEpoch,
      path: descriptor.filePath,
      stableCreationKey: descriptor.stableCreationKey,
      epoch: ++this.epoch,
      selectedConversationId: scope.conversationId,
      projectWorkspaceId: scope.projectWorkspaceId,
      pendingEvents: [],
      refreshing: false,
      refreshPending: false,
      streams: new Map(),
      streamLength: 0,
    }
    this.host.bind(wc, bound, client.epoch)
    this.clients.set(wc.id, client)
    this.host.index.selectConversation({
      accountScope: scope.accountScope,
      documentId: scope.documentId,
      conversationId: scope.conversationId,
    })
    this.watch(client, scope.conversationId)
    this.observeClientContents(wc)
  }

  async notifyRenamed(oldPath: string, newPath: string): Promise<void> {
    for (const client of this.clients.values())
      if (client.path === oldPath || (process.platform === 'win32' && client.path &&
        normalize(client.path).toLowerCase() === normalize(oldPath).toLowerCase())) {
        client.document = this.host.index.bindLocation({
          accountScope: ACCOUNT,
          documentId: client.document.documentId,
          previousLocation: client.path!,
          location: newPath,
          title: this.host.describe(client.wc)?.title ?? client.document.title,
        })
        client.path = newPath
        await this.refresh(client)
      }
  }

  resolveScope(scope: ConversationScope, purpose: 'start' | 'history' = 'start', signal?: AbortSignal): ResolvedScope {
    if (signal?.aborted) throw cancelledStart()
    const document = this.host.index.getDocument(scope.accountScope, scope.documentId)
    if (document.workspaceId !== scope.workspaceId)
      throw new Error('CAPABILITY_DENIED: workspace does not belong to document')
    const conversation = this.host.index.getConversation(scope)
    const resolved = this.withConversationOwner(scope, conversation)
    if ((scope.conversationDocumentId !== undefined && scope.conversationDocumentId !== resolved.conversationDocumentId) ||
        (scope.conversationWorkspaceId !== undefined && scope.conversationWorkspaceId !== resolved.conversationWorkspaceId))
      throw new Error('CONVERSATION_SCOPE_MISMATCH: 会话存储身份不匹配。')
    const existing = this.host.index.getSegment(scope)
    if (purpose === 'history')
      return {
        ...resolved,
        documentKind: this.runtimeDocumentKind(document),
        segmentId: existing?.segmentId ?? `unprovisioned:${scope.conversationId}`,
        admissionAllowed: conversation.status === 'active',
        ...(existing?.sessionId ? { sessionId: existing.sessionId } : {}),
      }
    if (conversation.status !== 'active') throw new Error('CONVERSATION_NOT_ACTIVE')
    const segment =
      existing && existing.state !== 'retired'
        ? existing
        : this.host.index.ensureSegment(scope, {
            provisioningKey: existing ? `dsh-root-after:${existing.segmentId}` : 'dsh-root-v1',
            storageHomeId: 'neuprose-runtime-v1',
          })
    if (segment.state === 'needs-reconciliation') throw new Error('SESSION_NEEDS_RECONCILIATION')
    return {
      ...resolved,
      documentKind: this.runtimeDocumentKind(document),
      segmentId: segment.segmentId,
      admissionAllowed: true,
      ...(segment.sessionId ? { sessionId: segment.sessionId } : {}),
    }
  }

  bindSession(
    scope: ConversationScope,
    input: { segmentId: string; sessionId: string; runtimeInstanceId: string },
  ): void {
    this.host.index.bindSegment(scope, input)
  }

  webContentsFor(scope: ConversationScope, purpose: 'live' | 'fence' = 'live'): WebContents {
    const candidates = [...this.clients.values()].filter(
      (c) =>
        !c.wc.isDestroyed() &&
        (purpose === 'fence' || !c.workspaceInvalidated) &&
        c.document.documentId === scope.documentId &&
        c.document.workspaceId === scope.workspaceId &&
        (scope.editTargetPath === undefined || scope.editTargetPath === (c.path ?? null) ||
          // An untitled run may follow its own first save on this binding only.
          (scope.editTargetPath === null && !scope.projectWorkspaceId && c.path === c.firstSavedPath)),
    )
    if (!candidates.length) throw new Error('DOCUMENT_CLOSED: no live target')
    if (
      candidates.some(
        (candidate) =>
          candidate !== candidates[0] &&
          !this.host.shareAuthority?.(candidates[0]!.wc, candidate.wc),
      )
    )
      throw new Error('CAPABILITY_DENIED: multiple independent editor authorities')
    this.scope(candidates[0]!, scope.conversationId)
    return candidates[0]!.wc
  }

  private watch(client: ClientBinding, conversationId: string): void {
    client.unsubscribe?.()
    client.pendingEvents = []
    client.lastSnapshot = undefined
    client.streams.clear()
    client.streamLength = 0
    if (client.streamFallbackTimer) clearTimeout(client.streamFallbackTimer)
    client.streamFallbackTimer = undefined
    client.lostStreamRuns = new Set()
    const scope = this.scope(client, conversationId)

    client.unsubscribe = this.host.runtime().subscribe(scope, (event) => {
      if (
        event.scope.conversationId !== conversationId ||
        client.workspaceInvalidated ||
        this.clients.get(client.wc.id) !== client ||
        client.wc.isDestroyed()
      )
        return
      const transient = event.kind === 'delta' || event.kind === 'tool-arguments'
      if (!transient && client.pendingEvents.length >= 512) {
        client.pendingEvents = []
        this.host.publish(client.wc, {
          type: 'reset',
          documentId: client.document.documentId,
          conversationId,
          reason: '事件缓冲已更新，请重新读取快照。',
        })
      }
      if (!transient) client.pendingEvents.push(event)
      if (event.kind === 'status' && (event.payload as { status?: string } | undefined)?.status === 'cancelled')
        this.publishStoppedRun(client, event)
      if (event.kind === 'tool-arguments') {
        const update = event.payload as RuntimeToolArgumentEvent
        if (
          update.runId === event.runId &&
          [update.sessionId, update.streamMessageId, update.attemptId, update.toolCallId].every(
            (value) => typeof value === 'string' && value.length > 0 && value.length <= 1024,
          ) &&
          Number.isSafeInteger(update.blockIndex) &&
          update.blockIndex >= 0 &&
          Number.isSafeInteger(update.chunkSeq) &&
          update.chunkSeq > 0
        ) {
          const identity = {
            type: 'tool.arguments' as const,
            documentId: client.document.documentId,
            conversationId,
            runId: event.runId,
            sessionId: update.sessionId,
            streamMessageId: update.streamMessageId,
            attemptId: update.attemptId,
            toolCallId: update.toolCallId,
            blockIndex: update.blockIndex,
            chunkSeq: update.chunkSeq,
            ...(typeof update.toolName === 'string' ? { toolName: update.toolName } : {}),
          }
          if (
            update.kind === 'delta' &&
            typeof update.argumentsDelta === 'string' &&
            update.argumentsDelta.length <= 1_048_576
          )
            this.host.publish(client.wc, {
              ...identity,
              kind: 'delta',
              argumentsDelta: update.argumentsDelta,
              truncated: update.truncated === true,
            })
          else if (
            update.kind === 'complete' &&
            typeof update.argumentsText === 'string' &&
            update.argumentsText.length <= 1_048_576
          )
            this.host.publish(client.wc, {
              ...identity,
              kind: 'complete',
              argumentsText: update.argumentsText,
              truncated: update.truncated === true,
            })
          else if (
            update.kind === 'settled' &&
            (update.outcome === 'committed' || update.outcome === 'abandoned')
          )
            this.host.publish(client.wc, {
              ...identity,
              kind: 'settled',
              outcome: update.outcome,
              ...(typeof update.committedMessageId === 'string'
                ? { committedMessageId: update.committedMessageId }
                : {}),
            })
        }
      }
      if (event.kind === 'message') {
        const settled = event.payload as { kind?: string; streamMessageId?: string }
        if (settled.kind === 'stream-settled' && typeof settled.streamMessageId === 'string') {
          const stream = client.streams.get(settled.streamMessageId)
          if (stream) client.streamLength -= stream.length
          client.streams.delete(settled.streamMessageId)
        }
      }
      let streamReset = false
      if (event.kind === 'delta') {
        const delta = event.payload as { messageId?: unknown; chunkSeq?: unknown; text?: unknown }
        if (
          typeof delta?.messageId === 'string' &&
          Number.isSafeInteger(delta.chunkSeq) &&
          (delta.chunkSeq as number) > 0 &&
          typeof delta.text === 'string' &&
          !client.lostStreamRuns?.has(event.runId)
        ) {
          const current = client.streams.get(delta.messageId)
          if (!current || (delta.chunkSeq as number) > current.chunkSeq) {
            const total = client.streamLength + delta.text.length
            const gap = (delta.chunkSeq as number) !== (current?.chunkSeq ?? 0) + 1
            if (gap || total > 1_048_576 || (!current && client.streams.size >= 64)) {

              client.lostStreamRuns ??= new Set()
              client.lostStreamRuns.add(event.runId)
              for (const [id, stream] of client.streams)
                if (stream.runId === event.runId) {
                  client.streamLength -= stream.length
                  client.streams.delete(id)
                }
              streamReset = true
              this.host.publish(client.wc, {
                type: 'reset',
                documentId: client.document.documentId,
                conversationId,
                reason: gap
                  ? '流式正文存在缺页，最终正文将从权威历史恢复。'
                  : '流式缓冲达到上限，最终正文将从权威历史恢复。',
              })
            } else {
              const stream = current ?? { runId: event.runId, chunks: [], length: 0, chunkSeq: 0 }
              if (delta.text) stream.chunks.push(delta.text)
              stream.length += delta.text.length
              stream.chunkSeq = delta.chunkSeq as number
              client.streamLength = total
              if (!current) client.streams.set(delta.messageId, stream)
              this.host.publish(client.wc, {
                type: 'message.delta',
                documentId: client.document.documentId,
                conversationId,
                runId: event.runId,
                messageId: delta.messageId,
                chunkSeq: delta.chunkSeq as number,
                text: delta.text,
              })
            }
          }
        }
      }
      if (transient) {
        if (
          streamReset ||
          (event.kind === 'tool-arguments' &&
            (event.payload as { kind?: unknown } | undefined)?.kind === 'settled')
        )
          this.queueRefresh(client)
        else this.queueStreamFallback(client)
        return
      }
      const urgentRefresh =
        event.kind === 'tool' ||
        event.kind === 'task' ||
        event.kind === 'status' ||
        event.kind === 'interaction' ||
        (event.kind === 'message' &&
          (event.payload as { kind?: unknown } | undefined)?.kind === 'stream-settled')
      this.queueRefresh(client, urgentRefresh)
    })
  }

  private schedulePrewarm(client: ClientBinding, immediate = false): void {
    if (client.prewarmTimer) {
      clearTimeout(client.prewarmTimer)
      client.prewarmTimer = undefined
    }
    if (this.host.isForeground && !this.host.isForeground(client.wc)) return
    const runPrewarm = (): void => {
      if (
        this.closing ||
        client.wc.isDestroyed() ||
        this.clients.get(client.wc.id) !== client ||
        !client.selectedConversationId ||
        (this.host.isForeground && !this.host.isForeground(client.wc))
      )
        return
      if (this.host.canPrewarm?.() === false) {
        this.releaseIdleWorkers()
        return
      }
      if (this.host.runtimeAvailability().state !== 'ready') return
      let scope: ConversationScope
      let status: string
      try {
        scope = this.scope(client, client.selectedConversationId)
        status = this.host.index.getConversation(scope).status
      } catch {
        return
      }
      if (status !== 'active') return
      void this.host.runtime().prewarm?.(this.editScope(client, scope))?.catch(() => {

      })
    }

    if (immediate) {
      runPrewarm()
      return
    }
    client.prewarmTimer = setTimeout(() => {
      client.prewarmTimer = undefined
      runPrewarm()
    }, 150)
    client.prewarmTimer.unref?.()
  }

  private queueRefresh(client: ClientBinding, immediate = false): void {
    if (this.closing || client.workspaceInvalidated || this.clients.get(client.wc.id) !== client || client.wc.isDestroyed()) return
    client.refreshPending = true
    if (immediate) client.refreshImmediate = true
    if (client.refreshing) return
    if (client.refreshTimer) {
      if (!immediate) return
      clearTimeout(client.refreshTimer)
      client.refreshTimer = undefined
    }
    const delay = client.refreshImmediate ? 0 : 100
    client.refreshTimer = setTimeout(() => {
      client.refreshTimer = undefined
      void this.refresh(client).catch(() => {

      })
    }, delay)
  }

  private queueStreamFallback(client: ClientBinding): void {
    if (
      this.closing ||
      this.clients.get(client.wc.id) !== client ||
      client.wc.isDestroyed() ||
      client.streamFallbackTimer
    )
      return
    client.streamFallbackTimer = setTimeout(() => {
      client.streamFallbackTimer = undefined
      this.queueRefresh(client)
    }, 1800)
    client.streamFallbackTimer.unref?.()
  }

  private publishStoppedRun(client: ClientBinding, event: RuntimeEvent): void {
    const previous = client.lastSnapshot
    if (!previous || previous.selectedConversationId !== event.scope.conversationId) return

    let stopped: AgentTaskProjection = { taskId: event.runId, runId: event.runId, title: '\u6587\u6863\u4efb\u52a1', status: 'stopped', receiptIds: [] }
    try { stopped = this.tasks([this.host.runtime().getRun(event.scope, event.runId)], [])[0] ?? stopped }
    catch {   }
    const tasks = previous.tasks.map(task => {
      if (task.taskId === stopped.taskId) return stopped
      if (task.runId === event.runId && ['queued', 'running', 'waiting', 'fencing'].includes(task.status))
        return { ...task, status: 'stopped' as const }
      return task
    })
    if (!tasks.some(task => task.taskId === stopped.taskId)) tasks.push(stopped)
    const messages = previous.messages.map(message => {
      if (message.runId !== event.runId || message.completed) return message
      const stream = client.streams.get(message.messageId)
      return { ...message, completed: true, ...(stream ? { text: stream.chunks.join('') } : {}) }
    })
    for (const [messageId, stream] of client.streams) {
      if (stream.runId !== event.runId || messages.some(item => item.messageId === messageId || item.streamingMessageId === messageId)) continue
      messages.push({ messageId, runId: event.runId, role: 'assistant', text: stream.chunks.join(''), completed: true })
    }
    const snapshot = {
      ...previous,
      messages,
      projectionRevision: ++this.projectionSequence,
      tasks,
      interactions: previous.interactions.filter(item => item.runId !== event.runId),
    }
    client.lastSnapshot = snapshot
    this.host.publish(client.wc, { type: 'snapshot', documentId: client.document.documentId, conversationId: event.scope.conversationId, snapshot })
  }

  private async refresh(client: ClientBinding): Promise<void> {
    if (this.closing || client.workspaceInvalidated || this.clients.get(client.wc.id) !== client || client.wc.isDestroyed()) return
    if (client.refreshing) {
      client.refreshPending = true
      return
    }
    if (client.refreshTimer) clearTimeout(client.refreshTimer)
    client.refreshTimer = undefined
    if (client.streamFallbackTimer) clearTimeout(client.streamFallbackTimer)
    client.streamFallbackTimer = undefined
    client.refreshPending = false
    client.refreshImmediate = false
    client.refreshing = true
    try {
      const conversationId = client.selectedConversationId
      const consumedPending = new Set<RuntimeEvent>()
      const snapshot = await this.snapshot(client, {}, consumedPending)
      if (
        this.closing ||
        client.workspaceInvalidated ||
        this.clients.get(client.wc.id) !== client ||
        conversationId !== client.selectedConversationId ||
        (snapshot.projectionRevision ?? 0) < (client.lastSnapshot?.projectionRevision ?? 0) ||
        client.wc.isDestroyed()
      )
        return
      if (consumedPending.size > 0 && client.pendingEvents.length > 0) {

        client.pendingEvents = client.pendingEvents.filter((event) => !consumedPending.has(event))
      }
      this.host.publish(client.wc, {
        type: 'snapshot',
        documentId: client.document.documentId,
        conversationId,
        ...(client.replacesDocumentId ? { replacesDocumentId: client.replacesDocumentId } : {}),
        ...(client.replacesConversationId ? { replacesConversationId: client.replacesConversationId } : {}),
        snapshot,
      })
    } finally {
      client.refreshing = false

      if (client.refreshPending) this.queueRefresh(client, Boolean(client.refreshImmediate))
    }
  }

  private failureDetailForRun(run: RuntimeRun, events: readonly RuntimeEvent[]): string | undefined {
    const runErr = typeof run.error === 'string' && run.error.trim() ? run.error.trim() : undefined
    if (runErr && !run.sessionId && !run.upstreamMessageId && runErr.startsWith('Runtime process ownership could not be authenticated:')) {
      return '无法验证运行进程，任务未发送至模型，请重试。'
    }
    let transportError: string | undefined
    let lastAttempt: string | undefined
    for (const event of events) {
      if (event.runId !== run.runId) continue
      if (event.kind === 'message') {
        const msgEvent = (event.payload as { event?: { type?: string; data?: Record<string, unknown> } })?.event
        if (msgEvent?.type === 'turn/end') {
          const reason = msgEvent.data?.reason as { kind?: string; error?: { message?: string } } | undefined
          if (reason?.kind === 'error' && typeof reason.error?.message === 'string' && reason.error.message.trim()) {
            transportError = reason.error.message.trim()
          }
        } else if (msgEvent?.type === 'assistant/attempt') {
          lastAttempt = undefined
          const stream = msgEvent.data?.stream
          if (Array.isArray(stream)) {
            for (const chunk of stream) {
              const failureMsg = chunk?.chunk?.reason?.failure?.message
              if (typeof failureMsg === 'string' && failureMsg.trim()) lastAttempt = failureMsg.trim()
            }
          }
        }
      } else if (event.kind === 'error') {
        const payload = event.payload as { code?: unknown; message?: unknown } | undefined
        const code = typeof payload?.code === 'string' ? payload.code.trim() : ''
        const message = typeof payload?.message === 'string' ? payload.message.trim() : ''
        const errorSignal = [code, message].filter(Boolean).join(': ')
        if (errorSignal) transportError = errorSignal
      }
    }

    // DSH terminates a failed request with a generic SERVER event. Keep the
    // concrete status for classification, without displaying raw provider text.
    const terminal = transportError || runErr || ''
    const genericServerError = /Runtime finished with error \(SERVER\)/.test(terminal)
    const signal = !terminal || genericServerError ? lastAttempt || terminal : terminal
    const accountSignal = `${signal} ${runErr ?? ''}`
    if (/ACCOUNT_SIGN_IN_REQUIRED|ACCOUNT_TOKEN_INVALID|请在模型供应商设置中登录 DeepSeek 账号/.test(accountSignal))
      return '请在模型供应商设置中登录 DeepSeek 账号。'
    if (/ACCOUNT_QUOTA_EXCEEDED/.test(accountSignal))
      return 'DeepSeek 账号额度不足，请检查账号余额。'
    if (/bad port/i.test(signal)) {
      return '模型本地连接端口异常，请重试发送；若仍失败请重启应用。'
    }
    if (/initialize timed out.*dsh profile|DSH host\.initialize did not reply/i.test(accountSignal))
      return '本地 Agent 启动超时，尚未向模型发送请求。请稍后重试。'
    const status = signal.match(/\b(500|502|503|504)\b/)?.[1]
    if (status)
      return `模型服务暂时不可用（HTTP ${status}），请稍后重试或切换模型。`
    if (/Connection error|fetch failed|ECONNREFUSED|ENOTFOUND|ETIMEDOUT|ECONNRESET|TRANSPORT|STREAM_CLOSED|TIMEOUT/i.test(signal)) {
      return '连接模型服务失败，请检查模型端点、网络或代理设置后重试。'
    }
    if (/\b(401|403)\b|api[_ ]?key|unauthorized/i.test(signal)) {
      return '模型服务鉴权失败，请检查设置中的 API Key。'
    }
    if (/\b429\b|rate limit|quota/i.test(signal)) {
      return '模型请求频率受限或额度不足，请稍后重试。'
    }
    if (genericServerError) return '模型服务暂时不可用，请稍后重试或切换模型。'
    return signal ? '任务运行失败，请重试。' : undefined
  }

  private displayFolderPrompts(scope: ConversationScope, messages: AgentMessageProjection[], runs: RuntimeRun[]) {
    const byId = new Map<string, RuntimeRun>()
    for (const run of runs) {
      if (!run.scope.projectWorkspaceId) continue
      byId.set(run.runId, run)
      if (run.upstreamMessageId) byId.set(run.upstreamMessageId, run)
    }
    if (!byId.size) return messages
    return messages.map(message => {
      if (message.role !== 'user') return message
      const run = byId.get(message.messageId) ?? byId.get(message.runId ?? '')
      if (!run) return message
      const input = this.host.admittedInput?.(scope, run.runId)
      if (!input || (message.messageId !== run.upstreamMessageId && !message.text.startsWith(input.prompt))) return message
      return { ...message, text: formatTaskDisplayPrompt(input.userPrompt ?? input.prompt) }
    })
  }

  private tasks(runs: RuntimeRun[], events: RuntimeEvent[]): AgentTaskProjection[] {
    const tasks: AgentTaskProjection[] = runs.map((run) => {
      let detail: string | undefined
      if (run.status === 'unknown' || run.dispatch === 'unknown') {
        detail = '运行结果尚待核对。'
      } else if (run.status === 'failed') {
        detail = this.failureDetailForRun(run, events) ?? '任务运行失败，请重试。'
      } else if (run.error) {
        detail = '运行中断或结果尚待核对。'
      } else if (run.status === 'queued') {
        detail = '\u6b63\u5728\u542f\u52a8 AI \u8fd0\u884c\u73af\u5883\u3002'
      }
      const phase = !run.error && run.dispatch !== 'unknown' ? runtimePhase(run, events) : undefined
      return {
        ...(phase ? { runtimePhase: phase } : {}),
        taskId: run.runId,
        runId: run.runId,
        title: '文档任务',
        status: projectedRunStatus(run.status) ?? 'unknown',
        ...(detail ? { detail } : {}),
        receiptIds: [],
      }
    })
    for (const event of events)
      if (event.kind === 'task') {
        const task = event.payload as Partial<AgentTaskProjection>
        if (typeof task?.taskId !== 'string' || typeof task.title !== 'string' || !task.status)
          continue
        const status = projectedRunStatus(task.status)
        if (!status) continue
        const existing = tasks.findIndex((t) => t.taskId === task.taskId)
        const prev = existing >= 0 ? tasks[existing] : undefined
        const role = typeof task.role === 'string' && task.role.trim() ? task.role : prev?.role
        const goal = typeof task.goal === 'string' && task.goal.trim() ? task.goal : prev?.goal
        const progressText =
          typeof task.progressText === 'string' && task.progressText.trim()
            ? task.progressText
            : prev?.progressText
        const errorText =
          typeof task.error === 'string' && task.error.trim() ? task.error : prev?.error
        const startedAt =
          typeof task.startedAt === 'string' && task.startedAt ? task.startedAt : prev?.startedAt
        const endedAt =
          typeof task.endedAt === 'string' && task.endedAt
            ? task.endedAt
            : ['running', 'waiting', 'queued'].includes(status)
              ? undefined
              : prev?.endedAt
        const activeTurnStartedAt =
          typeof task.activeTurnStartedAt === 'string' && task.activeTurnStartedAt
            ? task.activeTurnStartedAt
            : ['running', 'waiting'].includes(status)
              ? prev?.activeTurnStartedAt
              : undefined
        const lastTurnCompleted =
          typeof task.lastTurnCompleted === 'boolean'
            ? task.lastTurnCompleted
            : prev?.lastTurnCompleted
        const finalSummary =
          typeof task.finalSummary === 'string' && task.finalSummary.trim()
            ? task.finalSummary
            : prev?.finalSummary
        const tokenUsage: AgentTokenUsage | undefined =
          task.tokenUsage && typeof task.tokenUsage === 'object'
            ? { ...task.tokenUsage }
            : prev?.tokenUsage
        const toolCalls: AgentToolCallItem[] | undefined = Array.isArray(task.toolCalls)
          ? task.toolCalls
          : prev?.toolCalls
        const projected: AgentTaskProjection = {
          taskId: task.taskId,
          runId: event.runId,
          title: task.title,
          ...(role ? { role } : {}),
          ...(goal ? { goal } : {}),
          ...(progressText ? { progressText } : {}),
          ...(errorText ? { error: errorText } : {}),
          ...(startedAt ? { startedAt } : {}),
          ...(endedAt ? { endedAt } : {}),
          ...(activeTurnStartedAt ? { activeTurnStartedAt } : {}),
          ...(lastTurnCompleted !== undefined ? { lastTurnCompleted } : {}),
          ...(finalSummary ? { finalSummary } : {}),
          ...(tokenUsage ? { tokenUsage } : {}),
          ...(toolCalls ? { toolCalls } : {}),
          status,
          parentTaskId: task.parentTaskId ?? event.runId,
          receiptIds: Array.isArray(task.receiptIds) ? task.receiptIds : prev?.receiptIds ?? [],
          ...(typeof task.detail === 'string' ? { detail: task.detail } : {}),
          ...(typeof task.childSessionId === 'string'
            ? {
                childSessionId: task.childSessionId,
                cancellable: task.cancellable === true && ['running', 'waiting'].includes(status),
              }
            : {}),
        }
        if (existing < 0) tasks.push(projected)
        else tasks[existing] = projected
      }
    for (const event of events)
      if (event.kind === 'tool') {
        const tool = event.payload as {
          stage?: string
          toolName?: string
          result?: Record<string, unknown>
        }
        const task = tasks.find((item) => item.taskId === event.runId)
        if (!task || tool.stage !== 'completed' || !tool.result || typeof tool.result !== 'object')
          continue
        const result = tool.result
        const isSaveTool = savedProjectFiles.has(tool.toolName ?? '')
        if (event.scope.projectWorkspaceId) {
          const readOne = singleProjectSources.has(tool.toolName ?? '')
          const readMany = multipleProjectSources.has(tool.toolName ?? '')
          const sources = readMany && Array.isArray(result.sources) ? [...result.sources] : []
          if (isSaveTool || readOne) sources.push(result)
          for (const item of sources) {
            if (!item || typeof item !== 'object') continue
            const saved = isSaveTool && item === result
            const path = saved ? item.savedPath : item.absolutePath
            const version = saved ? item.sha256 : item.version
            if (typeof path !== 'string' || typeof version !== 'string') continue
            const criteria = item.criteria
            const anchor = typeof item.quoteAnchor === 'string' ? item.quoteAnchor : typeof item.page === 'number' ? 'p. ' + item.page
              : typeof criteria?.range === 'string' ? [criteria.sheet, criteria.range].filter(Boolean).join('!')
              : typeof item.offset === 'number' ? String(item.offset) : ''
            const entry = { path, name: typeof item.path === 'string' ? item.path : basename(path), saved, version, anchor }
            const files = task.projectFiles ??= []
            if (!files.some(f => f.path === path && f.version === version && f.anchor === anchor && f.saved === saved)) files.push(entry)
          }
        }
        if (tool.toolName === 'word_create_format_template' && typeof result.wordDraft === 'string')
          task.wordChatTemplateDraft = result.wordDraft
        if (tool.toolName === 'docs_format_apply' && result.mutated === true) {
          task.wordFormatMutated = true
          delete task.wordReview
        }
        if (['office_get_render_status', 'docs_format_observe', 'docs_format_finish'].includes(tool.toolName ?? '') &&
          Array.isArray(result.observedPages) && typeof result.pageCount === 'number') {
          task.wordReview = { reviewed: result.observedPages.length, total: result.pageCount,
            ...(result.complete === true ? { nativeAuditPassed: true } : {}) }
        }
        for (const id of [
          result.receiptId,
          result.saveId,
          (result.receipt as { commitId?: unknown } | undefined)?.commitId,
        ]) {
          if (typeof id === 'string' && !task.receiptIds.includes(id)) task.receiptIds.push(id)
        }
        if (tool.toolName === 'ppt_create_draft') task.artifactState = 'draft'
        if (tool.toolName === 'ppt_compile_scene' || tool.toolName === 'ppt_patch_scene') {
          task.artifactState = 'draft'
          delete task.quality
          delete task.savedRevision
        }
        if (tool.toolName === 'ppt_publish_draft') task.artifactState = 'preview'
        if (
          tool.toolName === 'ppt_check' &&
          result.issuedBy === 'host-verifier' &&
          Array.isArray(result.checks)
        ) {
          task.quality = {
            checked: result.checks
              .filter((check) => check && typeof check.id === 'string' && check.status === 'passed')
              .map((check) => check.id),
            failed: result.checks
              .filter((check) => check && typeof check.id === 'string' && check.status === 'failed')
              .map((check) => check.id),
            notRun: result.checks
              .filter(
                (check) =>
                  check &&
                  typeof check.id === 'string' &&
                  ['not-run', 'unavailable'].includes(check.status),
              )
              .map((check) => check.id),
          }
        }
        if (tool.toolName === 'image2ppt_control' && result.status === 'published') {
          const rawReceipt = result.receipt
          if (rawReceipt && typeof rawReceipt === 'object' && !Array.isArray(rawReceipt)) {
            const receipt = rawReceipt as Record<string, unknown>
            if (receipt.state === 'saved' && receipt.reopenedSuccessfully === true) {
              task.artifactState = 'saved'
              const savedRevision = typeof receipt.savedRevision === 'string'
                ? receipt.savedRevision
                : receipt.targetRevision
              if (typeof savedRevision === 'string') task.savedRevision = savedRevision
              task.stillDirty = typeof receipt.stillDirty === 'boolean' ? receipt.stillDirty : false
              for (const id of [receipt.operationId, receipt.commitId, receipt.targetRevision, result.receiptId]) {
                if (typeof id === 'string' && id && !task.receiptIds.includes(id)) task.receiptIds.push(id)
              }
            }
          }
        }
        if (tool.toolName === 'ppt_finalize' && typeof result.receiptId === 'string')
          task.artifactState = 'ready'
        if (
          tool.toolName === 'office_save' &&
          typeof result.saveId === 'string' &&
          result.reopenedSuccessfully === true
        ) {
          task.artifactState = 'saved'
          if (typeof result.savedRevision === 'string') task.savedRevision = result.savedRevision
          if (typeof result.stillDirty === 'boolean') task.stillDirty = result.stillDirty
        }
        if (
          tool.toolName === 'office_save' &&
          result.state === 'saved' &&
          typeof result.operationId === 'string' &&
          (result.reopen as { opened?: unknown } | undefined)?.opened === true
        ) {
          task.artifactState = 'saved'
          if (!task.receiptIds.includes(result.operationId))
            task.receiptIds.push(result.operationId)
          if (typeof result.savedRevision === 'string') task.savedRevision = result.savedRevision
          if (typeof result.stillDirty === 'boolean') task.stillDirty = result.stillDirty
        }
      }
    return tasks
  }

  private async snapshot(
    client: ClientBinding,
    options: {
      cursor?: string
      limit?: number
      includeArchived?: boolean
      query?: string
      conversationCursor?: string
      conversationLimit?: number
      skillOffset?: number
      skillLimit?: number
      conversationId?: string
    } = {},
    consumedPending?: Set<RuntimeEvent>,
  ): Promise<ShellRuntimeSnapshot> {
    const projectionRevision = ++this.projectionSequence
    const conversationPage = this.host.index.listConversations({
      accountScope: ACCOUNT,
      documentId: client.document.documentId,
      ...(client.conversationView === 'workspace' && client.projectWorkspaceId
        ? { projectWorkspaceId: client.projectWorkspaceId } : {}),
      limit: options.conversationLimit ?? 200,
      cursor: options.conversationCursor,
      includeArchived: options.includeArchived,
      titleQuery: options.query,
    })
    const conversations = conversationPage.items.map((conversation) => {
      const projectWorkspaceId = conversationPage.workspaceByConversationId?.[conversation.conversationId]
      return { ...conversation, ...(projectWorkspaceId ? { projectWorkspaceId } : {}) }
    })
    let activeEditTarget: AgentEditTarget | undefined
    let messages: AgentMessageProjection[] = [],
      tasks: AgentTaskProjection[] = [],
      interactions: AgentInteractionProjection[] = []
    const settledStreams: NonNullable<AgentRuntimeSnapshot['settledStreams']> = []
    let references: AgentRuntimeSnapshot['references'] = []
    let legacyHistories: AgentRuntimeSnapshot['legacyHistories'] = []
    let toolArgumentStreams: AgentToolArgumentProjection[] = []
    let usage: AgentUsageProjection[] = []
    let reviewDecisions: AgentReviewDecisionProjection[] = []
    let cursor: string | undefined, nextHistoryCursor: string | undefined
    const selectedConversationId = options.conversationId ?? client.selectedConversationId
    if (selectedConversationId) {
      const scope = this.scope(client, selectedConversationId)
      const initialReplay = this.host.runtime().replay(scope, undefined, 500)
      const isLiveDefaultSnapshot = options.cursor === undefined && options.limit === undefined
      const selectedConversation = conversations.find((item) => item.conversationId === selectedConversationId)
      const hasBoundSession =
        Boolean((selectedConversation as { sessionId?: string } | undefined)?.sessionId) ||
        initialReplay.runs.some((run) => Boolean(run.sessionId))
      const skipBlockingColdHistory =
        isLiveDefaultSnapshot &&
        !hasBoundSession &&
        Boolean(this.host.runtime().hasPendingNewSessionAdmission?.(scope))

      const page: RuntimeHistoryPage = skipBlockingColdHistory
        ? { messages: [] }
        : ((await this.host.runtime().history(scope, {
            cursor: options.cursor,
            limit: options.limit ?? 100,
          })) as RuntimeHistoryPage)
      const streamSnapshot = new Map(
        [...client.streams].map(([id, stream]) => [
          id,
          { runId: stream.runId, text: stream.chunks.join(''), chunkSeq: stream.chunkSeq },
        ]),
      )
      const capturedPending = [...client.pendingEvents]
      if (consumedPending && options.conversationId === undefined) {
        for (const event of capturedPending) consumedPending.add(event)
      }

      const replay = skipBlockingColdHistory
        ? initialReplay
        : this.host.runtime().replay(scope, undefined, 500)
      toolArgumentStreams = this.host.runtime().toolArgumentStreams?.(scope) ?? []
      usage = replay.runs.flatMap((run) => {
        const reported = this.host.runtime().usage?.(scope, run.runId)
        return reported ? [reported] : []
      })
      cursor = replay.highWater
      if (page && Array.isArray(page.messages)) {
        messages = page.messages.map((msg) =>
          msg.role === 'user' && msg.text.includes(REVIEW_DECISION_PROMPT_MARKER)
            ? { ...msg, text: stripReviewDecisionPromptSuffix(msg.text) }
            : msg,
        )
      }

      nextHistoryCursor = page?.nextCursor
      const byId = new Map<string, RuntimeEvent>()
      let pageEvents = replay.events
      for (let pageNumber = 0; pageNumber < 10; pageNumber++) {
        for (const event of pageEvents) byId.set(event.eventId, event)
        if (pageEvents.length < 500 || pageEvents.at(-1)?.cursor === replay.highWater) break
        pageEvents = this.host.runtime().replay(scope, pageEvents.at(-1)!.cursor, 500).events
      }
      for (const event of capturedPending)
        if (event.scope.conversationId === selectedConversationId) byId.set(event.eventId, event)
      const events = [...byId.values()]
      messages = correlateHistoryMessageRuns(messages, events)
      messages = this.displayFolderPrompts(scope, messages, replay.runs)
      messages = messages.map(message => {
        if (message.role !== 'user') return message
        const formatPrompt = formatTaskDisplayPrompt(message.text)
        if (formatPrompt !== message.text) return { ...message, text: formatPrompt }
        if (!message.runId || !message.text.startsWith(wordTemplateDraftContextMarker)) return message
        const input = this.host.admittedInput?.(scope, message.runId)
        return input ? { ...message, text: input.prompt } : message
      })
      if (options.cursor === undefined) {
        const userMessageIds = new Map<string, string>()
        for (const event of events) {
          if (event.kind !== 'message' || userMessageIds.has(event.runId)) continue
          const native = (event.payload as {
            event?: { type?: string; data?: { id?: string; source?: { kind?: string } } }
          } | undefined)?.event
          if (native?.type === 'user/message' && native.data?.source?.kind === 'user' && native.data.id)
            userMessageIds.set(event.runId, native.data.id)
        }
        const recentRuns = replay.runs.slice(-(options.limit ?? 100))
        for (const run of recentRuns) {
          const nativeId = run.upstreamMessageId ?? userMessageIds.get(run.runId)
          const existing = messages.findIndex((message) => message.role === 'user' && (
            message.runId === run.runId || message.messageId === nativeId
          ))
          if (existing >= 0) {
            const message = messages[existing]!
            const original = message.text.startsWith(wordTemplateDraftContextMarker)
              ? this.host.admittedInput?.(scope, run.runId)
              : undefined
            if (!message.runId || original)
              messages[existing] = { ...message, runId: run.runId, text: original ? formatTaskDisplayPrompt(original.userPrompt ?? original.prompt) : message.text }
            continue
          }
          // Session binding can arrive before the user message is visible in DSH history.
          if ((run.sessionId || run.upstreamMessageId) &&
            (!isLiveDefaultSnapshot || (terminal.has(run.status) && run !== recentRuns.at(-1)))) continue
          const input = this.host.admittedInput?.(scope, run.runId)
          if (!input) continue
          const firstRunMessage = messages.findIndex((message) => message.runId === run.runId)
          messages.splice(firstRunMessage < 0 ? messages.length : firstRunMessage, 0, {
            messageId: nativeId ?? `admitted-input:${run.runId}`,
            runId: run.runId,
            role: 'user',
            text: formatTaskDisplayPrompt(input.userPrompt ?? input.prompt),
            ...(input.scopeQuote ? { scopeQuote: input.scopeQuote } : {}),
            completed: true,
          })
        }
      }
      for (const event of events)
        if (event.kind === 'message') {
          const settled = event.payload as {
            kind?: string
            streamMessageId?: string
            committedMessageId?: string
            outcome?: string
          }
          if (settled.kind === 'stream-settled' && typeof settled.streamMessageId === 'string') {
            settledStreams.push({
              streamMessageId: settled.streamMessageId,
              ...(typeof settled.committedMessageId === 'string'
                ? { committedMessageId: settled.committedMessageId }
                : {}),
              outcome: settled.outcome ?? 'unknown',
            })
            const committed = messages.find(
              (message) => message.messageId === settled.committedMessageId,
            )
            if (committed) committed.streamingMessageId = settled.streamMessageId
          }
          const reviewPayload = event.payload as Partial<AgentReviewDecisionProjection> & {
            kind?: string
            type?: string
          }
          if (
            (reviewPayload.kind === 'review.decision' || reviewPayload.type === 'review.decision') &&
            typeof reviewPayload.decisionId === 'string' &&
            (reviewPayload.decision === 'accept' || reviewPayload.decision === 'revert') &&
            typeof reviewPayload.decidedAt === 'string'
          ) {
            reviewDecisions.push({
              decisionId: reviewPayload.decisionId,
              conversationId: reviewPayload.conversationId ?? selectedConversationId,
              ...(typeof reviewPayload.runId === 'string' ? { runId: reviewPayload.runId } : {}),
              decision: reviewPayload.decision,
              ...(typeof reviewPayload.operationId === 'string'
                ? { operationId: reviewPayload.operationId }
                : {}),
              ...(typeof reviewPayload.summary === 'string'
                ? { summary: reviewPayload.summary }
                : {}),
              decidedAt: reviewPayload.decidedAt,
            })
          }
        }
      const hostDecisions =
        this.host.listReviewDecisions?.(scope) ??
        (this.fallbackReviewDecisions.get(scopeKey(scope)) ?? [])
      const decisionMap = new Map<string, AgentReviewDecisionProjection>()
      for (const item of [...hostDecisions, ...reviewDecisions]) {
        const { decisionId, conversationId: cid, runId, decision, operationId, summary, decidedAt } =
          item
        decisionMap.set(decisionId, {
          decisionId,
          conversationId: cid,
          ...(runId ? { runId } : {}),
          decision,
          ...(operationId ? { operationId } : {}),
          ...(summary ? { summary } : {}),
          decidedAt,
        })
      }
      reviewDecisions = [...decisionMap.values()]
      const settledIds = new Set(settledStreams.map((stream) => stream.streamMessageId))
      toolArgumentStreams = toolArgumentStreams.filter(
        (stream) => !settledIds.has(stream.streamMessageId),
      )
      const stoppedRuns = new Set(replay.runs.filter(run => run.status === 'cancelled').map(run => run.runId))
      const streamIds = new Map<string, string>()
      for (const [messageId, stream] of streamSnapshot)
        if (!settledIds.has(messageId)) streamIds.set(messageId, stream.runId)
      for (const event of capturedPending)
        if (event.scope.conversationId === selectedConversationId && event.kind === 'delta') {
          const delta = event.payload as { messageId?: unknown }
          if (typeof delta.messageId === 'string' && !settledIds.has(delta.messageId))
            streamIds.set(delta.messageId, event.runId)
        }
      for (const [messageId, runId] of streamIds) {
        const stream = streamSnapshot.get(messageId)
        if (
          !messages.some(
            (message) =>
              message.messageId === messageId || message.streamingMessageId === messageId,
          )
        )
          messages.push({
            messageId,
            runId,
            role: 'assistant',
            text: stream?.text ?? '',
            completed: stoppedRuns.has(runId),
            ...(stream ? { streamChunkSeq: stream.chunkSeq } : {}),
          })
      }

      const rootToolStates = new Map<
        string,
        { runId: string; toolName: string; stage: string; errorMessage?: string }
      >()
      for (const event of events) {
        if (event.kind !== 'tool') continue
        const payload = event.payload as {
          stage?: string
          toolCallId?: string
          toolName?: string
          error?: { message?: string }
        }
        if (typeof payload?.toolCallId !== 'string' || typeof payload?.toolName !== 'string')
          continue
        rootToolStates.set(payload.toolCallId, {
          runId: event.runId,
          toolName: payload.toolName,
          stage: payload.stage ?? 'started',
          ...(typeof payload.error?.message === 'string'
            ? { errorMessage: payload.error.message }
            : {}),
        })
      }
      for (const [toolCallId, state] of rootToolStates) {
        const hasPersistedResult = messages.some(
          (message) => message.role === 'tool' && message.toolCallId === toolCallId,
        )
        if (hasPersistedResult) continue
        const belongsToRootConversation = messages.some((message) =>
          message.toolCalls?.some((call) => call.toolCallId === toolCallId),
        )
        if (!belongsToRootConversation) continue
        const runStatus = replay.runs.find((run) => run.runId === state.runId)?.status
        const runActive = runStatus ? !terminal.has(runStatus) : false
        if (state.stage === 'started' && runActive) {
          messages.push({
            messageId: `live-tool:${toolCallId}`,
            runId: state.runId,
            role: 'tool',
            toolCallId,
            toolName: state.toolName,
            text: '',
            completed: false,
          })
        } else if (state.stage === 'failed') {
          messages.push({
            messageId: `live-tool:${toolCallId}`,
            runId: state.runId,
            role: 'tool',
            toolCallId,
            toolName: state.toolName,
            text: state.errorMessage ?? '工具执行失败',
            isError: true,
            completed: true,
          })
        }
      }

      for (const message of [...messages]) {
        if (message.role !== 'assistant' || !message.runId || !message.toolCalls?.length) continue
        const runStatus = replay.runs.find((run) => run.runId === message.runId)?.status
        const runActive = runStatus ? !terminal.has(runStatus) : false
        if (!runActive) continue
        for (const call of message.toolCalls) {
          if (rootToolStates.has(call.toolCallId)) continue
          const hasResultOrLive = messages.some(
            (candidate) => candidate.role === 'tool' && candidate.toolCallId === call.toolCallId,
          )
          if (hasResultOrLive) continue
          messages.push({
            messageId: `live-tool:${call.toolCallId}`,
            runId: message.runId,
            role: 'tool',
            toolCallId: call.toolCallId,
            toolName: call.toolName,
            text: '',
            completed: false,
          })
        }
      }
      tasks = this.tasks(replay.runs, events)
      const active = replay.runs.find((run) => !terminal.has(run.status))
      if (active && this.runtimeDocumentKind(client.document) !== 'workspace') {
        const target = this.host.index.getDocument(ACCOUNT, active.scope.documentId)
        activeEditTarget = {
          documentId: target.documentId,
          title: active.scope.editTargetPath ? basename(active.scope.editTargetPath) : target.title,
        }
      }
      const activeConv = conversations.find((c) => c.conversationId === selectedConversationId)
      this.maybeAutoGenerateConversationTitle(
        client,
        scope,
        client.document,
        activeConv,
        replay.runs,
        messages,
      )
      if (options.cursor === undefined) {
        messages = [...(this.host.continuationHistory?.(scope) ?? []), ...messages]
      }
      references = this.host.index.listReferences(scope).map(ref => {
        const attachment = this.host.attachmentPresentation?.(scope, ref)
        return { referenceId: ref.referenceId, title: attachment?.name ?? ref.scopeDescription,
          kind: ref.source.kind, status: ref.status, ...(attachment ? { attachment } : {}) }
      })
      legacyHistories = this.host.legacyList?.(scope) ?? []
      const unanswered = new Map<string, AgentInteractionProjection>()
      for (const event of events)
        if (event.kind === 'interaction') {
          const interaction = event.payload as Partial<AgentInteractionProjection> & {
            consumed?: boolean
          }
          if (typeof interaction.interactionId !== 'string') continue
          if (interaction.consumed) unanswered.delete(interaction.interactionId)
          else if (
            typeof interaction.prompt === 'string' &&
            typeof interaction.expiresAt === 'string' &&
            Date.parse(interaction.expiresAt) > Date.now()
          )
            unanswered.set(interaction.interactionId, {
              interactionId: interaction.interactionId,
              runId: event.runId,
              kind: interaction.kind === 'approval' ? 'approval' : 'question',
              prompt: interaction.prompt,
              expiresAt: interaction.expiresAt,
              ...(Array.isArray(interaction.options) ? { options: interaction.options } : {}),
              ...(Array.isArray(interaction.questions) ? { questions: interaction.questions } : {}),
              ...(interaction.allowTask ? { allowTask: true } : {}),
            })
        }
      interactions =
        this.host.runtime().pendingInteractions?.(scope) ??
        [...unanswered.values()].filter((i) =>
          replay.runs.some((r) => r.runId === i.runId && !terminal.has(r.status)),
        )
    }

    const cachedRevision = consumedPending && tasks.some(task => ['queued', 'running', 'waiting', 'fencing'].includes(task.status))
      ? client.lastSnapshot?.document.revision : undefined
    let revision = cachedRevision ?? 'unknown'
    const needsDocumentRevision = !cachedRevision || cachedRevision === 'unknown'
    let authorityError: { code: string; message: string } | undefined

    for (let attempt = 0; needsDocumentRevision && attempt < 3; attempt++) {
      if (client.workspaceInvalidated || this.clients.get(client.wc.id) !== client)
        throw new Error('HOST_EPOCH_STALE: 文档已切换，请重新读取当前会话')
      try {
        revision = (await this.host.readWorkspace(client.wc)).revision
        authorityError = undefined
        break
      } catch (error) {
        const reply = errorReply(error)
        if (!reply.ok) authorityError = { code: reply.error.code, message: reply.error.message }
        if (
          (authorityError?.code === 'REVISION_CONFLICT' ||
            (client.document.kind === 'latex' && authorityError?.code === 'HOST_UNAVAILABLE')) &&
          attempt < 2 &&
          !this.closing &&
          !client.workspaceInvalidated &&
          !client.wc.isDestroyed()
        ) {
          await new Promise((resolve) => setTimeout(resolve, 40 * (attempt + 1)))
          continue
        }
        break
      }
    }
    if (authorityError?.code === 'REVISION_CONFLICT' && !this.closing && !client.wc.isDestroyed()) {
      this.queueRefresh(client)
    }
    const skills = this.host.skills.list({
      query: options.query,
      offset: options.skillOffset ?? 0,
      limit: options.skillLimit ?? 200,
    })
    const snapshot: ShellRuntimeSnapshot = {
      protocolVersion: 2,
      projectionRevision,
      document: {
        documentId: client.document.documentId,
        workspaceId: client.document.workspaceId,
        kind: this.runtimeDocumentKind(client.document),
        title: client.document.title,
        revision,
        ...(authorityError ? { authorityError } : {}),
      },
      conversations,
      workspaces: this.host.index.listWorkspaces(ACCOUNT).map(folder => ({
        projectWorkspaceId: folder.projectWorkspaceId, title: folder.name, directory: folder.directory,
        ...(client.projectWorkspaceId === folder.projectWorkspaceId ? {
          ...(client.conversationView === 'workspace' ? {
            pendingConversations: this.pendingFolderHistories(folder.projectWorkspaceId)
              .map(({ conversationId, title, paths }) => ({ conversationId, title, paths })),
          } : {}),
          ...(folder.brief ? { brief: folder.brief } : {}),
          ...(folder.writingStyles ? { writingStyles: folder.writingStyles } : {}),
          ...(folder.facts?.length ? { facts: folder.facts } : {}),
          ...(folder.reviewItems?.length ? { reviewItems: folder.reviewItems.filter(item => item.conversationId === selectedConversationId)
            .map(({ id, revision, runId, path, before, proposal, reason, status, replacement, origin }) => {
              const taskTitle = tasks.find(task => task.runId === runId && !task.parentTaskId)?.title
              return { id, revision, runId, path, before, proposal, reason, status, ...(origin ? { origin } : {}), ...(taskTitle ? { taskTitle } : {}),
                ...(replacement !== undefined ? { replacement } : {}) }
            }) } : {}),
          ...(!this.host.index.directoryAvailable(folder) ? { unavailable: true } : {}),
        } : {}),
      })),
      conversationView: client.conversationView ?? 'document',
      ...(client.projectWorkspaceId ? { projectWorkspaceId: client.projectWorkspaceId } : {}),
      ...(this.runtimeDocumentKind(client.document) === 'workspace' ? {} : {
        editTarget: { documentId: client.document.documentId, title: client.document.title },
      }),
      ...(activeEditTarget ? { activeEditTarget } : {}),
      ...(selectedConversationId ? { selectedConversationId } : {}),
      messages,
      tasks,
      interactions,
      references,
      settledStreams,
      toolArgumentStreams,
      usage,
      ...(reviewDecisions.length ? { reviewDecisions } : {}),
      legacyHistories,
      skills: skills.map((skill) => ({
        skillId: skill.skillId,
        name: skill.name,
        description: skill.description,
        version: skill.version,
        hash: skill.sourceHash,
        source: skill.source,
        trust: skill.trust,
        enabled: skill.enabled && (this.host.isSkillEnabled?.(skill.skillId) ?? true),
        preflight: 'unknown',
        notice: skill.diagnostic ?? '读取 Skill 后仍需检查具体操作能力。',
      })),
      ...(cursor ? { cursor } : {}),
      ...(nextHistoryCursor ? { nextHistoryCursor } : {}),
      ...(conversationPage.nextCursor
        ? { nextConversationCursor: conversationPage.nextCursor }
        : {}),
      ...(skills.length === (options.skillLimit ?? 200)
        ? { nextSkillOffset: (options.skillOffset ?? 0) + skills.length }
        : {}),
      ...(this.host.commandMode ? { commandMode: this.host.commandMode() } : {}),
      runtime: this.host.runtimeAvailability(),
    }
    if (client.workspaceInvalidated || this.clients.get(client.wc.id) !== client)
      throw new Error('HOST_EPOCH_STALE: 文档已切换，请重新读取当前会话')
    if (Object.keys(options).length === 0 && selectedConversationId === client.selectedConversationId &&
        projectionRevision >= (client.lastSnapshot?.projectionRevision ?? 0)) client.lastSnapshot = snapshot
    return snapshot
  }

  refreshAll(excludeWcId?: number): void {
    for (const client of this.clients.values()) {
      if (client.wc.id !== excludeWcId) this.queueRefresh(client, true)
    }
  }

  private queueCommandModeWrite(wc: WebContents, mode: CommandMode): Promise<ClientBinding> {
    const write = this.commandModeWriteTail.then(async () => {
      const client = await this.client(wc, false)
      if (!this.host.setCommandMode)
        throw new Error('CAPABILITY_UNSUPPORTED: command mode settings are unavailable')
      try {
        await this.host.setCommandMode(mode)
      } catch (error) {
        throw new Error('WRITE_COMMAND_MODE_FAILED: 无法保存命令模式，请重试。', { cause: error })
      }
      return client
    })

    this.commandModeWriteTail = write.then(() => undefined, () => undefined)
    return write
  }

  async invoke(
    wc: WebContents,
    untrusted: unknown,
    entryChannel: RuntimeStartInput['entryChannel'] = 'sidebar',
  ): Promise<ShellRuntimeReply> {
    let submission: PendingShellStart | undefined
    try {
      const command = parseAgentUiCommand(untrusted)
      if (command.type === 'bootstrap') {
        for (let attempt = 0; ; attempt++) {
          try {
            const client = await this.client(wc, false)
            if (client.selectedConversationId) {
              this.watch(client, client.selectedConversationId)
              this.schedulePrewarm(client, true)
            }
            return { ok: true, snapshot: await this.snapshot(client) }
          } catch (error) {
            if (attempt >= 2 || this.closing || wc.isDestroyed() || errorReply(error).error.code !== 'HOST_EPOCH_STALE') throw error
            await new Promise(resolve => setTimeout(resolve, 100 * (attempt + 1)))
          }
        }
      }
      if (command.type === 'settings.commandMode') {
        const client = await this.queueCommandModeWrite(wc, command.commandMode)
        this.refreshAll(client.wc.id)
        return { ok: true, snapshot: await this.snapshot(client) }
      }
      if (command.type === 'run.start') {
        submission = { wc, conversationId: command.conversationId, requestId: command.requestId, abort: new AbortController() }
        this.pendingStarts.add(submission)
      }
      if (command.type === 'run.stop') {
        const bound = this.clients.get(wc.id)
        const existingScope = bound && !wc.isDestroyed() ? this.scope(bound, command.conversationId) : undefined
        const matches = [...this.pendingStarts].reverse().filter(item =>
          item.conversationId === command.conversationId &&
          (item.scope && existingScope
            ? scopeKey(item.scope) === scopeKey(existingScope) && item.scope.workspaceId === existingScope.workspaceId
            : item.wc === wc),
        )
        const requestId = command.requestId ?? (command.runId ? undefined : matches[0]?.requestId)
        let aborted = false
        if (!command.runId && requestId !== undefined) {
          for (const item of matches) if (item.requestId === requestId) { item.abort.abort(); aborted = true }
        }

        if (existingScope) {
          await this.host.runtime().cancel({ scope: existingScope, runId: command.runId, requestId })
          if (bound) void this.refresh(bound).catch(() => {})
        } else if (!aborted) {
          const ready = await this.client(wc, false)
          const scope = this.scope(ready, command.conversationId)
          await this.host.runtime().cancel({ scope, runId: command.runId, requestId })
          void this.refresh(ready).catch(() => {})
        }
        return { ok: true }
      }
      const clientTask = this.client(wc, !readOnlyCommands.has(command.type), submission?.abort.signal)
      const client = submission ? await waitForRuntime(clientTask, { signal: submission.abort.signal }) : await clientTask
      const conversationId =
        'conversationId' in command ? command.conversationId : client.selectedConversationId
      const scope = conversationId ? this.scope(client, conversationId) : undefined
      const required = () => {
        if (!scope) throw new Error('CONVERSATION_NOT_FOUND')
        return scope
      }
      const validatedQuote = async (quote: AgentSelectionQuote | undefined, focusToken: string | undefined, requestId?: string) => {
        if (!quote) return undefined
        if (this.host.index.getConversation(required()).sourceSelection)
          throw new Error('CAPABILITY_DENIED: 选定资料会话仅读取清单中的文件。')
        const previous = requestId ? this.host.runtime().getInputByRequest?.(required(), requestId)?.scopeQuote : undefined
        if (previous && previous.label === quote.label && previous.excerpt === quote.excerpt) return previous
        if (!focusToken || !this.host.readSelectionQuote)
          throw new Error('HOST_UNAVAILABLE: 选区引用不可用，请重新选择内容')
        const value = await this.host.readSelectionQuote(client.wc, focusToken, {
          documentId: client.document.documentId,
          workspaceId: client.document.workspaceId,
          hostEpoch: client.epoch,
          kind: client.document.kind,
        })
        if (client.workspaceInvalidated || this.clients.get(client.wc.id) !== client)
          throw new Error('HOST_EPOCH_STALE: 文档已切换，请重新选择内容')
        if (!value || typeof value !== 'object' || Array.isArray(value))
          throw new Error('REVISION_CONFLICT: 选区引用已变化，请重新选择内容')
        const candidate = value as Record<string, unknown>
        if (typeof candidate.label !== 'string' || (candidate.excerpt !== undefined && typeof candidate.excerpt !== 'string'))
          throw new Error('REVISION_CONFLICT: 选区引用已变化，请重新选择内容')
        const verified = prepareAgentSelectionQuote({ label: candidate.label, ...(candidate.excerpt !== undefined ? { excerpt: candidate.excerpt as string } : {}) })
        if (verified.label !== quote.label || verified.excerpt !== quote.excerpt)
          throw new Error('REVISION_CONFLICT: 选区引用已变化，请重新选择内容')
        return verified
      }
      let exportText: string | undefined, notice: string | undefined
      switch (command.type) {
        case 'workspace.create': {
          const directory = await this.host.pickWorkspaceDirectory?.(client.wc)
          if (!directory) return { ok: true }
          const workspace = this.host.index.createWorkspace({ accountScope: ACCOUNT, directory })
          this.host.index.linkFolderHistories(workspace, scope => this.host.runtime().replay(scope, undefined, 1).runs.length > 0)
          this.enterFolder(client, workspace.projectWorkspaceId)
          this.host.index.selectWorkspace(ACCOUNT, workspace.projectWorkspaceId)
          this.syncFolderTabs(client)
          this.queueRefresh(client, true)
          break
        }
        case 'workspace.brief':
          if (client.projectWorkspaceId !== command.projectWorkspaceId) throw new Error('EDIT_TARGET_CHANGED')
          this.host.index.saveWorkspaceBrief(ACCOUNT, command.projectWorkspaceId, command.brief, command.previous)
          this.refreshAll(client.wc.id)
          break
        case 'workspace.style':
          if (client.projectWorkspaceId !== command.projectWorkspaceId) throw new Error('EDIT_TARGET_CHANGED')
          this.host.index.updateWritingStyle(ACCOUNT, command.projectWorkspaceId, command.previous, command.action, command.name, command.rules)
          this.refreshAll(client.wc.id)
          break
        case 'workspace.openAuthoredCitation': {
          const citation = parseProjectCitation(command.href)
          const id = client.projectWorkspaceId
          if (!citation || !client.path || !id || !this.host.openProjectSource) throw new Error('WORKSPACE_UNAVAILABLE')
          const folder = this.host.index.getWorkspace(ACCOUNT, id)
          const root = this.host.index.taskDirectory(ACCOUNT, id, folder.locationVersion)
          const target = resolve(root, citation.name)
          if (!isInsideRoot(root, client.path) || !isInsideRoot(root, target)) throw new Error('WORKSPACE_UNAVAILABLE')
          await this.host.openProjectSource(target, citation.version, citation.anchor, root, client.wc)
          return { ok: true }
        }
        case 'workspace.openSource': {
          const id = command.projectWorkspaceId
          if (client.projectWorkspaceId !== id || client.selectedConversationId !== command.conversationId)
            throw new Error('EDIT_TARGET_CHANGED')
          const folder = this.host.index.getWorkspace(ACCOUNT, id)
          const imported = this.host.continuationCitation?.(required(), command.sourceKey)
          const view = imported ? undefined : await this.snapshot(client)
          const file = imported ?? view?.tasks.flatMap(task => task.projectFiles ?? []).find(item =>
            !item.saved && workspaceFactSourceKey(item) === command.sourceKey)
          if (!file || client.projectWorkspaceId !== id || client.selectedConversationId !== command.conversationId)
            throw new Error('UNKNOWN_RESOURCE: 请重新选择本次会话已读取的来源。')
          const root = this.host.index.taskDirectory(ACCOUNT, id, folder.locationVersion)
          if (!this.host.openProjectSource || !isInsideRoot(root, resolve(root, file.name)))
            throw new Error('WORKSPACE_UNAVAILABLE')
          await this.host.openProjectSource(resolve(root, file.name), file.version, file.anchor, root)
          return { ok: true }
        }
        case 'workspace.review': {
          if (client.projectWorkspaceId !== command.projectWorkspaceId || client.selectedConversationId !== command.conversationId ||
            !this.host.decideProjectReview) throw new Error('EDIT_TARGET_CHANGED')
          const reviewScope = this.editScope(client, required())
          if (reviewScope.projectWorkspaceId !== command.projectWorkspaceId) throw new Error('EDIT_TARGET_CHANGED')
          await this.host.decideProjectReview(reviewScope, command)
          this.refreshAll(client.wc.id)
          break
        }
        case 'workspace.fact': {
          const id = command.projectWorkspaceId
          if (client.projectWorkspaceId !== id) throw new Error('EDIT_TARGET_CHANGED')
          const folder = this.host.index.getWorkspace(ACCOUNT, id)
          const label = command.label.trim().normalize('NFC')
          let source = folder.facts?.find(fact => fact.label === label)?.source
          if (command.sourceKey) {
            const view = await this.snapshot(client)
            if (client.projectWorkspaceId !== id) throw new Error('EDIT_TARGET_CHANGED')
            const file = view.tasks.flatMap(task => task.projectFiles ?? []).find(item =>
              !item.saved && workspaceFactSourceKey(item) === command.sourceKey &&
              resolve(folder.directory, item.name) === resolve(item.path))
            if (!file) throw new Error('UNKNOWN_RESOURCE: 请从本次会话已读取的材料中选择来源。')
            source = { path: file.name, version: file.version, anchor: file.anchor }
          }
          this.host.index.updateWorkspaceFact(ACCOUNT, id, label, command.previous, command.value ? {
            value: command.value.trim(), appliesTo: command.appliesTo?.trim() ?? '',
            ...(command.storyKind ? { storyKind: command.storyKind, storyOrder: command.storyOrder } : {}),
            ...(command.exceptions ? { exceptions: command.exceptions.trim() } : {}), ...(source ? { source } : {}),
          } : undefined, command.newLabel)
          this.refreshAll(client.wc.id)
          break
        }
        case 'workspace.relink': {
          this.host.index.getWorkspace(ACCOUNT, command.projectWorkspaceId)
          const directory = await this.host.pickWorkspaceDirectory?.(client.wc)
          if (!directory) return { ok: true }
          this.host.index.relinkWorkspace({ accountScope: ACCOUNT, projectWorkspaceId: command.projectWorkspaceId, directory })
          break
        }
        case 'workspace.select': {
          const projectWorkspaceId = command.projectWorkspaceId
          if (projectWorkspaceId && command.view === 'workspace') {
              const existing = this.host.index.getWorkspace(ACCOUNT, projectWorkspaceId)
              if (!existing.locationVersion) {
                try {
                  this.host.index.createWorkspace({ accountScope: ACCOUNT, directory: existing.directory })
                } catch (error) {
                  if (!(error instanceof Error && error.message === 'INVALID_PROJECT_WORKSPACE_DIRECTORY')) throw error
                }
              }
            this.enterFolder(client, projectWorkspaceId)
            this.host.index.selectWorkspace(ACCOUNT, projectWorkspaceId)
            this.syncFolderTabs(client)
            // Other views in this window (e.g. Home chrome vs. its Agent panel) must see the switch too.
            this.queueRefresh(client, true)
            break
          }
          if (projectWorkspaceId) {
            this.host.index.associateDocumentWorkspace({
              accountScope: ACCOUNT, documentId: client.document.documentId, projectWorkspaceId,
            })
            client.projectWorkspaceId = projectWorkspaceId
          } else {
            delete client.projectWorkspaceId
          }
          client.conversationView = command.view
          if (command.view === 'document') {
            this.host.index.selectWorkspace(ACCOUNT)
            const docScope = { accountScope: ACCOUNT, documentId: client.document.documentId }
            const page = this.host.index.listConversations({ ...docScope, limit: 200 })
            // Leaving a folder must not keep showing that folder's thread: pick one that no workspace owns.
            const standalone = (item: { status: string; conversationId: string }) =>
              item.status === 'active' && !page.workspaceByConversationId?.[item.conversationId]
            const selected = page.items.find(item => standalone(item) && item.conversationId === page.selectedConversationId)
              ?? page.items.find(standalone)
              ?? this.host.index.createConversation({ ...docScope, title: '新会话', creationKey: randomUUID() })
            if (client.selectedConversationId !== selected.conversationId) client.replacesConversationId = client.selectedConversationId
            client.selectedConversationId = selected.conversationId
            this.watch(client, selected.conversationId)
          }
          this.queueRefresh(client, true)
          break
        }
        case 'workspace.attachConversation': {
          this.host.index.associateConversation({
            scope: required(),
            documentId: client.document.documentId,
            projectWorkspaceId: command.projectWorkspaceId,
          })
          client.projectWorkspaceId = command.projectWorkspaceId
          break
        }
        case 'workspace.claimPendingConversation': {
          const { projectWorkspaceId } = command
          if (client.conversationView !== 'workspace' || client.projectWorkspaceId !== projectWorkspaceId)
            throw new Error('EDIT_TARGET_CHANGED')
          const folder = this.host.index.getWorkspace(ACCOUNT, projectWorkspaceId)
          this.host.index.taskDirectory(ACCOUNT, projectWorkspaceId, folder.locationVersion)
          const pending = this.pendingFolderHistories(projectWorkspaceId)
            .find(item => item.conversationId === command.pendingConversationId)
          if (!pending) throw new Error('CONVERSATION_NOT_FOUND')
          const scope = { accountScope: ACCOUNT, documentId: pending.documentId, conversationId: pending.conversationId }
          this.host.index.associateConversation({ scope, documentId: pending.documentId, projectWorkspaceId })
          client.selectedConversationId = pending.conversationId
          this.host.index.selectConversation({ ...scope, documentId: client.document.documentId, projectWorkspaceId })
          this.watch(client, pending.conversationId)
          this.refreshAll(client.wc.id)
          break
        }
        case 'conversations.list':
          return {
            ok: true,
            snapshot: await this.snapshot(client, {
              includeArchived: command.includeArchived,
              query: command.query,
              conversationCursor: command.cursor,
              conversationLimit: command.limit,
            }),
          }
        case 'workspace.pickSources': {
          const id = command.projectWorkspaceId
          if (client.conversationView !== 'workspace' || client.projectWorkspaceId !== id || !this.host.pickSourcePaths)
            throw new Error('EDIT_TARGET_CHANGED')
          const folder = this.host.index.getWorkspace(ACCOUNT, id)
          const root = this.host.index.taskDirectory(ACCOUNT, id, folder.locationVersion)
          const selectedSourcePaths = await this.host.pickSourcePaths(wc, root)
          if (client.projectWorkspaceId !== id || this.host.index.taskDirectory(ACCOUNT, id, folder.locationVersion) !== root)
            throw new Error('EDIT_TARGET_CHANGED')
          return { ok: true, selectedSourcePaths }
        }
        case 'conversations.create': {
          if (command.sourcePaths && (client.conversationView !== 'workspace' || client.projectWorkspaceId !== command.projectWorkspaceId))
            throw new Error('EDIT_TARGET_CHANGED')
          const created = this.host.index.createConversation({
            accountScope: ACCOUNT,
            documentId: client.document.documentId,
            title: command.title,
            creationKey: command.creationKey,
            ...(command.sourcePaths ? { sourcePaths: command.sourcePaths } : {}),
            ...(command.background ? { background: true } : {}),
            ...(client.conversationView === 'workspace' && client.projectWorkspaceId
              ? { projectWorkspaceId: client.projectWorkspaceId } : {}),
          })
          if (command.background) return { ok: true, conversationId: created.conversationId }
          client.conversationView ??= 'document'
          client.selectedConversationId = created.conversationId
          this.watch(client, created.conversationId)
          this.syncFolderTabs(client)
          this.schedulePrewarm(client, true)
          break
        }
        case 'conversations.select': {
          const selection = required()
          if (client.conversationView === 'workspace' && client.projectWorkspaceId) {
            this.host.index.selectConversation({ ...selection, projectWorkspaceId: client.projectWorkspaceId })
          }
          if (selection.projectWorkspaceId) {
            this.host.index.associateConversation({ scope: selection, documentId: client.document.documentId })
            this.host.index.selectConversation(selection)
          }
          this.host.index.selectConversation(this.scope(client, command.conversationId))
          client.conversationView ??= 'document'
          client.selectedConversationId = command.conversationId
          this.watch(client, command.conversationId)
          this.syncFolderTabs(client)
          this.schedulePrewarm(client, true)
          break
        }
        case 'conversations.rename':
          this.host.index.renameConversation(required(), command.title)
          break
        case 'conversations.archive':
          this.host.index.archiveConversation(required(), command.archived)
          break
        case 'conversations.branch': {
          const inherited: AgentMessageProjection[] = []
          let cursor: string | undefined,
            found = false
          do {
            const page = (await this.host
              .runtime()
              .history(required(), { cursor, limit: 200 })) as RuntimeHistoryPage
            for (const message of page.messages ?? []) {
              if (!message.completed)
                throw new Error('INVALID_ARGUMENT: cannot branch through an incomplete message')
              inherited.push(message)
              if (message.messageId === command.throughMessageId) {
                found = true
                break
              }
            }
            if (inherited.length > 100_000)
              throw new Error('INVALID_ARGUMENT: branch history exceeds resource budget')
            cursor = page.nextCursor
          } while (!found && cursor)
          if (!found)
            throw new Error('INVALID_ARGUMENT: branch requires a completed authoritative message')
          if (!this.host.putContextResource)
            throw new Error('CAPABILITY_UNSUPPORTED: branch context resources are unavailable')
          const resource = this.host.putContextResource({
            sourceScope: required(),
            messages: this.displayFolderPrompts(required(), inherited, this.host.runtime().replay(required()).runs),
          })
          const original = required()
          const projectWorkspaceId = this.host.index.conversationProjectWorkspaceId(original)
          const branch = this.host.index.createConversation({
            ...original,
            ...(projectWorkspaceId ? { projectWorkspaceId } : {}),
            title: command.title,
            creationKey: command.creationKey,
            parentConversationId: command.conversationId,
            branchThroughMessageId: command.throughMessageId,
          })
          const branchScope = this.scope(client, branch.conversationId)
          if (
            !this.host.index
              .listReferences(branchScope)
              .some(
                (ref) => ref.source.resourceId === resource.resourceId && ref.status === 'active',
              )
          ) {
            this.host.index.attachReference(branchScope, {
              source: { kind: 'conversation-excerpt', ...resource },
              purpose: '用户创建会话分支',
              scopeDescription: `继承至消息 ${command.throughMessageId} 的只读历史信息`,
              providerDisclosure: 'allowed-by-task-policy',
            })
          }
          client.conversationView ??= 'document'
          client.selectedConversationId = branch.conversationId
          this.watch(client, branch.conversationId)
          notice = '已创建会话分支并记录来源。旧工具操作不会重新执行。'
          break
        }
        case 'conversations.export': {
          const messages: AgentMessageProjection[] = this.host.continuationHistory?.(required()) ?? []
          let next: string | undefined
          do {
            const page = (await this.host
              .runtime()
              .history(required(), { cursor: next, limit: 200 })) as RuntimeHistoryPage
            messages.push(
              ...(page.messages ?? []).filter(
                (m) => command.includeToolDetails || m.role !== 'tool',
              ),
            )
            if (messages.length > 100_000)
              throw new Error('INVALID_ARGUMENT: conversation export exceeds resource budget')
            next = page.nextCursor
          } while (next)
          exportText = formatAgentConversationExport(
            {
              documentId: client.document.documentId,
              conversationId: conversationId!,
              format: command.format,
              includeToolDetails: command.includeToolDetails,
            },
            this.displayFolderPrompts(required(), messages, this.host.runtime().replay(required()).runs),
          )
          break
        }
        case 'conversations.delete': {
          this.host.index.requestDelete(required())
          const runs = this.host
            .runtime()
            .replay(required())
            .runs.filter((r) => !terminal.has(r.status) || (r.status === 'cancelled' && r.dispatch === 'unknown'))
          for (const run of runs) {
            const cancelled = (await this.host
              .runtime()
              .cancel({ scope: required(), runId: run.runId })) as RuntimeRun
            if (!cancelled || !terminal.has(cancelled.status) || cancelled.dispatch === 'unknown')
              throw new Error(
                'FENCE_PENDING: document authority has not acknowledged conversation deletion',
              )
          }
          this.host.index.acknowledgeDeletionFence(required())
          notice = '已停止会话并登记删除。运行时历史清理状态为待清理。'
          client.unsubscribe?.()
          client.unsubscribe = undefined
          if (client.selectedConversationId === conversationId)
            client.selectedConversationId = undefined
          break
        }
        case 'history':
          return {
            ok: true,
            snapshot: await this.snapshot(client, {
              cursor: command.cursor,
              limit: command.limit,
              conversationId: command.conversationId,
            }),
          }
        case 'run.status': {
          const replay = this.host.runtime().replay(required(), undefined, 500)
          const workflowTask = this.tasks(replay.runs, replay.events).find(task => task.runId === command.runId && !task.parentTaskId)
          if (!workflowTask) return { ok: true }
          const events = replay.events.filter(event => event.runId === command.runId)
          const run = replay.runs.find(item => item.runId === command.runId)
          const statusEvent = events.findLast(event => event.kind === 'status')
          const status = statusEvent?.payload as { detail?: unknown } | undefined
          if (typeof status?.detail === 'string') workflowTask.detail = status.detail
          workflowTask.startedAt ??= run?.admittedAt
          if (run?.dispatch === 'terminal') workflowTask.endedAt ??= statusEvent?.createdAt
          const tool = events.findLast(event => event.kind === 'tool')?.payload as
            { stage?: string; toolName?: string; toolCallId?: string } | undefined
          if (tool?.toolName && tool.toolCallId) {
            workflowTask.toolCalls = [{
              toolName: tool.toolName, toolCallId: tool.toolCallId,
              phase: tool.stage === 'failed' ? 'failed' : tool.stage === 'completed' ? 'done' : 'running',
            }]
          }
          const reviewProgress = events.findLast((event) => {
            if (event.kind === 'task')
              return (event.payload as { kind?: string }).kind === 'format-image-delivered'
            if (event.kind !== 'tool') return false
            const value = event.payload as { stage?: string; toolName?: string }
            return value.stage === 'completed' &&
              ['docs_format_apply', 'docs_format_observe', 'docs_format_finish', 'office_get_render_status'].includes(value.toolName ?? '')
          })
          if (reviewProgress) workflowTask.wordReviewProgressAt = reviewProgress.createdAt
          const review = events.findLast((event) => {
            if (event.kind !== 'tool') return false
            const value = event.payload as { stage?: string; toolName?: string }
            return value.stage === 'completed' &&
              ['docs_format_apply', 'docs_format_observe', 'docs_format_finish', 'office_get_render_status'].includes(value.toolName ?? '')
          })?.payload as { result?: { pageCount?: number; observedPages?: unknown[] }; toolName?: string } | undefined
          const audit = events.findLast(event => {
            if (event.kind !== 'tool') return false
            const value = event.payload as { stage?: string; toolName?: string; result?: { saveState?: string; mutated?: boolean } }
            return value.stage === 'completed' &&
              ((value.toolName === 'docs_format_apply' && value.result?.mutated === true) ||
               (value.toolName === 'docs_format_finish' && value.result?.saveState === 'deferred'))
          })?.payload as { toolName?: string; result?: { complete?: boolean; detail?: string } } | undefined
          if (review?.toolName !== 'docs_format_apply' && review?.result &&
              typeof review.result.pageCount === 'number' && Array.isArray(review.result.observedPages)) {
            const result = audit?.toolName === 'docs_format_finish' ? audit.result : undefined
            workflowTask.wordReview = {
              reviewed: review.result.observedPages.length,
              total: review.result.pageCount,
              ...(result?.complete === true ? { nativeAuditPassed: true } : {}),
              ...(typeof result?.detail === 'string' ? { auditDetail: result.detail } : {}),
            }
          }
          const draft = events.findLast((event) => {
            if (event.kind !== 'tool') return false
            const value = event.payload as { stage?: string; toolName?: string }
            return value.stage === 'completed' && value.toolName === 'template_submit'
          })?.payload as { result?: { emptyDraft?: unknown } } | undefined
          if (typeof draft?.result?.emptyDraft === 'string')
            workflowTask.wordTemplateDraft = draft.result.emptyDraft
          return { ok: true, workflowTask }
        }
        case 'run.start': {
          if (command.skillIds?.length) {
            const known = this.host.skills.list({ limit: 1000 })
            if (
              command.skillIds.some(
                (id) => !known.some((skill) => skill.skillId === id && skill.userInvocable),
              )
            )
              throw new Error('SKILL_UNAVAILABLE: selected Skill cannot be loaded')
          }
          const targetScope = this.editScope(client, required(), command.editTargetDocumentId)
          const pending = submission!
          pending.scope = targetScope
          const signal = pending.abort.signal
          if (signal.aborted) throw cancelledStart()
          let prompt = command.prompt
          if (targetScope.projectWorkspaceId && !this.host.index.getConversation(targetScope).sourceSelection) {
            const { brief, facts, writingStyles } = this.host.index.getWorkspace(ACCOUNT, targetScope.projectWorkspaceId)
            const style = writingStyles?.profiles.find(item => item.name === writingStyles.active)
            if (brief || style) prompt += '\n\n[Workspace writing brief · defaults for this request]\n' +
              [brief, style && ('Style: ' + style.name + '\n' + style.rules)].filter(Boolean).join('\n')
            if (facts?.length) prompt += '\n\nThis folder has user-confirmed facts and terms. Consult folder_facts for relevant entries, use folder_check_facts to compare explicit manuscript fields against a confirmed card, and use folder_check_sources before relying on an old source version.'
          }
          const reviewDecisions = this.host.recordReviewDecision ? [] :
            this.fallbackReviewDecisions.get(scopeKey(targetScope))?.filter((item) => !item.deliveredToRunId) ?? []
          if (reviewDecisions.length) prompt += formatReviewDecisionPromptSuffix(reviewDecisions)
          const scopeQuote = await waitForRuntime(validatedQuote(command.scopeQuote, command.focusToken, command.requestId), { signal })
          if (signal.aborted) throw cancelledStart()
          const run = await waitForRuntime(this.host.runtime().start({
            scope: targetScope,
            requestId: command.requestId,
            prompt,
            ...(targetScope.projectWorkspaceId ? { userPrompt: command.prompt } : {}),
            ...(scopeQuote ? { scopeQuote } : {}),
            entryChannel,
            options: {
              presentationMode: command.presentationMode ?? 'auto',
              skillIds: command.skillIds ?? [],
              ...(command.taskModel ? { taskModel: command.taskModel } : {}),
              ...(command.focusToken ? { focusToken: command.focusToken } : {}),
            },
          }, signal), { signal })
          for (const item of reviewDecisions) item.deliveredToRunId = command.requestId
          void this.refresh(client).catch(() => {

          })
          return { ok: true, runId: run.runId }
        }
        case 'subtask.stop': {
          const runtime = this.host.runtime()
          if (!runtime.cancelSubtask)
            throw new Error('CAPABILITY_UNSUPPORTED: subtask cancellation is unavailable')
          const stoppedSubtasks = await runtime.cancelSubtask({
            scope: required(),
            runId: command.runId,
            childSessionId: command.childSessionId,
          })
          return { ok: true, stoppedSubtasks, snapshot: await this.snapshot(client) }
        }
        case 'subtask.transcript': {
          const scope = required()
          const runtime = this.host.runtime()
          if (!runtime.subtaskHistory)
            throw new Error('CAPABILITY_UNSUPPORTED: subtask transcript inspection is unavailable')
          const replay = runtime.replay(scope, undefined, 500)
          const known = this.tasks(replay.runs, replay.events).some(
            (task) => task.runId === command.runId && task.childSessionId === command.childSessionId,
          )
          if (!known)
            throw new Error('CAPABILITY_DENIED: childSessionId does not belong to this run')
          const subtaskTranscript = await runtime.subtaskHistory({
            scope,
            runId: command.runId,
            childSessionId: command.childSessionId,
            ...(command.cursor ? { cursor: command.cursor } : {}),
            ...(command.limit !== undefined ? { limit: command.limit } : {}),
          })
          return { ok: true, subtaskTranscript }
        }
        case 'run.steer': {
          const editing = this.editScope(client, required(), command.editTargetDocumentId)
          const running = this.host.runtime().getRun(editing, command.runId)
          if (running.scope.documentId !== editing.documentId ||
              (running.scope.editTargetPath !== undefined && running.scope.editTargetPath !== editing.editTargetPath))
            throw new Error('EDIT_TARGET_CHANGED: 当前任务正在另一份文档上运行。')
          const scopeQuote = await validatedQuote(command.scopeQuote, command.focusToken)
          await this.host
            .runtime()
            .steer({ scope: editing, runId: command.runId, text: command.message, ...(scopeQuote ? { scopeQuote } : {}) })
          break
        }
        case 'run.resume': {
          const runtime = this.host.runtime()
          const scope = required()
          let previous = runtime.getRun(scope, command.previousRunId)
          if (previous.status === 'interrupted' && previous.dispatch === 'unknown' && runtime.reconcile)
            previous = await runtime.reconcile({ scope, runId: previous.runId })
          if (previous.status === 'unknown' || previous.dispatch === 'unknown')
            throw new Error(
              'COMMIT_OUTCOME_UNKNOWN: reconcile the interrupted attempt before continuing',
            )
          if (!terminal.has(previous.status))
            throw new Error('CONVERSATION_BUSY: prior run is still active')
          const run = await this.host.runtime().start({
            scope: this.editScope(client, required()),
            requestId: command.requestId,
            prompt:
              command.prompt ?? '继续上一项任务。先读取当前文档和已有收据，核对已经完成的操作。',
            entryChannel,
          })
          void this.refresh(client).catch(() => {

          })
          return { ok: true, runId: run.runId }
        }
        case 'events.replay': {
          const targetScope = required()
          const replay = this.host.runtime().replay(targetScope, command.cursor)
          if (replay.reset) notice = '事件游标已过期，已读取当前快照。'
          const extraEvents = this.host.recordReviewDecision
            ? []
            : (this.fallbackReviewEvents.get(scopeKey(targetScope)) ?? [])
          const replayEvents = [...replay.events, ...extraEvents].map(
            ({ eventId, cursor, runId, kind, payload, createdAt }) => ({
              eventId,
              cursor,
              runId,
              kind,
              payload,
              createdAt,
            }),
          )
          return {
            ok: true,
            snapshot: await this.snapshot(client),
            replayEvents,
            ...(notice ? { notice } : {}),
          }
        }
        case 'review.decision': {
          const targetScope = required()
          let recorded: AgentReviewDecisionProjection
          if (this.host.recordReviewDecision) {
            recorded = await this.host.recordReviewDecision({
              scope: targetScope,
              ...(command.runId ? { runId: command.runId } : {}),
              decision: command.decision,
              ...(command.operationId ? { operationId: command.operationId } : {}),
              ...(command.summary ? { summary: command.summary } : {}),
            })
          } else {
            const runs = this.host.runtime().replay(targetScope).runs
            const resolvedRunId = command.runId ?? runs.at(-1)?.runId
            if (command.runId && runs.length > 0) {
              this.host.runtime().getRun(targetScope, command.runId)
            }
            recorded = {
              decisionId: randomUUID(),
              conversationId: targetScope.conversationId,
              ...(resolvedRunId ? { runId: resolvedRunId } : {}),
              decision: command.decision,
              ...(command.operationId ? { operationId: command.operationId } : {}),
              ...(command.summary ? { summary: command.summary } : {}),
              decidedAt: new Date().toISOString(),
            }
            const k = scopeKey(targetScope)
            const list = this.fallbackReviewDecisions.get(k) ?? []
            list.push({ ...recorded })
            if (list.length > 64) list.splice(0, list.length - 64)
            this.fallbackReviewDecisions.set(k, list)
            const evList = this.fallbackReviewEvents.get(k) ?? []
            evList.push({
              eventId: randomUUID(),
              cursor: `fallback:${++this.fallbackSequence}`,
              scope: targetScope,
              runId: resolvedRunId ?? 'review-standalone',
              kind: 'message',
              payload: { kind: 'review.decision', type: 'review.decision', ...recorded },
              createdAt: recorded.decidedAt,
            })
            if (evList.length > 128) evList.splice(0, evList.length - 128)
            this.fallbackReviewEvents.set(k, evList)
          }
          return {
            ok: true,
            reviewDecision: recorded,
            snapshot: await this.snapshot(client),
          }
        }
        case 'skills.list':
          return {
            ok: true,
            snapshot: await this.snapshot(client, {
              query: command.query,
              skillOffset: command.offset,
              skillLimit: command.limit,
            }),
          }
        case 'tools.list': {
          if (!this.host.listTools)
            throw new Error('CAPABILITY_UNSUPPORTED: tool listing is unavailable')
          return { ok: true, toolPalette: await this.host.listTools(this.resolveScope(this.editScope(client, required()), 'history')) }
        }
        case 'skills.load': {
          if (this.host.isSkillEnabled && !this.host.isSkillEnabled(command.skillId)) {
            throw new Error('CAPABILITY_DENIED: Skill is disabled')
          }
          const token = `preview:${randomUUID()}`
          this.host.skills.pinRun(token)
          try {
            const read = this.host.skills.read(token, command.skillId, 'SKILL.md', 'user')
            notice = read.text
          } finally {
            this.host.skills.releaseRun(token)
          }
          break
        }
        case 'resources.pick':
        case 'resources.import': {
          const target = required()
          if (this.host.index.getConversation(target).sourceSelection)
            throw new Error('CAPABILITY_DENIED: 请在会话菜单选择资料并建立新的限定问答。')
          const result = command.type === 'resources.pick'
            ? await this.host.pickResources?.(client.wc, target, command.selection)
            : await this.host.importResources?.(client.wc, target, command.files)
          if (!result)
            throw new Error('CAPABILITY_UNSUPPORTED: resource selection is unavailable')
          notice = result.notices.join('\n') || undefined
          break
        }
        case 'resources.open': {
          if (!this.host.openResource)
            throw new Error('CAPABILITY_UNSUPPORTED: attachment opening is unavailable')
          const preview = await this.host.openResource(required(), command.referenceId)
          return preview ? { ok: true, resourcePreview: preview } : { ok: true }
        }
        case 'resources.preview': {
          if (!this.host.previewResource)
            throw new Error('CAPABILITY_UNSUPPORTED: resource preview is unavailable')
          return {
            ok: true,
            resourcePreview: await this.host.previewResource(required(), command.referenceId),
          }
        }
        case 'checkpoints.list': {
          if (!this.host.listCheckpoints)
            throw new Error('CAPABILITY_UNSUPPORTED: checkpoint recovery is unavailable')
          return { ok: true, checkpoints: await this.host.listCheckpoints(wc, required()) }
        }
        case 'checkpoints.inspect': {
          if (!this.host.inspectCheckpoint)
            throw new Error('CAPABILITY_UNSUPPORTED: checkpoint recovery is unavailable')
          return {
            ok: true,
            checkpointInspection: await this.host.inspectCheckpoint(
              wc,
              required(),
              command.checkpointId,
            ),
          }
        }
        case 'checkpoints.restore': {
          if (!this.host.restoreCheckpoint)
            throw new Error('CAPABILITY_UNSUPPORTED: checkpoint recovery is unavailable')
          if (
            this.host
              .runtime()
              .replay(required())
              .runs.some((run) => !terminal.has(run.status))
          )
            throw new Error('RUN_BUSY: 请先停止当前会话的运行任务，再恢复检查点。')
          await this.host.restoreCheckpoint(wc, required(), {
            checkpointId: command.checkpointId,
            expectedFingerprintHash: command.expectedFingerprintHash,
          })
          notice = '已按核对后的原生文档版本恢复检查点。'
          break
        }
        case 'references.revoke': {
          const target = required()
          const ref = this.host.index.listReferences(target).find(item => item.referenceId === command.referenceId)
          const attachment = ref && this.host.attachmentPresentation?.(target, ref)
          this.host.index.revokeReference(target, command.referenceId)
          // A staged file has never been available to a model. Removing it must not
          // interrupt an unrelated turn or display the history revocation notice.
          if (attachment && !attachment.runId) break
          const runs = this.host
            .runtime()
            .replay(required())
            .runs.filter((run) => !terminal.has(run.status) || (run.status === 'cancelled' && run.dispatch === 'unknown'))
          for (const run of runs) {
            const result = (await this.host
              .runtime()
              .cancel({ scope: required(), runId: run.runId })) as RuntimeRun
            if (!terminal.has(result.status) || result.dispatch === 'unknown')
              throw new Error(
                'FENCE_PENDING: reference revocation is waiting for the target write barrier',
              )
          }
          const segment = this.host.index.getSegment(required())
          if (segment) this.host.index.markSegment(required(), segment.segmentId, 'retired')
          notice =
            '已撤销后续读取授权。后续任务将使用干净运行段；已发送至模型的内容仍保留其历史记录。'
          break
        }
        case 'legacy.read': {
          if (!this.host.legacyRead)
            throw new Error('CAPABILITY_UNSUPPORTED: legacy history reader is unavailable')
          return {
            ok: true,
            legacyPage: this.host.legacyRead(
              required(),
              command.resourceId,
              command.cursor,
              Math.min(command.limit ?? 50, 50),
            ),
          }
        }
        case 'interaction.answer':
          if (!this.host.runtime().answer)
            throw new Error('CAPABILITY_UNSUPPORTED: runtime interaction handler unavailable')
          await this.host.runtime().answer!({
            scope: required(),
            runId: command.runId,
            interactionId: command.interactionId,
            answer: command.answer,
            decision: command.decision,
          })
          break
      }
      return {
        ok: true,
        snapshot: await this.snapshot(client),
        ...(exportText !== undefined
          ? {
              exportText,
              exportFormat: (command as Extract<AgentUiCommand, { type: 'conversations.export' }>)
                .format,
            }
          : {}),
        ...(notice ? { notice } : {}),
      }
    } catch (error) {
      return errorReply(error)
    } finally {
      if (submission) this.pendingStarts.delete(submission)
    }
  }

  private async closeClient(client: ClientBinding): Promise<void> {
    client.unsubscribe?.()
    client.unsubscribe = undefined
    if (client.refreshTimer) clearTimeout(client.refreshTimer)
    client.refreshTimer = undefined
    if (client.streamFallbackTimer) clearTimeout(client.streamFallbackTimer)
    client.streamFallbackTimer = undefined
    if (client.prewarmTimer) clearTimeout(client.prewarmTimer)
    client.prewarmTimer = undefined
    client.refreshPending = false
    if (
      !this.closing &&
      [...this.clients.values()].some(
        (peer) =>
          peer !== client &&
          !peer.wc.isDestroyed() &&
          peer.document.documentId === client.document.documentId &&
          peer.document.workspaceId === client.document.workspaceId &&
          this.host.shareAuthority?.(client.wc, peer.wc),
      )
    ) {
      if (this.clients.get(client.wc.id) === client) this.clients.delete(client.wc.id)
      return
    }
    let cursor: string | undefined
    do {
      const page = this.host.index.listConversations({
        accountScope: ACCOUNT,
        documentId: client.document.documentId,
        includeArchived: true,
        limit: 200,
        cursor,
      })
      for (const conversation of page.items) {
        const scope = this.scope(client, conversation.conversationId)
        for (const run of this.host
          .runtime()
          .replay(scope)
          .runs.filter((r) => r.scope.documentId === client.document.documentId &&
            (!terminal.has(r.status) || (r.status === 'cancelled' && r.dispatch === 'unknown')))) {
          if (!this.closing && !client.workspaceInvalidated && (await this.host.detachSourceRun?.(client.wc, run))) continue
          const result = (await this.host
            .runtime()
            .cancel({ scope, runId: run.runId })) as RuntimeRun
          if (!terminal.has(result.status) || result.dispatch === 'unknown')
            throw new Error('FENCE_PENDING: document cannot rebind before its old task is fenced')
        }
      }
      cursor = page.nextCursor
    } while (cursor)
    if (this.clients.get(client.wc.id) === client) this.clients.delete(client.wc.id)
  }

  async close(): Promise<void> {
    this.closing = true
    for (const pending of this.pendingStarts) pending.abort.abort()
    await Promise.allSettled([...this.clients.values()].map((client) => this.closeClient(client)))
    await this.host.runtime().close()
  }
}
