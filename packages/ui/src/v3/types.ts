import type { ReactNode } from 'react'
import type { Lang } from '@neuprose/i18n'
import type { MarkdownNav } from '../Markdown'
import type {
  AgentToolPaletteEntry,
  AgentRuntimeSnapshot,
  AgentInteractionProjection,
  AgentSubtaskTranscript,
  AgentTokenUsage,
  AgentToolCallItem,
  AgentToolCallPhase,
  AgentUsageProjection,
  AgentConversationView,
  AgentEditTarget,
  AgentWorkspaceProjection,
  AgentUiCommand,
  AgentTaskProjection,
} from '../../../../packages/agent-runtime/src/ui-contracts'

export type DocumentKind = 'docs' | 'slides' | 'sheets' | 'markdown' | 'pdf' | 'latex'

export interface DocumentScope {
  readonly documentId: string
  readonly workspaceId?: string | undefined
  readonly kind: DocumentKind | 'workspace'
  readonly title: string
  readonly filePath?: string | null | undefined
}

export type ConversationStatus = 'active' | 'archived' | 'deleting' | 'deleted'

export interface WorkspaceNavigation {
  readonly workspaces: readonly AgentWorkspaceProjection[]
  readonly projectWorkspaceId?: string | undefined
  readonly view: AgentConversationView
  readonly pending: boolean
  readonly onSelect: (view: AgentConversationView, projectWorkspaceId?: string) => void
  readonly onCreate: () => void
  readonly onPickSourcePaths?: (workspaceId: string) => Promise<string[]>
  readonly onCreateSourceChat?: (workspaceId: string, paths: string[], title: string) => Promise<void>
  readonly onSaveBrief?: (projectWorkspaceId: string, brief: string, previous: string) => void
  readonly onStyle?: (command: Extract<AgentUiCommand, { type: 'workspace.style' }>) => void
  readonly factSources?: readonly { name: string; version: string; anchor: string }[]
  readonly onReview?: (command: Pick<Extract<AgentUiCommand, { type: 'workspace.review' }>, 'id' | 'revision' | 'action' | 'replacement'>) => void
  readonly onFact?: (command: Extract<AgentUiCommand, { type: 'workspace.fact' }>) => void
  readonly onRelink: (projectWorkspaceId: string) => void
  readonly onClaimPendingConversation: (projectWorkspaceId: string, pendingConversationId: string) => void
  readonly onAttachConversation?: ((projectWorkspaceId: string) => void) | undefined
}

export interface ConversationRecord {
  readonly sourceSelection?: { projectWorkspaceId: string; paths: string[] }
  readonly conversationId: string
  readonly documentId: string
  readonly title: string
  readonly status: ConversationStatus
  readonly createdAt: string
  readonly updatedAt: string
  readonly currentSegmentId?: string | undefined
}

export type ContextReferenceSourceKind =
  | 'document-snapshot'
  | 'conversation-excerpt'
  | 'shared-preference'

export interface ContextReference {
  readonly pendingMessageId?: string | undefined
  readonly attachment?: NonNullable<AgentRuntimeSnapshot['references']>[number]['attachment']
  readonly referenceId: string
  readonly ownerAccountScope?: string | undefined
  readonly sourceKind: ContextReferenceSourceKind
  readonly title: string
  readonly contentHash?: string | undefined
  readonly version?: string | undefined
  readonly scopeDescription?: string | undefined
  readonly canRead: boolean
  readonly canWrite: false
  readonly providerDisclosure?:
    | ('allowed-by-task-policy' | 'requires-approval' | 'denied')
    | undefined
  readonly status: 'active' | 'revoked' | 'expired'
  readonly expiresAt?: string | undefined
}

export type TaskStatus =
  | 'idle'
  | 'running'
  | 'stopping'
  | 'stopped'
  | 'completed'
  | 'partial'
  | 'ready'
  | 'saved'
  | 'blocked'
  | 'failed'
  | 'interrupted'
  | 'unknown'

export interface SubagentTask {
  readonly id: string
  readonly runId?: string | undefined
  readonly parentTaskId?: string | undefined
  readonly childSessionId?: string | undefined
  readonly name: string
  readonly role?: string | undefined
  readonly goal: string
  readonly status:
    | 'idle'
    | 'running'
    | 'stopping'
    | 'completed'
    | 'failed'
    | 'stopped'
    | 'interrupted'
    | 'unknown'
  readonly cancellable?: boolean | undefined
  readonly stopPending?: boolean | undefined
  readonly stopError?: string | undefined
  readonly progressText?: string | undefined
  readonly budgetUsed?: string | undefined
  readonly error?: string | undefined
  readonly startedAt?: string | undefined
  readonly endedAt?: string | undefined
  readonly activeTurnStartedAt?: string | undefined
  readonly lastTurnCompleted?: boolean | undefined
  readonly finalSummary?: string | undefined
  readonly tokenUsage?: AgentTokenUsage | undefined
  readonly toolCalls?: readonly AgentToolCallItem[] | undefined
}

export interface ChangeImpact {
  readonly target: string
  readonly summary: string
  readonly reversible?: boolean | undefined
}

export interface TaskCardState {
  readonly goal: string
  readonly undoRunId?: string | undefined
  readonly documentResult?: React.ReactNode
  readonly currentStep?: string | undefined
  readonly status: TaskStatus
  readonly statusText?: string | undefined

  readonly subagents: readonly SubagentTask[]
  readonly usage?: readonly AgentUsageProjection[] | undefined

  readonly qaSucceeded?: boolean | undefined

  readonly visualReviewed?: boolean | undefined

  readonly visualReviewFailed?: boolean | undefined
  readonly visualReviewNotice?: string | undefined

  readonly completedItems?: readonly string[] | undefined

  readonly missingDataNotice?: string | undefined

  readonly stoppingNotice?: string | undefined

  readonly savedRevision?: string | undefined
  readonly savedTime?: string | undefined

  readonly impacts?: readonly ChangeImpact[] | undefined

  readonly receiptId?: string | undefined

  readonly artifactState?: ('draft' | 'preview' | 'partial' | 'ready' | 'saved') | undefined

  readonly quality?:
    | { readonly checked: readonly string[]; readonly notRun: readonly string[]; readonly failed?: readonly string[] }
    | undefined

  readonly stillDirty?: boolean | undefined
}

export interface SkillCatalogItem {
  readonly skillId: string
  readonly name: string
  readonly version?: string | undefined
  readonly description: string
  readonly source: string
  readonly enabled: boolean
  readonly trustMode?: ('trusted' | 'sandboxed' | 'untrusted' | 'unknown') | undefined

  readonly recommendedModules?: readonly DocumentKind[] | undefined
  readonly author?: string | undefined
  readonly tags?: readonly string[] | undefined
  readonly preflight?: ('ready' | 'partial' | 'blocked' | 'unknown') | undefined
  readonly notice?: string | undefined
}

export type CapabilityGapReason =
  | 'no-target'
  | 'not-implemented'
  | 'model-unavailable'
  | 'not-authorized'
  | 'version-incompatible'
  | 'dependencies-unknown'
  | 'resource-unavailable'

export interface CapabilityGap {
  readonly actionId: string
  readonly reason: CapabilityGapReason
  readonly missingCapabilities: readonly string[]
  readonly explanation: string
}

export interface SkillPreflightResult {
  readonly status: 'ready' | 'partial' | 'blocked' | 'unknown'
  readonly checkedTargetWorkspaceIds?: readonly string[] | undefined
  readonly allowedActionIds?: readonly string[] | undefined
  readonly gaps: readonly CapabilityGap[]
  readonly userNotice: string
  readonly alternatives: readonly {
    readonly label: string
    readonly requiresNewAuthority: boolean
  }[]
}

export interface AiToolActivity {
  readonly id?: string | undefined
  readonly name: string

  readonly label?: string | undefined
  readonly summary: string
  readonly phase?: AgentToolCallPhase | undefined
  readonly running?: boolean | undefined
  readonly isError?: boolean | undefined
  readonly output?: string | undefined

  readonly resultRunId?: string | undefined
  readonly error?: string | undefined
  readonly arguments?: string | undefined
  readonly argumentsStreaming?: boolean | undefined
  readonly argumentsTruncated?: boolean | undefined
  readonly filePath?: string | undefined
  readonly subCalls?: readonly AiToolActivity[] | undefined
}

export interface AiV3Message {
  readonly id: string
  readonly conversationId: string
  readonly role: 'user' | 'assistant' | 'system'
  readonly text: string
  readonly createdAt: string
  readonly runId?: string | undefined
  readonly streaming?: boolean | undefined
  readonly isError?: boolean | undefined
  readonly undelivered?: boolean | undefined
  readonly persisted?: boolean | undefined
  readonly tools?: readonly AiToolActivity[] | undefined
  readonly scope?:
    | {
        readonly label: string
        readonly details?: string | undefined
      }
    | undefined
  readonly attachments?:
    | readonly {
        readonly name: string
        readonly size?: number | undefined
        readonly ext?: string | undefined
        readonly path?: string | undefined
      }[]
    | undefined
  readonly skills?: readonly string[] | undefined
  readonly autoApplied?:
    | {
        readonly opCount: number
        readonly summary?: string | undefined
      }
    | undefined
}

export type BridgeConnectionStatus = 'connected' | 'connecting' | 'pending' | 'error'

export interface QuotedMessageItem {
  readonly id: string
  readonly role: 'user' | 'assistant'
  readonly label: string
  readonly excerpt: string
}

export interface AiV3PanelProps {
  readonly runUsage?: readonly AgentUsageProjection[] | undefined

  /** A bounded text-only conversation with no tool, skill, or extension actions. */
  readonly chatOnly?: boolean | undefined

  readonly document: DocumentScope

  readonly lang?: Lang | undefined

  readonly conversations: readonly ConversationRecord[]

  readonly activeConversationId: string

  readonly onSelectConversation: (conversationId: string) => void

  readonly onCreateConversation: () => void

  readonly workspaceNavigation?: WorkspaceNavigation | undefined

  readonly editTarget?: AgentEditTarget | null | undefined

  readonly activeEditTarget?: AgentEditTarget | undefined

  readonly onRenameConversation?: ((conversationId: string, newTitle: string) => void) | undefined

  readonly onArchiveConversation?: ((conversationId: string, archived: boolean) => void) | undefined

  readonly onExportConversation?:
    | ((conversationId: string, format: 'markdown' | 'json') => void)
    | undefined

  readonly onDeleteConversation?: ((conversationId: string) => void) | undefined

  readonly scopeQuote?:
    | {
        readonly label: string
        readonly excerpt?: string | undefined

        readonly preview?: ReactNode | undefined

        readonly selectionKey?: string | undefined
        /** 在用户明确插入引用时捕获，不随编辑器后续焦点变化。 */
        readonly focusToken?: string | undefined
        readonly locked?: boolean | undefined
        readonly onDismiss?: (() => void) | undefined
      }
    | undefined

  readonly quotedMessage?: QuotedMessageItem | undefined

  readonly onQuoteMessage?: ((quote: QuotedMessageItem) => void) | undefined

  readonly onDismissQuotedMessage?: (() => void) | undefined

  readonly onBranchFromMessage?: ((messageId: string, excerpt: string) => void) | undefined

  readonly references?: readonly ContextReference[] | undefined

  readonly onRemoveReference?: ((referenceId: string) => void) | undefined
  readonly onViewReference?: ((referenceId: string, imageUrl?: string) => void) | undefined
  readonly onLoadReferenceImage?: ((referenceId: string) => Promise<string | undefined>) | undefined

  readonly messages: readonly AiV3Message[]

  readonly task?: TaskCardState | null | undefined

  readonly allSubagents?: readonly SubagentTask[] | undefined

  readonly onStopTask?: (() => void) | undefined

  readonly onStopSubtask?: ((subagent: SubagentTask) => Promise<void> | void) | undefined

  readonly onLoadSubtaskTranscript?:
    | ((subagent: SubagentTask) => Promise<AgentSubtaskTranscript>)
    | undefined

  readonly onOpenFile?: ((filePath: string) => void) | undefined

  readonly onUndoLastAction?: (() => void) | undefined

  readonly skillsCatalog: readonly SkillCatalogItem[]

  readonly attachedSkillIds: readonly string[]

  readonly onToggleSkill: (skillId: string) => void

  readonly skillPreflight?: SkillPreflightResult | null | undefined

  readonly composerPrompt: string
  readonly onComposerPromptChange: (val: string) => void

  readonly onSend: (text: string, taskModel?: 'writing' | 'planning') => void

  readonly busy: boolean
  readonly canSend?: boolean | undefined
  readonly navs?: readonly MarkdownNav[] | undefined
  readonly onExtensionsChanged?: (() => void) | undefined
  readonly onSearchConversations?: ((query: string, includeArchived: boolean) => void) | undefined
  readonly onSearchSkills?: ((query: string) => void) | undefined

  readonly attachments?:
    | readonly {
        readonly name: string
        readonly size?: number | undefined
        readonly ext?: string | undefined
        readonly path?: string | undefined
      }[]
    | undefined
  readonly importing?: boolean
  readonly onImportAttachments?: ((files: Extract<AgentUiCommand, { type: 'resources.import' }>['files']) => Promise<void>) | undefined
  readonly onPickAttachments?: (() => void) | undefined
  readonly onPickDirectory?: (() => void) | undefined

  readonly onListTools?: (() => Promise<readonly AgentToolPaletteEntry[]>) | undefined
  readonly onRemoveAttachment?: ((index: number) => void) | undefined
  readonly onAddPastedImage?: ((dataUrl: string, ext: string) => void) | undefined

  readonly onOpenModelSettings?: (() => void | Promise<void>) | undefined
  readonly renderModelPicker?: (() => ReactNode) | undefined

  readonly interactions?: readonly AgentInteractionProjection[] | undefined

  readonly onAnswerInteraction?:
    | ((interactionId: string, answer: string, decision?: 'allow' | 'allow-task' | 'deny' | 'cancel') => void)
    | undefined

  readonly commandMode?: 'ask' | 'auto' | 'full' | undefined

  readonly onChangeCommandMode?: ((mode: 'ask' | 'auto' | 'full') => void) | undefined

  readonly bridgeStatus?: BridgeConnectionStatus | undefined
  readonly bridgeNotice?: string | undefined

  readonly composerStart?: {
    heading: string
    placeholder: string
    starterScope: 'blankSlides'
  } | undefined
  readonly onCheckpoints?: (() => void) | undefined
  readonly headerExtra?: ReactNode | undefined

  readonly utilityStrip?: ReactNode | undefined

  readonly topBanner?: ReactNode | undefined

  readonly conversationExtra?: ReactNode | undefined
  readonly onOpenProjectSource?: ((file: { name: string; version: string; anchor: string }) => void) | undefined
  readonly projectFileTasks?: readonly AgentTaskProjection[] | undefined

  readonly bottomBanner?: ReactNode | undefined

  readonly open?: boolean | undefined
  readonly onCollapse?: (() => void) | undefined
  readonly onExpand?: (() => void) | undefined
  readonly hideRail?: boolean | undefined
  readonly className?: string | undefined
}
