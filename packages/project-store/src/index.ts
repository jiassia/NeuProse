export { ProjectStore, canonicalPathKey } from './store.js'
export { ConversationIndex, INITIAL_DOCUMENT_CONVERSATION } from './conversation-index.js'
export type {
  ConversationScope,
  DocumentKind,
  DocumentIdentity,
  ConversationMetadata,
  ConversationSegment,
  ContextReferenceRecord,
  LegacyHistoryLink,
  WorkflowTargetMetadata,
} from './conversation-index.js'
export type {
  ChatMessage,
  ChatMeta,
  ChatScope,
  ProjectData,
  ProjectIndex,
  ProjectInfo,
  ProjectSummary,
  TimelineEntry,
  ToolActivity,
} from './types.js'
export type {
  AppendChatArgs,
  LoadChatArgs,
  ProjectApi,
  RebindChatArgs,
  ResolveChatArgs,
  ResolveChatResult,
} from './ipc.js'
