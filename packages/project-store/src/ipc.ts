import type {
  ChatAttachment,
  ChatMessage,
  ChatMeta,
  ChatScope,
  ProjectSummary,
  TimelineEntry,
  ToolActivity,
} from './types.js'

export type {
  ChatAttachment,
  ChatMessage,
  ChatMeta,
  ChatScope,
  ProjectSummary,
  TimelineEntry,
  ToolActivity,
}

export interface AppendChatArgs {
  projectId: string
  chatId: string
  role: 'user' | 'assistant'
  text: string
  tools?: ToolActivity[]
  attachments?: ChatAttachment[]
  scope?: ChatScope
}

export interface LoadChatArgs {
  projectId: string
  chatId: string
  limit?: number
}

export interface ResolveChatArgs {

  filePath: string | null

  tempChatId?: string

  sessionId?: string
}

export interface ResolveChatResult {
  projectId: string
  chatId: string
}

export interface RebindChatArgs {
  projectId: string
  tempChatId: string

  newChatId?: string

  newFilePath?: string

  sessionId?: string
}

export interface ProjectApi {

  resolveChat(args: ResolveChatArgs): Promise<ResolveChatResult>

  appendChat(args: AppendChatArgs): Promise<void>

  loadChat(args: LoadChatArgs): Promise<ChatMessage[]>

  rebindChat(args: RebindChatArgs): Promise<ResolveChatResult>

  listChats(args: { projectId: string }): Promise<ChatMeta[]>

  deleteChat(args: { projectId: string; chatId: string }): Promise<void>
}
