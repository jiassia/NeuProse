export interface ToolActivity {
  name: string
  summary: string
  isError?: boolean

  input?: string

  output?: string
}

export interface ChatAttachment {
  name: string

  path?: string

  ext?: string
  sizeBytes?: number
}

export interface ChatMessage {
  seq: number
  ts: string
  role: 'user' | 'assistant'
  text: string

  fileRef?: string

  tools?: ToolActivity[]

  attachments?: ChatAttachment[]

  scope?: ChatScope
}

export interface ChatScope {
  label: string
  text?: string
}

export interface ProjectInfo {
  id: string
  name: string
  createdAt: string
  updatedAt: string
}

export interface ProjectData extends ProjectInfo {
  files: string[]
}

export interface ProjectIndex {
  projects: ProjectInfo[]

  fileMap: Record<string, string>

  chatIdByPath?: Record<string, string>
}

export interface ChatMeta {
  chatId: string

  updatedAt: string

  approxCount: number

  firstQuestion?: string
}

export interface ProjectSummary extends ProjectInfo {

  fileCount: number

  lastActiveAt: string

  isDefault: boolean
}

export interface TimelineEntry {

  filePath: string

  fileName: string

  chatId: string

  ts: string

  role: 'user' | 'assistant'

  preview: string

  seq: number
}
