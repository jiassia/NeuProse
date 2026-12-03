export interface AgentToolDef {
  name: string
  description: string

  inputSchema: Record<string, unknown>
}

export interface AgentToolCall {
  id: string
  name: string
  input: Record<string, unknown>

  inputError?: string | undefined

  truncated?: boolean | undefined

  signature?: string | undefined
}

export interface AgentToolResult {
  id: string

  name: string
  output: string
  isError?: boolean | undefined
  images?: AgentImage[] | undefined
}

export interface AgentImage {

  base64: string

  mime: string
}

export interface AgentTokenUsage {
  inputTokens?: number
  outputTokens?: number
}

export type AgentMessage =
  | { role: 'user'; text: string; images?: AgentImage[] | undefined }

  | {
      role: 'assistant'
      text: string
      toolCalls?: AgentToolCall[] | undefined
      reasoning?: string | undefined
    }
  | { role: 'tool'; results: AgentToolResult[] }

export interface MindMapTreeNode {
  label: string

  block?: number
  children?: MindMapTreeNode[]
}

export interface ToolDisplay {
  kind: 'images' | 'links' | 'text' | 'mindmap'

  items?: Array<{ url: string; title?: string; thumb?: string }>

  text?: string

  tree?: MindMapTreeNode
}

export interface ToolExecution {

  output: string
  isError?: boolean

  mutated?: boolean

  summary: string

  display?: ToolDisplay
}

export type AgentPhaseKind =

  | 'requesting'
  | 'thinking'
  | 'responding'

  | 'tool-input'
  | 'tool-running'

export interface AgentPhase {
  kind: AgentPhaseKind
  toolName?: string | undefined
}

export interface AgentStreamRequest {
  system: string
  messages: AgentMessage[]
  tools: AgentToolDef[]
}

export interface AgentStreamCallbacks {
  onDelta(text: string): void

  onReasoning?(text: string): void

  onToolCall(call: AgentToolCall): void

  onPhase?(phase: AgentPhase): void

  onStopReason?(reason: string): void

  onUsage?(usage: AgentTokenUsage): void
  onDone(): void
  onError(error: string): void
}

export interface AgentStreamHandle {

  cancel(): void
}

export interface AgentTransport {
  stream(request: AgentStreamRequest, callbacks: AgentStreamCallbacks): AgentStreamHandle
}
