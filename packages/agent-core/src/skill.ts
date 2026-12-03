import type { AgentToolCall, AgentToolDef, ToolExecution } from './types'

export interface ExecutedToolCall {
  name: string

  ok: boolean
}

export interface AgentSkill {
  id: string

  systemPrompt: string
  tools: AgentToolDef[]

  buildContext?(): string

  executeTool(call: AgentToolCall, signal?: AbortSignal): ToolExecution | Promise<ToolExecution>

  verifyResponse?(finalText: string, executed: readonly ExecutedToolCall[]): string | null
}

