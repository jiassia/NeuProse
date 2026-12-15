export const CONTROL_FILE = 'control.json'
export const CONTROL_PROTOCOL = 1
export const CONTROL_MAX_REQUEST_BYTES = 64 * 1024

export interface ControlEndpoint {
  protocol: number
  pid: number

  endpoint: string
  token: string
}

export type ControlTarget =
  | { kind: 'slide'; slide: number; el?: string }
  | { kind: 'block'; block: number }
  | { kind: 'range'; sheet?: string; range: string }
  | { kind: 'page'; page: number }

export type ControlRequest =
  | { cmd: 'open'; path: string; target?: ControlTarget }
  | { cmd: 'selection'; path: string }
  | AgentControlRequest

interface AgentControlBase {
  cmd: 'agent'

  path: string
  conversationId?: string

  entryChannel: 'cli' | 'mcp'
}

export type AgentControlRequest = AgentControlBase &
  (
    | { action: 'start'; requestId: string; prompt: string }
    | { action: 'status' | 'stop'; runId: string }
    | { action: 'history'; cursor?: string; limit?: number }
    | { action: 'conversations' }
  )

export interface AgentTaskControl {
  execute(request: AgentControlRequest): Promise<Record<string, unknown>>
}

export function publicAgentTaskError(error: unknown): {
  code: string
  sideEffect: 'none' | 'may-have-occurred'
  message: string
} {
  const value = error && typeof error === 'object' ? (error as Record<string, unknown>) : {}
  const code =
    typeof value.code === 'string' && /^[A-Z][A-Z0-9_]{0,63}$/.test(value.code)
      ? value.code
      : 'INTERNAL_ERROR'
  return {
    code,
    sideEffect: value.sideEffect === 'none' ? 'none' : 'may-have-occurred',
    message: `${code}: Agent task request failed. Inspect task status before retrying.`,
  }
}

export function parseAgentControlRequest(input: unknown): AgentControlRequest | null {
  if (!input || typeof input !== 'object' || Array.isArray(input)) return null
  const value = input as Record<string, unknown>
  const text = (item: unknown, max: number): item is string =>
    typeof item === 'string' && item.trim().length > 0 && item.length <= max && !item.includes('\0')
  if (
    value.cmd !== 'agent' ||
    !text(value.path, 32_768) ||
    (value.entryChannel !== 'cli' && value.entryChannel !== 'mcp') ||
    (value.conversationId !== undefined && !text(value.conversationId, 256))
  )
    return null
  const keys = new Set(['cmd', 'path', 'conversationId', 'entryChannel', 'action'])
  switch (value.action) {
    case 'start':
      if (!text(value.requestId, 256) || !text(value.prompt, 48_000)) return null
      keys.add('requestId')
      keys.add('prompt')
      break
    case 'status':
    case 'stop':
      if (!text(value.runId, 256)) return null
      keys.add('runId')
      break
    case 'history':
      if (value.cursor !== undefined && !text(value.cursor, 2_048)) return null
      if (
        value.limit !== undefined &&
        (!Number.isSafeInteger(value.limit) ||
          (value.limit as number) < 1 ||
          (value.limit as number) > 200)
      )
        return null
      keys.add('cursor')
      keys.add('limit')
      break
    case 'conversations':
      break
    default:
      return null
  }
  if (Object.keys(value).some((key) => !keys.has(key))) return null
  return value as unknown as AgentControlRequest
}

export interface ControlEnvelope {
  token: string
  request: ControlRequest
}

export type ControlErrorReason =
  | 'target_not_found'
  | 'out_of_range'
  | 'sheet_not_found'
  | 'source_changed'
  | 'invalid_argument'
  | 'unsupported'
  | 'file_not_found'
  | 'file_not_open_in_gui'
  | 'app_unavailable'
  | 'app_crashed'

export interface ControlError {
  reason: ControlErrorReason
  message: string
  detail?: Record<string, unknown>
}

export type ControlReply =
  { ok: true; result: Record<string, unknown> } | { ok: false; error: ControlError }

export type RendererControlRequest =
  | { cmd: 'goto'; target: ControlTarget | { kind: 'quote'; quote: string }
    | { kind: 'source-block'; block: number }
    | { kind: 'line'; line: number; sourceName?: string; sourceSha256?: string } }
  | { cmd: 'selection' }

export type RendererControlReply =
  | { status: 'ok'; result: Record<string, unknown> }
  | { status: 'not_ready' }
  | { status: 'error'; error: ControlError }
