import type { AgentToolCall } from '@neuprose/agent-core'
import type { AiTokenUsage } from '../types'

export function endpointUrl(baseUrl: string, path: string, search?: string): string {
  const url = new URL(baseUrl)
  const base = url.pathname.replace(/\/+$/, '')
  const suffix = path.replace(/^\/+/, '')
  url.pathname = suffix ? `${base}/${suffix}` : base
  url.hash = ''
  if (search !== undefined) url.search = search
  return url.toString()
}

export const MAX_SSE_LINE_BYTES = 4 * 1024 * 1024
export const MAX_RESPONSE_BODY_BYTES = MAX_SSE_LINE_BYTES

export class ResponseBodyTooLargeError extends Error {
  constructor(
    readonly receivedBytes: number,
    readonly capBytes: number,
  ) {
    super(`Response body exceeded the ${capBytes}-byte limit (${receivedBytes} bytes)`)
    this.name = 'ResponseBodyTooLargeError'
  }
}

export interface CappedReadOptions {
  maxBytes?: number
  onBytes?: () => void

  onOverflow?: 'throw' | 'truncate'
}

export async function readCappedResponseText(
  response: Response,
  options: (() => void) | CappedReadOptions = {},
): Promise<string> {
  const opts = typeof options === 'function' ? { onBytes: options } : options
  const maxBytes = opts.maxBytes ?? MAX_RESPONSE_BODY_BYTES
  const truncate = opts.onOverflow === 'truncate'
  const declaredBytes = Number(response.headers.get('content-length'))
  if (!truncate && Number.isFinite(declaredBytes) && declaredBytes > maxBytes) {
    if (response.body) await response.body.cancel().catch(() => undefined)
    throw new ResponseBodyTooLargeError(declaredBytes, maxBytes)
  }
  if (!response.body) return ''

  const reader = response.body.getReader()
  const decoder = new TextDecoder()
  let text = ''
  let bytes = 0
  try {
    for (;;) {
      const { done, value } = await reader.read()
      if (done) break
      opts.onBytes?.()
      const total = bytes + value.byteLength
      if (truncate && total >= maxBytes) {
        text += decoder.decode(value.subarray(0, maxBytes - bytes), { stream: true })
        break
      }
      if (total > maxBytes) throw new ResponseBodyTooLargeError(total, maxBytes)
      bytes += value.byteLength
      text += decoder.decode(value, { stream: true })
    }
    return text + decoder.decode()
  } catch (err) {

    if (!truncate) throw err
    return text + decoder.decode()
  } finally {
    await reader.cancel().catch(() => undefined)
    reader.releaseLock()
  }
}

export function openAiContentText(content: unknown): string {
  if (typeof content === 'string') return content
  if (Array.isArray(content)) {
    return content
      .map((part) => {
        const item = part as { type?: unknown; text?: unknown; thought?: unknown } | null
        if (item?.thought === true ||
            (item?.type !== undefined && item.type !== 'text' && item.type !== 'output_text')) return ''
        const text = item?.text
        return typeof text === 'string' ? text : ''
      })
      .join('')
  }
  return ''
}

export async function* sseLines(
  body: NodeJS.ReadableStream | ReadableStream<Uint8Array>,
  onBytes?: () => void,
): AsyncGenerator<string> {
  const decoder = new TextDecoder()
  let buffer = ''
  let lineBytes = 0
  const stream = body as ReadableStream<Uint8Array>
  const reader = stream.getReader()
  try {
    while (true) {
      const { done, value } = await reader.read()
      if (done) break
      onBytes?.()
      for (const byte of value) {
        if (byte === 0x0a) {
          lineBytes = 0
          continue
        }
        lineBytes++
        if (lineBytes > MAX_SSE_LINE_BYTES) {
          throw new Error(
            `SSE line exceeded buffer limit (${lineBytes} bytes, cap ${MAX_SSE_LINE_BYTES}); the gateway sent a line without newline.`,
          )
        }
      }
      buffer += decoder.decode(value, { stream: true })
      const lines = buffer.split('\n')
      buffer = lines.pop() ?? ''
      for (const line of lines) yield line
    }

    buffer += decoder.decode()
    if (buffer) yield buffer
  } finally {

    await reader.cancel().catch(() => undefined)
    reader.releaseLock()
  }
}

export const MAX_TOOL_JSON_CHARS = 512_000

export interface SseDataEvent {
  raw: string

  json: unknown
}

export async function* sseDataEvents(
  body: NodeJS.ReadableStream | ReadableStream<Uint8Array>,
  onBytes?: () => void,
): AsyncGenerator<SseDataEvent> {
  let parts: string[] = []
  let size = 0, depth = 0, quoted = false, escaped = false
  const encoder = new TextEncoder()
  const flush = (): SseDataEvent | undefined => {
    if (!parts.length) return undefined
    const raw = parts.join('\n')
    parts = []
    size = depth = 0
    quoted = escaped = false
    return { raw, json: parseJson(raw) }
  }
  for await (const line of sseLines(body, onBytes)) {
    if (line.startsWith(':')) continue
    if (!line.startsWith('data:')) {
      if (line.trim()) continue
      const held = flush()
      if (held) yield held
      continue
    }
    const raw = line.slice(5).trim()
    if (!raw) continue
    if (raw === '[DONE]') {
      const held = flush()
      if (held) yield held
      yield { raw, json: undefined }
      continue
    }
    if (!parts.length && !/^[[{]/.test(raw)) {
      yield { raw, json: parseJson(raw) }
      continue
    }
    size += encoder.encode(raw).byteLength + (parts.length ? 1 : 0)
    if (size > MAX_SSE_LINE_BYTES || parts.length >= 65536) throw new Error('SSE event exceeded buffer limit')
    parts.push(raw)
    for (const c of raw) {
      if (quoted) {
        if (escaped) escaped = false
        else if (c === '\\') escaped = true
        else if (c === '"') quoted = false
      } else if (c === '"') quoted = true
      else if (c === '{' || c === '[') depth++
      else if (c === '}' || c === ']') depth--
    }
    if (!quoted && depth <= 0) { const event = flush(); if (event) yield event }
  }
  const held = flush()
  if (held) yield held
}

function parseJson(value: string): unknown {
  try {
    return JSON.parse(value) as unknown
  } catch {
    return undefined
  }
}

export function throwIfToolJsonOverBudget(jsonLength: number, provider: string): void {
  if (jsonLength > MAX_TOOL_JSON_CHARS) {
    throw new Error(
      `Tool call arguments exceeded the ${provider} buffer limit (${jsonLength} chars, cap ${MAX_TOOL_JSON_CHARS}); ` +
        'the provider kept streaming argument fragments without finishing. Ask for the output in several smaller parts.',
    )
  }
}

export const MAX_STREAM_TOOL_CALLS = 100

export function throwIfToolCountOverBudget(count: number, provider: string): void {
  if (count > MAX_STREAM_TOOL_CALLS) {
    throw new Error(
      `Too many streamed tool calls (${count}, cap ${MAX_STREAM_TOOL_CALLS}) for ${provider}; ` +
        'the provider kept starting tool calls without finishing the turn.',
    )
  }
}

export interface StreamCallbacks {
  onDelta: (text: string) => void
  onToolCall: (call: AgentToolCall) => void

  onReasoningDelta?: (text: string) => void

  onStopReason?: (reason: string) => void

  onUsage?: (usage: AiTokenUsage) => void

  onActivity?: () => void

  sessionId?: string
  /** Explicit effort for a Codex app-server turn when the caller has verified it. */
  reasoningEffort?: string
  /** Omit optional Responses reasoning fields when endpoint capabilities are unknown. */
  omitReasoningMetadata?: boolean
  signal: AbortSignal
}

export function usageCount(value: unknown): number | undefined {
  const n = typeof value === 'string' ? Number(value) : value
  return typeof n === 'number' && Number.isFinite(n) && n >= 0 ? n : undefined
}

function repairUnescapedQuotes(json: string): string {
  let out = ''
  let inStr = false
  for (let i = 0; i < json.length; i++) {
    const c = json[i]!
    if (!inStr) {
      if (c === '"') inStr = true
      out += c
      continue
    }
    if (c === '\\') {
      out += c + (json[++i] ?? '')
      continue
    }
    if (c === '"') {
      let j = i + 1
      while (j < json.length && ' \n\r\t'.includes(json[j]!)) j++
      const next = json[j]
      if (next === undefined || ',}]:'.includes(next)) {
        inStr = false
        out += c
      } else {
        out += '\\"'
      }
      continue
    }
    out += c
  }
  return out
}

export function sseErrorText(error: unknown, fallback: string): string {
  if (typeof error === 'string' && error) return error
  if (error && typeof error === 'object') {
    const message = (error as { message?: unknown }).message
    if (typeof message === 'string' && message) return message
    try {
      return JSON.stringify(error)
    } catch {

    }
  }
  return fallback
}

export async function jsonBodyInsteadOfSse(
  response: Response,
  onBytes?: () => void,
): Promise<string | null> {
  const contentType = response.headers.get('content-type') ?? ''
  return contentType.toLowerCase().includes('application/json')
    ? readCappedResponseText(response, onBytes)
    : null
}

export class AiCreditsError extends Error {
  constructor(notice: string) {
    super(notice)
    this.name = 'AiCreditsError'
  }
}

function creditsNoticeText(value: unknown): string | null {
  if (typeof value === 'string') {
    const t = value.toLowerCase()
    const credits = t.includes('credit') && (t.includes('exhausted') || t.includes('insufficient'))
    return credits ? value : null
  }
  if (Array.isArray(value) || (value && typeof value === 'object')) {
    for (const v of Object.values(value)) {
      const hit = creditsNoticeText(v)
      if (hit) return hit
    }
  }
  return null
}

export function throwIfCreditsNotice(bodyText: string): void {
  let parsed: unknown
  try {
    parsed = JSON.parse(bodyText)
  } catch {
    return
  }
  const notice = creditsNoticeText(parsed)
  if (notice) throw new AiCreditsError(notice)
}

export function parseToolInput(json: string): { input: Record<string, unknown>; error?: string } {
  if (!json.trim()) return { input: {} }
  let parsed: unknown
  try {
    parsed = JSON.parse(json)
  } catch (e) {
    try {
      parsed = JSON.parse(repairUnescapedQuotes(json))
    } catch {
      const msg = e instanceof Error ? e.message : String(e)
      return { input: {}, error: `${msg}; raw: ${json.slice(0, 500)}` }
    }
  }
  if (!isPlainObject(parsed)) {
    return { input: {}, error: `tool input must be a JSON object; raw: ${json.slice(0, 500)}` }
  }
  return { input: parsed }
}

export function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}
