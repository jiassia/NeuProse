import type { AgentMessage, AgentToolCall, AgentToolDef } from '@neuprose/agent-core'
import { aiFetch } from '../fetch'
import { httpBodyDetail } from '../http-error'
import type { AiChatResponse, AiProviderConfig, AiTokenUsage } from '../types'
import { createStreamWatchdog, type StreamWatchdog } from '../watchdog'
import {
  endpointUrl,
  jsonBodyInsteadOfSse,
  parseToolInput,
  readCappedResponseText,
  sseDataEvents,
  sseErrorText,
  throwIfCreditsNotice,
  throwIfToolCountOverBudget,
  throwIfToolJsonOverBudget,
  usageCount,
  type StreamCallbacks,
} from './shared'

const REASONING_SIGNATURE_PREFIX = 'oai-rs:'

type ReasoningRecord = { id: string; encrypted: string }

function reasoningSignature(records: ReasoningRecord[]): string {
  return REASONING_SIGNATURE_PREFIX + JSON.stringify(records.length === 1 ? records[0] : records)
}

function parseReasoningSignature(signature: string | undefined): ReasoningRecord[] {
  if (!signature?.startsWith(REASONING_SIGNATURE_PREFIX)) return []
  try {
    const parsed = JSON.parse(signature.slice(REASONING_SIGNATURE_PREFIX.length))
    const records: unknown[] = Array.isArray(parsed) ? parsed : [parsed]
    return records.filter((r): r is ReasoningRecord => !!r && typeof r === 'object' &&
      'id' in r && typeof r.id === 'string' && 'encrypted' in r && typeof r.encrypted === 'string')
  } catch {
    return []
  }
}

function responsesInput(messages: AgentMessage[]): unknown[] {
  const out: unknown[] = []
  for (const m of messages) {
    if (m.role === 'user') {
      out.push({
        role: 'user',
        content: [
          ...(m.text || !m.images?.length ? [{ type: 'input_text', text: m.text }] : []),
          ...(m.images ?? []).map((img) => ({
            type: 'input_image',
            image_url: `data:${img.mime};base64,${img.base64}`,
            detail: 'auto',
          })),
        ],
      })
    } else if (m.role === 'assistant') {
      const calls = m.toolCalls ?? []
      const reasoning = parseReasoningSignature(calls[0]?.signature)
      for (const record of reasoning) {
        out.push({
          type: 'reasoning',
          id: record.id,
          encrypted_content: record.encrypted,
          summary: [],
        })
      }

      if (m.text || calls.length === 0) {
        out.push({
          role: 'assistant',
          content: [{ type: 'output_text', text: m.text || '(no content)' }],
        })
      }
      for (const call of calls) {
        out.push({
          type: 'function_call',
          call_id: call.id,
          name: call.name,
          arguments: JSON.stringify(call.input),
        })
      }
    } else {
      for (const r of m.results) {
        out.push({
          type: 'function_call_output',
          call_id: r.id,
          output: r.isError ? `Error: ${r.output}` : r.output,
        })
      }
    }
  }
  return out
}

export interface OpenAiResponsesOptions {

  reasoningEffort?: string | undefined
  omitReasoning?: boolean | undefined

  bodyExtras?: Record<string, unknown> | undefined
  headers?: Record<string, string> | undefined
  idleTimeoutMs?: number | undefined
}

function requestBody(
  config: AiProviderConfig,
  system: string,
  input: unknown[],
  tools: AgentToolDef[],
  maxTokens: number,
  options: OpenAiResponsesOptions,
  stream: boolean,
): string {
  return JSON.stringify({
    model: config.model,
    instructions: system,
    input,
    ...(tools.length > 0
      ? {
          tools: tools.map((t) => ({
            type: 'function',
            name: t.name,
            description: t.description,
            parameters: t.inputSchema,
            strict: false,
          })),
        }
      : {}),
    max_output_tokens: maxTokens,
    store: false,
    ...options.bodyExtras,
    ...(options.omitReasoning ? {} : {
      include: ['reasoning.encrypted_content'],
      reasoning: {
        summary: 'auto',
        ...(options.bodyExtras?.reasoning && typeof options.bodyExtras.reasoning === 'object' && !Array.isArray(options.bodyExtras.reasoning) ? options.bodyExtras.reasoning : {}),
        ...(options.reasoningEffort ? { effort: options.reasoningEffort } : {}),
      },
    }),
    stream,
  })
}

interface ResponsesItem {
  id?: string
  type?: string
  call_id?: string
  name?: string
  arguments?: string
  encrypted_content?: string
  content?: Array<{ type?: string; text?: string }>
  summary?: Array<{ type?: string; text?: string }>
}

interface ResponsesObject {
  status?: string
  output?: ResponsesItem[]
  incomplete_details?: { reason?: string }
  usage?: { input_tokens?: unknown; output_tokens?: unknown }
  error?: { message?: string } | string | null
}

function usageOf(raw: ResponsesObject['usage']): AiTokenUsage | undefined {
  if (!raw) return undefined
  const usage: AiTokenUsage = {}
  const input = usageCount(raw.input_tokens)
  const output = usageCount(raw.output_tokens)
  if (input !== undefined) usage.inputTokens = input
  if (output !== undefined) usage.outputTokens = output
  return usage.inputTokens !== undefined || usage.outputTokens !== undefined ? usage : undefined
}

function emitFinishedItems(
  items: ResponsesItem[],
  response: ResponsesObject | undefined,
  cb: StreamCallbacks,
  streamed: { text: Set<string>; reasoning: Set<string> },
): boolean {
  let emitted = streamed.text.size > 0 || streamed.reasoning.size > 0
  const reasoning: ReasoningRecord[] = []
  const toolCalls: AgentToolCall[] = []
  for (const item of items) {
    if (item.type === 'reasoning') {
      if (item.id && item.encrypted_content) {
        reasoning.push({ id: item.id, encrypted: item.encrypted_content })
      }
      if (!streamed.reasoning.has(item.id ?? '') && !streamed.reasoning.has('')) {
        for (const part of item.summary ?? []) {
          if (part.text) {
            emitted = true
            cb.onReasoningDelta?.(part.text)
          }
        }
      }
    } else if (item.type === 'message') {
      if (!streamed.text.has(item.id ?? '') && !streamed.text.has('')) {
        for (const part of item.content ?? []) {
          if (part.type === 'output_text' && part.text) {
            emitted = true
            cb.onDelta(part.text)
          }
        }
      }
    } else if (item.type === 'function_call' && item.name) {
      throwIfToolCountOverBudget(toolCalls.length + 1, 'openai-responses')
      const { input, error } = parseToolInput(item.arguments ?? '')
      toolCalls.push({
        id: item.call_id ?? item.id ?? crypto.randomUUID(),
        name: item.name,
        input,
        inputError: error,
      })
    }
  }
  const cutOff = response?.incomplete_details?.reason === 'max_output_tokens'
  const lastTool = toolCalls.at(-1)
  if (cutOff && lastTool) lastTool.truncated = true
  if (reasoning.length && toolCalls[0]) {
    toolCalls[0].signature = reasoningSignature(reasoning)
  }
  for (const call of toolCalls) {
    emitted = true
    cb.onToolCall(call)
  }
  if (cutOff) cb.onStopReason?.('max_tokens')
  const usage = usageOf(response?.usage)
  if (usage) cb.onUsage?.(usage)
  return emitted
}

function emitJsonResponse(bodyText: string, cb: StreamCallbacks): void {
  let response: ResponsesObject
  try {
    response = JSON.parse(bodyText) as ResponsesObject
  } catch {
    throw new Error(`The model returned an unparseable JSON body: ${httpBodyDetail(bodyText)}`)
  }
  if (response.error) throw new Error(sseErrorText(response.error, 'Model error'))
  const emitted = emitFinishedItems(response.output ?? [], response, cb, { text: new Set(), reasoning: new Set() })
  if (!emitted) throw new Error(`The model returned no content: ${httpBodyDetail(bodyText)}`)
}

export async function streamOpenAiResponses(
  baseUrl: string,
  config: AiProviderConfig,
  system: string,
  messages: AgentMessage[],
  tools: AgentToolDef[],
  maxTokens: number,
  cb: StreamCallbacks,
  options: OpenAiResponsesOptions = {},
): Promise<void> {
  const wd = createStreamWatchdog(cb.signal, undefined, options.idleTimeoutMs)
  return wd.guard(() =>
    responsesTurn(baseUrl, config, system, messages, tools, maxTokens, cb, wd, options),
  )
}

async function responsesTurn(
  baseUrl: string,
  config: AiProviderConfig,
  system: string,
  messages: AgentMessage[],
  tools: AgentToolDef[],
  maxTokens: number,
  cb: StreamCallbacks,
  wd: StreamWatchdog,
  options: OpenAiResponsesOptions,
): Promise<void> {
  const onBytes = () => {
    wd.touch()
    cb.onActivity?.()
  }
  const response = await aiFetch(endpointUrl(baseUrl, 'responses'), {
    method: 'POST',
    signal: wd.signal,
    headers: {
      'Content-Type': 'application/json',
      ...(config.apiKey ? { Authorization: `Bearer ${config.apiKey}` } : {}),
      ...options.headers,
    },
    body: requestBody(config, system, responsesInput(messages), tools, maxTokens, options, true),
  })
  onBytes()
  if (!response.ok || !response.body) {
    throw new Error(
      `HTTP ${response.status}: ${httpBodyDetail(await readCappedResponseText(response, onBytes))}`,
    )
  }
  const jsonBody = await jsonBodyInsteadOfSse(response, onBytes)
  if (jsonBody !== null) {
    throwIfCreditsNotice(jsonBody)
    return emitJsonResponse(jsonBody, cb)
  }

  const argumentChars = new Map<string, number>()
  const finished: ResponsesItem[] = []
  const streamed = { text: new Set<string>(), reasoning: new Set<string>() }
  const slots = new Map<number, ResponsesItem>()
  let completed: ResponsesObject | undefined
  let terminal = false
  for await (const sse of sseDataEvents(response.body, onBytes)) {
    if (sse.raw === '[DONE]') break
    if (sse.json === undefined) continue
    const event = sse.json as {
      type?: string
      delta?: string
      output_index?: number
      item_id?: string
      item?: ResponsesItem
      response?: ResponsesObject
      error?: { message?: string } | string
      message?: string
    }
    switch (event.type) {
      case 'response.output_text.delta':
        if (event.delta) {
          streamed.text.add(event.item_id ?? '')
          cb.onDelta(event.delta)
        }
        break
      case 'response.reasoning_summary_text.delta':
        if (event.delta) {
          streamed.reasoning.add(event.item_id ?? '')
          cb.onReasoningDelta?.(event.delta)
        }
        break
      case 'response.output_item.added':
        if (event.item?.type === 'function_call') {
          throwIfToolCountOverBudget(argumentChars.size + 1, 'openai-responses')
          argumentChars.set(event.item.id ?? String(argumentChars.size), 0)
        }
        break
      case 'response.function_call_arguments.delta': {
        const key = event.item_id ?? ''
        const total = (argumentChars.get(key) ?? 0) + (event.delta?.length ?? 0)
        throwIfToolJsonOverBudget(total, 'openai-responses')
        argumentChars.set(key, total)
        break
      }
      case 'response.output_item.done':
        if (event.item) {
          if (event.output_index !== undefined) slots.set(event.output_index, event.item)
          finished.push(event.item)
        }
        break
      case 'response.completed':
      case 'response.incomplete':
        completed = event.response
        terminal = true
        break
      case 'response.failed':
        throw new Error(
          sseErrorText(event.response?.error ?? 'response.failed', 'Model stream error'),
        )
      case 'error':
        throw new Error(sseErrorText(event.error ?? event.message ?? event, 'Model stream error'))
    }
    if (terminal) break
  }
  if (!terminal) {
    if (finished.some((item) => item.type === 'function_call') || argumentChars.size > 0) {
      throw new Error(
        'The model stream closed while sending tool arguments; the connection was dropped. ' +
          'If this recurs on a large request (e.g. generating a whole document), ask for the output in several smaller parts.',
      )
    }
    if (streamed.text.size || streamed.reasoning.size) throw new Error('The model stream ended before response.completed')
  }
  const items = [...(completed?.output ?? [])]
  const seen = new Set(items.flatMap((item) => [item.id, item.call_id]).filter(Boolean))
  const covered = new Set(items.map((_, index) => slots.get(index)))
  for (const item of finished) {
    if (covered.has(item) || (item.id && seen.has(item.id)) || (item.call_id && seen.has(item.call_id))) continue
    items.push(item)
    if (item.id) seen.add(item.id)
    if (item.call_id) seen.add(item.call_id)
  }
  const emitted = emitFinishedItems(items, completed, cb, streamed)
  if (!emitted) {
    throw new Error(
      terminal
        ? `The model returned no content (status=${completed?.status ?? 'unknown'})`
        : 'The model returned no content (empty stream)',
    )
  }
}

export async function chatOpenAiResponses(
  wd: StreamWatchdog,
  baseUrl: string,
  config: AiProviderConfig,
  system: string,
  user: string,
  options: OpenAiResponsesOptions = {},
): Promise<AiChatResponse> {
  const response = await aiFetch(endpointUrl(baseUrl, 'responses'), {
    method: 'POST',
    signal: wd.signal,
    headers: {
      'Content-Type': 'application/json',
      ...(config.apiKey ? { Authorization: `Bearer ${config.apiKey}` } : {}),
      ...options.headers,
    },
    body: requestBody(
      config,
      system,
      responsesInput([{ role: 'user', text: user }]),
      [],

      16384,
      options,
      false,
    ),
  })
  wd.touch()
  if (!response.ok) {
    return {
      ok: false,
      error: `HTTP ${response.status}: ${httpBodyDetail(await readCappedResponseText(response, () => wd.touch()))}`,
    }
  }
  const bodyText = await readCappedResponseText(response, () => wd.touch())
  let json: ResponsesObject
  try {
    json = JSON.parse(bodyText) as ResponsesObject
  } catch {
    return { ok: false, error: `AI returned a non-JSON response: ${httpBodyDetail(bodyText)}` }
  }
  if (json.error) return { ok: false, error: sseErrorText(json.error, 'Model error') }
  const content = (json.output ?? [])
    .filter((item) => item.type === 'message')
    .flatMap((item) => item.content ?? [])
    .filter((part) => part.type === 'output_text')
    .map((part) => part.text ?? '')
    .join('')
  if (!content) return { ok: false, error: 'AI returned an empty response' }
  return { ok: true, content }
}
