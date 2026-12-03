import type { AgentMessage, AgentToolCall, AgentToolDef } from '@neuprose/agent-core'
import { aiFetch } from '../fetch'
import { httpBodyDetail } from '../http-error'
import { opencodeSessionHeaders } from '../providers'
import { modelEchoesReasoning } from '../registry'
import type { AiChatResponse, AiProviderConfig } from '../types'
import { createStreamWatchdog, type StreamWatchdog } from '../watchdog'
import {
  endpointUrl,
  jsonBodyInsteadOfSse,
  openAiContentText,
  parseToolInput,
  readCappedResponseText,
  sseErrorText,
  sseDataEvents,
  throwIfCreditsNotice,
  throwIfToolCountOverBudget,
  throwIfToolJsonOverBudget,
  usageCount,
  type StreamCallbacks,
} from './shared'
import type { AiTokenUsage } from '../types'

function openAiMessages(
  system: string,
  messages: AgentMessage[],
  echoReasoning: boolean,
): unknown[] {
  const out: unknown[] = [{ role: 'system', content: system }]
  for (const m of messages) {
    if (m.role === 'user') {
      if (!m.images?.length) {
        out.push({ role: 'user', content: m.text })
      } else {
        out.push({
          role: 'user',
          content: [
            ...(m.text ? [{ type: 'text', text: m.text }] : []),
            ...m.images.map((img) => ({
              type: 'image_url',
              image_url: { url: `data:${img.mime};base64,${img.base64}` },
            })),
          ],
        })
      }
    } else if (m.role === 'assistant') {
      const hasTools = !!(m.toolCalls && m.toolCalls.length > 0)

      out.push({
        role: 'assistant',
        content: m.text || (hasTools ? null : '(no content)'),
        ...(echoReasoning && m.reasoning ? { reasoning_content: m.reasoning } : {}),
        ...(hasTools
          ? {
              tool_calls: m.toolCalls!.map((call) => ({
                id: call.id,
                type: 'function',
                function: { name: call.name, arguments: JSON.stringify(call.input) },
              })),
            }
          : {}),
      })
    } else {
      for (const r of m.results) {

        out.push({
          role: 'tool',
          tool_call_id: r.id,
          content: r.isError ? `Error: ${r.output}` : r.output,
        })
      }
    }
  }
  return out
}

function emitOpenAiJsonMessage(bodyText: string, cb: StreamCallbacks): void {
  let msg: {
    choices?: Array<{
      message?: {
        content?: unknown
        reasoning_content?: string
        tool_calls?: Array<{ id?: string; function?: { name?: string; arguments?: string } }>
      }
      finish_reason?: string | null
    }>
    usage?: { prompt_tokens?: unknown; completion_tokens?: unknown }
    error?: { message?: string } | string
  }
  try {
    msg = JSON.parse(bodyText) as typeof msg
  } catch {
    throw new Error(`The model returned an unparseable JSON body: ${httpBodyDetail(bodyText)}`)
  }
  if (msg.error) throw new Error(sseErrorText(msg.error, 'Model error'))
  const choice = msg.choices?.[0]
  let emitted = false
  if (choice?.message?.reasoning_content) {
    emitted = true
    cb.onReasoningDelta?.(choice.message.reasoning_content)
  }
  if (choice?.message?.content) {

    const text = openAiContentText(choice.message.content)
    if (text) {
      emitted = true
      cb.onDelta(text)
    }
  }
  const toolCalls: AgentToolCall[] = []
  for (const tc of choice?.message?.tool_calls ?? []) {
    if (!tc.function?.name) continue

    throwIfToolCountOverBudget(toolCalls.length + 1, 'openai-compatible')
    emitted = true
    const { input, error } = parseToolInput(tc.function.arguments ?? '')
    toolCalls.push({
      id: tc.id ?? crypto.randomUUID(),
      name: tc.function.name,
      input,
      inputError: error,
    })
  }

  const lastTool = toolCalls.at(-1)
  if (choice?.finish_reason === 'length' && lastTool) lastTool.truncated = true
  for (const call of toolCalls) cb.onToolCall(call)
  if (!emitted) throw new Error(`The model returned no content: ${httpBodyDetail(bodyText)}`)
  if (choice?.finish_reason === 'length') cb.onStopReason?.('max_tokens')
  const jsonUsage = msg.usage as
    { prompt_tokens?: unknown; completion_tokens?: unknown } | undefined
  if (jsonUsage) {
    const usage: AiTokenUsage = {}
    const input = usageCount(jsonUsage.prompt_tokens)
    const output = usageCount(jsonUsage.completion_tokens)
    if (input !== undefined) usage.inputTokens = input
    if (output !== undefined) usage.outputTokens = output
    if (usage.inputTokens !== undefined || usage.outputTokens !== undefined) cb.onUsage?.(usage)
  }
}

export interface OpenAiRequestOptions {
  omitTemperature?: boolean | undefined

  useMaxCompletionTokens?: boolean | undefined

  bodyExtras?: Record<string, unknown> | undefined

  echoReasoning?: boolean | undefined

  reasoningEffort?: string | undefined

  headers?: Record<string, string> | undefined

  idleTimeoutMs?: number | undefined
}

const usageRejectedGateways = new Set<string>()

export function resetUsageRejectedGateways(): void {
  usageRejectedGateways.clear()
}

export async function streamOpenAiCompatible(
  baseUrl: string,
  config: AiProviderConfig,
  system: string,
  messages: AgentMessage[],
  tools: AgentToolDef[],
  maxTokens: number,
  cb: StreamCallbacks,
  options: OpenAiRequestOptions = {},
): Promise<void> {
  const wd = createStreamWatchdog(cb.signal, undefined, options.idleTimeoutMs)
  const requestUsage = !usageRejectedGateways.has(baseUrl)
  return wd.guard(() =>
    openAiCompatibleTurn(baseUrl, config, system, messages, tools, maxTokens, cb, wd, {
      ...options,
      requestUsage,
    }).catch((e) => {

      if (!requestUsage || wd.signal.aborted || !/HTTP 4(?:00|22):[\s\S]*stream_options/i.test(e instanceof Error ? e.message : String(e)))
        throw e
      usageRejectedGateways.add(baseUrl)
      return openAiCompatibleTurn(baseUrl, config, system, messages, tools, maxTokens, cb, wd, {
        ...options,
        requestUsage: false,
      })
    }),
  )
}

async function openAiCompatibleTurn(
  baseUrl: string,
  config: AiProviderConfig,
  system: string,
  messages: AgentMessage[],
  tools: AgentToolDef[],
  maxTokens: number,
  cb: StreamCallbacks,
  wd: StreamWatchdog,
  options: OpenAiRequestOptions & { requestUsage?: boolean | undefined },
): Promise<void> {
  const onBytes = () => {
    wd.touch()
    cb.onActivity?.()
  }
  const response = await aiFetch(endpointUrl(baseUrl, 'chat/completions'), {
    method: 'POST',
    signal: wd.signal,
    headers: {
      'Content-Type': 'application/json',
      ...(config.apiKey ? { Authorization: `Bearer ${config.apiKey}` } : {}),
      ...opencodeSessionHeaders(baseUrl, cb.sessionId),

      ...options.headers,
    },
    body: JSON.stringify({
      model: config.model,
      ...(options.useMaxCompletionTokens
        ? { max_completion_tokens: maxTokens }
        : { max_tokens: maxTokens }),
      messages: openAiMessages(
        system,
        messages,
        options.echoReasoning ?? modelEchoesReasoning(config.model),
      ),
      ...(tools.length > 0
        ? {
            tools: tools.map((t) => ({
              type: 'function',
              function: { name: t.name, description: t.description, parameters: t.inputSchema },
            })),
          }
        : {}),
      ...(options.omitTemperature ? {} : { temperature: 0.3 }),
      ...options.bodyExtras,
      ...(options.reasoningEffort ? { reasoning_effort: options.reasoningEffort } : {}),
      stream: true,

      ...(options.requestUsage ? { stream_options: { include_usage: true } } : {}),
    }),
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
    return emitOpenAiJsonMessage(jsonBody, cb)
  }

  const pendingTools = new Map<number, { id: string; name: string; json: string }>()
  let stopReason: string | undefined
  let abnormalFinish: string | undefined
  let sawFinish = false
  let sawDone = false
  let emitted = false
  let turnUsage: AiTokenUsage | undefined
  const flushTools = () => {
    const entries = [...pendingTools.entries()].sort(([a], [b]) => a - b)
    const lastIndex = entries.at(-1)?.[0]
    for (const [index, pending] of entries) {
      if (pending.name) {
        const { input, error } = parseToolInput(pending.json)
        emitted = true
        cb.onToolCall({
          id: pending.id,
          name: pending.name,
          input,
          inputError: error,

          ...(stopReason === 'max_tokens' && index === lastIndex ? { truncated: true } : {}),
        })
      }
    }
    pendingTools.clear()
  }
  for await (const sse of sseDataEvents(response.body, onBytes)) {
    if (sse.raw === '[DONE]') {
      sawDone = true
      break
    }

    if (sse.json === undefined) continue
    const event = sse.json as {
      choices?: Array<{
        delta?: {
          content?: unknown

          reasoning_content?: string
          reasoning?: string
          tool_calls?: Array<{
            index: number
            id?: string
            function?: { name?: string; arguments?: string }
          }>
        }
        finish_reason?: string | null
      }>

      usage?: { prompt_tokens?: unknown; completion_tokens?: unknown }
      error?: { message?: string } | string
    }
    if (event.error) throw new Error(sseErrorText(event.error, 'Model stream error'))

    if (event.usage) {
      const usage: AiTokenUsage = {}
      const input = usageCount(event.usage.prompt_tokens)
      const output = usageCount(event.usage.completion_tokens)
      if (input !== undefined) usage.inputTokens = input
      if (output !== undefined) usage.outputTokens = output
      if (usage.inputTokens !== undefined || usage.outputTokens !== undefined) {
        turnUsage = usage
      }
    }
    const choice = event.choices?.[0]
    if (!choice) continue
    const reasoning = choice.delta?.reasoning_content ?? choice.delta?.reasoning
    if (typeof reasoning === 'string' && reasoning) {
      emitted = true
      cb.onReasoningDelta?.(reasoning)
    }
    if (choice.delta?.content) {

      const text = openAiContentText(choice.delta.content)
      if (text) {
        emitted = true
        cb.onDelta(text)
      }
    }
    for (const tc of choice.delta?.tool_calls ?? []) {
      if (!pendingTools.has(tc.index)) {
        throwIfToolCountOverBudget(pendingTools.size + 1, 'openai-compatible')
      }
      const pending = pendingTools.get(tc.index) ?? {
        id: tc.id ?? crypto.randomUUID(),
        name: '',
        json: '',
      }
      if (tc.id) pending.id = tc.id

      if (tc.function?.name) {
        pending.name = tc.function.name.startsWith(pending.name)
          ? tc.function.name
          : pending.name + tc.function.name
      }
      if (tc.function?.arguments) {
        pending.json += tc.function.arguments
        throwIfToolJsonOverBudget(pending.json.length, 'openai-compatible')
      }
      pendingTools.set(tc.index, pending)
    }
    if (choice.finish_reason) {
      sawFinish = true
      if (choice.finish_reason === 'length') stopReason = 'max_tokens'
      else if (choice.finish_reason !== 'stop' && choice.finish_reason !== 'tool_calls') {
        abnormalFinish = choice.finish_reason
      }
      flushTools()
    }
  }

  if (!sawFinish) {
    const broken = [...pendingTools.values()].filter((p) => p.name && parseToolInput(p.json).error)
    if (broken.length > 0) {
      const received = broken.reduce((n, p) => n + p.json.length, 0)
      throw new Error(
        `The model stream closed while sending tool arguments (${received} chars received); the connection was dropped. ` +
          'If this recurs on a large request (e.g. generating a whole document), ask for the output in several smaller parts.',
      )
    }
  }
  flushTools()
  if (!sawFinish && !sawDone && emitted) {
    throw new Error('The model stream ended before a finish_reason or [DONE] marker')
  }

  if (!emitted && abnormalFinish) {
    throw new Error(`The model returned no content (finish_reason=${abnormalFinish})`)
  }
  if (!emitted && !sawFinish) {
    throw new Error('The model returned no content (empty stream)')
  }
  if (stopReason) cb.onStopReason?.(stopReason)
  if (turnUsage) cb.onUsage?.(turnUsage)
}

export async function chatOpenAiCompatible(
  wd: StreamWatchdog,
  baseUrl: string,
  config: AiProviderConfig,
  system: string,
  user: string,
  options: OpenAiRequestOptions = {},
): Promise<AiChatResponse> {
  const response = await aiFetch(endpointUrl(baseUrl, 'chat/completions'), {
    method: 'POST',
    signal: wd.signal,
    headers: {
      'Content-Type': 'application/json',
      ...(config.apiKey ? { Authorization: `Bearer ${config.apiKey}` } : {}),
      ...opencodeSessionHeaders(baseUrl),
      ...options.headers,
    },
    body: JSON.stringify({
      model: config.model,
      messages: [
        { role: 'system', content: system },
        { role: 'user', content: user },
      ],
      ...(options.omitTemperature ? {} : { temperature: 0.3 }),
      ...options.bodyExtras,
      ...(options.reasoningEffort ? { reasoning_effort: options.reasoningEffort } : {}),
    }),
  })
  wd.touch()
  if (!response.ok) {
    return {
      ok: false,
      error: `HTTP ${response.status}: ${httpBodyDetail(await readCappedResponseText(response, () => wd.touch()))}`,
    }
  }

  const bodyText = await readCappedResponseText(response, () => wd.touch())
  let json: { choices?: Array<{ message?: { content?: unknown } }> }
  try {
    json = JSON.parse(bodyText) as typeof json
  } catch {
    return {
      ok: false,
      error: `AI returned a non-JSON response: ${httpBodyDetail(bodyText)}`,
    }
  }
  const content = openAiContentText(json.choices?.[0]?.message?.content)
  if (!content) return { ok: false, error: 'AI returned an empty response' }
  return { ok: true, content }
}
