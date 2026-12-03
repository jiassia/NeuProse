import type { AgentMessage, AgentToolCall, AgentToolDef } from '@neuprose/agent-core'
import { aiFetch } from '../fetch'
import { httpBodyDetail } from '../http-error'
import { opencodeSessionHeaders } from '../providers'
import type { AiChatResponse, AiProviderConfig, AiTokenUsage } from '../types'
import { createStreamWatchdog, type StreamWatchdog } from '../watchdog'
import { toGeminiSchema } from './gemini-schema'
import {
  endpointUrl,
  isPlainObject,
  jsonBodyInsteadOfSse,
  readCappedResponseText,
  sseErrorText,
  sseDataEvents,
  throwIfCreditsNotice,
  throwIfToolCountOverBudget,
  usageCount,
  type StreamCallbacks,
} from './shared'

export const GEMINI_BASE_URL = 'https://generativelanguage.googleapis.com/v1beta'

function mergeGeminiUsage(
  target: AiTokenUsage,
  usage: { promptTokenCount?: unknown; candidatesTokenCount?: unknown } | undefined,
): void {
  if (!usage) return
  const input = usageCount(usage.promptTokenCount)
  const output = usageCount(usage.candidatesTokenCount)
  if (input !== undefined) target.inputTokens = input
  if (output !== undefined) target.outputTokens = output
}

const SKIP_SIGNATURE = 'skip_thought_signature_validator'

interface GeminiPart {
  text?: string
  thought?: boolean
  functionCall?: { name?: string; args?: Record<string, unknown> }
  thoughtSignature?: string

  thought_signature?: string
}

function geminiToolCall(part: GeminiPart): AgentToolCall {
  const signature = part.thoughtSignature ?? part.thought_signature
  const args: unknown = part.functionCall?.args
  const inputError =
    args === undefined || isPlainObject(args)
      ? undefined
      : `tool input must be a JSON object; raw: ${JSON.stringify(args).slice(0, 500)}`
  return {
    id: crypto.randomUUID(),
    name: part.functionCall?.name ?? '',
    input: isPlainObject(args) ? args : {},
    ...(inputError ? { inputError } : {}),
    ...(signature ? { signature } : {}),
  }
}

function geminiContents(messages: AgentMessage[]): unknown[] {
  return messages.map((m) => {
    if (m.role === 'user') {
      if (!m.images?.length) return { role: 'user', parts: [{ text: m.text }] }
      return {
        role: 'user',
        parts: [
          ...(m.text ? [{ text: m.text }] : []),
          ...m.images.map((img) => ({ inline_data: { mime_type: img.mime, data: img.base64 } })),
        ],
      }
    }
    if (m.role === 'assistant') {
      const parts: unknown[] = []
      if (m.text) parts.push({ text: m.text })
      for (const [i, call] of (m.toolCalls ?? []).entries()) {
        const signature = call.signature ?? (i === 0 ? SKIP_SIGNATURE : undefined)
        parts.push({
          functionCall: { name: call.name, args: call.input },
          ...(signature ? { thoughtSignature: signature } : {}),
        })
      }

      if (parts.length === 0) parts.push({ text: '(no content)' })
      return { role: 'model', parts }
    }
    return {
      role: 'user',
      parts: m.results.map((r) => ({
        functionResponse: {
          name: r.name,
          response: r.isError ? { error: r.output } : { result: r.output },
        },
      })),
    }
  })
}

function emitGeminiJsonMessage(bodyText: string, cb: StreamCallbacks): void {
  let parsed: unknown
  try {
    parsed = JSON.parse(bodyText)
  } catch {
    throw new Error(`Gemini returned an unparseable JSON body: ${httpBodyDetail(bodyText)}`)
  }
  const events = (Array.isArray(parsed) ? parsed : [parsed]) as Array<{
    candidates?: Array<{
      content?: { parts?: GeminiPart[] }
      finishReason?: string
    }>
    promptFeedback?: { blockReason?: string }
    usageMetadata?: { promptTokenCount?: unknown; candidatesTokenCount?: unknown }
    error?: { message?: string } | string
  }>
  let emitted = false
  let toolCallCount = 0
  let stopReason: string | undefined
  let abnormalFinish: string | undefined
  const usage: AiTokenUsage = {}
  for (const event of events) {
    if (event.error) throw new Error(sseErrorText(event.error, 'Gemini error'))
    if (event.promptFeedback?.blockReason) {
      throw new Error(`Gemini blocked the prompt (${event.promptFeedback.blockReason})`)
    }
    mergeGeminiUsage(usage, event.usageMetadata)
    const finishReason = event.candidates?.[0]?.finishReason
    if (finishReason === 'MAX_TOKENS') stopReason = 'max_tokens'
    else if (finishReason && finishReason !== 'STOP') abnormalFinish = finishReason
    for (const part of event.candidates?.[0]?.content?.parts ?? []) {
      if (part.text) {
        emitted = true
        if (part.thought === true) cb.onReasoningDelta?.(part.text)
        else cb.onDelta(part.text)
      }
      if (part.functionCall?.name) {
        emitted = true

        throwIfToolCountOverBudget(++toolCallCount, 'gemini')
        cb.onToolCall(geminiToolCall(part))
      }
    }
  }
  if (!emitted) {
    throw new Error(
      abnormalFinish
        ? `Gemini returned no content (finishReason=${abnormalFinish})`
        : `Gemini returned no content: ${httpBodyDetail(bodyText)}`,
    )
  }
  if (stopReason) cb.onStopReason?.(stopReason)
  if (usage.inputTokens !== undefined || usage.outputTokens !== undefined) cb.onUsage?.(usage)
}

export interface GeminiRequestOptions {
  omitTemperature?: boolean | undefined

  headers?: Record<string, string> | undefined

  idleTimeoutMs?: number | undefined

  thinkingLevel?: string | undefined
}

export async function streamGemini(
  config: AiProviderConfig,
  system: string,
  messages: AgentMessage[],
  tools: AgentToolDef[],
  maxTokens: number,
  cb: StreamCallbacks,
  baseUrl = GEMINI_BASE_URL,
  options: GeminiRequestOptions = {},
): Promise<void> {
  const wd = createStreamWatchdog(cb.signal, undefined, options.idleTimeoutMs)
  return wd.guard(() =>
    geminiTurn(config, system, messages, tools, maxTokens, cb, baseUrl, wd, options),
  )
}

async function geminiTurn(
  config: AiProviderConfig,
  system: string,
  messages: AgentMessage[],
  tools: AgentToolDef[],
  maxTokens: number,
  cb: StreamCallbacks,
  baseUrl: string,
  wd: StreamWatchdog,
  options: GeminiRequestOptions,
): Promise<void> {
  const onBytes = () => {
    wd.touch()
    cb.onActivity?.()
  }
  const url = endpointUrl(baseUrl, `models/${config.model}:streamGenerateContent`, '?alt=sse')
  const response = await aiFetch(url, {
    method: 'POST',
    signal: wd.signal,
    headers: {
      'Content-Type': 'application/json',
      'x-goog-api-key': config.apiKey,
      ...opencodeSessionHeaders(baseUrl, cb.sessionId),
      ...options.headers,
    },
    body: JSON.stringify({
      systemInstruction: { parts: [{ text: system }] },
      contents: geminiContents(messages),
      ...(tools.length > 0
        ? {
            tools: [
              {
                functionDeclarations: tools.map((t) => ({
                  name: t.name,
                  description: t.description,

                  parameters: toGeminiSchema(t.inputSchema),
                })),
              },
            ],
          }
        : {}),

      generationConfig: {
        ...(options.omitTemperature ? {} : { temperature: 0.3 }),
        ...(options.thinkingLevel
          ? { thinkingConfig: { thinkingLevel: options.thinkingLevel } }
          : {}),
        maxOutputTokens: maxTokens,
      },
    }),
  })

  onBytes()
  if (!response.ok || !response.body) {
    throw new Error(
      `Gemini HTTP ${response.status}: ${httpBodyDetail(await readCappedResponseText(response, onBytes))}`,
    )
  }
  const jsonBody = await jsonBodyInsteadOfSse(response, onBytes)
  if (jsonBody !== null) {
    throwIfCreditsNotice(jsonBody)
    return emitGeminiJsonMessage(jsonBody, cb)
  }
  let stopReason: string | undefined
  let abnormalFinish: string | undefined
  let sawFinish = false
  let emitted = false
  let toolCallCount = 0
  const turnUsage: AiTokenUsage = {}
  for await (const sse of sseDataEvents(response.body, onBytes)) {

    if (sse.json === undefined) continue
    const event = sse.json as {
      candidates?: Array<{
        content?: { parts?: GeminiPart[] }
        finishReason?: string
      }>
      promptFeedback?: { blockReason?: string }
      usageMetadata?: { promptTokenCount?: unknown; candidatesTokenCount?: unknown }
      error?: { message?: string } | string
    }
    if (event.error) throw new Error(sseErrorText(event.error, 'Gemini stream error'))
    if (event.promptFeedback?.blockReason) {
      throw new Error(`Gemini blocked the prompt (${event.promptFeedback.blockReason})`)
    }

    mergeGeminiUsage(turnUsage, event.usageMetadata)
    const finishReason = event.candidates?.[0]?.finishReason
    if (finishReason) sawFinish = true
    if (finishReason === 'MAX_TOKENS') stopReason = 'max_tokens'
    else if (finishReason && finishReason !== 'STOP') abnormalFinish = finishReason
    for (const part of event.candidates?.[0]?.content?.parts ?? []) {
      if (part.text) {
        emitted = true
        if (part.thought === true) cb.onReasoningDelta?.(part.text)
        else cb.onDelta(part.text)
      }

      if (part.functionCall?.name) {
        throwIfToolCountOverBudget(++toolCallCount, 'gemini')
        emitted = true
        cb.onToolCall(geminiToolCall(part))
      }
    }
  }

  if (!emitted && abnormalFinish) {
    throw new Error(`Gemini returned no content (finishReason=${abnormalFinish})`)
  }
  if (!emitted && !sawFinish) {
    throw new Error('Gemini returned no content (empty stream)')
  }
  if (!sawFinish) {
    throw new Error('Gemini stream ended before a finishReason')
  }
  if (stopReason) cb.onStopReason?.(stopReason)
  if (turnUsage.inputTokens !== undefined || turnUsage.outputTokens !== undefined)
    cb.onUsage?.(turnUsage)
}

export async function chatGemini(
  wd: StreamWatchdog,
  config: AiProviderConfig,
  system: string,
  user: string,
  baseUrl = GEMINI_BASE_URL,
  options: GeminiRequestOptions = {},
): Promise<AiChatResponse> {
  const url = endpointUrl(baseUrl, `models/${config.model}:generateContent`)
  const response = await aiFetch(url, {
    method: 'POST',
    signal: wd.signal,
    headers: {
      'Content-Type': 'application/json',
      'x-goog-api-key': config.apiKey,
      ...opencodeSessionHeaders(baseUrl),
      ...options.headers,
    },
    body: JSON.stringify({
      systemInstruction: { parts: [{ text: system }] },
      contents: [{ role: 'user', parts: [{ text: user }] }],
      generationConfig: {
        ...(options.omitTemperature ? {} : { temperature: 0.3 }),
        ...(options.thinkingLevel
          ? { thinkingConfig: { thinkingLevel: options.thinkingLevel } }
          : {}),
      },
    }),
  })
  wd.touch()
  if (!response.ok) {
    return {
      ok: false,
      error: `Gemini HTTP ${response.status}: ${httpBodyDetail(await readCappedResponseText(response, () => wd.touch()))}`,
    }
  }

  const bodyText = await readCappedResponseText(response, () => wd.touch())
  let json: {
    candidates?: Array<{ content?: { parts?: Array<{ text?: string; thought?: boolean }> } }>
  }
  try {
    json = JSON.parse(bodyText) as {
      candidates?: Array<{ content?: { parts?: Array<{ text?: string; thought?: boolean }> } }>
    }
  } catch {
    return {
      ok: false,
      error: `Gemini returned a non-JSON response: ${httpBodyDetail(bodyText)}`,
    }
  }
  const content = json.candidates?.[0]?.content?.parts?.filter((p) => p.thought !== true).map((p) => p.text ?? '').join('')
  if (!content) return { ok: false, error: 'Gemini returned an empty response' }
  return { ok: true, content }
}
