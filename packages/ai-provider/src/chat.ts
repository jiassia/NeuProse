import { chatWithDeepSeekAccount } from './deepseek-account'
import { chatAnthropic } from './protocols/anthropic'
import { chatGemini } from './protocols/gemini'
import { chatOpenAiCompatible } from './protocols/openai-compatible'
import { chatOpenAiResponses } from './protocols/openai-responses'
import { ResponseBodyTooLargeError } from './protocols/shared'
import { chatCodexAppServer } from './codex-app-server'
import { getProviderAdapter, type ResolvedEndpoint } from './registry'
import {
  configForWireModel,
  anthropicThinkingFields,
  geminiThinkingLevelFor,
  openAiEffortFor,
  toggleThinkingBodyFor,
} from './thinking-effort'
import type { AiChatResponse, AiProviderConfig, AiProviderId } from './types'
import { AI_CHAT_RESPONSE_TIMEOUT_MS, createStreamWatchdog } from './watchdog'

export async function chatForProvider(
  provider: AiProviderId,
  config: AiProviderConfig,
  system: string,
  user: string,
  signal?: AbortSignal,
): Promise<AiChatResponse> {
  if (provider === 'deepseek' && config.deepseekAuth === 'account')
    return chatWithDeepSeekAccount({ model: config.model, system, user, ...(signal ? { signal } : {}) })

  let endpoint: ResolvedEndpoint
  try {
    endpoint = getProviderAdapter(provider).resolveEndpoint(config)
  } catch (e) {
    return { ok: false as const, error: e instanceof Error ? e.message : String(e) }
  }

  const wd = createStreamWatchdog(signal, AI_CHAT_RESPONSE_TIMEOUT_MS, endpoint.idleTimeoutMs)
  const result = wd.guard(() => {
    config = configForWireModel(config, endpoint.model)
    switch (endpoint.protocol) {
      case 'codex-app-server':
        return chatCodexAppServer(config, system, user, wd.signal)
      case 'anthropic':
        return chatAnthropic(wd, config, system, user, endpoint.baseUrl, {
          headers: endpoint.headers,
          ...anthropicThinkingFields(config),
        })
      case 'gemini':
        return chatGemini(wd, config, system, user, endpoint.baseUrl, {
          omitTemperature: endpoint.omitTemperature,
          headers: endpoint.headers,
          thinkingLevel: geminiThinkingLevelFor(config),
        })
      case 'openai-compatible':
        return chatOpenAiCompatible(wd, endpoint.baseUrl, config, system, user, {
          omitTemperature: endpoint.omitTemperature,

          bodyExtras: { ...endpoint.bodyExtras, ...toggleThinkingBodyFor(config) },
          headers: endpoint.headers,
          reasoningEffort: openAiEffortFor(config, endpoint.protocol),
        })
      case 'openai-responses':
        return chatOpenAiResponses(wd, endpoint.baseUrl, config, system, user, {
          bodyExtras: endpoint.bodyExtras,
          headers: endpoint.headers,
          reasoningEffort: openAiEffortFor(config, endpoint.protocol),
        })
    }
  })
  return result.catch((e) => {
    if (e instanceof ResponseBodyTooLargeError) return { ok: false as const, error: e.message }
    throw e
  })
}
