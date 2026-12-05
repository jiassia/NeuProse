import { normalizeCustomProfile } from './custom-profile'
import { resolveCustomEndpoints } from './custom-endpoints'
import { clampMaxOutputTokens, normalizeModelLimits } from './model-limits'
export { DEFAULT_MAX_OUTPUT_TOKENS, MIN_MAX_OUTPUT_TOKENS, MAX_MAX_OUTPUT_TOKENS, clampMaxOutputTokens, maxOutputTokensOf } from './model-limits'
import { defaultAiMediaSettings, resolveAiMediaSettings } from './media-settings'
import { defaultAiSearchSettings, resolveAiSearchSettings } from './search-settings'
import { normalizeCompletionSettings, normalizeInlineCompletionSettings } from './completion-settings'
import type { AiProviderId, AiProviderMeta, AiSettings, LegacyAiSettings } from './types'

export function opencodeSessionHeaders(
  baseUrl: string | undefined,
  sessionId?: string,
): Record<string, string> {
  return baseUrl?.startsWith('https://opencode.ai/')
    ? { 'x-opencode-session': sessionId || crypto.randomUUID() }
    : {}
}

export const DEEPSEEK_V41_FLASH = 'deep-seek-v4.1-flash'

export const DEFAULT_AI_PROVIDER: AiProviderId = 'anthropic'

export const AI_PROVIDERS: AiProviderMeta[] = [
  {
    id: 'codex',
    label: 'Codex CLI',

    models: [],
    defaultModel: '',
    keyPlaceholder: '',
    needsCliPath: true,
  },
  {
    id: 'anthropic',
    label: 'Claude',

    models: [
      'claude-opus-5-5',
      'claude-sonnet-5-5',
      'claude-fable-5-1',
      'claude-haiku-5-5',
      'claude-sonnet-5',
      'claude-opus-5',
      'claude-fable-5',
      'claude-sonnet-4-6',
    ],
    defaultModel: 'claude-sonnet-5-5',
    keyPlaceholder: 'sk-ant-api03-...',
  },
  {
    id: 'gemini',
    label: 'Gemini',

    models: [
      'gemini-4-argon',
      'gemini-3.8-flash',
      'gemini-3.7-flash',
      'gemini-3.1-pro-preview',
      'gemini-3.6-flash',
      'gemini-3.5-flash-lite',
      'gemini-3.1-flash-lite',
    ],
    defaultModel: 'gemini-3.8-flash',
    keyPlaceholder: 'AIza...',
  },
  {
    id: 'deepseek',
    label: 'DeepSeek',

    models: ['deepseek-v4-pro', 'deepseek-flash'],
    defaultModel: 'deepseek-v4-pro',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'openai',
    label: 'OpenAI',

    models: [
      'gpt-6.1-terra',
      'gpt-6.1-sol',
      'gpt-6-astra',
      'gpt-6-sol',
      'gpt-6-luna',
      'gpt-5.6-sol',
      'gpt-5.6-terra',
      'gpt-5.6-luna',
      'gpt-5.5',
      'gpt-5.4',
      'gpt-5.4-mini',
    ],
    defaultModel: 'gpt-6.1-terra',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'kimi',
    label: 'Kimi',

    models: ['kimi-k3.1-pro', 'kimi-k3'],
    defaultModel: 'kimi-k3.1-pro',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'glm',
    label: 'GLM',

    models: ['glm-5.3', 'glm-5.3-flash', 'glm-5.2'],
    defaultModel: 'glm-5.3',
    keyPlaceholder: 'xxxxxxxx.xxxxxxxx',
  },
  {
    id: 'qwen',
    label: 'Qwen',

    models: ['qwen3.8-max', 'qwen3.8-flash', 'qwen3.7-plus', 'qwen3.7-flash'],
    defaultModel: 'qwen3.8-max',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'doubao',
    label: 'Doubao',

    models: ['doubao-seed-2-1-pro-260628', 'doubao-seed-2-1-turbo-260628'],
    defaultModel: 'doubao-seed-2-1-pro-260628',
    keyPlaceholder: 'xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx',
  },
  {
    id: 'mimo',
    label: 'MiMo',

    models: ['mimo-v2.6-pro', 'mimo-v2.6-flash'],
    defaultModel: 'mimo-v2.6-pro',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'hunyuan',
    label: 'Hunyuan',

    models: ['hy4-preview', 'hy3'],
    defaultModel: 'hy4-preview',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'ling',
    label: 'Ling',

    models: [
      'Ling-3.0-flash',
      'Ling-3.0-flash-VL',
      'Ling-3.0-tiny',
      'Ling-2.6-1T',
      'Ring-2.6-1T',
      'Ling-2.6-flash',
    ],
    defaultModel: 'Ling-3.0-flash',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'spark',
    label: 'Spark',

    models: ['spark-x2.5'],
    defaultModel: 'spark-x2.5',
    keyPlaceholder: 'ak-...',
  },
  {
    id: 'longcat',
    label: 'LongCat',

    models: ['LongCat-2.5-Preview', 'LongCat-2.0'],
    defaultModel: 'LongCat-2.0',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'minimax',
    label: 'MiniMax',

    models: ['MiniMax-M3.1-Flash', 'MiniMax-M3'],
    defaultModel: 'MiniMax-M3.1-Flash',
    keyPlaceholder: 'eyJ...',
  },
  {
    id: 'xai',
    label: 'Grok',

    models: ['grok-4.7', 'grok-4.6', 'grok-4.5'],
    defaultModel: 'grok-4.6',
    keyPlaceholder: 'xai-...',
  },
  {
    id: 'mistral',
    label: 'Mistral',

    models: ['mistral-medium-latest', 'mistral-large-latest', 'mistral-small-latest'],
    defaultModel: 'mistral-medium-latest',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'openrouter',
    label: 'OpenRouter',

    liveModels: true,
    models: [
      'openrouter/auto',
      'anthropic/claude-opus-5.5',
      'anthropic/claude-sonnet-5',
      'openai/gpt-6-astra',
      'openai/gpt-6-sol',
      'openai/gpt-6-luna',
      'openai/gpt-5.6-sol',
      'moonshotai/kimi-k3.1-pro',
      'moonshotai/kimi-k3',
      'minimax/minimax-m3.1-flash:free',
      'minimax/minimax-m3',
    ],
    defaultModel: 'openrouter/auto',
    keyPlaceholder: 'sk-or-...',
  },
  {
    id: 'requesty',
    label: 'Requesty',

    models: [
      'claude-sonnet-5',
      'claude-opus-5-5',
      'claude-opus-4-8',
      'gpt-6-sol',
      'gpt-6-luna',
      'gpt-5.6-sol',
      'gpt-5.6-terra',
      'gemini-3.7-flash',
      'deepseek-v4-pro',
      'kimi-k3',
    ],
    defaultModel: 'claude-sonnet-5',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'opper',
    label: 'Opper',

    models: [
      'claude-sonnet-4-6',
      'claude-opus-5',
      'gpt-5.5',
      'gpt-5.4-mini',
      'gemini-3.8-flash',
      'deepseek-v4-pro',
      'kimi-k3',
      'mistral-large-2512',
    ],
    defaultModel: 'claude-sonnet-4-6',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'cheaperinference',
    label: 'Cheaper Inference',

    models: ['gpt-5.4-mini', 'gpt-5.4', 'claude-sonnet-5', 'gemini-3.1-pro'],
    defaultModel: 'gpt-5.4-mini',
    keyPlaceholder: 'ci_live_...',
  },
  {
    id: 'atlascloud',
    label: 'Atlas Cloud',

    models: [
      'deepseek-ai/deepseek-v4-pro',
      'deepseek-ai/deepseek-v4-flash',
      'moonshotai/kimi-k3',
      'moonshotai/kimi-k2.6',
      'zai-org/glm-5.3',
      'zai-org/glm-5.3-flash',
      'qwen/qwen3.8-max',
      'qwen/qwen3.5-flash',
      'minimaxai/minimax-m3',
    ],
    defaultModel: 'deepseek-ai/deepseek-v4-pro',
    keyPlaceholder: 'apikey-...',
  },
  {
    id: 'runcrate',
    label: 'Runcrate',

    models: [
      'deepseek-ai/DeepSeek-V4.1-Flash',
      'deepseek-ai/DeepSeek-V4.1-Flash-1017',
      'zai-org/GLM-5.3',
      'zai-org/GLM-5.3-Flash',
      'moonshotai/Kimi-K2.6',
      'Qwen/Qwen3.8-Flash',
      'openai/gpt-oss-120b',
    ],
    defaultModel: 'deepseek-ai/DeepSeek-V4.1-Flash',
    keyPlaceholder: 'rc_live_...',
  },
  {
    id: 'cloudgpu',
    label: 'CloudGPU',

    models: ['deepseek-v4.1-flash', 'deepseek-v4-pro', 'glm-5.3-flash', 'kimi-k2.6', 'minimax-m3'],
    defaultModel: 'deepseek-v4.1-flash',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'siliconflow',
    label: 'SiliconFlow',

    models: [
      'deepseek-ai/DeepSeek-V4.1-Flash',
      'deepseek-ai/DeepSeek-V4-Pro',
      'deepseek-ai/DeepSeek-V3.2',
      'zai-org/GLM-5.3',
      'zai-org/GLM-5.3-Flash',
      'moonshotai/Kimi-K2.7-Code',
      'Qwen/Qwen3.8-27B',
    ],
    defaultModel: 'deepseek-ai/DeepSeek-V4-Pro',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'ppio',
    label: 'PPIO',

    models: [
      'deepseek/deepseek-v4.1-flash',
      'deepseek/deepseek-v4-pro',
      'moonshotai/kimi-k3',
      'zai-org/glm-5.3',
      'qwen/qwen3.8-max',
      'minimax/minimax-m3.1-flash',
    ],
    defaultModel: 'deepseek/deepseek-v4.1-flash',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'opencode-zen',
    label: 'OpenCode Zen',

    models: [
      'claude-sonnet-5',
      'claude-opus-5-5',
      'claude-opus-5',
      'claude-fable-5-1',
      'claude-haiku-5-5',
      'gemini-3.7-flash',
      'gemini-3.1-pro',
      'kimi-k3',
      'kimi-k2.7-code',
      'deepseek-v4-pro',
      'deepseek-v4-flash',
      'glm-5.2',
      'minimax-m3.1-flash-free',
      'minimax-m3',
      'qwen3.6-plus',
    ],
    defaultModel: 'claude-sonnet-5',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'opencode-go',
    label: 'OpenCode Go',

    models: [
      'kimi-k2.7-code',
      'kimi-k3',
      'kimi-k2.6',
      'glm-5.3',
      'glm-5.3-flash',
      'glm-5.2',
      'deepseek-v4-pro',
      'deepseek-v4-flash',
      'deepseek-v4.1-flash',
      'qwen3.8-max',
      'qwen3.8-flash',
      'minimax-m3',
      'mimo-v2.5-pro',
      'mimo-v2.6-pro',
      'mimo-v2.6-flash',
      'longcat-2.0',
      'longcat-2.5-preview-free',
      'hy4-preview',
      'hy3',
    ],
    defaultModel: 'kimi-k2.7-code',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'commandcode',
    label: 'Command Code',

    models: [
      'zai-org/GLM-5.3',
      'zai-org/GLM-5.2',
      'deepseek/deepseek-v4-pro',
      'deepseek/deepseek-v4.1-flash',
      'deepseek/deepseek-v4-flash',
      'moonshotai/Kimi-K2.7-Code',
      'moonshotai/Kimi-K3',
      'Qwen/Qwen3.8-Max',
      'Qwen/Qwen3.8-27B',
      'MiniMaxAI/MiniMax-M3',
      'minimax/minimax-m3.1-flash',
      'tencent/hy3-paid',
      'google/gemini-3.8-flash',
      'google/gemini-3.7-flash',
    ],
    defaultModel: 'zai-org/GLM-5.3',
    keyPlaceholder: 'CMD API key',
  },
  {
    id: 'custom',
    label: 'Custom',
    models: [],
    defaultModel: '',
    keyPlaceholder: 'API Key',
    needsBaseUrl: true,
  },
]

export function defaultAiSettings(
  defaultApiKeys?: Partial<Record<AiProviderId, string>>,
): AiSettings {
  const providers = {} as AiSettings['providers']
  for (const meta of AI_PROVIDERS) {
    providers[meta.id] = {
      apiKey: defaultApiKeys?.[meta.id] ?? '',
      model: meta.defaultModel,
      baseUrl: meta.needsBaseUrl ? '' : undefined,
      cliPath: meta.needsCliPath ? '' : undefined,
    }
  }
  return {
    provider: DEFAULT_AI_PROVIDER,
    providers,
    completion: normalizeCompletionSettings(undefined),
    inlineCompletion: normalizeInlineCompletionSettings(undefined),
    media: defaultAiMediaSettings(),
    search: defaultAiSearchSettings(),
  }
}

export function isProviderConfigured(settings: AiSettings, id: AiProviderId): boolean {
  const meta = AI_PROVIDERS.find((m) => m.id === id)
  const config = settings.providers?.[id]
  if (!meta || !config) return false
  if (meta.needsCliPath) return true

  if (!config.model?.trim()) return false
  if (id === 'deepseek' && config.deepseekAuth === 'account') return true
  if (meta.needsBaseUrl) return !!config.baseUrl?.trim()
  return !!config.apiKey?.trim()
}

export function activeProvider(settings: AiSettings): AiProviderId {
  const provider = settings.provider
  if (AI_PROVIDERS.some((m) => m.id === provider)) return provider
  const configured = AI_PROVIDERS.find(
    (m) => !m.needsCliPath && isProviderConfigured(settings, m.id),
  )
  return configured?.id ?? DEFAULT_AI_PROVIDER
}

const RETIRED_MODELS: Partial<Record<AiProviderId, Record<string, string>>> = {

  deepseek: {
    'deepseek-chat': 'deepseek-flash',
    'deepseek-reasoner': 'deepseek-flash',
    'deepseek-v4-flash': 'deepseek-flash',
    'deepseek-v4-flash-vision-exp': 'deepseek-flash',
    [DEEPSEEK_V41_FLASH]: 'deepseek-flash',
  },

  glm: { 'glm-5-turbo': 'glm-5.3-flash' },
}

const str = (v: unknown): string => (typeof v === 'string' ? v.trim() : '')

function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
}

function mergeProviderConfigs(
  defaults: AiSettings['providers'],
  stored: Record<string, unknown>,
): Record<string, unknown> {
  const merged: Record<string, unknown> = { ...defaults }
  for (const [id, config] of Object.entries(stored)) {
    if (id in defaults && isRecord(config)) merged[id] = config
  }
  return merged
}

function trimConfigs(providers: Record<string, unknown>): AiSettings['providers'] {
  const trimmed: Record<string, unknown> = {}
  for (const [id, config] of Object.entries(providers)) {
    if (!isRecord(config)) continue

    const profile = normalizeCustomProfile(config.profile)
    trimmed[id] = {
      ...config,
      apiKey: str(config.apiKey),
      model: str(config.model),
      ...(config.planningModel !== undefined ? { planningModel: str(config.planningModel).slice(0, 256) } : {}),
      ...(config.baseUrl !== undefined ? { baseUrl: str(config.baseUrl) } : {}),
      ...(config.cliPath !== undefined ? { cliPath: str(config.cliPath) } : {}),
      ...(profile ? { profile } : {}),
    }
  }
  return trimmed as AiSettings['providers']
}

function migrateRetiredModels(providers: AiSettings['providers']): AiSettings['providers'] {
  const migrated = { ...providers }
  for (const [id, replacements] of Object.entries(RETIRED_MODELS)) {
    const config = migrated[id as AiProviderId]
    const replacement = config?.model ? replacements[config.model] : undefined
    const planningReplacement = config?.planningModel ? replacements[config.planningModel] : undefined
    if (replacement || planningReplacement) migrated[id as AiProviderId] = { ...config, model: replacement ?? config.model,
      ...(planningReplacement ? { planningModel: planningReplacement } : {}) }
  }
  return migrated
}

export function aiSettingsForAgentTask(settings: AiSettings, purpose?: 'writing' | 'planning'): AiSettings {
  const current = settings.providers[settings.provider]
  const model = purpose === 'planning' ? current?.planningModel?.trim() : undefined
  if (!model) return settings
  return { ...settings, providers: { ...settings.providers, [settings.provider]: { ...current, model } } }
}

export function resolveAiSettings(stored: unknown, defaults: AiSettings): AiSettings {
  const settings = (isRecord(stored) ? stored : {}) as Partial<AiSettings> & LegacyAiSettings
  const storedProviders = isRecord(settings.providers) ? settings.providers : undefined
  if (!storedProviders) {
    if (settings.apiKey) {
      defaults.providers.custom = {
        apiKey: str(settings.apiKey),
        model: str(settings.model),
        baseUrl: str(settings.baseUrl) || 'https://api.openai.com/v1',
      }
    }
    return resolveCustomEndpoints(defaults)
  }
  const resolvedProviders = migrateRetiredModels(
    trimConfigs(mergeProviderConfigs(defaults.providers, storedProviders)),
  )
  const modelLimits = normalizeModelLimits(settings.modelLimits ?? defaults.modelLimits, AI_PROVIDERS.map((m) => m.id))
  const draft: AiSettings = {
    provider: (settings.provider ?? defaults.provider) as AiProviderId,
    customEndpoints: settings.customEndpoints,
    customEndpoint: settings.customEndpoint,
    providers: resolvedProviders,
    completion: normalizeCompletionSettings(settings.completion, resolvedProviders),
    inlineCompletion: normalizeInlineCompletionSettings(settings.inlineCompletion),
    ...(modelLimits ? { modelLimits } : {}),
    media: resolveAiMediaSettings(settings.media ?? defaults.media),
    search: resolveAiSearchSettings(settings.search ?? defaults.search),

    ...(settings.maxOutputTokens !== undefined || defaults.maxOutputTokens !== undefined
      ? {
          maxOutputTokens: clampMaxOutputTokens(
            settings.maxOutputTokens ?? defaults.maxOutputTokens,
          ),
        }
      : {}),
  }

  draft.provider = AI_PROVIDERS.some((m) => m.id === draft.provider)
    ? draft.provider
    : activeProvider(draft)
  const resolved = resolveCustomEndpoints(draft)

  if (
    resolved.search?.reuseAiModel &&
    isRecord(settings.search) &&
    !Object.hasOwn(settings.search, 'reuseModel')
  ) {
    resolved.search.reuseModel = resolved.providers[resolved.provider]?.model ?? ''
  }
  return resolved
}
