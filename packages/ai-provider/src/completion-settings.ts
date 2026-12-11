import { AI_PROVIDERS } from './providers'
import { thinkingShapeFor } from './thinking-effort'
import type { AiCompletionSettings, AiInlineCompletionSettings, AiProviderConfig, AiProviderId, AiSettings, CompletionServiceId } from './types'

export const COMPLETION_SERVICES = [
  { id: 'sapling', label: 'Sapling Autocomplete', model: '',
    endpoint: 'https://api.sapling.ai/api/v1/complete' },
  { id: 'deepseek-fim', label: 'DeepSeek FIM (Beta)', model: 'deepseek-flash',
    endpoint: 'https://api.deepseek.com/beta/completions' },
  { id: 'codestral', label: 'Mistral Codestral', model: 'codestral-latest',
    endpoint: 'https://api.mistral.ai/v1/fim/completions' },
] as const

export function completionService(id: unknown) {
  return COMPLETION_SERVICES.find(service => service.id === id)
}

const LEVELS = ['minimal', 'low', 'medium', 'high', 'xhigh', 'max'] as const

export function normalizeInlineCompletionSettings(value: unknown): AiInlineCompletionSettings {
  const raw = value && typeof value === 'object' && !Array.isArray(value)
    ? value as Record<string, unknown> : {}
  return { acceptKey: raw.acceptKey === 'Alt+Enter' ? 'Alt+Enter' : 'Tab',
    ...(typeof raw.promptPrediction === 'boolean' ? { promptPrediction: raw.promptPrediction } : {}) }
}

export function normalizeCompletionSettings(value: unknown, providers?: AiSettings['providers']): AiCompletionSettings {
  const raw = value && typeof value === 'object' && !Array.isArray(value)
    ? value as Record<string, unknown> : {}
  const service = completionService(raw.provider)
  const unsupported = raw.provider === 'codex' || (raw.provider === 'deepseek' && providers?.deepseek?.deepseekAuth === 'account')
  const provider = unsupported ? undefined : service?.id ?? AI_PROVIDERS.find(p => p.id === raw.provider)?.id
  const keys: Partial<Record<CompletionServiceId, string>> = {}
  if (raw.apiKeys && typeof raw.apiKeys === 'object') {
    for (const { id } of COMPLETION_SERVICES) {
      const key = (raw.apiKeys as Record<string, unknown>)[id]
      if (typeof key === 'string' && key.trim()) keys[id] = key.trim().slice(0, 8192)
    }
  }
  const model = !unsupported && service?.id !== 'sapling' && typeof raw.model === 'string' ? raw.model.slice(0, 256) : ''
  const thinking = provider && !service && typeof raw.thinking === 'string' && (LEVELS as readonly string[]).includes(raw.thinking)
    ? raw.thinking as AiCompletionSettings['thinking'] : 'auto'
  return {
    enabled: raw.enabled !== false,
    ...(provider ? { provider } : {}),
    ...(Object.keys(keys).length ? { apiKeys: keys } : {}),
    ...(typeof raw.customEndpointId === 'string' && raw.customEndpointId
      ? { customEndpointId: raw.customEndpointId.slice(0, 64) } : {}),
    model,
    thinking,
  }
}

export type CompletionTarget = { config: AiProviderConfig } & (
  { provider: AiProviderId; service?: undefined } |
  { provider: CompletionServiceId; service: (typeof COMPLETION_SERVICES)[number] }
)

/** Resolve the explicitly selected connection without touching the active chat selection. */
export function resolveCompletionTarget(settings: AiSettings): CompletionTarget | null {
  const selection = normalizeCompletionSettings(settings.completion, settings.providers)
  const service = completionService(selection.provider)
  if (!selection.provider || (!selection.model.trim() && service?.id !== 'sapling')) return null
  if (service) return {
    provider: service.id, service, config: { apiKey: selection.apiKeys?.[service.id] ?? '', model: selection.model.trim() },
  }
  if (selection.provider === 'custom') {
    const endpoint = settings.customEndpoints?.find(item => item.id === selection.customEndpointId)
    if (!endpoint) return null
    const { id: _id, name: _name, models: _models, model: _model, thinking: _thinking,
      apiKey, baseUrl, ...profile } = endpoint
    return { provider: 'custom', config: { apiKey, baseUrl, model: selection.model.trim(), profile } }
  }
  const provider = AI_PROVIDERS.find(p => p.id !== 'codex' && p.id === selection.provider)?.id
  if (!provider || !settings.providers[provider]) return null
  const config = { ...settings.providers[provider], model: selection.model.trim() }
  delete config.thinking
  return { provider, config }
}

export interface CompletionCapability {
  kind: 'level' | 'toggle' | 'unavailable' | 'unknown'
  levels: readonly AiCompletionSettings['thinking'][]
  effective?: AiCompletionSettings['thinking']
  valid: boolean
  protocol: 'openai-compatible' | 'openai-responses' | 'gemini' |
    'toggle-structured' | 'toggle-qwen' | 'provider-default'
}

function official(baseUrl: string | undefined, hostname: string, paths = ['/', '/v1']): boolean {
  if (!baseUrl?.trim()) return true
  try {
    const url = new URL(baseUrl)
    return url.protocol === 'https:' && url.hostname === hostname && !url.port &&
      !url.username && !url.password && !url.search &&
      paths.includes(url.pathname.replace(/\/+$/, '') || '/')
  }
  catch { return false }
}

/** Conservative facts, scoped to the provider, model, and actual endpoint. */
export function completionCapability(
  target: CompletionTarget,
  selection: AiCompletionSettings,
): CompletionCapability {
  const model = target.config.model.toLowerCase()
  let levels: readonly AiCompletionSettings['thinking'][] = []
  let protocol: CompletionCapability['protocol'] = 'provider-default'
  if (target.service) return { kind: 'unavailable', levels, valid: selection.thinking === 'auto', protocol }
  if (target.provider === 'deepseek' && target.config.deepseekAuth !== 'account' &&
      official(target.config.baseUrl, 'api.deepseek.com') &&
      ['deepseek-flash', 'deepseek-v4-pro', 'deep-seek-v4.1-flash'].includes(model)) {
    levels = ['low', 'high', 'max']
    protocol = 'openai-compatible'
  } else if (target.provider === 'openai' && official(target.config.baseUrl, 'api.openai.com') &&
      model === 'gpt-5.3-codex') {
    levels = ['low', 'medium', 'high', 'xhigh']
    protocol = 'openai-responses'
  } else if (target.provider === 'gemini' &&
      official(target.config.baseUrl, 'generativelanguage.googleapis.com', ['/v1beta'])) {
    // Google documents these levels per model; in particular some Flash models
    // support the enabled minimal level, which the general chat heuristic lacks.
    const googleLevels: Record<string, readonly AiCompletionSettings['thinking'][]> = {
      'gemini-4-argon': ['low', 'medium', 'high'],
      'gemini-3.8-flash': ['low', 'medium', 'high'],
      'gemini-3.6-flash': ['minimal', 'low', 'medium', 'high'],
      'gemini-3.5-flash-lite': ['minimal', 'low', 'medium', 'high'],
      'gemini-3.1-pro-preview': ['low', 'medium', 'high'],
      'gemini-3.1-flash-lite': ['minimal', 'low', 'medium', 'high'],
      'gemini-3-flash-preview': ['minimal', 'low', 'medium', 'high'],
      'gemini-3-pro-preview': ['low', 'high'],
    }
    levels = googleLevels[model] ?? []
    if (levels.length) protocol = 'gemini'
  } else {
    const routes: Partial<Record<AiProviderId, { hostname: string; paths: string[]; kind: 'level' | 'toggle' | 'budget' }>> = {
      openai: { hostname: 'api.openai.com', paths: ['/', '/v1'], kind: 'level' },
      anthropic: { hostname: 'api.anthropic.com', paths: ['/'], kind: 'level' },
      minimax: { hostname: 'api.minimax.io', paths: ['/v1'], kind: 'level' },
      xai: { hostname: 'api.x.ai', paths: ['/v1'], kind: 'level' },
      mimo: { hostname: 'api.xiaomimimo.com', paths: ['/v1'], kind: 'toggle' },
      ling: { hostname: 'api.ant-ling.com', paths: ['/v1'], kind: 'toggle' },
      spark: { hostname: 'maas-api.cn-huabei-1.xf-yun.com', paths: ['/v2'], kind: 'toggle' },
      qwen: { hostname: 'dashscope.aliyuncs.com', paths: ['/compatible-mode/v1'], kind: 'budget' },
    }
    const route = routes[target.provider]
    const catalog = AI_PROVIDERS.find(item => item.id === target.provider)
    const declared = catalog?.models.some(item => item.toLowerCase() === model)
    if (route && declared && official(target.config.baseUrl, route.hostname, route.paths)) {
      const endpointProtocol = target.provider === 'anthropic' ? 'anthropic' :
        target.provider === 'openai' && /^gpt-(5\.[4-9]|6(\.\d+)?)(-|$)/i.test(model)
          ? 'openai-responses' : 'openai-compatible'
      const shape = thinkingShapeFor(model, endpointProtocol)
      if (route.kind === 'level' && shape.levels.length &&
          ((target.provider === 'anthropic' && endpointProtocol === 'anthropic' && shape.kind === 'anthropic-adaptive') ||
           (target.provider !== 'anthropic' && shape.kind === 'openai-effort'))) {
        levels = shape.levels.filter(level => level !== 'none') as AiCompletionSettings['thinking'][]
      } else if (route.kind === 'toggle' && endpointProtocol === 'openai-compatible' && shape.kind === 'toggle') {
        return { kind: 'toggle', levels: [], valid: selection.thinking === 'auto', protocol: 'toggle-structured' }
      } else if (route.kind === 'budget' && endpointProtocol === 'openai-compatible' && shape.kind === 'qwen-budget') {
        return { kind: 'toggle', levels: [], valid: selection.thinking === 'auto', protocol: 'toggle-qwen' }
      }
    }
    // These exact OpenAI model IDs have no configurable reasoning mode.
    if (target.provider === 'openai' && official(target.config.baseUrl, 'api.openai.com') &&
        ['gpt-4o', 'gpt-4o-mini'].includes(model))
      return { kind: 'unavailable', levels: [], valid: selection.thinking === 'auto', protocol }
  }
  if (!levels.length) return { kind: 'unknown', levels, valid: selection.thinking === 'auto', protocol }
  const effective = selection.thinking === 'auto' ? levels[0]! : selection.thinking
  return { kind: 'level', levels, effective, valid: !!effective && levels.includes(effective), protocol }
}
