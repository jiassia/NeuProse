import { AI_PROVIDERS } from './providers'
import { thinkingShapeFor } from './thinking-effort'
import type { AiCompletionSettings, AiInlineCompletionSettings, AiProviderConfig, AiProviderId, AiSettings } from './types'

const LEVELS = ['minimal', 'low', 'medium', 'high', 'xhigh', 'max'] as const

export function normalizeInlineCompletionSettings(value: unknown): AiInlineCompletionSettings {
  const raw = value && typeof value === 'object' && !Array.isArray(value)
    ? value as Record<string, unknown> : {}
  return { acceptKey: raw.acceptKey === 'Alt+Enter' ? 'Alt+Enter' : 'Tab' }
}

export function normalizeCompletionSettings(value: unknown): AiCompletionSettings {
  const raw = value && typeof value === 'object' && !Array.isArray(value)
    ? value as Record<string, unknown> : {}
  const provider = typeof raw.provider === 'string' && AI_PROVIDERS.some(p => p.id === raw.provider)
    ? raw.provider as AiProviderId : undefined
  const model = typeof raw.model === 'string' ? raw.model.slice(0, 256) : ''
  const thinking = typeof raw.thinking === 'string' && (LEVELS as readonly string[]).includes(raw.thinking)
    ? raw.thinking as AiCompletionSettings['thinking'] : 'auto'
  return {
    enabled: raw.enabled !== false,
    ...(provider ? { provider } : {}),
    ...(typeof raw.customEndpointId === 'string' && raw.customEndpointId
      ? { customEndpointId: raw.customEndpointId.slice(0, 64) } : {}),
    model,
    thinking,
  }
}

export interface CompletionTarget {
  provider: AiProviderId
  config: AiProviderConfig
}

/** Resolve the explicitly selected connection without touching the active chat selection. */
export function resolveCompletionTarget(settings: AiSettings): CompletionTarget | null {
  const selection = normalizeCompletionSettings(settings.completion)
  if (!selection.provider || !selection.model.trim()) return null
  let config: AiProviderConfig | undefined
  if (selection.provider === 'custom') {
    const endpoint = settings.customEndpoints?.find(item => item.id === selection.customEndpointId)
    if (!endpoint) return null
    const { id: _id, name: _name, models: _models, model: _model, thinking: _thinking,
      apiKey, baseUrl, ...profile } = endpoint
    config = { apiKey, baseUrl, model: selection.model.trim(), profile }
  } else {
    const saved = settings.providers[selection.provider]
    if (!saved) return null
    config = { ...saved, model: selection.model.trim() }
  }
  // Chat thinking must never leak into completion settings.
  delete config.thinking
  return { provider: selection.provider, config }
}

export interface CompletionCapability {
  kind: 'level' | 'toggle' | 'unavailable' | 'unknown'
  levels: readonly AiCompletionSettings['thinking'][]
  effective?: AiCompletionSettings['thinking']
  valid: boolean
  protocol: 'openai-compatible' | 'openai-responses' | 'codex-app-server' | 'gemini' |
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
  if (target.provider === 'deepseek' && target.config.deepseekAuth !== 'account' &&
      official(target.config.baseUrl, 'api.deepseek.com') &&
      ['deepseek-flash', 'deepseek-v4-pro', 'deep-seek-v4.1-flash'].includes(model)) {
    levels = ['low', 'high', 'max']
    protocol = 'openai-compatible'
  } else if (target.provider === 'openai' && official(target.config.baseUrl, 'api.openai.com') &&
      model === 'gpt-5.3-codex') {
    levels = ['low', 'medium', 'high', 'xhigh']
    protocol = 'openai-responses'
  } else if (target.provider === 'codex' && model === 'gpt-5.3-codex') {
    levels = ['low', 'medium', 'high', 'xhigh']
    protocol = 'codex-app-server'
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
  const effective = selection.thinking === 'auto' ? levels[0] : selection.thinking
  return { kind: 'level', levels, effective, valid: !!effective && levels.includes(effective), protocol }
}
