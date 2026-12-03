import { ANTHROPIC_BASE_URL } from './protocols/anthropic'
import { GEMINI_BASE_URL } from './protocols/gemini'
import { AI_PROVIDERS, DEEPSEEK_V41_FLASH } from './providers'
import {
  customProtocolBaseUrl,
  normalizeCustomProfile,
  resolveCustomProfile,
} from './custom-profile'
import { appendPath, normalizeBaseUrl, stripTrailingV1 } from './url-compose'
import { modelHasFixedSampling, modelLacksVision } from './model-heuristics'
import type { AiProviderConfig, AiProviderId, AiProviderMeta } from './types'

export { normalizeBaseUrl } from './url-compose'
export { modelEchoesReasoning, modelHasFixedSampling, modelLacksVision } from './model-heuristics'

export type AiProtocol =
  'anthropic' | 'gemini' | 'openai-compatible' | 'openai-responses' | 'codex-app-server'

export interface ProviderCapabilities {

  auth: 'api-key' | 'codex-chatgpt'

  vision: boolean
}

export interface ResolvedEndpoint {
  protocol: AiProtocol
  baseUrl: string

  omitTemperature?: boolean

  useMaxCompletionTokens?: boolean

  bodyExtras?: Record<string, unknown>

  model?: string

  echoReasoning?: boolean

  headers?: Record<string, string>

  idleTimeoutMs?: number

  maxTokens?: number

  vision?: boolean
}

export interface ProviderAdapter {
  meta: AiProviderMeta
  capabilities: ProviderCapabilities

  resolveEndpoint(config: AiProviderConfig): ResolvedEndpoint
}

const OPENAI_BASE_URL = 'https://api.openai.com/v1'

function metaOf(id: AiProviderId): AiProviderMeta {
  return AI_PROVIDERS.find((m) => m.id === id)!
}

const DEEPSEEK_WIRE_IDS: Record<string, string> = { [DEEPSEEK_V41_FLASH]: 'deepseek-flash' }

const OPENCODE_GATEWAY_ROOTS = {
  zen: 'https://opencode.ai/zen',
  go: 'https://opencode.ai/zen/go',
} as const

function opencodeEndpoint(
  root: string,
  routes: { anthropic: RegExp; gemini?: RegExp },
): (config: AiProviderConfig) => ResolvedEndpoint {
  return (config) => {

    const base = stripTrailingV1(normalizeBaseUrl(config.baseUrl, root))
    const model = config.model ?? ''

    const omit = model !== '' && (modelHasFixedSampling(model) || /(^|\/)kimi-/i.test(model))
    const sampling = omit ? { omitTemperature: true as const } : {}
    if (routes.anthropic.test(model)) return { protocol: 'anthropic', baseUrl: base, ...sampling }
    if (routes.gemini?.test(model)) {
      return { protocol: 'gemini', baseUrl: appendPath(base, '/v1'), ...sampling }
    }
    return { protocol: 'openai-compatible', baseUrl: appendPath(base, '/v1'), ...sampling }
  }
}

export function modelUsesResponsesApi(model: string): boolean {
  return /^gpt-(5\.[4-9]|6(\.\d+)?)(-|$)/i.test(model)
}

function fixedEndpoint(
  protocol: AiProtocol,
  baseUrl: string,
  extras?: {
    omitTemperature?: boolean
    useMaxCompletionTokens?: boolean
    bodyExtras?: Record<string, unknown>
  },
) {
  return (config: AiProviderConfig): ResolvedEndpoint => {
    const omit = extras?.omitTemperature || modelHasFixedSampling(config.model)
    return {
      protocol,
      baseUrl: config.baseUrl ? normalizeBaseUrl(config.baseUrl, baseUrl) : baseUrl,
      ...(omit ? { omitTemperature: true } : {}),
      ...(extras?.useMaxCompletionTokens ? { useMaxCompletionTokens: true } : {}),
      ...(extras?.bodyExtras ? { bodyExtras: extras.bodyExtras } : {}),
    }
  }
}

export const AI_PROVIDER_ADAPTERS: Record<AiProviderId, ProviderAdapter> = {
  codex: {
    meta: metaOf('codex'),
    capabilities: { auth: 'codex-chatgpt', vision: true },
    resolveEndpoint() {
      return { protocol: 'codex-app-server', baseUrl: '' }
    },
  },
  anthropic: {
    meta: metaOf('anthropic'),
    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint: fixedEndpoint('anthropic', ANTHROPIC_BASE_URL),
  },
  gemini: {
    meta: metaOf('gemini'),
    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint: fixedEndpoint('gemini', GEMINI_BASE_URL),
  },
  deepseek: {
    meta: metaOf('deepseek'),
    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint(config) {
      const wire = DEEPSEEK_WIRE_IDS[config.model]

      return {
        ...fixedEndpoint('openai-compatible', 'https://api.deepseek.com/v1')(config),
        ...(wire ? { model: wire } : {}),
      }
    },
  },
  openai: {
    meta: metaOf('openai'),
    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint(config) {
      const baseUrl = config.baseUrl
        ? normalizeBaseUrl(config.baseUrl, OPENAI_BASE_URL)
        : OPENAI_BASE_URL
      if (modelUsesResponsesApi(config.model)) return { protocol: 'openai-responses', baseUrl }

      return fixedEndpoint('openai-compatible', OPENAI_BASE_URL, { useMaxCompletionTokens: true })(
        config,
      )
    },
  },
  kimi: {
    meta: metaOf('kimi'),
    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.moonshot.ai/v1', {
      omitTemperature: true,
    }),
  },
  glm: {
    meta: metaOf('glm'),
    capabilities: { auth: 'api-key', vision: false },
    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://open.bigmodel.cn/api/paas/v4'),
  },
  qwen: {
    meta: metaOf('qwen'),
    capabilities: { auth: 'api-key', vision: false },
    resolveEndpoint: fixedEndpoint(
      'openai-compatible',
      'https://dashscope.aliyuncs.com/compatible-mode/v1',
    ),
  },
  doubao: {
    meta: metaOf('doubao'),
    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://ark.cn-beijing.volces.com/api/v3'),
  },
  mimo: {
    meta: metaOf('mimo'),

    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.xiaomimimo.com/v1'),
  },
  hunyuan: {
    meta: metaOf('hunyuan'),

    capabilities: { auth: 'api-key', vision: false },

    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://tokenhub.tencentcloudmaas.com/v1'),
  },
  ling: {
    meta: metaOf('ling'),
    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.ant-ling.com/v1'),
  },
  spark: {
    meta: metaOf('spark'),
    capabilities: { auth: 'api-key', vision: false },

    resolveEndpoint: fixedEndpoint(
      'openai-compatible',
      'https://maas-api.cn-huabei-1.xf-yun.com/v2',
    ),
  },
  longcat: {
    meta: metaOf('longcat'),
    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.longcat.chat/openai/v1'),
  },
  minimax: {
    meta: metaOf('minimax'),
    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.minimax.io/v1'),
  },
  xai: {
    meta: metaOf('xai'),
    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.x.ai/v1'),
  },
  mistral: {
    meta: metaOf('mistral'),
    capabilities: { auth: 'api-key', vision: false },
    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.mistral.ai/v1'),
  },
  openrouter: {
    meta: metaOf('openrouter'),
    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://openrouter.ai/api/v1'),
  },
  requesty: {
    meta: metaOf('requesty'),
    capabilities: { auth: 'api-key', vision: true },

    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://router.requesty.ai/v1'),
  },
  opper: {
    meta: metaOf('opper'),
    capabilities: { auth: 'api-key', vision: true },

    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.opper.ai/v3/compat'),
  },
  cheaperinference: {
    meta: metaOf('cheaperinference'),
    capabilities: { auth: 'api-key', vision: true },

    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.cheaperinference.com/v1'),
  },
  atlascloud: {
    meta: metaOf('atlascloud'),
    capabilities: { auth: 'api-key', vision: true },

    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.atlascloud.ai/v1'),
  },
  runcrate: {
    meta: metaOf('runcrate'),
    capabilities: { auth: 'api-key', vision: true },

    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.runcrate.ai/v1'),
  },
  cloudgpu: {
    meta: metaOf('cloudgpu'),
    capabilities: { auth: 'api-key', vision: true },

    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://cloudgpu.app/v1'),
  },
  siliconflow: {
    meta: metaOf('siliconflow'),
    capabilities: { auth: 'api-key', vision: true },

    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.siliconflow.cn/v1'),
  },
  ppio: {
    meta: metaOf('ppio'),
    capabilities: { auth: 'api-key', vision: true },

    resolveEndpoint: fixedEndpoint('openai-compatible', 'https://api.ppio.com/openai/v1'),
  },
  'opencode-zen': {
    meta: metaOf('opencode-zen'),
    capabilities: { auth: 'api-key', vision: true },

    resolveEndpoint: opencodeEndpoint(OPENCODE_GATEWAY_ROOTS.zen, {
      anthropic: /^(claude-|qwen)/,
      gemini: /^gemini-/,
    }),
  },
  'opencode-go': {
    meta: metaOf('opencode-go'),
    capabilities: { auth: 'api-key', vision: true },

    resolveEndpoint: opencodeEndpoint(OPENCODE_GATEWAY_ROOTS.go, {
      anthropic: /^(minimax-|qwen3\.8-flash$)/,
    }),
  },
  commandcode: {
    meta: metaOf('commandcode'),
    capabilities: { auth: 'api-key', vision: true },

    resolveEndpoint: opencodeEndpoint('https://api.commandcode.ai/provider', {
      anthropic: /^claude-/,
    }),
  },
  custom: {
    meta: metaOf('custom'),
    capabilities: { auth: 'api-key', vision: true },
    resolveEndpoint(config) {
      if (!config.baseUrl) throw new Error('A custom provider requires a Base URL')
      const profile = normalizeCustomProfile(config.profile)

      const resolved = resolveCustomProfile(profile, config.model ?? '')
      return {
        protocol: resolved.protocol,
        baseUrl: customProtocolBaseUrl(resolved.protocol, config.baseUrl),
        ...(resolved.omitTemperature ? { omitTemperature: true } : {}),
        ...(resolved.useMaxCompletionTokens ? { useMaxCompletionTokens: true } : {}),
        ...(resolved.echoReasoning !== undefined ? { echoReasoning: resolved.echoReasoning } : {}),
        ...(resolved.bodyExtras ? { bodyExtras: resolved.bodyExtras } : {}),
        ...(resolved.wireModel ? { model: resolved.wireModel } : {}),
        ...(resolved.headers ? { headers: resolved.headers } : {}),
        ...(resolved.idleTimeoutMs !== undefined ? { idleTimeoutMs: resolved.idleTimeoutMs } : {}),
        ...(resolved.maxTokens !== undefined ? { maxTokens: resolved.maxTokens } : {}),
        ...(resolved.vision !== undefined ? { vision: resolved.vision } : {}),
      }
    },
  },
}

export function getProviderAdapter(provider: AiProviderId): ProviderAdapter {
  const adapter = AI_PROVIDER_ADAPTERS[provider]
  if (!adapter) throw new Error(`Unknown provider: ${provider}`)
  return adapter
}

export function endpointSupportsVision(settings: {
  provider: AiProviderId
  providers?: Partial<Record<AiProviderId, AiProviderConfig>> | undefined
}): boolean {
  try {
    const adapter = getProviderAdapter(settings.provider)
    if (!adapter.capabilities.vision) return false
    const config = settings.providers?.[settings.provider]
    if (!config) return false
    return adapter.resolveEndpoint(config).vision ?? !modelLacksVision(config.model)
  } catch {
    return false
  }
}
