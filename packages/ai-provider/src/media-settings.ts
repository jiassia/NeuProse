import type {
  AiMediaProviderConfig,
  AiMediaProviderId,
  AiMediaProviderMeta,
  AiMediaSettings,
  AiSettings,
} from './types'

export const OPENAI_IMAGES_BASE_URL = 'https://api.openai.com/v1'
export const GEMINI_MEDIA_BASE_URL = 'https://generativelanguage.googleapis.com/v1beta'
export const ARK_BASE_URL = 'https://ark.cn-beijing.volces.com/api/v3'
export const ZHIPU_BASE_URL = 'https://open.bigmodel.cn/api/paas/v4'
export const XAI_BASE_URL = 'https://api.x.ai/v1'

export const DASHSCOPE_BASE_URL = 'https://dashscope.aliyuncs.com'
export const MINIMAX_BASE_URL = 'https://api.minimax.io/v1'
export const STABILITY_BASE_URL = 'https://api.stability.ai'
export const BFL_BASE_URL = 'https://api.bfl.ai'

export const DEEPSEEK_MEDIA_BASE_URL = 'https://api.deepseek.com/v1'

export const AI_MEDIA_PROVIDERS: AiMediaProviderMeta[] = [
  {
    id: 'openai',
    label: 'OpenAI',
    description: 'GPT Image for generation and editing; GPT chat models for image analysis',
    keyPlaceholder: 'sk-...',
    defaultBaseUrl: OPENAI_IMAGES_BASE_URL,
    imageProtocol: 'openai-images',

    imageModels: [
      'gpt-image-2.5-sunburst',
      'gpt-image-2.5-flare',
      'gpt-image-2',
      'gpt-image-1.5',
      'gpt-image-1',
      'gpt-image-1-mini',
    ],
    defaultImageModel: 'gpt-image-2',
    analysisProtocol: 'openai-chat',
    analysisModels: [
      'gpt-6.1-terra',
      'gpt-6-sol',
      'gpt-6-luna',
      'gpt-5.6-sol',
      'gpt-5.6-terra',
      'gpt-5.6-luna',
      'gpt-5.5',
      'gpt-5.4-mini',
    ],
    defaultAnalysisModel: 'gpt-5.6-luna',
  },
  {
    id: 'gemini',
    label: 'Gemini',
    description: 'Gemini native image output (the Nano Banana family); Gemini reads images',
    keyPlaceholder: 'AIza...',
    defaultBaseUrl: GEMINI_MEDIA_BASE_URL,
    imageProtocol: 'gemini',

    imageModels: [
      'gemini-nano-banana-2.1',
      'gemini-3.1-flash-image',
      'gemini-3-pro-image',
      'gemini-3.1-flash-lite-image',
      'gemini-2.5-flash-image',
    ],
    defaultImageModel: 'gemini-nano-banana-2.1',
    analysisProtocol: 'gemini',
    analysisModels: [
      'gemini-4-argon',
      'gemini-3.8-flash',
      'gemini-3.7-flash',
      'gemini-3.1-pro-preview',
      'gemini-3.6-flash',
    ],
    defaultAnalysisModel: 'gemini-3.8-flash',
  },
  {
    id: 'doubao',
    label: 'Doubao (Volcengine Ark)',
    description: 'Seedream image generation and editing; Doubao Seed reads images',
    keyPlaceholder: 'xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx',
    defaultBaseUrl: ARK_BASE_URL,
    imageProtocol: 'openai-images',

    imageModels: [
      'doubao-seedream-5-0-pro-260628',
      'doubao-seedream-5-0-flash-260915',
      'doubao-seedream-5-0-260128',
    ],
    defaultImageModel: 'doubao-seedream-5-0-pro-260628',
    analysisProtocol: 'openai-chat',
    analysisModels: [
      'doubao-seed-2-1-pro-260915',
      'doubao-seed-2-1-pro-260628',
      'doubao-seed-2-1-turbo-260628',
    ],
    defaultAnalysisModel: 'doubao-seed-2-1-pro-260915',
  },
  {
    id: 'glm',
    label: 'GLM (Zhipu)',
    description: 'CogView image generation; GLM-V reads images',
    keyPlaceholder: 'xxxxxxxx.xxxxxxxx',
    defaultBaseUrl: ZHIPU_BASE_URL,
    imageProtocol: 'openai-images',

    imageModels: ['glm-image', 'cogview-4-250304', 'cogview-3-flash'],
    defaultImageModel: 'glm-image',
    analysisProtocol: 'openai-chat',
    analysisModels: ['glm-4.6v', 'glm-4.6v-flash'],
    defaultAnalysisModel: 'glm-4.6v',
  },
  {
    id: 'xai',
    label: 'Grok (xAI)',
    description: 'Grok Imagine image generation; Grok reads images',
    keyPlaceholder: 'xai-...',
    defaultBaseUrl: XAI_BASE_URL,
    imageProtocol: 'openai-images',
    imageModels: ['grok-imagine-image-2.0', 'grok-2-image-1212'],
    defaultImageModel: 'grok-imagine-image-2.0',
    analysisProtocol: 'openai-chat',
    analysisModels: ['grok-4.6', 'grok-4.5'],
    defaultAnalysisModel: 'grok-4.6',
  },
  {
    id: 'qwen',
    label: 'Qwen (Alibaba Cloud)',
    description: 'Qwen-Image generation; Qwen-VL reads images (DashScope)',
    keyPlaceholder: 'sk-...',
    defaultBaseUrl: DASHSCOPE_BASE_URL,
    imageProtocol: 'dashscope',

    imageModels: [
      'qwen-image-3.0-pro',
      'qwen-image-3.0',
      'qwen-image-2.0-pro',
      'qwen-image-2.0',
      'qwen-image-plus',
      'qwen-image',
    ],
    defaultImageModel: 'qwen-image-3.0-pro',
    analysisProtocol: 'openai-chat',
    analysisModels: ['qwen3-vl-plus', 'qwen3-vl-flash', 'qwen3.8-max', 'qwen3.7-plus'],
    defaultAnalysisModel: 'qwen3-vl-plus',
  },
  {
    id: 'minimax',
    label: 'MiniMax',
    description: 'Image generation; MiniMax-M3 reads images (use api.minimaxi.com/v1 for CN)',
    keyPlaceholder: 'eyJ...',
    defaultBaseUrl: MINIMAX_BASE_URL,
    imageProtocol: 'minimax',
    imageModels: ['image-01'],
    defaultImageModel: 'image-01',
    analysisProtocol: 'openai-chat',
    analysisModels: ['MiniMax-M3'],
    defaultAnalysisModel: 'MiniMax-M3',
  },
  {
    id: 'stability',
    label: 'Stability AI',
    description: 'Stable Image Ultra/Core and Stable Diffusion 3.5 through the Stability REST API',
    keyPlaceholder: 'sk-...',
    defaultBaseUrl: STABILITY_BASE_URL,
    imageProtocol: 'stability',

    imageModels: ['stable-image-ultra', 'stable-image-core', 'sd3.5-large', 'sd3.5-medium'],
    defaultImageModel: 'stable-image-ultra',
    analysisModels: [],
    defaultAnalysisModel: '',
  },
  {
    id: 'bfl',
    label: 'FLUX (Black Forest Labs)',
    description: 'FLUX image generation through the Black Forest Labs API',
    keyPlaceholder: 'API key',
    defaultBaseUrl: BFL_BASE_URL,
    imageProtocol: 'bfl',

    imageModels: ['flux-2-pro', 'flux-3-image', 'flux-pro-1.1'],
    defaultImageModel: 'flux-2-pro',
    analysisModels: [],
    defaultAnalysisModel: '',
  },
  {
    id: 'microsoft',
    label: 'Microsoft (MAI-Image)',
    description:
      'MAI-Image generation and editing through Microsoft Foundry; base URL is your resource endpoint (https://<resource>.services.ai.azure.com)',
    keyPlaceholder: 'API key',
    needsBaseUrl: true,
    defaultBaseUrl: '',
    imageProtocol: 'mai',

    imageModels: [
      'MAI-Image-2.6',
      'MAI-Image-2.6-Flash',
      'MAI-Image-2.5-Pro',
      'MAI-Image-2.5-Flash',
      'MAI-Image-2.5',
    ],
    defaultImageModel: 'MAI-Image-2.6',
    analysisModels: [],
    defaultAnalysisModel: '',
  },
  {
    id: 'deepseek',
    label: 'DeepSeek',

    description: 'DeepSeek V4.1 Flash reads images (native multimodal); no image generation',
    keyPlaceholder: 'sk-...',
    defaultBaseUrl: DEEPSEEK_MEDIA_BASE_URL,
    imageModels: [],
    defaultImageModel: '',
    analysisProtocol: 'openai-chat',
    analysisModels: ['deepseek-flash'],
    defaultAnalysisModel: 'deepseek-flash',
  },
  {
    id: 'codex',
    label: 'Codex CLI',
    description: 'Use the existing Codex CLI sign-in for image generation or analysis',
    keyPlaceholder: '',
    defaultBaseUrl: '',
    imageProtocol: 'codex-app-server',
    imageModels: [],
    defaultImageModel: '',
    analysisProtocol: 'codex-app-server',
    analysisModels: [],
    defaultAnalysisModel: '',
  },
  {
    id: 'custom',
    label: 'Custom',
    description: 'Any OpenAI-compatible endpoint: /images/generations and /chat/completions',
    keyPlaceholder: 'API Key',
    needsBaseUrl: true,
    defaultBaseUrl: '',
    imageProtocol: 'openai-images',
    imageModels: [],
    defaultImageModel: '',
    analysisProtocol: 'openai-chat',
    analysisModels: [],
    defaultAnalysisModel: '',
  },
]

export type MediaCapability = 'image' | 'analysis'

export function getMediaProviderMeta(id: AiMediaProviderId): AiMediaProviderMeta | undefined {
  return AI_MEDIA_PROVIDERS.find((m) => m.id === id)
}

export function providerHasCapability(
  meta: AiMediaProviderMeta,
  capability: MediaCapability,
): boolean {
  if (capability === 'image') return !!meta.imageProtocol
  return !!meta.analysisProtocol
}

export function defaultAiMediaSettings(): AiMediaSettings {
  const providers = {} as AiMediaSettings['providers']
  for (const meta of AI_MEDIA_PROVIDERS) {
    providers[meta.id] = {
      apiKey: '',
      imageModel: meta.defaultImageModel,
      analysisModel: meta.defaultAnalysisModel,
      baseUrl: meta.needsBaseUrl ? '' : undefined,
    }
  }
  return {
    imageProvider: 'openai',
    analysisProvider: 'openai',
    reuseAiModelForImage: false,
    reuseAiModelForAnalysis: false,
    providers,
  }
}

function validMediaProvider(id: unknown, fallback: AiMediaProviderId): AiMediaProviderId {
  return typeof id === 'string' && AI_MEDIA_PROVIDERS.some((m) => m.id === id)
    ? (id as AiMediaProviderId)
    : fallback
}

export function resolveAiMediaSettings(
  stored: Partial<AiMediaSettings> | undefined,
): AiMediaSettings {
  const defaults = defaultAiMediaSettings()
  if (!stored) return defaults
  const providers = { ...defaults.providers }
  for (const [id, config] of Object.entries(stored.providers ?? {})) {
    if (!(id in defaults.providers) || !config || typeof config !== 'object') continue
    const str = (v: unknown, fallback: string): string =>
      typeof v === 'string' ? v.trim() : fallback
    const base = providers[id as AiMediaProviderId]
    providers[id as AiMediaProviderId] = {
      apiKey: str(config.apiKey, base?.apiKey ?? ''),
      imageModel: str(config.imageModel, base?.imageModel ?? ''),
      analysisModel: str(config.analysisModel, base?.analysisModel ?? ''),
      ...(typeof config.analysisThinking === 'string'
        ? { analysisThinking: config.analysisThinking.trim() }
        : {}),
      ...(config.baseUrl !== undefined
        ? { baseUrl: str(config.baseUrl, base?.baseUrl ?? '') }
        : base?.baseUrl !== undefined
          ? { baseUrl: base.baseUrl }
          : {}),
    }
  }
  const legacy =
    stored.provider !== undefined && AI_MEDIA_PROVIDERS.some((m) => m.id === stored.provider)
      ? stored.provider
      : undefined
  const analysisProvider = validMediaProvider(
    stored.analysisProvider ?? legacy,
    defaults.analysisProvider,
  )
  const paddleOcrToken =
    typeof stored.paddleOcrToken === 'string' && stored.paddleOcrToken.trim()
      ? stored.paddleOcrToken.trim()
      : undefined
  return {
    imageProvider: validMediaProvider(stored.imageProvider ?? legacy, defaults.imageProvider),
    analysisProvider,
    reuseAiModelForImage: stored.reuseAiModelForImage === true,
    reuseAiModelForAnalysis: stored.reuseAiModelForAnalysis === true,
    ...(paddleOcrToken ? { paddleOcrToken } : {}),
    providers,
  }
}
