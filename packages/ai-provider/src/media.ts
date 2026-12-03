export * from './media-settings'

import { resolveProfileCredential } from './credential-env'
import { getProviderAdapter, modelUsesResponsesApi } from './registry'
import { getMediaProviderMeta, providerHasCapability, type MediaCapability } from './media-settings'
import type {
  AiMediaProviderConfig,
  AiMediaProviderId,
  AiMediaProviderMeta,
  AiSettings,
} from './types'

type MediaSettingsSource = Pick<AiSettings, 'media'> &
  Partial<Pick<AiSettings, 'provider' | 'providers'>>

export function mediaConfigUsable(
  meta: AiMediaProviderMeta,
  config: AiMediaProviderConfig | undefined,
): boolean {
  if (!config) return false
  if (meta.id === 'codex') return !!(config.analysisModel.trim() || config.imageModel.trim())
  return meta.needsBaseUrl ? !!config.baseUrl?.trim() : !!config.apiKey?.trim()
}

function withImageModelProtocol(
  provider: AiMediaProviderId,
  config: AiMediaProviderConfig,
  capability: MediaCapability,
): AiMediaProviderConfig {
  if (
    capability === 'image' &&
    (provider === 'openai' || provider === 'custom') &&
    modelUsesResponsesApi(config.imageModel?.trim() ?? '')
  ) {
    return { ...config, reuseImageResponses: true }
  }
  return config
}

function reusedMediaConfig(
  settings: MediaSettingsSource,
  capability: MediaCapability,
): { provider: AiMediaProviderId; config: AiMediaProviderConfig } | null {
  const media = settings.media
  if (!media) return null
  const provider = capability === 'image' ? media.imageProvider : media.analysisProvider
  const meta = getMediaProviderMeta(provider)
  const mediaConfig = media.providers?.[provider]
  if (!meta || !providerHasCapability(meta, capability) || !mediaConfig) return null

  const aiProvider = settings.provider
  const source = aiProvider && settings.providers?.[aiProvider]
  if (!aiProvider || !source || aiProvider === 'codex' || provider === 'codex' ||
    (aiProvider === 'deepseek' && source.deepseekAuth === 'account')) return null
  const connection = typeof process === 'undefined' ? source : resolveProfileCredential(source)
  if (aiProvider !== 'custom' && !connection.apiKey?.trim()) return null
  try {
    const endpoint = getProviderAdapter(aiProvider).resolveEndpoint(connection)
    if (!endpoint.baseUrl?.trim()) return null
    return {
      provider,
      config: withImageModelProtocol(
        provider,
        {
          apiKey: connection.apiKey,
          baseUrl: endpoint.baseUrl,
          imageModel: mediaConfig.imageModel,
          analysisModel: mediaConfig.analysisModel,
          ...(mediaConfig.analysisThinking !== undefined
            ? { analysisThinking: mediaConfig.analysisThinking }
            : {}),
        },
        capability,
      ),
    }
  } catch {
    return null
  }
}

export function mediaReuseError(
  settings: MediaSettingsSource,
  capability: MediaCapability,
): string | null {
  const media = settings.media
  const enabled =
    capability === 'image' ? media?.reuseAiModelForImage : media?.reuseAiModelForAnalysis
  if (!enabled || activeMediaConfig(settings, capability)) return null
  const provider = settings.provider ?? 'unknown'
  const config = settings.providers?.[provider as keyof AiSettings['providers']]
  const mediaProvider = capability === 'image' ? media?.imageProvider : media?.analysisProvider
  const meta = mediaProvider ? getMediaProviderMeta(mediaProvider) : undefined
  if (!meta || !providerHasCapability(meta, capability) || !media?.providers?.[mediaProvider!]) {
    return `The selected media provider does not support ${capability === 'image' ? 'image generation' : 'image analysis'}.`
  }
  if (!config) return 'The current AI provider is not configured.'
  if (provider === 'deepseek' && config.deepseekAuth === 'account')
    return 'DeepSeek account sign-in is not available for this separate media endpoint. Select a dedicated media provider.'
  if (provider === 'codex')
    return 'Codex CLI has no reusable Base URL; select a Codex model to reuse its sign-in instead.'
  const connection = typeof process === 'undefined' ? config : resolveProfileCredential(config)
  if (provider !== 'custom' && !connection.apiKey?.trim())
    return `The current AI provider ${provider} has no API key.`
  return `The current AI provider ${provider} has no valid reusable Base URL.`
}

export function activeMediaConfig(
  settings: MediaSettingsSource,
  capability: MediaCapability,
): { provider: AiMediaProviderId; config: AiMediaProviderConfig } | null {
  const media = settings.media
  if (!media) return null
  const reuse = capability === 'image' ? media.reuseAiModelForImage : media.reuseAiModelForAnalysis
  const selected = capability === 'image' ? media.imageProvider : media.analysisProvider
  if (reuse ? settings.provider === 'codex' : selected === 'codex') {
    const codex = settings.providers?.codex
    const profile = media.providers?.codex
    const model =
      (capability === 'image' ? profile?.imageModel : profile?.analysisModel)?.trim() ||
      codex?.model.trim()
    if (!model) return null
    return {
      provider: 'codex',
      config: {
        apiKey: '',
        imageModel: capability === 'image' ? model : '',
        analysisModel: capability === 'analysis' ? model : '',
        cliPath: codex?.cliPath,
      },
    }
  }
  if (reuse) return reusedMediaConfig(settings, capability)
  const id = capability === 'image' ? media.imageProvider : media.analysisProvider
  const meta = getMediaProviderMeta(id)
  const config = media.providers?.[id]
  if (!meta || !providerHasCapability(meta, capability) || !mediaConfigUsable(meta, config))
    return null
  return { provider: id, config }
}

export function activeMediaProvider(
  settings: MediaSettingsSource,
  capability: MediaCapability,
): AiMediaProviderId | null {
  return activeMediaConfig(settings, capability)?.provider ?? null
}

function capabilityAvailable(
  settings: MediaSettingsSource | null | undefined,
  capability: MediaCapability,
): boolean {
  if (!settings) return false
  const active = activeMediaConfig(settings, capability)
  if (!active) return false
  const meta = getMediaProviderMeta(active.provider)!
  return !!(capability === 'image'
    ? active.config.imageModel || meta.defaultImageModel
    : active.config.analysisModel || meta.defaultAnalysisModel)
}

export function imageGenerationAvailable(
  settings: MediaSettingsSource | null | undefined,
): boolean {
  return capabilityAvailable(settings, 'image')
}

export function mediaAnalysisAvailable(settings: MediaSettingsSource | null | undefined): boolean {
  return capabilityAvailable(settings, 'analysis')
}
