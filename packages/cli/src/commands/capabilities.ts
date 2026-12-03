import {
  activeMediaProvider,
  activeSearchProvider,
  imageGenerationAvailable,
  mediaAnalysisAvailable,
} from '@neuprose/ai-provider'
import { readAiSettingsFile } from '@neuprose/ai-search'
import { aiSettingsPath, prepareCloud } from '../cloud'
import type { CommandDef } from '../registry'
import { appLaunch } from '../resources'

export const capabilitiesCommand: CommandDef = {
  name: 'capabilities',
  summary:
    'Report which cloud features (search, image search, image generation, media analysis) are configured in Neuprose, and whether the app is installed.',
  usage: 'capabilities',
  async run(_args, ctx) {
    await prepareCloud(ctx.env)
    const settings = readAiSettingsFile(aiSettingsPath(ctx.env))
    const searchProvider = activeSearchProvider(settings)
    const reuseSearch = settings.search?.reuseAiModel === true
    const ai = settings.providers[settings.provider]
    const search = reuseSearch
      ? ['openai', 'gemini', 'anthropic', 'xai', 'custom'].includes(settings.provider) &&
        !!ai?.model?.trim() &&
        (settings.provider === 'custom' ? !!ai.baseUrl?.trim() : !!ai.apiKey?.trim())
      : searchProvider !== null
    const keyedImageSearch =
      searchProvider === 'serper' || searchProvider === 'serply' || searchProvider === 'searchapi'
    const imageGeneration = imageGenerationAvailable(settings)
    const mediaAnalysis = mediaAnalysisAvailable(settings)
    const detail = {
      search: {
        available: search,
        via: reuseSearch ? `ai-model:${settings.provider}` : searchProvider,
      },
      image_search: {
        available: keyedImageSearch,
        via: keyedImageSearch ? searchProvider : null,
      },
      image_generation: {
        available: imageGeneration,
        via: imageGeneration ? activeMediaProvider(settings, 'image') : null,
      },
      media_analysis: {
        available: mediaAnalysis,
        via: mediaAnalysis ? activeMediaProvider(settings, 'analysis') : null,
      },
      app: { available: appLaunch(ctx.env) !== null },
      settings_path: aiSettingsPath(ctx.env),
    }
    const on = Object.entries(detail)
      .filter(([k, v]) => k !== 'settings_path' && (v as { available: boolean }).available)
      .map(([k]) => k)
    return {
      summary: on.length
        ? `configured: ${on.join(', ')}`
        : 'no cloud feature configured; the app is not installed',
      detail,
    }
  },
}
