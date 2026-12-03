import {
  activeMediaConfig,
  analyzeMediaWithProvider,
  defaultAiSettings,
  generateImageWithProvider,
  mediaReuseError,
  resolveAiSettings,
  sanitizeAiSettings,
  sniffImageMime,
} from '@neuprose/ai-provider'
import { searchWithAiModel } from './model-search'

export type AiModelCapability = 'image' | 'analysis' | 'search'
export type AiModelCapabilityTestResult = { ok: boolean; error?: string }

const TEST_IMAGE = new Uint8Array(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4AWNgSLv2HwAD4gI8nwY4UwAAAABJRU5ErkJggg==',
    'base64',
  ),
)

function requestError(capability: AiModelCapability, error: unknown): string {
  const message = error instanceof Error ? error.message : String(error ?? '')
  const status = /(?:HTTP\s+|failed:\s*|failed\s+)([1-5]\d\d)\b/i.exec(message)?.[1]
  const label =
    capability === 'image'
      ? 'Image generation'
      : capability === 'analysis'
        ? 'Image analysis'
        : 'Web search'
  const model = capability === 'search' ? 'web-search model' : 'current model'
  if (status)
    return `${label} request failed (HTTP ${status}). Check the ${model}, endpoint and API key.`
  if (/abort|timeout|timed out/i.test(message))
    return `${label} request timed out or was cancelled.`
  return `${label} request failed. Check the ${model}, endpoint and API key.`
}

export async function testAiModelCapability(input: unknown): Promise<AiModelCapabilityTestResult> {
  if (!input || typeof input !== 'object' || Array.isArray(input))
    return { ok: false, error: 'Invalid AI model test request.' }
  const {
    settings: rawSettings,
    capability,
    useConfiguredProvider,
  } = input as Record<string, unknown>
  if (capability !== 'image' && capability !== 'analysis' && capability !== 'search') {
    return { ok: false, error: 'Invalid AI model test capability.' }
  }
  const sanitized = sanitizeAiSettings(rawSettings)
  if (!sanitized) return { ok: false, error: 'Invalid AI settings.' }
  const settings = resolveAiSettings(sanitized, defaultAiSettings())
  if (useConfiguredProvider !== true) {
    settings.media = {
      ...settings.media!,
      reuseAiModelForImage: capability === 'image',
      reuseAiModelForAnalysis: capability === 'analysis',
    }
    settings.search = { ...settings.search!, reuseAiModel: capability === 'search' }
  }

  try {
    if (capability === 'search') {
      const result = await searchWithAiModel(
        settings,
        'What is the official website of the World Wide Web Consortium?',
        1,
      )
      if (result.method !== 'error' && result.results.length > 0) return { ok: true }
      const error = result.error ?? ''
      if (settings.provider === 'codex' && /not signed in|isolation profile/i.test(error))
        return { ok: false, error }
      if (error.includes('not supported'))
        return {
          ok: false,
          error: `Web search is not supported for the current AI provider ${settings.provider}.`,
        }
      if (error.includes('no API key'))
        return { ok: false, error: 'The current AI provider has no API key.' }
      if (error.includes('not configured'))
        return {
          ok: false,
          error: error.includes('web-search model')
            ? 'The web-search model is not configured.'
            : 'The current AI provider is not configured.',
        }
      if (error.includes('did not invoke'))
        return { ok: false, error: 'The web-search model did not invoke its web-search tool.' }
      if (error.includes('no linked'))
        return { ok: false, error: 'The web-search model returned no linked web-search sources.' }
      return { ok: false, error: requestError(capability, error) }
    }
    const active = activeMediaConfig(settings, capability)
    if (!active)
      return {
        ok: false,
        error:
          mediaReuseError(settings, capability) ??
          'The selected media provider or model is unavailable for this capability.',
      }
    if (capability === 'image') {
      const image = await generateImageWithProvider(active.provider, active.config, {
        prompt: 'Generate a simple solid blue square for a connectivity test.',
        aspectRatio: '1:1',
      })
      if (!sniffImageMime(image.bytes, ''))
        return { ok: false, error: 'The selected image model did not return a valid image.' }
    } else {
      const description = await analyzeMediaWithProvider(active.provider, active.config, {
        media: [{ bytes: TEST_IMAGE, mime: 'image/png', name: 'test.png' }],
        requirements: 'Briefly describe this image.',
      })
      if (!description.trim())
        return { ok: false, error: 'The selected image analysis model returned no description.' }
    }
    return { ok: true }
  } catch (error) {
    const codex =
      activeMediaConfig(settings, capability === 'analysis' ? 'analysis' : 'image')?.provider ===
      'codex'
    if (codex) {
      const detail = error instanceof Error ? error.message : ''
      return {
        ok: false,
        error: /not signed in|isolation profile|did not return/i.test(detail)
          ? detail
          : 'Codex CLI request failed. Check the selected model, tool capability, and codex login status.',
      }
    }
    return { ok: false, error: requestError(capability, error) }
  }
}
