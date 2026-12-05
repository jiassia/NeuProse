import { statSync } from 'node:fs'
import { homedir } from 'node:os'
import { join } from 'node:path'

import { normalizeCustomProfile } from './custom-profile'
import { normalizeModelLimits } from './model-limits'
import { isThinkingEffort } from './thinking-effort'
import { normalizeCompletionSettings, normalizeInlineCompletionSettings } from './completion-settings'
import { AI_PROVIDER_ADAPTERS, normalizeBaseUrl } from './registry'
import type {
  AiCustomEndpoint,
  AiCustomProfile,
  AiProviderConfig,
  AiProviderId,
  AiSettings,
} from './types'

const PROVIDER_IDS = Object.keys(AI_PROVIDER_ADAPTERS) as AiProviderId[]

const MAX_API_KEY_LENGTH = 8192
const MAX_MODEL_LENGTH = 256
const MAX_CLI_PATH_LENGTH = 1024
const MAX_ENDPOINT_ID_LENGTH = 64
const MAX_ENDPOINT_NAME_LENGTH = 128
const MAX_ENDPOINT_MODELS = 2000

function expandHome(value: string): string {
  if (value === '~') return homedir()
  if (value.startsWith('~/') || value.startsWith('~\\')) return join(homedir(), value.slice(2))
  return value
}

export function validCliPath(raw: unknown): raw is string {
  if (typeof raw !== 'string') return false
  const value = raw.trim()
  if (value === '') return false
  if (value.length > MAX_CLI_PATH_LENGTH) return false
  if (/[./\\~]/.test(value)) {

    try {
      return statSync(expandHome(value)).isFile()
    } catch {
      return false
    }
  }
  return true
}

function sanitizeBaseUrl(raw: unknown): string | undefined {
  try {
    return normalizeBaseUrl(typeof raw === 'string' ? raw : '', '')
  } catch {
    return undefined
  }
}

function sanitizeProviderConfig(input: unknown): AiProviderConfig {
  const raw = (typeof input === 'object' && input !== null ? input : {}) as Record<string, unknown>
  const config: AiProviderConfig = {
    apiKey: String(raw.apiKey ?? '').slice(0, MAX_API_KEY_LENGTH),
    model: String(raw.model ?? '').slice(0, MAX_MODEL_LENGTH),
  }
  if (typeof raw.planningModel === 'string' && raw.planningModel.trim())
    config.planningModel = raw.planningModel.trim().slice(0, MAX_MODEL_LENGTH)
  if (raw.baseUrl !== undefined && raw.baseUrl !== null && raw.baseUrl !== '') {
    const baseUrl = sanitizeBaseUrl(raw.baseUrl)
    if (baseUrl !== undefined) config.baseUrl = baseUrl
  }
  const cliPath = sanitizeCliPath(raw.cliPath)
  if (cliPath !== undefined) config.cliPath = cliPath

  if (typeof raw.thinking === 'object' && raw.thinking !== null && !Array.isArray(raw.thinking)) {
    const entries = Object.entries(raw.thinking as Record<string, unknown>)
    if (entries.length <= 256) {
      const thinking: Record<string, string> = {}
      for (const [model, level] of entries) {
        if (model === '' || model.length > MAX_MODEL_LENGTH || !isThinkingEffort(level)) continue
        thinking[model] = level
      }
      if (Object.keys(thinking).length > 0) config.thinking = thinking
    }
  }

  const profile = normalizeCustomProfile(raw.profile)
  if (profile !== undefined) config.profile = profile
  return config
}

export function sanitizeCliPath(raw: unknown): string | undefined {
  return validCliPath(raw) ? expandHome(raw.trim()) : undefined
}

function sanitizeMediaSettings(raw: Record<string, unknown>): AiSettings['media'] {
  const media = { ...raw } as unknown as NonNullable<AiSettings['media']>
  media.reuseAiModelForImage = raw.reuseAiModelForImage === true
  media.reuseAiModelForAnalysis = raw.reuseAiModelForAnalysis === true
  delete (media as unknown as Record<string, unknown>).videoAnalysisProvider

  if (typeof raw.paddleOcrToken === 'string' && raw.paddleOcrToken.trim()) {
    media.paddleOcrToken = raw.paddleOcrToken.trim().slice(0, 512)
  } else {
    delete media.paddleOcrToken
  }
  if (typeof raw.providers !== 'object' || raw.providers === null || Array.isArray(raw.providers)) {
    return media
  }
  const providers: Record<string, unknown> = {}
  for (const [id, value] of Object.entries(raw.providers as Record<string, unknown>)) {
    if (typeof value !== 'object' || value === null || Array.isArray(value)) continue
    const config = { ...(value as Record<string, unknown>) }
    if (config.baseUrl !== undefined && config.baseUrl !== null && config.baseUrl !== '') {
      const baseUrl = sanitizeBaseUrl(config.baseUrl)
      if (baseUrl === undefined) delete config.baseUrl
      else config.baseUrl = baseUrl
    } else {
      delete config.baseUrl
    }
    providers[id] = config
  }
  media.providers = providers as NonNullable<AiSettings['media']>['providers']
  return media
}

function sanitizeCustomEndpoints(raw: unknown): AiCustomEndpoint[] {
  if (!Array.isArray(raw)) return []
  const out: AiCustomEndpoint[] = []
  for (const entry of raw) {
    if (typeof entry !== 'object' || entry === null || Array.isArray(entry)) continue
    const e = entry as Record<string, unknown>
    const id = String(e.id ?? '')
      .trim()
      .slice(0, MAX_ENDPOINT_ID_LENGTH)
    if (!id) continue
    const config = sanitizeProviderConfig(e)
    const models = Array.isArray(e.models)
      ? e.models
          .filter((m): m is string => typeof m === 'string')
          .slice(0, MAX_ENDPOINT_MODELS)
          .map((m) => m.slice(0, MAX_MODEL_LENGTH))
      : undefined

    const flat = normalizeCustomProfile(e) ?? {}
    const nested: AiCustomProfile = config.profile ?? {}
    const profile: AiCustomProfile = { ...flat, ...nested }
    const endpoint: AiCustomEndpoint = {
      id,
      name: String(e.name ?? '').slice(0, MAX_ENDPOINT_NAME_LENGTH),
      baseUrl: config.baseUrl ?? '',
      apiKey: config.apiKey,
      model: config.model,
      ...(config.planningModel ? { planningModel: config.planningModel } : {}),

      ...(config.thinking ? { thinking: config.thinking } : {}),
      ...(models && models.length > 0 ? { models } : {}),
    }
    for (const key of [
      'api',
      'apiKeyEnv',
      'headers',
      'idleTimeoutMs',
      'compat',
      'bodyExtras',
      'modelProfiles',
      'probedProfiles',
    ] as const) {
      if (profile[key] !== undefined) {
        ;(endpoint as unknown as Record<string, unknown>)[key] = profile[key]
      }
    }
    out.push(endpoint)
  }
  return out
}

export function sanitizeAiSettings(input: unknown): AiSettings | null {
  if (typeof input !== 'object' || input === null || Array.isArray(input)) return null
  const raw = input as Record<string, unknown>
  const provider = raw.provider
  if (typeof provider !== 'string' || !PROVIDER_IDS.includes(provider as AiProviderId)) return null
  if (typeof raw.providers !== 'object' || raw.providers === null || Array.isArray(raw.providers)) {
    return null
  }
  const providers = {} as AiSettings['providers']
  for (const [id, config] of Object.entries(raw.providers as Record<string, unknown>)) {
    if (!PROVIDER_IDS.includes(id as AiProviderId)) continue
    ;(providers as Record<string, AiProviderConfig>)[id] = sanitizeProviderConfig(config)
    if (id === 'deepseek' && config && typeof config === 'object' &&
      'deepseekAuth' in config && (config.deepseekAuth === 'account' || config.deepseekAuth === 'api-key'))
      providers.deepseek!.deepseekAuth = config.deepseekAuth
  }
  const settings: AiSettings = {
    provider: provider as AiProviderId,
    providers,
    completion: normalizeCompletionSettings(raw.completion, providers),
    inlineCompletion: normalizeInlineCompletionSettings(raw.inlineCompletion),
  }
  const modelLimits = normalizeModelLimits(raw.modelLimits, PROVIDER_IDS)
  if (modelLimits) settings.modelLimits = modelLimits
  const customEndpoints = sanitizeCustomEndpoints(raw.customEndpoints)
  if (customEndpoints.length > 0) {
    settings.customEndpoints = customEndpoints
    if (typeof raw.customEndpoint === 'string') {
      settings.customEndpoint = raw.customEndpoint.slice(0, MAX_ENDPOINT_ID_LENGTH)
    }
  }
  if (
    typeof raw.maxOutputTokens === 'number' &&
    Number.isFinite(raw.maxOutputTokens) &&
    raw.maxOutputTokens > 0
  ) {
    settings.maxOutputTokens = Math.floor(raw.maxOutputTokens)
  }

  if (typeof raw.media === 'object' && raw.media !== null && !Array.isArray(raw.media)) {
    settings.media = sanitizeMediaSettings(raw.media as Record<string, unknown>)
  }
  if (typeof raw.search === 'object' && raw.search !== null && !Array.isArray(raw.search)) {
    const search = raw.search as Record<string, unknown>
    settings.search = { ...search, reuseAiModel: search.reuseAiModel === true } as AiSettings['search']
  }
  return settings
}
