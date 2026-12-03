import {
  modelContextWindow,
  modelMaxOutputTokens as inferredMaxOutputTokens,
} from './model-heuristics'
import type { AiModelCatalogLimits, AiModelLimitOverride, AiProviderId, AiSettings } from './types'

export const MAX_MODEL_LIMIT = 100_000_000
export const MAX_MODEL_LIMIT_OVERRIDES = 2048
export const DEFAULT_MAX_OUTPUT_TOKENS = 32768
export const MIN_MAX_OUTPUT_TOKENS = 1024
export const MAX_MAX_OUTPUT_TOKENS = 131072

export const MODEL_CONTEXT_HEADROOM = 4096

export function clampMaxOutputTokens(value: unknown): number {
  const n = typeof value === 'number' ? Math.floor(value) : Number.NaN
  if (!Number.isFinite(n)) return DEFAULT_MAX_OUTPUT_TOKENS
  return Math.min(MAX_MAX_OUTPUT_TOKENS, Math.max(MIN_MAX_OUTPUT_TOKENS, n))
}

export function maxOutputTokensOf(
  settings: Pick<AiSettings, 'maxOutputTokens'> | null | undefined,
): number {
  return settings?.maxOutputTokens === undefined
    ? DEFAULT_MAX_OUTPUT_TOKENS
    : clampMaxOutputTokens(settings.maxOutputTokens)
}

export function validModelLimit(value: unknown): value is number {
  return (
    typeof value === 'number' &&
    Number.isSafeInteger(value) &&
    value > 0 &&
    value <= MAX_MODEL_LIMIT
  )
}

export function normalizeModelLimits(
  raw: unknown,
  providers: readonly string[],
): AiModelLimitOverride[] | undefined {
  if (!Array.isArray(raw) || raw.length > MAX_MODEL_LIMIT_OVERRIDES) return undefined
  const result: AiModelLimitOverride[] = []
  const seen = new Set<string>()
  for (const entry of raw) {
    if (!entry || typeof entry !== 'object' || Array.isArray(entry)) continue
    const item = entry as Record<string, unknown>
    const provider = typeof item.provider === 'string' ? item.provider : ''
    const model = typeof item.model === 'string' ? item.model.trim() : ''
    const customEndpointId =
      typeof item.customEndpointId === 'string' ? item.customEndpointId.trim() : ''
    if (!providers.includes(provider) || !model || model.length > 256) continue
    if (provider === 'custom' && (!customEndpointId || customEndpointId.length > 64)) continue
    const key = JSON.stringify([provider, model, provider === 'custom' ? customEndpointId : ''])
    if (seen.has(key)) continue
    const limits: AiModelLimitOverride = {
      provider: provider as AiProviderId,
      model,
      ...(provider === 'custom' ? { customEndpointId } : {}),
      ...(validModelLimit(item.contextWindow) ? { contextWindow: item.contextWindow } : {}),
      ...(validModelLimit(item.maxOutputTokens) ? { maxOutputTokens: item.maxOutputTokens } : {}),
      ...(validModelLimit(item.turnMaxOutputTokens)
        ? { turnMaxOutputTokens: item.turnMaxOutputTokens }
        : {}),
    }
    if (
      limits.contextWindow === undefined &&
      limits.maxOutputTokens === undefined &&
      limits.turnMaxOutputTokens === undefined
    )
      continue
    seen.add(key)
    result.push(limits)
  }
  return result.length ? result : undefined
}

export type ModelLimitSource =
  'override' | 'declaration' | 'models.dev' | 'endpoint' | 'heuristic' | 'default'
export interface ResolvedModelLimits {
  contextWindow: number
  modelMaxOutputTokens: number
  turnMaxOutputTokens: number
  effectiveTurnMaxOutputTokens: number
  contextSource: ModelLimitSource
  modelMaxOutputSource: ModelLimitSource
  turnMaxOutputSource: 'override' | 'legacy' | 'default'
}

/** The active model's limits; each field falls through independently. */
export function resolveModelLimits(
  settings: AiSettings,
  automatic?: AiModelCatalogLimits | null,
): ResolvedModelLimits {
  const provider = settings.provider
  const config = settings.providers[provider]
  const model = config?.model ?? ''
  const matching = settings.modelLimits?.find(
    (entry) =>
      entry.provider === provider &&
      entry.model === model &&
      (provider !== 'custom' || entry.customEndpointId === settings.customEndpoint),
  )

  const declared = config?.profile?.modelProfiles?.find((entry) => entry.id === model)
  const probed = config?.profile?.probedProfiles?.find((entry) => entry.id === model)
  const choose = (
    candidates: ReadonlyArray<readonly [unknown, ModelLimitSource]>,
    fallback: number,
  ): [number, ModelLimitSource] => {
    for (const [value, source] of candidates) if (validModelLimit(value)) return [value, source]
    return [fallback, 'default']
  }
  const [contextWindow, contextSource] = choose(
    [
      [matching?.contextWindow, 'override'],
      [automatic?.contextWindow, 'models.dev'],
      [declared?.contextWindow, 'declaration'],
      [probed?.contextWindow, 'endpoint'],
      [modelContextWindow(model), 'heuristic'],
    ],
    128_000,
  )
  const [modelMaxOutputTokens, modelMaxOutputSource] = choose(
    [
      [matching?.maxOutputTokens, 'override'],
      [automatic?.maxOutputTokens, 'models.dev'],
      [declared?.maxTokens, 'declaration'],
      [probed?.maxTokens, 'endpoint'],
      [inferredMaxOutputTokens(model), 'heuristic'],
    ],
    MAX_MAX_OUTPUT_TOKENS,
  )
  const hasTurnOverride = validModelLimit(matching?.turnMaxOutputTokens)
  const turnMaxOutputTokens = hasTurnOverride
    ? matching!.turnMaxOutputTokens!
    : maxOutputTokensOf(settings)
  return {
    contextWindow,
    modelMaxOutputTokens,
    turnMaxOutputTokens,
    effectiveTurnMaxOutputTokens: Math.max(
      0,
      Math.min(contextWindow - MODEL_CONTEXT_HEADROOM, modelMaxOutputTokens, turnMaxOutputTokens),
    ),
    contextSource,
    modelMaxOutputSource,
    turnMaxOutputSource: hasTurnOverride
      ? 'override'
      : settings.maxOutputTokens !== undefined
        ? 'legacy'
        : 'default',
  }
}
