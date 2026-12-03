import { modelHasFixedSampling } from './model-heuristics'
import { appendPath, normalizeBaseUrl, stripTrailingV1 } from './url-compose'
import type {
  AiCustomCompat,
  AiCustomModelProfile,
  AiCustomProfile,
  AiCustomProtocol,
} from './types'

export function customProtocolBaseUrl(protocol: AiCustomProtocol, raw: string): string {
  const base = normalizeBaseUrl(raw, '')
  if (protocol === 'anthropic') return stripTrailingV1(base)
  if (protocol === 'gemini') {
    const url = new URL(base)
    if (url.pathname.replace(/\/+$/, '') === '') {
      return appendPath(base.replace(/\/+$/, ''), '/v1beta')
    }
    return base
  }
  return base
}

export const AI_CUSTOM_PROTOCOLS: readonly AiCustomProtocol[] = [
  'openai-compatible',
  'anthropic',
  'gemini',
] as const

const CUSTOM_PROTOCOLS: ReadonlySet<string> = new Set<string>(AI_CUSTOM_PROTOCOLS)

export const MAX_PROFILE_HEADERS = 16
export const MAX_HEADER_NAME_LENGTH = 128
export const MAX_HEADER_VALUE_LENGTH = 512
export const MAX_PROFILE_MODELS = 200

export const MAX_ENV_NAME_LENGTH = 128

export const MAX_BODY_EXTRAS_JSON = 65_536

const str = (v: unknown): string => (typeof v === 'string' ? v.trim() : '')
const bool = (v: unknown): boolean | undefined => (typeof v === 'boolean' ? v : undefined)

const posInt = (v: unknown): number | undefined => {
  if (typeof v !== 'number' || !Number.isFinite(v)) return undefined
  const n = Math.floor(v)
  return n > 0 ? n : undefined
}

function stringRecord(raw: unknown, maxKeys: number): Record<string, string> | undefined {
  if (typeof raw !== 'object' || raw === null || Array.isArray(raw)) return undefined
  const out: Record<string, string> = {}
  for (const [key, value] of Object.entries(raw as Record<string, unknown>)) {
    if (Object.keys(out).length >= maxKeys) break
    const name = str(key)
    const text = typeof value === 'string' ? value.trim() : ''
    if (!name || !text) continue
    const candidate = {
      name: name.slice(0, MAX_HEADER_NAME_LENGTH),
      value: text.slice(0, MAX_HEADER_VALUE_LENGTH),
    }
    try {
      new Headers([[candidate.name, candidate.value]])
    } catch {
      continue
    }
    out[candidate.name] = candidate.value
  }
  return Object.keys(out).length > 0 ? out : undefined
}

function compatOf(raw: unknown): AiCustomCompat | undefined {
  if (typeof raw !== 'object' || raw === null || Array.isArray(raw)) return undefined
  const src = raw as Record<string, unknown>
  const out: AiCustomCompat = {}
  for (const field of [
    'omitTemperature',
    'echoReasoning',
    'vision',
    'useMaxCompletionTokens',
  ] as const) {
    const value = bool(src[field])
    if (value !== undefined) out[field] = value
  }
  return Object.keys(out).length > 0 ? out : undefined
}

function modelProfileOf(raw: unknown): AiCustomModelProfile | undefined {
  if (typeof raw !== 'object' || raw === null || Array.isArray(raw)) return undefined
  const src = raw as Record<string, unknown>
  const id = str(src.id)
  if (!id) return undefined
  const alias = str(src.alias)
  const name = str(src.name)
  const vision = bool(src.vision)
  const omitTemperature = bool(src.omitTemperature)
  const echoReasoning = bool(src.echoReasoning)
  const useMaxCompletionTokens = bool(src.useMaxCompletionTokens)
  const maxTokens = posInt(src.maxTokens)
  const contextWindow = posInt(src.contextWindow)
  return {
    id: id.slice(0, 256),
    ...(alias ? { alias: alias.slice(0, 256) } : {}),
    ...(name ? { name: name.slice(0, 128) } : {}),
    ...(vision !== undefined ? { vision } : {}),
    ...(omitTemperature !== undefined ? { omitTemperature } : {}),
    ...(echoReasoning !== undefined ? { echoReasoning } : {}),
    ...(useMaxCompletionTokens !== undefined ? { useMaxCompletionTokens } : {}),
    ...(maxTokens !== undefined ? { maxTokens } : {}),
    ...(contextWindow !== undefined ? { contextWindow } : {}),
  }
}

export function normalizeCustomProfile(raw: unknown): AiCustomProfile | undefined {
  if (typeof raw !== 'object' || raw === null || Array.isArray(raw)) return undefined
  const src = raw as Record<string, unknown>
  const out: AiCustomProfile = {}
  if (typeof src.api === 'string' && CUSTOM_PROTOCOLS.has(src.api.trim())) {
    out.api = src.api.trim() as AiCustomProtocol
  }
  const apiKeyEnv = str(src.apiKeyEnv)
  if (apiKeyEnv) out.apiKeyEnv = apiKeyEnv.slice(0, MAX_ENV_NAME_LENGTH)
  const headers = stringRecord(src.headers, MAX_PROFILE_HEADERS)
  if (headers) out.headers = headers
  const idleTimeoutMs = posInt(src.idleTimeoutMs)
  if (idleTimeoutMs !== undefined) out.idleTimeoutMs = idleTimeoutMs
  const compat = compatOf(src.compat)
  if (compat) out.compat = compat
  const bodyExtras =
    typeof src.bodyExtras === 'object' && src.bodyExtras !== null && !Array.isArray(src.bodyExtras)
      ? (src.bodyExtras as Record<string, unknown>)
      : undefined
  if (bodyExtras && Object.keys(bodyExtras).length > 0) {
    let size: number
    try {
      size = JSON.stringify(bodyExtras).length
    } catch {
      size = Number.POSITIVE_INFINITY
    }
    if (size <= MAX_BODY_EXTRAS_JSON) out.bodyExtras = bodyExtras
  }
  if (Array.isArray(src.modelProfiles)) {
    const models = src.modelProfiles
      .map(modelProfileOf)
      .filter((m): m is AiCustomModelProfile => m !== undefined)
      .slice(0, MAX_PROFILE_MODELS)
    if (models.length > 0) out.modelProfiles = models
  }
  if (Array.isArray(src.probedProfiles)) {
    const probed = src.probedProfiles
      .map(modelProfileOf)
      .filter((m): m is AiCustomModelProfile => m !== undefined)
      .slice(0, MAX_PROFILE_MODELS)
    if (probed.length > 0) out.probedProfiles = probed
  }
  return Object.keys(out).length > 0 ? out : undefined
}

export function declaredModelProfile(
  profile: AiCustomProfile | undefined,
  model: string,
): AiCustomModelProfile | undefined {
  if (!model) return undefined
  const lower = model.toLowerCase()
  const match = (list: AiCustomModelProfile[] | undefined): AiCustomModelProfile | undefined => {
    if (!list?.length) return undefined
    return (
      list.find((m) => m.id === model) ??
      list.find((m) => m.id.toLowerCase() === lower) ??
      list.find((m) => lower.startsWith(m.id.toLowerCase()))
    )
  }
  return match(profile?.modelProfiles) ?? match(profile?.probedProfiles)
}

function pick(declared: boolean | undefined, endpoint: boolean | undefined): boolean | undefined {
  return declared !== undefined ? declared : endpoint
}

export interface ResolvedCustomProfile {

  protocol: AiCustomProtocol

  wireModel?: string | undefined

  omitTemperature: boolean

  echoReasoning?: boolean | undefined

  useMaxCompletionTokens: boolean

  vision?: boolean | undefined

  maxTokens?: number | undefined
  headers?: Record<string, string> | undefined
  idleTimeoutMs?: number | undefined
  bodyExtras?: Record<string, unknown> | undefined
}

export function resolveCustomProfile(
  profile: AiCustomProfile | undefined,
  model: string,
): ResolvedCustomProfile {
  const compat = profile?.compat
  const declared = declaredModelProfile(profile, model)
  const visionDeclared = pick(declared?.vision, compat?.vision)
  return {
    protocol: profile?.api ?? 'openai-compatible',
    ...(declared?.alias ? { wireModel: declared.alias } : {}),
    omitTemperature:
      pick(declared?.omitTemperature, compat?.omitTemperature) ?? modelHasFixedSampling(model),

    ...(pick(declared?.echoReasoning, compat?.echoReasoning) !== undefined
      ? { echoReasoning: pick(declared?.echoReasoning, compat?.echoReasoning) }
      : {}),
    useMaxCompletionTokens:
      pick(declared?.useMaxCompletionTokens, compat?.useMaxCompletionTokens) === true,

    ...(visionDeclared !== undefined ? { vision: visionDeclared } : {}),
    ...(declared?.maxTokens !== undefined ? { maxTokens: declared.maxTokens } : {}),
    ...(profile?.headers ? { headers: profile.headers } : {}),
    ...(profile?.idleTimeoutMs !== undefined ? { idleTimeoutMs: profile.idleTimeoutMs } : {}),
    ...(profile?.bodyExtras ? { bodyExtras: profile.bodyExtras } : {}),
  }
}
