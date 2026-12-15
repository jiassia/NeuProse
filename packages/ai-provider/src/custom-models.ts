import { customProtocolBaseUrl } from './custom-profile'
import type { AiCustomModelProfile, AiCustomProtocol, CodexModelCatalog } from './types'
import { withUserAgent } from './fetch'
import { endpointUrl, readCappedResponseText } from './protocols/shared'
import { createStreamWatchdog } from './watchdog'

const REQUEST_TIMEOUT_MS = 15_000

const MAX_MODELS = 2000

const MAX_BODY_BYTES = 2 * 1024 * 1024

function emptyCatalog(): CodexModelCatalog {
  return { models: [], defaultModel: '' }
}

function entryId(entry: unknown): string | undefined {
  if (typeof entry === 'string') return entry
  if (typeof entry !== 'object' || entry === null) return undefined
  const e = entry as Record<string, unknown>

  const geminiName =
    typeof e.name === 'string' && e.name.startsWith('models/')
      ? e.name.slice('models/'.length)
      : undefined
  const id = typeof e.id === 'string' ? e.id : geminiName
  return id
}

const isBatchVariant = (id: string): boolean => /:batch$/i.test(id)

const posInt = (v: unknown): number | undefined =>
  typeof v === 'number' && Number.isFinite(v) && v > 0 ? Math.floor(v) : undefined

const rec = (v: unknown): Record<string, unknown> | undefined =>
  typeof v === 'object' && v !== null && !Array.isArray(v)
    ? (v as Record<string, unknown>)
    : undefined

const visionFromModalities = (v: unknown): boolean | undefined => {
  if (!Array.isArray(v)) return undefined
  const items = v.filter((x): x is string => typeof x === 'string' && x.trim().length > 0)
  if (items.length === 0) return undefined
  return items.some((x) => {
    const lower = x.trim().toLowerCase()
    return lower === 'image' || lower === 'images' || lower === 'vision'
  })
}

/**
 * The capability declaration one list entry carries, when the endpoint
 * publishes any. Field names differ per shape:
 *
 * - OpenAI-compatible gateways (the rich ones — vLLM, OpenRouter and aggregators that
 *   serve many labs behind one key) answer `supports_images`, `input_modalities`,
 *   `max_output_tokens`, `context_length`, `context_window` and a display `name`;
 * - Gemini answers `inputTokenLimit` / `outputTokenLimit` and a resource
 *   `name`, and says nothing about image input;
 * - Anthropic answers a `display_name` and nothing else.
 *
 * Anything absent stays absent: the model declaration then falls through to
 * the endpoint switches and the shipped heuristics, exactly as before.
 */
function profileOf(entry: unknown): AiCustomModelProfile | undefined {
  const id = entryId(entry)?.trim()
  if (!id) return undefined
  if (typeof entry !== 'object' || entry === null) return { id }
  const e = entry as Record<string, unknown>
  const topProvider = rec(e.top_provider)
  const limits = rec(e.limits)
  const architecture = rec(e.architecture)
  const capabilities = rec(e.capabilities)
  const name = typeof e.name === 'string' && !e.name.startsWith('models/') ? e.name : undefined
  const displayName = typeof e.display_name === 'string' ? e.display_name : undefined
  const vision =
    typeof e.supports_images === 'boolean'
      ? e.supports_images
      : typeof capabilities?.vision === 'boolean'
        ? capabilities.vision
        : (visionFromModalities(e.input_modalities) ??
          visionFromModalities(e.inputModalities) ??
          visionFromModalities(architecture?.input_modalities) ??
          visionFromModalities(e.input))
  const maxTokens =
    posInt(e.max_output_tokens) ??
    posInt(e.outputTokenLimit) ??
    posInt(e.max_completion_tokens) ??
    posInt(e.max_tokens) ??
    posInt(topProvider?.max_completion_tokens) ??
    posInt(limits?.output)
  const contextWindow =
    posInt(e.context_length) ??
    posInt(e.context_window) ??
    posInt(e.max_context_tokens) ??
    posInt(e.max_context) ??
    posInt(e.max_input_tokens) ??
    posInt(e.inputTokenLimit) ??
    posInt(topProvider?.context_length) ??
    posInt(limits?.context)
  return {
    id,
    ...(displayName || name ? { name: (displayName ?? name)!.slice(0, 128) } : {}),
    ...(vision !== undefined ? { vision } : {}),
    ...(maxTokens !== undefined ? { maxTokens } : {}),
    ...(contextWindow !== undefined ? { contextWindow } : {}),
  }
}

function probeSpec(
  api: AiCustomProtocol,
  base: string,
  key: string,
): { url: string; headers: Record<string, string>; listKey: 'data' | 'models' } {
  if (api === 'anthropic') {

    return {
      url: endpointUrl(base, 'v1/models'),
      headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
      listKey: 'data',
    }
  }
  if (api === 'gemini') {

    return {
      url: endpointUrl(base, 'models'),
      headers: { 'x-goog-api-key': key },
      listKey: 'models',
    }
  }
  return {
    url: endpointUrl(base, 'models'),
    headers: key ? { Authorization: `Bearer ${key}` } : {},
    listKey: 'data',
  }
}

function keyedCatalogUrl(base: string, key: string): string | undefined {
  if (!key) return undefined
  try {
    if (new URL(base).hostname !== 'openrouter.ai') return undefined
  } catch {
    return undefined
  }
  return endpointUrl(base, 'models/user')
}

export async function listCustomModels(
  baseUrl: string,
  apiKey?: string,
  api?: AiCustomProtocol,
): Promise<CodexModelCatalog> {
  if (!baseUrl.trim()) return emptyCatalog()
  const key = (apiKey ?? '').trim()

  const watchdog = createStreamWatchdog(undefined, REQUEST_TIMEOUT_MS)
  try {
    return await watchdog.guard(async () => {

      const base = customProtocolBaseUrl(api ?? 'openai-compatible', baseUrl)
      const probe = probeSpec(api ?? 'openai-compatible', base, key)
      const get = (url: string) =>
        fetch(
          url,
          withUserAgent({
            headers: { Accept: 'application/json', ...probe.headers },
            signal: watchdog.signal,
          }),
        )
      const keyedUrl =
        (api ?? 'openai-compatible') === 'openai-compatible' && keyedCatalogUrl(base, key)
      let response = keyedUrl ? await get(keyedUrl) : undefined
      if (!response?.ok) response = await get(probe.url)
      if (!response.ok) return emptyCatalog()
      const text = await readCappedResponseText(response, { maxBytes: MAX_BODY_BYTES })
      const body = JSON.parse(text) as { data?: unknown; models?: unknown } | null

      const list = body?.[probe.listKey]
      if (!Array.isArray(list)) return emptyCatalog()
      const seen = new Set<string>()
      const profiles: AiCustomModelProfile[] = []
      for (const entry of list) {
        const id = entryId(entry)?.trim()
        if (!id || seen.has(id) || isBatchVariant(id)) continue
        seen.add(id)
        const profile = profileOf(entry)

        if (profile && Object.keys(profile).length > 1) profiles.push(profile)
        if (seen.size >= MAX_MODELS) break
      }
      return {
        models: [...seen],
        defaultModel: '',
        ...(profiles.length > 0 ? { profiles } : {}),
      }
    })
  } catch {
    return emptyCatalog()
  }
}

export function listCustomModelsForIpc(input: unknown): Promise<CodexModelCatalog> {
  const raw = (input ?? {}) as { baseUrl?: unknown; apiKey?: unknown; api?: unknown }
  const api =
    raw.api === 'anthropic' || raw.api === 'gemini' || raw.api === 'openai-compatible'
      ? raw.api
      : undefined
  return listCustomModels(
    typeof raw.baseUrl === 'string' ? raw.baseUrl : '',
    typeof raw.apiKey === 'string' ? raw.apiKey : undefined,
    api,
  )
}
