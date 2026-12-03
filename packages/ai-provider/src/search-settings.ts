import type {
  AiSearchProviderId,
  AiSearchProviderMeta,
  AiSearchSettings,
  AiSettings,
} from './types'

export const AI_SEARCH_PROVIDERS: AiSearchProviderMeta[] = [
  { id: 'serper', label: 'Serper', keyPlaceholder: 'Serper API key', imageSearch: true },
  { id: 'serply', label: 'Serply', keyPlaceholder: 'Serply API key', imageSearch: true },
  { id: 'searchapi', label: 'SearchApi', keyPlaceholder: 'SearchApi API key', imageSearch: true },
  { id: 'tavily', label: 'Tavily', keyPlaceholder: 'tvly-...', imageSearch: false },
  { id: 'parallel', label: 'Parallel', keyPlaceholder: 'Parallel API key', imageSearch: false },

  { id: 'exa', label: 'Exa', keyPlaceholder: 'Exa API key', imageSearch: false },
  { id: 'firecrawl', label: 'Firecrawl', keyPlaceholder: 'fc-...', imageSearch: false },

  { id: 'keenable', label: 'Keenable', keyPlaceholder: 'Keenable API key', imageSearch: false },
]

export function defaultAiSearchSettings(): AiSearchSettings {
  return {
    provider: 'serper',
    reuseAiModel: false,
    providers: {
      serper: { apiKey: '' },
      serply: { apiKey: '' },
      searchapi: { apiKey: '' },
      tavily: { apiKey: '' },
      parallel: { apiKey: '' },
      exa: { apiKey: '' },
      firecrawl: { apiKey: '' },
      keenable: { apiKey: '' },
    },
  }
}

export function resolveAiSearchSettings(
  stored: Partial<AiSearchSettings> | undefined,
): AiSearchSettings {
  const defaults = defaultAiSearchSettings()
  if (!stored) return defaults
  const providers = { ...defaults.providers }
  for (const id of [
    'serper',
    'serply',
    'searchapi',
    'tavily',
    'parallel',
    'exa',
    'firecrawl',
    'keenable',
  ] as const) {
    const key = stored.providers?.[id]?.apiKey
    if (typeof key === 'string') providers[id] = { apiKey: key.trim() }
  }
  const providerValid =
    stored.provider !== undefined && AI_SEARCH_PROVIDERS.some((m) => m.id === stored.provider)
  return {
    provider: providerValid ? stored.provider! : defaults.provider,
    reuseAiModel: stored.reuseAiModel === true,
    ...(typeof stored.reuseModel === 'string'
      ? { reuseModel: stored.reuseModel.trim().slice(0, 256) }
      : {}),
    providers,
  }
}

export function activeSearchProvider(
  settings: Pick<AiSettings, 'search'>,
): AiSearchProviderId | null {
  const search = settings.search
  if (!search) return null
  if (!AI_SEARCH_PROVIDERS.some((m) => m.id === search.provider)) return null
  if (search.provider === 'parallel' || search.provider === 'keenable') return search.provider

  return search.providers?.[search.provider]?.apiKey?.trim() ? search.provider : null
}
