import {
  activeSearchProvider,
  type AiSearchProviderId,
  type AiSettings,
} from '@neuprose/ai-provider'
import { imageSearch, webSearch, type SearchOptions } from './index'
import { loadAiSettingsSource, type AiSettingsSource } from './settings-source'

export function searchOptionsFromSettings(settings: AiSettings): SearchOptions {
  const provider = activeSearchProvider(settings)
  const reuse = settings.search?.reuseAiModel ? { aiModel: settings } : {}
  if (!provider) return reuse
  const key = settings.search!.providers?.[provider]?.apiKey?.trim() ?? ''
  if (provider === 'parallel') return { ...reuse, parallelKey: key, prefer: 'parallel' }
  if (provider === 'serply') return { ...reuse, serplyKey: key, prefer: 'serply' }
  if (provider === 'searchapi') return { ...reuse, searchapiKey: key, prefer: 'searchapi' }
  if (provider === 'exa') return { ...reuse, exaKey: key, prefer: 'exa' }
  if (provider === 'firecrawl') return { ...reuse, firecrawlKey: key, prefer: 'firecrawl' }
  if (provider === 'keenable') return { ...reuse, keenableKey: key, prefer: 'keenable' }
  return provider === 'tavily'
    ? { ...reuse, tavilyKey: key, prefer: 'tavily' }
    : { ...reuse, serperKey: key }
}

export async function webSearchTool(settingsSource: AiSettingsSource, query: string, maxResults = 6) {
  return webSearch(query, maxResults, searchOptionsFromSettings(await loadAiSettingsSource(settingsSource)))
}

export async function imageSearchTool(settingsSource: AiSettingsSource, query: string, maxResults = 8) {
  return imageSearch(query, maxResults, searchOptionsFromSettings(await loadAiSettingsSource(settingsSource)))
}

export async function testSearchProvider(
  provider: AiSearchProviderId,
  apiKey: string,
): Promise<{ ok: boolean; error?: string }> {
  apiKey = apiKey.trim()
  if (!apiKey && provider !== 'parallel' && provider !== 'keenable')
    return { ok: false, error: 'API key is empty' }
  const options: SearchOptions = {
    serperKey: provider === 'serper' ? apiKey : '',
    serplyKey: provider === 'serply' ? apiKey : '',
    searchapiKey: provider === 'searchapi' ? apiKey : '',
    tavilyKey: provider === 'tavily' ? apiKey : '',
    parallelKey: provider === 'parallel' ? apiKey : '',
    exaKey: provider === 'exa' ? apiKey : '',
    firecrawlKey: provider === 'firecrawl' ? apiKey : '',
    keenableKey: provider === 'keenable' ? apiKey : '',
    prefer: provider,
  }
  const r = await webSearch('Neuprose', 1, options)
  if (r.method === provider) return { ok: true }
  return {
    ok: false,
    error:
      r.method === 'error'
        ? (r.error ?? 'search failed')
        : `${provider} did not answer (service unavailable, key rejected or quota exhausted); fell back to ${r.method}`,
  }
}
