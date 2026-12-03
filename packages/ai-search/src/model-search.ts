import {
  getProviderAdapter,
  resolveProfileCredential,
  type AiSettings,
} from '@neuprose/ai-provider'
import { asRecord, type WebSearchResult } from './shared'

type Result = { results: WebSearchResult[]; answer?: string; method: string; error?: string }

function endpointUrl(base: string, path: string): string {
  const url = new URL(base)
  url.pathname = `${url.pathname.replace(/\/+$/, '')}/${path.replace(/^\/+/, '')}`
  url.hash = ''
  return url.toString()
}

function resultsFromSources(sources: unknown[], max: number): WebSearchResult[] {
  const out: WebSearchResult[] = []
  const seen = new Set<string>()
  for (const item of sources) {
    const source = asRecord(item)
    const nested = asRecord(source.url_citation ?? source.web)
    const url = String(source.url ?? source.uri ?? nested.url ?? nested.uri ?? '')
    try {
      if (!['https:', 'http:'].includes(new URL(url).protocol) || seen.has(url)) continue
    } catch {
      continue
    }
    seen.add(url)
    out.push({
      title: String(source.title ?? nested.title ?? new URL(url).hostname),
      url,
      snippet: '',
    })
    if (out.length >= max) break
  }
  return out
}

export async function searchWithAiModel(
  settings: AiSettings,
  query: string,
  max: number,
  signal?: AbortSignal,
): Promise<Result> {
  const provider = settings.provider
  const stored = settings.providers?.[provider]
  const error = (message: string): Result => ({ results: [], method: 'error', error: message })
  const model =
    settings.search?.reuseModel?.trim() || (provider === 'codex' ? stored?.model.trim() : '')
  if (!model) return error('The web-search model is not configured.')
  if (!stored) return error('The current AI provider is not configured.')
  if (provider === 'codex') {
    const deadline = AbortSignal.timeout(60_000)
    try {
      const { searchCodexAppServer } = await import('@neuprose/ai-provider/codex-app-server')
      const { answer, invoked, sources } = await searchCodexAppServer(
        { apiKey: '', model, cliPath: stored.cliPath },
        query,
        signal ? AbortSignal.any([signal, deadline]) : deadline,
      )
      if (!invoked) return error('Codex did not invoke its web-search tool.')
      const results = resultsFromSources(sources, max)
      if (!results.length) return error('Codex returned no linked web-search sources.')
      return { results, ...(answer ? { answer } : {}), method: 'ai-model:codex' }
    } catch (cause) {
      if (signal?.aborted) throw cause
      const message = cause instanceof Error ? cause.message : ''
      return error(
        /not signed in|isolation profile|timed out/i.test(message)
          ? message
          : 'The Codex web-search request failed.',
      )
    }
  }
  if (!['openai', 'gemini', 'anthropic', 'xai', 'custom'].includes(provider)) {
    return error(`Web search is not supported for the current AI provider ${provider}.`)
  }

  const connection = resolveProfileCredential(stored)
  const config = {
    apiKey: connection.apiKey,
    baseUrl: connection.baseUrl,
    model,
    ...(provider === 'custom' && stored.profile?.api
      ? { profile: { api: stored.profile.api } }
      : {}),
  }
  if (provider !== 'custom' && !config.apiKey?.trim())
    return error('The current AI provider has no API key.')
  try {
    const endpoint = getProviderAdapter(provider).resolveEndpoint(config)
    const gemini = endpoint.protocol === 'gemini'
    const anthropic = endpoint.protocol === 'anthropic'
    if (
      !gemini &&
      !anthropic &&
      endpoint.protocol !== 'openai-compatible' &&
      endpoint.protocol !== 'openai-responses'
    ) {
      return error(`Web search is not supported for the current ${endpoint.protocol} endpoint.`)
    }
    const url = gemini
      ? endpointUrl(endpoint.baseUrl, `/models/${encodeURIComponent(model)}:generateContent`)
      : anthropic
        ? endpointUrl(endpoint.baseUrl, '/v1/messages')
        : endpointUrl(endpoint.baseUrl, '/responses')
    const headers: Record<string, string> = {
      'Content-Type': 'application/json',
    }
    if (config.apiKey) {
      if (gemini) headers['x-goog-api-key'] = config.apiKey
      else if (anthropic) headers['x-api-key'] = config.apiKey
      else headers.Authorization = `Bearer ${config.apiKey}`
    }
    if (anthropic) headers['anthropic-version'] = '2023-06-01'
    const body = gemini
      ? { contents: [{ role: 'user', parts: [{ text: query }] }], tools: [{ google_search: {} }] }
      : anthropic
        ? {
            model,
            max_tokens: 2048,
            messages: [{ role: 'user', content: `Search the web for: ${query}` }],
            tools: [{ type: 'web_search_20250305', name: 'web_search', max_uses: 3 }],
          }
        : provider === 'xai'
          ? { model, input: query, tools: [{ type: 'web_search' }] }
          : {
              model,
              input: query,
              tools: [{ type: 'web_search' }],
              tool_choice: { type: 'web_search' },
              include: ['web_search_call.action.sources'],
            }
    const timeout = AbortSignal.timeout(60_000)
    const requestSignal = signal ? AbortSignal.any([signal, timeout]) : timeout
    const response = await fetch(url, {
      method: 'POST',
      headers,
      body: JSON.stringify(body),
      signal: requestSignal,
    })
    if (!response.ok) return error(`The web-search model request failed (HTTP ${response.status}).`)
    const json = asRecord(await response.json())
    let answer = ''
    let sources: unknown[] = []
    if (gemini) {
      const candidate = asRecord((Array.isArray(json.candidates) ? json.candidates : [])[0])
      const content = asRecord(candidate.content)
      answer = (Array.isArray(content.parts) ? content.parts : [])
        .map(asRecord)
        .map((part) => (typeof part.text === 'string' ? part.text : ''))
        .join('\n')
        .trim()
      const grounding = asRecord(candidate.groundingMetadata ?? candidate.grounding_metadata)
      sources = Array.isArray(grounding.groundingChunks)
        ? grounding.groundingChunks
        : Array.isArray(grounding.grounding_chunks)
          ? grounding.grounding_chunks
          : []
    } else if (anthropic) {
      const content = (Array.isArray(json.content) ? json.content : []).map(asRecord)
      answer = content
        .filter((item) => item.type === 'text' && typeof item.text === 'string')
        .map((item) => item.text as string)
        .join('\n')
        .trim()
      const toolResults = content.filter((item) => item.type === 'web_search_tool_result')
      if (!toolResults.length) return error('The model did not invoke its web-search tool.')
      for (const result of toolResults)
        if (Array.isArray(result.content)) sources.push(...result.content)
    } else {
      const output = (Array.isArray(json.output) ? json.output : []).map(asRecord)
      const calls = output.filter((item) => item.type === 'web_search_call')
      if (!calls.length && provider !== 'xai')
        return error('The model did not invoke its web-search tool.')
      for (const call of calls) {
        const action = asRecord(call.action)
        if (Array.isArray(action.sources)) sources.push(...action.sources)
      }
      const parts = output.flatMap((item) =>
        Array.isArray(item.content) ? item.content.map(asRecord) : [],
      )
      answer = parts
        .map((part) => (typeof part.text === 'string' ? part.text : ''))
        .join('\n')
        .trim()
      for (const part of parts)
        if (Array.isArray(part.annotations)) sources.push(...part.annotations)
    }
    const results = resultsFromSources(sources, max)
    if (!results.length) return error('The model returned no linked web-search sources.')
    return { results, ...(answer ? { answer } : {}), method: `ai-model:${provider}` }
  } catch (cause) {
    if (signal?.aborted) throw cause
    return error('The web-search model request failed.')
  }
}
