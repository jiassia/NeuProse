import { RuntimeError } from '../../../../packages/agent-runtime/src/types'
import { fetchWithSsrfGuard } from '../../../../packages/electron-utils/src/safe-remote-url'

const doiPattern = /^10\.\d{4,9}\/[^\s\u0000-\u001f\u007f]+$/i

export function normalizeLiteratureDoi(value: string): string | undefined {
  const doi = value.trim().replace(/^(?:doi:\s*|https:\/\/(?:dx\.)?doi\.org\/)/i, '')
  return doi.length <= 256 && doiPattern.test(doi) && !doi.split('/').some(part => part === '.' || part === '..') ? doi : undefined
}

export function doiPath(doi: string) {
  return doi.split('/').map(encodeURIComponent).join('/')
}

const object = (value: unknown) =>
  value && typeof value === 'object' ? value as Record<string, unknown> : {}
const strings = (value: unknown) =>
  Array.isArray(value) ? value.filter((item): item is string => typeof item === 'string') : []

function workMetadata(value: unknown) {
  const work = object(value)
  const doi = typeof work.DOI === 'string' ? normalizeLiteratureDoi(work.DOI) : undefined
  const title = strings(work.title)[0]?.trim().slice(0, 500)
  if (!doi || !title) return []
  const date = object(work.issued)['date-parts']
  const year = Array.isArray(date) && Array.isArray(date[0]) ? date[0][0] : undefined
  return [{
    doi,
    title,
    authors: (Array.isArray(work.author) ? work.author : []).slice(0, 12).flatMap(value => {
      const author = object(value)
      const name = [author.given, author.family].filter(part => typeof part === 'string').join(' ').trim()
      return name ? [name.slice(0, 160)] : []
    }),
    journal: strings(work['container-title'])[0]?.slice(0, 250),
    year: Number.isInteger(year) ? year : undefined,
    url: 'https://doi.org/' + doiPath(doi),
  }]
}

export async function lookupLiterature(
  input: { doi: string } | { query: string; limit: number },
  signal: AbortSignal,
  request: typeof fetchWithSsrfGuard = fetchWithSsrfGuard,
) {
  const endpoint = new URL('https://api.crossref.org/works')
  if ('doi' in input) endpoint.pathname += '/' + doiPath(input.doi)
  else {
    endpoint.searchParams.set('query.bibliographic', input.query)
    endpoint.searchParams.set('rows', String(input.limit))
    endpoint.searchParams.set('select', 'DOI,title,author,container-title,issued')
  }
  const response = await request(endpoint.href, {
    maxRedirects: 0,
    signal: AbortSignal.any([signal, AbortSignal.timeout(12_000)]),
    headers: { Accept: 'application/json' },
  })
  const base = { source: 'Crossref', evidence: 'metadata_only' }
  if (response?.status === 404 && 'doi' in input) {
    await response.body?.cancel()
    return { ...base, status: 'not_found_in_crossref', works: [] }
  }
  if (!response?.ok || !response.body) {
    await response?.body?.cancel()
    throw new RuntimeError('LITERATURE_UNAVAILABLE', 'Crossref did not return bibliographic records.')
  }
  const reader = response.body.getReader()
  let size = 0
  const chunks: Uint8Array[] = []
  try {
    for (;;) {
      const next = await reader.read()
      if (next.done) break
      size += next.value.length
      if (size > 1_000_000)
        throw new RuntimeError('PAYLOAD_LIMIT', 'Bibliographic response exceeds 1 MB.')
      chunks.push(next.value)
    }
  } finally {
    await reader.cancel().catch(() => undefined)
  }
  const message = object(JSON.parse(Buffer.concat(chunks).toString('utf8'))).message
  const items = object(message).items
  if (!message || (!('doi' in input) && !Array.isArray(items)))
    throw new RuntimeError('LITERATURE_UNAVAILABLE', 'Crossref returned an unexpected response.')
  const works = 'doi' in input
    ? workMetadata(message).filter(work => work.doi.toLowerCase() === input.doi.toLowerCase())
    : (items as unknown[]).slice(0, input.limit).flatMap(workMetadata)
  if ('doi' in input && !works.length)
    throw new RuntimeError('LITERATURE_UNAVAILABLE', 'Crossref did not return a matching DOI record.')
  return { ...base, status: works.length ? 'found' : 'no_candidates', works }
}
