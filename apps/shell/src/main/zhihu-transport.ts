import { isIP } from 'node:net'
import type {
  ZhihuComment, ZhihuFailureCode, ZhihuPage, ZhihuQuota, ZhihuQuotaReport, ZhihuResult, ZhihuSource,
} from '@neuprose/ui/zhihu-knowledge'

export const ZHIHU_ORIGIN = 'https://developer.zhihu.com'
const ROUTES = {
  search: '/api/v1/content/zhihu_search',
  answers: '/api/v1/content/question_answers',
  quota: '/api/v1/quota',
  questions: '/api/v1/user/question_recommendations',
  webSearch: '/api/v1/content/global_search',
  hotList: '/api/v1/content/hot_list',
  myWorks: '/api/v1/user/contents',
  myComments: '/api/v1/user/content_comments',
} as const
export type ZhihuRoute = keyof typeof ROUTES
type Fields = NonNullable<ZhihuSource['fields']>
type JsonValue = Fields[string]
export const zhihuOk = <T>(value: T): ZhihuResult<T> => ({ ok: true, value })
export const zhihuFailure = (code: ZhihuFailureCode, retryAfterSeconds?: number): ZhihuResult<never> => ({
  ok: false, error: { code, ...(retryAfterSeconds !== undefined ? { retryAfterSeconds } : {}) },
})
const MAX_RESPONSE_BYTES = 2 * 1024 * 1024
const officialHosts = new Set(['zhihu.com', 'www.zhihu.com', 'zhuanlan.zhihu.com'])
const object = (value: unknown): Record<string, unknown> | undefined =>
  value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined

const nonNegativeInt = (value: unknown) => typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 ? value : undefined
const digitString = (value: unknown) => typeof value === 'string' && /^(?:0|[1-9]\d{0,18})$/.test(value) ? value : undefined
const idString = (value: unknown) => typeof value === 'string' ? value : nonNegativeInt(value)?.toString()

export function keyword(value: unknown): string | undefined {
  if (typeof value !== 'string' || value.length > 200 || /[\p{Cc}\u2028\u2029]/u.test(value)) return undefined
  return value.trim() || undefined
}

function sourceUrl(value: unknown, officialOnly: boolean): URL | undefined {
  if (typeof value !== 'string' || value.length > 3000 || /[\p{Cc}\s\\]/u.test(value)) return undefined
  try {
    const url = new URL(value)
    if (url.protocol !== 'https:' || url.username || url.password || url.port || !url.hostname.includes('.')
      || isIP(url.hostname) || /\.(?:localhost|local)\.?$/i.test(url.hostname)) return undefined
    if (officialOnly && !officialHosts.has(url.hostname)) return undefined
    return url
  } catch { return undefined }
}

export const zhihuExternalUrl = (value: unknown) => sourceUrl(value, false)?.href

export function ownWorkUrl(value: unknown): string | undefined {
  const url = sourceUrl(value, true)
  if (!url) return undefined
  if (url.hostname === 'zhuanlan.zhihu.com') return /^\/p\/[1-9]\d{0,19}\/?$/.test(url.pathname) ? url.href : undefined
  return /^\/(?:(?:question\/[1-9]\d{0,19}\/)?answer|pin|zvideo)\/[1-9]\d{0,19}\/?$/.test(url.pathname) ? url.href : undefined
}

export function questionUrl(input: unknown, fromAnswer = false): string | undefined {
  const url = sourceUrl(input, true)
  if (!url || url.hostname === 'zhuanlan.zhihu.com') return undefined
  const pattern = fromAnswer ? /^\/question\/([1-9]\d{0,19})(?:\/answer\/[1-9]\d{0,19})?\/?$/ : /^\/question\/([1-9]\d{0,19})\/?$/
  const id = pattern.exec(url.pathname)?.[1]
  return id ? `https://www.zhihu.com/question/${id}` : undefined
}

export function zhihuParams(route: ZhihuRoute, input?: unknown, cursor?: unknown): URLSearchParams | undefined {
  const params = new URLSearchParams()
  if (route === 'quota') return params
  if (route === 'hotList') {
    params.set('Limit', '10')
    return params
  }
  if (route === 'myWorks' || route === 'myComments') {
    const offset = cursor === undefined ? '0' : digitString(cursor)
    if (!offset || BigInt(offset) > 9223372036854775807n) return undefined
    params.set('Offset', offset)
    params.set('Limit', '20')
    if (route === 'myWorks') params.set('ContentType', 'all')
    else {
      const work = ownWorkUrl(input)
      if (!work) return undefined
      params.set('ContentUrl', work)
      params.set('Order', 'score')
    }
    return params
  }
  if (route === 'answers') {
    const question = questionUrl(input)
    const offset = cursor === undefined ? '0' : digitString(cursor)
    if (!question || !offset || BigInt(offset) > 9223372036854775807n) return undefined
    params.set('QuestionUrl', question)
    params.set('Offset', offset)
    params.set('Limit', '20')
    return params
  }
  const query = keyword(input)
  if (!query) return undefined
  params.set('Query', query)
  params.set('Count', '5')
  return params
}

const entities: Record<string, string> = { amp: '&', lt: '<', gt: '>', nbsp: ' ', quot: '"', apos: "'", '#39': "'" }
function safeText(value: unknown, secret: string, limit: number): string | undefined {
  if (typeof value !== 'string') return undefined
  const text = value.split(secret).join('[redacted]')
    .replace(/<(script|style)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, '')
    .replace(/<!--[^]*?-->/g, '').replace(/<\/?[a-z][^>]{0,511}>/gi, '')
    .replace(/&(amp|lt|gt|nbsp|quot|apos|#39);/g, (_, entity: string) => entities[entity]!)
    .replace(/[\p{Cc}\u202a-\u202e\u2066-\u2069]/gu, character => character === '\n' || character === '\t' ? character : '')
    .trim().slice(0, limit)
  return text || undefined
}

const sensitiveField = /authorization|secret|password|cookie|api.?key|access.?token|^token$|^__proto__$|^constructor$|^prototype$/i
function metadata(raw: Record<string, unknown>, omit: readonly string[], secret: string, depth = 0): Fields | undefined {
  const retained: [string, JsonValue][] = []
  for (const [key, value] of Object.entries(raw).slice(0, 35)) {
    if (key.length > 80 || sensitiveField.test(key) || omit.includes(key) || key.includes(secret)) continue
    const normalized = metadataValue(value, secret, depth)
    if (normalized !== undefined) retained.push([key, normalized])
  }
  return retained.length ? Object.fromEntries(retained) : undefined
}

function metadataValue(value: unknown, secret: string, depth: number): JsonValue | undefined {
  if (value === null || typeof value === 'boolean' || (typeof value === 'number' && Number.isFinite(value))) return value
  if (typeof value === 'string') return safeText(value, secret, 600) ?? ''
  if (depth >= 2) return undefined
  if (Array.isArray(value)) return value.slice(0, 15).flatMap(item => {
    const normalized = metadataValue(item, secret, depth + 1)
    return normalized === undefined ? [] : [normalized]
  })
  const row = object(value)
  return row ? metadata(row, [], secret, depth + 1) : undefined
}

function reportedUrl(value: unknown, officialOnly: boolean, secret: string): string | undefined {
  if (typeof value !== 'string' || value.includes(secret)) return undefined
  return sourceUrl(value, officialOnly)?.href
}

function comment(value: unknown, secret: string): ZhihuComment | undefined {
  const row = object(value)
  if (!row) return undefined
  const excerpt = safeText(row.Content, secret, 1800)
  if (!excerpt) return undefined
  const author = safeText(row.AuthorName, secret, 160)
  const id = safeText(idString(row.ID), secret, 150)
  const url = reportedUrl(row.Url, true, secret)
  const fields = metadata(row, ['ID', 'AuthorName', 'Url', 'Content'], secret)
  return { excerpt, ...(author ? { author } : {}), ...(id ? { id } : {}), ...(url ? { url } : {}), ...(fields ? { fields } : {}) }
}

function source(value: unknown, route: ZhihuRoute, fetchedAt: string, secret: string, requestQuestion?: string): ZhihuSource | undefined {
  const row = object(value)
  if (!row) return undefined
  const title = safeText(row.Title, secret, 400)
  const url = reportedUrl(row.Url, route !== 'webSearch', secret)
  const excerpt = safeText(row.ContentText ?? row.Summary, secret, 4000)
  const rawType = safeText(row.ContentType ?? row.Type, secret, 80)
  const questionTitle = safeText(row.QuestionTitle, secret, 400)
  const question = questionUrl(reportedUrl(row.QuestionUrl, true, secret)) ?? questionUrl(url, true) ?? requestQuestion
  const kind = rawType?.toLowerCase() ?? (route === 'questions' || questionUrl(url) ? 'question' : 'unknown')
  const id = safeText(idString(row.ContentID ?? row.ContentToken), secret, 150)
  const author = safeText(row.AuthorName, secret, 160)
  const selectedComments = Array.isArray(row.CommentInfoList)
    ? row.CommentInfoList.slice(0, 8).flatMap(entry => comment(entry, secret) ?? []) : []
  if (!title && !url && !excerpt && !id && !selectedComments.length) return undefined
  const fields = metadata(row, ['Title', 'Url', 'QuestionUrl', 'QuestionTitle', 'ContentText', 'Summary', 'ContentType', 'Type',
    'ContentID', 'ContentToken', 'AuthorName', 'CommentInfoList'], secret)
  return { provider: 'zhihu', kind, coverage: excerpt ? 'summary' : selectedComments.length ? 'selected-comments' : 'unknown', fetchedAt,
    ...(title ? { title } : {}), ...(id ? { id } : {}), ...(url ? { url } : {}), ...(question ? { questionUrl: question } : {}),
    ...(questionTitle ? { questionTitle } : {}),
    ...(excerpt ? { excerpt } : {}), ...(author ? { author } : {}), ...(selectedComments.length ? { selectedComments } : {}),
    ...(fields ? { fields } : {}) }
}

function ownComments(data: unknown[], fetchedAt: string, params: URLSearchParams, secret: string): ZhihuSource[] {
  const workUrl = reportedUrl(params.get('ContentUrl'), true, secret)
  return data.slice(0, 20).flatMap(entry => {
    const group = object(entry)
    if (!group) return []
    const children = Array.isArray(group.Children) ? group.Children.slice(0, 5) : []
    return [group.Comment, ...children].flatMap((entry, index) => {
      const row = object(entry)
      const content = row && comment(row, secret)
      if (!row || !content) return []
      const createdAt = nonNegativeInt(row.CreatedAt)
      const rootId = index > 0 ? safeText(idString(row.RootID ?? object(group.Comment)?.ID), secret, 150) : undefined
      return [{
        provider: 'zhihu' as const, kind: 'own-comment', coverage: 'own-comments' as const, fetchedAt,
        ...(workUrl ? { url: workUrl } : {}), ...(content.id ? { id: content.id } : {}),
        ...(content.author ? { author: content.author } : {}), ...(content.excerpt ? { excerpt: content.excerpt } : {}),
        fields: { relation: index === 0 ? 'comment' : 'returned-reply', ...(rootId ? { rootId } : {}),
          ...(createdAt !== undefined ? { createdAt } : {}) },
      }]
    })
  }).slice(0, 60)
}

function page(data: unknown, route: ZhihuRoute, fetchedAt: string, params: URLSearchParams, secret: string): ZhihuResult<ZhihuPage> {
  const row = object(data)
  if (!row || !Array.isArray(row.Items)) return zhihuFailure('invalidResponse')
  const items = route === 'myComments' ? ownComments(row.Items, fetchedAt, params, secret)
    : row.Items.slice(0, 30).flatMap(entry => source(entry, route, fetchedAt, secret, params.get('QuestionUrl') ?? undefined) ?? [])
  const fields = metadata(row, ['Items'], secret)
  const paging = object(row.Paging)
  const paginated = route === 'answers' || route === 'myWorks' || route === 'myComments'
  const complete = paginated ? paging?.IsEnd === true : row.HasMore !== true
  const nextOffset = nonNegativeInt(paging?.NextOffset)
  const offset = nextOffset === undefined ? digitString(paging?.NextOffset) : String(nextOffset)
  const nextCursor = paginated && paging?.IsEnd === false && offset
    && BigInt(offset) > BigInt(params.get('Offset') ?? 0) && BigInt(offset) <= 9223372036854775807n ? offset : undefined
  return zhihuOk({ items, complete, fetchedAt, ...(nextCursor ? { nextCursor } : {}), ...(fields ? { fields } : {}) })
}

function quota(data: unknown, checkedAt: string, secret: string): ZhihuResult<ZhihuQuotaReport> {
  if (!Array.isArray(data)) return zhihuFailure('invalidResponse')
  const items: ZhihuQuota[] = []
  for (const entry of data.slice(0, 40)) {
    const row = object(entry)
    const id = safeText(row?.APIID, secret, 80)
    if (!row || !id || !/^[a-z0-9_]+$/.test(id) || items.some(item => item.id === id)) continue
    const name = safeText(row.APIName, secret, 120)
    const total = nonNegativeInt(row.TotalQuota), used = nonNegativeInt(row.TotalUsed), remaining = nonNegativeInt(row.RemainingQuota)
    items.push({ id, ...(name ? { name } : {}), ...(total !== undefined ? { total } : {}),
      ...(used !== undefined ? { used } : {}), ...(remaining !== undefined ? { remaining } : {}) })
  }
  return zhihuOk({ items, checkedAt })
}

/** Size-capped, strict UTF-8 JSON read; unsafe integers keep their exact digits as strings. */
export async function jsonBody(response: Response): Promise<unknown> {
  if (!response.body || Number(response.headers.get('content-length') ?? 0) > MAX_RESPONSE_BYTES) {
    await response.body?.cancel().catch(() => undefined)
    return undefined
  }
  const reader = response.body.getReader()
  const decoder = new TextDecoder('utf-8', { fatal: true })
  let text = '', size = 0
  try {
    for (;;) {
      const part = await reader.read()
      if (part.done) break
      size += part.value.byteLength
      if (size > MAX_RESPONSE_BYTES) return undefined
      text += decoder.decode(part.value, { stream: true })
    }
    return JSON.parse(text + decoder.decode(), (_key, value: unknown, context?: { source?: string }) => {
      if (typeof value === 'number' && Number.isInteger(value) && !Number.isSafeInteger(value))
        return context?.source && /^-?\d+$/.test(context.source) ? context.source : undefined
      return value
    }) as unknown
  } catch { return undefined }
  finally { await reader.cancel().catch(() => undefined); reader.releaseLock() }
}

function retryAfter(headers: Headers, now: number): number | undefined {
  const raw = headers.get('retry-after')
  if (!raw) return undefined
  const value = /^\d+$/.test(raw) ? Number(raw) : Math.ceil((Date.parse(raw) - now) / 1000)
  return Number.isSafeInteger(value) && value >= 0 ? value : undefined
}

export function createZhihuTransport(fetcher: typeof fetch, now: () => number = Date.now) {
  async function read(route: ZhihuRoute, params: URLSearchParams, secret: string, signal: AbortSignal) {
    const url = new URL(ROUTES[route], ZHIHU_ORIGIN)
    url.search = params.toString()
    const timeout = AbortSignal.timeout(12_000)
    const deadline = AbortSignal.any([signal, timeout])
    const stopped = () => signal.aborted ? zhihuFailure('cancelled') : timeout.aborted ? zhihuFailure('timeout') : undefined
    try {
      const response = await fetcher(url, { method: 'GET', redirect: 'manual', credentials: 'omit', cache: 'no-store', signal: deadline,
        headers: { Authorization: `Bearer ${secret}`, 'X-Request-Timestamp': String(Math.floor(now() / 1000)), 'Content-Type': 'application/json' } })
      const status = response.status
      if (!response.ok) {
        await response.body?.cancel().catch(() => undefined)
        const code = status === 400 ? 'invalidInput' : status === 401 ? 'auth' : status === 403 ? 'permission'
          : status === 429 ? 'rateLimited' : 'unavailable'
        return stopped() ?? zhihuFailure(code, status === 429 ? retryAfter(response.headers, now()) : undefined)
      }
      if (response.redirected || response.type === 'opaqueredirect' || (response.url && new URL(response.url).origin !== ZHIHU_ORIGIN)) {
        await response.body?.cancel().catch(() => undefined)
        return zhihuFailure('unavailable')
      }
      const envelope = object(await jsonBody(response))
      const cancellation = stopped()
      if (cancellation) return cancellation
      if (!envelope || typeof envelope.Code !== 'number') return zhihuFailure('invalidResponse')
      if (envelope.Code !== 0) {
        const code = envelope.Code === 10001 ? 'invalidInput' : envelope.Code === 20001 ? (route === 'myComments' ? 'permission' : 'auth') : envelope.Code === 30001
          ? 'rateLimited' : envelope.Code === 30002 ? 'quotaExceeded' : envelope.Code === 30003 ? 'permission' : 'unavailable'
        return zhihuFailure(code, code === 'rateLimited' ? retryAfter(response.headers, now()) : undefined)
      }
      return zhihuOk({ data: envelope.Data, at: new Date(now()).toISOString() })
    } catch { return stopped() ?? zhihuFailure('offline') }
  }
  return {
    async page(route: Exclude<ZhihuRoute, 'quota'>, params: URLSearchParams, secret: string, signal: AbortSignal) {
      const result = await read(route, params, secret, signal)
      return result.ok ? page(result.value.data, route, result.value.at, params, secret) : result
    },
    async quota(secret: string, signal: AbortSignal) {
      const result = await read('quota', new URLSearchParams(), secret, signal)
      return result.ok ? quota(result.value.data, result.value.at, secret) : result
    },
  }
}
