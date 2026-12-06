import { randomBytes, randomUUID } from 'node:crypto'
import { mkdirSync, readFileSync, renameSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http'
import { dirname, join } from 'node:path'
import type {
  ZhihuAccountStatus, ZhihuContentType, ZhihuCreation, ZhihuFollowee, ZhihuGender, ZhihuListError,
  ZhihuListResult, ZhihuLoginError, ZhihuLoginResult, ZhihuProfile,
} from '../shared/zhihu-account'
import type { McpSecureStorage } from './agent-mcp-credentials'
import { callbackPage, type CallbackPageCopy } from './zhihu-oauth-page'
import { jsonBody, ZHIHU_ORIGIN } from './zhihu-transport'

/** OAuth app registration. Injected at build time and/or read from env; never sent to a renderer. */
export interface ZhihuOAuthConfig {
  appId: string
  appKey: string
  redirectUri: string
  accessSecret: string
}

interface LoopbackTarget { port: number; path: string; redirectUri: string }
interface ResolvedConfig { appId: string; appKey: string; target: LoopbackTarget }
interface Session { token: string; expiresAt: number; profile: ZhihuProfile }

const LOGIN_TIMEOUT_MS = 5 * 60_000
const EXCHANGE_TIMEOUT_MS = 15_000
const LIST_TIMEOUT_MS = 12_000
const MAX_EXPIRES_SECONDS = 30 * 24 * 3600
const printable = (value: unknown, max: number): string | undefined => {
  if (typeof value !== 'string') return undefined
  const trimmed = value.trim()
  return trimmed && trimmed.length <= max && /^[!-~]+$/.test(trimmed) ? trimmed : undefined
}

function loopbackTarget(value: unknown): LoopbackTarget | undefined {
  if (typeof value !== 'string' || value.length > 512) return undefined
  try {
    const url = new URL(value)
    const port = Number(url.port)
    if (url.protocol !== 'http:' || url.hostname !== '127.0.0.1' || !Number.isInteger(port) || port < 1024 || port > 65535
      || url.username || url.password || url.search || url.hash || !url.pathname.startsWith('/')) return undefined
    return { port, path: url.pathname, redirectUri: value }
  } catch { return undefined }
}

/**
 * Resolves the OAuth app config. In e2e runs (NEUPROSE_E2E=1) env vars win over the build-injected
 * values; an env var that is present but empty deliberately clears the injected value. Other runs use
 * the build-injected values only (build-time env is already folded in by electron.vite.config.ts).
 */
export function resolveZhihuOAuthConfig(env: NodeJS.ProcessEnv, injected: Partial<ZhihuOAuthConfig> | undefined) {
  const e2e = env.NEUPROSE_E2E === '1'
  const pick = (name: string, fallback: unknown) => e2e && env[name] !== undefined ? env[name] : fallback
  const appId = printable(pick('NEUPROSE_ZHIHU_OAUTH_APP_ID', injected?.appId), 256)
  const appKey = printable(pick('NEUPROSE_ZHIHU_OAUTH_APP_KEY', injected?.appKey), 1024)
  const target = loopbackTarget(pick('NEUPROSE_ZHIHU_OAUTH_REDIRECT_URI', injected?.redirectUri))
  const accessSecret = printable(pick('NEUPROSE_ZHIHU_ACCESS_SECRET', injected?.accessSecret), 4096)
  const oauth: ResolvedConfig | undefined = appId && appKey && target ? { appId, appKey, target } : undefined
  return { oauth, accessSecret }
}

/** Endpoint origins. Overrides are honoured only in e2e runs so tests can point at a local fixture. */
export function zhihuAccountBases(env: NodeJS.ProcessEnv) {
  const e2e = env.NEUPROSE_E2E === '1'
  const pick = (name: string, fallback: string) => {
    const raw = e2e ? env[name] : undefined
    if (!raw) return fallback
    try {
      const url = new URL(raw)
      return url.protocol === 'http:' || url.protocol === 'https:' ? url.origin : fallback
    } catch { return fallback }
  }
  return {
    oauth: pick('NEUPROSE_ZHIHU_OAUTH_BASE', 'https://openapi.zhihu.com'),
    openapi: pick('NEUPROSE_ZHIHU_OPENAPI_BASE', 'https://openapi.zhihu.com'),
    developer: pick('NEUPROSE_ZHIHU_DEVELOPER_BASE', ZHIHU_ORIGIN),
  }
}

const object = (value: unknown): Record<string, unknown> | undefined =>
  value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined

const entities: Record<string, string> = { amp: '&', lt: '<', gt: '>', nbsp: ' ', quot: '"', apos: "'", '#39': "'" }
function plain(value: unknown, limit: number, forbidden: readonly string[] = []): string {
  if (typeof value !== 'string') return ''
  if (forbidden.some(secret => secret && value.includes(secret))) return ''
  return value
    .replace(/<(script|style)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, '')
    .replace(/<br\s*\/?>/gi, '\n').replace(/<\/?[a-z][^>]{0,511}>/gi, '')
    .replace(/&(amp|lt|gt|nbsp|quot|apos|#39);/g, (_, entity: string) => entities[entity]!)
    .replace(/[\p{Cc}\u202a-\u202e\u2066-\u2069]/gu, ch => ch === '\n' ? ch : '')
    .replace(/\n{3,}/g, '\n\n')
    .trim().slice(0, limit)
}

const count = (value: unknown): number | undefined => {
  const number = typeof value === 'string' && /^\d{1,15}$/.test(value) ? Number(value) : value
  return typeof number === 'number' && Number.isSafeInteger(number) && number >= 0 ? number : undefined
}

function httpsUrl(value: unknown, hosts: (host: string) => boolean, upgrade = false): URL | undefined {
  if (typeof value !== 'string' || value.length > 2048 || /[\s\\\p{Cc}]/u.test(value)) return undefined
  try {
    const url = new URL(value.replace(/\{size\}/g, 'l'))
    if (upgrade && url.protocol === 'http:') url.protocol = 'https:'
    if (url.protocol !== 'https:' || url.username || url.password || url.port || !hosts(url.hostname.toLowerCase())) return undefined
    return url
  } catch { return undefined }
}
const zhimgOrZhihu = (host: string) => host === 'zhimg.com' || host.endsWith('.zhimg.com') || host === 'zhihu.com' || host.endsWith('.zhihu.com')
const zhihuSite = (host: string) => host === 'www.zhihu.com' || host === 'zhihu.com' || host === 'zhuanlan.zhihu.com'

/** Avatars are rendered by the shell renderer, so only Zhihu's own https image hosts pass. */
export const zhihuAvatarUrl = (value: unknown) => httpsUrl(value, zhimgOrZhihu, true)?.href
/** Pages opened in the system browser from the account page: Zhihu's public site only. */
export const zhihuSiteUrl = (value: unknown) => httpsUrl(value, zhihuSite)?.href

function peopleUrl(value: unknown): string | undefined {
  const url = httpsUrl(value, zhihuSite)
  return url && /^\/people\/[^/]{1,128}\/?$/.test(url.pathname) ? url.href : undefined
}
const peopleFromToken = (token: unknown) =>
  typeof token === 'string' && /^[A-Za-z0-9_.-]{1,128}$/.test(token) ? `https://www.zhihu.com/people/${token}` : undefined

function genderOf(value: unknown, numeric: 'followee' | 'none' = 'none'): ZhihuGender {
  if (value === 'male' || value === 'female') return value
  if (numeric === 'followee') return value === 2 ? 'male' : value === 1 ? 'female' : 'unknown'
  return 'unknown'
}

export function normalizeZhihuProfile(raw: unknown, forbidden: readonly string[]): ZhihuProfile | undefined {
  const top = object(raw)
  const row = top && (top.hash_id !== undefined || top.uid !== undefined) ? top : object(top?.data)
  if (!row) return undefined
  const uid = typeof row.uid === 'string' && /^\d{1,20}$/.test(row.uid) ? row.uid
    : typeof row.uid === 'number' && Number.isSafeInteger(row.uid) && row.uid >= 0 ? String(row.uid) : ''
  const hashId = typeof row.hash_id === 'string' && /^[A-Za-z0-9_-]{1,128}$/.test(row.hash_id) ? row.hash_id : ''
  if (!uid && !hashId) return undefined
  const email = plain(row.email, 254, forbidden)
  const phone = plain(row.phone_no || row.phone, 40, forbidden)
  const avatar = zhihuAvatarUrl(row.avatar_path ?? row.avatar_url)
  const homepage = peopleUrl(row.url) ?? (hashId ? `https://www.zhihu.com/people/${hashId}` : undefined)
  return {
    uid, hashId,
    fullname: plain(row.fullname ?? row.name, 120, forbidden) || '知乎用户',
    gender: genderOf(row.gender),
    headline: plain(row.headline, 300, forbidden),
    description: plain(row.description, 4000, forbidden),
    ...(avatar ? { avatar } : {}), ...(homepage ? { homepage } : {}),
    ...(email ? { email } : {}), ...(phone ? { phone } : {}),
  }
}

function followee(raw: unknown, forbidden: readonly string[]): ZhihuFollowee | undefined {
  const row = object(raw)
  if (!row) return undefined
  const name = plain(row.Fullname, 120, forbidden)
  if (!name) return undefined
  const urlToken = typeof row.UrlToken === 'string' && /^[A-Za-z0-9_.-]{1,128}$/.test(row.UrlToken) ? row.UrlToken : undefined
  const url = zhihuSiteUrl(row.Url) ?? peopleFromToken(urlToken)
  const avatar = zhihuAvatarUrl(row.AvatarUrl)
  const followers = count(row.FollowerCount)
  return { name, headline: plain(row.Headline, 300, forbidden), gender: genderOf(row.Gender, 'followee'),
    ...(urlToken ? { urlToken } : {}), ...(url ? { url } : {}), ...(avatar ? { avatar } : {}),
    ...(followers !== undefined ? { followers } : {}) }
}

const CONTENT_TYPES = new Set<ZhihuContentType>(['answer', 'article', 'pin', 'zvideo', 'question'])
function creation(raw: unknown, forbidden: readonly string[]): ZhihuCreation | undefined {
  const row = object(raw)
  if (!row) return undefined
  const kind = typeof row.ContentType === 'string' ? row.ContentType.toLowerCase() as ZhihuContentType : 'other'
  const title = plain(row.Title, 400, forbidden)
  const summary = plain(row.Summary, 1200, forbidden)
  const url = zhihuSiteUrl(row.Url)
  if (!title && !summary && !url) return undefined
  const createdAt = count(row.CreatedAt), likes = count(row.LikeCount), comments = count(row.CommentCount), favorites = count(row.FavoriteCount)
  return { type: CONTENT_TYPES.has(kind) ? kind : 'other', title, summary, ...(url ? { url } : {}),
    ...(createdAt !== undefined ? { createdAt } : {}), ...(likes !== undefined ? { likes } : {}),
    ...(comments !== undefined ? { comments } : {}), ...(favorites !== undefined ? { favorites } : {}) }
}

function secureAvailable(storage: McpSecureStorage): boolean {
  try { return storage.isEncryptionAvailable() && storage.getSelectedStorageBackend?.() !== 'basic_text' }
  catch { return false }
}

type Failure = { error: ZhihuLoginError; detail?: string }
type Callback = { code: string; res: ServerResponse } | { denied: true; res: ServerResponse }

const PAGE_COPY: Record<'ok' | ZhihuLoginError | 'state' | 'used', CallbackPageCopy> = {
  ok: { ok: true, zh: '登录成功，可以返回 NeuProse 了', en: 'Signed in. You can return to NeuProse.' },
  denied: { ok: false, zh: '你已取消知乎授权', en: 'Zhihu authorization was cancelled.' },
  exchange: { ok: false, zh: '知乎未能签发登录凭证', en: 'Zhihu did not issue a sign-in token.' },
  profile: { ok: false, zh: '无法读取知乎账号资料', en: 'Couldn’t read your Zhihu profile.' },
  network: { ok: false, zh: '无法连接知乎', en: 'Couldn’t reach Zhihu.' },
  cancelled: { ok: false, zh: '登录已在 NeuProse 中取消', en: 'Sign-in was cancelled in NeuProse.' },
  timeout: { ok: false, zh: '登录请求已超时', en: 'This sign-in request timed out.' },
  state: { ok: false, zh: '登录请求校验失败', en: 'This sign-in request could not be verified.',
    hintZh: '请回到 NeuProse 重新发起登录。', hintEn: 'Start the sign-in again from NeuProse.' },
  used: { ok: false, zh: '此登录链接已失效', en: 'This sign-in link is no longer valid.' },
  notConfigured: { ok: false, zh: '知乎登录未配置', en: 'Zhihu sign-in is not configured.' },
  portInUse: { ok: false, zh: '登录失败', en: 'Sign-in failed.' },
  listenFailed: { ok: false, zh: '登录失败', en: 'Sign-in failed.' },
  browser: { ok: false, zh: '登录失败', en: 'Sign-in failed.' },
}

function sendPage(res: ServerResponse, status: number, key: keyof typeof PAGE_COPY): void {
  if (res.writableEnded || res.destroyed) return
  const { html, csp } = callbackPage(PAGE_COPY[key])
  res.writeHead(status, {
    'Content-Type': 'text/html; charset=utf-8', 'Content-Security-Policy': csp, 'Cache-Control': 'no-store',
    'Referrer-Policy': 'no-referrer', 'X-Content-Type-Options': 'nosniff', Connection: 'close',
  })
  res.end(html)
}

export function createZhihuAccount(options: {
  userData: string
  secureStorage: McpSecureStorage
  config: ReturnType<typeof resolveZhihuOAuthConfig>
  bases: ReturnType<typeof zhihuAccountBases>
  /** Saved Access Secret from Settings → External Knowledge (main-only). */
  savedAccessSecret(): string | undefined
  openExternal(url: string): Promise<void>
  focusApp(): void
  onChanged(status: ZhihuAccountStatus): void
  fetcher?: typeof fetch
  now?: () => number
}) {
  const now = options.now ?? Date.now
  const fetcher = options.fetcher ?? fetch
  const { oauth } = options.config
  const path = join(options.userData, 'zhihu-account', 'session.v1.json')
  let ready = false, closed = false
  let session: Session | undefined
  let expiredProfile: ZhihuProfile | undefined
  let persisted = false
  let expiryTimer: ReturnType<typeof setTimeout> | undefined
  let attempt: { id: string; promise: Promise<ZhihuLoginResult>; abort: AbortController } | undefined

  const accessSecret = () => options.config.accessSecret ?? options.savedAccessSecret()
  const forbidden = () => [session?.token ?? '', accessSecret() ?? '', oauth?.appKey ?? '']

  function readSession(): void {
    const stat = statSync(path, { throwIfNoEntry: false })
    if (!stat) return
    if (!stat.isFile() || stat.size > 64 * 1024 || !secureAvailable(options.secureStorage)) return
    const raw = JSON.parse(readFileSync(path, 'utf8')) as { version?: unknown; ciphertext?: unknown }
    if (raw.version !== 1 || typeof raw.ciphertext !== 'string') return
    const record = JSON.parse(options.secureStorage.decryptString(Buffer.from(raw.ciphertext, 'base64'))) as Partial<Session>
    const profile = normalizeZhihuProfile(object(record.profile) && {
      uid: record.profile!.uid, hash_id: record.profile!.hashId, fullname: record.profile!.fullname, gender: record.profile!.gender,
      headline: record.profile!.headline, description: record.profile!.description, avatar_path: record.profile!.avatar,
      url: record.profile!.homepage, email: record.profile!.email, phone_no: record.profile!.phone,
    }, [])
    const expiresAt = typeof record.expiresAt === 'number' && Number.isFinite(record.expiresAt) ? record.expiresAt : 0
    if (!profile) return
    persisted = true
    const token = printable(record.token, 4096)
    if (token && expiresAt > now()) { session = { token, expiresAt, profile }; schedule() }
    else expiredProfile = profile
  }

  function load(): void {
    if (ready) return
    ready = true
    try { readSession() } catch { session = undefined; expiredProfile = undefined }
  }

  function writeSession(record: Session): boolean {
    if (!secureAvailable(options.secureStorage)) { persisted = false; rmSync(path, { force: true }); return false }
    const ciphertext = options.secureStorage.encryptString(JSON.stringify(record)).toString('base64')
    mkdirSync(dirname(path), { recursive: true, mode: 0o700 })
    const temporary = `${path}.${randomUUID()}.tmp`
    try {
      writeFileSync(temporary, JSON.stringify({ version: 1, ciphertext }), { flag: 'wx', mode: 0o600, flush: true })
      renameSync(temporary, path)
      persisted = true
      return true
    } finally { rmSync(temporary, { force: true }) }
  }

  function schedule(): void {
    if (expiryTimer) clearTimeout(expiryTimer)
    expiryTimer = undefined
    if (!session) return
    const delay = Math.min(Math.max(0, session.expiresAt - now()) + 250, 2 ** 31 - 1)
    expiryTimer = setTimeout(() => {
      if (!session) return
      if (now() >= session.expiresAt) { expire(); emit() } else schedule()
    }, delay)
    expiryTimer.unref?.()
  }

  /** Drops the token (memory and disk) but keeps the profile so the UI can offer 「重新登录」. */
  function expire(): void {
    if (!session) return
    const { profile } = session
    session = undefined
    expiredProfile = profile
    schedule()
    try { if (persisted) writeSession({ token: '', expiresAt: 0, profile }) } catch { rmSync(path, { force: true }) }
  }

  function checkExpiry(): boolean {
    load()
    if (session && now() >= session.expiresAt) { expire(); return true }
    return false
  }

  function status(): ZhihuAccountStatus {
    if (checkExpiry()) queueMicrotask(emit)
    const lists = accessSecret() ? 'available' : 'needsSecret'
    const storage = session || expiredProfile ? (persisted ? 'system' : 'memory') : 'none'
    if (!oauth) return { state: 'notConfigured', loggedIn: false, lists, storage: 'none' }
    if (attempt) return { state: 'pending', loggedIn: !!session, lists, storage,
      ...(session ? { expiresAt: session.expiresAt, profile: session.profile } : {}) }
    if (session) return { state: 'loggedIn', loggedIn: true, expiresAt: session.expiresAt, profile: session.profile, lists, storage }
    if (expiredProfile) return { state: 'expired', loggedIn: false, profile: expiredProfile, lists, storage }
    return { state: 'loggedOut', loggedIn: false, lists, storage }
  }

  const emit = () => { if (!closed) options.onChanged(status()) }

  function listen(server: Server, port: number): Promise<Failure | undefined> {
    return new Promise(resolve => {
      const onError = (error: NodeJS.ErrnoException) => {
        resolve({ error: error.code === 'EADDRINUSE' || error.code === 'EACCES' ? 'portInUse' : 'listenFailed', detail: String(port) })
      }
      server.once('error', onError)
      server.listen({ host: '127.0.0.1', port, exclusive: true }, () => {
        server.off('error', onError)
        resolve(undefined)
      })
    })
  }

  async function exchange(config: ResolvedConfig, code: string, signal: AbortSignal): Promise<Session | Failure> {
    const deadline = AbortSignal.any([signal, AbortSignal.timeout(EXCHANGE_TIMEOUT_MS)])
    let token: string | undefined, expiresIn = 3600
    try {
      const response = await fetcher(new URL('/access_token', options.bases.openapi), {
        method: 'POST', redirect: 'manual', credentials: 'omit', cache: 'no-store', signal: deadline,
        headers: { 'Content-Type': 'application/x-www-form-urlencoded', Accept: 'application/json' },
        body: new URLSearchParams({ app_id: config.appId, app_key: config.appKey, grant_type: 'authorization_code',
          redirect_uri: config.target.redirectUri, code }).toString(),
      })
      const body = object(await jsonBody(response))
      const payload = body && typeof body.access_token === 'string' ? body : object(body?.data)
      token = printable(payload?.access_token, 4096)
      if (!token) {
        const code = typeof body?.code === 'number' && Number.isSafeInteger(body.code) ? String(body.code)
          : !response.ok ? `HTTP ${response.status}` : undefined
        return { error: 'exchange', ...(code ? { detail: code } : {}) }
      }
      const seconds = count(payload?.expires_in)
      if (seconds !== undefined && seconds > 0) expiresIn = Math.min(seconds, MAX_EXPIRES_SECONDS)
    } catch { return { error: signal.aborted ? 'cancelled' : 'network' } }
    const issuedAt = now()
    try {
      const response = await fetcher(new URL('/user', options.bases.openapi), {
        method: 'GET', redirect: 'manual', credentials: 'omit', cache: 'no-store', signal: deadline,
        headers: { Authorization: `Bearer ${token}`, Accept: 'application/json' },
      })
      if (!response.ok) {
        await response.body?.cancel().catch(() => undefined)
        return { error: 'profile', detail: `HTTP ${response.status}` }
      }
      const profile = normalizeZhihuProfile(await jsonBody(response), [token, config.appKey, accessSecret() ?? ''])
      if (!profile) return { error: 'profile' }
      return { token, expiresAt: issuedAt + expiresIn * 1000, profile }
    } catch { return { error: signal.aborted ? 'cancelled' : 'network' } }
  }

  async function run(config: ResolvedConfig, abort: AbortController): Promise<Session | Failure> {
    const { target } = config
    const state = randomBytes(16).toString('base64url')
    let consumed = false
    let deliver!: (value: Callback) => void
    const callback = new Promise<Callback>(resolve => { deliver = resolve })
    const server = createServer((req: IncomingMessage, res: ServerResponse) => {
      const host = req.headers.host
      if (host !== `127.0.0.1:${target.port}`) { res.writeHead(421, { Connection: 'close' }).end(); return }
      let url: URL
      try { url = new URL(req.url ?? '/', `http://127.0.0.1:${target.port}`) }
      catch { res.writeHead(400, { Connection: 'close' }).end(); return }
      if (url.pathname !== target.path) { res.writeHead(404, { Connection: 'close' }).end(); return }
      if (req.method !== 'GET') { res.writeHead(405, { Allow: 'GET', Connection: 'close' }).end(); return }
      if (consumed) { sendPage(res, 410, 'used'); return }
      const returned = url.searchParams.get('state')
      if (returned !== null && returned !== state) { sendPage(res, 400, 'state'); return }
      if (url.searchParams.has('error')) { consumed = true; deliver({ denied: true, res }); return }
      const code = printable(url.searchParams.get('authorization_code') ?? url.searchParams.get('code'), 2048)
      if (!code) { sendPage(res, 400, 'state'); return }
      consumed = true
      deliver({ code, res })
    })
    server.requestTimeout = 30_000
    server.headersTimeout = 10_000
    let pageRes: ServerResponse | undefined
    let outcome: Session | Failure = { error: 'cancelled' }
    try {
      const failure = await listen(server, target.port)
      if (failure) return (outcome = failure)
      const authorize = new URL('/authorize', options.bases.oauth)
      authorize.search = new URLSearchParams({ redirect_uri: target.redirectUri, app_id: config.appId,
        response_type: 'code', state }).toString()
      try { await options.openExternal(authorize.href) }
      catch { return (outcome = { error: 'browser' }) }
      let timer: ReturnType<typeof setTimeout> | undefined
      const stopped = new Promise<Failure>(resolve => {
        timer = setTimeout(() => resolve({ error: 'timeout' }), LOGIN_TIMEOUT_MS)
        // A cancel/logout while listen() or openExternal() was pending already fired 'abort'.
        if (abort.signal.aborted) resolve({ error: 'cancelled' })
        abort.signal.addEventListener('abort', () => resolve({ error: 'cancelled' }), { once: true })
      })
      const first = await Promise.race([callback, stopped]).finally(() => clearTimeout(timer))
      if ('error' in first) return (outcome = first)
      pageRes = first.res
      if ('denied' in first) return (outcome = { error: 'denied' })
      outcome = await exchange(config, first.code, abort.signal)
      return outcome
    } finally {
      if (pageRes) sendPage(pageRes, 'error' in outcome ? 400 : 200, 'error' in outcome ? outcome.error : 'ok')
      server.close()
      setTimeout(() => server.closeAllConnections(), 1500).unref?.()
      if (pageRes) options.focusApp()
    }
  }

  function clearAttempt(id: string): void {
    if (attempt?.id === id) attempt = undefined
  }

  function login(): Promise<ZhihuLoginResult> {
    load()
    if (closed || !oauth) return Promise.resolve({ ok: false, error: 'notConfigured', status: status() })
    if (attempt) return attempt.promise
    const abort = new AbortController()
    const id = randomUUID()
    const promise = (async (): Promise<ZhihuLoginResult> => {
      let outcome = await run(oauth, abort).catch((): Failure => ({ error: 'network' }))
      clearAttempt(id)
      // logout()/close() during the final exchange step must not resurrect a session.
      if ((abort.signal.aborted || closed) && !('error' in outcome)) outcome = { error: 'cancelled' }
      if ('error' in outcome) {
        emit()
        return { ok: false, error: outcome.error, ...(outcome.detail ? { detail: outcome.detail } : {}), status: status() }
      }
      session = outcome
      expiredProfile = undefined
      try { writeSession(outcome) } catch { persisted = false; rmSync(path, { force: true }) }
      schedule()
      emit()
      return { ok: true, status: status() }
    })()
    attempt = { id, promise, abort }
    emit()
    return promise
  }

  function cancel(): ZhihuAccountStatus {
    attempt?.abort.abort()
    return status()
  }

  function logout(): ZhihuAccountStatus {
    load()
    attempt?.abort.abort()
    session = undefined
    expiredProfile = undefined
    persisted = false
    schedule()
    try { rmSync(path, { force: true }) } catch { /* the next write replaces it */ }
    emit()
    return status()
  }

  async function list<T>(route: '/api/v1/user/followees' | '/api/v1/user/contents', query: unknown,
    map: (raw: unknown, forbidden: readonly string[]) => T | undefined): Promise<ZhihuListResult<T>> {
    if (checkExpiry()) emit()
    if (!oauth) return { ok: false, error: 'loggedOut' }
    const current = session
    if (!current) return { ok: false, error: expiredProfile ? 'expired' : 'loggedOut' }
    const secret = accessSecret()
    if (!secret) return { ok: false, error: 'needsSecret' }
    const input = object(query) ?? {}
    const offset = input.offset === undefined ? 0 : input.offset
    const limit = input.limit === undefined ? 20 : input.limit
    if (typeof offset !== 'number' || !Number.isSafeInteger(offset) || offset < 0
      || typeof limit !== 'number' || !Number.isInteger(limit) || limit < 1 || limit > 50) return { ok: false, error: 'invalid' }
    const url = new URL(route, options.bases.developer)
    url.search = new URLSearchParams({ Offset: String(offset), Limit: String(limit),
      ...(route.endsWith('contents') ? { ContentType: 'all' } : {}) }).toString()
    let fail: ZhihuListError | undefined
    let envelope: Record<string, unknown> | undefined
    try {
      const response = await fetcher(url, {
        method: 'GET', redirect: 'manual', credentials: 'omit', cache: 'no-store', signal: AbortSignal.timeout(LIST_TIMEOUT_MS),
        headers: { Authorization: `Bearer ${secret}`, 'X-OAuth-Token': current.token,
          'X-Request-Timestamp': String(Math.floor(now() / 1000)), 'Content-Type': 'application/json' },
      })
      if (!response.ok) {
        await response.body?.cancel().catch(() => undefined)
        if (response.status === 401) {
          if (session === current) { expire(); emit() }
          return { ok: false, error: 'expired' }
        }
        fail = response.status === 403 ? 'forbidden' : response.status === 429 ? 'rateLimited' : 'network'
      } else envelope = object(await jsonBody(response))
    } catch { fail = 'network' }
    if (session !== current) return { ok: false, error: session ? 'invalid' : 'loggedOut' }
    if (fail) return { ok: false, error: fail }
    if (!envelope || typeof envelope.Code !== 'number') return { ok: false, error: 'invalid' }
    if (envelope.Code !== 0) {
      const code = envelope.Code
      return { ok: false, error: code === 20001 ? 'auth' : code === 30001 ? 'rateLimited' : code === 30002 ? 'quota' : 'invalid' }
    }
    const data = object(envelope.Data)
    if (!data || !Array.isArray(data.Items)) return { ok: false, error: 'invalid' }
    const banned = forbidden()
    const items = data.Items.slice(0, 50).flatMap(entry => map(entry, banned) ?? [])
    const paging = object(data.Paging)
    const total = count(paging?.Totals)
    const reported = count(paging?.NextOffset)
    const nextOffset = reported !== undefined && reported > offset ? reported
      : data.Items.length > 0 ? offset + data.Items.length : undefined
    const isEnd = paging?.IsEnd === true || nextOffset === undefined || data.Items.length === 0
    return { ok: true, items, isEnd, ...(!isEnd ? { nextOffset } : {}), ...(total !== undefined ? { total } : {}) }
  }

  return {
    status, login, cancel, logout,
    followees: (query: unknown) => list('/api/v1/user/followees', query, followee),
    contents: (query: unknown) => list('/api/v1/user/contents', query, creation),
    close() {
      closed = true
      attempt?.abort.abort()
      if (expiryTimer) clearTimeout(expiryTimer)
    },
  }
}

export type ZhihuAccount = ReturnType<typeof createZhihuAccount>
