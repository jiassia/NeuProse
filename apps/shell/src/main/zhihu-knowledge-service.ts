import { randomUUID } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, renameSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import type {
  ZhihuCapability, ZhihuFailureCode, ZhihuOwnWorks, ZhihuPage, ZhihuQuotaReport, ZhihuResult, ZhihuStatus,
} from '@neuprose/ui/zhihu-knowledge'
import type { McpSecureStorage } from './agent-mcp-credentials'
import { createZhihuTransport, ownWorkUrl, type ZhihuRoute, zhihuFailure, zhihuOk, zhihuParams } from './zhihu-transport'

interface SavedCredential { version: 1; enabled: boolean; ciphertext: Buffer }
type Route = Exclude<ZhihuRoute, 'quota' | 'myWorks' | 'myComments'>
const ROUTES: readonly ZhihuRoute[] = ['search', 'answers', 'quota', 'questions', 'webSearch', 'hotList', 'myWorks', 'myComments']
const UNSUPPORTED: readonly ZhihuCapability[] = ['myContent', 'zhida']
const REQUEST_ID = /^[A-Za-z0-9][A-Za-z0-9_.:-]{0,79}$/
const MAX_REQUESTS = 24
const CACHE_TTL_MS = 2 * 60_000
const MAX_CACHE_ENTRIES = 24
const OWN_SELECTION_TTL = 10 * 60_000
const OWN_WORK_LIMIT = 120
interface WorkProof { url: string; title?: string; commentCursors: Set<string> }
interface OwnerSelection { expires: number; works: Map<string, WorkProof>; listCursors: Set<string> }

function validatedSecret(value: unknown): string | undefined {
  if (typeof value !== 'string' || value.length > 4096) return undefined
  const trimmed = value.trim()
  return /^[!-~]+$/.test(trimmed) ? trimmed : undefined
}

function secureAvailable(storage: McpSecureStorage): boolean {
  try { return storage.isEncryptionAvailable() && storage.getSelectedStorageBackend?.() !== 'basic_text' }
  catch { return false }
}

function readCredential(path: string): SavedCredential | undefined {
  const stat = statSync(path, { throwIfNoEntry: false })
  if (!stat) return undefined
  if (!stat.isFile() || stat.size > 32 * 1024) throw new Error('Invalid credential file')
  const raw = JSON.parse(readFileSync(path, 'utf8')) as { version?: number; enabled?: boolean; ciphertext?: string } | null
  if (raw?.version !== 1 || typeof raw.enabled !== 'boolean' || typeof raw.ciphertext !== 'string' || !raw.ciphertext.length)
    throw new Error('Invalid credential file')
  const ciphertext = Buffer.from(raw.ciphertext, 'base64')
  if (!ciphertext.length || ciphertext.toString('base64') !== raw.ciphertext) throw new Error('Invalid credential file')
  return { version: 1, enabled: raw.enabled, ciphertext }
}

function writeCredential(path: string, record: SavedCredential): void {
  mkdirSync(dirname(path), { recursive: true, mode: 0o700 })
  const temporary = `${path}.${randomUUID()}.tmp`
  try {
    writeFileSync(temporary, JSON.stringify({ ...record, ciphertext: record.ciphertext.toString('base64') }),
      { flag: 'wx', mode: 0o600, flush: true })
    renameSync(temporary, path)
  } finally { rmSync(temporary, { force: true }) }
}

export function createZhihuKnowledgeService(options: {
  userData: string
  secureStorage: McpSecureStorage
  fetcher?: typeof fetch
  now?: () => number
}) {
  const now = options.now ?? Date.now
  const transport = createZhihuTransport(options.fetcher ?? fetch, now)
  const path = join(options.userData, 'zhihu-service', 'settings.v1.json')
  const active = new Map<string, AbortController>()
  const cache = new Map<string, { value: ZhihuPage; expires: number }>()
  const ownSelections = new Map<string, OwnerSelection>()
  const states: Partial<ZhihuStatus['capabilities']> = {}
  let ready = false, enabled = false, generation = 0, closed = false
  let saved: SavedCredential | undefined, secret: string | undefined
  let connection: ZhihuStatus['connection'] = 'notConfigured'
  let connectionError: ZhihuFailureCode | undefined
  let quota: ZhihuQuotaReport | undefined

  function load(): void {
    if (ready) return
    ready = true
    try {
      saved = readCredential(path)
      if (saved && secureAvailable(options.secureStorage)) {
        secret = validatedSecret(options.secureStorage.decryptString(saved.ciphertext))
        if (!secret) throw new Error('Invalid encrypted secret')
        enabled = saved.enabled
        connection = 'unverified'
      } else if (saved) { connection = 'unavailable'; connectionError = 'storage' }
    } catch { connection = 'unavailable'; connectionError = 'storage' }
  }

  function status(): ZhihuStatus {
    load()
    const capabilities: ZhihuStatus['capabilities'] = {}
    for (const route of UNSUPPORTED) capabilities[route] = 'notImplemented'
    for (const route of ROUTES) {
      capabilities[route] = !secret ? 'notConfigured' : !enabled && route !== 'quota' ? 'disabled' : states[route] ?? 'unverified'
    }
    return { enabled, configured: !!secret || !!saved, storage: saved ? 'system' : secret ? 'session' : 'none',
      connection, capabilities, ...(connectionError ? { connectionError } : {}), ...(quota ? { quota } : {}) }
  }

  function invalidate(): void {
    generation++
    for (const controller of active.values()) controller.abort()
    active.clear()
    cache.clear()
    ownSelections.clear()
    for (const route of ROUTES) delete states[route]
    quota = undefined
    connection = secret ? 'unverified' : 'notConfigured'
    connectionError = undefined
  }

  function save(value: unknown, activate: unknown): ZhihuResult<ZhihuStatus> {
    load()
    if (closed) return zhihuFailure('disabled')
    const credential = validatedSecret(value)
    if (!credential || typeof activate !== 'boolean') return zhihuFailure('invalidInput')
    try {
      if (secureAvailable(options.secureStorage)) {
        const ciphertext = options.secureStorage.encryptString(credential)
        const next = { version: 1 as const, enabled: activate, ciphertext }
        writeCredential(path, next)
        saved = next
      } else {
        if (existsSync(path)) rmSync(path)
        saved = undefined
      }
    } catch { return zhihuFailure('storage') }
    secret = credential
    enabled = activate
    invalidate()
    return zhihuOk(status())
  }

  function setEnabled(value: unknown): ZhihuResult<ZhihuStatus> {
    load()
    if (closed) return zhihuFailure('disabled')
    if (typeof value !== 'boolean') return zhihuFailure('invalidInput')
    if (value && !secret) return zhihuFailure('notConfigured')
    try {
      if (saved && saved.enabled !== value) {
        const next = { ...saved, enabled: value }
        writeCredential(path, next)
        saved = next
      }
    } catch {
      if (!value) { enabled = false; invalidate() }
      return zhihuFailure('storage')
    }
    if (enabled !== value) { enabled = value; invalidate() }
    return zhihuOk(status())
  }

  function remove(): ZhihuResult<ZhihuStatus> {
    load()
    enabled = false
    secret = undefined
    invalidate()
    try { rmSync(path, { force: true }); saved = undefined }
    catch { connection = 'unavailable'; connectionError = 'storage'; return zhihuFailure('storage') }
    return zhihuOk(status())
  }

  function key(owner: string, requestId: unknown): string | undefined {
    return typeof requestId === 'string' && REQUEST_ID.test(requestId) ? JSON.stringify([owner, requestId]) : undefined
  }

  function cancel(owner: string, requestId: unknown): boolean {
    const id = key(owner, requestId)
    const controller = id ? active.get(id) : undefined
    if (controller) controller.abort()
    return !!controller
  }

  function cancelOwner(owner: string): void {
    const ownerPrefix = `${JSON.stringify([owner]).slice(0, -1)},`
    for (const [id, controller] of active) if (id.startsWith(ownerPrefix)) controller.abort()
    for (const id of cache.keys()) if (id.startsWith(ownerPrefix)) cache.delete(id)
  }

  const privateOwner = (owner: string) => `${owner}:own`

  function revokeOwn(owner: string): boolean {
    cancelOwner(privateOwner(owner))
    return ownSelections.delete(owner)
  }

  async function run<T>(owner: string, requestId: unknown, external: AbortSignal | undefined, action: (signal: AbortSignal) => Promise<ZhihuResult<T>>) {
    const id = key(owner, requestId === undefined ? randomUUID() : requestId)
    if (!id) return zhihuFailure('invalidInput')
    if (closed || external?.aborted) return zhihuFailure('cancelled')
    if (active.has(id) || active.size >= MAX_REQUESTS) return zhihuFailure('rateLimited')
    const controller = new AbortController(), started = generation
    const signal = external ? AbortSignal.any([controller.signal, external]) : controller.signal
    active.set(id, controller)
    try {
      const result = await action(signal)
      return signal.aborted || generation !== started ? zhihuFailure('cancelled') : result
    } finally {
      if (active.get(id) === controller) active.delete(id)
    }
  }

  function recordFailure(route: ZhihuRoute, code: ZhihuFailureCode): void {
    if (route === 'quota' && code !== 'cancelled') connectionError = code
    if (code === 'auth' && route === 'quota') connection = 'auth'
    if (code === 'permission' || code === 'auth') states[route] = 'permission'
    if (code === 'quotaExceeded') states[route] = 'quotaExceeded'
    if (code === 'offline' || code === 'timeout' || code === 'unavailable' || code === 'invalidResponse') {
      states[route] = 'unavailable'
      if (route === 'quota') connection = 'unavailable'
    }
  }

  async function test(owner: string, draft: unknown, requestId?: unknown): Promise<ZhihuResult<ZhihuQuotaReport>> {
    load()
    const credential = draft === undefined ? secret : validatedSecret(draft)
    if (!credential) return zhihuFailure(draft !== undefined ? 'invalidInput' : saved ? 'storage' : 'notConfigured')
    return run(owner, requestId, undefined, async signal => {
      const result = await transport.quota(credential, signal)
      if (draft === undefined && !signal.aborted && credential === secret) {
        if (result.ok) { quota = result.value; connection = 'connected'; connectionError = undefined; states.quota = 'available' }
        else recordFailure('quota', result.error.code)
      }
      return result
    })
  }

  async function query(owner: string, route: Route, input?: unknown, cursor?: unknown, requestId?: unknown,
    external?: AbortSignal): Promise<ZhihuResult<ZhihuPage>> {
    load()
    if (!enabled) return zhihuFailure(secret ? 'disabled' : saved ? 'storage' : 'notConfigured')
    if (!secret) return zhihuFailure('notConfigured')
    const params = zhihuParams(route, input, cursor), credential = secret
    if (!params || [...params.values()].some(value => value.includes(credential))) return zhihuFailure('invalidInput')
    return run(owner, requestId, external, async signal => {
      const cacheKey = JSON.stringify([owner, route, params.toString()]), prior = cache.get(cacheKey)
      if (prior && prior.expires > now()) return zhihuOk(prior.value)
      const result = await transport.page(route, params, credential, signal)
      if (!signal.aborted && credential === secret) {
        if (result.ok) {
          states[route] = 'available'
          cache.set(cacheKey, { value: result.value, expires: now() + CACHE_TTL_MS })
          while (cache.size > MAX_CACHE_ENTRIES) cache.delete(cache.keys().next().value!)
        } else recordFailure(route, result.error.code)
      }
      return result
    })
  }

  function ownAuthorization(): ZhihuFailureCode | undefined {
    load()
    if (!secret) return saved ? 'storage' : 'notConfigured'
    return enabled ? undefined : 'disabled'
  }

  async function ownWorks(owner: string, cursor?: unknown, requestId?: unknown): Promise<ZhihuResult<ZhihuOwnWorks>> {
    const permission = ownAuthorization()
    if (permission) return zhihuFailure(permission)
    const params = zhihuParams('myWorks', undefined, cursor)
    if (!params) return zhihuFailure('invalidInput')
    if (cursor === undefined) {
      revokeOwn(owner)
      if (ownSelections.size >= MAX_REQUESTS) revokeOwn(ownSelections.keys().next().value!)
      ownSelections.set(owner, { expires: now() + OWN_SELECTION_TTL, works: new Map(), listCursors: new Set() })
    }
    const selection = ownSelections.get(owner)
    if (!selection || selection.expires <= now() || (typeof cursor === 'string' && !selection.listCursors.has(cursor)))
      return zhihuFailure('forbidden')
    const credential = secret!
    return run(privateOwner(owner), requestId, undefined, async signal => {
      const result = await transport.page('myWorks', params, credential, signal)
      if (signal.aborted || ownSelections.get(owner) !== selection) return zhihuFailure('cancelled')
      if (!result.ok) { recordFailure('myWorks', result.error.code); return result }
      states.myWorks = 'available'
      selection.expires = now() + OWN_SELECTION_TTL
      if (typeof cursor === 'string') selection.listCursors.delete(cursor)
      const { nextCursor, items, ...page } = result.value
      const works = items.flatMap(item => {
        const url = ownWorkUrl(item.url)
        if (!url || !['answer', 'article', 'pin', 'zvideo'].includes(item.kind) || selection.works.size >= OWN_WORK_LIMIT) return []
        const selectionId = randomUUID()
        selection.works.set(selectionId, { url, ...(item.title ? { title: item.title } : {}), commentCursors: new Set() })
        return [{
          selectionId, url, kind: item.kind, ...(item.title ? { title: item.title } : {}),
          ...(item.excerpt ? { excerpt: item.excerpt } : {}),
        }]
      })
      const cursorAllowed = nextCursor && selection.works.size < OWN_WORK_LIMIT
      if (cursorAllowed) selection.listCursors.add(nextCursor)
      return zhihuOk({ ...page, items: works, ...(cursorAllowed ? { nextCursor } : {}) })
    })
  }

  async function ownComments(owner: string, selectionId: unknown, cursor?: unknown,
    requestId?: unknown): Promise<ZhihuResult<ZhihuPage>> {
    const permission = ownAuthorization()
    if (permission) return zhihuFailure(permission)
    const selection = ownSelections.get(owner)
    const proof = selection && typeof selectionId === 'string' ? selection.works.get(selectionId) : undefined
    if (!selection || !proof || selection.expires <= now() || (typeof cursor === 'string' && !proof.commentCursors.has(cursor)))
      return zhihuFailure('forbidden')
    const params = zhihuParams('myComments', proof.url, cursor)
    if (!params) return zhihuFailure('invalidInput')
    const credential = secret!
    return run(privateOwner(owner), requestId, undefined, async signal => {
      const result = await transport.page('myComments', params, credential, signal)
      if (signal.aborted || ownSelections.get(owner) !== selection) return zhihuFailure('cancelled')
      if (!result.ok) { recordFailure('myComments', result.error.code); return result }
      states.myComments = 'available'
      if (typeof cursor === 'string') proof.commentCursors.delete(cursor)
      if (result.value.nextCursor) proof.commentCursors.add(result.value.nextCursor)
      return zhihuOk({ ...result.value, items: result.value.items.map(item => ({ ...item, ...(proof.title ? { title: proof.title } : {}) })) })
    })
  }

  /** Main-process only: the saved Access Secret for the OAuth account lists. Never crosses IPC. */
  function accessSecret(): string | undefined {
    load()
    return closed ? undefined : secret
  }

  return { status, save, setEnabled, remove, test, query, ownWorks, ownComments, revokeOwn, accessSecret,
    cancel: (owner: string, id: unknown) => cancel(owner, id) || cancel(privateOwner(owner), id),
    cancelOwner: (owner: string) => { cancelOwner(owner); revokeOwn(owner) },
    close() { closed = true; secret = undefined; enabled = false; invalidate() } }
}

export type ZhihuKnowledgeService = ReturnType<typeof createZhihuKnowledgeService>
