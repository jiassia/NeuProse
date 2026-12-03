import { readFileSync } from 'node:fs'
import { mkdir, rename, writeFile } from 'node:fs/promises'
import { dirname } from 'node:path'
import { randomUUID } from 'node:crypto'
import { aiFetch } from './fetch'
import { validModelLimit } from './model-limits'
import type { AiModelCatalogLimits, AiProviderId } from './types'

const CATALOG_URL = 'https://models.dev/api.json'
const REFRESH_INTERVAL_MS = 24 * 60 * 60 * 1000
const RETRY_INTERVAL_MS = 60 * 60 * 1000
const FETCH_TIMEOUT_MS = 15_000
const MAX_CATALOG_BYTES = 32 * 1024 * 1024

const PROVIDER_IDS: Partial<Record<AiProviderId, string>> = {
  anthropic: 'anthropic',
  gemini: 'google',
  deepseek: 'deepseek',
  openai: 'openai',
  kimi: 'moonshotai',
  glm: 'zhipuai',
  qwen: 'alibaba-cn',
  doubao: 'volcengine',
  mimo: 'xiaomi',
  hunyuan: 'tencent-tokenhub',
  longcat: 'longcat',
  minimax: 'minimax',
  xai: 'xai',
  mistral: 'mistral',
  openrouter: 'openrouter',
  requesty: 'requesty',
  opper: 'opper',
  siliconflow: 'siliconflow-cn',
  'opencode-zen': 'opencode',
  'opencode-go': 'opencode-go',
  commandcode: 'commandcode',
}

type CatalogMap = Map<string, Map<string, AiModelCatalogLimits>>
type Fetcher = (url: string, init?: RequestInit) => Promise<Response>
const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v)

function validId(id: string): boolean {
  return id.length > 0 && id.length <= 256 && id.trim() === id
}

export function parseModelsDevCatalog(raw: unknown): CatalogMap {
  const result: CatalogMap = new Map()
  if (!isRecord(raw)) return result
  for (const [remoteId, group] of Object.entries(raw)) {
    if (!validId(remoteId) || !isRecord(group) || group.id !== remoteId || !isRecord(group.models))
      continue
    const models = new Map<string, AiModelCatalogLimits>()
    for (const [id, value] of Object.entries(group.models)) {
      if (!validId(id) || !isRecord(value) || value.id !== id || !isRecord(value.limit)) continue
      const contextWindow = value.limit.context
      const maxOutputTokens = value.limit.output
      if (!validModelLimit(contextWindow) && !validModelLimit(maxOutputTokens)) continue
      models.set(id, {
        ...(validModelLimit(contextWindow) ? { contextWindow } : {}),
        ...(validModelLimit(maxOutputTokens) ? { maxOutputTokens } : {}),
      })
    }
    if (models.size) result.set(remoteId, models)
  }
  return result
}

interface StoredCatalog {
  version: 2
  updatedAt: number
  providers: Record<string, Record<string, AiModelCatalogLimits>>
}

function serializeCatalog(map: CatalogMap, updatedAt: number): StoredCatalog {
  const providers: StoredCatalog['providers'] = Object.create(null)
  for (const [provider, models] of map) providers[provider] = Object.fromEntries(models)
  return { version: 2, updatedAt, providers }
}

function parseCache(raw: unknown, now: number): { map: CatalogMap; updatedAt: number } | undefined {
  if (
    !isRecord(raw) ||
    raw.version !== 2 ||
    typeof raw.updatedAt !== 'number' ||
    !Number.isFinite(raw.updatedAt) ||
    raw.updatedAt <= 0 ||
    raw.updatedAt > now + 60_000 ||
    !isRecord(raw.providers)
  )
    return undefined
  const map: CatalogMap = new Map()
  for (const [provider, entries] of Object.entries(raw.providers)) {
    if (!validId(provider) || !isRecord(entries)) continue
    const models = new Map<string, AiModelCatalogLimits>()
    for (const [id, limits] of Object.entries(entries)) {
      if (!validId(id) || !isRecord(limits)) continue
      const contextWindow = limits.contextWindow
      const maxOutputTokens = limits.maxOutputTokens
      if (!validModelLimit(contextWindow) && !validModelLimit(maxOutputTokens)) continue
      models.set(id, {
        ...(validModelLimit(contextWindow) ? { contextWindow } : {}),
        ...(validModelLimit(maxOutputTokens) ? { maxOutputTokens } : {}),
      })
    }
    if (models.size) map.set(provider, models)
  }
  return map.size ? { map, updatedAt: raw.updatedAt } : undefined
}

async function boundedText(response: Response): Promise<string> {
  const length = Number(response.headers.get('content-length'))
  if (Number.isFinite(length) && length > MAX_CATALOG_BYTES) throw new Error('Catalog too large')
  if (!response.body) throw new Error('Catalog is empty')
  const reader = response.body.getReader()
  const parts: Uint8Array[] = []
  let size = 0
  try {
    for (;;) {
      const { value, done } = await reader.read()
      if (done) break
      size += value.byteLength
      if (size > MAX_CATALOG_BYTES) throw new Error('Catalog too large')
      parts.push(value)
    }
  } finally {
    reader.releaseLock()
  }
  const bytes = new Uint8Array(size)
  let offset = 0
  for (const part of parts) {
    bytes.set(part, offset)
    offset += part.byteLength
  }
  return new TextDecoder().decode(bytes)
}

export class ModelCatalog {
  private map: CatalogMap = new Map()
  private updatedAt = 0
  private timer: ReturnType<typeof setInterval> | undefined
  private pending: Promise<boolean> | undefined
  private controller: AbortController | undefined
  private closed = false

  constructor(
    private readonly cacheFile: string,
    private readonly fetcher: Fetcher = (url, init) => aiFetch(url, init ?? {}),
    private readonly now = Date.now,
  ) {
    try {
      const bytes = readFileSync(cacheFile)
      if (bytes.length > MAX_CATALOG_BYTES) return
      const stored = parseCache(JSON.parse(bytes.toString('utf8')), now())
      if (stored) {
        this.map = stored.map
        this.updatedAt = stored.updatedAt
      }
    } catch {

    }
  }

  start(): void {
    if (this.timer || this.closed) return
    if (this.now() - this.updatedAt >= REFRESH_INTERVAL_MS) void this.refresh()
    this.timer = setInterval(() => {
      if (this.now() - this.updatedAt >= REFRESH_INTERVAL_MS) void this.refresh()
    }, RETRY_INTERVAL_MS)
    this.timer.unref?.()
  }

  lookup(provider: string, model: string): AiModelCatalogLimits | null {
    if (!validId(model)) return null
    let limits: AiModelCatalogLimits | undefined
    if (provider === 'custom') {
      const slash = model.indexOf('/')
      const namespace = slash > 0 ? model.slice(0, slash) : ''
      const namespacedId = slash > 0 ? model.slice(slash + 1) : ''

      limits = namespace ? this.map.get(namespace)?.get(namespacedId) : undefined
      if (!limits) {
        const candidates = [...this.map.values()]
          .map((models) => models.get(model))
          .filter((value): value is AiModelCatalogLimits => value !== undefined)
        const first = candidates[0]

        if (
          first &&
          candidates.every(
            (candidate) =>
              candidate.contextWindow === first.contextWindow &&
              candidate.maxOutputTokens === first.maxOutputTokens,
          )
        )
          limits = first
      }
    } else {
      const remoteId = PROVIDER_IDS[provider as AiProviderId]
      limits = remoteId ? this.map.get(remoteId)?.get(model) : undefined
    }
    return limits ? { ...limits, updatedAt: this.updatedAt } : null
  }

  async lookupWhenReady(provider: string, model: string): Promise<AiModelCatalogLimits | null> {
    if (!this.map.size && this.pending) await this.pending
    return this.lookup(provider, model)
  }

  refresh(): Promise<boolean> {
    if (this.closed) return Promise.resolve(false)
    if (this.pending) return this.pending
    this.pending = this.fetchCatalog().finally(() => {
      this.pending = undefined
    })
    return this.pending
  }

  private async fetchCatalog(): Promise<boolean> {
    const controller = new AbortController()
    this.controller = controller
    const timeout = setTimeout(() => controller.abort(), FETCH_TIMEOUT_MS)
    timeout.unref?.()
    try {
      const response = await this.fetcher(CATALOG_URL, { method: 'GET', signal: controller.signal })
      if (!response.ok) return false
      const parsed = parseModelsDevCatalog(JSON.parse(await boundedText(response)))
      if (!parsed.size || this.closed) return false
      const updatedAt = this.now()
      this.map = parsed
      this.updatedAt = updatedAt
      try {
        await mkdir(dirname(this.cacheFile), { recursive: true })
        const temporary = `${this.cacheFile}.${randomUUID()}.tmp`
        await writeFile(temporary, JSON.stringify(serializeCatalog(parsed, updatedAt)), 'utf8')
        await rename(temporary, this.cacheFile)
      } catch {

      }
      return true
    } catch {
      return false
    } finally {
      clearTimeout(timeout)
      if (this.controller === controller) this.controller = undefined
    }
  }

  close(): void {
    this.closed = true
    if (this.timer) clearInterval(this.timer)
    this.timer = undefined
    this.controller?.abort()
  }
}
