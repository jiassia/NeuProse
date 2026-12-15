import { createHash } from 'node:crypto'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { isIP } from 'node:net'
import { join } from 'node:path'
import { parseSkillFrontmatter } from '@neuprose/agent-core'
import { LANGS, type Lang } from '@neuprose/i18n'
import seed from '../../../../marketplace/catalog.json'
import type {
  MarketplaceCopy,
  MarketplaceLocalizations,
} from '../../../../packages/agent-runtime/src/extension-contracts'
import { importSkillMd, importSkillZip } from './imported-skills'

const repo = 'https://github.com/jiassia/NeuProse'
export const MARKETPLACE_SUBMIT_URL = `${repo}/issues/new?template=marketplace.yml`
export const MARKETPLACE_CATALOG_URL =
  'https://raw.githubusercontent.com/jiassia/NeuProse/main/marketplace/catalog.json'
export const MARKETPLACE_ID = /^[a-z0-9][a-z0-9-]{0,63}$/
export const MARKETPLACE_REVISION = /^[a-f0-9]{64}$/
const MAX_CATALOG_BYTES = 1024 * 1024
const MAX_MARKDOWN_BYTES = 2 * 1024 * 1024
const MAX_ZIP_BYTES = 10 * 1024 * 1024
export type MarketplaceFetch = (url: string, init: RequestInit) => Promise<Response>

type SkillPackage =
  | { format: 'markdown'; markdown: string }
  | { format: 'markdown' | 'zip'; url: string; sha256: string }

interface CatalogMetadata extends MarketplaceCopy {
  id: string
  localizations?: MarketplaceLocalizations
  publisher: string
  official: boolean
  version: string
  homepage: string
}

type CatalogEntry = CatalogMetadata &
  (
    | { kind: 'skill'; package: SkillPackage }
    | { kind: 'mcp'; endpoint: string; requiresToken: boolean }
  )

function invalid(): never {
  throw new Error('MARKETPLACE_CATALOG_INVALID')
}

function record(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) invalid()
  return value as Record<string, unknown>
}

function field(value: unknown, limit: number): string {
  if (typeof value !== 'string' || !value.trim() || value.length > limit || value.includes('\0'))
    invalid()
  return value.trim()
}

function parseLocalization(value: unknown): MarketplaceLocalizations {
  const copy = record(value)
  for (const key of Object.keys(copy)) if (!LANGS.includes(key as Lang)) invalid()
  const localizations: MarketplaceLocalizations = {}
  for (const lang of LANGS) {
    if (!Object.hasOwn(copy, lang)) continue
    const translation = record(copy[lang])
    localizations[lang] = {
      name: field(translation.name, 120),
      description: field(translation.description, 1000),
    }
  }
  return localizations
}

function https(value: unknown): URL {
  const url = URL.parse(field(value, 2048))
  if (!url || url.protocol !== 'https:' || url.username || url.password || url.port) invalid()
  return url
}

function parseSkillPackage(value: unknown, official: boolean): SkillPackage {
  const data = record(value)
  const { format } = data
  if (format !== 'zip' && format !== 'markdown') invalid()
  if (data.markdown !== undefined) {
    if (!official || format !== 'markdown' || data.url !== undefined || data.sha256 !== undefined)
      invalid()
    const markdown = field(data.markdown, 16_384)
    if (!parseSkillFrontmatter(markdown)) invalid()
    return { format, markdown }
  }
  const url = https(data.url)
  const sha256 = field(data.sha256, 64)
  if (
    url.hostname !== 'raw.githubusercontent.com' ||
    url.search ||
    url.hash ||
    !/^\/[\w.-]+\/[\w.-]+\/[a-f0-9]{40}\/.+/.test(url.pathname) ||
    !url.pathname.toLowerCase().endsWith(format === 'zip' ? '.zip' : '.md') ||
    !MARKETPLACE_REVISION.test(sha256)
  )
    invalid()
  return { format, url: url.href, sha256 }
}

function parseCatalog(input: unknown): { generation: number; items: CatalogEntry[] } {
  const catalog = record(input)
  if (catalog.schemaVersion !== 1 || !Array.isArray(catalog.items) || catalog.items.length > 500)
    invalid()
  const generation = catalog.generation === undefined ? 0 : catalog.generation
  if (typeof generation !== 'number' || !Number.isSafeInteger(generation) || generation < 0)
    invalid()
  const ids = new Set<string>()
  const items = catalog.items.map((value): CatalogEntry => {
    const item = record(value)
    const id = field(item.id, 64)
    if (!MARKETPLACE_ID.test(id) || ids.has(id) || typeof item.official !== 'boolean') invalid()
    ids.add(id)
    const metadata = {
      id,
      name: field(item.name, 120),
      description: field(item.description, 1000),
      ...(item.localizations === undefined
        ? {}
        : { localizations: parseLocalization(item.localizations) }),
      publisher: field(item.publisher, 120),
      official: item.official,
      version: field(item.version, 64),
      homepage: https(item.homepage).href,
    }
    if (item.kind === 'skill')
      return { ...metadata, kind: 'skill', package: parseSkillPackage(item.package, item.official) }
    if (item.kind !== 'mcp' || typeof item.requiresToken !== 'boolean') invalid()
    const endpoint = https(item.endpoint)
    if (
      endpoint.search ||
      endpoint.hash ||
      !endpoint.hostname.includes('.') ||
      endpoint.hostname.endsWith('.') ||
      /\.(localhost|local|internal)$/.test(endpoint.hostname) ||
      isIP(endpoint.hostname.replace(/^\[|\]$/g, ''))
    )
      invalid()
    return { ...metadata, kind: 'mcp', endpoint: endpoint.href, requiresToken: item.requiresToken }
  })
  return { generation, items }
}

export function parseMarketplaceCatalog(input: unknown): CatalogEntry[] {
  return parseCatalog(input).items
}

const digest = (bytes: Buffer | string) => createHash('sha256').update(bytes).digest('hex')
export const marketplaceRevision = (entry: CatalogEntry) => digest(JSON.stringify(entry))
export const marketplaceLocalId = (id: string) => `market-${id}`

async function fetchBytes(fetcher: MarketplaceFetch, url: string, limit: number, timeout: number) {
  const response = await fetcher(url, {
    redirect: 'error',
    credentials: 'omit',
    cache: 'no-store',
    signal: AbortSignal.timeout(timeout),
  })
  if (!response.ok || !response.body || Number(response.headers.get('content-length')) > limit) {
    await response.body?.cancel()
    throw new Error('MARKETPLACE_DOWNLOAD_FAILED')
  }
  const reader = response.body.getReader()
  try {
    const chunks: Buffer[] = []
    let size = 0
    for (;;) {
      const { done, value } = await reader.read()
      if (done) return Buffer.concat(chunks, size)
      size += value.byteLength
      if (size > limit) {
        await reader.cancel()
        throw new Error('MARKETPLACE_SIZE_LIMIT')
      }
      chunks.push(Buffer.from(value))
    }
  } finally {
    reader.releaseLock()
  }
}

export class ExtensionMarketplace {
  private catalog = parseCatalog(seed)
  private offline = true
  private checkedUntil = 0
  private request: Promise<void> | undefined

  constructor(private readonly fetcher: MarketplaceFetch) {}

  async list(refresh = false) {
    if (!this.request && (refresh || Date.now() >= this.checkedUntil)) {
      this.request = this.refresh().finally(() => {
        this.request = undefined
      })
    }
    await this.request
    return { items: this.catalog.items, offline: this.offline }
  }

  entry(id: string) {
    const item = this.catalog.items.find((entry) => entry.id === id)
    if (!item) throw new Error('MARKETPLACE_ITEM_MISSING')
    return item
  }

  private async refresh() {
    try {
      const bytes = await fetchBytes(this.fetcher, MARKETPLACE_CATALOG_URL, MAX_CATALOG_BYTES, 5000)
      const remote = parseCatalog(JSON.parse(bytes.toString('utf8')))
      if (remote.generation < this.catalog.generation) invalid()
      this.catalog = remote
      this.offline = false
    } catch {
      this.offline = true
    }
    this.checkedUntil = Date.now() + (this.offline ? 30_000 : 300_000)
  }

  async installSkill(
    item: Extract<CatalogEntry, { kind: 'skill' }>,
    userData: string,
    beforeCommit: () => void,
  ) {
    const source = item.package
    let bytes: Buffer
    if ('markdown' in source) {
      bytes = Buffer.from(source.markdown)
    } else {
      try {
        bytes = await fetchBytes(
          this.fetcher,
          source.url,
          source.format === 'zip' ? MAX_ZIP_BYTES : MAX_MARKDOWN_BYTES,
          30_000,
        )
      } catch (error) {
        if (error instanceof Error && error.message === 'MARKETPLACE_SIZE_LIMIT') throw error
        throw new Error('MARKETPLACE_DOWNLOAD_FAILED', { cause: error })
      }
      if (digest(bytes) !== source.sha256) throw new Error('MARKETPLACE_CHECKSUM_MISMATCH')
    }
    const staging = await mkdtemp(join(userData, '.marketplace-'))
    const id = marketplaceLocalId(item.id)
    const archive = join(staging, `${id}.${source.format === 'zip' ? 'zip' : 'md'}`)
    try {
      await writeFile(archive, bytes, { mode: 0o600 })
      if (source.format === 'zip') return await importSkillZip(archive, userData, beforeCommit, id)
      beforeCommit()
      return importSkillMd(archive, userData, id)
    } finally {
      await rm(staging, { recursive: true, force: true }).catch(() => undefined)
    }
  }
}
