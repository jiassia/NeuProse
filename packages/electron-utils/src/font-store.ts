import { createHash } from 'node:crypto'
import { existsSync, readFileSync, writeFileSync, mkdirSync, copyFileSync } from 'node:fs'
import { basename, join } from 'node:path'

import { FONT_CATALOG, type CatalogFamily } from './font-catalog'

export type { CatalogFamily, CatalogFile, FontLicense } from './font-catalog'

export interface FontStoreEnv {

  readonly dir: string

  readonly cdnBaseUrl: string | null

  readonly fetchBytes: (url: string) => Promise<{ ok: boolean; status: number; bytes: Uint8Array }>

  readonly isFamilyAvailable: (family: string) => boolean

  readonly fontFileFamilies?: (path: string) => readonly string[]
}

export interface CatalogEntry {
  readonly family: string
  readonly script: CatalogFamily['script']
  readonly license: CatalogFamily['license']
  readonly installed: boolean

  readonly bytes: number
}

const SFNT_MAGIC = new Set(['00010000', '4f54544f', '74746366', '74727565'])

function isPublished(family: CatalogFamily): boolean {
  return family.published !== false
}

export function familyDownloadBytes(family: CatalogFamily): number {
  return family.files.reduce((total, file) => total + file.bytes, 0)
}

export function listCatalog(env: FontStoreEnv): CatalogEntry[] {
  if (!env.cdnBaseUrl) return []
  return FONT_CATALOG.filter(isPublished).map((family) => ({
    family: family.family,
    script: family.script,
    license: family.license,
    installed: env.isFamilyAvailable(family.family),
    bytes: familyDownloadBytes(family),
  }))
}

const inFlight = new Map<string, Promise<void>>()

async function fetchVerified(env: FontStoreEnv, url: string, sha256: string): Promise<Uint8Array> {
  const response = await env.fetchBytes(url)
  if (!response.ok) throw new Error(`download failed: HTTP ${response.status}`)
  const got = createHash('sha256').update(response.bytes).digest('hex')
  if (got !== sha256) throw new Error('download failed: checksum mismatch')
  return response.bytes
}

export function downloadFontFamily(env: FontStoreEnv, family: string): Promise<void> {
  const entry = FONT_CATALOG.find((f) => f.family === family)
  if (!entry || !isPublished(entry)) {
    return Promise.reject(new Error(`not in catalog: ${family}`))
  }
  return downloadCatalogEntry(env, entry)
}

export function downloadCatalogEntry(env: FontStoreEnv, entry: CatalogFamily): Promise<void> {
  if (!env.cdnBaseUrl) return Promise.reject(new Error('font downloads are unavailable'))
  const existing = inFlight.get(entry.family)
  if (existing) return existing
  const run = (async () => {
    mkdirSync(env.dir, { recursive: true })
    for (const file of entry.files) {
      const dest = join(env.dir, file.file)
      if (existsSync(dest)) continue
      const url = new URL(encodeURIComponent(file.file), `${env.cdnBaseUrl}/`).toString()
      const bytes = await fetchVerified(env, url, file.sha256)
      writeFileSync(dest, bytes)
    }
  })().finally(() => inFlight.delete(entry.family))
  inFlight.set(entry.family, run)
  return run
}

export function installLocalFontFiles(env: FontStoreEnv, paths: readonly string[]): string[] {
  const readFamilies = env.fontFileFamilies
  if (!readFamilies) return []
  mkdirSync(env.dir, { recursive: true })
  const installed: string[] = []
  for (const path of paths) {
    let head: string
    try {
      head = readFileSync(path).subarray(0, 4).toString('hex')
    } catch {
      continue
    }
    if (!SFNT_MAGIC.has(head)) continue
    const families = readFamilies(path)
    const primary = families[0]
    if (!primary) continue
    const ext =
      basename(path)
        .match(/\.(ttc|otc|otf)$/i)?.[1]
        ?.toLowerCase() ?? 'ttf'

    const styleTag = /bold\s*italic/i.test(basename(path))
      ? '-BoldItalic'
      : /bold/i.test(basename(path))
        ? '-Bold'
        : /italic|oblique/i.test(basename(path))
          ? '-Italic'
          : ''
    const dest = join(env.dir, `${primary.replace(/[\\/:]/g, '')}${styleTag}.${ext}`)
    try {
      copyFileSync(path, dest)
      installed.push(...families)
    } catch {

    }
  }
  return [...new Set(installed)]
}

export function normalizeCdnBaseUrl(value: unknown): string | null {
  if (typeof value !== 'string' || !value.trim()) return null
  try {
    const url = new URL(value.trim())
    if (url.protocol !== 'https:' || url.username || url.password || url.search || url.hash) {
      return null
    }
    return `${url.origin}${url.pathname.replace(/\/+$/, '')}`
  } catch {
    return null
  }
}
