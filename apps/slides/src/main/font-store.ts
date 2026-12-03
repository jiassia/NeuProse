import { join } from 'node:path'
import { readFileSync } from 'node:fs'
import { app, net } from 'electron'
import type { OpenedPptx } from '@neuprose/pptx-engine'
import {
  downloadCatalogEntry as downloadEntry,
  downloadFontFamily as downloadFromStore,
  installLocalFontFiles as installIntoStore,
  listCatalog,
  normalizeCdnBaseUrl,
  type CatalogEntry,
  type FontStoreEnv,
} from '@neuprose/electron-utils/font-store'
import { FONT_CATALOG, type CatalogFamily } from '@neuprose/electron-utils/font-catalog'
import { familyAvailable, fontFileFamilies, setUserFontDir } from './fonts'

export { FONT_CATALOG, normalizeCdnBaseUrl }
export type { CatalogFamily }

export function extractFontCdnBaseUrl(pkg: unknown): string | null {
  if (!pkg || typeof pkg !== 'object') return null
  const raw = (pkg as Record<string, unknown>).neuproseFontCdn
  if (!raw || typeof raw !== 'object') return null
  return normalizeCdnBaseUrl((raw as Record<string, unknown>).baseUrl)
}

export function fontCdnBaseUrl(): string | null {
  if (!app.isPackaged) return normalizeCdnBaseUrl(process.env.NEUPROSE_FONT_CDN_URL)
  try {
    const pkg = JSON.parse(readFileSync(join(app.getAppPath(), 'package.json'), 'utf8')) as unknown
    return extractFontCdnBaseUrl(pkg)
  } catch {
    return null
  }
}

export function fontStoreDir(): string {
  return join(app.getPath('userData'), 'fonts')
}

export function initFontStore(): void {
  setUserFontDir(fontStoreDir())
}

function storeEnv(): FontStoreEnv {
  return {
    dir: fontStoreDir(),
    cdnBaseUrl: fontCdnBaseUrl(),
    fetchBytes: async (url) => {
      const response = await net.fetch(url)
      if (!response.ok) return { ok: false, status: response.status, bytes: new Uint8Array() }
      return {
        ok: true,
        status: response.status,
        bytes: new Uint8Array(await response.arrayBuffer()),
      }
    },
    isFamilyAvailable: familyAvailable,
    fontFileFamilies,
  }
}

export function listFontCatalog(): CatalogEntry[] {
  return listCatalog(storeEnv())
}

export function downloadFontFamily(family: string): Promise<void> {
  return downloadFromStore(storeEnv(), family)
}

export function downloadCatalogEntry(entry: CatalogFamily): Promise<void> {
  return downloadEntry(storeEnv(), entry)
}

export function installLocalFontFiles(paths: string[]): string[] {
  return installIntoStore(storeEnv(), paths)
}

export function missingCatalogFonts(opened: OpenedPptx): string[] {
  if (!fontCdnBaseUrl()) return []
  const wanted = new Set<string>()
  type TextLike = { paragraphs?: Array<{ runs?: Array<{ fontFamily?: string }> }> }
  const collectText = (text: TextLike | undefined): void => {
    for (const p of text?.paragraphs ?? [])
      for (const r of p.runs ?? []) if (r.fontFamily) wanted.add(r.fontFamily)
  }
  const walk = (els: unknown[]): void => {
    for (const el of els as Array<{
      type?: string
      children?: unknown[]
      text?: TextLike
      rows?: Array<Array<{ text?: TextLike }>>
    }>) {
      if (!el || typeof el !== 'object') continue
      if (el.children) walk(el.children)
      collectText(el.text)
      for (const row of el.rows ?? []) for (const cell of row) collectText(cell.text)
    }
  }
  for (const s of opened.deck.slides) walk(s.elements as unknown[])
  const inCatalog = new Set(FONT_CATALOG.map((f) => f.family))
  return [...wanted].filter((f) => inCatalog.has(f) && !familyAvailable(f)).sort()
}
