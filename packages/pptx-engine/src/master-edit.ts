import type { PackageArchive } from './zip'
import { resolveTarget } from './zip'
import { parseClrMap, parseTheme } from './theme'
import { parseSlide, parseDecorations, type ParseContext } from './parse'
import { parsePlaceholderMap, parseMasterTextStyles } from './placeholder'
import type { Slide } from './types'

export interface MasterPartInfo {

  partPath: string
  kind: 'master' | 'layout'

  name: string
}

const partNum = (p: string) => parseInt(/(\d+)\.xml$/.exec(p)?.[1] ?? '0', 10)

function cSldName(xml: string | null | undefined, fallback: string): string {
  const m = xml ? /<p:cSld\s[^>]*name="([^"]*)"/.exec(xml) : null
  return m?.[1] || fallback
}

export function listMasterParts(archive: PackageArchive): MasterPartInfo[] {
  const masters = [...archive.entries.keys()]
    .filter((p) => /^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(p))
    .sort((a, b) => partNum(a) - partNum(b))
  const out: MasterPartInfo[] = []
  for (const m of masters) {
    out.push({ partPath: m, kind: 'master', name: cSldName(archive.readText(m), baseName(m)) })
    const layouts = [...archive.readRels(m).values()]
      .filter((r) => r.type.endsWith('/slideLayout'))
      .map((r) => resolveTarget(m, r.target))
      .sort((a, b) => partNum(a) - partNum(b))
    for (const l of layouts) {
      out.push({ partPath: l, kind: 'layout', name: cSldName(archive.readText(l), baseName(l)) })
    }
  }
  return out
}

function baseName(p: string): string {
  return p.slice(p.lastIndexOf('/') + 1, -4)
}

function partMedia(archive: PackageArchive, partPath: string): Map<string, string> {
  const media = new Map<string, string>()
  for (const rel of archive.readRels(partPath).values()) {
    if (rel.type.endsWith('/image')) media.set(rel.id, resolveTarget(partPath, rel.target))
  }
  return media
}

export function parseMasterPart(archive: PackageArchive, partPath: string): Slide | null {
  const xml = archive.readText(partPath)
  if (!xml) return null
  const isMaster = partPath.includes('/slideMasters/')

  let masterPath: string | undefined = isMaster ? partPath : undefined
  if (!isMaster) {
    for (const rel of archive.readRels(partPath).values()) {
      if (rel.type.endsWith('/slideMaster')) {
        masterPath = resolveTarget(partPath, rel.target)
        break
      }
    }
  }

  const ctx: ParseContext = {}
  if (masterPath) {
    for (const rel of archive.readRels(masterPath).values()) {
      if (rel.type.endsWith('/theme')) {
        const themeXml = archive.readText(resolveTarget(masterPath, rel.target))
        if (themeXml) ctx.theme = parseTheme(themeXml)
        break
      }
    }
  }
  ctx.mediaRels = partMedia(archive, partPath)
  ctx.tableStyles = archive.readText('ppt/tableStyles.xml') ?? undefined

  const masterXml = !isMaster && masterPath ? archive.readText(masterPath) : undefined
  if (ctx.theme)
    ctx.theme.clrMap = isMaster ? parseClrMap(xml) : parseClrMap(masterXml ?? undefined, xml)
  if (isMaster) {
    ctx.masterTextStyles = parseMasterTextStyles(xml, ctx.theme, ctx.mediaRels)
  } else if (masterXml) {
    if (masterPath) ctx.masterMediaRels = partMedia(archive, masterPath)
    ctx.masterPlaceholders = parsePlaceholderMap(masterXml, ctx.theme, ctx.masterMediaRels)
    ctx.masterTextStyles = parseMasterTextStyles(masterXml, ctx.theme, ctx.masterMediaRels)
    ctx.masterBg = masterXml
  }

  const slide = parseSlide({ path: partPath, slideXml: xml, masterPath, ctx })

  if (!isMaster && masterXml && masterPath) {
    if (!/<p:sldLayout\b[^>]*showMasterSp=(?:"(?:0|false)"|'(?:0|false)')/.test(xml)) {
      const dctx: ParseContext = { theme: ctx.theme, mediaRels: partMedia(archive, masterPath) }
      const dec = parseDecorations(masterXml, dctx, {})
      if (dec.length) slide.decorations = dec
    }
  }
  return slide
}
