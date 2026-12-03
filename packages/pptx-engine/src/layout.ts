import { nextSlideId } from './slide-ids'
import type { PackageArchive } from './zip'
import { resolveTarget, relsPathFor } from './zip'
import { escapeXmlAttr, hasContentTypeOverride, maxRelationshipIdNumber } from './xml-utils'
import type { SlideDeck } from './types'

export interface LayoutPlaceholder {

  type: string

  idx: string

  x: number
  y: number
  cx: number
  cy: number

  hint: string
}

export interface SlideLayoutInfo {

  path: string

  name: string

  layoutType: string

  placeholders: LayoutPlaceholder[]
}

export const PH_HINT_MAP: Record<string, string> = {
  title: 'Click to add title',
  ctrTitle: 'Click to add title',
  body: 'Click to add text',
  subTitle: 'Click to add subtitle',
  obj: 'Click to add content',
  '': 'Click to add text',
}

export const FUNCTION_TYPES = new Set(['ftr', 'sldNum', 'dt', 'pic'])

function parseLayoutName(xml: string, fallback: string): string {
  const m = /<p:cSld\s[^>]*name="([^"]*)"/.exec(xml)
  return m?.[1] || fallback
}

function parseLayoutType(xml: string): string {
  const m = /<p:sldLayout\b[^>]*\btype="([^"]*)"/.exec(xml)
  return m?.[1] ?? 'custom'
}

export function parseLayoutPlaceholders(xml: string): LayoutPlaceholder[] {
  const results: LayoutPlaceholder[] = []
  for (const spMatch of xml.matchAll(
    /<p:sp>([\s\S]*?)<\/p:sp>|<p:graphicFrame>([\s\S]*?)<\/p:graphicFrame>|<p:pic>([\s\S]*?)<\/p:pic>/g,
  )) {
    const sp = spMatch[1] ?? spMatch[2] ?? spMatch[3]!
    const phMatch = /<p:ph\b([^>]*)\/?>/.exec(sp)
    if (!phMatch) continue
    const phAttr = phMatch[1]!
    const typeM = /\btype="([^"]*)"/.exec(phAttr)
    const idxM = /\bidx="([^"]*)"/.exec(phAttr)
    const type = typeM?.[1] ?? ''
    const idx = idxM?.[1] ?? ''
    if (FUNCTION_TYPES.has(type)) continue

    const xfrmM =
      /<a:xfrm\b[^>]*>([\s\S]*?)<\/a:xfrm>/.exec(sp) ??
      /<p:xfrm\b[^>]*>([\s\S]*?)<\/p:xfrm>/.exec(sp)
    if (!xfrmM) continue
    const xfrmContent = xfrmM[1]!
    const offM = /<a:off\b([^>]*)\/?/.exec(xfrmContent)
    const extM = /<a:ext\b([^>]*)\/?/.exec(xfrmContent)
    const off = offM?.[1] ?? ''
    const ext = extM?.[1] ?? ''
    const x = parseInt(/\bx="([^"]*)"/.exec(off)?.[1] ?? '', 10)
    const y = parseInt(/\by="([^"]*)"/.exec(off)?.[1] ?? '', 10)
    const cx = parseInt(/\bcx="([^"]*)"/.exec(ext)?.[1] ?? '', 10)
    const cy = parseInt(/\bcy="([^"]*)"/.exec(ext)?.[1] ?? '', 10)
    if (isNaN(x) || isNaN(y) || isNaN(cx) || isNaN(cy)) continue
    results.push({ type, idx, x, y, cx, cy, hint: PH_HINT_MAP[type] ?? 'Click to add text' })
  }
  return results
}

export function listSlideLayouts(archive: PackageArchive): SlideLayoutInfo[] {
  const paths = [...archive.entries.keys()]
    .filter((p) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(p))
    .sort((a, b) => {
      const na = parseInt(/(\d+)/.exec(a)?.[1] ?? '0', 10)
      const nb = parseInt(/(\d+)/.exec(b)?.[1] ?? '0', 10)
      return na - nb
    })

  return paths.map((path) => {
    const xml = archive.readText(path) ?? ''
    const fileName = path.slice(path.lastIndexOf('/') + 1, -4)
    const name = parseLayoutName(xml, fileName)
    const layoutType = parseLayoutType(xml)
    const placeholders = parseLayoutPlaceholders(xml)
    return { path, name, layoutType, placeholders }
  })
}

const SLIDE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'
const SLIDE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide'
export const LAYOUT_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout'

function nextSlidePath(archive: PackageArchive): string {
  let max = 0
  for (const path of archive.entries.keys()) {
    const m = /^ppt\/slides\/slide(\d+)\.xml$/.exec(path)
    if (m) max = Math.max(max, parseInt(m[1]!, 10))
  }
  return `ppt/slides/slide${max + 1}.xml`
}

export interface InsertLayoutSlideOptions {

  sourceIndex: number

  layoutPath: string
}

const XMLDECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'

const EMPTY_SPTREE =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'

export function placeholderSpXml(
  ph: Pick<LayoutPlaceholder, 'type' | 'idx' | 'x' | 'y' | 'cx' | 'cy'>,
  id: number,
): string {
  const typeAttr = ph.type ? ` type="${escapeXmlAttr(ph.type)}"` : ''
  const idxAttr = ph.idx ? ` idx="${escapeXmlAttr(ph.idx)}"` : ''
  return (
    `<p:sp>` +
    `<p:nvSpPr>` +
    `<p:cNvPr id="${id}" name="ph${ph.idx || '0'}"/>` +
    `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
    `<p:nvPr><p:ph${typeAttr}${idxAttr}/></p:nvPr>` +
    `</p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${ph.x}" y="${ph.y}"/><a:ext cx="${ph.cx}" cy="${ph.cy}"/></a:xfrm></p:spPr>` +
    `<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>` +
    `</p:sp>`
  )
}

function buildSlideXmlWithPlaceholders(placeholders: LayoutPlaceholder[]): string {
  const shapes = placeholders.map((ph, i) => placeholderSpXml(ph, i + 2))
  const spTree = `<p:spTree>${EMPTY_SPTREE}${shapes.join('')}</p:spTree>`
  return (
    XMLDECL +
    `<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">` +
    `<p:cSld>${spTree}</p:cSld>` +
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
  )
}

export function prepareInsertSlideWithLayout(
  archive: PackageArchive,
  deck: SlideDeck,
  sourceIndex: number,
  layoutPath: string,
): string | null {
  const src = deck.slides[sourceIndex]
  if (!src) return null
  if (!archive.readText(layoutPath)) return null

  const layoutXml = archive.readText(layoutPath) ?? ''
  const layoutInfo: SlideLayoutInfo = {
    path: layoutPath,
    name: parseLayoutName(layoutXml, ''),
    layoutType: parseLayoutType(layoutXml),
    placeholders: parseLayoutPlaceholders(layoutXml),
  }
  const newSlideXml = buildSlideXmlWithPlaceholders(layoutInfo.placeholders)

  const newPath = nextSlidePath(archive)
  archive.entries.set(newPath, Buffer.from(newSlideXml, 'utf8'))

  const relTarget = `../${layoutPath.slice(4)}`
  const relsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rId1" Type="${LAYOUT_REL_TYPE}" Target="${escapeXmlAttr(relTarget)}"/>` +
    '</Relationships>'
  archive.entries.set(relsPathFor(newPath), Buffer.from(relsXml, 'utf8'))

  const ctPath = '[Content_Types].xml'
  const ct = archive.readText(ctPath)
  if (ct && !hasContentTypeOverride(ct, newPath)) {
    archive.entries.set(
      ctPath,
      Buffer.from(
        ct.replace(
          '</Types>',
          `<Override PartName="/${newPath}" ContentType="${SLIDE_CONTENT_TYPE}"/></Types>`,
        ),
        'utf8',
      ),
    )
  }

  const presRelsPath = 'ppt/_rels/presentation.xml.rels'
  const presPath = 'ppt/presentation.xml'
  const presRels = archive.readText(presRelsPath)
  const pres = archive.readText(presPath)
  if (!presRels || !pres) return null

  const maxRid = maxRelationshipIdNumber(presRels)
  const newRid = `rId${maxRid + 1}`
  const relEntry = `<Relationship Id="${newRid}" Type="${SLIDE_REL_TYPE}" Target="${newPath.slice('ppt/'.length)}"/>`
  archive.entries.set(
    presRelsPath,
    Buffer.from(
      presRels.replace('</Relationships>', () => `${relEntry}</Relationships>`),
      'utf8',
    ),
  )

  const newSldTag = `<p:sldId id="${nextSlideId(pres)}" r:id="${newRid}"/>`

  const srcRid = [...archive.readRels(presPath).values()].find(
    (r) => resolveTarget(presPath, r.target) === src.path,
  )?.id
  const srcTag = srcRid
    ? new RegExp(`<p:sldId\\s[^>]*r:id="${srcRid}"[^>]*/>`).exec(pres)?.[0]
    : undefined
  const nextPres = srcTag
    ? pres.replace(srcTag, () => `${srcTag}${newSldTag}`)
    : pres.replace('</p:sldIdLst>', () => `${newSldTag}</p:sldIdLst>`)
  archive.entries.set(presPath, Buffer.from(nextPres, 'utf8'))

  return newPath
}
