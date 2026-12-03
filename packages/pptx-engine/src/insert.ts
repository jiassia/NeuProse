import { cNvPrIdsInXml, pruneTimingForSpids } from './animation'
import type { EmuRect, Paragraph, PictureElement, Slide, SlideElement, TextElement } from './types'
import { clampPosEmu, generateParagraphXml, generateXfrmXml } from './generate'
import { creationIdXml, escapeXmlAttr, hasDefaultFor, maxRelationshipIdNumber } from './xml-utils'
import { relsPathFor } from './zip'
import type { OpenedPptx } from './index'
import { cleanupDeletedElementResources } from './resource-cleanup'

export type NewShapeKind = 'textbox' | (string & {})

export interface NewElementBodyPr {

  wrap?: 'square' | 'none'

  anchor?: 't' | 'ctr' | 'b'

  insetsEmu?: { l: number; t: number; r: number; b: number }

  autoFit?: 'shrink' | 'resize'
}

export interface NewElementOptions {
  kind: NewShapeKind
  offset: EmuRect
  paragraphs?: Paragraph[]

  fillColor?: string

  stroke?: { color: string; widthEmu: number }

  bodyPr?: NewElementBodyPr

  adjustments?: Record<string, number>

  flipH?: boolean

  flipV?: boolean
}

function srgbClrXml(color: string): string {
  const hex = color.replace(/^#/, '').toUpperCase()
  const rgb = hex.slice(0, 6)
  if (hex.length >= 8) {
    const alpha = Math.round((parseInt(hex.slice(6, 8), 16) / 255) * 100000)
    if (alpha < 100000) return `<a:srgbClr val="${rgb}"><a:alpha val="${alpha}"/></a:srgbClr>`
  }
  return `<a:srgbClr val="${rgb}"/>`
}

function effectiveAutoFit(
  bodyPr: NewElementBodyPr | undefined,
  isTextbox: boolean,
): NewElementBodyPr['autoFit'] {
  return bodyPr?.autoFit ?? (isTextbox ? 'resize' : undefined)
}

function buildBodyPrXml(bodyPr: NewElementBodyPr | undefined, isTextbox: boolean): string {
  const ins = bodyPr?.insetsEmu
  const attrs =
    `<a:bodyPr wrap="${bodyPr?.wrap ?? 'square'}" rtlCol="0"` +
    (ins
      ? ` lIns="${Math.round(ins.l)}" tIns="${Math.round(ins.t)}" rIns="${Math.round(ins.r)}" bIns="${Math.round(ins.b)}"`
      : '') +
    (bodyPr?.anchor ? ` anchor="${bodyPr.anchor}"` : '')
  const autoFit = effectiveAutoFit(bodyPr, isTextbox)
  if (!autoFit) return attrs + '/>'
  return attrs + `>${autoFit === 'shrink' ? '<a:normAutofit/>' : '<a:spAutoFit/>'}</a:bodyPr>`
}

function buildAvLstXml(adjustments: Record<string, number> | undefined): string {
  if (!adjustments) return '<a:avLst/>'
  return `<a:avLst>${Object.entries(adjustments)
    .map(([n, v]) => `<a:gd name="${escapeXmlAttr(n)}" fmla="val ${Math.round(v)}"/>`)
    .join('')}</a:avLst>`
}

let insertCounter = 1

const LINE_KINDS: Record<string, { prst: string; head?: boolean; tail?: boolean }> = {
  line: { prst: 'line' },
  lineArrow: { prst: 'straightConnector1', tail: true },
  lineArrowDouble: { prst: 'straightConnector1', head: true, tail: true },
  lineBent: { prst: 'bentConnector3' },
  lineBentArrow: { prst: 'bentConnector3', tail: true },
  lineCurved: { prst: 'curvedConnector3' },
}

export function isLineKind(kind: string): boolean {
  return Object.prototype.hasOwnProperty.call(LINE_KINDS, kind)
}

const DEFAULT_LINE_STROKE = { color: '#000000', widthEmu: 12700 }

function buildCxnSpXml(
  slide: Slide,
  opts: NewElementOptions,
  def: { prst: string; head?: boolean; tail?: boolean },
): string {
  const id = nextCNvPrId(slide)
  const name = `${
    def.prst.startsWith('bentConnector')
      ? 'Elbow Connector'
      : def.prst.startsWith('curvedConnector')
        ? 'Curved Connector'
        : 'Straight Connector'
  } ${id}`
  const o = opts.offset
  const stroke = opts.stroke ?? DEFAULT_LINE_STROKE
  const color = stroke.color.replace(/^#/, '').slice(0, 6).toUpperCase()
  const head = def.head ? '<a:headEnd type="triangle" w="med" len="med"/>' : ''
  const tail = def.tail ? '<a:tailEnd type="triangle" w="med" len="med"/>' : ''
  return (
    `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${escapeXmlAttr(name)}">${creationIdXml()}</p:cNvPr>` +
    '<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>' +
    `<p:spPr>${generateXfrmXml({ offset: o, rot: 0, flipH: opts.flipH === true, flipV: opts.flipV === true })}` +
    `<a:prstGeom prst="${def.prst}">${buildAvLstXml(opts.adjustments)}</a:prstGeom>` +
    `<a:ln w="${Math.round(stroke.widthEmu)}" cap="flat">` +
    `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>${head}${tail}</a:ln>` +
    '</p:spPr></p:cxnSp>'
  )
}

export function nextCNvPrId(slide: Slide): number {
  let max = 1
  const scan = (xml: string) => {

    for (const m of xml.matchAll(/<p:cNvPr\s[^>]*\bid=["'](\d+)["']/g)) {
      max = Math.max(max, Number(m[1]))
    }
  }
  scan(slide.originalXml)
  for (const el of slide.elements) scan(el.anchor.originalXml)
  return max + 1
}

export function buildSpXml(slide: Slide, opts: NewElementOptions): string {
  const id = nextCNvPrId(slide)
  const isTextbox = opts.kind === 'textbox'
  const name = isTextbox ? `TextBox ${id}` : `Shape ${id}`
  const o = opts.offset
  const xfrm = generateXfrmXml({
    offset: o,
    rot: 0,
    flipH: opts.flipH === true,
    flipV: opts.flipV === true,
  })

  const geom = isTextbox
    ? '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    : `<a:prstGeom prst="${escapeXmlAttr(opts.kind)}">${buildAvLstXml(opts.adjustments)}</a:prstGeom>`
  const fill = opts.fillColor ? `<a:solidFill>${srgbClrXml(opts.fillColor)}</a:solidFill>` : ''
  const ln = opts.stroke
    ? `<a:ln w="${Math.round(opts.stroke.widthEmu)}"><a:solidFill>${srgbClrXml(opts.stroke.color)}</a:solidFill></a:ln>`
    : ''
  const paras = (opts.paragraphs?.length ? opts.paragraphs : [{ runs: [{ text: '' }] }])
    .map((p) => generateParagraphXml(p))
    .join('')
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escapeXmlAttr(name)}">${creationIdXml()}</p:cNvPr>` +
    `<p:cNvSpPr${isTextbox ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${xfrm}${geom}${fill}${ln}</p:spPr>` +
    `<p:txBody>${buildBodyPrXml(opts.bodyPr, isTextbox)}<a:lstStyle/>${paras}</p:txBody></p:sp>`
  )
}

export function addElement(slide: Slide, opts: NewElementOptions): TextElement {
  const lineDef = LINE_KINDS[opts.kind]
  if (lineDef) {
    const stroke = opts.stroke ?? DEFAULT_LINE_STROKE
    const el: TextElement = {
      id: `spnew_${(insertCounter++).toString(36)}_${Date.now().toString(36)}`,
      type: 'shape',
      anchor: {
        spIndex: slide.elements.length,
        originalXml: buildCxnSpXml(slide, opts, lineDef),
        range: [0, 0],
      },
      transform: {
        offset: { ...opts.offset },
        rot: 0,
        flipH: opts.flipH === true,
        flipV: opts.flipV === true,
      },
      presetGeometry: lineDef.prst,
      ...(opts.adjustments ? { adjust: { ...opts.adjustments } } : {}),
      fill: { type: 'none' },
      stroke: {
        fill: { type: 'solid', color: stroke.color },
        width: Math.round(stroke.widthEmu),
        ...(lineDef.head ? { headEnd: { type: 'triangle' as const } } : {}),
        ...(lineDef.tail ? { tailEnd: { type: 'triangle' as const } } : {}),
      },
    }
    slide.elements.push(el)
    slide.structureDirty = true
    return el
  }
  const xml = buildSpXml(slide, opts)
  const autoFit = effectiveAutoFit(opts.bodyPr, opts.kind === 'textbox')
  const el: TextElement = {
    id: `spnew_${(insertCounter++).toString(36)}_${Date.now().toString(36)}`,
    type: opts.kind === 'textbox' ? 'text' : 'shape',
    anchor: { spIndex: slide.elements.length, originalXml: xml, range: [0, 0] },
    transform: {
      offset: { ...opts.offset },
      rot: 0,
      flipH: opts.flipH === true,
      flipV: opts.flipV === true,
    },
    ...(opts.kind !== 'textbox' ? { presetGeometry: opts.kind } : {}),
    ...(opts.kind !== 'textbox' && opts.adjustments ? { adjust: { ...opts.adjustments } } : {}),
    ...(opts.fillColor ? { fill: { type: 'solid' as const, color: opts.fillColor } } : {}),
    ...(opts.stroke
      ? {
          stroke: {
            fill: { type: 'solid' as const, color: opts.stroke.color },
            width: Math.round(opts.stroke.widthEmu),
          },
        }
      : {}),
    text: {
      paragraphs: opts.paragraphs?.length ? opts.paragraphs : [{ runs: [{ text: '' }] }],
      ...(autoFit ? { autofit: autoFit } : {}),
      ...(opts.bodyPr?.wrap === 'none' ? { wrap: false } : {}),
    },
  }
  slide.elements.push(el)
  slide.structureDirty = true
  return el
}

export interface NewTableCellProps {
  gridSpan?: number
  rowSpan?: number
  hMerge?: boolean
  vMerge?: boolean
  anchor?: 't' | 'ctr' | 'b'
}

export interface NewTableOptions {
  rows: number
  cols: number
  offset: EmuRect

  colWidthsEmu?: number[]
  rowHeightsEmu?: number[]

  cellProps?: Array<Array<NewTableCellProps | undefined>>
}

const DEFAULT_TABLE_STYLE_ID = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}'

export const MAX_INSERT_TABLE_DIM = 75

function clampInt(v: number, min: number, max: number, fallback = min): number {
  if (!Number.isFinite(v)) return fallback
  return Math.min(Math.max(min, Math.floor(v)), max)
}

export function buildTableXml(slide: Slide, opts: NewTableOptions): string {
  const id = nextCNvPrId(slide)

  const rows = clampInt(opts.rows, 1, MAX_INSERT_TABLE_DIM)
  const cols = clampInt(opts.cols, 1, MAX_INSERT_TABLE_DIM)

  const gridEmu = (v: number) => Math.max(1, Math.round(clampPosEmu(v)))
  const colW = gridEmu(Math.floor(clampPosEmu(opts.offset.cx) / cols))
  const rowH = gridEmu(Math.floor(clampPosEmu(opts.offset.cy) / rows))
  const colWs =
    opts.colWidthsEmu?.length === cols
      ? opts.colWidthsEmu.map(gridEmu)
      : Array.from({ length: cols }, () => colW)
  const rowHs =
    opts.rowHeightsEmu?.length === rows
      ? opts.rowHeightsEmu.map(gridEmu)
      : Array.from({ length: rows }, () => rowH)
  const grid = colWs.map((w) => `<a:gridCol w="${w}"/>`).join('')
  const cellXml = (r: number, c: number): string => {
    const p = opts.cellProps?.[r]?.[c]
    const attrs: string[] = []
    const gridSpan = p?.gridSpan !== undefined ? clampInt(p.gridSpan, 1, cols - c) : 1
    const rowSpan = p?.rowSpan !== undefined ? clampInt(p.rowSpan, 1, rows - r) : 1
    if (gridSpan > 1) attrs.push(`gridSpan="${gridSpan}"`)
    if (rowSpan > 1) attrs.push(`rowSpan="${rowSpan}"`)
    if (p?.hMerge) attrs.push('hMerge="1"')
    if (p?.vMerge) attrs.push('vMerge="1"')
    const tcPr = p?.anchor && p.anchor !== 't' ? `<a:tcPr anchor="${p.anchor}"/>` : '<a:tcPr/>'
    return `<a:tc${attrs.length ? ` ${attrs.join(' ')}` : ''}><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>${tcPr}</a:tc>`
  }
  const trs = rowHs
    .map(
      (h, r) =>
        `<a:tr h="${h}">${Array.from({ length: cols }, (_, c) => cellXml(r, c)).join('')}</a:tr>`,
    )
    .join('')
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}">${creationIdXml()}</p:cNvPr>` +
    '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
    `${generateXfrmXml({ offset: opts.offset, rot: 0, flipH: false, flipV: false }, 'p:xfrm')}` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
    `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${DEFAULT_TABLE_STYLE_ID}</a:tableStyleId></a:tblPr>` +
    `<a:tblGrid>${grid}</a:tblGrid>${trs}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  )
}

export interface NewTableCellSpec {
  paragraphs?: Paragraph[]

  gridSpan?: number

  rowSpan?: number

  hMerge?: boolean

  vMerge?: boolean

  fillColor?: string

  anchor?: 't' | 'ctr' | 'b'

  marginsEmu?: { l: number; t: number; r: number; b: number }
}

export interface NewTableGridOptions {
  offset: EmuRect
  colWidthsEmu: number[]
  rowHeightsEmu: number[]

  cells: NewTableCellSpec[][]

  border?: { color: string; widthEmu: number; scope?: 'all' | 'insideV' }
}

function tableCellXml(
  cell: NewTableCellSpec,
  colIdx: number,
  border: NewTableGridOptions['border'],
  maxGridSpan: number,
  maxRowSpan: number,
): string {
  const attrs: string[] = []

  const gridSpan = cell.gridSpan !== undefined ? clampInt(cell.gridSpan, 1, maxGridSpan) : 1
  const rowSpan = cell.rowSpan !== undefined ? clampInt(cell.rowSpan, 1, maxRowSpan) : 1
  if (gridSpan > 1) attrs.push(`gridSpan="${gridSpan}"`)
  if (rowSpan > 1) attrs.push(`rowSpan="${rowSpan}"`)
  if (cell.hMerge) attrs.push('hMerge="1"')
  if (cell.vMerge) attrs.push('vMerge="1"')
  const tcAttrs = attrs.length ? ` ${attrs.join(' ')}` : ''

  const tcPrAttrs: string[] = []
  const m = cell.marginsEmu
  if (m) {
    tcPrAttrs.push(
      `marL="${Math.round(m.l)}"`,
      `marR="${Math.round(m.r)}"`,
      `marT="${Math.round(m.t)}"`,
      `marB="${Math.round(m.b)}"`,
    )
  }
  if (cell.anchor && cell.anchor !== 't') tcPrAttrs.push(`anchor="${cell.anchor}"`)

  let lines = ''
  if (border) {
    const color = border.color.replace(/^#/, '').slice(0, 6).toUpperCase()
    const w = Math.max(1, Math.round(border.widthEmu))
    const ln = (tag: string) =>
      `<a:${tag} w="${w}" cap="flat"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:${tag}>`
    if ((border.scope ?? 'all') === 'all') {
      lines = ln('lnL') + ln('lnR') + ln('lnT') + ln('lnB')
    } else if (colIdx > 0 && !cell.hMerge) {

      lines = ln('lnL')
    }
  }
  const fill = cell.fillColor
    ? `<a:solidFill><a:srgbClr val="${cell.fillColor.replace(/^#/, '').slice(0, 6).toUpperCase()}"/></a:solidFill>`
    : ''
  const inner = lines + fill
  const tcPr = `<a:tcPr${tcPrAttrs.length ? ` ${tcPrAttrs.join(' ')}` : ''}${inner ? `>${inner}</a:tcPr>` : '/>'}`

  const paras = (
    cell.paragraphs?.length ? cell.paragraphs : [{ runs: [{ text: '' }] } as Paragraph]
  )
    .map((p) => generateParagraphXml(p))
    .join('')
  return `<a:tc${tcAttrs}><a:txBody><a:bodyPr/><a:lstStyle/>${paras}</a:txBody>${tcPr}</a:tc>`
}

export function buildTableGridXml(slide: Slide, opts: NewTableGridOptions): string {
  const id = nextCNvPrId(slide)
  const cols = opts.colWidthsEmu.length
  const grid = opts.colWidthsEmu
    .map((w) => `<a:gridCol w="${Math.max(1, Math.round(clampPosEmu(w)))}"/>`)
    .join('')
  const trs = opts.cells
    .map((row, r) => {
      const h = Math.max(1, Math.round(clampPosEmu(opts.rowHeightsEmu[r] ?? 1)))

      const tcs = row
        .map((cell, colIdx) =>
          tableCellXml(cell, colIdx, opts.border, cols - colIdx, opts.cells.length - r),
        )
        .join('')
      return `<a:tr h="${h}">${tcs}</a:tr>`
    })
    .join('')
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}">${creationIdXml()}</p:cNvPr>` +
    '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
    `${generateXfrmXml({ offset: opts.offset, rot: 0, flipH: false, flipV: false }, 'p:xfrm')}` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
    `<a:tbl><a:tblPr/><a:tblGrid>${grid}</a:tblGrid>${trs}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  )
}

const IMAGE_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
}

const IMAGE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'

export interface NewPictureOptions {

  bytes: Uint8Array

  ext: string
  offset: EmuRect

  name?: string

  descr?: string
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.byteLength !== b.byteLength) return false
  for (let i = 0; i < a.byteLength; i++) if (a[i] !== b[i]) return false
  return true
}

export function addImageMediaAndRel(
  opened: OpenedPptx,
  slide: Slide,
  bytes: Uint8Array,
  extRaw: string,
): { rid: string; mediaPath: string } | null {
  const { archive } = opened
  const ext = extRaw.toLowerCase()
  const mime = IMAGE_MIME[ext]
  if (!mime) return null

  let maxNum = 0
  let mediaPath: string | undefined
  for (const [path, existing] of archive.entries) {
    const m = /^ppt\/media\/image(\d+)\./.exec(path)
    if (!m) continue
    maxNum = Math.max(maxNum, Number(m[1]))
    if (mediaPath === undefined && path.endsWith(`.${ext}`) && sameBytes(existing, bytes)) {
      mediaPath = path
    }
  }
  if (mediaPath === undefined) {
    mediaPath = `ppt/media/image${maxNum + 1}.${ext}`
    archive.entries.set(mediaPath, bytes)
  }

  const ctPath = '[Content_Types].xml'
  const ct = archive.readText(ctPath)
  if (ct && !hasDefaultFor(ct, ext)) {
    const dflt = `<Default Extension="${ext}" ContentType="${mime}"/>`
    archive.entries.set(
      ctPath,
      Buffer.from(
        ct.replace('</Types>', () => `${dflt}</Types>`),
        'utf8',
      ),
    )
  }

  const relsPath = relsPathFor(slide.path)
  const rels =
    archive.readText(relsPath) ??
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  const maxRid = maxRelationshipIdNumber(rels)
  const rid = `rId${maxRid + 1}`
  const relXml = `<Relationship Id="${rid}" Type="${IMAGE_REL_TYPE}" Target="../media/${mediaPath.slice('ppt/media/'.length)}"/>`
  archive.entries.set(
    relsPath,
    Buffer.from(
      rels.replace('</Relationships>', () => `${relXml}</Relationships>`),
      'utf8',
    ),
  )
  return { rid, mediaPath }
}

export function addPicture(
  opened: OpenedPptx,
  slide: Slide,
  opts: NewPictureOptions,
): PictureElement | null {
  const added = addImageMediaAndRel(opened, slide, opts.bytes, opts.ext)
  if (!added) return null
  const { rid, mediaPath } = added

  const id = nextCNvPrId(slide)
  const name = opts.name ?? `Picture ${id}`
  const descrAttr = opts.descr ? ` descr="${escapeXmlAttr(opts.descr)}"` : ''
  const xml =
    `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${escapeXmlAttr(name)}"${descrAttr}>${creationIdXml()}</p:cNvPr>` +
    '<p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
    `<p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr>${generateXfrmXml({ offset: opts.offset, rot: 0, flipH: false, flipV: false })}` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'

  const el: PictureElement = {
    id: `picnew_${(insertCounter++).toString(36)}_${Date.now().toString(36)}`,
    type: 'picture',
    anchor: { spIndex: slide.elements.length, originalXml: xml, range: [0, 0] },
    transform: { offset: { ...opts.offset }, rot: 0, flipH: false, flipV: false },
    name,
    ...(opts.descr ? { descr: opts.descr } : {}),
    mediaRef: mediaPath,
  }
  slide.elements.push(el)
  slide.structureDirty = true
  return el
}

export function deleteElement(opened: OpenedPptx, slide: Slide, elementId: string): boolean {
  const idx = slide.elements.findIndex((e) => e.id === elementId)
  if (idx < 0) return false
  const removedXml = slide.elements[idx]!.anchor.originalXml
  slide.elements.splice(idx, 1)
  slide.structureDirty = true
  cleanupDeletedElementResources(opened, slide, removedXml)

  pruneTimingForSpids(slide, cNvPrIdsInXml(removedXml))
  return true
}

export function calcBoundingBox(elements: SlideElement[]): EmuRect {
  let minX = Infinity,
    minY = Infinity,
    maxX = -Infinity,
    maxY = -Infinity
  for (const el of elements) {
    const o = el.transform.offset
    minX = Math.min(minX, o.x)
    minY = Math.min(minY, o.y)
    maxX = Math.max(maxX, o.x + o.cx)
    maxY = Math.max(maxY, o.y + o.cy)
  }
  return { x: minX, y: minY, cx: maxX - minX, cy: maxY - minY }
}

export function buildGrpSpXml(slide: Slide, bbox: EmuRect, childrenXml: string): string {
  const id = nextCNvPrId(slide)
  const name = `Group ${id}`
  const { x, y, cx, cy } = bbox
  const grpXfrm =
    `<a:xfrm>` +
    `<a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/>` +
    `<a:chOff x="${x}" y="${y}"/><a:chExt cx="${cx}" cy="${cy}"/>` +
    `</a:xfrm>`
  return (
    `<p:grpSp>` +
    `<p:nvGrpSpPr><p:cNvPr id="${id}" name="${escapeXmlAttr(name)}">${creationIdXml()}</p:cNvPr>` +
    `<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr>${grpXfrm}</p:grpSpPr>` +
    childrenXml +
    `</p:grpSp>`
  )
}
