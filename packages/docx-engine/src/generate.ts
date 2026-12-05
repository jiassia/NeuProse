import { sdtCheckboxGlyphs, sdtCheckboxIsChecked, syncSdtCheckbox } from './checkbox-control'
import type {
  CellMargins,
  CharIndents,
  GeneratedBlock,
  ImageWrap,
  ParaFormat,
  ParaFrame,
  PropChangeInfo,
  RevisionInfo,
  Run,
  TabStop,
  TableCell,
  TableModel,
} from './types'
import { escapeXmlAttr, escapeXmlText } from './xml-utils'
import { resolvePropChangeXml } from './revision-xml'

export interface GenerateContext {

  headingStyleIds: Map<number, string>

  listParagraphStyleId?: string

  allocateHyperlinkRel: (href: string) => string

  allocateBookmarkId?: (name: string) => number

  allocateRevisionId?: () => string
}

const EMU_PER_PX = 9525
const EMU_PER_PT = 12700

export interface ImagePatch {

  widthPx?: number
  heightPx?: number

  align?: 'left' | 'center' | 'right' | null

  posOffsetX?: number
  posOffsetY?: number

  rotDeg?: number

  flipH?: boolean
  flipV?: boolean
}

export function patchImageParagraphXml(xml: string, patch: ImagePatch): string {
  let out = xml
  if (patch.rotDeg !== undefined || patch.flipH !== undefined || patch.flipV !== undefined) {

    out = out.replace(/(<pic:spPr[^>]*>[\s\S]*?)<a:xfrm([^>]*)>/, (_whole, prefix, attrs) => {
      let a = attrs as string
      const setAttr = (name: string, value: string | null) => {
        a = a.replace(new RegExp(`\\s*\\b${name}\\s*=\\s*(?:"[^"]*"|'[^']*')`), '')
        if (value != null) a += ` ${name}="${value}"`
      }
      if (patch.rotDeg !== undefined && Number.isFinite(patch.rotDeg)) {
        const norm = ((Math.round(patch.rotDeg) % 360) + 360) % 360
        setAttr('rot', norm ? String(norm * 60000) : null)
      }
      if (patch.flipH !== undefined) setAttr('flipH', patch.flipH ? '1' : null)
      if (patch.flipV !== undefined) setAttr('flipV', patch.flipV ? '1' : null)
      return `${prefix}<a:xfrm${a}>`
    })
  }
  if (patch.widthPx && patch.heightPx) {

    const toEmu = (px: number): number | null =>
      Number.isFinite(px) ? Math.max(1, Math.round(px * EMU_PER_PX)) : null
    const cx = toEmu(patch.widthPx)
    const cy = toEmu(patch.heightPx)
    if (cx !== null && cy !== null) {
      const resize = (tag: string) =>
        tag.replace(/cx="\d+"/, `cx="${cx}"`).replace(/cy="\d+"/, `cy="${cy}"`)
      out = out.replace(/<wp:extent[^>]*\/?>/, resize)
      out = out.replace(/<a:ext[^>]*\/>/, resize)
    }
  }

  {
    const rotM = /<pic:spPr[^>]*>[\s\S]*?<a:xfrm[^>]*?\brot="(-?\d+)"/.exec(out)
    const extM = /<wp:extent[^>]*?\bcx="(\d+)"[^>]*?\bcy="(\d+)"/.exec(out)
    const touchRot = patch.rotDeg !== undefined
    const touchSize = !!(patch.widthPx && patch.heightPx)
    if (extM && (touchRot || (touchSize && rotM))) {
      const rad = (((rotM ? Number(rotM[1]) : 0) / 60000) * Math.PI) / 180
      const cx = Number(extM[1])
      const cy = Number(extM[2])
      const bw = Math.abs(cx * Math.cos(rad)) + Math.abs(cy * Math.sin(rad))
      const bh = Math.abs(cx * Math.sin(rad)) + Math.abs(cy * Math.cos(rad))
      const dx = Math.max(0, Math.round((bw - cx) / 2))
      const dy = Math.max(0, Math.round((bh - cy) / 2))
      const ee = `<wp:effectExtent l="${dx}" t="${dy}" r="${dx}" b="${dy}"/>`
      if (/<wp:effectExtent\b[^>]*\/>/.test(out))
        out = out.replace(/<wp:effectExtent\b[^>]*\/>/, ee)
      else out = out.replace(/(<wp:extent\b[^>]*\/?>)/, `$1${ee}`)
    }
  }
  if (patch.align !== undefined) {
    out = out.replace(/<w:jc w:val="[^"]*"\/>/, '')
    out = out.replace(/<w:pPr\s*\/>/, '<w:pPr></w:pPr>')
    const align = patch.align === 'left' ? null : patch.align
    if (align) {
      const jc = `<w:jc w:val="${align}"/>`
      const pPr = /(<w:pPr[^>]*>)([\s\S]*?)<\/w:pPr>/.exec(out)
      if (pPr) {

        const [whole, open, inner] = pPr
        const rPrIdx = inner.indexOf('<w:rPr>')
        const patched =
          rPrIdx === -1 ? inner + jc : inner.slice(0, rPrIdx) + jc + inner.slice(rPrIdx)
        out =
          out.slice(0, pPr.index) +
          open +
          patched +
          '</w:pPr>' +
          out.slice(pPr.index + whole.length)
      } else {
        out = out.replace(/(<w:p(?: [^>]*)?>)/, `$1<w:pPr>${jc}</w:pPr>`)
      }
    }
  }

  const finiteOffset = (v: number): number | null => (Number.isFinite(v) ? Math.round(v) : null)
  if (patch.posOffsetX !== undefined) {
    const x = finiteOffset(patch.posOffsetX)
    if (x !== null) {
      out = out.replace(
        /(<wp:positionH[^>]*>[\s\S]*?)<wp:posOffset>-?\d+<\/wp:posOffset>([\s\S]*?<\/wp:positionH>)/,
        `$1<wp:posOffset>${x}</wp:posOffset>$2`,
      )
    }
  }
  if (patch.posOffsetY !== undefined) {
    const y = finiteOffset(patch.posOffsetY)
    if (y !== null) {
      out = out.replace(
        /(<wp:positionV[^>]*>[\s\S]*?)<wp:posOffset>-?\d+<\/wp:posOffset>([\s\S]*?<\/wp:positionV>)/,
        `$1<wp:posOffset>${y}</wp:posOffset>$2`,
      )
    }
  }
  return out
}

const WRAP_ELEMENT_RE =
  /<wp:wrapNone\s*\/>|<wp:wrapSquare[^>]*\/>|<wp:wrapTight[^>]*\/>|<wp:wrapThrough[^>]*\/>|<wp:wrapTopAndBottom\s*\/>|<wp:wrapSquare[\s\S]*?<\/wp:wrapSquare>|<wp:wrapTight[\s\S]*?<\/wp:wrapTight>|<wp:wrapThrough[\s\S]*?<\/wp:wrapThrough>|<wp:wrapTopAndBottom[\s\S]*?<\/wp:wrapTopAndBottom>/g

export function applyImageZOrder(xml: string, zOrder?: number): string {
  return xml.replace(/(<wp:anchor[^>]*?relativeHeight=")\d+(")/, `$1${251658240 + (zOrder ?? 0)}$2`)
}

export function applyImageWrap(
  xml: string,
  wrap: ImageWrap | null,
  posOffset?: { x: number; y: number; relativeTo?: 'page' | 'margin' },
  marginAlign?: { h: 'left' | 'center' | 'right'; v: 'top' | 'center' | 'bottom' },
  zOrder?: number,
): string {
  const hasAnchor = /<wp:anchor[\s>]/.test(xml)

  const existingWrap = xml.match(WRAP_ELEMENT_RE)?.[0]
  let out = xml
    .replace(/<wp:simplePos[^>]*\/>/, '')
    .replace(/<wp:positionH[\s\S]*?<\/wp:positionH>/, '')
    .replace(/<wp:positionV[\s\S]*?<\/wp:positionV>/, '')
    .replace(WRAP_ELEMENT_RE, '')

  if (!wrap) {
    if (!hasAnchor) return xml
    out = out.replace(/<wp:anchor[^>]*>/, '<wp:inline distT="0" distB="0" distL="0" distR="0">')
    return out.replace(/<\/wp:anchor>/, '</wp:inline>')
  }

  const behind = wrap === 'behind' ? '1' : '0'
  const isSide =
    wrap === 'square-left' ||
    wrap === 'square-right' ||
    wrap === 'tight-left' ||
    wrap === 'tight-right' ||
    wrap === 'through-left' ||
    wrap === 'through-right'
  let position: string
  if (posOffset !== undefined) {
    const relH = posOffset.relativeTo ?? 'column'
    const relV = posOffset.relativeTo ?? 'paragraph'
    position =
      '<wp:simplePos x="0" y="0"/>' +
      `<wp:positionH relativeFrom="${relH}"><wp:posOffset>${Math.round(posOffset.x)}</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="${relV}"><wp:posOffset>${Math.round(posOffset.y)}</wp:posOffset></wp:positionV>`
  } else if (marginAlign !== undefined) {
    position =
      '<wp:simplePos x="0" y="0"/>' +
      `<wp:positionH relativeFrom="margin"><wp:align>${marginAlign.h}</wp:align></wp:positionH>` +
      `<wp:positionV relativeFrom="margin"><wp:align>${marginAlign.v}</wp:align></wp:positionV>`
  } else {
    const hAlign = wrap.endsWith('-right') ? 'right' : wrap === 'topBottom' ? 'center' : 'left'
    position =
      '<wp:simplePos x="0" y="0"/>' +
      `<wp:positionH relativeFrom="column"><wp:align>${hAlign}</wp:align></wp:positionH>` +
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
  }
  const keepKind = wrap.startsWith('tight-')
    ? 'wp:wrapTight'
    : wrap.startsWith('through-')
      ? 'wp:wrapThrough'
      : null
  const wrapElement =
    keepKind && existingWrap?.startsWith(`<${keepKind}`)
      ? existingWrap
      : isSide
        ? '<wp:wrapSquare wrapText="bothSides"/>'
        : wrap === 'topBottom'
          ? '<wp:wrapTopAndBottom/>'
          : '<wp:wrapNone/>'
  const anchorOpen =
    `<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0"` +
    ` relativeHeight="${251658240 + (zOrder ?? 0)}" behindDoc="${behind}" locked="0" layoutInCell="1" allowOverlap="1">`
  if (hasAnchor) {
    out = out.replace(/<wp:anchor[^>]*>/, anchorOpen)
  } else {
    out = out.replace(/<wp:inline[^>]*>/, anchorOpen).replace(/<\/wp:inline>/, '</wp:anchor>')
  }
  out = out.replace(/(<wp:anchor[^>]*>)/, `$1${position}`)

  if (/<wp:docPr/.test(out)) return out.replace(/<wp:docPr/, `${wrapElement}<wp:docPr`)
  return out.replace(/<a:graphic[\s>]/, (m) => `${wrapElement}${m}`)
}

function boxDrawingSegments(paragraphXml: string): Array<{ start: number; end: number }> {
  return xmlSegments(paragraphXml, 'w:drawing', 0, paragraphXml.length).filter((seg) =>
    isBoxDrawing(paragraphXml.slice(seg.start, seg.end)),
  )
}

export interface ShapeDrawingLocation {

  shapeId?: string

  boxIndex: number
}

function shapeDrawingSegment(
  paragraphXml: string,
  location: ShapeDrawingLocation,
): { start: number; end: number } | null {
  if (location.shapeId) {

    const found = xmlSegments(paragraphXml, 'w:drawing', 0, paragraphXml.length).find(
      (seg) =>
        /<(?:wps|pic):cNvPr\b[^>]*\bid="([^"]+)"/.exec(
          paragraphXml.slice(seg.start, seg.end),
        )?.[1] === location.shapeId,
    )
    return found ?? null
  }
  return boxDrawingSegments(paragraphXml)[location.boxIndex] ?? null
}

function setAnchorRank(drawingXml: string, zOrder: number): string {
  return drawingXml.replace(/<wp:anchor[^>]*>/, (tag) =>
    tag.replace(/relativeHeight="\d+"/, `relativeHeight="${251658240 + zOrder}"`),
  )
}

export function applyShapeZOrderAt(
  paragraphXml: string,
  location: ShapeDrawingLocation,
  zOrder: number,
): string {
  const seg = shapeDrawingSegment(paragraphXml, location)
  if (!seg) return paragraphXml
  const next = setAnchorRank(paragraphXml.slice(seg.start, seg.end), zOrder)
  return paragraphXml.slice(0, seg.start) + next + paragraphXml.slice(seg.end)
}

export function applyShapeWrapAt(
  paragraphXml: string,
  location: ShapeDrawingLocation,
  wrap: ImageWrap | null,
  zOrder?: number,
): string {
  const seg = shapeDrawingSegment(paragraphXml, location)
  if (!seg) return paragraphXml
  const drawing = paragraphXml.slice(seg.start, seg.end)
  const hasAnchor = /<wp:anchor[\s>]/.test(drawing)
  let next: string
  if (wrap === null) {
    if (!hasAnchor) return paragraphXml
    next = drawing
      .replace(/<wp:simplePos[^>]*\/>/, '')
      .replace(/<wp:positionH[\s\S]*?<\/wp:positionH>/, '')
      .replace(/<wp:positionV[\s\S]*?<\/wp:positionV>/, '')
      .replace(WRAP_ELEMENT_RE, '')
      .replace(/<wp:anchor[^>]*>/, '<wp:inline distT="0" distB="0" distL="0" distR="0">')
      .replace(/<\/wp:anchor>/, '</wp:inline>')
  } else if (!hasAnchor) {
    next = applyImageWrap(drawing, wrap, undefined, undefined, zOrder)
  } else {
    next = swapAnchorWrap(drawing, wrap, zOrder)
  }
  return paragraphXml.slice(0, seg.start) + next + paragraphXml.slice(seg.end)
}

export function swapAnchorWrap(drawingXml: string, wrap: ImageWrap, zOrder?: number): string {
  const behind = wrap === 'behind' ? '1' : '0'
  const wrapElement =
    wrap === 'front' || wrap === 'behind'
      ? '<wp:wrapNone/>'
      : wrap === 'topBottom'
        ? '<wp:wrapTopAndBottom/>'
        : '<wp:wrapSquare wrapText="bothSides"/>'
  let next = drawingXml
    .replace(WRAP_ELEMENT_RE, '')
    .replace(/<wp:anchor[^>]*>/, (tag) =>
      tag.includes('behindDoc=')
        ? tag.replace(/behindDoc="[^"]*"/, `behindDoc="${behind}"`)
        : tag.replace(/<wp:anchor/, `<wp:anchor behindDoc="${behind}"`),
    )
  if (zOrder !== undefined) next = setAnchorRank(next, zOrder)
  return /<wp:docPr/.test(next)
    ? next.replace(/<wp:docPr/, `${wrapElement}<wp:docPr`)
    : next.replace(/<a:graphic[\s>]/, (m) => `${wrapElement}${m}`)
}

interface XmlTextNode {
  start: number
  end: number
  open: string
  close: string
  text: string
}

function decodeXmlText(text: string): string {
  return text
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_m, dec: string) => {
      const cp = Number(dec)
      if (!Number.isFinite(cp) || cp < 0 || cp > 0x10ffff || (cp >= 0xd800 && cp <= 0xdfff))
        return _m
      return String.fromCodePoint(cp)
    })
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex: string) => {
      const cp = parseInt(hex, 16)
      if (!Number.isFinite(cp) || cp < 0 || cp > 0x10ffff || (cp >= 0xd800 && cp <= 0xdfff))
        return _m
      return String.fromCodePoint(cp)
    })
    .replace(/&amp;/g, '&')
}

function textNodes(xml: string, tag: 'w:t' | 'm:t'): XmlTextNode[] {
  const nodes: XmlTextNode[] = []

  const re = new RegExp(`<${tag}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/${tag}>`, 'g')
  let match: RegExpExecArray | null
  while ((match = re.exec(xml)) !== null) {
    const openEnd = match[0].indexOf('>') + 1
    const closeStart = match[0].lastIndexOf(`</${tag}>`)
    nodes.push({
      start: match.index,
      end: match.index + match[0].length,
      open: match[0].slice(0, openEnd),
      close: match[0].slice(closeStart),
      text: decodeXmlText(match[1]),
    })
  }

  if (tag === 'w:t') {
    const selfRe = /<w:t(?:\s[^>]*)?\/>/g
    while ((match = selfRe.exec(xml)) !== null) {
      nodes.push({
        start: match.index,
        end: match.index + match[0].length,
        open: match[0],
        close: '',
        text: '',
      })
    }
    nodes.sort((a, b) => a.start - b.start)
  }
  return nodes
}

function distributeText(value: string, nodes: XmlTextNode[]): string[] {
  if (nodes.length === 0) return []
  const parts: string[] = []
  let cursor = 0
  for (let i = 0; i < nodes.length; i++) {
    if (i === nodes.length - 1) {
      parts.push(value.slice(cursor))
      break
    }
    const length = nodes[i].text.length
    parts.push(value.slice(cursor, cursor + length))
    cursor += length
  }
  return parts
}

function replaceTextNodes(
  xml: string,
  replacements: ReadonlyArray<{ node: XmlTextNode; text: string }>,
): string {
  let out = xml
  for (const { node, text } of [...replacements].sort((a, b) => b.node.start - a.node.start)) {

    const hasEdgeWs =
      text.length > 0 &&
      (/^\s|\s$/.test(text) || text.startsWith('\u200B') || text.endsWith('\u200B'))
    const open =
      /xml:space\s*=/.test(node.open) || !hasEdgeWs
        ? node.open
        : node.open.replace(/<w:t(?=[\s>/])/, '<w:t xml:space="preserve"')

    const close = node.close || `</w:t>`
    const openPaired = node.close ? open : open.replace(/\/>$/, '>')
    const replacement = openPaired + escapeXmlText(text) + close
    out = out.slice(0, node.start) + replacement + out.slice(node.end)
  }
  return out
}

export interface FieldTextPatch {
  left?: string
  right?: string
}

export function patchFieldParagraphXml(xml: string, patch: FieldTextPatch): string {
  const nodes = textNodes(xml, 'w:t')
  if (nodes.length === 0) return xml

  const tabStarts: number[] = []

  const tabRe = /<w:tab\s*\/>|<w:tab>\s*<\/w:tab>/g
  let tabMatch: RegExpExecArray | null
  while ((tabMatch = tabRe.exec(xml)) !== null) tabStarts.push(tabMatch.index)
  const lastTab = tabStarts.length > 0 ? tabStarts[tabStarts.length - 1] : -1
  if (patch.right !== undefined && lastTab === -1) return xml
  let leftFrom = -1
  if (tabStarts.length >= 2) {
    const firstSeg = nodes
      .filter((node) => node.start < tabStarts[0])
      .map((node) => node.text)
      .join('')
      .trim()
    if (/^\S{1,15}$/.test(firstSeg)) leftFrom = tabStarts[0]
  }
  const leftNodes =
    lastTab === -1 ? nodes : nodes.filter((node) => node.start > leftFrom && node.start < lastTab)
  const rightNodes = lastTab === -1 ? [] : nodes.filter((node) => node.start > lastTab)
  if (patch.left !== undefined && leftNodes.length === 0) return xml
  if (patch.right !== undefined && rightNodes.length === 0) return xml

  const replacements: Array<{ node: XmlTextNode; text: string }> = []
  if (patch.left !== undefined) {
    distributeText(patch.left, leftNodes).forEach((text, i) => {
      replacements.push({ node: leftNodes[i], text })
    })
  }
  if (patch.right !== undefined) {
    distributeText(patch.right, rightNodes).forEach((text, i) => {
      replacements.push({ node: rightNodes[i], text })
    })
  }
  return replaceTextNodes(xml, replacements)
}

export function patchMathTokens(xml: string, tokens: readonly string[]): string {
  const nodes = textNodes(xml, 'm:t')
  if (nodes.length === 0 || nodes.length !== tokens.length) return xml
  return replaceTextNodes(
    xml,
    nodes.map((node, i) => ({ node, text: tokens[i] })),
  )
}

export function xmlSegments(
  xml: string,
  tag: string,
  from: number,
  to: number,
): Array<{ start: number; end: number }> {
  const openPrefix = '<' + tag
  const closeTag = '</' + tag + '>'
  const segs: Array<{ start: number; end: number }> = []
  let depth = 0
  let segStart = -1
  let i = from
  while (i < to) {
    const o = xml.indexOf(openPrefix, i)
    const c = xml.indexOf(closeTag, i)
    const hasOpen = o !== -1 && o < to
    const hasClose = c !== -1 && c < to

    if (!hasOpen && !hasClose) break
    if (hasOpen && (!hasClose || o < c)) {
      const after = xml.charAt(o + openPrefix.length)
      if (after !== '>' && after !== ' ' && after !== '/') {
        i = o + openPrefix.length
        continue
      }
      const gt = xml.indexOf('>', o)
      if (gt !== -1 && xml.charAt(gt - 1) === '/') {
        if (depth === 0) segs.push({ start: o, end: gt + 1 })
        i = gt + 1
        continue
      }
      if (depth === 0) segStart = o
      depth++
      i = o + openPrefix.length
    } else if (depth === 0) {
      break
    } else {
      depth--
      if (depth === 0) segs.push({ start: segStart, end: c + closeTag.length })
      if (depth < 0) break
      i = c + closeTag.length
    }
  }
  return segs
}

function patchCellXml(tcXml: string, paras: readonly CellParaPatch[]): string | null {
  if (tcXml.indexOf('<w:tbl', 1) !== -1) return null
  const openTag = /^<w:tc(?: [^>]*)?>/.exec(tcXml)?.[0]
  if (!openTag) return null
  const tcPr = /<w:tcPr[\s\S]*?<\/w:tcPr>|<w:tcPr[^>]*\/>/.exec(tcXml)?.[0] ?? ''
  const originals = xmlSegments(tcXml, 'w:p', openTag.length, tcXml.length).map((seg) =>
    tcXml.slice(seg.start, seg.end),
  )
  const pPrOf = (pXml: string) => /<w:pPr[\s\S]*?<\/w:pPr>|<w:pPr[^>]*\/>/.exec(pXml)?.[0] ?? ''
  const firstPPr = pPrOf(originals[0] ?? '')
  const firstRun = /<w:r(?: [^>]*)?>[\s\S]*?<\/w:r>/.exec(originals[0] ?? '')?.[0] ?? ''
  const rPr = /<w:rPr[\s\S]*?<\/w:rPr>/.exec(firstRun)?.[0] ?? ''

  const drawingRuns = tcXml.includes('<w:drawing')
    ? xmlSegments(tcXml, 'w:r', 0, tcXml.length)
        .map((seg) => tcXml.slice(seg.start, seg.end))
        .filter((r) => r.includes('<w:drawing'))
        .join('')
    : ''

  const mediaRIds = (xml: string) =>
    [...xml.matchAll(/<(?:a:blip|v:imagedata)\b[^>]*\br:(?:embed|link|id)="([^"]+)"/g)].map(
      (m) => m[1],
    )
  const DRAWING_TAGS = new Set(['mc:AlternateContent', 'w:drawing', 'w:pict', 'w:object'])
  const carriedRunsOf = (pXml: string, emittedMedia: Set<string>) => {

    const isTwin = (payload: string) => {
      const ids = mediaRIds(payload)
      return (
        ids.length > 0 &&
        ids.every((id) => emittedMedia.has(id)) &&
        !/<w:txbxContent[\s>]|<v:textbox[\s>]/.test(payload)
      )
    }
    return xmlSegments(pXml, 'w:r', 0, pXml.length)
      .map((seg) => pXml.slice(seg.start, seg.end))
      .filter((r) => /<wp:anchor[\s>]|<w:pict[\s>]|<w:object[\s>]/.test(r))
      .map((r) => {
        const open = /^<w:r(?:\s[^>]*)?>/.exec(r)?.[0]
        if (!open) return ''
        const kept = splitXmlChildren(r.slice(open.length, r.length - '</w:r>'.length)).filter(
          (c) => DRAWING_TAGS.has(c.name) && !isTwin(c.xml),
        )
        return kept.length > 0 ? `<w:r>${kept.map((c) => c.xml).join('')}</w:r>` : ''
      })
      .join('')
  }
  const aligned = paras.length === originals.length
  const body = paras
    .map((entry, i) => {
      if (entry === null) return originals[i] ?? ''
      if (typeof entry === 'string') {
        const keep = i === 0 ? drawingRuns : ''
        return entry === ''
          ? `<w:p>${firstPPr}${keep}</w:p>`
          : `<w:p>${firstPPr}<w:r>${rPr}${cellRunContentXml(entry)}</w:r>${keep}</w:p>`
      }
      const template = originals[Math.min(i, originals.length - 1)] ?? ''
      const pPr = entry.format
        ? mergeCellParaFormat(pPrOf(template), entry.format, entry.original)
        : pPrOf(template)
      const emitted = entry.xml ?? runsXml(entry.runs, null)
      const emittedMedia = new Set(mediaRIds(emitted))
      const keep = aligned
        ? carriedRunsOf(template, emittedMedia)
        : i === 0
          ? originals.map((p) => carriedRunsOf(p, emittedMedia)).join('')
          : ''
      return `<w:p>${pPr}${emitted}${keep}</w:p>`
    })
    .join('')
  return openTag + tcPr + body + '</w:tc>'
}

function cellRunContentXml(text: string): string {
  const CONTROL: Record<string, string> = {
    '\t': '<w:tab/>',
    '\n': '<w:br/>',
    '\f': '<w:br w:type="page"/>',
    '\v': '<w:br w:type="column"/>',
    '\u001e': '<w:br w:type="textWrapping" w:clear="all"/>',
    '\u2011': '<w:noBreakHyphen/>',
    '\u00ad': '<w:softHyphen/>',
  }
  // eslint-disable-next-line no-control-regex
  const parts = text.split(/([\t\n\f\v\u001e\u2011\u00ad])/)
  return parts
    .map((seg) =>
      seg === '' ? '' : (CONTROL[seg] ?? `<w:t xml:space="preserve">${escapeXmlText(seg)}</w:t>`),
    )
    .join('')
}

export type CellParaPatch =
  | string
  | {
      runs: Run[]

      xml?: string

      format?: ParaFormat
      original?: ParaFormat
    }
  | null

export type CellTextsPatch =
  | readonly CellParaPatch[]
  | {

      paras?: readonly string[] | null

      nested?: ReadonlyArray<ReadonlyArray<
        ReadonlyArray<readonly CellParaPatch[] | null | undefined> | null | undefined
      > | null>
    }

export function patchTableCellTexts(
  tableXml: string,
  texts: ReadonlyArray<ReadonlyArray<CellTextsPatch | null | undefined> | null | undefined>,
): string {
  const trSegs = xmlSegments(tableXml, 'w:tr', 0, tableXml.length)
  let out = ''
  let cursor = 0
  trSegs.forEach((tr, r) => {
    const rowTexts = texts[r]
    if (!rowTexts) return
    const tcSegs = xmlSegments(tableXml, 'w:tc', tr.start, tr.end)
    tcSegs.forEach((tc, c) => {
      const entry = rowTexts[c]
      if (entry == null) return
      const tcXml = tableXml.slice(tc.start, tc.end)
      const patched = Array.isArray(entry)
        ? patchCellXml(tcXml, entry as CellParaPatch[])
        : patchNestedInCell(tcXml, (entry as { nested?: unknown }).nested as never)
      if (patched === null) return
      out += tableXml.slice(cursor, tc.start) + patched
      cursor = tc.end
    })
  })
  return out + tableXml.slice(cursor)
}

function patchNestedInCell(
  tcXml: string,
  nested:
    | ReadonlyArray<ReadonlyArray<
        ReadonlyArray<readonly CellParaPatch[] | null | undefined> | null | undefined
      > | null>
    | undefined,
): string | null {
  if (!nested || nested.length === 0) return null
  const openTag = /^<w:tc(?: [^>]*)?>/.exec(tcXml)?.[0]
  if (!openTag) return null
  const tblSegs = xmlSegments(tcXml, 'w:tbl', openTag.length, tcXml.length)
  if (tblSegs.length === 0) return null
  let out = ''
  let cursor = 0
  tblSegs.forEach((seg, i) => {
    const grid = nested[i]
    if (!grid) return
    out +=
      tcXml.slice(cursor, seg.start) + patchTableCellTexts(tcXml.slice(seg.start, seg.end), grid)
    cursor = seg.end
  })
  return out + tcXml.slice(cursor)
}

export interface TextboxParaPatch {
  runs: Run[]
  align?: 'left' | 'center' | 'right' | 'justify' | 'distribute' | null

  numPr?: { numId: string; ilvl: number } | null

  indentLeft?: number | null
}

function paraPlainText(pXml: string): string {
  let out = ''
  const re =
    /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\s*\/>|<w:tab>\s*<\/w:tab>|<w:br\/>|<w:cr\/>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(pXml)) !== null) {
    if (m[0].startsWith('<w:tab')) out += '\t'
    else if (m[0] === '<w:br/>' || m[0] === '<w:cr/>') out += '\n'
    else {
      out += m[1]
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .replace(/&amp;/g, '&')
    }
  }
  return out
}

function pPrWithNumPr(pPr: string, numPr: TextboxParaPatch['numPr']): string {
  const out = pPr.replace(/<w:pPr([^>]*)\/>/, '<w:pPr$1></w:pPr>')
  const stripped = out.replace(/<w:numPr>[\s\S]*?<\/w:numPr>/, '').replace(/<w:numPr\/>/, '')
  if (!numPr) return stripped === '<w:pPr></w:pPr>' ? '' : stripped
  const num = `<w:numPr><w:ilvl w:val="${numPr.ilvl}"/><w:numId w:val="${numPr.numId}"/></w:numPr>`
  const styleEnd = stripped.indexOf('<w:pStyle ')
  const afterStyle = styleEnd === -1 ? -1 : stripped.indexOf('/>', styleEnd)
  const pPrOpen = stripped.indexOf('>')
  const insertAt = afterStyle !== -1 ? afterStyle + 2 : pPrOpen !== -1 ? pPrOpen + 1 : -1
  if (insertAt === -1) return `<w:pPr>${num}</w:pPr>`
  return stripped.slice(0, insertAt) + num + stripped.slice(insertAt)
}

function pPrWithIndLeft(pPr: string, left: number | null): string {
  let out = pPr.replace(/<w:pPr([^>]*)\/>/, '<w:pPr$1></w:pPr>')
  const value = left == null ? '' : ` w:left="${left}" w:leftChars="0"`
  const ind = /<w:ind\b([^>]*)\/>/.exec(out)
  if (ind) {
    const attrs = ind[1].replace(/\s+w:(left|start|leftChars|startChars)="[^"]*"/g, '')
    const next = `${attrs}${value}`
    out = out.replace(ind[0], next.trim() ? `<w:ind${next}/>` : '')
  } else if (left != null) {
    const tag = `<w:ind${value}/>`
    if (!out) return `<w:pPr>${tag}</w:pPr>`
    const at = [out.indexOf('<w:jc '), out.indexOf('<w:rPr')].filter((i) => i !== -1)
    const insertAt = at.length ? Math.min(...at) : out.lastIndexOf('</w:pPr>')
    out = out.slice(0, insertAt) + tag + out.slice(insertAt)
  }
  return out === '<w:pPr></w:pPr>' ? '' : out
}

function pPrWithJc(pPr: string, align: TextboxParaPatch['align']): string {
  const out = pPr.replace(/<w:pPr([^>]*)\/>/, '<w:pPr$1></w:pPr>').replace(/<w:jc [^>]*\/>/, '')
  const jcVal = align === 'justify' ? 'both' : align
  if (!jcVal) return out === '<w:pPr></w:pPr>' ? '' : out
  const jc = `<w:jc w:val="${jcVal}"/>`
  if (!out) return `<w:pPr>${jc}</w:pPr>`

  const rPrIdx = out.indexOf('<w:rPr')
  const insertAt = rPrIdx === -1 ? out.lastIndexOf('</w:pPr>') : rPrIdx
  return out.slice(0, insertAt) + jc + out.slice(insertAt)
}

function patchTxbxContent(
  segXml: string,
  paras: ReadonlyArray<TextboxParaPatch | null | undefined>,
): string {
  const open = /^<w:txbxContent(?: [^>]*)?>/.exec(segXml)?.[0]
  if (!open) return segXml
  const pSegs = xmlSegments(segXml, 'w:p', open.length, segXml.length - '</w:txbxContent>'.length)
  if (pSegs.length === 0) return segXml
  const originals = pSegs.map((s) => segXml.slice(s.start, s.end))
  const parts: string[] = []
  for (let i = 0; i < paras.length; i++) {
    const patch = paras[i]
    if (patch == null) {
      if (i < originals.length) parts.push(originals[i])
      continue
    }
    const template = originals[Math.min(i, originals.length - 1)]
    let pPr = /<w:pPr[\s\S]*?<\/w:pPr>|<w:pPr[^>]*\/>/.exec(template)?.[0] ?? ''
    if (patch.numPr !== undefined) pPr = pPrWithNumPr(pPr, patch.numPr)
    if (patch.indentLeft !== undefined) pPr = pPrWithIndLeft(pPr, patch.indentLeft)
    if (patch.align !== undefined) pPr = pPrWithJc(pPr, patch.align)

    parts.push(`<w:p>${pPr}${runsXml(patch.runs, null)}</w:p>`)
  }
  return open + parts.join('') + '</w:txbxContent>'
}

export interface TextboxParasPatchSet {
  byIndex?: ReadonlyArray<ReadonlyArray<TextboxParaPatch | null | undefined> | null | undefined>
  inject?: ReadonlyArray<{ shapeId: string; paras: TextboxParaPatch[] }>
}

export function patchTextboxParas(paragraphXml: string, patches: TextboxParasPatchSet): string {
  const byIndex = patches.byIndex ?? []
  const segs = xmlSegments(paragraphXml, 'w:txbxContent', 0, paragraphXml.length)
  let xml = paragraphXml
  if (segs.length > 0 && byIndex.length > 0) {
    const fallbacks: Array<{ start: number; end: number }> = []
    const fbRe = /<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g
    let fb: RegExpExecArray | null
    while ((fb = fbRe.exec(paragraphXml)) !== null) {
      fallbacks.push({ start: fb.index, end: fb.index + fb[0].length })
    }
    const inFallback = (pos: number) => fallbacks.some((f) => pos >= f.start && pos < f.end)

    let out = ''
    let cursor = 0
    let ordinal = -1
    let current: ReadonlyArray<TextboxParaPatch | null | undefined> | null = null
    for (const seg of segs) {

      if (!inFallback(seg.start)) current = byIndex[++ordinal] ?? null
      if (current == null) continue
      out +=
        paragraphXml.slice(cursor, seg.start) +
        patchTxbxContent(paragraphXml.slice(seg.start, seg.end), current)
      cursor = seg.end
    }
    xml = out + paragraphXml.slice(cursor)
  }
  for (const entry of patches.inject ?? []) xml = injectShapeText(xml, entry)
  return xml
}

function injectShapeText(
  paragraphXml: string,
  entry: { shapeId: string; paras: TextboxParaPatch[] },
): string {
  for (const seg of xmlSegments(paragraphXml, 'wps:wsp', 0, paragraphXml.length)) {
    let shapeXml = paragraphXml.slice(seg.start, seg.end)
    const id = /<wps:cNvPr\b[^>]*\bid="([^"]+)"/.exec(shapeXml)?.[1]
    if (id !== entry.shapeId) continue
    if (shapeXml.includes('<wps:txbx')) {
      const content = xmlSegments(shapeXml, 'w:txbxContent', 0, shapeXml.length)[0]
      if (!content) return paragraphXml
      shapeXml =
        shapeXml.slice(0, content.start) +
        patchTxbxContent(shapeXml.slice(content.start, content.end), entry.paras) +
        shapeXml.slice(content.end)
    } else {
      const body = entry.paras
        .map(
          (p) =>
            `<w:p>${pPrWithJc(pPrWithIndLeft('', p.indentLeft ?? null), p.align)}${runsXml(p.runs, null)}</w:p>`,
        )
        .join('')
      const txbx = `<wps:txbx><w:txbxContent>${body}</w:txbxContent></wps:txbx>`
      const bodyPrAt = shapeXml.search(/<wps:bodyPr[\s/>]/)
      shapeXml =
        bodyPrAt === -1
          ? shapeXml.replace('</wps:wsp>', `${txbx}<wps:bodyPr anchor="ctr"/></wps:wsp>`)
          : shapeXml.slice(0, bodyPrAt) +
            txbx +
            shapeXml
              .slice(bodyPrAt)
              .replace(/<wps:bodyPr\b(?![^>]*\banchor=")/, '<wps:bodyPr anchor="ctr"')
    }
    return paragraphXml.slice(0, seg.start) + shapeXml + paragraphXml.slice(seg.end)
  }
  return paragraphXml
}

function setShapeExt(drawingXml: string, size: { cx?: number; cy?: number }): string {
  const spPr = /<wps:spPr(?:\s[^>]*)?>[\s\S]*?<\/wps:spPr>|<wps:spPr(?:\s[^>]*)?\/>/.exec(
    drawingXml,
  )
  if (!spPr) return drawingXml
  const tag = /<a:ext\b[^>]*?(?:\/>|><\/a:ext>)/.exec(spPr[0])
  if (!tag) return drawingXml
  const cx = size.cx ?? /\bcx="(\d+)"/.exec(tag[0])?.[1]
  const cy = size.cy ?? /\bcy="(\d+)"/.exec(tag[0])?.[1]
  if (cx == null || cy == null) return drawingXml
  const resized = `<a:ext cx="${cx}" cy="${cy}"/>`
  return (
    drawingXml.slice(0, spPr.index) +
    spPr[0].slice(0, tag.index) +
    resized +
    spPr[0].slice(tag.index + tag[0].length) +
    drawingXml.slice(spPr.index + spPr[0].length)
  )
}

export function patchTextboxHeights(
  paragraphXml: string,
  heightsPx: ReadonlyArray<number | null | undefined>,
): string {
  if (heightsPx.every((height) => height == null)) return paragraphXml
  const drawings = xmlSegments(paragraphXml, 'w:drawing', 0, paragraphXml.length)
  let out = ''
  let cursor = 0
  let boxIndex = -1
  for (const drawing of drawings) {
    const drawingXml = paragraphXml.slice(drawing.start, drawing.end)
    if (!drawingXml.includes('<w:txbxContent') || paraPlainText(drawingXml) === '') continue
    boxIndex++
    const heightPx = heightsPx[boxIndex]
    if (!heightPx) continue
    const cy = Math.max(1, Math.round(heightPx * EMU_PER_PX))
    const resized = setShapeExt(
      drawingXml.replace(/(<wp:extent\b[^>]*\bcy=")\d+(")/, `$1${cy}$2`),
      { cy },
    )
    out += paragraphXml.slice(cursor, drawing.start) + resized
    cursor = drawing.end
  }
  let resizedXml = out + paragraphXml.slice(cursor)

  let fallbackIndex = -1
  resizedXml = resizedXml.replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g, (fallback) => {
    if (!fallback.includes('<w:txbxContent') || paraPlainText(fallback) === '') return fallback
    fallbackIndex++
    const heightPx = heightsPx[fallbackIndex]
    if (!heightPx) return fallback
    return fallback.replace(
      /(style="[^"]*\bheight:)\s*[\d.]+(pt|px)/,
      (_whole, prefix: string, unit: string) => {
        const value =
          unit === 'pt' ? Math.round(heightPx * 75) / 100 : Math.round(heightPx * 100) / 100
        return `${prefix}${value}${unit}`
      },
    )
  })
  return resizedXml
}

const LINE_SHAPE_RE =
  /<a:prstGeom[^>]*prst="(?:line|straightConnector1|bentConnector[234]|curvedConnector[234])"/

function isBoxDrawing(drawingXml: string): boolean {
  if (drawingXml.includes('<w:txbxContent') && paraPlainText(drawingXml) !== '') return true
  return LINE_SHAPE_RE.test(drawingXml) && drawingXml.includes('<wp:wrapSquare')
}

export interface TextboxSizePatch {
  wPx?: number | null
  hPx?: number | null
}

export function patchTextboxSizes(
  paragraphXml: string,
  sizes: ReadonlyArray<TextboxSizePatch | null | undefined>,
): string {
  if (sizes.every((size) => size == null || (size.wPx == null && size.hPx == null)))
    return paragraphXml
  const drawings = xmlSegments(paragraphXml, 'w:drawing', 0, paragraphXml.length)
  let out = ''
  let cursor = 0
  let boxIndex = -1
  for (const drawing of drawings) {
    const drawingXml = paragraphXml.slice(drawing.start, drawing.end)
    if (!isBoxDrawing(drawingXml)) continue
    boxIndex++
    const size = sizes[boxIndex]
    if (!size || (size.wPx == null && size.hPx == null)) continue
    let resized = drawingXml
    if (size.wPx != null) {
      const cx = Math.max(1, Math.round(size.wPx * EMU_PER_PX))
      resized = setShapeExt(resized.replace(/(<wp:extent\b[^>]*\bcx=")\d+(")/, `$1${cx}$2`), {
        cx,
      })
    }
    if (size.hPx != null) {
      const cy = Math.max(1, Math.round(size.hPx * EMU_PER_PX))
      resized = setShapeExt(resized.replace(/(<wp:extent\b[^>]*\bcy=")\d+(")/, `$1${cy}$2`), {
        cy,
      })

      resized = resized.replace(
        /<a:spAutoFit\s*\/>|<a:spAutoFit\s*>\s*<\/a:spAutoFit>/,
        '<a:noAutofit/>',
      )
    }
    out += paragraphXml.slice(cursor, drawing.start) + resized
    cursor = drawing.end
  }
  let resizedXml = out + paragraphXml.slice(cursor)

  let fallbackIndex = -1
  resizedXml = resizedXml.replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g, (fallback) => {
    if (!isBoxDrawing(fallback) && !fallback.includes('<w:txbxContent')) return fallback
    if (fallback.includes('<w:txbxContent') && paraPlainText(fallback) === '') return fallback
    fallbackIndex++
    const size = sizes[fallbackIndex]
    if (!size) return fallback
    let next = fallback
    if (size.hPx != null) {
      next = next.replace(
        /(style="[^"]*\bheight:)\s*[\d.]+(pt|px)/,
        (_whole, prefix: string, unit: string) => {
          const value =
            unit === 'pt' ? Math.round(size.hPx! * 75) / 100 : Math.round(size.hPx! * 100) / 100
          return `${prefix}${value}${unit}`
        },
      )
    }
    if (size.wPx != null) {
      next = next.replace(
        /(style="[^"]*\bwidth:)\s*[\d.]+(pt|px)/,
        (_whole, prefix: string, unit: string) => {
          const value =
            unit === 'pt' ? Math.round(size.wPx! * 75) / 100 : Math.round(size.wPx! * 100) / 100
          return `${prefix}${value}${unit}`
        },
      )
    }
    return next
  })
  return resizedXml
}

export interface ShapeStylePatch {

  fillHex?: string | null

  borderHex?: string | null

  rotDeg?: number | null

  borderWidthPx?: number | null
}

function patchShapeRotation(spPr: string, rotDeg: number | null): string {
  const norm = rotDeg == null ? 0 : ((rotDeg % 360) + 360) % 360

  const emu = Math.round(norm * 60000) % 21600000
  const xfrm = /<a:xfrm\b[^>]*>/.exec(spPr)
  if (!xfrm) {
    if (emu === 0) return spPr
    return spPr.replace(/^(<wps:spPr\b[^>]*>)/, `$1<a:xfrm rot="${emu}"/>`)
  }
  const tag =
    emu === 0
      ? xfrm[0].replace(/\s+rot="[^"]*"/, '')
      : /\brot="/.test(xfrm[0])
        ? xfrm[0].replace(/\brot="[^"]*"/, `rot="${emu}"`)
        : xfrm[0].replace(/^<a:xfrm\b/, `<a:xfrm rot="${emu}"`)
  return spPr.replace(xfrm[0], tag)
}

function patchShapeLineWidth(spPr: string, borderWidthPx: number | null): string {
  const emu = borderWidthPx == null ? null : Math.max(1, Math.round(borderWidthPx * EMU_PER_PX))
  const ln = /<a:ln\b[^>]*>/.exec(spPr)
  if (!ln) {
    if (emu === null) return spPr
    return spPr.replace('</wps:spPr>', `<a:ln w="${emu}"/></wps:spPr>`)
  }
  const tag =
    emu === null
      ? ln[0].replace(/\s+w="[^"]*"/, '')
      : /\bw="/.test(ln[0])
        ? ln[0].replace(/\bw="[^"]*"/, `w="${emu}"`)
        : ln[0].replace(/^<a:ln\b/, `<a:ln w="${emu}"`)
  return spPr.replace(ln[0], tag)
}

function replaceFillSlot(xml: string, hex: string | null): string {
  const markup = hex ? `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>` : '<a:noFill/>'
  if (/<a:solidFill>[\s\S]*?<\/a:solidFill>/.test(xml)) {
    return xml.replace(/<a:solidFill>[\s\S]*?<\/a:solidFill>/, markup)
  }
  if (xml.includes('<a:noFill/>')) return xml.replace('<a:noFill/>', markup)
  return xml
}

export function patchShapeStyles(
  paragraphXml: string,
  styles: ReadonlyArray<ShapeStylePatch | null | undefined>,
): string {
  if (
    styles.every(
      (s) =>
        s == null ||
        (s.fillHex === undefined &&
          s.borderHex === undefined &&
          s.rotDeg === undefined &&
          s.borderWidthPx === undefined),
    )
  )
    return paragraphXml
  const drawings = xmlSegments(paragraphXml, 'w:drawing', 0, paragraphXml.length)
  let out = ''
  let cursor = 0
  let boxIndex = -1
  for (const drawing of drawings) {
    let drawingXml = paragraphXml.slice(drawing.start, drawing.end)
    if (!isBoxDrawing(drawingXml)) continue
    boxIndex++
    const style = styles[boxIndex]
    if (
      !style ||
      (style.fillHex === undefined &&
        style.borderHex === undefined &&
        style.rotDeg === undefined &&
        style.borderWidthPx === undefined)
    )
      continue
    const spPrMatch = /<wps:spPr>[\s\S]*?<\/wps:spPr>/.exec(drawingXml)
    if (spPrMatch) {
      let spPr = spPrMatch[0]
      const lnStart = spPr.search(/<a:ln[\s>]/)
      if (style.fillHex !== undefined) {

        const head = lnStart === -1 ? spPr : spPr.slice(0, lnStart)
        const tail = lnStart === -1 ? '' : spPr.slice(lnStart)
        spPr = replaceFillSlot(head, style.fillHex) + tail
      }
      if (style.borderHex !== undefined) {
        const lnMatch = /<a:ln[\s>][\s\S]*?<\/a:ln>/.exec(spPr)
        if (lnMatch) {
          spPr = spPr.replace(lnMatch[0], replaceFillSlot(lnMatch[0], style.borderHex))
        } else if (style.borderHex) {
          spPr = spPr.replace(
            '</wps:spPr>',
            `<a:ln><a:solidFill><a:srgbClr val="${style.borderHex}"/></a:solidFill></a:ln></wps:spPr>`,
          )
        }
      }
      if (style.rotDeg !== undefined) spPr = patchShapeRotation(spPr, style.rotDeg)
      if (style.borderWidthPx !== undefined) spPr = patchShapeLineWidth(spPr, style.borderWidthPx)
      drawingXml = drawingXml.replace(spPrMatch[0], spPr)
    }
    out += paragraphXml.slice(cursor, drawing.start) + drawingXml
    cursor = drawing.end
  }
  return out + paragraphXml.slice(cursor)
}

export function patchDrawingExtent(paragraphXml: string, wPx: number, hPx: number): string {
  const cx = Math.max(1, Math.round(wPx * EMU_PER_PX))
  const cy = Math.max(1, Math.round(hPx * EMU_PER_PX))
  return paragraphXml
    .replace(/(<wp:extent\b[^>]*\bcx=")\d+(")/, `$1${cx}$2`)
    .replace(/(<wp:extent\b[^>]*\bcy=")\d+(")/, `$1${cy}$2`)
    .replace(/(<a:ext\b[^>]*\bcx=")\d+(")/, `$1${cx}$2`)
    .replace(/(<a:ext\b[^>]*\bcy=")\d+(")/, `$1${cy}$2`)
}

export const LINE_KINDS: Record<string, { prst: string; head?: boolean; tail?: boolean }> = {
  line: { prst: 'line' },
  lineArrow: { prst: 'straightConnector1', tail: true },
  lineArrowDouble: { prst: 'straightConnector1', head: true, tail: true },
  lineBent: { prst: 'bentConnector3' },
  lineCurved: { prst: 'curvedConnector3' },
}

export function buildLineParagraphXml(opts: {
  kind: string
  widthEmu?: number
  heightEmu?: number
  id?: number
  colorHex?: string
}): string {
  const def = LINE_KINDS[opts.kind] ?? LINE_KINDS.line
  const widthEmu = opts.widthEmu ?? 1800000
  const heightEmu = opts.heightEmu ?? 114300
  const id = opts.id ?? 1
  const colorHex = opts.colorHex ?? '000000'

  const ln =
    `<a:ln w="12700"><a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill>` +
    (def.head ? '<a:headEnd type="triangle"/>' : '') +
    (def.tail ? '<a:tailEnd type="triangle"/>' : '') +
    `</a:ln>`

  const spPr =
    `<wps:spPr>` +
    `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${widthEmu}" cy="${heightEmu}"/></a:xfrm>` +
    `<a:prstGeom prst="${def.prst}"><a:avLst/></a:prstGeom>` +
    `<a:noFill/>` +
    ln +
    `</wps:spPr>`

  const wsp =
    `<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
    `<wps:cNvSpPr/>` +
    spPr +
    `<wps:bodyPr/>` +
    `</wps:wsp>`

  const graphicData =
    `<a:graphicData xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
    `uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">${wsp}</a:graphicData>`

  const graphic = `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${graphicData}</a:graphic>`

  const anchor =
    `<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
    `distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ` +
    `relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
    `<wp:simplePos x="0" y="0"/>` +
    `<wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH>` +
    `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${widthEmu}" cy="${heightEmu}"/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:wrapSquare wrapText="bothSides"/>` +
    `<wp:docPr id="${id}" name="${def.prst} ${id}"/>` +
    graphic +
    `</wp:anchor>`

  const mcNs =
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
  const mcChoice = `<mc:Choice Requires="wps"><w:drawing>${anchor}</w:drawing></mc:Choice>`
  const vmlLine =
    `<v:line xmlns:v="urn:schemas-microsoft-com:vml" ` +
    `from="0,0" to="${Math.round(widthEmu / EMU_PER_PT)}pt,${Math.round(heightEmu / EMU_PER_PT)}pt" ` +
    `strokecolor="#${colorHex}"/>`
  const mcFallback = `<mc:Fallback><w:pict>${vmlLine}</w:pict></mc:Fallback>`

  return `<w:p><w:r><mc:AlternateContent ${mcNs}>${mcChoice}${mcFallback}</mc:AlternateContent></w:r></w:p>`
}

export const PPR_CHILD_ORDER = [
  'w:pStyle',
  'w:keepNext',
  'w:keepLines',
  'w:pageBreakBefore',
  'w:framePr',
  'w:widowControl',
  'w:numPr',
  'w:suppressLineNumbers',
  'w:pBdr',
  'w:shd',
  'w:tabs',
  'w:suppressAutoHyphens',
  'w:kinsoku',
  'w:wordWrap',
  'w:overflowPunct',
  'w:topLinePunct',
  'w:autoSpaceDE',
  'w:autoSpaceDN',
  'w:bidi',
  'w:adjustRightInd',
  'w:snapToGrid',
  'w:spacing',
  'w:ind',
  'w:contextualSpacing',
  'w:mirrorIndents',
  'w:suppressOverlap',
  'w:jc',
  'w:textDirection',
  'w:textAlignment',
  'w:textboxTightWrap',
  'w:outlineLvl',
  'w:divId',
  'w:cnfStyle',
  'w:rPr',
  'w:sectPr',
  'w:pPrChange',
]

interface PPrChild {
  name: string
  xml: string
}

function paraSpacingXml(format: ParaFormat): string {
  const attrs: string[] = []
  if (format.spaceBefore && format.spaceBefore > 0) {
    attrs.push(`w:before="${Math.round(format.spaceBefore)}"`)
  }

  if (format.spaceBeforeAuto !== undefined)
    attrs.push(`w:beforeAutospacing="${format.spaceBeforeAuto ? 1 : 0}"`)

  if (format.spaceAfter !== undefined && format.spaceAfter >= 0) {
    attrs.push(`w:after="${Math.round(format.spaceAfter)}"`)
  }
  if (format.spaceAfterAuto !== undefined)
    attrs.push(`w:afterAutospacing="${format.spaceAfterAuto ? 1 : 0}"`)
  if ((format.lineRule === 'exact' || format.lineRule === 'atLeast') && format.lineRawTwips) {

    attrs.push(`w:line="${Math.round(format.lineRawTwips)}"`, `w:lineRule="${format.lineRule}"`)
  } else if (format.lineSpacing && format.lineSpacing > 0) {
    attrs.push(`w:line="${Math.round(format.lineSpacing * 240)}"`, 'w:lineRule="auto"')
  }
  return attrs.length > 0 ? `<w:spacing ${attrs.join(' ')}/>` : ''
}

function formatPPrChildren(format: ParaFormat | undefined): PPrChild[] {
  if (!format) return []
  const out: PPrChild[] = []
  if (format.pageBreakBefore) out.push({ name: 'w:pageBreakBefore', xml: '<w:pageBreakBefore/>' })
  for (const tag of PPR_FLAG_TAGS) {
    const v = format[PPR_FLAG_FIELDS[tag]]
    if (v !== undefined) out.push({ name: tag, xml: v ? `<${tag}/>` : `<${tag} w:val="0"/>` })
  }
  if (format.borders) {
    const style = format.borderStyle
    const defaultSz = Math.max(2, Math.round(style?.szEighths ?? 4))

    const space = Math.min(31, Math.max(0, Math.round(style?.spacePt ?? 0)))
    const defaultColor = style?.color ? escapeXmlAttr(style.color) : 'auto'
    const line = (side: string, ch: 't' | 'b' | 'l' | 'r') => {
      const declared = format.borderLines?.[ch]
      const sz = declared?.szPt ? Math.max(1, Math.round(declared.szPt * 8)) : defaultSz
      const color = declared?.color ? escapeXmlAttr(declared.color) : defaultColor
      const sp =
        declared?.spacePt !== undefined
          ? Math.min(31, Math.max(0, Math.round(declared.spacePt)))
          : space
      return `<w:${side} w:val="single" w:sz="${sz}" w:space="${sp}" w:color="${color}"/>`
    }
    const sides: string[] = []

    if (format.borders.includes('t')) sides.push(line('top', 't'))
    if (format.borders.includes('l')) sides.push(line('left', 'l'))
    if (format.borders.includes('b')) sides.push(line('bottom', 'b'))
    if (format.borders.includes('r')) sides.push(line('right', 'r'))
    if (sides.length > 0) out.push({ name: 'w:pBdr', xml: `<w:pBdr>${sides.join('')}</w:pBdr>` })
  }
  if (format.shadingFill) {
    out.push({
      name: 'w:shd',
      xml: `<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(format.shadingFill)}"/>`,
    })
  }
  if (format.bidi) out.push({ name: 'w:bidi', xml: '<w:bidi/>' })
  const spacing = paraSpacingXml(format)
  if (spacing) out.push({ name: 'w:spacing', xml: spacing })
  const indAttrs: string[] = []

  if (format.indentLeft !== undefined) indAttrs.push(`w:left="${Math.round(format.indentLeft)}"`)
  if (format.indentRight !== undefined) indAttrs.push(`w:right="${Math.round(format.indentRight)}"`)

  if (format.charIndents?.firstLine)
    indAttrs.push(`w:firstLineChars="${Math.round(format.charIndents.firstLine)}"`)
  if (format.indentFirstLine !== undefined) {
    if (format.indentFirstLine >= 0)
      indAttrs.push(`w:firstLine="${Math.round(format.indentFirstLine)}"`)
    else indAttrs.push(`w:hanging="${Math.round(-format.indentFirstLine)}"`)
  }
  if (indAttrs.length > 0) out.push({ name: 'w:ind', xml: `<w:ind ${indAttrs.join(' ')}/>` })
  if (format.align) {
    let jc: string = format.align === 'justify' ? 'both' : format.align

    if ((format.bidi || format.bidiInherited) && (jc === 'left' || jc === 'right'))
      jc = jc === 'left' ? 'right' : 'left'
    out.push({ name: 'w:jc', xml: `<w:jc w:val="${jc}"/>` })
  }

  const realStops = (format.tabStops ?? []).filter((ts) => !ts.rel && !ts.inherited)
  if (realStops.length > 0) {
    const tabXml = realStops
      .map((ts) => {
        let xml = `<w:tab w:val="${escapeXmlAttr(ts.val)}" w:pos="${ts.pos}"`
        if (ts.leader && ts.leader !== 'none') xml += ` w:leader="${escapeXmlAttr(ts.leader)}"`
        return xml + '/>'
      })
      .join('')
    out.push({ name: 'w:tabs', xml: `<w:tabs>${tabXml}</w:tabs>` })
  }
  if (format.textDirection) {
    out.push({ name: 'w:textDirection', xml: `<w:textDirection w:val="${format.textDirection}"/>` })
  }
  if (format.frame) {
    out.push({ name: 'w:framePr', xml: framePrXml(format.frame) })
  } else if (format.dropCap) {
    const { type, lines } = format.dropCap
    out.push({
      name: 'w:framePr',
      xml: `<w:framePr w:dropCap="${type}" w:lines="${lines}" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>`,
    })
  }
  if (format.emptyRunSizeHalfPoints) {
    const sz = Math.round(format.emptyRunSizeHalfPoints)
    out.push({ name: 'w:rPr', xml: `<w:rPr><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr>` })
  }
  return out
}

function framePrXml(frame: ParaFrame): string {
  const attrs = [`w:w="${Math.round(frame.wTwips)}"`]
  if (frame.hTwips !== undefined) {
    attrs.push(`w:h="${Math.round(frame.hTwips)}"`, `w:hRule="${frame.hRule ?? 'atLeast'}"`)
  }
  if (frame.vSpaceTwips) attrs.push(`w:vSpace="${Math.round(frame.vSpaceTwips)}"`)
  if (frame.hSpaceTwips) attrs.push(`w:hSpace="${Math.round(frame.hSpaceTwips)}"`)
  attrs.push(
    `w:wrap="${frame.wrap ?? 'none'}"`,
    `w:vAnchor="${frame.vAnchor ?? 'page'}"`,
    `w:hAnchor="${frame.hAnchor ?? 'page'}"`,
    `w:x="${Math.round(frame.xTwips)}"`,
  )
  if (frame.xAlign) attrs.push(`w:xAlign="${frame.xAlign}"`)
  attrs.push(`w:y="${Math.round(frame.yTwips)}"`)
  if (frame.yAlign) attrs.push(`w:yAlign="${frame.yAlign}"`)
  if (frame.anchorLock) attrs.push('w:anchorLock="1"')
  return `<w:framePr ${attrs.join(' ')}/>`
}

const PPR_FLAG_FIELDS = {
  'w:keepNext': 'keepNext',
  'w:keepLines': 'keepLines',
  'w:widowControl': 'widowControl',
  'w:suppressLineNumbers': 'suppressLineNumbers',
  'w:contextualSpacing': 'contextualSpacing',
} as const
const PPR_FLAG_TAGS = Object.keys(PPR_FLAG_FIELDS) as Array<keyof typeof PPR_FLAG_FIELDS>

const FORMAT_MANAGED_TAGS = new Set([
  'w:pageBreakBefore',
  'w:pBdr',
  'w:shd',
  'w:bidi',
  'w:spacing',
  'w:ind',
  'w:jc',
])

export function splitXmlChildren(xml: string): PPrChild[] {
  const out: PPrChild[] = []
  const tagRe = /<(\/?)([A-Za-z0-9:._-]+)((?:"[^"]*"|'[^']*'|[^"'>])*)>/g
  let depth = 0
  let start = -1
  let name = ''
  let match: RegExpExecArray | null
  while ((match = tagRe.exec(xml)) !== null) {
    const closing = match[1] === '/'
    const selfClosing = match[3].endsWith('/')
    if (closing) {
      depth--
      if (depth === 0) out.push({ name, xml: xml.slice(start, match.index + match[0].length) })
    } else if (selfClosing) {
      if (depth === 0) out.push({ name: match[2], xml: match[0] })
    } else {
      if (depth === 0) {
        start = match.index
        name = match[2]
      }
      depth++
    }
  }
  return out
}

const JC_TO_ALIGN: Record<string, ParaFormat['align']> = {
  left: 'left',
  start: 'left',
  center: 'center',
  right: 'right',
  end: 'right',
  both: 'justify',
  lowKashida: 'justify',
  mediumKashida: 'justify',
  highKashida: 'justify',
  thaiDistribute: 'justify',
  distribute: 'distribute',
}

function rawSpacingUnchanged(raw: string | undefined, f: ParaFormat): boolean {
  const rule = rawAttr(raw, 'w:lineRule') ?? 'auto'
  const line = parseInt(rawAttr(raw, 'w:line') ?? '', 10)
  const before = parseInt(rawAttr(raw, 'w:before') ?? '', 10)
  const afterStr = rawAttr(raw, 'w:after')
  const after = parseInt(afterStr ?? '', 10)
  const rawBefore = before > 0 ? before : undefined
  const rawAfter = afterStr !== undefined && after >= 0 ? after : undefined
  const fBefore = f.spaceBefore && f.spaceBefore > 0 ? Math.round(f.spaceBefore) : undefined
  const fAfter =
    f.spaceAfter !== undefined && f.spaceAfter >= 0 ? Math.round(f.spaceAfter) : undefined
  if (rawBefore !== fBefore || rawAfter !== fAfter) return false
  const rawAuto = (v: string | undefined): boolean | undefined =>
    v === undefined ? undefined : v === '1' || v === 'true'
  if (rawAuto(rawAttr(raw, 'w:beforeAutospacing')) !== f.spaceBeforeAuto) return false
  if (rawAuto(rawAttr(raw, 'w:afterAutospacing')) !== f.spaceAfterAuto) return false
  if ((f.lineRule === 'exact' || f.lineRule === 'atLeast') && f.lineRawTwips) {
    return line > 0 && rule === f.lineRule && line === Math.round(f.lineRawTwips)
  }
  if (f.lineSpacing && f.lineSpacing > 0) {
    return line > 0 && rule === 'auto' && Math.round((line / 240) * 100) / 100 === f.lineSpacing
  }
  return !(line > 0)
}

function rawIndUnchanged(raw: string | undefined, f: ParaFormat): boolean {
  const left = parseInt(rawAttr(raw, 'w:left') ?? rawAttr(raw, 'w:start') ?? '', 10)
  const right = parseInt(rawAttr(raw, 'w:right') ?? rawAttr(raw, 'w:end') ?? '', 10)
  const firstLine = parseInt(rawAttr(raw, 'w:firstLine') ?? '', 10)
  const hanging = parseInt(rawAttr(raw, 'w:hanging') ?? '', 10)

  const rawLeft = Number.isFinite(left) ? left : undefined
  const rawRight = Number.isFinite(right) ? right : undefined
  const rawFirst =
    hanging > 0
      ? -hanging
      : firstLine > 0
        ? firstLine
        : Number.isFinite(firstLine) || Number.isFinite(hanging)
          ? 0
          : undefined
  const norm = (v: number | undefined) => (v !== undefined ? Math.round(v) : undefined)
  return (
    rawLeft === norm(f.indentLeft) &&
    rawRight === norm(f.indentRight) &&
    rawFirst === norm(f.indentFirstLine)
  )
}

function rawPBdrUnchanged(raw: string | undefined, f: ParaFormat): boolean {
  let rawBorders = ''
  const rawLines: NonNullable<ParaFormat['borderLines']> = {}
  if (raw) {
    const inner = raw.replace(/^<w:pBdr[^>]*>/, '').replace(/<\/w:pBdr>$/, '')
    const kids = splitXmlChildren(inner)
    for (const [side, ch] of [
      ['top', 't'],
      ['bottom', 'b'],
      ['left', 'l'],
      ['right', 'r'],
    ] as const) {
      const el = kids.find((k) => k.name === `w:${side}`)

      const val = el ? rawAttr(el.xml, 'w:val') : undefined
      if (!el || val === 'none' || val === 'nil') continue
      rawBorders += ch
      const color = rawAttr(el.xml, 'w:color')
      const sz = parseInt(rawAttr(el.xml, 'w:sz') ?? '', 10)
      const line: NonNullable<ParaFormat['borderLines']>[typeof ch] = {}
      if (color && color !== 'auto') line.color = color
      if (Number.isFinite(sz) && sz > 0) line.szPt = sz / 8
      const space = parseInt(rawAttr(el.xml, 'w:space') ?? '', 10)
      if (Number.isFinite(space) && space > 0) line.spacePt = space
      if (line.color !== undefined || line.szPt !== undefined || line.spacePt !== undefined)
        rawLines[ch] = line
    }
  }
  const norm = (s: string | undefined) => (s ? [...new Set(s)].sort().join('') : '')
  if (norm(rawBorders) !== norm(f.borders)) return false
  const normLines = (lines: ParaFormat['borderLines']) =>
    JSON.stringify(
      (['t', 'b', 'l', 'r'] as const).map((ch) => [
        lines?.[ch]?.color ?? null,
        lines?.[ch]?.szPt ?? null,
        lines?.[ch]?.spacePt ?? null,
      ]),
    )
  return normLines(rawLines) === normLines(f.borderLines)
}

function rawTabsUnchanged(raw: string | undefined, allStops: TabStop[]): boolean {

  const stops = allStops.filter((s) => !s.rel && !s.inherited)
  const rawStops: TabStop[] = []
  if (raw) {
    const inner = raw.replace(/^<w:tabs[^>]*>/, '').replace(/<\/w:tabs>$/, '')
    for (const kid of splitXmlChildren(inner)) {
      if (kid.name !== 'w:tab') continue
      const pos = parseInt(rawAttr(kid.xml, 'w:pos') ?? '', 10)
      if (!Number.isFinite(pos)) continue
      rawStops.push({ pos, val: (rawAttr(kid.xml, 'w:val') ?? 'left') as TabStop['val'] })
      const leader = rawAttr(kid.xml, 'w:leader')
      if (leader && leader !== 'none') rawStops[rawStops.length - 1].leader = leader as never
    }
  }
  if (rawStops.length !== stops.length) return false
  const normLeader = (l?: string) => (l && l !== 'none' ? l : undefined)
  return rawStops.every(
    (r, i) =>
      r.pos === stops[i].pos &&
      r.val === stops[i].val &&
      normLeader(r.leader) === normLeader(stops[i].leader),
  )
}

function rawFramePrUnchanged(raw: string | undefined, f: ParaFormat): boolean {

  if (f.frame !== undefined) return raw !== undefined && raw === framePrXml(f.frame)
  const val = rawAttr(raw, 'w:dropCap')
  const rawDc =
    val === 'drop' || val === 'margin'
      ? { type: val, lines: parseInt(rawAttr(raw, 'w:lines') ?? '3', 10) || 3 }
      : undefined
  return rawDc?.type === f.dropCap?.type && rawDc?.lines === f.dropCap?.lines
}

function sameIndent(a: ParaFormat, b: ParaFormat): boolean {
  const norm = (v: number | undefined) => (v !== undefined ? Math.round(v) : undefined)
  return (
    norm(a.indentLeft) === norm(b.indentLeft) &&
    norm(a.indentRight) === norm(b.indentRight) &&
    norm(a.indentFirstLine) === norm(b.indentFirstLine)
  )
}

function charIndentCancelAttrs(original: CharIndents, format: ParaFormat | undefined): string[] {
  const kept = format?.charIndents
  const out: string[] = []
  if (original.left && !kept?.left) out.push('w:leftChars="0"')
  if (original.right && !kept?.right) out.push('w:rightChars="0"')

  if ((original.hanging || original.firstLine) && !kept?.hanging && !kept?.firstLine) {
    out.push(original.hanging ? 'w:hangingChars="0"' : 'w:firstLineChars="0"')
  }
  return out
}

function pprGroupUnchanged(
  tag: string,
  raw: string | undefined,
  f: ParaFormat,
  original?: ParaFormat,
): boolean {
  switch (tag) {
    case 'w:pageBreakBefore':
      return rawBool(raw) === !!f.pageBreakBefore
    case 'w:keepNext':
    case 'w:keepLines':
    case 'w:widowControl':
    case 'w:suppressLineNumbers':
    case 'w:contextualSpacing': {
      const field = PPR_FLAG_FIELDS[tag]
      const v = f[field]

      if (v === undefined) return original?.[field] === undefined
      return raw !== undefined && rawBool(raw) === v
    }
    case 'w:bidi':
      return rawBool(raw) === !!f.bidi
    case 'w:jc': {
      const val = rawAttr(raw, 'w:val')
      let rawAlign = val ? JC_TO_ALIGN[val] : undefined
      if ((f.bidi || f.bidiInherited) && (rawAlign === 'left' || rawAlign === 'right')) {
        rawAlign = rawAlign === 'left' ? 'right' : 'left'
      }
      return rawAlign === f.align
    }
    case 'w:spacing':
      return rawSpacingUnchanged(raw, f)
    case 'w:ind':
      if (original !== undefined) {
        if (sameIndent(original, f)) return true

        if (original.charIndents) return false
      }
      return rawIndUnchanged(raw, f)
    case 'w:pBdr':
      return rawPBdrUnchanged(raw, f)
    case 'w:shd': {
      const fill = rawAttr(raw, 'w:fill')
      return (fill && fill !== 'auto' ? fill : undefined) === f.shadingFill
    }
    case 'w:tabs':
      return rawTabsUnchanged(raw, f.tabStops ?? [])
    case 'w:framePr':
      return rawFramePrUnchanged(raw, f)
    case 'w:rPr': {
      const m = raw ? /<w:sz\b[^>]*w:val="(\d+)"/.exec(raw) : null
      return (m ? parseInt(m[1], 10) : undefined) === f.emptyRunSizeHalfPoints
    }
    default:
      return false
  }
}

const CELL_PPR_GROUPS: Array<[tag: string, fields: Array<keyof ParaFormat>]> = [
  ['w:jc', ['align']],
  ['w:spacing', ['spaceBefore', 'spaceAfter', 'lineSpacing', 'lineRule', 'lineRawTwips']],
  ['w:ind', ['indentLeft', 'indentFirstLine']],
  ['w:tabs', ['tabStops']],
]

const CELL_MODELED_ATTR_GROUPS: Record<
  string,
  Array<{ attrs: string[]; fields: Array<keyof ParaFormat> }>
> = {
  'w:ind': [
    { attrs: ['w:left', 'w:start', 'w:leftChars', 'w:startChars'], fields: ['indentLeft'] },
    {
      attrs: ['w:firstLine', 'w:hanging', 'w:firstLineChars', 'w:hangingChars'],
      fields: ['indentFirstLine'],
    },
  ],
  'w:spacing': [
    { attrs: ['w:before', 'w:beforeLines', 'w:beforeAutospacing'], fields: ['spaceBefore'] },
    { attrs: ['w:after', 'w:afterLines', 'w:afterAutospacing'], fields: ['spaceAfter'] },
    { attrs: ['w:line', 'w:lineRule'], fields: ['lineSpacing', 'lineRule', 'lineRawTwips'] },
  ],
}

function elementAttrs(xml: string): Array<[string, string]> {
  return [...xml.matchAll(/([\w:]+)="([^"]*)"/g)].map((m) => [m[1], m[2]])
}

function mergeCellElementAttrs(
  pPr: string,
  tag: string,
  freshEl: string | undefined,
  rebuilt: ReadonlySet<string>,
): string {
  const elRe = new RegExp(`<${tag}(?:\\s[^>]*)?/>`)
  const rawEl = elRe.exec(pPr)?.[0]
  const fresh = elementAttrs(freshEl ?? '').filter(([n]) => rebuilt.has(n))
  const freshNames = new Set(fresh.map(([n]) => n))
  const kept = elementAttrs(rawEl ?? '').filter(([n]) => !rebuilt.has(n) && !freshNames.has(n))
  const attrs = [...fresh, ...kept]
  if (attrs.length === 0) return rawEl ? pPr.replace(rawEl, '') : pPr
  const merged = `<${tag} ${attrs.map(([n, v]) => `${n}="${v}"`).join(' ')}/>`
  if (rawEl) return pPr.replace(rawEl, merged)
  const open = /^<w:pPr(?: [^>]*)?>/.exec(pPr)?.[0] ?? '<w:pPr>'
  const inner = pPr.startsWith(open) ? pPr.slice(open.length, pPr.length - '</w:pPr>'.length) : ''
  const rank = (n: string) => PPR_CHILD_ORDER.indexOf(n)
  const children = splitXmlChildren(inner).map((c) => c.xml)
  const names = splitXmlChildren(inner).map((c) => c.name)
  let at = children.length
  for (let i = 0; i < names.length; i++) {
    if (rank(names[i]) > rank(tag)) {
      at = i
      break
    }
  }
  children.splice(at, 0, merged)
  return `${open}${children.join('')}</w:pPr>`
}

export function mergeCellParaFormat(
  rawPPr: string,
  format: ParaFormat,
  original: ParaFormat | undefined,
): string {
  const differs = (k: keyof ParaFormat) =>
    JSON.stringify(format[k] ?? null) !== JSON.stringify(original?.[k] ?? null)
  const tags = new Set(CELL_PPR_GROUPS.filter(([, f]) => f.some(differs)).map(([tag]) => tag))
  if (tags.size === 0) return rawPPr
  let out = !rawPPr || /^<w:pPr(?:\s[^>]*)?\/>$/.test(rawPPr) ? '<w:pPr></w:pPr>' : rawPPr
  const realStops = (format.tabStops ?? []).filter((ts) => !ts.rel && !ts.inherited)
  if (tags.has('w:tabs') && realStops.length === 0) {

    out = out.replace(/<w:tabs>[\s\S]*?<\/w:tabs>|<w:tabs\/>/, '')
    tags.delete('w:tabs')
  }
  const viaMerge = new Set([...tags].filter((t) => t === 'w:jc' || t === 'w:tabs'))
  if (viaMerge.size > 0) out = mergePPrFormat(out, format, undefined, viaMerge) || '<w:pPr></w:pPr>'
  const fresh = formatPPrChildren(format)
  for (const tag of ['w:spacing', 'w:ind']) {
    if (!tags.has(tag)) continue
    const rebuilt = new Set(
      CELL_MODELED_ATTR_GROUPS[tag].filter((g) => g.fields.some(differs)).flatMap((g) => g.attrs),
    )
    out = mergeCellElementAttrs(out, tag, fresh.find((c) => c.name === tag)?.xml, rebuilt)
  }
  return /^<w:pPr(?: [^>]*)?><\/w:pPr>$/.test(out) ? '' : out
}

export function mergeParagraphLayout(
  rawPPr: string,
  format: ParaFormat | undefined,
  original: ParaFormat | undefined,
): string {
  const changed = (key: keyof ParaFormat) => (format?.[key] ?? null) !== (original?.[key] ?? null)
  let out = rawPPr
  const wholeChildren = new Set<string>()
  if (changed('keepNext')) wholeChildren.add('w:keepNext')
  if (changed('align')) wholeChildren.add('w:jc')
  if (wholeChildren.size) {
    out = mergePPrFormat(out, format, original, wholeChildren) || '<w:pPr></w:pPr>'
  }
  const spacing = CELL_MODELED_ATTR_GROUPS['w:spacing']
  const rebuilt = new Set(spacing.filter((group, index) => group.fields.some(changed) ||
    (index === 0 && changed('spaceBeforeAuto')) || (index === 1 && changed('spaceAfterAuto')))
    .flatMap(group => group.attrs))
  if (rebuilt.size) {
    const fresh = formatPPrChildren(format).find(child => child.name === 'w:spacing')
    out = mergeCellElementAttrs(out, 'w:spacing', fresh?.xml, rebuilt)
  }
  return /^<w:pPr(?: [^>]*)?><\/w:pPr>$/.test(out) ? '' : out
}

export function mergePPrFormat(
  rawPPr: string,
  format: ParaFormat | undefined,
  original?: ParaFormat,

  onlyTags?: ReadonlySet<string>,
): string {
  const open = /^<w:pPr(?: [^>]*)?>/.exec(rawPPr)?.[0]
  const fresh = formatPPrChildren(format)

  if (original?.charIndents && !sameIndent(original, format ?? {})) {
    const cancel = charIndentCancelAttrs(original.charIndents, format)
    if (cancel.length > 0) {
      const at = fresh.findIndex((c) => c.name === 'w:ind')
      const xml =
        at === -1
          ? `<w:ind ${cancel.join(' ')}/>`
          : fresh[at].xml.replace(/\/>$/, ` ${cancel.join(' ')}/>`)
      if (at === -1) fresh.push({ name: 'w:ind', xml })
      else fresh[at] = { name: 'w:ind', xml }
    }
  }
  if (!open) {

    const sorted = [...fresh].sort(
      (a, b) => PPR_CHILD_ORDER.indexOf(a.name) - PPR_CHILD_ORDER.indexOf(b.name),
    )
    return sorted.length > 0 ? `<w:pPr>${sorted.map((c) => c.xml).join('')}</w:pPr>` : ''
  }
  const inner = rawPPr.slice(open.length, rawPPr.length - '</w:pPr>'.length)

  const managedTags = new Set(FORMAT_MANAGED_TAGS)
  if (format?.tabStops !== undefined) managedTags.add('w:tabs')
  for (const tag of PPR_FLAG_TAGS) {
    const field = PPR_FLAG_FIELDS[tag]
    if (format?.[field] !== undefined || original?.[field] !== undefined) managedTags.add(tag)
  }
  if (format?.dropCap !== undefined || format?.frame !== undefined) managedTags.add('w:framePr')
  if (format?.textDirection !== undefined) managedTags.add('w:textDirection')

  if (format?.emptyRunSizeHalfPoints !== undefined) managedTags.add('w:rPr')
  if (onlyTags) for (const tag of [...managedTags]) if (!onlyTags.has(tag)) managedTags.delete(tag)
  const rawChildren = splitXmlChildren(inner)
  const rawOf = (tag: string) => rawChildren.find((c) => c.name === tag)?.xml
  const rebuilt = new Set(
    [...managedTags].filter((tag) => !pprGroupUnchanged(tag, rawOf(tag), format ?? {}, original)),
  )
  const rank = (n: string) => PPR_CHILD_ORDER.indexOf(n)

  const freshOut = fresh
    .filter((c) => rebuilt.has(c.name))
    .sort((a, b) => rank(a.name) - rank(b.name))
  const kept = rawChildren.filter((c) => !rebuilt.has(c.name))
  const parts: string[] = []
  let fi = 0
  let prevRank = -1
  for (const child of kept) {
    const own = rank(child.name)
    const effective = own === -1 ? prevRank : Math.max(own, prevRank)
    while (fi < freshOut.length && rank(freshOut[fi].name) < effective)
      parts.push(freshOut[fi++].xml)
    parts.push(child.xml)
    prevRank = effective
  }
  while (fi < freshOut.length) parts.push(freshOut[fi++].xml)
  if (parts.length === 0) return ''
  return `${open}${parts.join('')}</w:pPr>`
}

export function paraMarkColor(rawPPr: string): string | undefined {
  const live = stripPPrChange(rawPPr)
  const rPr = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(live)?.[1]
  const color = rPr ? /<w:color\b[^>]*\bw:val="#?([^"]+)"/.exec(rPr)?.[1] : undefined
  return color && color !== 'auto' ? color.toUpperCase() : undefined
}

export function stripParaMarkColor(rawPPr: string): string {
  const changeStart = rawPPr.indexOf('<w:pPrChange')
  const live = changeStart === -1 ? rawPPr : rawPPr.slice(0, changeStart)
  const tail = changeStart === -1 ? '' : rawPPr.slice(changeStart)
  const stripped = live.replace(/<w:rPr>([\s\S]*?)<\/w:rPr>/, (_m, inner: string) => {

    const rest = inner.replace(/<w:color\b[^>]*(?:\/>|>[\s\S]*?<\/w:color>)/, '')
    return rest.trim() ? `<w:rPr>${rest}</w:rPr>` : ''
  })
  return stripped + tail
}

export function paraMarkRevisionXml(
  kind: 'del' | 'ins',
  record: string | null | undefined,
  mintId: () => string = () => '',
): string {
  if (!record) return ''
  try {
    const info = JSON.parse(record) as { author?: string; date?: string }
    const date = info.date ? ` w:date="${escapeXmlAttr(info.date)}"` : ''
    return `<w:${kind} w:id="${mintId()}" w:author="${escapeXmlAttr(info.author ?? '')}"${date}/>`
  } catch {
    return ''
  }
}

export function setParaMarkRevision(rawPPr: string, markerXml: string): string {
  if (!markerXml) return rawPPr
  const changeStart = rawPPr.indexOf('<w:pPrChange')
  let live = changeStart === -1 ? rawPPr : rawPPr.slice(0, changeStart)
  const tail = changeStart === -1 ? '' : rawPPr.slice(changeStart)
  if (!live || /^<w:pPr(?:\s[^>]*)?\/>$/.test(live)) live = '<w:pPr></w:pPr>'
  if (/<w:rPr\/>/.test(live)) live = live.replace(/<w:rPr\/>/, `<w:rPr>${markerXml}</w:rPr>`)
  else if (live.includes('<w:rPr>')) live = live.replace('<w:rPr>', `<w:rPr>${markerXml}`)
  else {
    const rPr = `<w:rPr>${markerXml}</w:rPr>`
    const sectAt = live.indexOf('<w:sectPr')
    if (sectAt !== -1) live = live.slice(0, sectAt) + rPr + live.slice(sectAt)
    else if (live.endsWith('</w:pPr>')) live = live.slice(0, -'</w:pPr>'.length) + rPr + '</w:pPr>'
    else live += rPr
  }
  return live + tail
}

export function stripParaMarkRevision(rawPPr: string, kind: 'del' | 'ins'): string {
  const changeStart = rawPPr.indexOf('<w:pPrChange')
  const live = changeStart === -1 ? rawPPr : rawPPr.slice(0, changeStart)
  const tail = changeStart === -1 ? '' : rawPPr.slice(changeStart)
  const tags = kind === 'del' ? 'del|moveFrom' : 'ins|moveTo'
  const stripped = live.replace(/<w:rPr>([\s\S]*?)<\/w:rPr>/, (_m, inner: string) => {
    const rest = inner.replace(new RegExp(`<w:(?:${tags})\\b[^>]*/>`), '')
    return rest.trim() ? `<w:rPr>${rest}</w:rPr>` : ''
  })
  return stripped + tail
}

export function resolveParaMarkRPrChange(rawPPr: string, mode: 'accept' | 'reject'): string {
  const changeStart = rawPPr.indexOf('<w:pPrChange')
  const live = changeStart === -1 ? rawPPr : rawPPr.slice(0, changeStart)
  const tail = changeStart === -1 ? '' : rawPPr.slice(changeStart)
  const open = live.indexOf('<w:rPr>')
  const recordAt = live.indexOf('<w:rPrChange', open)
  if (open === -1 || recordAt === -1) return rawPPr

  const selfClosing = /^<w:rPrChange\b[^>]*\/>/.exec(live.slice(recordAt))
  const closeTag = live.indexOf('</w:rPrChange>', recordAt)
  if (!selfClosing && closeTag === -1) return rawPPr
  const recordEnd = selfClosing
    ? recordAt + selfClosing[0].length
    : closeTag + '</w:rPrChange>'.length
  const close = live.indexOf('</w:rPr>', recordEnd)
  if (close === -1) return rawPPr
  const record = live.slice(recordAt, recordEnd)
  const rest = live.slice(open + '<w:rPr>'.length, recordAt) + live.slice(recordEnd, close)
  let next = rest
  if (mode === 'reject') {
    const markers = rest.match(/<w:(?:ins|del|moveFrom|moveTo)\b[^>]*\/>/g)?.join('') ?? ''
    const old = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(record)?.[1] ?? ''
    next = markers + old
  }
  const rPr = next.trim() ? `<w:rPr>${next}</w:rPr>` : ''
  return live.slice(0, open) + rPr + live.slice(close + '</w:rPr>'.length) + tail
}

export function stripPPrChange(rawPPr: string): string {

  const start = rawPPr.indexOf('<w:pPrChange')
  if (start === -1) return rawPPr
  const end = rawPPr.indexOf('</w:pPrChange>', start)
  if (end === -1) return rawPPr
  return rawPPr.slice(0, start) + rawPPr.slice(end + '</w:pPrChange>'.length)
}

function revisionPPrChangeXml(changeJson: string): string | null {
  let change: Record<string, unknown>
  try {
    change = JSON.parse(changeJson) as Record<string, unknown>
  } catch {
    return null
  }
  const old = (change.old ?? {}) as Record<string, unknown>
  const oldFormat = (old.format && typeof old.format === 'object' ? old.format : old) as ParaFormat
  const children: PPrChild[] = []
  if (old.styleId) {
    children.push({
      name: 'w:pStyle',
      xml: `<w:pStyle w:val="${escapeXmlAttr(String(old.styleId))}"/>`,
    })
  }
  if (old.type === 'docListItem' && old.numId) {
    const ilvl = Math.min(Math.max(Number(old.ilvl) || 0, 0), 8)
    children.push({
      name: 'w:numPr',
      xml: `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${escapeXmlAttr(String(old.numId))}"/></w:numPr>`,
    })
  }
  children.push(...formatPPrChildren(oldFormat))
  children.sort((a, b) => PPR_CHILD_ORDER.indexOf(a.name) - PPR_CHILD_ORDER.indexOf(b.name))
  const attrs =
    ` w:id="${escapeXmlAttr(String(change.id ?? '0'))}"` +
    ` w:author="${escapeXmlAttr(String(change.author ?? ''))}"` +
    (change.date ? ` w:date="${escapeXmlAttr(String(change.date))}"` : '') +
    (change.dateUtc ? ` w16du:dateUtc="${escapeXmlAttr(String(change.dateUtc))}"` : '')
  return `<w:pPrChange${attrs}><w:pPr>${children.map((child) => child.xml).join('')}</w:pPr></w:pPrChange>`
}

export function setPPrChange(rawPPr: string, changeJson: string): string {
  const change = revisionPPrChangeXml(changeJson)
  if (!change) return rawPPr
  const clean = stripPPrChange(rawPPr)
  if (!clean || clean === '<w:pPr/>') return `<w:pPr>${change}</w:pPr>`
  const close = clean.lastIndexOf('</w:pPr>')
  if (close === -1) return `<w:pPr>${change}</w:pPr>`
  return `${clean.slice(0, close)}${change}${clean.slice(close)}`
}

export function generateParagraphXml(block: GeneratedBlock, ctx: GenerateContext): string {
  const crossStarts = (block.commentStarts ?? [])
    .map((id) => `<w:commentRangeStart w:id="${escapeXmlAttr(id)}"/>`)
    .join('')
  const crossEnds = (block.commentEnds ?? [])
    .map(
      (id) =>
        `<w:commentRangeEnd w:id="${escapeXmlAttr(id)}"/>` +
        `<w:r><w:commentReference w:id="${escapeXmlAttr(id)}"/></w:r>`,
    )
    .join('')
  const content =
    bookmarksXml(ctx, block.hiddenBookmarks) +
    bookmarksXml(ctx, block.bookmarks) +
    crossStarts +
    generateRunsXml(block.runs, ctx) +
    crossEnds
  if (block.rawPPr !== undefined) return `<w:p>${block.rawPPr}${content}</w:p>`

  const children: PPrChild[] = []
  let styleId: string | undefined
  if (block.type === 'heading') {
    const level = Math.min(Math.max(block.level ?? 1, 1), 9)
    if (block.outlineOnly) {
      styleId = block.styleId
      children.push({ name: 'w:outlineLvl', xml: `<w:outlineLvl w:val="${level - 1}"/>` })
    } else styleId = block.styleId ?? ctx.headingStyleIds.get(level)
  } else if (block.type === 'listItem') {
    styleId = block.styleId ?? ctx.listParagraphStyleId
  } else {
    styleId = block.styleId
  }
  if (styleId)
    children.push({ name: 'w:pStyle', xml: `<w:pStyle w:val="${escapeXmlAttr(styleId)}"/>` })
  if (block.type === 'listItem' && block.list) {
    const ilvl = Math.min(Math.max(block.list.ilvl, 0), 8)
    children.push({
      name: 'w:numPr',
      xml: `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${escapeXmlAttr(block.list.numId)}"/></w:numPr>`,
    })
  }
  children.push(...formatPPrChildren(block.format))
  if (block.pPrChange) {
    const revision = revisionPPrChangeXml(block.pPrChange)
    if (revision) children.push({ name: 'w:pPrChange', xml: revision })
  }
  const markRevision =
    paraMarkRevisionXml('del', block.paraMarkDel, ctx.allocateRevisionId) +
    paraMarkRevisionXml('ins', block.paraMarkIns, ctx.allocateRevisionId)
  if (markRevision) {
    const rPr = children.find((c) => c.name === 'w:rPr')
    if (rPr) rPr.xml = rPr.xml.replace('<w:rPr>', `<w:rPr>${markRevision}`)
    else children.push({ name: 'w:rPr', xml: `<w:rPr>${markRevision}</w:rPr>` })
  }
  children.sort((a, b) => PPR_CHILD_ORDER.indexOf(a.name) - PPR_CHILD_ORDER.indexOf(b.name))
  const pPr = children.length > 0 ? `<w:pPr>${children.map((c) => c.xml).join('')}</w:pPr>` : ''
  return `<w:p>${pPr}${content}</w:p>`
}

let standaloneBookmarkSeq = 0

function bookmarksXml(ctx: GenerateContext, names: string[] | undefined): string {
  if (!names?.length) return ''
  return names
    .map((name) => {
      const id = ctx.allocateBookmarkId?.(name) ?? ++standaloneBookmarkSeq
      return `<w:bookmarkStart w:id="${id}" w:name="${escapeXmlAttr(name)}"/><w:bookmarkEnd w:id="${id}"/>`
    })
    .join('')
}

export interface TableGenOptions {

  headerRow?: boolean
}

export const TABLE_HEADER_FILL = 'F2F2F2'

const TCPR_ORDER = [
  'w:cnfStyle',
  'w:tcW',
  'w:gridSpan',
  'w:hMerge',
  'w:vMerge',
  'w:tcBorders',
  'w:shd',
  'w:noWrap',
  'w:tcMar',
  'w:textDirection',
  'w:tcFitText',
  'w:vAlign',
  'w:hideMark',
  'w:cellIns',
  'w:cellDel',
  'w:cellMerge',
  'w:tcPrChange',
]

function setTcPrChild(children: PPrChild[], name: string, xml: string | null): void {
  const idx = children.findIndex((c) => c.name === name)
  if (xml === null) {
    if (idx >= 0) children.splice(idx, 1)
    return
  }
  if (idx >= 0) {
    children[idx] = { name, xml }
    return
  }
  const orderIdx = TCPR_ORDER.indexOf(name)
  let insertAt = children.length
  for (let i = 0; i < children.length; i++) {
    const oi = TCPR_ORDER.indexOf(children[i].name)
    if (oi >= 0 && orderIdx >= 0 && oi > orderIdx) {
      insertAt = i
      break
    }
  }
  children.splice(insertAt, 0, { name, xml })
}

function cellBordersXml(borders: NonNullable<TableCell['borders']>): string {
  const side = (name: 'top' | 'left' | 'bottom' | 'right' | 'tl2br' | 'tr2bl') => {
    const b = borders[name]
    if (!b) return ''
    const sz =
      b.style === 'none' || b.style === 'nil' ? '' : ` w:sz="${b.szEighths ?? 4}" w:space="0"`
    const color =
      b.style === 'none' || b.style === 'nil'
        ? ''
        : ` w:color="${escapeXmlAttr(b.color ?? 'auto')}"`
    return `<w:${name} w:val="${escapeXmlAttr(b.style)}"${sz}${color}/>`
  }

  return `<w:tcBorders>${side('top')}${side('left')}${side('bottom')}${side('right')}${side('tl2br')}${side('tr2bl')}</w:tcBorders>`
}

function cellMarginsXml(tag: string, margins: CellMargins | undefined): string | null {
  const sides = (['top', 'left', 'bottom', 'right'] as const)
    .filter((side) => margins?.[side] != null)
    .map((side) => `<w:${side} w:w="${Math.max(0, Math.round(margins![side]!))}" w:type="dxa"/>`)
  return sides.length ? `<${tag}>${sides.join('')}</${tag}>` : null
}

function cellSpan(cell: TableCell): number {

  const span = Number(cell.colSpan ?? 1)
  if (!Number.isFinite(span)) return 1
  return Math.min(Math.max(1, Math.floor(span)), 1000)
}

function resolvedProps(
  xml: string,
  changeName: string,
  change: PropChangeInfo | null | undefined,
): string {
  const mode = change === null ? 'accept' : change?.resolved
  return mode ? resolvePropChangeXml(xml, changeName, mode) : xml
}

function cellMergeXml(record: PropChangeInfo): string {
  const attr = (name: string, value: string | undefined) =>
    value === undefined ? '' : ` ${name}="${escapeXmlAttr(value)}"`
  return (
    `<w:cellMerge${attr('w:id', record.id ?? '0')}${attr('w:author', record.author)}` +
    `${attr('w:date', record.date)}${attr('w16du:dateUtc', record.dateUtc)}` +
    `${attr('w:vMerge', record.vMerge ?? 'cont')}${attr('w:vMergeOrig', record.vMergeOrig)}/>`
  )
}

function tableCellXml(
  cell: TableCell,
  width: number,
  verticalMerge?: 'restart' | 'continue',
): string {

  const rawTcPr = cell.rawTcPr
    ? resolvedProps(
        resolvedProps(cell.rawTcPr, 'w:tcPrChange', cell.tcPrChange),
        'w:cellMerge',
        cell.cellMerge,
      )
    : ''
  const rawInner = rawTcPr.replace(/^<w:tcPr(?:\s[^>]*)?>/, '').replace(/<\/w:tcPr>$/, '')
  const children: PPrChild[] = rawTcPr.endsWith('</w:tcPr>') ? splitXmlChildren(rawInner) : []
  setTcPrChild(children, 'w:tcW', `<w:tcW w:w="${width}" w:type="dxa"/>`)
  const span = cellSpan(cell)
  setTcPrChild(children, 'w:gridSpan', span > 1 ? `<w:gridSpan w:val="${span}"/>` : null)
  const merge = verticalMerge ?? cell.vMerge
  setTcPrChild(
    children,
    'w:vMerge',
    merge === 'restart'
      ? '<w:vMerge w:val="restart"/>'
      : merge === 'continue'
        ? '<w:vMerge/>'
        : null,
  )

  const cellMerge = cell.cellMerge
  if (cellMerge && !cellMerge.resolved && merge === 'continue' && !rawTcPr.includes('<w:cellMerge'))
    setTcPrChild(children, 'w:cellMerge', cellMergeXml(cellMerge))

  if (cell.borders) setTcPrChild(children, 'w:tcBorders', cellBordersXml(cell.borders))
  setTcPrChild(
    children,
    'w:shd',
    cell.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(cell.fill)}"/>` : null,
  )
  setTcPrChild(
    children,
    'w:vAlign',
    cell.vAlign && cell.vAlign !== 'top' ? `<w:vAlign w:val="${cell.vAlign}"/>` : null,
  )
  if (cell.tcPrEdited) {
    setTcPrChild(
      children,
      'w:textDirection',
      cell.textDirection && cell.textDirection !== 'lrTb'
        ? `<w:textDirection w:val="${cell.textDirection}"/>`
        : null,
    )
    setTcPrChild(children, 'w:tcMar', cellMarginsXml('w:tcMar', cell.cellMarTwips))
    setTcPrChild(children, 'w:noWrap', cell.noWrap ? '<w:noWrap/>' : null)
  }
  const tcPr = children.map((c) => c.xml)
  const paragraphs = cell.richParas?.length
    ? cell.richParas
    : (cell.paras.length > 0 ? cell.paras : ['']).map((text) => ({
        align: cell.align,
        runs: text === '' ? [] : [{ text, bold: cell.bold, color: cell.color }],
      }))
  const paraXmls = paragraphs.map((paragraph) => {
    const list = 'list' in paragraph ? paragraph.list : undefined
    const numPr = list
      ? `<w:numPr><w:ilvl w:val="${list.ilvl}"/><w:numId w:val="${escapeXmlAttr(list.numId)}"/></w:numPr>`
      : ''

    const pPr = mergePPrFormat(`<w:pPr>${numPr}</w:pPr>`, paragraph)
    return `<w:p>${pPr}${runsXml(paragraph.runs, null)}</w:p>`
  })

  const nested = cell.nestedTables ?? []
  const items = paraXmls.map((xml) => ({ tbl: false, xml }))
  for (let i = nested.length - 1; i >= 0; i--) {
    const at = Math.min(cell.nestedTableAnchors?.[i] ?? paraXmls.length, paraXmls.length)
    items.splice(at, 0, { tbl: true, xml: generateTableModelXml(nested[i]) })
  }
  const tail = items.length === 0 || items[items.length - 1].tbl ? '<w:p/>' : ''
  const content = items.map((item) => item.xml).join('')
  return `<w:tc><w:tcPr>${tcPr.join('')}</w:tcPr>${content}${tail}</w:tc>`
}

const TBL_PR_ORDER = [
  'w:tblStyle',
  'w:tblpPr',
  'w:tblOverlap',
  'w:bidiVisual',
  'w:tblStyleRowBandSize',
  'w:tblStyleColBandSize',
  'w:tblW',
  'w:jc',
  'w:tblCellSpacing',
  'w:tblInd',
  'w:tblBorders',
  'w:shd',
  'w:tblLayout',
  'w:tblCellMar',
  'w:tblLook',
  'w:tblCaption',
  'w:tblDescription',
] as const

function setTblPrChild(tblPr: string, name: string, xml: string | null): string {
  const selfClosing = /^<w:tblPr(?:\s[^>]*)?\/>$/.test(tblPr)
  const open = selfClosing ? tblPr.replace(/\/>$/, '>') : /^<w:tblPr(?:\s[^>]*)?>/.exec(tblPr)?.[0]
  if (!open) return tblPr
  const inner = selfClosing ? '' : tblPr.slice(open.length, tblPr.lastIndexOf('</w:tblPr>'))
  const children = splitXmlChildren(inner).filter((child) => child.name !== name)
  if (xml) {
    const order = TBL_PR_ORDER.indexOf(name as (typeof TBL_PR_ORDER)[number])
    const at = children.findIndex((child) => {
      const childOrder = TBL_PR_ORDER.indexOf(child.name as (typeof TBL_PR_ORDER)[number])
      return order >= 0 && childOrder >= 0 && childOrder > order
    })
    children.splice(at < 0 ? children.length : at, 0, { name, xml })
  }
  return `${open}${children.map((child) => child.xml).join('')}</w:tblPr>`
}

function tableLookXml(look: NonNullable<TableModel['tableLook']>): string {
  const val =
    (look.firstRow ? 0x20 : 0) |
    (look.lastRow ? 0x40 : 0) |
    (look.firstColumn ? 0x80 : 0) |
    (look.lastColumn ? 0x100 : 0) |
    (look.bandedRows ? 0 : 0x200) |
    (look.bandedColumns ? 0 : 0x400)
  return (
    `<w:tblLook w:val="${val.toString(16).toUpperCase().padStart(4, '0')}"` +
    ` w:firstRow="${look.firstRow ? 1 : 0}" w:lastRow="${look.lastRow ? 1 : 0}"` +
    ` w:firstColumn="${look.firstColumn ? 1 : 0}" w:lastColumn="${look.lastColumn ? 1 : 0}"` +
    ` w:noHBand="${look.bandedRows ? 0 : 1}" w:noVBand="${look.bandedColumns ? 0 : 1}"/>`
  )
}

function originalTblPrOf(tableXml: string): string | undefined {
  const open = /<w:tbl[\s>]/.exec(tableXml)
  if (!open) return undefined
  const innerStart = tableXml.indexOf('>', open.index) + 1
  const innerEnd = tableXml.lastIndexOf('</w:tbl>')
  if (innerStart <= 0 || innerEnd < innerStart) return undefined
  return splitXmlChildren(tableXml.slice(innerStart, innerEnd)).find((c) => c.name === 'w:tblPr')
    ?.xml
}

export function generateTableModelXml(model: TableModel, originalTableXml?: string): string {

  let columnCount = Math.max(1, model.colWidthsPct?.length ?? 0)
  for (const row of model.rows) {
    const span = row.reduce((sum, cell) => sum + cellSpan(cell), 0)
    if (span > columnCount) columnCount = span
  }
  const percentages =
    model.colWidthsPct?.length === columnCount
      ? model.colWidthsPct
      : Array.from({ length: columnCount }, () => 100 / columnCount)
  const totalPct = percentages.reduce((sum, value) => sum + value, 0) || 100
  const widths =
    model.colWidthsTwips?.length === columnCount
      ? model.colWidthsTwips.map((value) => Math.max(1, Math.round(value)))
      : percentages.map((value) => Math.max(1, Math.round((value / totalPct) * 9360)))
  const totalWidth = widths.reduce((sum, value) => sum + value, 0)
  const border = (name: string) => `<w:${name} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`
  const sides = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'] as const

  const borders =
    '<w:tblBorders>' +
    sides
      .map((name) => {
        const b = model.borders?.[name]
        if (!b) return model.borders ? '' : border(name)
        return (
          `<w:${name} w:val="${escapeXmlAttr(b.style)}"` +
          (b.szEighths != null ? ` w:sz="${Math.round(b.szEighths)}"` : '') +
          ` w:space="0" w:color="${escapeXmlAttr(b.color ?? 'auto')}"/>`
        )
      })
      .join('') +
    '</w:tblBorders>'
  const marSides = ['top', 'left', 'bottom', 'right'] as const
  const cellMar = model.cellMarTwips
    ? '<w:tblCellMar>' +
      marSides
        .map((name) => {
          const w = model.cellMarTwips?.[name]
          return w != null ? `<w:${name} w:w="${Math.round(w)}" w:type="dxa"/>` : ''
        })
        .join('') +
      '</w:tblCellMar>'
    : ''
  const gridChange = model.tblGridChange
  const gridRecord =
    gridChange && !gridChange.resolved
      ? `<w:tblGridChange w:id="${escapeXmlAttr(gridChange.id ?? '0')}"><w:tblGrid>${gridChange.oldXml ?? ''}</w:tblGrid></w:tblGridChange>`
      : ''
  const grid = `<w:tblGrid>${widths.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}${gridRecord}</w:tblGrid>`
  const rows = model.rows
    .map((row, ri) => {
      let gridColumn = 0
      const cells: string[] = []

      const edges = { before: 0, wBefore: 0, after: 0, wAfter: 0 }
      for (const cell of row) {
        const span = cellSpan(cell)
        const width = widths
          .slice(gridColumn, gridColumn + span)
          .reduce((sum, value) => sum + value, 0)
        gridColumn += span
        if (cell.gridGap) {
          if (cells.length === 0) {
            edges.before += span
            edges.wBefore += width
          } else {
            edges.after += span
            edges.wAfter += width
          }
          continue
        }
        cells.push(tableCellXml(cell, width))
      }

      let trPr = resolvedProps(model.rawTrPrs?.[ri] ?? '', 'w:trPrChange', model.rowPrChanges?.[ri])
      if (trPr && !trPr.endsWith('</w:trPr>')) trPr = ''
      let tblPrEx = resolvedProps(
        model.rawTblPrExs?.[ri] ?? '',
        'w:tblPrExChange',
        model.rowTblPrExChanges?.[ri],
      )
      if (tblPrEx && !tblPrEx.endsWith('</w:tblPrEx>')) tblPrEx = ''

      trPr = trPr.replace(/<w:(?:gridBefore|gridAfter|wBefore|wAfter)\b[^>]*\/>/g, '')
      if (edges.before > 0 || edges.after > 0) {
        const edgeXml =
          (edges.before > 0 ? `<w:gridBefore w:val="${edges.before}"/>` : '') +
          (edges.after > 0 ? `<w:gridAfter w:val="${edges.after}"/>` : '') +
          (edges.before > 0 ? `<w:wBefore w:w="${edges.wBefore}" w:type="dxa"/>` : '') +
          (edges.after > 0 ? `<w:wAfter w:w="${edges.wAfter}" w:type="dxa"/>` : '')
        if (!trPr) trPr = `<w:trPr>${edgeXml}</w:trPr>`
        else {
          const head =
            /^<w:trPr(?:\s[^>]*)?>(?:<w:cnfStyle\b[^>]*\/>)?(?:<w:divId\b[^>]*\/>)?/.exec(trPr)!
          trPr = trPr.slice(0, head[0].length) + edgeXml + trPr.slice(head[0].length)
        }
      } else if (/^<w:trPr(?:\s[^>]*)?>\s*<\/w:trPr>$/.test(trPr)) {
        trPr = ''
      }
      const repeatHeader = model.repeatHeaderRows?.[ri]
      if (repeatHeader !== null && repeatHeader !== undefined) {
        trPr = trPr.replace(/<w:tblHeader(?:\s[^>]*)?\/>/g, '')
        if (repeatHeader) {
          const tag = '<w:tblHeader/>'
          trPr = trPr ? trPr.replace('</w:trPr>', `${tag}</w:trPr>`) : `<w:trPr>${tag}</w:trPr>`
        } else if (/^<w:trPr(?:\s[^>]*)?>\s*<\/w:trPr>$/.test(trPr)) {
          trPr = ''
        }
      }
      const cantSplit = model.rowCantSplit?.[ri]
      if (cantSplit !== null && cantSplit !== undefined) {
        trPr = trPr.replace(/<w:cantSplit(?:\s[^>]*)?\/>/g, '')
        if (cantSplit) {

          const tag = '<w:cantSplit/>'
          const at = trPr.search(/<w:trHeight\b|<w:tblHeader\b|<\/w:trPr>/)
          trPr = trPr ? trPr.slice(0, at) + tag + trPr.slice(at) : `<w:trPr>${tag}</w:trPr>`
        } else if (/^<w:trPr(?:\s[^>]*)?>\s*<\/w:trPr>$/.test(trPr)) {
          trPr = ''
        }
      }
      const h = model.rowHeightsTwips?.[ri]
      if (h != null && h > 0) {
        const rule = model.rowHeightRules?.[ri] === 'exact' ? 'exact' : 'atLeast'
        const tag = `<w:trHeight w:val="${Math.round(h)}" w:hRule="${rule}"/>`
        if (!trPr) trPr = `<w:trPr>${tag}</w:trPr>`
        else if (/<w:trHeight[^>]*\/>/.test(trPr)) trPr = trPr.replace(/<w:trHeight[^>]*\/>/, tag)
        else trPr = trPr.replace('</w:trPr>', `${tag}</w:trPr>`)
      } else if (trPr) {
        trPr = trPr.replace(/<w:trHeight[^>]*\/>/, '')
        if (/^<w:trPr(?:\s[^>]*)?>\s*<\/w:trPr>$/.test(trPr)) trPr = ''
      }
      return `<w:tr>${tblPrEx}${trPr}${cells.join('')}</w:tr>`
    })
    .join('')
  const originalTblPr = originalTableXml ? originalTblPrOf(originalTableXml) : undefined
  const tblInd =
    model.indentTwips && Math.round(model.indentTwips) !== 0
      ? `<w:tblInd w:w="${Math.round(model.indentTwips)}" w:type="dxa"/>`
      : ''
  let tblPr = resolvedProps(
    originalTblPr ??
      `<w:tblPr><w:tblW w:w="${totalWidth}" w:type="dxa"/>${tblInd}${borders}</w:tblPr>`,
    'w:tblPrChange',
    model.tblPrChange,
  )

  if (model.tblStyleId !== undefined) {
    tblPr = setTblPrChild(
      tblPr,
      'w:tblStyle',
      model.tblStyleId === '' ? null : `<w:tblStyle w:val="${escapeXmlAttr(model.tblStyleId)}"/>`,
    )
  }

  const requestedFloatSide =
    model.floatSide === undefined && model.floatPos
      ? model.floatPos.xTwips > 4680
        ? 'right'
        : 'left'
      : model.floatSide
  if (requestedFloatSide !== undefined || (!originalTblPr && model.floatPos)) {
    if (!requestedFloatSide) {
      tblPr = setTblPrChild(tblPr, 'w:tblpPr', null)
      tblPr = setTblPrChild(tblPr, 'w:tblOverlap', null)
    } else {
      const pos = model.floatPos ?? {
        xTwips: requestedFloatSide === 'right' ? Math.max(0, 9360 - totalWidth) : 0,
        yTwips: 0,
      }
      const distance = pos.distanceTwips ?? {}
      const attr = (name: string, value: number | undefined) =>
        value == null ? '' : ` w:${name}="${Math.max(0, Math.round(value))}"`
      const tag =
        `<w:tblpPr${attr('leftFromText', distance.left)}${attr('rightFromText', distance.right)}` +
        `${attr('topFromText', distance.top)}${attr('bottomFromText', distance.bottom)}` +
        ` w:vertAnchor="${pos.vertAnchor ?? 'page'}"` +
        ` w:horzAnchor="${pos.horzAnchor ?? 'page'}"` +
        ` w:tblpX="${Math.round(pos.xTwips)}" w:tblpY="${Math.round(pos.yTwips)}"/>`
      tblPr = setTblPrChild(tblPr, 'w:tblpPr', tag)
      tblPr = setTblPrChild(tblPr, 'w:tblOverlap', '<w:tblOverlap w:val="overlap"/>')
    }
  }
  const effectiveAutoFit =
    model.autoFit ?? (!originalTblPr ? (model.autoLayout ? 'contents' : 'fixed') : null)
  if (effectiveAutoFit) {
    tblPr = setTblPrChild(
      tblPr,
      'w:tblW',
      effectiveAutoFit === 'window'
        ? '<w:tblW w:w="5000" w:type="pct"/>'
        : effectiveAutoFit === 'contents'
          ? '<w:tblW w:w="0" w:type="auto"/>'
          : `<w:tblW w:w="${totalWidth}" w:type="dxa"/>`,
    )
    tblPr = setTblPrChild(
      tblPr,
      'w:tblLayout',
      `<w:tblLayout w:type="${effectiveAutoFit === 'fixed' ? 'fixed' : 'autofit'}"/>`,
    )
  }
  if (model.cellMarTwips !== undefined) {
    tblPr = setTblPrChild(tblPr, 'w:tblCellMar', cellMar || null)
  }
  if (model.tableLook) {
    tblPr = setTblPrChild(tblPr, 'w:tblLook', tableLookXml(model.tableLook))
  } else if (model.tblStyleId && !/<w:tblLook[\s/>]/.test(tblPr)) {
    tblPr = setTblPrChild(
      tblPr,
      'w:tblLook',
      tableLookXml({
        firstRow: true,
        lastRow: false,
        firstColumn: true,
        lastColumn: false,
        bandedRows: true,
        bandedColumns: false,
      }),
    )
  }

  if (model.align) {
    tblPr = setTblPrChild(
      tblPr,
      'w:jc',
      model.align === 'left' ? null : `<w:jc w:val="${model.align}"/>`,
    )
  }
  if (model.caption !== undefined) {
    tblPr = setTblPrChild(
      tblPr,
      'w:tblCaption',
      model.caption ? `<w:tblCaption w:val="${escapeXmlAttr(model.caption)}"/>` : null,
    )
  }
  if (model.description !== undefined) {
    tblPr = setTblPrChild(
      tblPr,
      'w:tblDescription',
      model.description ? `<w:tblDescription w:val="${escapeXmlAttr(model.description)}"/>` : null,
    )
  }
  return `<w:tbl>${tblPr}${grid}${rows}</w:tbl>`
}

export const NEW_PICTURE_TOKEN_PREFIX = 'aidocs-new-pic-'

export interface InlinePictureXmlOptions {
  rId: string

  docPrId: string | number
  widthPx: number
  heightPx: number
  altText?: string
  rotDeg?: number
  flipH?: boolean
  flipV?: boolean
}

export function resizeInlinePictureXml(xml: string, widthPx: number, heightPx: number): string {
  if (!/<wp:inline[\s>]/.test(xml)) return xml
  return resizeDrawingExtents(xml, widthPx, heightPx)
}

export function resizeAnchoredPictureXml(xml: string, widthPx: number, heightPx: number): string {
  if (!/<wp:anchor[\s>]/.test(xml) || /<wpg:/.test(xml)) return xml
  if ((xml.match(/<pic:pic[\s>]/g) ?? []).length !== 1) return xml
  return resizeDrawingExtents(xml, widthPx, heightPx)
}

function resizeDrawingExtents(xml: string, widthPx: number, heightPx: number): string {
  if (!(widthPx > 0) || !(heightPx > 0)) return xml
  const cx = Math.max(1, Math.round(widthPx * EMU_PER_PX))
  const cy = Math.max(1, Math.round(heightPx * EMU_PER_PX))
  const extent = /<wp:extent\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(xml)
  if (!extent) return xml
  const samePx = (emu: string, px: number) =>
    Math.round((Number(emu) / EMU_PER_PX) * 100) / 100 === px
  if (samePx(extent[1], widthPx) && samePx(extent[2], heightPx)) return xml
  const ext = (tag: string) =>
    tag.replace(/\bcx="\d+"/, `cx="${cx}"`).replace(/\bcy="\d+"/, `cy="${cy}"`)
  let out = xml.replace(/<wp:extent\b[^>]*>/, ext)
  const pic = /<pic:spPr[\s>][\s\S]*?<\/pic:spPr>/.exec(out)
  if (pic) out = out.replace(pic[0], pic[0].replace(/<a:ext\b[^>]*>/, ext))
  return out
}

export function inlinePictureDrawingXml(o: InlinePictureXmlOptions): string {
  const cx = Math.max(1, Math.round(o.widthPx * EMU_PER_PX))
  const cy = Math.max(1, Math.round(o.heightPx * EMU_PER_PX))

  const rot = o.rotDeg ? ((Math.round(o.rotDeg) % 360) + 360) % 360 : 0
  const rad = (rot * Math.PI) / 180
  const bw = Math.abs(cx * Math.cos(rad)) + Math.abs(cy * Math.sin(rad))
  const bh = Math.abs(cx * Math.sin(rad)) + Math.abs(cy * Math.cos(rad))
  const eeX = Math.max(0, Math.round((bw - cx) / 2))
  const eeY = Math.max(0, Math.round((bh - cy) / 2))
  const id = String(o.docPrId)
  const name = `Picture ${id}`
  return (
    '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:effectExtent l="${eeX}" t="${eeY}" r="${eeX}" b="${eeY}"/>` +
    `<wp:docPr id="${id}" name="${name}"${o.altText ? ` descr="${escapeXmlAttr(o.altText)}"` : ''}/>` +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${o.rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm${rot ? ` rot="${rot * 60000}"` : ''}${o.flipH ? ' flipH="1"' : ''}${o.flipV ? ' flipV="1"' : ''}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
  )
}

export function generateTableXml(rows: number, cols: number, opts: TableGenOptions = {}): string {
  const safeRows = Math.min(Math.max(rows, 1), 50)
  const safeCols = Math.min(Math.max(cols, 1), 20)
  const totalWidth = 9360
  const colWidth = Math.floor(totalWidth / safeCols)
  const border = (name: string) => `<w:${name} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`
  const borders =
    '<w:tblBorders>' +
    ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(border).join('') +
    '</w:tblBorders>'
  const grid = `<w:tblGrid>${`<w:gridCol w:w="${colWidth}"/>`.repeat(safeCols)}</w:tblGrid>`
  const cell = (header: boolean) =>
    `<w:tc><w:tcPr><w:tcW w:w="${colWidth}" w:type="dxa"/>` +
    (header ? `<w:shd w:val="clear" w:color="auto" w:fill="${TABLE_HEADER_FILL}"/>` : '') +
    '</w:tcPr>' +
    (header ? '<w:p><w:r><w:rPr><w:b/></w:rPr></w:r></w:p>' : '<w:p/>') +
    '</w:tc>'
  const row = (header: boolean) => `<w:tr>${cell(header).repeat(safeCols)}</w:tr>`
  const body = opts.headerRow
    ? row(true) + row(false).repeat(Math.max(safeRows - 1, 0))
    : row(false).repeat(safeRows)
  return (
    `<w:tbl><w:tblPr><w:tblW w:w="${totalWidth}" w:type="dxa"/>${borders}` +
    `<w:tblLayout w:type="fixed"/></w:tblPr>${grid}${body}</w:tbl>` +

    '<w:p/>'
  )
}

export interface TocEntry {

  level: number
  text: string

  pageNo?: number
}

export function generateTocFieldXml(entries: TocEntry[]): string[] {
  if (entries.length === 0) return []
  let deepest = 1
  for (const entry of entries) {
    if (entry.level > deepest) deepest = entry.level
  }
  const maxLevel = Math.min(deepest, 9)
  const pPr = (level: number) =>
    `<w:pPr><w:pStyle w:val="TOC${Math.min(Math.max(level, 1), 9)}"/>` +
    '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs>' +
    '<w:rPr><w:noProof/></w:rPr></w:pPr>'
  const entryRuns = (text: string, pageNo?: number) =>
    `<w:r><w:rPr><w:noProof/></w:rPr><w:t xml:space="preserve">${escapeXmlText(text)}</w:t></w:r>` +
    '<w:r><w:rPr><w:noProof/></w:rPr><w:tab/></w:r>' +
    (pageNo !== undefined ? `<w:r><w:rPr><w:noProof/></w:rPr><w:t>${pageNo}</w:t></w:r>` : '')
  const begin =
    '<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>' +
    `<w:r><w:instrText xml:space="preserve"> TOC \\o "1-${maxLevel}" \\h \\z \\u </w:instrText></w:r>` +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
  const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'

  return entries.map((entry, i) => {
    const first = i === 0 ? begin : ''
    const last = i === entries.length - 1 ? end : ''
    return `<w:p>${pPr(entry.level)}${first}${entryRuns(entry.text, entry.pageNo)}${last}</w:p>`
  })
}

export function generateCaptionXml(label: string, number: number, text: string): string {
  const rPr = '<w:rPr><w:color w:val="44546A"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
  const run = (inner: string) => `<w:r>${rPr}${inner}</w:r>`
  return (
    '<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="80" w:after="200"/></w:pPr>' +
    run(`<w:t xml:space="preserve">${escapeXmlText(label)} </w:t>`) +
    run('<w:fldChar w:fldCharType="begin" w:dirty="true"/>') +
    run(
      `<w:instrText xml:space="preserve"> SEQ ${escapeXmlText(label)} \\* ARABIC </w:instrText>`,
    ) +
    run('<w:fldChar w:fldCharType="separate"/>') +
    run(`<w:t>${number}</w:t>`) +
    run('<w:fldChar w:fldCharType="end"/>') +
    (text ? run(`<w:t xml:space="preserve"> ${escapeXmlText(text)}</w:t>`) : '') +
    '</w:p>'
  )
}

export function generateIndexFieldXml(terms: string[]): string[] {
  const unique = [...new Set(terms.map((t) => t.trim()).filter(Boolean))]
  if (unique.length === 0) return []
  unique.sort((a, b) => a.localeCompare(b, 'zh-CN'))
  const begin =
    '<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> INDEX \\c "2" </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
  const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
  const pPr =
    '<w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="4300"/></w:tabs>' +
    '<w:rPr><w:noProof/></w:rPr></w:pPr>'
  return unique.map((term, i) => {
    const first = i === 0 ? begin : ''
    const last = i === unique.length - 1 ? end : ''
    return (
      `<w:p>${pPr}${first}` +
      `<w:r><w:rPr><w:noProof/></w:rPr><w:t xml:space="preserve">${escapeXmlText(term)}</w:t></w:r>` +
      '<w:r><w:rPr><w:noProof/></w:rPr><w:tab/></w:r>' +
      `${last}</w:p>`
    )
  })
}

function generateRunsXml(runs: Run[], ctx: GenerateContext): string {
  return runsXml(runs, ctx.allocateHyperlinkRel, ctx.allocateRevisionId)
}

export function inlineRunsXml(runs: Run[]): string {
  return runsXml(runs, null)
}

function runsXml(
  runs: Run[],
  allocate: ((href: string) => string) | null,
  allocateRevisionId?: () => string,
): string {

  const firstOf = new Map<string, number>()
  const lastOf = new Map<string, number>()
  runs.forEach((run, i) => {
    for (const id of run.commentIds ?? []) {
      if (!firstOf.has(id)) firstOf.set(id, i)
      lastOf.set(id, i)
    }
  })
  const startsAt = (i: number) =>
    [...firstOf]
      .filter(([, at]) => at === i)
      .map(([id]) => `<w:commentRangeStart w:id="${escapeXmlAttr(id)}"/>`)
      .join('')
  const endsAt = (i: number) =>
    [...lastOf]
      .filter(([, at]) => at === i)
      .map(
        ([id]) =>
          `<w:commentRangeEnd w:id="${escapeXmlAttr(id)}"/>` +
          `<w:r><w:commentReference w:id="${escapeXmlAttr(id)}"/></w:r>`,
      )
      .join('')

  const parts: string[] = []

  const emitRange = (from: number, to: number) => {
    let i = from
    while (i < to) {
      const run = runs[i]
      if (run.link) {

        const group: Run[] = []
        const groupStart = i
        const href = run.link.href
        let rId = run.link.rId
        while (i < to && runs[i].link && runs[i].link!.href === href) {
          const next = runs[i].link!.rId
          if (group.length > 0 && next !== undefined && rId !== undefined && next !== rId) break
          rId = rId ?? next
          group.push(runs[i])
          i++
        }

        for (let j = groupStart; j < i; j++) parts.push(startsAt(j))
        const tooltip = group[0]?.link?.tooltip
        const tipAttr = tooltip ? ` w:tooltip="${escapeXmlAttr(tooltip)}"` : ''
        if (href.startsWith('#')) {
          const inner = group.map((r) => runFragmentXml(r, true)).join('')
          parts.push(
            `<w:hyperlink w:anchor="${escapeXmlAttr(href.slice(1))}"${tipAttr}>${inner}</w:hyperlink>`,
          )
        } else {
          const finalRId = rId ?? allocate?.(href)
          if (finalRId) {
            const inner = group.map((r) => runFragmentXml(r, true)).join('')
            parts.push(
              `<w:hyperlink r:id="${escapeXmlAttr(finalRId)}"${tipAttr}>${inner}</w:hyperlink>`,
            )
          } else {
            parts.push(group.map((r) => runFragmentXml(r, false)).join(''))
          }
        }
        for (let j = groupStart; j < i; j++) parts.push(endsAt(j))
      } else {
        parts.push(startsAt(i))
        parts.push(runFragmentXml(run, false))
        parts.push(endsAt(i))
        i++
      }
    }
  }

  const revKey = (r: Run) =>
    r.ins || r.del
      ? JSON.stringify([
          r.ins?.author ?? null,
          r.ins?.date ?? null,
          r.ins?.dateUtc ?? null,
          r.ins?.id ?? null,
          r.ins?.move ?? null,
          r.del?.author ?? null,
          r.del?.date ?? null,
          r.del?.dateUtc ?? null,
          r.del?.id ?? null,
          r.del?.move ?? null,
        ])
      : ''
  let revSeq = 9001
  const mintRevisionId = allocateRevisionId ?? (() => String(revSeq++))

  const emittedIds = new Set<string>()
  const revisionId = (info: RevisionInfo) => {
    let id = info.id && !emittedIds.has(info.id) ? info.id : mintRevisionId()
    while (emittedIds.has(id)) id = mintRevisionId()
    emittedIds.add(id)
    return id
  }
  const revAttrs = (info: RevisionInfo) =>
    ` w:id="${escapeXmlAttr(revisionId(info))}"` +
    ` w:author="${escapeXmlAttr(info.author)}"` +
    (info.date ? ` w:date="${escapeXmlAttr(info.date)}"` : '') +
    (info.dateUtc ? ` w16du:dateUtc="${escapeXmlAttr(info.dateUtc)}"` : '')

  const moveOf = (r: Run | undefined): { side: 'From' | 'To'; name: string } | null =>
    r?.del?.move
      ? { side: 'From', name: r.del.move }
      : r?.ins?.move
        ? { side: 'To', name: r.ins.move }
        : null
  const sameMove = (a: ReturnType<typeof moveOf>, b: ReturnType<typeof moveOf>) =>
    !!a && !!b && a.side === b.side && a.name === b.name
  let openRange: { side: 'From' | 'To'; id: string } | null = null
  let g = 0
  while (g < runs.length) {
    const key = revKey(runs[g])
    let end = g
    while (end < runs.length && revKey(runs[end]) === key) end++
    if (key === '') {
      emitRange(g, end)
    } else {
      const { ins, del } = runs[g]
      const move = moveOf(runs[g])
      if (move && !sameMove(move, moveOf(runs[g - 1]))) {
        const info = move.side === 'From' ? del! : ins!
        const id = mintRevisionId()
        parts.push(
          `<w:move${move.side}RangeStart w:id="${escapeXmlAttr(id)}"` +
            ` w:author="${escapeXmlAttr(info.author)}"` +
            (info.date ? ` w:date="${escapeXmlAttr(info.date)}"` : '') +
            ` w:name="${escapeXmlAttr(move.name)}"/>`,
        )
        openRange = { side: move.side, id }
      }
      const insTag = ins?.move ? 'w:moveTo' : 'w:ins'
      const delTag = del?.move ? 'w:moveFrom' : 'w:del'
      if (ins) parts.push(`<${insTag}${revAttrs(ins)}>`)
      if (del) parts.push(`<${delTag}${revAttrs(del)}>`)
      emitRange(g, end)
      if (del) parts.push(`</${delTag}>`)
      if (ins) parts.push(`</${insTag}>`)
      if (openRange && !sameMove(move, moveOf(runs[end]))) {
        parts.push(`<w:move${openRange.side}RangeEnd w:id="${escapeXmlAttr(openRange.id)}"/>`)
        openRange = null
      }
    }
    g = end
  }
  return parts.join('')
}

function splitGlyphRuns(
  run: Run,
  isGlyph: (ch: string) => boolean,
  glyphXml: (ch: string) => string,
  plainXml: (text: string) => string,
): string {
  let out = ''
  let plain = ''
  for (const ch of run.text) {
    if (isGlyph(ch)) {
      if (plain) out += plainXml(plain)
      plain = ''
      out += glyphXml(ch)
    } else plain += ch
  }
  if (plain) out += plainXml(plain)
  return out
}

function runFragmentXml(run: Run, insideLink: boolean): string {

  if (run.math) {
    return run.math.display ? `<m:oMathPara>${run.math.omml}</m:oMathPara>` : run.math.omml
  }

  if (run.ruby) return `<w:r>${run.ruby.xml}</w:r>`

  if (run.image) {
    const text = run.text === '' ? '' : generateRunXml({ ...run, image: undefined }, insideLink)
    return `${text}<w:r>${run.rawRPr ?? ''}${run.image.xml}</w:r>`
  }
  if (run.sym) {
    return (
      `<w:r>${runRPrXml(run, insideLink)}<w:sym w:font="${escapeXmlAttr(run.sym.font)}"` +
      ` w:char="${escapeXmlAttr(run.sym.char)}"/></w:r>`
    )
  }
  if (run.noteRef) {
    const tag = run.noteRef.kind === 'footnote' ? 'w:footnoteReference' : 'w:endnoteReference'

    const markerRPr = run.rawRPr ?? '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
    return `<w:r>${markerRPr}<${tag} w:id="${escapeXmlAttr(run.noteRef.id)}"/></w:r>`
  }
  if (run.refField !== undefined) {

    const name = run.refField.replace(/"/g, '')
    const instr = run.refInstr ?? ` REF ${name} \\h `
    return (
      `<w:r><w:fldChar w:fldCharType="begin"${run.fldDirty ? ' w:dirty="true"' : ''}/></w:r>` +
      `<w:r><w:instrText xml:space="preserve">${escapeXmlText(instr)}</w:instrText></w:r>` +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      generateRunXml({ ...run, refField: undefined, fldDirty: undefined }, insideLink) +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )
  }
  if (run.sdtCheckboxXml) {

    const glyphs = sdtCheckboxGlyphs(run.sdtCheckboxXml)
    const inner = (text: string) =>
      generateRunXml({ ...run, text, sdtCheckboxXml: undefined }, insideLink)
    return splitGlyphRuns(
      run,
      (ch) => ch === glyphs.checked || ch === glyphs.unchecked,
      (ch) =>
        `<w:sdt>${syncSdtCheckbox(run.sdtCheckboxXml!, sdtCheckboxIsChecked(run.sdtCheckboxXml!, ch))}` +
        `<w:sdtContent>${inner(ch)}</w:sdtContent></w:sdt>`,
      inner,
    )
  }
  if (run.instrField !== undefined) {

    const instrXml =
      `<w:r><w:instrText xml:space="preserve"> ${escapeXmlText(run.instrField)} </w:instrText></w:r>` +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    const endXml = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    if (run.zoteroFieldPart && run.zoteroFieldPart !== 'single') {
      const cachedXml = generateRunXml(
        {
          ...run,
          instrField: undefined,
          zoteroFieldId: undefined,
          zoteroFieldPart: undefined,
        },
        insideLink,
      )
      if (run.zoteroFieldPart === 'begin') {
        return '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' + instrXml + cachedXml
      }
      if (run.zoteroFieldPart === 'end') return cachedXml + endXml
      return cachedXml
    }
    if (run.fldBeginXml) {

      const syncedField = (checked: boolean): string => {
        const val = `<w:checked w:val="${checked ? '1' : '0'}"/>`
        let begin = run.fldBeginXml!.replace(/<w:checked(?:\s[^>]*)?\/>/g, '')
        if (begin.includes('</w:checkBox>'))
          begin = begin.replace('</w:checkBox>', `${val}</w:checkBox>`)
        else
          begin = begin.replace(/<w:checkBox((?:\s[^>]*)?)\/>/, `<w:checkBox$1>${val}</w:checkBox>`)
        return begin + instrXml + endXml
      }

      return splitGlyphRuns(
        run,
        (ch) => ch === '☐' || ch === '☒',
        (ch) => syncedField(ch === '☒'),
        (plain) =>
          generateRunXml(
            { ...run, text: plain, instrField: undefined, fldBeginXml: undefined },
            insideLink,
          ),
      )
    }
    return (
      `<w:r><w:fldChar w:fldCharType="begin"${run.fldDirty ? ' w:dirty="true"' : ''}/></w:r>` +
      instrXml +
      generateRunXml({ ...run, instrField: undefined, fldDirty: undefined }, insideLink) +
      endXml
    )
  }
  let xml = run.text === '' ? '' : generateRunXml(run, insideLink)
  if (run.xeTerm !== undefined) {

    const term = run.xeTerm.replace(/"/g, '')
    xml +=
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      `<w:r><w:instrText xml:space="preserve"> XE "${escapeXmlText(term)}" </w:instrText></w:r>` +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
  }
  return xml
}

export const RPR_CHILD_ORDER = [
  'w:rStyle',
  'w:rFonts',
  'w:b',
  'w:bCs',
  'w:i',
  'w:iCs',
  'w:caps',
  'w:smallCaps',
  'w:strike',
  'w:dstrike',
  'w:outline',
  'w:shadow',
  'w:emboss',
  'w:imprint',
  'w:noProof',
  'w:snapToGrid',
  'w:vanish',
  'w:webHidden',
  'w:color',
  'w:spacing',
  'w:w',
  'w:kern',
  'w:position',
  'w:sz',
  'w:szCs',
  'w:highlight',
  'w:u',
  'w:effect',
  'w:bdr',
  'w:shd',
  'w:fitText',
  'w:vertAlign',
  'w:rtl',
  'w:cs',
  'w:em',
  'w:lang',
  'w:eastAsianLayout',
  'w:specVanish',
  'w:oMath',
  'w:rPrChange',
]

const RUN_MANAGED_GROUPS: Array<{ key: string; tags: string[] }> = [
  { key: 'rStyle', tags: ['w:rStyle'] },
  { key: 'rFonts', tags: ['w:rFonts'] },
  { key: 'bold', tags: ['w:b', 'w:bCs'] },
  { key: 'italic', tags: ['w:i', 'w:iCs'] },
  { key: 'strike', tags: ['w:strike'] },
  { key: 'caps', tags: ['w:caps', 'w:smallCaps'] },
  { key: 'dstrike', tags: ['w:dstrike'] },
  { key: 'vanish', tags: ['w:vanish'] },
  { key: 'color', tags: ['w:color'] },
  { key: 'spacing', tags: ['w:spacing'] },
  { key: 'scale', tags: ['w:w'] },
  { key: 'kern', tags: ['w:kern'] },
  { key: 'position', tags: ['w:position'] },
  { key: 'size', tags: ['w:sz', 'w:szCs'] },
  { key: 'highlight', tags: ['w:highlight'] },
  { key: 'underline', tags: ['w:u'] },
  { key: 'shading', tags: ['w:shd'] },
  { key: 'vertAlign', tags: ['w:vertAlign'] },
  { key: 'rtl', tags: ['w:rtl'] },
  { key: 'rPrChange', tags: ['w:rPrChange'] },
]

const rawAttr = (xml: string | undefined, attr: string): string | undefined =>
  xml ? new RegExp(` ${attr}="([^"]*)"`).exec(xml)?.[1] : undefined

function rawBool(xml: string | undefined): boolean {
  return rawOnOff(xml) === true
}

function rawOnOff(xml: string | undefined): boolean | undefined {
  if (!xml) return undefined
  const val = rawAttr(xml, 'w:val')
  if (val === undefined) return true
  return !['0', 'false', 'none', 'off'].includes(val.toLowerCase())
}

const rawInt = (xml: string | undefined): number | undefined => {
  const v = rawAttr(xml, 'w:val')
  if (v === undefined) return undefined
  const n = parseInt(v, 10)
  return Number.isNaN(n) ? undefined : n
}

function rawCaps(caps: string | undefined, smallCaps: string | undefined): Run['caps'] {
  const c = rawOnOff(caps)
  const sc = rawOnOff(smallCaps)
  if (c) return 'all'
  if (sc) return 'small'
  if (c === false || sc === false) return 'none'
  return undefined
}

const onOffXml = (tag: string, on: boolean): string => (on ? `<${tag}/>` : `<${tag} w:val="0"/>`)

function freshRFontsXml(
  font: string | undefined,
  fontAscii: string | undefined,
  fontCs?: string,
  eastAsiaFont?: string,
): string {

  const legacy = font && fontAscii === undefined && eastAsiaFont === undefined ? font : undefined
  const ascii = fontAscii ?? legacy

  const ea = eastAsiaFont ?? (fontAscii !== undefined && font === fontAscii ? undefined : font)
  const cs = fontCs ?? legacy
  return `<w:rFonts${ascii ? ` w:ascii="${escapeXmlAttr(ascii)}"` : ''}${ea ? ` w:eastAsia="${escapeXmlAttr(ea)}"` : ''}${ascii ? ` w:hAnsi="${escapeXmlAttr(ascii)}"` : ''}${cs ? ` w:cs="${escapeXmlAttr(cs)}"` : ''}/>`
}

function mergeRFontsXml(rawXml: string, run: Run): string {
  const attrs = new Map<string, string>()
  for (const m of rawXml.matchAll(/ ([\w:]+)="([^"]*)"/g)) attrs.set(m[1], m[2])

  const rawPrimary = attrs.get('w:eastAsia') ?? attrs.get('w:ascii') ?? attrs.get('w:hAnsi')
  const hadEastAsia = attrs.has('w:eastAsia') || attrs.has('w:eastAsiaTheme')
  const set = (slot: string, theme: string, value: string) => {
    attrs.set(slot, escapeXmlAttr(value))
    attrs.delete(theme)
  }

  if (run.fontAscii && run.fontAscii !== run.themeRFonts?.fontAscii) {
    set('w:ascii', 'w:asciiTheme', run.fontAscii)
    set('w:hAnsi', 'w:hAnsiTheme', run.fontAscii)
  }
  if (
    run.font &&
    run.font !== run.themeRFonts?.font &&
    (hadEastAsia || run.font !== rawPrimary || run.eastAsiaFont !== undefined)
  ) {
    set('w:eastAsia', 'w:eastAsiaTheme', run.font)
  }
  if (run.fontCs) set('w:cs', 'w:cstheme', run.fontCs)
  return `<w:rFonts${[...attrs].map(([k, v]) => ` ${k}="${v}"`).join('')}/>`
}

function revisionRPrChangeXml(run: Run): string | null {
  const change = run.rPrChange
  if (!change) return null
  const attrs =
    ` w:id="${escapeXmlAttr(change.id ?? '0')}"` +
    ` w:author="${escapeXmlAttr(change.author)}"` +
    (change.date ? ` w:date="${escapeXmlAttr(change.date)}"` : '') +
    (change.dateUtc ? ` w16du:dateUtc="${escapeXmlAttr(change.dateUtc)}"` : '')
  if (change.oldRPr !== undefined) {
    const rPr = change.oldRPr ? `<w:rPr>${change.oldRPr}</w:rPr>` : '<w:rPr/>'
    return `<w:rPrChange${attrs}>${rPr}</w:rPrChange>`
  }
  const old = change.old ?? {}
  const props: string[] = []
  if (old.styleId) props.push(`<w:rStyle w:val="${escapeXmlAttr(old.styleId)}"/>`)
  if (old.font || old.fontAscii) props.push(freshRFontsXml(old.font, old.fontAscii))

  if (old.bold) props.push('<w:b/>')
  if (old.italic) props.push('<w:i/>')
  if (old.strike) props.push('<w:strike/>')
  if (old.color) props.push(`<w:color w:val="${escapeXmlAttr(old.color)}"/>`)
  if (old.charSpacingTwips) props.push(`<w:spacing w:val="${old.charSpacingTwips}"/>`)
  if (old.charScalePct) props.push(`<w:w w:val="${old.charScalePct}"/>`)
  if (old.sizeHalfPoints) {
    props.push(`<w:sz w:val="${old.sizeHalfPoints}"/>`)
    props.push(`<w:szCs w:val="${old.sizeHalfPoints}"/>`)
  }
  if (old.highlight) props.push(`<w:highlight w:val="${escapeXmlAttr(old.highlight)}"/>`)
  if (old.underline) props.push('<w:u w:val="single"/>')
  if (old.vertAlign) props.push(`<w:vertAlign w:val="${old.vertAlign}"/>`)
  return `<w:rPrChange${attrs}><w:rPr>${props.join('')}</w:rPr></w:rPrChange>`
}

function modelRPrChildren(run: Run, insideLink: boolean): PPrChild[] {
  const out: PPrChild[] = []

  const styleId = run.styleId ?? (insideLink && !run.link?.plain ? 'Hyperlink' : undefined)
  if (styleId) out.push({ name: 'w:rStyle', xml: `<w:rStyle w:val="${escapeXmlAttr(styleId)}"/>` })
  if (run.font || run.fontAscii || run.fontCs) {
    out.push({
      name: 'w:rFonts',
      xml: freshRFontsXml(run.font, run.fontAscii, run.fontCs, run.eastAsiaFont),
    })
  }

  if (run.bold) {
    out.push({ name: 'w:b', xml: '<w:b/>' }, { name: 'w:bCs', xml: '<w:bCs/>' })
  }
  if (run.italic) {
    out.push({ name: 'w:i', xml: '<w:i/>' }, { name: 'w:iCs', xml: '<w:iCs/>' })
  }
  if (run.strike) out.push({ name: 'w:strike', xml: '<w:strike/>' })
  if (run.caps === 'all') out.push({ name: 'w:caps', xml: '<w:caps/>' })
  else if (run.caps === 'small') out.push({ name: 'w:smallCaps', xml: '<w:smallCaps/>' })
  else if (run.caps === 'none') {
    out.push(
      { name: 'w:caps', xml: onOffXml('w:caps', false) },
      { name: 'w:smallCaps', xml: onOffXml('w:smallCaps', false) },
    )
  }
  if (run.dstrike !== undefined)
    out.push({ name: 'w:dstrike', xml: onOffXml('w:dstrike', run.dstrike) })
  if (run.vanishOwn !== undefined)
    out.push({ name: 'w:vanish', xml: onOffXml('w:vanish', run.vanishOwn) })
  if (run.color)
    out.push({ name: 'w:color', xml: `<w:color w:val="${escapeXmlAttr(run.color)}"/>` })
  if (run.charSpacingTwips !== undefined)
    out.push({ name: 'w:spacing', xml: `<w:spacing w:val="${run.charSpacingTwips}"/>` })
  if (run.charScalePct) out.push({ name: 'w:w', xml: `<w:w w:val="${run.charScalePct}"/>` })
  if (run.kernHalfPoints !== undefined)
    out.push({ name: 'w:kern', xml: `<w:kern w:val="${run.kernHalfPoints}"/>` })
  if (run.positionHalfPoints)
    out.push({ name: 'w:position', xml: `<w:position w:val="${run.positionHalfPoints}"/>` })
  if (run.sizeHalfPoints) {
    out.push({ name: 'w:sz', xml: `<w:sz w:val="${run.sizeHalfPoints}"/>` })
    out.push({ name: 'w:szCs', xml: `<w:szCs w:val="${run.sizeHalfPoints}"/>` })
  }
  if (run.highlight)
    out.push({ name: 'w:highlight', xml: `<w:highlight w:val="${escapeXmlAttr(run.highlight)}"/>` })
  if (run.underline) out.push({ name: 'w:u', xml: '<w:u w:val="single"/>' })
  if (run.shading) {
    out.push({
      name: 'w:shd',
      xml: `<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(run.shading)}"/>`,
    })
  }
  if (run.vertAlign)
    out.push({ name: 'w:vertAlign', xml: `<w:vertAlign w:val="${run.vertAlign}"/>` })
  if (run.rtl) out.push({ name: 'w:rtl', xml: '<w:rtl/>' })
  const rPrChange = revisionRPrChangeXml(run)
  if (rPrChange) out.push({ name: 'w:rPrChange', xml: rPrChange })
  return out
}

export function mergeRPrModel(rawRPr: string, run: Run, insideLink: boolean): string {
  const open = /^<w:rPr(?: [^>]*)?>/.exec(rawRPr)?.[0]
  const fresh = modelRPrChildren(run, insideLink)
  if (!open) {

    return fresh.length > 0 ? `<w:rPr>${fresh.map((c) => c.xml).join('')}</w:rPr>` : ''
  }
  const inner = rawRPr.slice(open.length, rawRPr.length - '</w:rPr>'.length)
  const rawChildren = splitXmlChildren(inner)
  const rawOf = (tag: string) => rawChildren.find((c) => c.name === tag)?.xml

  const cs = !!run.cs || rawBool(rawOf('w:rtl'))

  const rebuiltTags = new Set<string>()
  const freshByGroup = new Map<string, PPrChild[]>()
  for (const g of RUN_MANAGED_GROUPS) freshByGroup.set(g.key, [])
  for (const f of fresh) {
    const g = RUN_MANAGED_GROUPS.find((grp) => grp.tags.includes(f.name))!
    freshByGroup.get(g.key)!.push(f)
  }
  const groupEqual = (key: string): boolean => {
    switch (key) {
      case 'rStyle': {
        const raw = rawAttr(rawOf('w:rStyle'), 'w:val')
        if (run.styleId) return raw === run.styleId

        return raw === undefined
          ? !insideLink || !!run.link?.rId || !!run.link?.plain
          : raw === 'Hyperlink'
      }
      case 'rFonts': {

        const attrs = rawOf('w:rFonts')
        const ascii = rawAttr(attrs, 'w:ascii') ?? rawAttr(attrs, 'w:hAnsi')

        return (
          ((rawAttr(attrs, 'w:eastAsia') ?? ascii) === run.font ||
            (run.font !== undefined && run.font === run.themeRFonts?.font)) &&
          (ascii === run.fontAscii ||
            (run.fontAscii !== undefined && run.fontAscii === run.themeRFonts?.fontAscii)) &&
          (run.eastAsiaFont === undefined ||
            rawAttr(attrs, 'w:eastAsia') === run.eastAsiaFont ||
            run.eastAsiaFont === run.themeRFonts?.font) &&
          (run.fontCs === undefined || rawAttr(attrs, 'w:cs') === run.fontCs)
        )
      }
      case 'bold':
        return rawBool(rawOf(cs ? 'w:bCs' : 'w:b')) === !!run.bold
      case 'italic':
        return rawBool(rawOf(cs ? 'w:iCs' : 'w:i')) === !!run.italic
      case 'strike':
        return rawBool(rawOf('w:strike')) === !!run.strike
      case 'caps':
        return rawCaps(rawOf('w:caps'), rawOf('w:smallCaps')) === run.caps
      case 'dstrike':
        return rawBool(rawOf('w:dstrike')) === !!run.dstrike

      case 'vanish':
        return run.vanishOwn === undefined || rawOnOff(rawOf('w:vanish')) === run.vanishOwn
      case 'spacing':
        return rawInt(rawOf('w:spacing')) === run.charSpacingTwips
      case 'scale': {
        const raw = rawInt(rawOf('w:w'))
        return (raw && raw !== 100 ? raw : undefined) === run.charScalePct
      }
      case 'kern': {
        const raw = rawAttr(rawOf('w:kern'), 'w:val')
        return (raw === undefined ? undefined : parseInt(raw, 10) || 0) === run.kernHalfPoints
      }
      case 'position':
        return (rawInt(rawOf('w:position')) || undefined) === run.positionHalfPoints
      case 'color': {
        const raw = rawAttr(rawOf('w:color'), 'w:val')

        return raw === run.color || (run.themeColor !== undefined && run.color === run.themeColor)
      }
      case 'size': {
        const raw = rawAttr(rawOf(cs ? 'w:szCs' : 'w:sz'), 'w:val')
        return (raw ? parseInt(raw, 10) || undefined : undefined) === run.sizeHalfPoints
      }
      case 'highlight': {
        const raw = rawAttr(rawOf('w:highlight'), 'w:val')
        return (raw === 'none' ? undefined : raw) === run.highlight
      }
      case 'shading': {
        const raw = rawAttr(rawOf('w:shd'), 'w:fill')
        return (raw && raw !== 'auto' ? raw : undefined) === run.shading
      }
      case 'underline': {

        const val = rawAttr(rawOf('w:u'), 'w:val')
        return (val !== undefined && val !== 'none') === !!run.underline
      }
      case 'vertAlign': {
        const raw = rawAttr(rawOf('w:vertAlign'), 'w:val')
        const modeled = raw === 'superscript' || raw === 'subscript' ? raw : undefined
        return modeled === run.vertAlign
      }
      case 'rtl':
        return rawBool(rawOf('w:rtl')) === !!run.rtl
      case 'rPrChange':
        return !!rawOf('w:rPrChange') === !!run.rPrChange
      default:
        return true
    }
  }
  const freshOut: PPrChild[] = []
  for (const g of RUN_MANAGED_GROUPS) {
    if (groupEqual(g.key)) continue
    for (const t of g.tags) rebuiltTags.add(t)
    const rawRFonts = g.key === 'rFonts' ? rawOf('w:rFonts') : undefined
    if (rawRFonts && (run.font || run.fontAscii)) {

      freshOut.push({ name: 'w:rFonts', xml: mergeRFontsXml(rawRFonts, run) })
    } else {
      freshOut.push(...freshByGroup.get(g.key)!)
    }
  }

  const kept = rawChildren.filter((c) => !rebuiltTags.has(c.name))
  const rank = (n: string) => RPR_CHILD_ORDER.indexOf(n)
  const parts: string[] = []
  let fi = 0
  let prevRank = -1
  for (const child of kept) {
    const own = rank(child.name)
    const effective = own === -1 ? prevRank : Math.max(own, prevRank)
    while (fi < freshOut.length && rank(freshOut[fi].name) < effective)
      parts.push(freshOut[fi++].xml)
    parts.push(child.xml)
    prevRank = effective
  }
  while (fi < freshOut.length) parts.push(freshOut[fi++].xml)
  if (parts.length === 0) return ''
  return `${open}${parts.join('')}</w:rPr>`
}

/**
 * Build a minimal <w:p> fragment that contains a floating WPS text-box anchored
 * at the cursor position with the given dimensions.
 *
 * @param widthEmu  horizontal size in EMU  (default ~5 cm = 1800000)
 * @param heightEmu vertical size in EMU    (default ~3 cm = 1080000)
 * @param id        wp:docPr id / name suffix (caller must keep unique)
 * @param fillHex   6-char solid fill hex colour (default "FFFFFF" = white)
 * @param borderHex 6-char border hex colour     (default "000000" = black)
 */
export function buildTextboxParagraphXml(opts?: {
  widthEmu?: number
  heightEmu?: number
  id?: number
  fillHex?: string
  borderHex?: string
}): string {
  const widthEmu = opts?.widthEmu ?? 1800000
  const heightEmu = opts?.heightEmu ?? 1080000
  const id = opts?.id ?? 1
  const fillHex = opts?.fillHex ?? 'FFFFFF'
  const borderHex = opts?.borderHex ?? '000000'

  const spPr =
    `<wps:spPr>` +
    `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${widthEmu}" cy="${heightEmu}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>` +
    `<a:ln><a:solidFill><a:srgbClr val="${borderHex}"/></a:solidFill></a:ln>` +
    `</wps:spPr>`

  const wsp =
    `<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
    `<wps:cNvSpPr txBox="1"/>` +
    spPr +
    `<wps:txbx><w:txbxContent><w:p><w:r><w:t xml:space="preserve"> </w:t></w:r></w:p></w:txbxContent></wps:txbx>` +
    `<wps:bodyPr/>` +
    `</wps:wsp>`

  const graphicData =
    `<a:graphicData xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
    `uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">${wsp}</a:graphicData>`

  const graphic = `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${graphicData}</a:graphic>`

  const anchor =
    `<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
    `distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ` +
    `relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
    `<wp:simplePos x="0" y="0"/>` +
    `<wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH>` +
    `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${widthEmu}" cy="${heightEmu}"/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:wrapSquare wrapText="bothSides"/>` +
    `<wp:docPr id="${id}" name="TextBox ${id}"/>` +
    graphic +
    `</wp:anchor>`

  const mcNs =
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
  const mcChoice =
    `<mc:Choice Requires="wps">` + `<w:drawing>${anchor}</w:drawing>` + `</mc:Choice>`

  const vmlRect =
    `<v:rect xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;width:${widthEmu / EMU_PER_PT}pt;height:${heightEmu / EMU_PER_PT}pt" filled="t" stroked="t">` +
    `<v:textbox><w:txbxContent><w:p><w:r><w:t xml:space="preserve"> </w:t></w:r></w:p></w:txbxContent></v:textbox>` +
    `</v:rect>`

  const mcFallback = `<mc:Fallback>` + `<w:pict>${vmlRect}</w:pict>` + `</mc:Fallback>`

  const alternateContent =
    `<mc:AlternateContent ${mcNs}>` + mcChoice + mcFallback + `</mc:AlternateContent>`

  return `<w:p><w:r>${alternateContent}</w:r></w:p>`
}

export interface TextboxContentParagraph {
  runs: Run[]
  format?: ParaFormat
}

export interface AnchoredTextboxOptions {

  anchor: 'paragraph' | 'page'

  xEmu: number
  yEmu: number
  widthEmu: number
  heightEmu: number
  paragraphs: TextboxContentParagraph[]

  id?: number

  fillHex?: string

  borderHex?: string

  insetsEmu?: { l: number; t: number; r: number; b: number }

  cornerRadiusEmu?: number

  zOrder?: number
  behindDoc?: boolean

  wrap?: 'topAndBottom' | 'none'

  holderLineTwips?: number

  holderSpacingBeforeTwips?: number

  holderPageBreakBefore?: boolean
}

export function buildAnchoredTextboxParagraphXml(opts: AnchoredTextboxOptions): string {
  const id = opts.id ?? 1
  const { xEmu, yEmu, widthEmu, heightEmu } = opts

  const contentParaXml = (p: TextboxContentParagraph): string => {
    const children = formatPPrChildren(p.format)
    children.sort((a, b) => PPR_CHILD_ORDER.indexOf(a.name) - PPR_CHILD_ORDER.indexOf(b.name))
    const pPr = children.length > 0 ? `<w:pPr>${children.map((c) => c.xml).join('')}</w:pPr>` : ''
    return `<w:p>${pPr}${inlineRunsXml(p.runs)}</w:p>`
  }
  const txbxContent = `<w:txbxContent>${opts.paragraphs.map(contentParaXml).join('')}</w:txbxContent>`

  const geom = opts.cornerRadiusEmu
    ? `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${Math.min(
        50000,
        Math.max(
          0,
          Math.round((opts.cornerRadiusEmu / Math.max(1, Math.min(widthEmu, heightEmu))) * 100000),
        ),
      )}"/></a:avLst></a:prstGeom>`
    : `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`
  const fill = opts.fillHex
    ? `<a:solidFill><a:srgbClr val="${escapeXmlAttr(opts.fillHex)}"/></a:solidFill>`
    : `<a:noFill/>`
  const line = opts.borderHex
    ? `<a:ln><a:solidFill><a:srgbClr val="${escapeXmlAttr(opts.borderHex)}"/></a:solidFill></a:ln>`
    : `<a:ln><a:noFill/></a:ln>`
  const spPr =
    `<wps:spPr>` +
    `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${widthEmu}" cy="${heightEmu}"/></a:xfrm>` +
    geom +
    fill +
    line +
    `</wps:spPr>`

  const ins = opts.insetsEmu ?? { l: 91440, t: 45720, r: 91440, b: 45720 }

  const bodyPr =
    `<wps:bodyPr wrap="square" lIns="${Math.round(ins.l)}" tIns="${Math.round(ins.t)}" ` +
    `rIns="${Math.round(ins.r)}" bIns="${Math.round(ins.b)}" anchor="t"><a:noAutofit/></wps:bodyPr>`

  const wsp =
    `<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
    `<wps:cNvSpPr txBox="1"/>` +
    spPr +
    `<wps:txbx>${txbxContent}</wps:txbx>` +
    bodyPr +
    `</wps:wsp>`

  const graphic =
    `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
    `<a:graphicData xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
    `uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">${wsp}</a:graphicData>` +
    `</a:graphic>`

  const relFrom = opts.anchor === 'page' ? 'page' : undefined
  const posH =
    `<wp:positionH relativeFrom="${relFrom ?? 'column'}">` +
    `<wp:posOffset>${Math.round(xEmu)}</wp:posOffset></wp:positionH>`
  const posV =
    `<wp:positionV relativeFrom="${relFrom ?? 'paragraph'}">` +
    `<wp:posOffset>${Math.round(yEmu)}</wp:posOffset></wp:positionV>`
  const wrapMode = opts.wrap ?? (opts.anchor === 'page' ? 'none' : 'topAndBottom')
  const wrapEl = wrapMode === 'topAndBottom' ? '<wp:wrapTopAndBottom/>' : '<wp:wrapNone/>'

  const anchor =
    `<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
    `distT="0" distB="0" distL="0" distR="0" simplePos="0" ` +
    `relativeHeight="${251658240 + (opts.zOrder ?? 0)}" behindDoc="${opts.behindDoc ? 1 : 0}" ` +
    `locked="0" layoutInCell="1" allowOverlap="1">` +
    `<wp:simplePos x="0" y="0"/>` +
    posH +
    posV +
    `<wp:extent cx="${widthEmu}" cy="${heightEmu}"/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    wrapEl +
    `<wp:docPr id="${id}" name="Region ${id}"/>` +
    graphic +
    `</wp:anchor>`

  const mcNs =
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
  const vmlTag = opts.cornerRadiusEmu ? 'v:roundrect' : 'v:rect'
  const vmlFill = opts.fillHex
    ? ` fillcolor="#${escapeXmlAttr(opts.fillHex)}" filled="t"`
    : ' filled="f"'
  const vmlRect =
    `<${vmlTag} xmlns:v="urn:schemas-microsoft-com:vml" ` +
    `style="position:absolute;margin-left:${xEmu / EMU_PER_PT}pt;margin-top:${yEmu / EMU_PER_PT}pt;` +
    `width:${widthEmu / EMU_PER_PT}pt;height:${heightEmu / EMU_PER_PT}pt"${vmlFill} stroked="f">` +
    `<v:textbox>${txbxContent}</v:textbox>` +
    `</${vmlTag}>`

  const alternateContent =
    `<mc:AlternateContent ${mcNs}>` +
    `<mc:Choice Requires="wps"><w:drawing>${anchor}</w:drawing></mc:Choice>` +
    `<mc:Fallback><w:pict>${vmlRect}</w:pict></mc:Fallback>` +
    `</mc:AlternateContent>`

  const holderSpacing =
    opts.holderLineTwips !== undefined || opts.holderSpacingBeforeTwips !== undefined
      ? `<w:spacing` +
        (opts.holderSpacingBeforeTwips
          ? ` w:before="${Math.round(opts.holderSpacingBeforeTwips)}"`
          : '') +
        ` w:after="0"` +
        (opts.holderLineTwips !== undefined
          ? ` w:line="${Math.round(opts.holderLineTwips)}" w:lineRule="exact"`
          : '') +
        `/>`
      : ''
  const holderBreak = opts.holderPageBreakBefore ? '<w:pageBreakBefore/>' : ''
  const holderPPr =
    holderSpacing || holderBreak ? `<w:pPr>${holderBreak}${holderSpacing}</w:pPr>` : ''
  return `<w:p>${holderPPr}<w:r>${alternateContent}</w:r></w:p>`
}

export function buildShapeParagraphXml(opts: {
  prst: string
  widthEmu?: number
  heightEmu?: number
  id?: number
  fillHex?: string
  borderHex?: string
  withTextbox?: boolean
}): string {
  const widthEmu = opts.widthEmu ?? 1800000
  const heightEmu = opts.heightEmu ?? 1080000
  const id = opts.id ?? 1
  const fillHex = opts.fillHex ?? '4472C4'
  const borderHex = opts.borderHex ?? '2F5496'

  const spPr =
    `<wps:spPr>` +
    `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${widthEmu}" cy="${heightEmu}"/></a:xfrm>` +
    `<a:prstGeom prst="${opts.prst}"><a:avLst/></a:prstGeom>` +
    `<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>` +
    `<a:ln><a:solidFill><a:srgbClr val="${borderHex}"/></a:solidFill></a:ln>` +
    `</wps:spPr>`

  const seededPara = `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve"> </w:t></w:r></w:p>`
  const txbxPart = opts.withTextbox
    ? `<wps:txbx><w:txbxContent>${seededPara}</w:txbxContent></wps:txbx>`
    : ''

  const style =
    `<wps:style>` +
    `<a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef>` +
    `<a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>` +
    `<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>` +
    `<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>` +
    `</wps:style>`

  const wsp =
    `<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
    `<wps:cNvPr id="${id}" name="${opts.prst} ${id}"/>` +
    `<wps:cNvSpPr/>` +
    spPr +
    style +
    txbxPart +
    `<wps:bodyPr anchor="ctr"/>` +
    `</wps:wsp>`

  const graphicData =
    `<a:graphicData xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
    `uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">${wsp}</a:graphicData>`

  const graphic = `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${graphicData}</a:graphic>`

  const anchor =
    `<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
    `distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ` +
    `relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
    `<wp:simplePos x="0" y="0"/>` +
    `<wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH>` +
    `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${widthEmu}" cy="${heightEmu}"/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:wrapSquare wrapText="bothSides"/>` +
    `<wp:docPr id="${id}" name="${opts.prst} ${id}"/>` +
    graphic +
    `</wp:anchor>`

  const mcNs2 =
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
  const mcChoice =
    `<mc:Choice Requires="wps">` + `<w:drawing>${anchor}</w:drawing>` + `</mc:Choice>`

  const vmlRect =
    `<v:rect xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;width:${widthEmu / EMU_PER_PT}pt;height:${heightEmu / EMU_PER_PT}pt" filled="t" stroked="t">` +

    (opts.withTextbox
      ? `<v:textbox style="v-text-anchor:middle"><w:txbxContent>${seededPara}</w:txbxContent></v:textbox>`
      : '') +
    `</v:rect>`

  const mcFallback = `<mc:Fallback>` + `<w:pict>${vmlRect}</w:pict>` + `</mc:Fallback>`

  const alternateContent =
    `<mc:AlternateContent ${mcNs2}>` + mcChoice + mcFallback + `</mc:AlternateContent>`

  return `<w:p><w:r>${alternateContent}</w:r></w:p>`
}

export function buildWordArtParagraphXml(opts: {
  text?: string

  colorHex?: string
  italic?: boolean
  widthEmu?: number
  heightEmu?: number
  id?: number
}): string {
  const widthEmu = opts.widthEmu ?? 2700000
  const heightEmu = opts.heightEmu ?? 720000
  const id = opts.id ?? 1
  const colorHex = opts.colorHex ?? '4472C4'
  const text = opts.text ?? 'WordArt'

  const rPr =
    `<w:rPr>` +
    `<w:b/>` +
    (opts.italic ? `<w:i/>` : '') +
    `<w:color w:val="${colorHex}"/>` +
    `<w:sz w:val="72"/>` +
    `<w:szCs w:val="72"/>` +
    `</w:rPr>`

  const textRun = `<w:r>${rPr}<w:t xml:space="preserve">${escapeXmlText(text)}</w:t></w:r>`
  const txbxContent = `<w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr>${textRun}</w:p></w:txbxContent>`

  const spPr =
    `<wps:spPr>` +
    `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${widthEmu}" cy="${heightEmu}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `<a:noFill/>` +
    `<a:ln><a:noFill/></a:ln>` +
    `</wps:spPr>`

  const wsp =
    `<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +

    `<wps:cNvSpPr txBox="1"/>` +
    spPr +
    `<wps:txbx>${txbxContent}</wps:txbx>` +
    `<wps:bodyPr/>` +
    `</wps:wsp>`

  const graphicData =
    `<a:graphicData xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
    `uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">${wsp}</a:graphicData>`

  const graphic = `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${graphicData}</a:graphic>`

  const anchor =
    `<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
    `distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ` +
    `relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
    `<wp:simplePos x="0" y="0"/>` +
    `<wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH>` +
    `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${widthEmu}" cy="${heightEmu}"/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:wrapSquare wrapText="bothSides"/>` +
    `<wp:docPr id="${id}" name="WordArt ${id}"/>` +
    graphic +
    `</wp:anchor>`

  const mcNs =
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
  const mcChoice =
    `<mc:Choice Requires="wps">` + `<w:drawing>${anchor}</w:drawing>` + `</mc:Choice>`

  const vmlRect =
    `<v:rect xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;width:${widthEmu / EMU_PER_PT}pt;height:${heightEmu / EMU_PER_PT}pt" filled="f" stroked="f">` +
    `<v:textbox><w:txbxContent><w:p><w:r>${rPr}<w:t xml:space="preserve">${escapeXmlText(text)}</w:t></w:r></w:p></w:txbxContent></v:textbox>` +
    `</v:rect>`

  const mcFallback = `<mc:Fallback><w:pict>${vmlRect}</w:pict></mc:Fallback>`

  const alternateContent =
    `<mc:AlternateContent ${mcNs}>` + mcChoice + mcFallback + `</mc:AlternateContent>`

  return `<w:p><w:r>${alternateContent}</w:r></w:p>`
}

function runRPrXml(run: Run, insideLink: boolean): string {

  if (run.rawRPr !== undefined) return mergeRPrModel(run.rawRPr, run, insideLink)
  const props = modelRPrChildren(run, insideLink).map((c) => c.xml)
  return props.length > 0 ? `<w:rPr>${props.join('')}</w:rPr>` : ''
}

function generateRunXml(run: Run, insideLink: boolean): string {
  const rPr = runRPrXml(run, insideLink)

  const textTag = run.del ? 'w:delText' : 'w:t'
  const segments: string[] = []
  let buffer = ''
  const flush = () => {
    if (buffer !== '') {
      segments.push(`<${textTag} xml:space="preserve">${escapeXmlText(buffer)}</${textTag}>`)
      buffer = ''
    }
  }
  for (const ch of run.text) {
    if (ch === '\t') {
      flush()
      segments.push('<w:tab/>')
    } else if (ch === '\n') {
      flush()
      segments.push('<w:br/>')
    } else if (ch === '\f') {
      flush()
      segments.push('<w:br w:type="page"/>')
    } else if (ch === '\v') {
      flush()
      segments.push('<w:br w:type="column"/>')
    } else if (ch === '\u001e') {
      flush()
      segments.push('<w:br w:type="textWrapping" w:clear="all"/>')
    } else if (ch === '\u2011') {
      flush()
      segments.push('<w:noBreakHyphen/>')
    } else if (ch === '\u00ad') {
      flush()
      segments.push('<w:softHyphen/>')
    } else {
      buffer += ch
    }
  }
  flush()
  return `<w:r>${rPr}${segments.join('')}</w:r>`
}
