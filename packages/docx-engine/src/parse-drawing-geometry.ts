import { attrsOf, childrenOf, findChild, nameOf, type XNode } from './xml-utils'
import { EMU_PER_PX } from './parse-xml-text'
import { DEFAULT_THEME_COLORS } from './theme'
import type { SectionSettings, TextGlow, TextOutline, TextboxDisplay, ThemeColors } from './types'

export const LINE_PRSTS_RE =
  /<a:prstGeom[^>]*prst="(?:line|straightConnector1|bentConnector[234]|curvedConnector[234])"/

export const LINE_PRSTS = new Set([
  'line',
  'straightConnector1',
  'bentConnector2',
  'bentConnector3',
  'bentConnector4',
  'curvedConnector2',
  'curvedConnector3',
  'curvedConnector4',
])

export function lineBoxOf(shape: XNode, theme?: ThemeColors | null): TextboxDisplay | null {
  const spPr = findChild(shape, 'wps:spPr')
  if (!spPr) return null
  const prst = attrsOf(findChild(spPr, 'a:prstGeom') ?? {})['prst']
  if (!prst || !LINE_PRSTS.has(prst)) return null
  const box: TextboxDisplay = { paras: [], readOnly: true }
  const ln = findChild(spPr, 'a:ln')
  const border =
    (ln
      ? attrsOf(findChild(findChild(ln, 'a:solidFill') ?? {}, 'a:srgbClr') ?? {})['val']
      : undefined) ??

    colorNodeHex(findChild(findChild(shape, 'wps:style') ?? {}, 'a:lnRef'), theme)
  box.borderColor = border ?? '000000'
  const arrowEnd = (name: string): boolean => {
    const type = attrsOf(findChild(ln ?? {}, name) ?? {})['type']
    return !!type && type !== 'none'
  }
  const head = arrowEnd('a:headEnd')
  const tail = arrowEnd('a:tailEnd')
  box.prst = prst.startsWith('bentConnector')
    ? 'lineBent'
    : prst.startsWith('curvedConnector')
      ? 'lineCurved'
      : head && tail
        ? 'lineArrowDouble'
        : head || tail
          ? 'lineArrow'
          : 'line'
  const xfrm = findChild(spPr, 'a:xfrm')
  const xfrmAttrs = attrsOf(xfrm ?? {})
  const ext = findChild(xfrm ?? {}, 'a:ext')
  const cx = ext ? parseInt(attrsOf(ext)['cx'] ?? '', 10) : NaN
  const cy = ext ? parseInt(attrsOf(ext)['cy'] ?? '', 10) : NaN
  if (Number.isFinite(cx) && cx > 0) box.widthPx = Math.round(cx / EMU_PER_PX)
  const straight = box.prst === 'line' || box.prst === 'lineArrow' || box.prst === 'lineArrowDouble'

  if (straight) {
    if (xfrmAttrs['flipH'] === '1' || xfrmAttrs['flipH'] === 'true') box.flipH = true
    if (xfrmAttrs['flipV'] === '1' || xfrmAttrs['flipV'] === 'true') box.flipV = true
  }

  const rot = parseInt(xfrmAttrs['rot'] ?? '', 10)
  if (Number.isFinite(rot) && rot !== 0) box.rotDeg = Math.round(rot / 60000)
  const lnW = parseInt(ln ? (attrsOf(ln)['w'] ?? '') : '', 10)
  if (Number.isFinite(lnW) && lnW > 0)
    box.borderWidthPx = Math.round((lnW / EMU_PER_PX) * 100) / 100
  if (Number.isFinite(cy) && cy > 0) {
    box.heightPx = Math.round(cy / EMU_PER_PX)
    box.minHeightPx = box.heightPx

    if (straight && (box.heightPx > 12 || box.flipH || box.flipV)) box.lineDiag = true
  } else {

    box.heightPx = 12
  }

  if (head && !tail && box.prst === 'lineArrow') {
    const fh = !box.flipH
    const fv = !box.flipV
    delete box.flipH
    delete box.flipV
    if (fh) box.flipH = true
    if (fv) box.flipV = true
  }
  box.insetTopPx = 0
  box.insetRightPx = 0
  box.insetBottomPx = 0
  box.insetLeftPx = 0
  return box
}

const SCHEME_CLR_SLOTS: Record<string, keyof ThemeColors> = {
  tx1: 'dk1',
  bg1: 'lt1',
  tx2: 'dk2',
  bg2: 'lt2',
  dk1: 'dk1',
  lt1: 'lt1',
  dk2: 'dk2',
  lt2: 'lt2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hlink: 'hlink',
  folHlink: 'folHlink',
}

const PRST_CLR_HEX: Record<string, string> = {
  black: '000000',
  white: 'FFFFFF',
  red: 'FF0000',
  green: '008000',
  blue: '0000FF',
  yellow: 'FFFF00',
  cyan: '00FFFF',
  magenta: 'FF00FF',
  gray: '808080',
}

function gradStopRgb(gs: XNode, theme?: ThemeColors | null): number[] | null {
  const srgb = attrsOf(findChild(gs, 'a:srgbClr') ?? {})['val']
  let base: string | undefined = srgb
  if (!base) {
    const sys = findChild(gs, 'a:sysClr')
    if (sys) {

      const a = attrsOf(sys)
      base = a['lastClr'] ?? (a['val'] === 'windowText' ? '000000' : 'FFFFFF')
    }
  }
  if (!base) {
    const prst = findChild(gs, 'a:prstClr')
    if (prst) base = PRST_CLR_HEX[attrsOf(prst)['val'] ?? '']
  }
  const scheme = base ? undefined : findChild(gs, 'a:schemeClr')
  if (!base && scheme) {
    const slot = SCHEME_CLR_SLOTS[attrsOf(scheme)['val'] ?? '']
    if (!slot) return null
    base = (theme?.[slot] as string | undefined) ?? DEFAULT_THEME_COLORS[slot]
  }
  const baseTrimmed = (base ?? '').trim()
  if (!baseTrimmed || !/^[0-9A-Fa-f]{6}$/.test(baseTrimmed)) return null
  let rgb = [0, 2, 4].map((i) => parseInt(baseTrimmed.slice(i, i + 2), 16))
  if (scheme) {
    const pct = (name: string): number | null => {
      const v = parseInt(attrsOf(findChild(scheme, name) ?? {})['val'] ?? '', 10)
      return Number.isFinite(v) ? Math.min(100000, Math.max(0, v)) / 100000 : null
    }
    const lumMod = pct('a:lumMod')
    if (lumMod !== null) rgb = rgb.map((c) => c * lumMod)
    const lumOff = pct('a:lumOff')
    if (lumOff !== null) rgb = rgb.map((c) => c + 255 * lumOff)
    const shade = pct('a:shade')
    if (shade !== null) rgb = rgb.map((c) => c * shade)
    const tint = pct('a:tint')
    if (tint !== null) rgb = rgb.map((c) => c * tint + 255 * (1 - tint))
  }
  return rgb
}

export function colorNodeHex(
  node: XNode | undefined,
  theme?: ThemeColors | null,
): string | undefined {
  if (!node) return undefined
  const rgb = gradStopRgb(node, theme)
  if (!rgb) return undefined
  return rgb
    .map((c) =>
      Math.round(Math.min(255, Math.max(0, c)))
        .toString(16)
        .padStart(2, '0')
        .toUpperCase(),
    )
    .join('')
}

const COLOR_NODE_NAMES = ['a:srgbClr', 'a:schemeClr', 'a:sysClr', 'a:prstClr']

export function solidFillAlpha(solidFill: XNode | undefined): number | undefined {
  if (!solidFill) return undefined
  for (const name of COLOR_NODE_NAMES) {
    const color = findChild(solidFill, name)
    if (!color) continue
    const raw = parseInt(attrsOf(findChild(color, 'a:alpha') ?? {})['val'] ?? '', 10)
    return Number.isFinite(raw) && raw >= 0 && raw < 100000 ? raw / 100000 : undefined
  }
  return undefined
}

export interface DrawingAnchorMeta {
  offsetXEmu?: number
  offsetYEmu?: number

  noWrap?: boolean

  behind?: boolean

  pageXEmu?: number
  pageYEmu?: number

  topBottom?: boolean

  outsideCell?: boolean
  anchored?: boolean

  relH?: string
  relV?: string

  alignH?: string
  alignV?: string

  pctH?: number
  pctV?: number

  extentXEmu?: number
  extentYEmu?: number

  distLEmu?: number
  distREmu?: number
  distTEmu?: number
  distBEmu?: number

  z?: number
}

function drawingOpenAt(xml: string, from: number): number {
  const re = /<w:drawing[\s>]/g
  re.lastIndex = from
  return re.exec(xml)?.index ?? -1
}

export function topLevelDrawings(xml: string): string[] {
  const out: string[] = []
  let i = 0
  for (;;) {
    const start = drawingOpenAt(xml, i)
    if (start === -1) break
    let depth = 0
    let j = start
    for (;;) {
      const open = drawingOpenAt(xml, j + 1)
      const close = xml.indexOf('</w:drawing>', j + 1)
      if (close === -1) return out
      if (open !== -1 && open < close) {
        depth++
        j = open
      } else if (depth > 0) {
        depth--
        j = close
      } else {
        out.push(xml.slice(start, close + '</w:drawing>'.length))
        i = close + '</w:drawing>'.length
        break
      }
    }
  }
  return out
}

export function drawingAnchorMeta(frag: string): DrawingAnchorMeta {
  const anchorTag = /<wp:anchor[^>]*>/.exec(frag)?.[0]
  if (!anchorTag) return {}
  const meta: DrawingAnchorMeta = { anchored: true }
  const posOf = (dir: 'H' | 'V'): number | undefined => {
    const m = new RegExp(`<wp:position${dir}[^>]*>\\s*<wp:posOffset>(-?\\d+)</wp:posOffset>`).exec(
      frag,
    )
    const v = m ? parseInt(m[1], 10) : NaN
    return Number.isFinite(v) ? v : undefined
  }
  meta.offsetXEmu = posOf('H')
  meta.offsetYEmu = posOf('V')
  for (const side of ['L', 'R', 'T', 'B'] as const) {
    const v = parseInt(
      new RegExp(`\\bdist${side}\\s*=\\s*["'](\\d+)["']`).exec(anchorTag)?.[1] ?? '',
      10,
    )
    if (Number.isFinite(v)) meta[`dist${side}Emu`] = v
  }
  for (const dir of ['H', 'V'] as const) {
    const m = new RegExp(`<wp:position${dir}\\b([^>]*)>([\\s\\S]*?)</wp:position${dir}>`).exec(frag)
    if (!m) continue
    const rel = /relativeFrom\s*=\s*["'](\w+)["']/.exec(m[1])?.[1]
    const align = /<wp:align>(\w+)<\/wp:align>/.exec(m[2])?.[1]
    const pct = parseInt(
      new RegExp(`<wp14:pctPos${dir}Offset[^>]*>(-?\\d+)<`).exec(m[2])?.[1] ?? '',
      10,
    )
    if (dir === 'H') {
      meta.relH = rel
      meta.alignH = align
      if (Number.isFinite(pct)) meta.pctH = pct
    } else {
      meta.relV = rel
      meta.alignV = align
      if (Number.isFinite(pct)) meta.pctV = pct
    }
  }
  const extentTag = /<wp:extent[^>]*\/?>/.exec(frag)?.[0] ?? ''
  const extentX = parseInt(/\bcx\s*=\s*["'](\d+)["']/.exec(extentTag)?.[1] ?? '', 10)
  const extentY = parseInt(/\bcy\s*=\s*["'](\d+)["']/.exec(extentTag)?.[1] ?? '', 10)
  if (Number.isFinite(extentX)) meta.extentXEmu = extentX
  if (Number.isFinite(extentY)) meta.extentYEmu = extentY

  const graphicAt = frag.indexOf('<a:graphic')
  const ownXml = graphicAt === -1 ? frag : frag.slice(0, graphicAt)
  const behind = /behindDoc\s*=\s*["'](?:1|true)["']/.test(anchorTag)
  const ownWrapped = /<wp:wrap(?:Square|Tight|Through|TopAndBottom)\b/.test(ownXml)
  if (frag.includes('<wp:wrapNone') || (behind && !ownWrapped)) meta.noWrap = true
  if (behind) meta.behind = true
  const relHeight = Number(/relativeHeight\s*=\s*["'](\d+)["']/.exec(anchorTag)?.[1] ?? NaN)
  if (Number.isFinite(relHeight) && relHeight - 251658240 !== 0) meta.z = relHeight - 251658240
  if (ownXml.includes('<wp:wrapTopAndBottom')) meta.topBottom = true
  if (/layoutInCell\s*=\s*["'](?:0|false)["']/.test(anchorTag)) meta.outsideCell = true
  return meta
}

export const EMU_PER_TWIP = 635

export const MIN_WRAP_SLIVER_EMU = 36 * 9525

export const DEFAULT_WRAP_DIST_EMU = 114300

export interface ResolvedAnchorPos {
  xEmu: number
  yEmu?: number

  outsideColumn: boolean
}

export function resolveAnchorPagePos(
  meta: DrawingAnchorMeta,
  sect: SectionSettings | undefined,
): ResolvedAnchorPos | null {
  if (!sect) return null

  const relH =
    meta.relH === 'column' && sect.columns <= 1 && meta.pctH === undefined ? 'margin' : meta.relH
  if (relH !== 'page' && relH !== 'margin') return null
  if (meta.pctH === undefined && meta.alignH === undefined) return null
  const pageW = sect.pageWidth * EMU_PER_TWIP
  const marL = sect.marginLeft * EMU_PER_TWIP
  const marR = sect.marginRight * EMU_PER_TWIP
  const w = meta.extentXEmu ?? 0
  const refW = relH === 'page' ? pageW : pageW - marL - marR
  const relX =
    meta.pctH !== undefined
      ? Math.round((refW * meta.pctH) / 100000)
      : meta.alignH === 'center'
        ? Math.round((refW - w) / 2)
        : meta.alignH === 'right' || meta.alignH === 'outside'
          ? refW - w
          : 0
  const pageX = relH === 'page' ? relX : marL + relX
  const pos: ResolvedAnchorPos = {
    xEmu: pageX - marL,
    outsideColumn: pageX + w <= marL || pageX >= pageW - marR,
  }
  const yEmu = resolveAnchorPageYEmu(meta, sect)
  if (yEmu !== undefined) pos.yEmu = yEmu
  return pos
}

export function resolveAnchorPageYEmu(
  meta: DrawingAnchorMeta,
  sect: SectionSettings | undefined,
): number | undefined {
  if (!sect) return undefined
  if (meta.relV !== 'page' && meta.relV !== 'margin') return undefined
  if (meta.pctV === undefined && meta.alignV === undefined) return undefined
  const pageH = sect.pageHeight * EMU_PER_TWIP
  const marT = sect.marginTop * EMU_PER_TWIP
  const marB = sect.marginBottom * EMU_PER_TWIP
  const h = meta.extentYEmu ?? 0
  const refH = meta.relV === 'page' ? pageH : pageH - marT - marB
  const relY =
    meta.pctV !== undefined
      ? Math.round((refH * meta.pctV) / 100000)
      : meta.alignV === 'center'
        ? Math.round((refH - h) / 2)
        : meta.alignV === 'bottom' || meta.alignV === 'outside'
          ? refH - h
          : 0
  return (meta.relV === 'page' ? relY : marT + relY) - marT
}

export function gradFillApproxHex(spPr: XNode, theme?: ThemeColors | null): string | undefined {
  const gsLst = findChild(findChild(spPr, 'a:gradFill') ?? {}, 'a:gsLst')
  if (!gsLst) return undefined
  const stops = childrenOf(gsLst)
    .filter((n) => nameOf(n) === 'a:gs')
    .map((gs) => gradStopRgb(gs, theme))
    .filter((rgb): rgb is number[] => rgb !== null)
  if (stops.length === 0) return undefined
  return [0, 1, 2]
    .map((i) => stops.reduce((sum, rgb) => sum + rgb[i], 0) / stops.length)
    .map((c) =>
      Math.round(Math.min(255, Math.max(0, c)))
        .toString(16)
        .padStart(2, '0')
        .toUpperCase(),
    )
    .join('')
}

function rgbHex(rgb: number[]): string {
  return rgb
    .map((c) =>
      Math.round(Math.min(255, Math.max(0, c)))
        .toString(16)
        .padStart(2, '0')
        .toUpperCase(),
    )
    .join('')
}

function w14ColorRgb(node: XNode, theme?: ThemeColors | null): number[] | null {
  const colorNode = findChild(node, 'w14:srgbClr') ?? findChild(node, 'w14:schemeClr')
  if (!colorNode) return null
  const isScheme = nameOf(colorNode) === 'w14:schemeClr'
  let base: string | undefined = attrsOf(colorNode)['w14:val']
  if (isScheme) {
    const slot = SCHEME_CLR_SLOTS[base ?? '']
    if (!slot) return null
    base = (theme?.[slot] as string | undefined) ?? DEFAULT_THEME_COLORS[slot]
  }
  const baseTrimmed = (base ?? '').trim()
  if (!baseTrimmed || !/^[0-9A-Fa-f]{6}$/.test(baseTrimmed)) return null
  let rgb = [0, 2, 4].map((i) => parseInt(baseTrimmed.slice(i, i + 2), 16))
  const pct = (name: string): number | null => {
    const v = parseInt(attrsOf(findChild(colorNode, name) ?? {})['w14:val'] ?? '', 10)
    return Number.isFinite(v) && v >= 0 ? v / 100000 : null
  }
  const lumMod = pct('w14:lumMod')
  if (lumMod !== null) rgb = rgb.map((c) => c * lumMod)
  const lumOff = pct('w14:lumOff')
  if (lumOff !== null) rgb = rgb.map((c) => c + 255 * lumOff)
  const shade = pct('w14:shade')
  if (shade !== null) rgb = rgb.map((c) => c * shade)
  const tint = pct('w14:tint')
  if (tint !== null) rgb = rgb.map((c) => c * tint + 255 * (1 - tint))
  const satMod = pct('w14:satMod')
  if (satMod !== null && satMod !== 1) rgb = saturationModulate(rgb, satMod)
  return rgb
}

function saturationModulate(rgb: number[], mod: number): number[] {
  const [r, g, b] = rgb.map((c) => Math.min(255, Math.max(0, c)) / 255) as [number, number, number]
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  const d = max - min
  if (d === 0) return rgb
  let s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
  const h =
    max === r
      ? ((g - b) / d + (g < b ? 6 : 0)) / 6
      : max === g
        ? ((b - r) / d + 2) / 6
        : ((r - g) / d + 4) / 6
  s = Math.min(1, s * mod)
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s
  const p = 2 * l - q
  const hue = (t: number): number => {
    if (t < 0) t += 1
    if (t > 1) t -= 1
    if (t < 1 / 6) return p + (q - p) * 6 * t
    if (t < 1 / 2) return q
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6
    return p
  }
  return [hue(h + 1 / 3), hue(h), hue(h - 1 / 3)].map((c) => c * 255)
}

export function w14TextFillHex(rPr: XNode, theme?: ThemeColors | null): string | undefined {
  const tf = findChild(rPr, 'w14:textFill')
  if (!tf) return undefined
  const solid = findChild(tf, 'w14:solidFill')
  if (solid) {
    const rgb = w14ColorRgb(solid, theme)
    return rgb ? rgbHex(rgb) : undefined
  }
  const gsLst = findChild(findChild(tf, 'w14:gradFill') ?? {}, 'w14:gsLst')
  if (!gsLst) return undefined
  const stops = childrenOf(gsLst)
    .filter((n) => nameOf(n) === 'w14:gs')
    .map((gs) => w14ColorRgb(gs, theme))
    .filter((rgb): rgb is number[] => rgb !== null)
  if (stops.length === 0) return undefined
  return rgbHex([0, 1, 2].map((i) => stops.reduce((sum, rgb) => sum + rgb[i], 0) / stops.length))
}

export function w14TextOutlineOf(rPr: XNode, theme?: ThemeColors | null): TextOutline | undefined {
  const outline = findChild(rPr, 'w14:textOutline')
  if (!outline) return undefined
  const solid = findChild(outline, 'w14:solidFill')
  if (!solid) return undefined
  const rgb = w14ColorRgb(solid, theme)
  if (!rgb) return undefined
  const widthEmu = parseInt(attrsOf(outline)['w14:w'] ?? '', 10)
  if (!(widthEmu > 0)) return undefined
  const colorNode = findChild(solid, 'w14:srgbClr') ?? findChild(solid, 'w14:schemeClr')
  const alphaRaw = parseInt(
    attrsOf(findChild(colorNode ?? {}, 'w14:alpha') ?? {})['w14:val'] ?? '',
    10,
  )
  const alpha = alphaRaw >= 0 && alphaRaw < 100000 ? alphaRaw / 100000 : undefined
  return {
    color: rgbHex(rgb),
    widthPt: Math.round((widthEmu / 12700) * 100) / 100,
    ...(alpha !== undefined ? { alpha } : {}),
  }
}

export function w14GlowOf(rPr: XNode, theme?: ThemeColors | null): TextGlow | undefined {
  const glow = findChild(rPr, 'w14:glow')
  if (!glow) return undefined
  const rgb = w14ColorRgb(glow, theme)
  const radEmu = parseInt(attrsOf(glow)['w14:rad'] ?? '', 10)
  if (!rgb || !(radEmu > 0)) return undefined
  const colorNode = findChild(glow, 'w14:srgbClr') ?? findChild(glow, 'w14:schemeClr')
  const alphaRaw = parseInt(
    attrsOf(findChild(colorNode ?? {}, 'w14:alpha') ?? {})['w14:val'] ?? '',
    10,
  )
  const alpha = alphaRaw >= 0 && alphaRaw < 100000 ? alphaRaw / 100000 : undefined
  return {
    color: rgbHex(rgb),
    radiusPt: Math.round((radEmu / 12700) * 100) / 100,
    ...(alpha !== undefined ? { alpha } : {}),
  }
}

export interface ExtractTextboxOpts {

  shapes?: boolean

  pictures?: boolean

  section?: SectionSettings

  docOffset?: number

  firstPage?: boolean
}

export interface GroupCtm {
  sx: number
  sy: number
  tx: number
  ty: number
}

export const IDENTITY_CTM: GroupCtm = { sx: 1, sy: 1, tx: 0, ty: 0 }

export function composeGroupCtm(group: XNode, outer: GroupCtm): GroupCtm | null {
  const xfrm = findChild(findChild(group, 'wpg:grpSpPr') ?? {}, 'a:xfrm')
  if (!xfrm) return null
  const num = (node: XNode | undefined, key: string, dflt: number): number => {
    const v = parseInt(attrsOf(node ?? {})[key] ?? '', 10)
    return Number.isFinite(v) ? v : dflt
  }
  const ox = num(findChild(xfrm, 'a:off'), 'x', 0)
  const oy = num(findChild(xfrm, 'a:off'), 'y', 0)
  const ex = num(findChild(xfrm, 'a:ext'), 'cx', 0)
  const ey = num(findChild(xfrm, 'a:ext'), 'cy', 0)
  const chOffX = num(findChild(xfrm, 'a:chOff'), 'x', 0)
  const chOffY = num(findChild(xfrm, 'a:chOff'), 'y', 0)
  const chExtX = num(findChild(xfrm, 'a:chExt'), 'cx', 0)
  const chExtY = num(findChild(xfrm, 'a:chExt'), 'cy', 0)
  const sx = ex > 0 && chExtX > 0 ? ex / chExtX : 1
  const sy = ey > 0 && chExtY > 0 ? ey / chExtY : 1
  return {
    sx: outer.sx * sx,
    sy: outer.sy * sy,
    tx: outer.tx + outer.sx * (ox - chOffX * sx),
    ty: outer.ty + outer.sy * (oy - chOffY * sy),
  }
}
