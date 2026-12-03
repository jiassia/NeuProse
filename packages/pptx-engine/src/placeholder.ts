import { XMLParser } from 'fast-xml-parser'
import type { Transform, TextAlign } from './types'
import { type EaScript, type Theme, eaScriptOfLang, resolveFontRef } from './theme'
import { resolveColorNode } from './color'
import { asXmlNode, decodeNumericCharRefs, xmlArray, type XmlNode } from './xml-utils'

export const MAX_AUTO_NUM_START = 32767

const phParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  isArray: (name) => ['p:sp', 'p:graphicFrame', 'p:pic'].includes(name),
})

export type StyleSourceField =
  'fontSize' | 'bold' | 'italic' | 'color' | 'latinFont' | 'eaFont' | 'csFont' | 'align'

export interface LevelTextStyle {

  src?: Partial<Record<StyleSourceField, string>>

  latinFontRef?: string

  fontSize?: number
  bold?: boolean
  italic?: boolean

  cap?: string
  color?: string

  shadow?: import('./types').ShadowEffect
  latinFont?: string
  eaFont?: string

  eaFontRef?: string
  csFont?: string

  eaScript?: EaScript

  eaLang?: Exclude<EaScript, 'han'> | 'none'
  align?: TextAlign

  bullet?: {
    type: 'none' | 'char' | 'number' | 'blip'
    char?: string

    mediaRef?: string
    blipEmbedId?: string

    font?: string
    color?: string

    sizePct?: number

    sizePt?: number

    numType?: string

    startAt?: number
  }

  marL?: number

  indent?: number

  lineHeight?: number
  lineExact?: number
  spaceBefore?: number
  spaceAfter?: number
  spaceBeforePct?: number
  spaceAfterPct?: number

  hangingPunct?: boolean
  latinLnBrk?: boolean
  eaLnBrk?: boolean
}

export interface TextStyleLevels {
  levels: Array<LevelTextStyle | undefined>

  src?: string
}

export interface MasterTextStyles {
  title?: TextStyleLevels
  body?: TextStyleLevels
  other?: TextStyleLevels
}

export interface PlaceholderGeom {
  type: string
  idx: string
  transform: Transform | null

  textStyle?: TextStyleLevels

  anchor?: 'top' | 'middle' | 'bottom'

  anchorCtr?: boolean

  insets?: { l?: number; t?: number; r?: number; b?: number }

  fillSpPr?: unknown

  presetGeom?: { prst: string; avLstRaw?: unknown }
}

export interface PlaceholderMap {
  entries: PlaceholderGeom[]
}

const TITLE_TYPES = new Set(['title', 'ctrTitle'])
const BODY_TYPES = new Set(['body', 'subTitle', 'obj', ''])

const FUNCTION_TYPES = new Set([
  'dt',
  'ftr',
  'sldNum',
  'sldImg',
  'hdr',
  'clipArt',
  'dgm',
  'media',
  'oleObj',
  'chart',
  'tbl',
  'pic',
])

const ANCHOR_MAP: Record<string, PlaceholderGeom['anchor']> = {
  t: 'top',
  ctr: 'middle',
  b: 'bottom',
}

const FILL_TAGS = ['a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:noFill']

function parseXfrmNode(xfrmRaw: unknown): Transform | null {
  if (!xfrmRaw) return null
  const xfrm = asXmlNode(xfrmRaw)
  const offRaw = xfrm['a:off']
  const extRaw = xfrm['a:ext']
  if (!offRaw && !extRaw) return null
  const off = asXmlNode(offRaw)
  const ext = asXmlNode(extRaw)
  return {
    offset: {
      x: offRaw ? parseInt(String(off['@_x']), 10) || 0 : 0,
      y: offRaw ? parseInt(String(off['@_y']), 10) || 0 : 0,
      cx: extRaw ? parseInt(String(ext['@_cx']), 10) || 0 : 0,
      cy: extRaw ? parseInt(String(ext['@_cy']), 10) || 0 : 0,
    },
    rot: xfrm['@_rot'] ? parseInt(String(xfrm['@_rot']), 10) || 0 : 0,
    flipH: xfrm['@_flipH'] === '1' || xfrm['@_flipH'] === 'true',
    flipV: xfrm['@_flipV'] === '1' || xfrm['@_flipV'] === 'true',
  }
}

export function parsePlaceholderMap(
  layoutOrMasterXml: string,
  theme?: Theme,
  mediaRels?: Map<string, string>,
): PlaceholderMap {
  const src: LstStyleSource = { mediaRels, foreignPart: true }
  const entries: PlaceholderGeom[] = []
  let doc: XmlNode
  try {
    doc = asXmlNode(phParser.parse(layoutOrMasterXml))
  } catch {
    return { entries }
  }

  const root = asXmlNode(doc['p:sldLayout'] ?? doc['p:sldMaster'])
  const spTreeRaw = asXmlNode(root['p:cSld'])['p:spTree']
  if (!spTreeRaw) return { entries }
  const spTree = asXmlNode(spTreeRaw)
  const shapes: Array<{ node: XmlNode; nvKey: string; frame: boolean }> = [
    ...xmlArray(spTree['p:sp']).map((node) => ({
      node: asXmlNode(node),
      nvKey: 'p:nvSpPr',
      frame: false,
    })),
    ...xmlArray(spTree['p:graphicFrame']).map((node) => ({
      node: asXmlNode(node),
      nvKey: 'p:nvGraphicFramePr',
      frame: true,
    })),
    ...xmlArray(spTree['p:pic']).map((node) => ({
      node: asXmlNode(node),
      nvKey: 'p:nvPicPr',
      frame: false,
    })),
  ]
  for (const { node: sp, nvKey, frame } of shapes) {
    const phRaw = asXmlNode(asXmlNode(sp[nvKey])['p:nvPr'])['p:ph']
    if (!phRaw) continue
    const ph = asXmlNode(phRaw)
    const type = String(ph['@_type'] ?? 'body')
    const idx = ph['@_idx'] != null ? String(ph['@_idx']) : ''
    const spPr = asXmlNode(sp['p:spPr'])
    const transform = frame ? parseXfrmNode(sp['p:xfrm']) : parseXfrmNode(spPr['a:xfrm'])
    const textStyle = parseLstStyleLevels(asXmlNode(sp['p:txBody'])['a:lstStyle'], theme, src)
    const bodyPrNode = asXmlNode(asXmlNode(sp['p:txBody'])['a:bodyPr'])
    const anchor = ANCHOR_MAP[String(bodyPrNode['@_anchor'] ?? '')]
    const anchorCtrRaw = bodyPrNode['@_anchorCtr']
    const anchorCtr =
      anchorCtrRaw != null ? String(anchorCtrRaw) === '1' || anchorCtrRaw === 'true' : undefined
    const insEntries = (['l', 't', 'r', 'b'] as const).flatMap((k) => {
      const v = bodyPrNode[`@_${k}Ins`]
      const n = v != null ? parseInt(String(v), 10) : NaN
      return Number.isFinite(n) ? [[k, n] as const] : []
    })
    const insets = insEntries.length ? Object.fromEntries(insEntries) : undefined
    const hasFill = FILL_TAGS.some((tag) => tag in spPr)
    const prstGeomNode = asXmlNode(spPr['a:prstGeom'])
    const prst = prstGeomNode['@_prst'] != null ? String(prstGeomNode['@_prst']) : undefined
    const presetGeom =
      prst && prst !== 'rect' ? { prst, avLstRaw: prstGeomNode['a:avLst'] } : undefined
    if (
      !transform &&
      !textStyle &&
      !anchor &&
      anchorCtr === undefined &&
      !insets &&
      !hasFill &&
      !presetGeom
    )
      continue
    entries.push({
      type,
      idx,
      transform,
      ...(textStyle ? { textStyle } : {}),
      ...(anchor ? { anchor } : {}),
      ...(anchorCtr !== undefined ? { anchorCtr } : {}),
      ...(insets ? { insets } : {}),
      ...(hasFill ? { fillSpPr: spPr } : {}),
      ...(presetGeom ? { presetGeom } : {}),
    })
  }
  return { entries }
}

const ALIGN_MAP: Record<string, TextAlign> = {
  l: 'left',
  ctr: 'center',
  r: 'right',
  just: 'justify',
}

function spcPctVal(node: unknown): number | undefined {
  const v = asXmlNode(asXmlNode(node)['a:spcPct'])['@_val']
  return v != null ? parseInt(String(v), 10) / 1000 : undefined
}

function spcPtsVal(node: unknown): number | undefined {
  const v = asXmlNode(asXmlNode(node)['a:spcPts'])['@_val']
  return v != null ? parseInt(String(v), 10) / 100 : undefined
}

function typefaceAttr(node: unknown): string | undefined {
  const v = asXmlNode(node)['@_typeface']
  return v != null ? String(v) : undefined
}

export interface LstStyleSource {
  mediaRels?: Map<string, string>

  foreignPart?: boolean
}

function parseLvlPPr(
  pPrRaw: unknown,
  theme?: Theme,
  src?: LstStyleSource,
): LevelTextStyle | undefined {
  if (!pPrRaw || typeof pPrRaw !== 'object') return undefined
  const pPr = asXmlNode(pPrRaw)
  const out: LevelTextStyle = {}
  const algn = String(pPr['@_algn'] ?? '')
  if (algn && ALIGN_MAP[algn]) out.align = ALIGN_MAP[algn]
  const lineHeight = spcPctVal(pPr['a:lnSpc'])
  const lineExact = spcPtsVal(pPr['a:lnSpc'])
  if (lineHeight != null) out.lineHeight = lineHeight
  if (lineExact != null) out.lineExact = lineExact
  const spcBef = pPr['a:spcBef']
  const spcAft = pPr['a:spcAft']
  if (spcPtsVal(spcBef) != null) out.spaceBefore = spcPtsVal(spcBef)
  if (spcPctVal(spcBef) != null) out.spaceBeforePct = spcPctVal(spcBef)
  if (spcPtsVal(spcAft) != null) out.spaceAfter = spcPtsVal(spcAft)
  if (spcPctVal(spcAft) != null) out.spaceAfterPct = spcPctVal(spcAft)

  const buChar = asXmlNode(pPr['a:buChar'])['@_char']
  if (pPr['a:buNone'] !== undefined) out.bullet = { type: 'none' }
  else if (buChar != null) {
    out.bullet = { type: 'char', char: decodeNumericCharRefs(String(buChar)) }
  } else if (pPr['a:buAutoNum']) {
    out.bullet = { type: 'number' }
    const an = asXmlNode(pPr['a:buAutoNum'])
    if (an['@_type'] != null) out.bullet.numType = String(an['@_type'])
    const startAt = parseInt(String(an['@_startAt']), 10)
    if (Number.isFinite(startAt) && startAt > 1)
      out.bullet.startAt = Math.min(startAt, MAX_AUTO_NUM_START)
  } else if (pPr['a:buBlip'] !== undefined) {
    out.bullet = { type: 'blip' }
    const embed = asXmlNode(asXmlNode(pPr['a:buBlip'])['a:blip'])['@_r:embed']
    if (embed != null) {
      if (!src?.foreignPart) out.bullet.blipEmbedId = String(embed)
      const ref = src?.mediaRels?.get(String(embed))
      if (ref) out.bullet.mediaRef = ref
    }
  }
  if (out.bullet && out.bullet.type !== 'none') {
    const buFont = typefaceAttr(pPr['a:buFont'])
    if (buFont) out.bullet.font = buFont
    const buColor = resolveColorNode(pPr['a:buClr'], theme)
    if (buColor) out.bullet.color = buColor
    const buSz = asXmlNode(pPr['a:buSzPct'])['@_val']
    if (buSz != null) out.bullet.sizePct = (parseInt(String(buSz), 10) || 0) / 1000
    const buSzPts = asXmlNode(pPr['a:buSzPts'])['@_val']
    if (buSzPts != null) out.bullet.sizePt = (parseInt(String(buSzPts), 10) || 0) / 100
  }
  if (pPr['@_marL'] != null) {
    const v = parseInt(String(pPr['@_marL']), 10)
    if (!Number.isNaN(v)) out.marL = v
  }
  if (pPr['@_indent'] != null) {
    const v = parseInt(String(pPr['@_indent']), 10)
    if (!Number.isNaN(v)) out.indent = v
  }
  for (const k of ['hangingPunct', 'latinLnBrk', 'eaLnBrk'] as const) {
    const v = pPr[`@_${k}`]
    if (v === '1' || v === 'true') out[k] = true
    else if (v === '0' || v === 'false') out[k] = false
  }
  Object.assign(out, parseDefRPrStyle(pPr['a:defRPr'], theme))
  return Object.keys(out).length ? out : undefined
}

export function parseDefRPrStyle(
  defRPrRaw: unknown,
  theme?: Theme,
  phClr?: string,
): LevelTextStyle | undefined {
  if (!defRPrRaw || typeof defRPrRaw !== 'object') return undefined
  const defRPr = asXmlNode(defRPrRaw)
  const out: LevelTextStyle = {}
  if (defRPr['@_sz']) out.fontSize = parseInt(String(defRPr['@_sz']), 10) / 100
  if (defRPr['@_b'] != null) out.bold = defRPr['@_b'] === '1' || defRPr['@_b'] === 'true'
  if (defRPr['@_i'] != null) out.italic = defRPr['@_i'] === '1' || defRPr['@_i'] === 'true'
  if (defRPr['@_cap'] != null) out.cap = String(defRPr['@_cap'])
  const color = resolveColorNode(defRPr['a:solidFill'], theme, phClr)
  if (color) out.color = color
  const shdw = asXmlNode(asXmlNode(defRPr['a:effectLst'])['a:outerShdw'])
  const shdwColor = resolveColorNode(shdw, theme, phClr)
  if (shdwColor) {
    const num = (k: string) => {
      const v = parseInt(String(shdw[k] ?? ''), 10)
      return Number.isFinite(v) ? v : 0
    }
    out.shadow = {
      color: shdwColor,
      blurRad: num('@_blurRad'),
      dist: num('@_dist'),
      dirDeg: num('@_dir') / 60000,
    }
  }
  const eaScript = eaScriptOfLang(defRPr['@_altLang']) ?? eaScriptOfLang(defRPr['@_lang'])
  if (eaScript) out.eaScript = eaScript
  if (defRPr['@_altLang'] != null || defRPr['@_lang'] != null) out.eaLang = eaScript ?? 'none'
  const latinAttr = typefaceAttr(defRPr['a:latin'])
  const latin = resolveFontRef(latinAttr, theme, eaScript)
  if (latin) out.latinFont = latin
  if (latinAttr?.startsWith('+')) out.latinFontRef = latinAttr
  const eaAttr = typefaceAttr(defRPr['a:ea'])
  const ea = resolveFontRef(eaAttr, theme, eaScript)
  if (ea) out.eaFont = ea
  if (eaAttr?.startsWith('+')) out.eaFontRef = eaAttr
  const cs = resolveFontRef(typefaceAttr(defRPr['a:cs']), theme, eaScript)
  if (cs) out.csFont = cs
  return Object.keys(out).length ? out : undefined
}

export function parseLstStyleLevels(
  lst: unknown,
  theme?: Theme,
  src?: LstStyleSource,
): TextStyleLevels | undefined {
  if (!lst || typeof lst !== 'object') return undefined
  const l = asXmlNode(lst)
  const levels: Array<LevelTextStyle | undefined> = []
  for (let i = 1; i <= 9; i++) levels[i - 1] = parseLvlPPr(l[`a:lvl${i}pPr`], theme, src)
  return levels.some(Boolean) ? { levels } : undefined
}

export function parseDefaultTextStyle(
  presentationXml: string,
  theme?: Theme,
): TextStyleLevels | undefined {
  let doc: XmlNode
  try {
    doc = asXmlNode(phParser.parse(presentationXml))
  } catch {
    return undefined
  }
  return parseLstStyleLevels(asXmlNode(doc['p:presentation'])['p:defaultTextStyle'], theme)
}

export function parseMasterTextStyles(
  masterXml: string,
  theme?: Theme,
  mediaRels?: Map<string, string>,
): MasterTextStyles {
  const src: LstStyleSource = { mediaRels, foreignPart: true }
  let doc: XmlNode
  try {
    doc = asXmlNode(phParser.parse(masterXml))
  } catch {
    return {}
  }
  const txRaw = asXmlNode(doc['p:sldMaster'])['p:txStyles']
  if (!txRaw) return {}
  const tx = asXmlNode(txRaw)
  return {
    ...(parseLstStyleLevels(tx['p:titleStyle'], theme, src)
      ? { title: parseLstStyleLevels(tx['p:titleStyle'], theme, src)! }
      : {}),
    ...(parseLstStyleLevels(tx['p:bodyStyle'], theme, src)
      ? { body: parseLstStyleLevels(tx['p:bodyStyle'], theme, src)! }
      : {}),
    ...(parseLstStyleLevels(tx['p:otherStyle'], theme, src)
      ? { other: parseLstStyleLevels(tx['p:otherStyle'], theme, src)! }
      : {}),
  }
}

function findStyleInMap(
  map: PlaceholderMap | undefined,
  type: string | undefined,
  idx: string | undefined,
): TextStyleLevels | undefined {
  if (!map || map.entries.length === 0) return undefined
  const t = type ?? 'body'
  const i = idx ?? ''
  const styled = map.entries.filter((e) => e.textStyle)
  let hit = styled.find((e) => e.type === t && e.idx === i)
  if (!hit && i !== '') hit = styled.find((e) => e.idx === i && !FUNCTION_TYPES.has(e.type))
  if (!hit) hit = styled.find((e) => e.type === t)
  if (!hit && TITLE_TYPES.has(t)) hit = styled.find((e) => TITLE_TYPES.has(e.type))
  if (!hit && BODY_TYPES.has(t)) hit = styled.find((e) => BODY_TYPES.has(e.type))
  return hit?.textStyle
}

function hasExactEntry(map: PlaceholderMap, t: string, i: string): boolean {
  return i !== '' && map.entries.some((e) => e.type === t && e.idx === i)
}

function findAnchorInMap(
  map: PlaceholderMap | undefined,
  type: string | undefined,
  idx: string | undefined,
): PlaceholderGeom['anchor'] {
  if (!map || map.entries.length === 0) return undefined
  const t = type ?? 'body'
  const i = idx ?? ''
  const anchored = map.entries.filter((e) => e.anchor)
  let hit = anchored.find((e) => e.type === t && e.idx === i)
  if (!hit && hasExactEntry(map, t, i)) return undefined
  if (!hit) hit = anchored.find((e) => e.type === t)
  if (!hit && TITLE_TYPES.has(t)) hit = anchored.find((e) => TITLE_TYPES.has(e.type))
  if (!hit && BODY_TYPES.has(t)) hit = anchored.find((e) => BODY_TYPES.has(e.type))
  return hit?.anchor
}

function findInsetsInMap(
  map: PlaceholderMap | undefined,
  type: string | undefined,
  idx: string | undefined,
): PlaceholderGeom['insets'] {
  if (!map || map.entries.length === 0) return undefined
  const t = type ?? 'body'
  const i = idx ?? ''
  const carriers = map.entries.filter((e) => e.insets)
  let hit = carriers.find((e) => e.type === t && e.idx === i)
  if (!hit && hasExactEntry(map, t, i)) return undefined
  if (!hit) hit = carriers.find((e) => e.type === t)
  if (!hit && TITLE_TYPES.has(t)) hit = carriers.find((e) => TITLE_TYPES.has(e.type))
  if (!hit && BODY_TYPES.has(t)) hit = carriers.find((e) => BODY_TYPES.has(e.type))
  return hit?.insets
}

export function resolvePlaceholderInsets(
  layout: PlaceholderMap | undefined,
  master: PlaceholderMap | undefined,
  type: string | undefined,
  idx: string | undefined,
): PlaceholderGeom['insets'] {
  const fromLayout = findInsetsInMap(layout, type, idx)
  const fromMaster = findInsetsInMap(master, type, idx)
  if (!fromLayout || !fromMaster) return fromLayout ?? fromMaster
  return { ...fromMaster, ...fromLayout }
}

export function resolvePlaceholderAnchor(
  layout: PlaceholderMap | undefined,
  master: PlaceholderMap | undefined,
  type: string | undefined,
  idx: string | undefined,
): PlaceholderGeom['anchor'] {
  return findAnchorInMap(layout, type, idx) ?? findAnchorInMap(master, type, idx)
}

function findAnchorCtrInMap(
  map: PlaceholderMap | undefined,
  type: string | undefined,
  idx: string | undefined,
): boolean | undefined {
  if (!map || map.entries.length === 0) return undefined
  const t = type ?? 'body'
  const i = idx ?? ''
  const marked = map.entries.filter((e) => e.anchorCtr !== undefined)
  let hit = marked.find((e) => e.type === t && e.idx === i)
  if (!hit && hasExactEntry(map, t, i)) return undefined
  if (!hit) hit = marked.find((e) => e.type === t)
  if (!hit && TITLE_TYPES.has(t)) hit = marked.find((e) => TITLE_TYPES.has(e.type))
  if (!hit && BODY_TYPES.has(t)) hit = marked.find((e) => BODY_TYPES.has(e.type))
  return hit?.anchorCtr
}

export function resolvePlaceholderAnchorCtr(
  layout: PlaceholderMap | undefined,
  master: PlaceholderMap | undefined,
  type: string | undefined,
  idx: string | undefined,
): boolean | undefined {
  return findAnchorCtrInMap(layout, type, idx) ?? findAnchorCtrInMap(master, type, idx)
}

export function placeholderStyleChain(
  layout: PlaceholderMap | undefined,
  master: PlaceholderMap | undefined,
  masterTx: MasterTextStyles | undefined,
  type: string | undefined,
  idx: string | undefined,
): TextStyleLevels[] {
  const chain: TextStyleLevels[] = []
  const fromLayout = findStyleInMap(layout, type, idx)
  if (fromLayout) chain.push({ ...fromLayout, src: 'layout placeholder' })
  const fromMaster = findStyleInMap(master, type, idx)
  if (fromMaster) chain.push({ ...fromMaster, src: 'master placeholder' })
  const t = type ?? 'body'
  const [family, familySrc] = TITLE_TYPES.has(t)
    ? [masterTx?.title, 'master titleStyle']
    : BODY_TYPES.has(t)
      ? [masterTx?.body, 'master bodyStyle']
      : [masterTx?.other, 'master otherStyle']
  if (family) chain.push({ ...family, src: familySrc })
  return chain
}

export function mergeTextStyleChain(
  chain: Array<TextStyleLevels | undefined>,
  level: number,
): LevelTextStyle | undefined {
  const out: LevelTextStyle = {}
  const src: NonNullable<LevelTextStyle['src']> = {}
  let any = false
  for (const layer of chain) {
    if (!layer) continue
    const lvl = layer.levels[level] ?? layer.levels[0]
    if (!lvl) continue
    any = true
    const from = layer.src ?? 'inherited'
    if (out.fontSize == null && lvl.fontSize != null) {
      out.fontSize = lvl.fontSize
      src.fontSize = from
    }
    if (out.bold == null && lvl.bold != null) {
      out.bold = lvl.bold
      src.bold = from
    }
    if (out.italic == null && lvl.italic != null) {
      out.italic = lvl.italic
      src.italic = from
    }
    if (out.cap == null && lvl.cap != null) out.cap = lvl.cap
    if (out.color == null && lvl.color != null) {
      out.color = lvl.color
      src.color = from
    }
    if (out.shadow == null && lvl.shadow != null) out.shadow = lvl.shadow
    if (out.latinFont == null && lvl.latinFont != null) {
      out.latinFont = lvl.latinFont
      if (lvl.latinFontRef != null) out.latinFontRef = lvl.latinFontRef
      src.latinFont = from
    }
    if (out.eaFont == null && lvl.eaFont != null) {
      out.eaFont = lvl.eaFont
      if (lvl.eaFontRef != null) out.eaFontRef = lvl.eaFontRef
      src.eaFont = from
    }
    if (out.csFont == null && lvl.csFont != null) {
      out.csFont = lvl.csFont
      src.csFont = from
    }
    if (out.eaScript == null && lvl.eaScript != null) out.eaScript = lvl.eaScript
    if (out.eaLang == null && lvl.eaLang != null) out.eaLang = lvl.eaLang
    if (out.align == null && lvl.align != null) {
      out.align = lvl.align
      src.align = from
    }
    if (out.bullet == null && lvl.bullet != null) out.bullet = lvl.bullet
    if (out.marL == null && lvl.marL != null) out.marL = lvl.marL
    if (out.indent == null && lvl.indent != null) out.indent = lvl.indent
    if (out.hangingPunct == null && lvl.hangingPunct != null) out.hangingPunct = lvl.hangingPunct
    if (out.latinLnBrk == null && lvl.latinLnBrk != null) out.latinLnBrk = lvl.latinLnBrk
    if (out.eaLnBrk == null && lvl.eaLnBrk != null) out.eaLnBrk = lvl.eaLnBrk

    if (
      out.lineHeight == null &&
      out.lineExact == null &&
      (lvl.lineHeight != null || lvl.lineExact != null)
    ) {
      if (lvl.lineHeight != null) out.lineHeight = lvl.lineHeight
      if (lvl.lineExact != null) out.lineExact = lvl.lineExact
    }
    if (
      out.spaceBefore == null &&
      out.spaceBeforePct == null &&
      (lvl.spaceBefore != null || lvl.spaceBeforePct != null)
    ) {
      if (lvl.spaceBefore != null) out.spaceBefore = lvl.spaceBefore
      if (lvl.spaceBeforePct != null) out.spaceBeforePct = lvl.spaceBeforePct
    }
    if (
      out.spaceAfter == null &&
      out.spaceAfterPct == null &&
      (lvl.spaceAfter != null || lvl.spaceAfterPct != null)
    ) {
      if (lvl.spaceAfter != null) out.spaceAfter = lvl.spaceAfter
      if (lvl.spaceAfterPct != null) out.spaceAfterPct = lvl.spaceAfterPct
    }
  }
  if (Object.keys(src).length) out.src = src
  return any ? out : undefined
}

function findInMap(
  map: PlaceholderMap | undefined,
  type: string | undefined,
  idx: string | undefined,
): Transform | undefined {
  if (!map || map.entries.length === 0) return undefined
  const t = type ?? 'body'
  const i = idx ?? ''

  const geo = map.entries.filter((e) => e.transform)

  let hit = geo.find((e) => e.type === t && e.idx === i)
  if (hit) return hit.transform!

  if (i !== '') {
    hit = geo.find((e) => e.idx === i && !FUNCTION_TYPES.has(e.type))
    if (hit) return hit.transform!
  }

  hit = geo.find((e) => e.type === t)
  if (hit) return hit.transform!

  if (TITLE_TYPES.has(t)) {
    hit = geo.find((e) => TITLE_TYPES.has(e.type))
    if (hit) return hit.transform!
  }
  if (BODY_TYPES.has(t)) {
    hit = geo.find((e) => BODY_TYPES.has(e.type))
    if (hit) return hit.transform!
  }
  return undefined
}

export function resolvePlaceholderFillSpPr(
  layout: PlaceholderMap | undefined,
  master: PlaceholderMap | undefined,
  type: string | undefined,
  idx: string | undefined,
): { spPr: unknown; layer: 'layout' | 'master' } | undefined {
  const t = type ?? 'body'
  const i = idx ?? ''
  for (const [map, layer] of [
    [layout, 'layout'],
    [master, 'master'],
  ] as const) {
    if (!map) continue

    const entries = map.entries
    const hit =
      entries.find((e) => e.type === t && e.idx === i) ??
      (i !== '' ? entries.find((e) => e.idx === i) : undefined) ??
      entries.find((e) => e.type === t) ??
      (TITLE_TYPES.has(t) ? entries.find((e) => TITLE_TYPES.has(e.type)) : undefined) ??
      (BODY_TYPES.has(t) ? entries.find((e) => BODY_TYPES.has(e.type)) : undefined)
    if (hit?.fillSpPr != null) return { spPr: hit.fillSpPr, layer }
  }
  return undefined
}

export function resolvePlaceholderTransform(
  layout: PlaceholderMap | undefined,
  master: PlaceholderMap | undefined,
  type: string | undefined,
  idx: string | undefined,
): Transform | undefined {
  return findInMap(layout, type, idx) ?? findInMap(master, type, idx)
}

export function resolvePlaceholderPresetGeom(
  layout: PlaceholderMap | undefined,
  master: PlaceholderMap | undefined,
  type: string | undefined,
  idx: string | undefined,
): PlaceholderGeom['presetGeom'] | undefined {
  const t = type ?? 'body'
  const i = idx ?? ''
  for (const map of [layout, master]) {
    if (!map) continue
    const entries = map.entries
    const hit =
      entries.find((e) => e.type === t && e.idx === i) ??
      (i !== '' ? entries.find((e) => e.idx === i) : undefined) ??
      entries.find((e) => e.type === t) ??
      (TITLE_TYPES.has(t) ? entries.find((e) => TITLE_TYPES.has(e.type)) : undefined) ??
      (BODY_TYPES.has(t) ? entries.find((e) => BODY_TYPES.has(e.type)) : undefined)
    if (hit?.presetGeom) return hit.presetGeom
    if (hit) return undefined
  }
  return undefined
}
