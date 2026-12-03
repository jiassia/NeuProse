import { namedActionOf } from './named-action'
import { equationSourceFromRawXml } from './equation-source'
import { XMLParser } from 'fast-xml-parser'
import { layoutHierTree, parseHierConstraints } from './dgm-hier'
import { scanSlide, type SpElement } from './scan'
import { tableRowGridCols } from './table-grid'
import {
  type EaScript,
  type Theme,
  eaScriptOfLang,
  resolveFontRef,
  resolveSchemeColor,
  themeWithOverride,
} from './theme'
import { resolveColorNode as resolveColorNodeShared } from './color'
import {
  resolvePlaceholderPresetGeom,
  resolvePlaceholderTransform,
  resolvePlaceholderAnchor,
  resolvePlaceholderAnchorCtr,
  resolvePlaceholderInsets,
  resolvePlaceholderFillSpPr,
  parseLstStyleLevels,
  parseDefRPrStyle,
  placeholderStyleChain,
  mergeTextStyleChain,
  type PlaceholderMap,
  type MasterTextStyles,
  type TextStyleLevels,
  type LevelTextStyle,
  MAX_AUTO_NUM_START,
} from './placeholder'
import type {
  RunStyleSource,
  Slide,
  SlideElement,
  TextElement,
  PictureElement,
  PassthroughElement,
  GroupElement,
  Transform,
  TextBody,
  Paragraph,
  ParagraphDefaultRunProps,
  TextRun,
  Fill,
  Stroke,
  ArrowEnd,
  ArrowEndSize,
  ShadowEffect,
  ByteAnchor,
  TableElement,
  TableCell,
  TableCellBorders,
  ChartElement,
  EmuRect,
} from './types'
import { alternateContentBranches, COORD_MAX } from './generate'
import { parseChartXml } from './chart'
import { parseChartExXml } from './chartex'
import { parseCustGeom } from './custgeom'
import {
  resolveTableStyle,
  cellPartStyle,
  cellStyleBorders,
  type TablePartStyle,
  type TableStyleFlags,
} from './table-style'
import { decodeNumericCharRefs } from './xml-utils'
import { readRedactLabel } from './redaction-xml'

const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',

  trimValues: false,
  parseTagValue: false,

  isArray: (name) =>
    [
      'a:p',
      'a:r',
      'a:br',
      'a:fld',
      'p:sp',
      'p:pic',
      'p:graphicFrame',
      'p:grpSp',
      'p:cxnSp',
      'a:tr',
      'a:tc',
      'a:gridCol',
    ].includes(name),

})

const EMU_PER_PT = 12700

export const DEFAULT_BODY_INSETS = { l: 91440, t: 45720, r: 91440, b: 45720 }

export interface ParseContext {
  theme?: Theme

  groupFill?: Fill

  phClr?: string

  mediaRels?: Map<string, string>

  hlinkRels?: Map<string, string>

  chartXmls?: Map<string, string>

  chartUserShapes?: Map<string, string>

  avRels?: Map<string, { target: string; external?: boolean }>

  model3dRels?: Map<string, string>

  diagramDatas?: Map<string, string>

  diagramDrawings?: Map<string, string>

  diagramLayouts?: Map<string, string>

  diagramColors?: Map<string, string>

  layoutPlaceholders?: PlaceholderMap

  masterPlaceholders?: PlaceholderMap

  masterTextStyles?: MasterTextStyles

  defaultTextStyle?: TextStyleLevels

  layoutBg?: string

  masterBg?: string

  layoutMediaRels?: Map<string, string>
  masterMediaRels?: Map<string, string>

  themeMediaRels?: Map<string, string>

  chartMediaRels?: Map<string, Map<string, string>>

  chartStyleRels?: Set<string>

  chartThemeOverrides?: Map<string, string>

  diagramMediaRels?: Map<string, Map<string, string>>

  tableStyles?: string

  vmlPreviews?: Map<string, string>
}

export interface SlideParseInput {
  path: string
  slideXml: string
  layoutPath?: string
  masterPath?: string
  ctx: ParseContext
}

let uidCounter = 0
function uid(prefix: string): string {
  return `${prefix}_${(uidCounter++).toString(36)}`
}

export function parseSlide(input: SlideParseInput): Slide {
  const { slideXml, path, layoutPath, masterPath, ctx } = input
  const scan = scanSlide(slideXml)

  const elements: SlideElement[] = []

  const withinBudget = scan.elements.slice(0, MAX_GROUP_DESCENDANTS)
  withinBudget.forEach((sp, idx) => {
    const fragXml = slideXml.slice(sp.start, sp.end)
    const anchor: ByteAnchor = {
      spIndex: idx,
      originalXml: fragXml,
      range: [sp.start, sp.end],
      ...(sp.gapAfter ? { gapAfter: sp.gapAfter } : {}),
    }
    const el = parseShapeFragment(sp, fragXml, anchor, ctx)
    if (el) elements.push(el)
  })
  const surplus = scan.elements.slice(MAX_GROUP_DESCENDANTS)
  if (surplus.length > 0) {
    const first = surplus[0]!
    const last = surplus[surplus.length - 1]!

    elements.push(
      passthrough(
        {
          spIndex: MAX_GROUP_DESCENDANTS,
          originalXml: slideXml.slice(first.start, last.end),
          range: [first.start, last.end],
          ...(last.gapAfter ? { gapAfter: last.gapAfter } : {}),
        },
        'unknown',
        undefined,
      ),
    )
  }

  const ownBackground = parseBackground(slideXml, ctx)

  const defaultBg1 = resolveSchemeColor('bg1', ctx.theme)
  const background =
    ownBackground ??
    (ctx.layoutBg
      ? parseBackground(ctx.layoutBg, { ...ctx, mediaRels: ctx.layoutMediaRels ?? ctx.mediaRels })
      : undefined) ??
    (ctx.masterBg
      ? parseBackground(ctx.masterBg, { ...ctx, mediaRels: ctx.masterMediaRels ?? ctx.mediaRels })
      : undefined) ??
    (defaultBg1 && defaultBg1.toUpperCase() !== '#FFFFFF'
      ? { type: 'solid' as const, color: defaultBg1 }
      : undefined)

  const masterSpHidden = /<p:sld\b[^>]*\bshowMasterSp=(?:"(?:0|false)"|'(?:0|false)')/.test(
    slideXml,
  )

  return {
    path,
    originalXml: slideXml,
    bodyPrefix: scan.bodyPrefix,
    bodySuffix: scan.bodySuffix,
    elements,
    layoutPath,
    masterPath,
    ...(background ? { background } : {}),
    ...(ownBackground || /<p:bg[\s>]/.test(slideXml) ? { bgOwn: true } : {}),
    ...(masterSpHidden ? { masterSpHidden: true } : {}),
  }
}

export function parseBackground(xml: string, ctx: ParseContext): Fill | undefined {

  const m = /<p:bg\b[\s\S]*?<\/p:bg>/.exec(xml)
  if (!m) return undefined
  let doc: any
  try {
    doc = parser.parse(m[0])
  } catch {
    return undefined
  }
  const bg = doc['p:bg']
  const bgPr = bg?.['p:bgPr']
  if (bgPr) {

    return parseFill(bgPr, ctx)
  }

  const bgRef = bg?.['p:bgRef']
  if (bgRef) {
    const color = resolveColorNode(bgRef, ctx)
    const idx = parseInt(String(bgRef['@_idx'] ?? ''), 10)
    const tpl =
      idx >= 1001
        ? ctx.theme?.bgFillStyles?.[idx - 1001]
        : idx >= 1
          ? ctx.theme?.fillStyles?.[idx - 1]
          : undefined
    if (tpl) {
      const fill = parseFill(tpl, {
        ...ctx,
        phClr: color,
        mediaRels: ctx.themeMediaRels ?? ctx.mediaRels,
      })
      if (fill) return fill
    }
    if (color) return { type: 'solid', color }
  }
  return undefined
}

const NV_PR_KEYS: Record<string, string> = {
  'p:sp': 'p:nvSpPr',
  'p:pic': 'p:nvPicPr',
  'p:grpSp': 'p:nvGrpSpPr',
  'p:graphicFrame': 'p:nvGraphicFramePr',
  'p:cxnSp': 'p:nvCxnSpPr',
}

function isHiddenElement(node: any, tagName: string): boolean {
  const nvKey = NV_PR_KEYS[tagName]
  if (!nvKey) return false
  const hidden = node?.[nvKey]?.['p:cNvPr']?.['@_hidden']
  return hidden === '1' || hidden === 'true'
}

const MATH_AC_RE =
  /<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<a14:m\b[\s\S]*?<\/mc:AlternateContent>/g

function mathBlockAsRun(block: string): string {
  const fallback = /<mc:Fallback\b[^>]*>([\s\S]*?)<\/mc:Fallback>/.exec(block)?.[1] ?? ''
  const texts = (m: string) =>
    [...m.matchAll(/<(?:a|m):t(?:\s[^>]*)?>([\s\S]*?)<\/(?:a|m):t>/g)].map((x) => x[1]!).join('')
  const text = texts(fallback) || texts(block)
  const runProperties =
    /<a:rPr\b(?:[^>]*?\/\s*>|[^>]*>[\s\S]*?<\/a:rPr>)/.exec(fallback)?.[0] ?? '<a:rPr/>'
  return `<a:r gxRaw="${utf8ToBase64(block)}">${runProperties}<a:t>${text}</a:t></a:r>`
}

function utf8ToBase64(s: string): string {
  const bytes = new TextEncoder().encode(s)
  let bin = ''
  for (let i = 0; i < bytes.length; i += 0x8000)
    bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(bin)
}

function base64ToUtf8(b64: string): string {
  const bin = atob(b64)
  const bytes = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i)
  return new TextDecoder().decode(bytes)
}

function parseShapeFragment(
  sp: SpElement,
  fragXml: string,
  anchor: ByteAnchor,
  ctx: ParseContext,
): SlideElement | null {

  const semanticXml = fragXml
    .replace(MATH_AC_RE, mathBlockAsRun)
    .replace(/<a:br\b[^>]*\/>|<a:br\b[\s\S]*?<\/a:br>/g, '<a:r><a:t>\n</a:t></a:r>')
    .replace(/<a:fld\b/g, '<a:r')
    .replace(/<\/a:fld>/g, '</a:r>')
  if (sp.name === 'p:grpSp' && groupExceedsBudget(fragXml)) {
    return passthrough(anchor, 'unknown', undefined)
  }
  let doc: any
  try {
    doc = parser.parse(semanticXml)
  } catch (err) {
    if (sp.name === 'p:grpSp') return passthrough(anchor, 'unknown', undefined)
    throw err
  }
  const node = doc[sp.name] ? (Array.isArray(doc[sp.name]) ? doc[sp.name][0] : doc[sp.name]) : null
  if (!node) return null

  if (isHiddenElement(node, sp.name)) {
    const silent = passthrough(anchor, 'unknown', node)
    silent.noChip = true
    return silent
  }

  switch (sp.name) {
    case 'p:sp':

      return parseSpShape(node, anchor, ctx, fragXml)
    case 'p:pic':

      return parsePicture(node, anchor, ctx, fragXml)
    case 'p:grpSp':
      return parseGroup(node, anchor, ctx, fragXml)
    case 'p:graphicFrame':
      return graphicFramePassthrough(node, anchor, ctx)
    case 'p:cxnSp':
      return parseConnector(node, anchor, ctx)
    case 'mc:AlternateContent': {

      const choicesRaw = node['mc:Choice']
      const choices: any[] = Array.isArray(choicesRaw) ? choicesRaw : choicesRaw ? [choicesRaw] : []

      const branches = alternateContentBranches(fragXml)
      const choiceBranches = branches?.filter((branch) => !branch.fallback) ?? []
      for (const [index, ch] of choices.entries()) {
        const branch = choiceBranches[index]
        if (!branch || branch.tag !== 'p:sp') continue
        const shapeRaw = ch?.['p:sp']
        const shape = Array.isArray(shapeRaw) ? shapeRaw[0] : shapeRaw
        if (!shape) continue
        const nativeXml = fragXml.slice(branch.start, branch.end)
        if (!/<a14:m\b/.test(nativeXml)) continue
        const el = parseSpShape(shape, anchor, ctx, nativeXml)
        if (
          (el.type === 'text' || el.type === 'shape') &&
          el.text?.paragraphs.some((paragraph) => paragraph.runs.some((run) => run.equation))
        ) {
          el.anchor = { ...anchor, alternateContentBranchIndex: branches!.indexOf(branch) }
          return el
        }
      }
      for (const ch of choices) {
        const gfRaw = ch?.['p:graphicFrame']
        const gf = Array.isArray(gfRaw) ? gfRaw[0] : gfRaw
        if (!gf) continue
        const el = graphicFramePassthrough(gf, anchor, ctx)
        if (el && el.type !== 'passthrough') return el
      }
      const fb = node['mc:Fallback']
      const picRaw = fb?.['p:pic']
      const pic = Array.isArray(picRaw) ? picRaw[0] : picRaw
      if (pic) {
        const el = parsePicture(pic, anchor, ctx)
        const model = choices
          .map((ch) => {
            const gf = ch?.['p:graphicFrame']
            return (Array.isArray(gf) ? gf[0] : gf)?.['a:graphic']?.['a:graphicData']?.[
              'am3d:model3d'
            ]
          })
          .find(Boolean)
        if (model) {
          const rot = model['am3d:trans']?.['am3d:rot']
          const angle = (name: string) => Number(rot?.[`@_${name}`] ?? 0) || 0
          const target = ctx.model3dRels?.get(String(model['@_r:embed']))
          el.model3d = {
            ...(target ? { target } : {}),
            rot: { ax: angle('ax'), ay: angle('ay'), az: angle('az') },
          }
          return el
        }

        const inkXfrm = choices
          .map((ch) => {
            const cp = ch?.['p:contentPart']
            return (Array.isArray(cp) ? cp[0] : cp)?.['p14:xfrm']
          })
          .find(Boolean)
        if (inkXfrm) el.transform = parseXfrm(inkXfrm)
        return el
      }
      const spRaw = fb?.['p:sp']
      const sp2 = Array.isArray(spRaw) ? spRaw[0] : spRaw
      if (sp2) return parseSpShape(sp2, anchor, ctx)
      const silent = passthrough(anchor, 'unknown', node)
      silent.noChip = true
      return silent
    }
    default:
      return passthrough(anchor, 'unknown', node)
  }
}

function parseSpShape(
  node: any,
  anchor: ByteAnchor,
  ctx: ParseContext,
  rawXml?: string,
): TextElement | PassthroughElement {
  const spPr = node['p:spPr'] ?? {}
  const nv = node['p:nvSpPr']
  const ph = nv?.['p:nvPr']?.['p:ph']
  const phType = ph?.['@_type']
  const phIdx = ph?.['@_idx'] != null ? String(ph['@_idx']) : undefined
  const name = nv?.['p:cNvPr']?.['@_name']

  let transform = parseXfrm(spPr['a:xfrm'])

  if (ph && lacksExt(spPr['a:xfrm'])) {
    const inherited = resolvePlaceholderTransform(
      ctx.layoutPlaceholders,
      ctx.masterPlaceholders,
      phType,
      phIdx,
    )
    if (inherited) transform = withInheritedExt(spPr['a:xfrm'], transform, inherited)
  }

  const prstGeom = spPr['a:prstGeom']
  const presetGeometry = prstGeom?.['@_prst']
  const adjust = parseAvLst(prstGeom?.['a:avLst'])

  const customGeometry =
    spPr['a:custGeom'] != null
      ? parseCustGeom(rawXml || anchor.originalXml, transform.offset.cx, transform.offset.cy)
      : undefined
  let fill = parseFill(spPr, ctx)
  const txBody = node['p:txBody']

  const phChain = ph
    ? placeholderStyleChain(
        ctx.layoutPlaceholders,
        ctx.masterPlaceholders,
        ctx.masterTextStyles,
        phType,
        phIdx,
      )
    : ctx.defaultTextStyle
      ? [{ ...ctx.defaultTextStyle, src: 'presentation defaultTextStyle' }]
      : []

  const fontRefColor = resolveColorNode(node['p:style']?.['a:fontRef'], ctx)
  const chainLayers = fontRefColor
    ? [{ levels: [{ color: fontRefColor }], src: 'shape style' }, ...phChain]
    : phChain
  const phInsets = ph
    ? resolvePlaceholderInsets(ctx.layoutPlaceholders, ctx.masterPlaceholders, phType, phIdx)
    : undefined
  const text = txBody ? parseTextBody(txBody, ctx, chainLayers, phInsets) : undefined

  if (ph && text && !text.anchor) {
    const inherited = resolvePlaceholderAnchor(
      ctx.layoutPlaceholders,
      ctx.masterPlaceholders,
      phType,
      phIdx,
    )
    if (inherited) text.anchor = inherited
  }
  if (ph && text && text.anchorCtr == null) {
    const inherited = resolvePlaceholderAnchorCtr(
      ctx.layoutPlaceholders,
      ctx.masterPlaceholders,
      phType,
      phIdx,
    )
    if (inherited != null) text.anchorCtr = inherited
  }

  let stroke = parseStroke(spPr, ctx)
  let shadow = parseShadow(spPr, ctx)
  let glow = parseGlow(spPr, ctx)
  const reflection = parseReflection(spPr)
  const scene3d = parseScene3D(spPr, ctx)
  const softEdgeRad = spPr?.['a:effectLst']?.['a:softEdge']?.['@_rad']

  const overlayNode = spPr?.['a:effectLst']?.['a:fillOverlay']
  const fillOverlay = overlayNode ? parseFill(overlayNode, ctx) : undefined

  const style = node['p:style']
  if (style && typeof style === 'object') {
    if (fill === undefined) {
      const ref = style['a:fillRef']
      const idx = parseInt(String(ref?.['@_idx'] ?? '0'), 10) || 0
      const phClr = resolveColorNode(ref, ctx)
      if (idx > 0) {

        const tpl =
          idx > 1000 ? ctx.theme?.bgFillStyles?.[idx - 1001] : ctx.theme?.fillStyles?.[idx - 1]
        const tplFill = tpl
          ? parseFill(tpl, { ...ctx, phClr, mediaRels: ctx.themeMediaRels ?? ctx.mediaRels })
          : undefined
        fill = tplFill ?? (phClr ? { type: 'solid', color: phClr } : undefined)
      }
    }

    if (stroke === undefined) stroke = styleRefStroke(node, ctx)
    if (!shadow && !glow) {
      const ref = style['a:effectRef']
      const idx = parseInt(String(ref?.['@_idx'] ?? '0'), 10) || 0
      const phClr = resolveColorNode(ref, ctx)
      const es = idx > 0 ? ctx.theme?.effectStyles?.[idx - 1]?.['a:effectStyle'] : undefined
      if (es) {
        const tplCtx = { ...ctx, phClr }
        shadow = parseShadow(es, tplCtx)
        glow = parseGlow(es, tplCtx)
      }
    }
    const fontColor = resolveColorNode(style['a:fontRef'], ctx)
    if (fontColor && text) {
      for (const p of text.paragraphs) {
        for (const r of p.runs) if (!r.color) r.color = fontColor
      }
    }
  }

  if (fill === undefined && ph) {
    const inh = resolvePlaceholderFillSpPr(
      ctx.layoutPlaceholders,
      ctx.masterPlaceholders,
      phType,
      phIdx,
    )
    if (inh) {
      fill = parseFill(inh.spPr, {
        ...ctx,
        mediaRels:
          (inh.layer === 'layout' ? ctx.layoutMediaRels : ctx.masterMediaRels) ?? ctx.mediaRels,
      })
    }
  }

  const txBox = nv?.['p:cNvSpPr']?.['@_txBox'] === '1'
  const isTextBox = txBox && !customGeometry && (!presetGeometry || presetGeometry === 'rect')
  const el: TextElement = {
    id: uid('sp'),
    type: txBody && (isTextBox || (!presetGeometry && !customGeometry)) ? 'text' : 'shape',
    anchor,
    transform,

    placeholder: ph ? (phType ?? 'body') : undefined,
    ...(txBox ? { txBox: true } : {}),
    name,
    presetGeometry,
    ...(adjust ? { adjust } : {}),
    ...(customGeometry ? { customGeometry } : {}),
    ...(!presetGeometry && !customGeometry && !ph ? { noGeometry: true as const } : {}),
    fill,
    ...(node['@_useBgFill'] === '1' || node['@_useBgFill'] === 'true' ? { useBgFill: true } : {}),
    ...(fillOverlay && fillOverlay.type !== 'none' ? { fillOverlay } : {}),
    ...(stroke ? { stroke } : {}),
    ...(shadow ? { shadow } : {}),
    ...(glow ? { glow } : {}),
    ...(reflection ? { reflection } : {}),
    ...(scene3d ? { scene3d } : {}),
    ...(softEdgeRad != null ? { softEdge: intOr(softEdgeRad, 0) } : {}),
    text,
  }
  return el
}

function styleRefStroke(node: any, ctx: ParseContext): Stroke | undefined {
  const ref = node?.['p:style']?.['a:lnRef']
  const idx = parseInt(String(ref?.['@_idx'] ?? '0'), 10) || 0
  if (idx <= 0) return undefined
  const phClr = resolveColorNode(ref, ctx)
  const tpl = ctx.theme?.lnStyles?.[idx - 1]
  return (
    (tpl ? parseStroke(tpl, { ...ctx, phClr }) : undefined) ??
    (phClr ? { fill: { type: 'solid', color: phClr }, width: 12700 } : undefined)
  )
}

function parseStroke(
  spPr: any,
  ctx: ParseContext,
  fallbackColor?: string,
): Stroke | null | undefined {
  const ln = spPr?.['a:ln']
  if (!ln || typeof ln !== 'object') return undefined
  if ('a:noFill' in ln) return null
  let fill = parseFill(ln, ctx)

  if (!fill || fill.type === 'none') {
    if (!fallbackColor) return undefined
    fill = { type: 'solid', color: fallbackColor }
  }
  const capMap: Record<string, Stroke['cap']> = { flat: 'flat', rnd: 'round', sq: 'square' }
  const dash = ln['a:prstDash']?.['@_val']
  const cap = ln['@_cap'] ? capMap[ln['@_cap']] : undefined
  const cmpdMap: Record<string, Stroke['compound']> = {
    sng: 'sng',
    dbl: 'dbl',
    thickThin: 'thickThin',
    thinThick: 'thinThick',
    tri: 'tri',
  }
  const compound = ln['@_cmpd'] ? cmpdMap[ln['@_cmpd']] : undefined
  const join: Stroke['join'] =
    'a:round' in ln ? 'round' : 'a:bevel' in ln ? 'bevel' : 'a:miter' in ln ? 'miter' : undefined
  const headEnd = parseArrowEnd(ln['a:headEnd'])
  const tailEnd = parseArrowEnd(ln['a:tailEnd'])
  return {
    fill,
    width: intOr(ln['@_w'], 12700),
    ...(dash ? { dash: String(dash) } : {}),
    ...(cap ? { cap } : {}),
    ...(join ? { join } : {}),
    ...(compound && compound !== 'sng' ? { compound } : {}),
    ...(headEnd ? { headEnd } : {}),
    ...(tailEnd ? { tailEnd } : {}),
  }
}

function parseArrowEnd(node: any): ArrowEnd | undefined {
  if (!node || typeof node !== 'object') return undefined
  const type = String(node['@_type'] ?? 'none') as ArrowEnd['type']
  if (type === 'none') return undefined
  const wRaw = node['@_w']
  const lenRaw = node['@_len']
  const sizeMap: Record<string, ArrowEndSize> = { sm: 'sm', med: 'med', lg: 'lg' }
  return {
    type,
    ...(wRaw ? { w: sizeMap[wRaw] ?? 'med' } : {}),
    ...(lenRaw ? { len: sizeMap[lenRaw] ?? 'med' } : {}),
  }
}

function parseConnector(node: any, anchor: ByteAnchor, ctx: ParseContext): TextElement {
  const spPr = node['p:spPr'] ?? {}
  const nvCxn = node['p:nvCxnSpPr']
  const name = nvCxn?.['p:cNvPr']?.['@_name']
  const prstGeom = spPr['a:prstGeom']

  const refStroke = styleRefStroke(node, ctx)
  const fallback =
    (refStroke?.fill.type === 'solid' ? refStroke.fill.color : undefined) ??
    ctx.theme?.colors?.['dk1'] ??
    '#000000'
  const explicitStroke = parseStroke(spPr, ctx, spPr?.['a:ln'] ? fallback : undefined)

  const stroke =
    explicitStroke === null
      ? undefined
      : (explicitStroke ??
        refStroke ??
        ({ fill: { type: 'solid', color: fallback }, width: 12700 } satisfies Stroke))

  const cxnPr = nvCxn?.['p:cNvCxnSpPr']
  const st = cxnPr?.['a:stCxn']
  const end = cxnPr?.['a:endCxn']
  const cxnRef = (n: any) =>
    n?.['@_id'] != null ? { id: parseInt(n['@_id'], 10), idx: intOr(n['@_idx'], 0) } : undefined
  const connection =
    st || end
      ? {
          ...(cxnRef(st) ? { start: cxnRef(st)! } : {}),
          ...(cxnRef(end) ? { end: cxnRef(end)! } : {}),
        }
      : undefined
  return {
    id: uid('cxn'),
    type: 'shape',
    anchor,
    transform: parseXfrm(spPr['a:xfrm']),
    name,
    presetGeometry: prstGeom?.['@_prst'] ?? 'line',
    ...(parseAvLst(prstGeom?.['a:avLst']) ? { adjust: parseAvLst(prstGeom?.['a:avLst']) } : {}),
    ...(connection ? { connection } : {}),
    fill: { type: 'none' },
    ...(stroke ? { stroke } : {}),
  }
}

function parseGlow(spPr: any, ctx: ParseContext): import('./types').GlowEffect | undefined {
  const glow = spPr?.['a:effectLst']?.['a:glow']
  if (!glow || typeof glow !== 'object') return undefined
  const color = resolveColorNode(glow, ctx)
  if (!color) return undefined
  const rad = glow['@_rad'] != null ? parseInt(glow['@_rad'], 10) : 0
  return { color, radius: Number.isFinite(rad) ? rad : 0 }
}

function parseReflection(spPr: any): import('./types').ReflectionEffect | undefined {
  const r = spPr?.['a:effectLst']?.['a:reflection']
  if (!r || typeof r !== 'object') return undefined
  return {
    blurRad: intOr(r['@_blurRad'], 0),
    startA: r['@_stA'] != null ? intOr(r['@_stA'], 100000) / 100000 : 1,
    endPos: r['@_endPos'] != null ? intOr(r['@_endPos'], 100000) / 100000 : 1,
    dist: intOr(r['@_dist'], 0),
  }
}

function parseShadow(spPr: any, ctx: ParseContext): ShadowEffect | undefined {
  const outer = spPr?.['a:effectLst']?.['a:outerShdw']
  const shdw = outer ?? spPr?.['a:effectLst']?.['a:innerShdw']
  if (!shdw || typeof shdw !== 'object') return undefined
  const color = resolveColorNode(shdw, ctx)
  if (!color) return undefined
  const sx = shdw['@_sx'] != null ? intOr(shdw['@_sx'], 100000) / 100000 : undefined
  const sy = shdw['@_sy'] != null ? intOr(shdw['@_sy'], 100000) / 100000 : undefined
  const kx = shdw['@_kx'] != null ? intOr(shdw['@_kx'], 0) / 60000 : undefined
  const ky = shdw['@_ky'] != null ? intOr(shdw['@_ky'], 0) / 60000 : undefined
  return {
    color,
    blurRad: intOr(shdw['@_blurRad'], 0),
    dist: intOr(shdw['@_dist'], 0),
    dirDeg: intOr(shdw['@_dir'], 0) / 60000,
    ...(outer ? {} : { inner: true }),
    ...(sx != null ? { sx } : {}),
    ...(sy != null ? { sy } : {}),
    ...(kx ? { kxDeg: kx } : {}),
    ...(ky ? { kyDeg: ky } : {}),
    ...(typeof shdw['@_algn'] === 'string' ? { algn: shdw['@_algn'] } : {}),
  }
}

function parseScene3D(spPr: any, ctx: ParseContext): import('./types').Scene3D | undefined {
  const s3 = spPr?.['a:scene3d']
  const camera = s3?.['a:camera']
  const cameraPreset = camera?.['@_prst']
  if (!cameraPreset) return undefined
  const sp3d = spPr?.['a:sp3d']
  const rot = (node: any): { lat: number; lon: number; rev: number } | undefined => {
    const r = node?.['a:rot']
    if (!r || typeof r !== 'object') return undefined
    return { lat: intOr(r['@_lat'], 0), lon: intOr(r['@_lon'], 0), rev: intOr(r['@_rev'], 0) }
  }
  const rig = s3['a:lightRig']
  const bevelT = sp3d?.['a:bevelT']
  const extrusionClr = sp3d?.['a:extrusionClr']
  const extrusionColor =
    extrusionClr && typeof extrusionClr === 'object'
      ? resolveColorNode(extrusionClr, ctx)
      : undefined
  const cameraRot = rot(camera)
  const lightRot = rot(rig)
  return {
    cameraPreset,
    ...(cameraRot ? { cameraRot } : {}),
    ...(rig?.['@_rig'] ? { lightRig: rig['@_rig'] } : {}),
    ...(rig?.['@_dir'] ? { lightDir: rig['@_dir'] } : {}),
    ...(lightRot ? { lightRot } : {}),
    ...(sp3d?.['@_extrusionH'] != null ? { extrusionEmu: intOr(sp3d['@_extrusionH'], 0) } : {}),
    ...(sp3d?.['@_z'] != null ? { zEmu: intOr(sp3d['@_z'], 0) } : {}),
    ...(extrusionColor ? { extrusionColor } : {}),
    ...(sp3d?.['@_prstMaterial'] ? { material: sp3d['@_prstMaterial'] } : {}),
    ...(bevelT !== undefined
      ? {
          bevelTop: {
            wEmu: intOr(bevelT?.['@_w'], 76200),
            hEmu: intOr(bevelT?.['@_h'], 76200),
            preset: typeof bevelT?.['@_prst'] === 'string' ? bevelT['@_prst'] : 'circle',
          },
        }
      : {}),
  }
}

function parseAvLst(avLst: any): Record<string, number> | undefined {
  const gdRaw = avLst?.['a:gd']
  if (!gdRaw) return undefined
  const list = Array.isArray(gdRaw) ? gdRaw : [gdRaw]
  const out: Record<string, number> = {}
  for (const gd of list) {
    const name = gd?.['@_name']
    const m = /^val\s+(-?\d+)/.exec(String(gd?.['@_fmla'] ?? ''))
    if (name && m) out[name] = parseInt(m[1]!, 10)
  }
  return Object.keys(out).length ? out : undefined
}

const GROUP_CHILD_TAGS = ['p:sp', 'p:pic', 'p:grpSp', 'p:graphicFrame', 'p:cxnSp'] as const
const MAX_GROUP_DEPTH = 64
const MAX_GROUP_DESCENDANTS = 10_000

interface GroupParseBudget {
  remaining: number
}

function groupScaleWithinWriteRange(groupExt: EmuRect, childExt: EmuRect): boolean {

  const mapped = [
    groupExt.x,
    groupExt.y,
    groupExt.cx,
    groupExt.cy,
    childExt.x,
    childExt.y,
    childExt.cx,
    childExt.cy,
  ]
  if (!mapped.every(Number.isFinite)) return false
  const axes: Array<[number, number]> = [
    [groupExt.cx, childExt.cx],
    [groupExt.cy, childExt.cy],
  ]
  for (const [g, ch] of axes) {

    if (ch <= 0) continue
    if (g * (g / ch) > COORD_MAX) return false
  }
  return true
}

function groupExceedsBudget(xml: string): boolean {
  const tags = new Set<string>(GROUP_CHILD_TAGS)
  GROUP_TAG_RE.lastIndex = 0
  let groupDepth = 0
  let descendants = 0
  let match: RegExpExecArray | null
  while ((match = GROUP_TAG_RE.exec(xml))) {
    const tag = match[0]
    if (tag.startsWith('<!--') || tag.startsWith('<![') || tag.startsWith('<?')) continue
    const closing = tag.startsWith('</')
    const self = !closing && tag.endsWith('/>')
    const name = GROUP_NAME_RE.exec(tag)?.[1] ?? ''
    if (closing) {
      if (name === 'p:grpSp') groupDepth--
      continue
    }
    if (name === 'p:grpSp') {
      if (groupDepth > 0 && ++descendants > MAX_GROUP_DESCENDANTS) return true
      if (!self && ++groupDepth > MAX_GROUP_DEPTH) return true
      continue
    }
    if (groupDepth > 0 && tags.has(name) && ++descendants > MAX_GROUP_DESCENDANTS) return true
  }
  return false
}

function parseGroup(
  node: any,
  anchor: ByteAnchor,
  ctx: ParseContext,
  rawXml?: string,
  depth = 0,
  budget: GroupParseBudget = { remaining: MAX_GROUP_DESCENDANTS },
): GroupElement {
  const grpSpPr = node['p:grpSpPr'] ?? {}
  const xfrm = grpSpPr['a:xfrm']
  const transform = parseXfrm(xfrm)
  const name = node['p:nvGrpSpPr']?.['p:cNvPr']?.['@_name']

  const groupFill =
    'a:grpFill' in grpSpPr ? ctx.groupFill : (parseFill(grpSpPr, ctx) ?? ctx.groupFill)
  const childCtx = groupFill === ctx.groupFill ? ctx : { ...ctx, groupFill }

  const chOff = xfrm?.['a:chOff']
  const chExt = xfrm?.['a:chExt']
  let childOffset: EmuRect | undefined =
    chOff || chExt
      ? {
          x: chOff ? parseInt(chOff['@_x'], 10) || 0 : 0,
          y: chOff ? parseInt(chOff['@_y'], 10) || 0 : 0,
          cx: chExt ? parseInt(chExt['@_cx'], 10) || 0 : 0,
          cy: chExt ? parseInt(chExt['@_cy'], 10) || 0 : 0,
        }
      : undefined

  if (childOffset && !groupScaleWithinWriteRange(transform.offset, childOffset)) {
    childOffset = undefined
  }

  const group: GroupElement = {
    id: uid('grp'),
    type: 'group',
    anchor,
    transform,
    name,
    children: [],
    ...(childOffset ? { childOffset } : {}),
  }
  if (depth >= MAX_GROUP_DEPTH || budget.remaining <= 0) return group

  const groupXml = rawXml || anchor.originalXml
  const slices = sliceGroupChildren(groupXml)
  const byTag: Record<string, GroupChildSlice[]> = {}
  for (const s of slices) (byTag[s.name] ??= []).push(s)
  const ordered: Array<{ el: SlideElement; start: number }> = []
  for (const tag of GROUP_CHILD_TAGS) {
    const raw = node[tag]
    if (!raw) continue
    const list = Array.isArray(raw) ? raw : [raw]
    list.forEach((child, i) => {
      if (budget.remaining <= 0) return
      budget.remaining--
      const slice = byTag[tag]?.[i]
      const el = parseGroupChild(tag, child, childCtx, slice?.xml, depth + 1, budget)
      if (el) ordered.push({ el, start: slice?.start ?? Number.MAX_SAFE_INTEGER })
    })
    if (budget.remaining <= 0) break
  }

  ordered.sort((a, b) => a.start - b.start)
  group.children = ordered.map((o) => o.el)
  return group
}

function parseGroupChild(
  tag: string,
  child: any,
  ctx: ParseContext,
  rawXml?: string,
  depth = 0,
  budget: GroupParseBudget = { remaining: MAX_GROUP_DESCENDANTS },
): SlideElement | null {

  const childAnchor: ByteAnchor = { spIndex: -1, originalXml: '', range: [0, 0] }
  if (isHiddenElement(child, tag)) return null
  let el: SlideElement | null
  switch (tag) {
    case 'p:sp':
      el = parseSpShape(child, childAnchor, ctx, rawXml)
      break
    case 'p:pic':
      el = parsePicture(child, childAnchor, ctx, rawXml)
      break
    case 'p:grpSp':
      el = parseGroup(child, childAnchor, ctx, rawXml, depth, budget)
      break
    case 'p:graphicFrame':
      el = graphicFramePassthrough(child, childAnchor, ctx)
      break
    case 'p:cxnSp':
      el = parseConnector(child, childAnchor, ctx)
      break
    default:
      return null
  }
  const nvId = groupChildNvId(child)
  if (el && nvId != null) el.nvId = nvId
  return el
}

function groupChildNvId(child: any): string | undefined {
  for (const key of ['p:nvSpPr', 'p:nvPicPr', 'p:nvGrpSpPr', 'p:nvGraphicFramePr', 'p:nvCxnSpPr']) {
    const id = child?.[key]?.['p:cNvPr']?.['@_id']
    if (id != null) return String(id)
  }
  return undefined
}

const GROUP_TAG_RE = /<!--[\s\S]*?-->|<\/?(?:[^<>"']|"[^"]*"|'[^']*')*>/g
const GROUP_NAME_RE = /^<\/?\s*([A-Za-z_][\w:.-]*)/

interface GroupChildSlice {
  name: string
  xml: string
  start: number
}

function sliceGroupChildren(xml: string): GroupChildSlice[] {
  const out: GroupChildSlice[] = []
  const tags = new Set<string>(GROUP_CHILD_TAGS)
  GROUP_TAG_RE.lastIndex = 0
  let depth = 0
  let start = -1
  let startName = ''
  let m: RegExpExecArray | null
  while ((m = GROUP_TAG_RE.exec(xml))) {
    const tag = m[0]
    if (tag.startsWith('<!--') || tag.startsWith('<![') || tag.startsWith('<?')) continue
    const closing = tag.startsWith('</')
    const self = !closing && tag.endsWith('/>')
    const name = GROUP_NAME_RE.exec(tag)?.[1] ?? ''
    if (closing) {
      depth--
      if (depth === 1 && startName) {
        out.push({ name: startName, xml: xml.slice(start, m.index + tag.length), start })
        startName = ''
      }
    } else if (self) {

      if (depth === 1 && tags.has(name)) out.push({ name, xml: tag, start: m.index })
    } else {

      if (depth === 1 && tags.has(name)) {
        start = m.index
        startName = name
      }
      depth++
    }
  }
  return out
}

export function sliceGroupChildXmls(grpXml: string): string[] {
  return sliceGroupChildren(grpXml).map((s) => s.xml)
}

function blipEmbedId(blip: any): string | undefined {
  return blip?.['@_r:embed'] || svgBlipEmbedId(blip)
}

function svgBlipEmbedId(blip: any): string | undefined {
  const exts = blip?.['a:extLst']?.['a:ext']
  for (const ext of Array.isArray(exts) ? exts : exts ? [exts] : []) {
    for (const [key, value] of Object.entries(ext as Record<string, any>)) {
      if (key === 'svgBlip' || key.endsWith(':svgBlip')) {
        const id = value?.['@_r:embed']
        if (id) return id
      }
    }
  }
  return undefined
}

function blipMediaRef(blip: any, embedId: string | undefined, ctx: ParseContext): string {
  const svgId = svgBlipEmbedId(blip)
  return (svgId && ctx.mediaRels?.get(svgId)) || (embedId && ctx.mediaRels?.get(embedId)) || ''
}

function parsePicture(
  node: any,
  anchor: ByteAnchor,
  ctx: ParseContext,
  rawXml?: string,
): PictureElement {
  const spPr = node['p:spPr'] ?? {}
  let transform = parseXfrm(spPr['a:xfrm'])

  const picPh = node['p:nvPicPr']?.['p:nvPr']?.['p:ph']
  if (picPh && lacksExt(spPr['a:xfrm'])) {
    const inherited = resolvePlaceholderTransform(
      ctx.layoutPlaceholders,
      ctx.masterPlaceholders,
      picPh['@_type'],
      picPh['@_idx'] != null ? String(picPh['@_idx']) : undefined,
    )
    if (inherited) transform = withInheritedExt(spPr['a:xfrm'], transform, inherited)
  }
  const blipFill = node['p:blipFill']
  const blip = blipFill?.['a:blip']
  const embedId = blipEmbedId(blip)
  const mediaRef = blipMediaRef(blip, embedId, ctx)
  const name = node['p:nvPicPr']?.['p:cNvPr']?.['@_name']
  const descr = node['p:nvPicPr']?.['p:cNvPr']?.['@_descr']
  const srcRect = parseSrcRect(blipFill?.['a:srcRect'])

  let picGeom = spPr['a:prstGeom']?.['@_prst']
  let picAdjust = parseAvLst(spPr['a:prstGeom']?.['a:avLst'])

  if (!picGeom && !spPr['a:custGeom'] && picPh) {
    const inheritedGeom = resolvePlaceholderPresetGeom(
      ctx.layoutPlaceholders,
      ctx.masterPlaceholders,
      picPh['@_type'],
      picPh['@_idx'] != null ? String(picPh['@_idx']) : undefined,
    )
    if (inheritedGeom) {
      picGeom = inheritedGeom.prst
      picAdjust = parseAvLst(inheritedGeom.avLstRaw)
    }
  }

  const customGeometry =
    spPr['a:custGeom'] != null
      ? parseCustGeom(rawXml || anchor.originalXml, transform.offset.cx, transform.offset.cy)
      : undefined
  const scene3d = parseScene3D(spPr, ctx)
  const softEdgeRad = spPr['a:effectLst']?.['a:softEdge']?.['@_rad']
  const alphaAmt = blip?.['a:alphaModFix']?.['@_amt']
  const opacity =
    alphaAmt != null ? Math.max(0, Math.min(1, parseInt(alphaAmt, 10) / 100000)) : undefined
  const stroke = parseStroke(spPr, ctx)
  const shadow = parseShadow(spPr, ctx)
  const glow = parseGlow(spPr, ctx)
  const reflection = parseReflection(spPr)

  const redact = readRedactLabel(spPr)

  const fill = parseFill(spPr, ctx)
  const duotone = parseDuotone(blip, ctx)
  const clrChange = parseClrChange(blip, ctx)
  const lum = parseLum(blip)
  const biLevel = parseBiLevel(blip)

  const nvPr = node['p:nvPicPr']?.['p:nvPr']
  const avNode = nvPr?.['a:videoFile'] ?? nvPr?.['a:audioFile']
  let media: PictureElement['media']
  if (avNode !== undefined) {
    const kind = nvPr?.['a:videoFile'] !== undefined ? ('video' as const) : ('audio' as const)
    const link = avNode?.['@_r:link']
    const rel = link ? ctx.avRels?.get(String(link)) : undefined
    media = {
      kind,
      ...(rel ? { target: rel.target, ...(rel.external ? { external: true } : {}) } : {}),
    }
  } else {
    const extRaw = nvPr?.['p:extLst']?.['p:ext']
    const exts = Array.isArray(extRaw) ? extRaw : extRaw ? [extRaw] : []
    const embed = exts.map((e: any) => e?.['p14:media']?.['@_r:embed']).find((v: any) => v != null)
    const rel = embed != null ? ctx.avRels?.get(String(embed)) : undefined
    if (rel) {
      const kind = /\.(mp3|wav|m4a|aac|ogg|flac|wma)$/i.test(rel.target) ? 'audio' : 'video'
      media = { kind, target: rel.target, ...(rel.external ? { external: true } : {}) }
    }
  }
  return {
    id: uid('pic'),
    type: 'picture',
    anchor,
    transform,
    name,
    ...(descr ? { descr } : {}),
    ...(redact ? { redact } : {}),
    mediaRef,
    ...(srcRect ? { srcRect } : {}),
    ...(blipFill && typeof blipFill === 'object' && 'a:tile' in blipFill ? { tile: true } : {}),
    ...(picGeom && picGeom !== 'rect'
      ? { presetGeometry: picGeom, ...(picAdjust ? { adjust: picAdjust } : {}) }
      : {}),
    ...(customGeometry ? { customGeometry } : {}),
    ...(scene3d ? { scene3d } : {}),
    ...(opacity != null && opacity < 1 ? { opacity } : {}),
    ...(softEdgeRad != null ? { softEdge: intOr(softEdgeRad, 0) } : {}),
    ...(media ? { media } : {}),
    ...(fill ? { fill } : {}),
    ...(duotone ? { duotone } : {}),
    ...(clrChange ? { clrChange } : {}),
    ...(lum ? { lum } : {}),
    ...(biLevel != null ? { biLevel } : {}),
    ...(stroke ? { stroke } : {}),
    ...(shadow ? { shadow } : {}),
    ...(glow ? { glow } : {}),
    ...(reflection ? { reflection } : {}),
  }
}

function parseSrcRect(sr: any): PictureElement['srcRect'] | undefined {
  if (!sr || typeof sr !== 'object') return undefined
  const f = (k: string) => intOr(sr[`@_${k}`], 0) / 100000
  const rect = { l: f('l'), t: f('t'), r: f('r'), b: f('b') }
  if (!rect.l && !rect.t && !rect.r && !rect.b) return undefined
  return rect
}

function parseChartUserLines(
  usXml: string,
  ctx: ParseContext,
): NonNullable<import('./chart').ChartModel['userLines']> {
  let doc: any
  try {
    doc = parser.parse(usXml)
  } catch {
    return []
  }
  const anchorsRaw = doc['c:userShapes']?.['cdr:relSizeAnchor']
  const anchors: any[] = Array.isArray(anchorsRaw) ? anchorsRaw : anchorsRaw ? [anchorsRaw] : []
  const out: NonNullable<import('./chart').ChartModel['userLines']> = []
  for (const a of anchors) {
    const spRaw = a?.['cdr:sp']
    const sp = Array.isArray(spRaw) ? spRaw[0] : spRaw
    const spPr = sp?.['cdr:spPr']
    const prst = spPr?.['a:prstGeom']?.['@_prst']
    if (prst !== 'line' && prst !== 'straightConnector1') continue
    const color = resolveColorNode(spPr?.['a:ln']?.['a:solidFill'], ctx)
    if (!color) continue
    const frac = (n: any) => {
      const v = parseFloat(String(n ?? ''))
      return Number.isFinite(v) ? v : 0
    }
    const w = parseInt(spPr?.['a:ln']?.['@_w'], 10)
    out.push({
      x1: frac(a?.['cdr:from']?.['cdr:x']),
      y1: frac(a?.['cdr:from']?.['cdr:y']),
      x2: frac(a?.['cdr:to']?.['cdr:x']),
      y2: frac(a?.['cdr:to']?.['cdr:y']),
      color,
      widthEmu: Number.isFinite(w) && w > 0 ? w : 9525,
    })
  }
  return out
}

function parseChartUserShapes(
  usXml: string,
  frame: Transform,
  anchor: ByteAnchor,
  ctx: ParseContext,
): TextElement[] {
  let doc: any
  try {
    doc = parser.parse(usXml)
  } catch {
    return []
  }
  const root = doc['c:userShapes']
  if (!root || !frame.offset.cx || !frame.offset.cy) return []
  const list = (k: string): any[] => {
    const raw = root[k]
    return Array.isArray(raw) ? raw : raw ? [raw] : []
  }
  const num = (n: any) => {
    const v = parseFloat(String(n ?? ''))
    return Number.isFinite(v) ? v : 0
  }
  const out: TextElement[] = []
  const build = (a: any, rect: { x: number; y: number; cx: number; cy: number }) => {
    const spRaw = a?.['cdr:sp']
    const sps: any[] = Array.isArray(spRaw) ? spRaw : spRaw ? [spRaw] : []
    for (const sp of sps) {
      const spPr = sp?.['cdr:spPr'] ?? {}
      const prst = spPr['a:prstGeom']?.['@_prst']
      if (prst === 'line' || prst === 'straightConnector1') continue
      if (rect.cx <= 0 || rect.cy <= 0) continue
      const xfrm = spPr['a:xfrm'] ?? {}
      const nv = sp?.['cdr:nvSpPr'] ?? {}
      const pNode = {
        'p:nvSpPr': {
          'p:cNvPr': nv['cdr:cNvPr'] ?? {},
          'p:cNvSpPr': nv['cdr:cNvSpPr'] ?? {},
          'p:nvPr': {},
        },
        'p:spPr': {
          ...spPr,
          'a:xfrm': {
            ...(xfrm['@_rot'] ? { '@_rot': xfrm['@_rot'] } : {}),
            ...(xfrm['@_flipH'] ? { '@_flipH': xfrm['@_flipH'] } : {}),
            ...(xfrm['@_flipV'] ? { '@_flipV': xfrm['@_flipV'] } : {}),
            'a:off': { '@_x': String(Math.round(rect.x)), '@_y': String(Math.round(rect.y)) },
            'a:ext': { '@_cx': String(Math.round(rect.cx)), '@_cy': String(Math.round(rect.cy)) },
          },
        },
        ...(sp?.['cdr:style'] ? { 'p:style': sp['cdr:style'] } : {}),
        ...(sp?.['cdr:txBody'] ? { 'p:txBody': sp['cdr:txBody'] } : {}),
      }
      const el = parseSpShape(pNode, anchor, ctx)
      if (el.type === 'text' || el.type === 'shape') out.push(el as TextElement)
    }
  }
  for (const a of list('cdr:relSizeAnchor')) {
    const fx = num(a?.['cdr:from']?.['cdr:x'])
    const fy = num(a?.['cdr:from']?.['cdr:y'])
    const tx = num(a?.['cdr:to']?.['cdr:x'])
    const ty = num(a?.['cdr:to']?.['cdr:y'])
    build(a, {
      x: frame.offset.x + fx * frame.offset.cx,
      y: frame.offset.y + fy * frame.offset.cy,
      cx: (tx - fx) * frame.offset.cx,
      cy: (ty - fy) * frame.offset.cy,
    })
  }
  for (const a of list('cdr:absSizeAnchor')) {
    const fx = num(a?.['cdr:from']?.['cdr:x'])
    const fy = num(a?.['cdr:from']?.['cdr:y'])
    build(a, {
      x: frame.offset.x + fx * frame.offset.cx,
      y: frame.offset.y + fy * frame.offset.cy,
      cx: num(a?.['cdr:ext']?.['@_cx']),
      cy: num(a?.['cdr:ext']?.['@_cy']),
    })
  }
  return out
}

function graphicFramePassthrough(node: any, anchor: ByteAnchor, ctx: ParseContext): SlideElement {
  const data = node['a:graphic']?.['a:graphicData']
  const uri: string = data?.['@_uri'] ?? ''

  if (uri.includes('/table') && data?.['a:tbl']) {
    const table = parseTable(node, data['a:tbl'], anchor, ctx)
    if (table) return table
  }

  if (uri.includes('/chartex')) {
    const rid = data?.['cx:chart']?.['@_r:id']
    const chartXml = rid ? ctx.chartXmls?.get(String(rid)) : undefined
    const ovXml = rid ? ctx.chartThemeOverrides?.get(String(rid)) : undefined
    const chartTheme = ovXml ? themeWithOverride(ctx.theme, ovXml) : ctx.theme
    const model = chartXml ? parseChartExXml(chartXml, chartTheme) : null
    if (model) {
      const cNvPr = node['p:nvGraphicFramePr']?.['p:cNvPr']
      return {
        id: uid('chart'),
        type: 'chart',
        anchor,
        transform: parseXfrm(node['p:xfrm']),
        name: cNvPr?.['@_name'],
        chart: model,
      } satisfies ChartElement
    }
  }

  if (uri.includes('/chart')) {
    const rid = data?.['c:chart']?.['@_r:id']
    const chartXml = rid ? ctx.chartXmls?.get(rid) : undefined
    const ovXml = rid ? ctx.chartThemeOverrides?.get(String(rid)) : undefined
    const chartTheme = ovXml ? themeWithOverride(ctx.theme, ovXml) : ctx.theme

    const chartFillCtx: ParseContext = {
      ...ctx,
      mediaRels: ctx.chartMediaRels?.get(String(rid)),
      theme: chartTheme,
    }
    const model = chartXml
      ? parseChartXml(chartXml, chartTheme, (spPr) => parseFill(spPr, chartFillCtx))
      : null
    if (model && ctx.chartStyleRels?.has(String(rid))) model.hasStylePart = true
    let userShapes: TextElement[] = []
    const frameXfrm = parseXfrm(node['p:xfrm'])
    if (model) {
      const usXml = rid ? ctx.chartUserShapes?.get(String(rid)) : undefined
      if (usXml) {
        const lines = parseChartUserLines(usXml, ctx)
        if (lines.length) model.userLines = lines
        userShapes = parseChartUserShapes(usXml, frameXfrm, anchor, ctx)
      }
    }
    if (model) {
      const cNvPr = node['p:nvGraphicFramePr']?.['p:cNvPr']
      const descr: string | undefined = cNvPr?.['@_descr'] || undefined
      return {
        id: uid('chart'),
        type: 'chart',
        anchor,
        transform: frameXfrm,
        name: cNvPr?.['@_name'],
        ...(descr ? { descr } : {}),
        chart: model,
        ...(userShapes.length ? { userShapes } : {}),
      } satisfies ChartElement
    }
  }
  let kind: PassthroughElement['kind'] = 'unknown'
  if (uri.includes('/table')) kind = 'table'
  else if (uri.includes('/chart')) kind = 'chart'
  else if (uri.includes('/diagram') || uri.includes('SmartArt')) kind = 'smartart'
  else if (uri.includes('/ole')) kind = 'ole'
  const transform = parseXfrm(node['p:xfrm'])
  const el: PassthroughElement = {
    id: uid('gf'),
    type: 'passthrough',
    anchor,
    transform,
    kind,
  }

  if (kind === 'smartart') {
    const dm = data?.['dgm:relIds']?.['@_r:dm']
    const drawingXml = dm ? ctx.diagramDrawings?.get(String(dm)) : undefined
    if (drawingXml) {

      const drawingRels = dm ? ctx.diagramMediaRels?.get(String(dm)) : undefined

      const csRel = data?.['dgm:relIds']?.['@_r:cs']
      const txColors = diagramTextColors(
        dm ? ctx.diagramDatas?.get(String(dm)) : undefined,
        csRel ? ctx.diagramColors?.get(String(csRel)) : undefined,
        ctx,
      )
      const shapes = parseDiagramDrawing(
        drawingXml,
        drawingRels ? { ...ctx, mediaRels: drawingRels } : ctx,
        txColors,
      )

      // fall through to the layout fallback instead of drawing one giant block
      const meaningful =
        shapes.length > 1 ||
        shapes.some((sh: any) =>
          sh.text?.paragraphs?.some((par: any) => par.runs?.some((r: any) => r.text?.trim())),
        )
      if (shapes.length && meaningful) el.previewShapes = shapes
    }
    if (!el.previewShapes?.length && transform) {

      const dataXml = dm ? ctx.diagramDatas?.get(String(dm)) : undefined
      if (dataXml) {
        const lo = data?.['dgm:relIds']?.['@_r:lo']
        const cs = data?.['dgm:relIds']?.['@_r:cs']
        const layoutXml = lo ? ctx.diagramLayouts?.get(String(lo)) : undefined
        const uniqueId = layoutXml
          ? /\buniqueId="([^"]+)"/.exec(layoutXml)?.[1]?.split('/').pop()
          : undefined
        const colorsXml = cs ? ctx.diagramColors?.get(String(cs)) : undefined
        const shapes = layoutDiagramFallback(
          dataXml,
          ctx,
          transform.offset.cx,
          transform.offset.cy,
          uniqueId,
          colorsXml,
          layoutXml,
        )
        if (shapes.length) el.previewShapes = shapes
      }
    }
  }

  if (kind === 'ole') {

    const pic = findDescendantPic(data)
    const hasBlip = pic?.['p:blipFill']?.['a:blip']?.['@_r:embed'] != null
    if (pic && hasBlip) el.previewPicture = parsePicture(pic, anchor, ctx)
    else if (transform) {
      const oleObj =
        data?.['p:oleObj'] ??
        data?.['mc:AlternateContent']?.['mc:Choice']?.['p:oleObj'] ??
        data?.['mc:AlternateContent']?.['mc:Fallback']?.['p:oleObj']
      const spid = oleObj?.['@_spid']
      const mediaRef = spid != null ? ctx.vmlPreviews?.get(String(spid)) : undefined
      if (mediaRef) {
        el.previewPicture = { id: uid('olepic'), type: 'picture', anchor, transform, mediaRef }
      }
    }
  }
  return el
}

function diagramTextColors(
  dataXml: string | undefined,
  colorsXml: string | undefined,
  ctx: ParseContext,
): Map<string, string> {
  const out = new Map<string, string>()
  if (!dataXml || !colorsXml) return out
  const lblColor = new Map<string, string>()
  for (const m of colorsXml.matchAll(/<dgm:styleLbl name="([^"]+)">([\s\S]*?)<\/dgm:styleLbl>/g)) {
    const lst = /<dgm:txFillClrLst[^>]*>([\s\S]*?)<\/dgm:txFillClrLst>/.exec(m[2]!)?.[1]
    if (!lst) continue
    const cm = /<a:schemeClr val="([^"]+)"|<a:srgbClr val="([^"]+)"/.exec(lst)
    if (!cm) continue
    const c = cm[1]
      ? resolveColorNode({ 'a:schemeClr': { '@_val': cm[1] } }, ctx)
      : '#' + String(cm[2]).toUpperCase()
    if (c) lblColor.set(m[1]!, c)
  }
  if (!lblColor.size) return out
  for (const m of dataXml.matchAll(/<dgm:pt modelId="([^"]+)" type="pres"[\s\S]*?<\/dgm:pt>/g)) {
    const lbl = /presStyleLbl="([^"]+)"/.exec(m[0])?.[1]
    const c = lbl ? lblColor.get(lbl) : undefined
    if (c) out.set(m[1]!, c)
  }
  return out
}

function parseDiagramDrawing(
  drawingXml: string,
  parentCtx: ParseContext,
  txColors?: Map<string, string>,
): SlideElement[] {

  const ctx: ParseContext = { ...parentCtx, defaultTextStyle: undefined }

  const xml = drawingXml
    .replace(/<(\/?)dsp:/g, '<$1p:')
    .replace(
      /<a:t(\s[^>]*)?>([^<]*\n[^<]*)<\/a:t>/g,
      (_m, attrs: string | undefined, t: string) =>
        `<a:t${attrs ?? ''}>${t.replace(/\r?\n/g, DGM_PARA_BREAK)}</a:t>`,
    )
  let doc: any
  try {
    doc = parser.parse(xml)
  } catch {
    return []
  }
  const spTree = doc['p:drawing']?.['p:spTree']
  if (!spTree) return []
  const spsRaw = spTree['p:sp']
  const sps: any[] = Array.isArray(spsRaw) ? spsRaw : spsRaw ? [spsRaw] : []
  const out: SlideElement[] = []
  for (let sp of sps) {

    const anchor: ByteAnchor = { spIndex: -1, originalXml: '', range: [0, 0] }

    const txC = txColors?.get(String(sp['@_modelId'] ?? ''))
    if (txC && sp['p:txBody']) {
      sp = {
        ...sp,
        'p:style': {
          ...(sp['p:style'] ?? {}),
          'a:fontRef': { '@_idx': 'minor', 'a:srgbClr': { '@_val': txC.replace('#', '') } },
        },
      }
    }

    const txXfrm = sp['p:txXfrm']
    const txBody = sp['p:txBody']
    if (txXfrm && typeof txXfrm === 'object' && txBody) {
      const shapeOnly = { ...sp }
      delete shapeOnly['p:txBody']
      const shapeEl = parseSpShape(shapeOnly, anchor, ctx)
      if (shapeEl.type !== 'passthrough') out.push(shapeEl)
      const spRot = parseInt(sp['p:spPr']?.['a:xfrm']?.['@_rot'] ?? '0', 10) || 0
      const txRot = parseInt(txXfrm['@_rot'] ?? '0', 10) || 0
      const textXfrm = { ...txXfrm, '@_rot': String(spRot + txRot) }

      const fontRef = sp['p:style']?.['a:fontRef']
      const textSp = {
        'p:nvSpPr': sp['p:nvSpPr'],
        'p:spPr': {
          'a:xfrm': textXfrm,
          'a:prstGeom': { '@_prst': 'rect' },
          'a:noFill': {},
          'a:ln': { 'a:noFill': {} },
        },
        ...(fontRef ? { 'p:style': { 'a:fontRef': fontRef } } : {}),
        'p:txBody': txBody,
      }
      const textEl = parseSpShape(textSp, anchor, ctx)
      if (textEl.type !== 'passthrough') out.push(textEl)
      continue
    }
    const el = parseSpShape(sp, anchor, ctx)
    if (el.type !== 'passthrough') out.push(el)
  }
  for (const el of out) if ('text' in el && el.text) splitDiagramParagraphs(el.text)
  return out
}

const DGM_PARA_BREAK = '\u2029'

function splitDiagramParagraphs(body: TextBody): void {
  if (!body.paragraphs.some((p) => p.runs.some((r) => r.text.includes(DGM_PARA_BREAK)))) return
  const out: Paragraph[] = []
  for (const p of body.paragraphs) {
    let cur: Paragraph = { ...p, runs: [] }
    for (const r of p.runs) {
      r.text.split(DGM_PARA_BREAK).forEach((part, i) => {
        if (i > 0) {
          out.push(cur)
          cur = { ...p, runs: [] }
        }
        if (part) cur.runs.push({ ...r, text: part })
      })
    }
    out.push(cur)
  }
  body.paragraphs = out
}

interface DgmTreeNode {
  id: string
  texts: string[]
  spPr?: any
  children: DgmTreeNode[]

  asst?: boolean

  hierBranch?: string

  sizePt?: number

  styleLbl?: string
  styleIdx?: number
}

const MAX_DGM_TREE_DEPTH = 256

function dgmBulletLines(node: DgmTreeNode, lvl = 1): Array<{ text: string; lvl: number }> {
  const out: Array<{ text: string; lvl: number }> = []
  for (const c of node.children) {
    for (const t of c.texts.length ? c.texts : ['']) if (t) out.push({ text: t, lvl })
    out.push(...dgmBulletLines(c, lvl + 1))
  }
  return out
}

function diagramLabelFills(
  colorsXml: string | undefined,
  ctx: ParseContext,
): Map<string, string[]> {
  const out = new Map<string, string[]>()
  if (!colorsXml) return out
  let doc: any
  try {
    doc = parser.parse(colorsXml)
  } catch {
    return out
  }
  const raw = doc?.['dgm:colorsDef']?.['dgm:styleLbl']
  const lbls: any[] = Array.isArray(raw) ? raw : raw ? [raw] : []
  for (const lbl of lbls) {
    const lst = lbl?.['dgm:fillClrLst']
    if (!lst || typeof lst !== 'object') continue
    const fills: string[] = []
    for (const tag of COLOR_NODE_TAGS) {
      const v = lst[tag]
      for (const c of Array.isArray(v) ? v : v ? [v] : []) {
        const hex = resolveColorNode({ [tag]: c }, ctx)
        if (hex) fills.push(hex.slice(0, 7))
      }
    }
    if (fills.length) out.set(String(lbl['@_name']), fills)
  }
  return out
}

function dgmSp(
  box: { x: number; y: number; cx: number; cy: number },
  fill: string | { spPr: any },
  lines: Array<{ text: string; lvl: number; sizePt: number; bold?: boolean }>,
  opts: {
    prst?: string
    textColor?: string
    align?: 'l' | 'ctr'
    anchor?: 't' | 'ctr'
    stroke?: string
    noFill?: boolean
    adj?: number

    adjs?: Array<{ name: string; val: number }>

    rot?: number
  } = {},
): any {
  const fillNode = opts.noFill
    ? { 'a:noFill': {} }
    : typeof fill === 'string'
      ? { 'a:solidFill': { 'a:srgbClr': { '@_val': fill.replace('#', '') } } }
      : { 'a:solidFill': fill.spPr?.['a:solidFill'] }
  return {
    'p:spPr': {
      'a:xfrm': {
        ...(opts.rot ? { '@_rot': String(opts.rot) } : {}),
        'a:off': { '@_x': String(Math.round(box.x)), '@_y': String(Math.round(box.y)) },
        'a:ext': { '@_cx': String(Math.round(box.cx)), '@_cy': String(Math.round(box.cy)) },
      },
      'a:prstGeom': {
        '@_prst': opts.prst ?? 'rect',
        ...(opts.adjs?.length
          ? {
              'a:avLst': {
                'a:gd': opts.adjs.map((a) => ({
                  '@_name': a.name,
                  '@_fmla': 'val ' + Math.round(a.val),
                })),
              },
            }
          : opts.adj != null
            ? {
                'a:avLst': { 'a:gd': { '@_name': 'adj', '@_fmla': 'val ' + Math.round(opts.adj) } },
              }
            : {}),
      },
      ...fillNode,
      ...(opts.stroke
        ? {
            'a:ln': {
              '@_w': '9525',
              'a:solidFill': { 'a:srgbClr': { '@_val': opts.stroke.replace('#', '') } },
            },
          }
        : {}),
    },
    ...(lines.length
      ? {
          'p:txBody': {
            'a:bodyPr': { '@_anchor': opts.anchor ?? 'ctr' },
            'a:p': lines.map((l) => ({
              'a:pPr': {
                '@_algn': opts.align ?? 'ctr',
                ...(l.lvl > 0
                  ? {
                      '@_marL': String(228600 * l.lvl),
                      '@_indent': '-114300',
                      'a:buChar': { '@_char': '\u2022' },
                    }
                  : { 'a:buNone': {} }),
              },
              'a:r': {
                'a:rPr': {
                  '@_sz': String(Math.round(l.sizePt * 100)),
                  ...(l.bold ? { '@_b': '1' } : {}),
                  'a:solidFill': {
                    'a:srgbClr': { '@_val': (opts.textColor ?? '#FFFFFF').replace('#', '') },
                  },
                },
                'a:t': l.text,
              },
            })),
          },
        }
      : {}),
  }
}

function dgmTint(hex: string, pct: number): string {
  const h = hex.replace('#', '')
  const mix = (i: number) =>
    Math.round(255 * (1 - pct) + parseInt(h.slice(i, i + 2), 16) * pct)
      .toString(16)
      .toUpperCase()
      .padStart(2, '0')
  return '#' + mix(0) + mix(2) + mix(4)
}

export function layoutDiagramFallback(
  dataXml: string,
  ctx: ParseContext,
  frameCx: number,
  frameCy: number,
  layoutId?: string,
  colorsXml?: string,
  layoutXml?: string,
): SlideElement[] {
  let doc: any
  try {
    doc = parser.parse(dataXml)
  } catch {
    return []
  }
  const model = doc['dgm:dataModel']
  const ptsRaw = model?.['dgm:ptLst']?.['dgm:pt']
  const pts: any[] = Array.isArray(ptsRaw) ? ptsRaw : ptsRaw ? [ptsRaw] : []
  const cxnsRaw = model?.['dgm:cxnLst']?.['dgm:cxn']
  const cxns: any[] = Array.isArray(cxnsRaw) ? cxnsRaw : cxnsRaw ? [cxnsRaw] : []
  const docId = pts.find((p) => p?.['@_type'] === 'doc')?.['@_modelId']
  if (docId == null) return []

  const nodePts = new Map(
    pts
      .filter((p) => p?.['@_type'] == null || p?.['@_type'] === 'node' || p?.['@_type'] === 'asst')
      .map((p) => [String(p['@_modelId']), p]),
  )

  const presPts = new Map(
    pts.filter((p) => p?.['@_type'] === 'pres').map((p) => [String(p['@_modelId']), p]),
  )
  const hierBranchOf = new Map<string, string>()

  const styleOf = new Map<string, { lbl: string; idx: number }>()
  for (const pres of presPts.values()) {
    const prSet = pres?.['dgm:prSet']
    const hb = prSet?.['dgm:presLayoutVars']?.['dgm:hierBranch']?.['@_val']
    const assoc = prSet?.['@_presAssocID']
    if (hb && hb !== 'init' && assoc && !hierBranchOf.has(String(assoc)))
      hierBranchOf.set(String(assoc), String(hb))
    const lbl = prSet?.['@_presStyleLbl']
    if (assoc && lbl && /^node\d/.test(String(lbl)) && !styleOf.has(String(assoc)))
      styleOf.set(String(assoc), {
        lbl: String(lbl),
        idx: parseInt(prSet['@_presStyleIdx'], 10) || 0,
      })
  }
  const bySrc = new Map<string, any[]>()
  for (const c of cxns) {
    const t = c?.['@_type']
    if (t != null && t !== 'parOf') continue
    if (!nodePts.has(String(c['@_destId']))) continue
    const k = String(c['@_srcId'])
    if (!bySrc.has(k)) bySrc.set(k, [])
    bySrc.get(k)!.push(c)
  }
  for (const arr of bySrc.values())
    arr.sort((a, b) => (parseInt(a['@_srcOrd'], 10) || 0) - (parseInt(b['@_srcOrd'], 10) || 0))
  const seen = new Set<string>()
  const build = (id: string, depth = 0): DgmTreeNode[] =>
    (bySrc.get(id) ?? [])
      .map((c) => String(c['@_destId']))
      .filter((d) => !seen.has(d) && (seen.add(d), true))
      .map((d) => {
        const pt = nodePts.get(d)
        const sizePt = collectDgmRunSize(pt)
        const style = styleOf.get(d)
        return {
          id: d,
          texts: collectDgmTexts(pt),
          ...(sizePt ? { sizePt } : {}),
          ...(style ? { styleLbl: style.lbl, styleIdx: style.idx } : {}),
          ...(pt?.['dgm:spPr']?.['a:solidFill'] ? { spPr: pt['dgm:spPr'] } : {}),
          ...(pt?.['@_type'] === 'asst' ? { asst: true } : {}),
          ...(hierBranchOf.has(d) ? { hierBranch: hierBranchOf.get(d) } : {}),
          children: depth < MAX_DGM_TREE_DEPTH ? build(d, depth + 1) : [],
        }
      })
  const roots = build(String(docId))
  if (!roots.length) return []

  const labelFills = diagramLabelFills(colorsXml, ctx)

  const colors = labelFills.get('node1') ??
    labelFills.get('node0') ?? [
      resolveColorNode({ 'a:schemeClr': { '@_val': 'accent1' } }, ctx) ?? '#4472C4',
    ]
  const colorOf = (node: DgmTreeNode, i: number): string | { spPr: any } => {
    if (node.spPr) return { spPr: node.spPr }
    const slot = node.styleLbl ? labelFills.get(node.styleLbl) : undefined
    return slot ? slot[(node.styleIdx ?? 0) % slot.length]! : colors[i % colors.length]!
  }
  const hasHierarchy = roots.some((r) => r.children.length)
  const sps: any[] = []

  const fitSize = (boxCyEmu: number, nLines: number, cap = 26) => {
    const boxPt = boxCyEmu / 12700
    return Math.max(8, Math.min(cap, (boxPt * 0.82) / Math.max(nLines, 1) / 1.35))
  }

  const fitSizeW = (boxCyEmu: number, boxCxEmu: number, texts: string[], cap = 26) => {
    let s = fitSize(boxCyEmu, Math.max(texts.length, 1), cap)
    const boxWPt = (boxCxEmu / 12700) * 0.92
    const boxHPt = (boxCyEmu / 12700) * 0.9
    const longest = Math.max(0, ...texts.flatMap((t) => t.split(/\s+/).map((w) => w.length)))
    if (longest) s = Math.min(s, boxWPt / (longest * 0.62))
    for (let i = 0; i < 3; i++) {
      const lines = texts.reduce(
        (acc, t) => acc + Math.max(1, Math.ceil((t.length * 0.62 * s) / boxWPt)),
        0,
      )
      const need = lines * 1.35 * s
      if (need <= boxHPt) break
      s *= Math.sqrt(boxHPt / need)
    }
    return Math.max(6, s)
  }
  const byLayout =
    layoutId === 'cycle4'
      ? 'cycleMatrix'
      : layoutId != null && /^arrow5/.test(layoutId)
        ? 'arrowRing'
        : layoutId != null && /^hProcess3(#|$)/.test(layoutId)
          ? 'ruleArrow'
          : layoutId === 'hList1' || layoutId === 'hList2'
            ? 'columns'
            : layoutId === 'hList3'
              ? 'tableList'
              : layoutId != null && /^pList/.test(layoutId)
                ? 'pictureList'
                : layoutId != null && /^list/.test(layoutId)
                  ? 'boxList'
                  : layoutId === 'vList5' || (layoutId != null && /^Bracket/.test(layoutId))
                    ? 'sideList'
                    : layoutId === 'vProcess5'
                      ? 'stepped'
                      : layoutId != null && /^(vList|vProcess)/.test(layoutId)
                        ? 'stacked'
                        : layoutId != null && /^bList/.test(layoutId)
                          ? 'cards'
                          : layoutId != null && /^process4(#|$)/.test(layoutId)
                            ? 'arrowBands'
                            : layoutId != null && /^(process|hProcess|bProcess)/.test(layoutId)
                              ? 'procCards'
                              : layoutId != null && /^lProcess/.test(layoutId)
                                ? 'colProcess'
                                : layoutId != null && /^equation/.test(layoutId)
                                  ? 'equation'
                                  : layoutId != null && /^pyramid/.test(layoutId)
                                    ? 'pyramid'
                                    : layoutId != null && /^Picture/.test(layoutId)
                                      ? 'strips'
                                      : layoutId === 'chevron2'
                                        ? 'chevronList'
                                        : layoutId != null && /^chevron/.test(layoutId)
                                          ? 'chevronRow'
                                          : layoutId != null &&
                                              /^(cycle[127]|radial)/.test(layoutId)
                                            ? 'cycle'
                                            : layoutId != null && /orgchart/i.test(layoutId)
                                              ? 'orgChart'
                                              : layoutId != null && /^hierarchy/.test(layoutId)
                                                ? 'hierarchy'
                                                : 'blocks'
  const family = byLayout === 'blocks' && !hasHierarchy ? 'flatGrid' : byLayout

  if (family === 'flatGrid') {

    const n = roots.length
    const GAP = 0.115
    const ASPECT = 0.6
    const availCy = frameCy * 0.98
    let cols = 1
    let best = 0
    for (let c = 1; c <= n; c++) {
      const r = Math.ceil(n / c)
      const w = Math.min(frameCx / (c + (c - 1) * GAP), availCy / (r * ASPECT + (r - 1) * GAP))
      if (w > best) {
        best = w
        cols = c
      }
    }
    const rows = Math.ceil(n / cols)
    const bw = best
    const bh = bw * ASPECT
    const gap = bw * GAP
    const gridW = cols * bw + (cols - 1) * gap
    const gridH = rows * bh + (rows - 1) * gap

    const xOff = (frameCx - gridW) / 2
    const yOff = (frameCy - gridH) / 2
    roots.forEach((node, i) => {
      const row = Math.floor(i / cols)
      const inRow = row === rows - 1 ? n - (rows - 1) * cols : cols
      const col = i - row * cols
      const rowW = inRow * bw + (inRow - 1) * gap
      const x = xOff + (gridW - rowW) / 2 + col * (bw + gap)
      const y = yOff + row * (bh + gap)

      const t = fitSizeW(bh * 0.5, bw, node.texts)
      sps.push(
        dgmSp(
          { x, y, cx: bw, cy: bh },
          colorOf(node, i),
          node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
        ),
      )
    })
  } else if (family === 'equation') {

    const n = roots.length
    const OP = 0.42
    const d = Math.min(frameCy * 0.92, frameCx / (n + (n - 1) * OP))
    const opW = d * OP
    const totalW = n * d + (n - 1) * opW
    const x0 = (frameCx - totalW) / 2
    const yC = (frameCy - d) / 2
    const opColor = typeof colors[0] === 'string' ? colors[0] : '#4472C4'
    roots.forEach((node, i) => {
      const x = x0 + i * (d + opW)
      sps.push(
        dgmSp(
          { x, y: yC, cx: d, cy: d },
          colorOf(node, i),
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSizeW(d * 0.72, d * 0.78, node.texts),
          })),
          { prst: 'ellipse' },
        ),
      )
      if (i < n - 1) {
        const g = d * 0.3
        sps.push(
          dgmSp(
            { x: x + d + (opW - g) / 2, y: yC + (d - g) / 2, cx: g, cy: g },
            dgmTint(opColor, 0.25),
            [],
            { prst: i === n - 2 ? 'mathEqual' : 'mathPlus' },
          ),
        )
      }
    })
  } else if (family === 'colProcess') {

    const n = roots.length
    const gap = frameCx * 0.045
    const cw = (frameCx - gap * (n - 1)) / n
    const kMax = Math.max(...roots.map((r) => r.children.length), 1)

    const usedCy = frameCy * 0.78
    const yTop = (frameCy - usedCy) * 0.55
    const bh = usedCy / (1 + 1.48 * kMax)
    const vGap = bh * 0.48
    roots.forEach((node, i) => {
      const x = i * (cw + gap)
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : undefined
      if (!roots.some((r) => r.children.length)) {

        const pw = Math.min(cw, frameCy * 1.5)
        const pt = fitSizeW(frameCy * 0.25, pw, node.texts, 22)
        sps.push(
          dgmSp(
            { x: x + (cw - pw) / 2, y: frameCy * 0.06, cx: pw, cy: frameCy * 0.88 },
            baseHex ? dgmTint(baseHex, 0.22) : base,
            node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: pt })),
            { textColor: '#000000', anchor: 't', prst: 'roundRect', adj: 10000 },
          ),
        )
        return
      }
      const t = fitSizeW(bh * 0.9, cw, node.texts, 26)
      sps.push(
        dgmSp(
          { x, y: yTop, cx: cw, cy: bh },
          base,
          node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
        ),
      )
      node.children.forEach((kid, k) => {
        const y = yTop + bh + k * (vGap + bh)
        const dotD = bh * 0.14
        sps.push(
          dgmSp(
            { x: x + cw / 2 - dotD / 2, y: y + vGap / 2 - dotD / 2, cx: dotD, cy: dotD },
            base,
            [],
            { prst: 'ellipse' },
          ),
        )
        const kt = fitSizeW(bh * 0.7, cw, kid.texts, 17)
        sps.push(
          dgmSp(
            { x, y: y + vGap, cx: cw, cy: bh },
            baseHex ? dgmTint(baseHex, 0.25) : base,
            kid.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: kt })),
            { textColor: '#404040', prst: 'roundRect', adj: 8000 },
          ),
        )
      })
    })
  } else if (family === 'columns') {

    const n = roots.length
    const gap = frameCy * 0.055
    const availCy = frameCy * 0.92
    const y0 = frameCy * 0.04
    const cw = Math.min((frameCx - gap * (n - 1)) / n, availCy * 0.52)
    const x0 = (frameCx - (cw * n + gap * (n - 1))) / 2
    const headCy = availCy * 0.18
    roots.forEach((node, i) => {
      const x = x0 + i * (cw + gap)
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : undefined
      const t = fitSize(headCy, Math.max(node.texts.length, 1), 20)
      sps.push(
        dgmSp(
          { x, y: y0, cx: cw, cy: headCy },
          base,
          node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
        ),
      )
      const bullets = dgmBulletLines(node)
      const bodyCy = availCy - headCy - frameCy * 0.01
      const b = fitSize(bodyCy, Math.max(bullets.length, 1), 16)
      sps.push(
        dgmSp(
          { x, y: y0 + headCy + frameCy * 0.01, cx: cw, cy: bodyCy },
          baseHex ? dgmTint(baseHex, 0.2) : base,
          bullets.map((l) => ({ text: l.text, lvl: l.lvl, sizePt: b })),
          { textColor: '#333333', align: 'l', anchor: 't' },
        ),
      )
    })
  } else if (family === 'tableList') {

    const parent = roots[0]!
    const headCy = frameCy * 0.28
    sps.push(
      dgmSp(
        { x: 0, y: 0, cx: frameCx, cy: headCy },
        colorOf(parent, 0),
        parent.texts.map((t) => ({
          text: t,
          lvl: 0,
          sizePt: fitSize(headCy, Math.max(parent.texts.length, 1)),
        })),
      ),
    )
    const kids = parent.children.length ? parent.children : roots.slice(1)
    const n = Math.max(kids.length, 1)
    const gap = frameCx * 0.012
    const cw = (frameCx - gap * (n - 1)) / n
    kids.forEach((k, i) => {
      sps.push(
        dgmSp(
          { x: i * (cw + gap), y: headCy + frameCy * 0.012, cx: cw, cy: frameCy * 0.62 },
          colorOf(k, i + 1),
          k.texts.map((t) => ({
            text: t,
            lvl: 0,
            sizePt: fitSize(frameCy * 0.62, Math.max(k.texts.length, 1)),
          })),
        ),
      )
    })
    sps.push(
      dgmSp({ x: 0, y: frameCy * 0.945, cx: frameCx, cy: frameCy * 0.055 }, colorOf(parent, 0), []),
    )
  } else if (family === 'stacked') {

    const n = roots.length
    const gap = frameCy * 0.06
    const bh = (frameCy - gap * (n - 1)) / n
    roots.forEach((node, i) => {
      const bullets = dgmBulletLines(node)
      const nLines = node.texts.length + bullets.length
      const t = fitSize(bh, Math.max(nLines, 1))
      const lines = [
        ...node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t, bold: true })),
        ...bullets.map((l) => ({ text: l.text, lvl: l.lvl, sizePt: t * 0.8 })),
      ]
      sps.push(
        dgmSp({ x: 0, y: i * (bh + gap), cx: frameCx, cy: bh }, colorOf(node, i), lines, {
          prst: 'roundRect',
          align: 'l',
          anchor: 'ctr',
        }),
      )
    })
  } else if (family === 'hierarchy') {

    const n = roots.length
    const gap = frameCx * 0.03
    const colW = (frameCx - gap * (n - 1)) / n
    const parentCy = frameCy * 0.42
    const childCy = frameCy * 0.48
    roots.forEach((node, i) => {
      const x = i * (colW + gap)
      sps.push(
        dgmSp(
          { x: x + colW * 0.06, y: 0, cx: colW * 0.88, cy: parentCy },
          colorOf(node, i),
          node.texts.map((t) => ({
            text: t,
            lvl: 0,
            sizePt: fitSize(parentCy, Math.max(node.texts.length, 1)),
          })),
          { prst: 'roundRect' },
        ),
      )
      const kids = node.children
      if (!kids.length) return
      const kgap = colW * 0.04
      const kw = (colW - kgap * (kids.length - 1)) / kids.length
      kids.forEach((k, j) => {
        sps.push(
          dgmSp(
            { x: x + j * (kw + kgap), y: frameCy - childCy, cx: kw, cy: childCy },
            colorOf(k, i),
            k.texts.map((t) => ({
              text: t,
              lvl: 0,
              sizePt: fitSize(childCy, Math.max(k.texts.length, 1), 20),
            })),
            { prst: 'roundRect' },
          ),
        )
      })
    })
  } else if (family === 'sideList') {

    const n = roots.length
    const gap = frameCy * 0.045
    const ih = Math.min((frameCy * 0.98 - gap * (n - 1)) / n, frameCy * 0.2)
    roots.forEach((node, i) => {
      const y = frameCy * 0.02 + i * (ih + gap)
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : undefined
      const bullets = dgmBulletLines(node)
      if (bullets.length) {
        sps.push(
          dgmSp(
            { x: frameCx * 0.2, y, cx: frameCx * 0.38, cy: ih },
            baseHex ? dgmTint(baseHex, 0.16) : base,
            bullets.map((l) => ({
              text: l.text,
              lvl: l.lvl,
              sizePt: fitSize(ih, Math.max(bullets.length, 1), 15),
            })),
            { textColor: '#333333', align: 'l' },
          ),
        )
      }
      sps.push(
        dgmSp(
          { x: 0, y, cx: frameCx * 0.205, cy: ih },
          base,
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(ih, Math.max(node.texts.length, 1), 20),
          })),
          { prst: 'roundRect' },
        ),
      )
    })
  } else if (family === 'stepped') {

    const n = roots.length
    const gapY = frameCy * 0.055
    const bh = (frameCy - gapY * (n - 1)) / n
    const bw = frameCx * 0.62
    const stepX = n > 1 ? (frameCx - bw) / (n - 1) : 0
    roots.forEach((node, i) => {
      const x = i * stepX
      const y = i * (bh + gapY)
      const texts = [...node.texts, ...dgmBulletLines(node).map((l) => l.text)]
      const t = fitSizeW(bh, bw, texts, 16)
      sps.push(
        dgmSp(
          { x, y, cx: bw, cy: bh },
          colorOf(node, i),
          texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
          { align: 'l' },
        ),
      )
      if (i < n - 1) {
        const ah = gapY * 0.95
        const aw = ah * 1.1
        const base = colorOf(node, i)
        sps.push(
          dgmSp(
            { x: x + bw * 0.78 - aw / 2, y: y + bh + gapY * 0.025, cx: aw, cy: ah },
            typeof base === 'string' ? dgmTint(base, 0.45) : '#BFBFBF',
            [],
            { prst: 'downArrow' },
          ),
        )
      }
    })
  } else if (family === 'chevronList') {

    const n = roots.length
    const gap = frameCy * 0.045
    const ih = (frameCy - gap * (n - 1)) / n
    const chW = Math.min(frameCx * 0.16, ih * 0.75)
    roots.forEach((node, i) => {
      const y = i * (ih + gap)
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : undefined

      sps.push(
        dgmSp({ x: chW / 2 - ih / 2, y: y + ih / 2 - chW / 2, cx: ih, cy: chW }, base, [], {
          prst: 'chevron',
          rot: 5400000,
        }),
      )

      const t = fitSizeW(ih * 0.9, chW * 0.85, node.texts, 13)
      sps.push(
        dgmSp(
          { x: 0, y, cx: chW, cy: ih },
          '#FFFFFF',
          node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
          { noFill: true },
        ),
      )
      const bullets = dgmBulletLines(node)
      const b = fitSizeW(
        ih * 0.92,
        (frameCx - chW * 1.2) * 0.94,
        bullets.map((l) => l.text),
        13,
      )
      sps.push(
        dgmSp(
          { x: chW * 1.2, y, cx: frameCx - chW * 1.2, cy: ih },
          '#FFFFFF',
          bullets.map((l) => ({ text: l.text, lvl: l.lvl, sizePt: b })),
          {
            prst: 'roundRect',
            textColor: '#333333',
            align: 'l',
            stroke: baseHex ?? '#999999',
            adj: 10000,
          },
        ),
      )
    })
  } else if (family === 'chevronRow') {

    const flat = roots.flatMap((r) => [r, ...r.children])
    const n = flat.length
    const overlap = 0.18
    const ch = Math.min(frameCy * 0.34, (frameCx / (n - (n - 1) * overlap)) * 0.42)
    const cw = ch / 0.42
    const step = cw * (1 - overlap)
    const rowW = cw + step * (n - 1)
    const x0 = (frameCx - rowW) / 2
    const y = (frameCy - ch) / 2
    flat.forEach((node, i) => {
      sps.push(
        dgmSp(
          { x: x0 + i * step, y, cx: cw, cy: ch },
          colorOf(node, i),
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(ch, Math.max(node.texts.length, 1), 20),
          })),
          { prst: 'chevron' },
        ),
      )
    })
  } else if (family === 'arrowRing') {

    const n = Math.max(roots.length, 1)
    const R = Math.min(frameCx, frameCy) / 2
    const bh = R * Math.min(0.98, 4.66 / n)
    const aspect = Math.min(1.8, Math.max(0.8, 0.885 + (n - 3) * 0.055))
    const bw = bh * aspect
    const rc = R - bh / 2
    const cxr = frameCx / 2
    const cyr = frameCy / 2
    const sizePt = Math.max(5, Math.min(20, 2 + (bh / 12700) * 0.08))
    roots.forEach((node, i) => {
      const ang = -Math.PI / 2 + (i * 2 * Math.PI) / n
      const x = cxr + Math.cos(ang) * rc
      const y = cyr + Math.sin(ang) * rc
      sps.push(
        dgmSp(
          { x: x - bw / 2, y: y - bh / 2, cx: bw, cy: bh },
          colorOf(node, i),
          node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt })),
          {
            prst: 'downArrow',

            adjs: [
              { name: 'adj1', val: 50000 },
              { name: 'adj2', val: 32000 },
            ],
            rot: Math.round(((ang * 180) / Math.PI + 90) * 60000),
          },
        ),
      )
    })
  } else if (family === 'cycleMatrix') {

    const nodes = roots.slice(0, 4)
    const cxr = frameCx / 2
    const cyr = frameCy / 2
    const R = frameCy * 0.44
    const gap = frameCy * 0.015
    const bw = frameCx * 0.333
    const bh = frameCy * 0.316
    const bx = frameCx * 0.064
    const quads = [
      { a1: 10800000, dx: -1, dy: -1, bxy: { x: bx, y: 0 } },
      { a1: 16200000, dx: 1, dy: -1, bxy: { x: frameCx - bx - bw, y: 0 } },
      { a1: 0, dx: 1, dy: 1, bxy: { x: frameCx - bx - bw, y: frameCy - bh } },
      { a1: 5400000, dx: -1, dy: 1, bxy: { x: bx, y: frameCy - bh } },
    ]
    const labelPt = Math.max(10, Math.min(24, (R / 12700) * 0.115))

    nodes.forEach((node, i) => {
      const q = quads[i]!
      const bullets = dgmBulletLines(node)
      const strokeColor = node.spPr
        ? (resolveColorNode(node.spPr['a:solidFill'], ctx) ?? colors[0]!)
        : colors[0]!
      sps.push(
        dgmSp(
          { x: q.bxy.x, y: q.bxy.y, cx: bw, cy: bh },
          '#FFFFFF',
          bullets.map((b) => ({
            text: b.text,
            lvl: b.lvl,
            sizePt: Math.max(8, Math.min(12, labelPt * 0.45)),
          })),
          {
            prst: 'roundRect',
            adj: 9000,
            stroke: strokeColor,
            align: 'l',
            anchor: 't',
            textColor: '#000000',
          },
        ),
      )
    })
    nodes.forEach((node, i) => {
      const q = quads[i]!
      const fill: string | { spPr: any } = node.spPr ? { spPr: node.spPr } : colors[0]!
      const wcx = cxr + q.dx * gap
      const wcy = cyr + q.dy * gap
      sps.push(
        dgmSp({ x: wcx - R, y: wcy - R, cx: 2 * R, cy: 2 * R }, fill, [], {
          prst: 'pie',
          adjs: [
            { name: 'adj1', val: q.a1 },
            { name: 'adj2', val: q.a1 + 5400000 },
          ],
        }),
      )

      const lw = R * 0.9
      const lh = labelPt * 12700 * 1.6
      sps.push(
        dgmSp(
          {
            x: wcx + q.dx * R * 0.5 - lw / 2,
            y: wcy + q.dy * R * 0.5 - lh / 2,
            cx: lw,
            cy: lh,
          },
          '#FFFFFF',
          node.texts.filter(Boolean).map((t) => ({ text: t, lvl: 0, sizePt: labelPt })),
          { noFill: true },
        ),
      )
    })

    const r0 = frameCy * 0.07
    sps.push(
      dgmSp({ x: cxr - r0, y: cyr - r0, cx: 2 * r0, cy: 2 * r0 }, '#FFFFFF', [], {
        prst: 'donut',
        adj: 28000,
      }),
    )
  } else if (family === 'cycle') {

    const central = layoutId != null && /^radial/.test(layoutId)
    const ring = central ? (roots[0]!.children.length ? roots[0]!.children : roots.slice(1)) : roots
    const n = Math.max(ring.length, 1)
    const cxr = frameCx / 2
    const cyr = frameCy / 2
    if (central) {
      const minDim = Math.min(frameCx, frameCy)
      const R = minDim * 0.28
      const r = minDim * 0.17
      const base = colors[0] ?? '#4472C4'
      const light = dgmTint(base, 0.45)
      const circle = (node: DgmTreeNode, cx0: number, cy0: number, rad: number, cap: number) =>
        dgmSp(
          { x: cx0 - rad, y: cy0 - rad, cx: rad * 2, cy: rad * 2 },
          light,
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(rad * 2, Math.max(node.texts.length, 1) * 1.6, cap),
          })),
          { prst: 'ellipse', textColor: '#333333' },
        )
      ring.forEach((node, i) => {
        const ang = -Math.PI / 2 + (i * 2 * Math.PI) / n
        sps.push(
          circle(
            node,
            cxr + Math.cos(ang) * (R + r * 0.82),
            cyr + Math.sin(ang) * (R + r * 0.82),
            r,
            20,
          ),
        )
      })
      sps.push(circle(roots[0]!, cxr, cyr, R, 26))
    } else {
      const bw = Math.min(frameCx / 3.6, frameCy / 2.6)
      const bh = bw * 0.6
      const rx = frameCx / 2 - bw / 2
      const ry = frameCy / 2 - bh / 2
      ring.forEach((node, i) => {
        const ang = -Math.PI / 2 + (i * 2 * Math.PI) / n
        const x = cxr + Math.cos(ang) * rx
        const y = cyr + Math.sin(ang) * ry
        sps.push(
          dgmSp(
            { x: x - bw / 2, y: y - bh / 2, cx: bw, cy: bh },
            colorOf(node, i),
            node.texts.map((tx) => ({
              text: tx,
              lvl: 0,
              sizePt: fitSize(bh, Math.max(node.texts.length, 1), 18),
            })),
            { prst: 'roundRect' },
          ),
        )
      })
    }
  } else if (family === 'orgChart') {

    const cons = parseHierConstraints(layoutXml)
    const geo = layoutHierTree(roots, cons, frameCx, frameCy)
    if (geo) {
      const lineW = Math.max(frameCx * 0.0012, 9525)
      const lineColor = typeof colors[0] === 'string' ? colors[0]! : '#4472C4'

      const withText = geo.boxes.filter((b) => b.node.texts.length)
      const sizePt = withText.length
        ? Math.min(...withText.map((b) => fitSizeW(b.h, b.w, b.node.texts, cons.fontMax)))
        : cons.fontMax
      for (const ln of geo.lines)
        sps.push(
          dgmSp(
            { x: ln.x - lineW / 2, y: ln.y - lineW / 2, cx: ln.cx + lineW, cy: ln.cy + lineW },
            lineColor,
            [],
          ),
        )
      for (const b of geo.boxes)
        sps.push(
          dgmSp(
            { x: b.x, y: b.y, cx: b.w, cy: b.h },
            colorOf(b.node as DgmTreeNode, 0),
            b.node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt })),
          ),
        )
    }
  } else if (family === 'cards') {

    const n = roots.length
    const GAP = 0.14
    const ASPECT = 1.05
    const availCy = frameCy * 0.96
    let cols = 1
    let best = 0
    for (let c = 1; c <= n; c++) {
      const r = Math.ceil(n / c)
      const w = Math.min(frameCx / (c + (c - 1) * GAP), availCy / (r * ASPECT + (r - 1) * GAP))
      if (w > best) {
        best = w
        cols = c
      }
    }
    const rows = Math.ceil(n / cols)
    const bw = best
    const bh = bw * ASPECT
    const gap = bw * GAP
    const gridW = cols * bw + (cols - 1) * gap
    const gridH = rows * bh + (rows - 1) * gap
    const y00 = (frameCy - gridH) / 2
    roots.forEach((node, i) => {
      const row = Math.floor(i / cols)
      const col = i - row * cols
      const x = (frameCx - gridW) / 2 + col * (bw + gap)
      const y = y00 + row * (bh + gap)
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : '#4472C4'
      const bullets = dgmBulletLines(node)
      const footCy = bh * 0.28
      sps.push(
        dgmSp(
          { x, y, cx: bw, cy: bh - footCy },
          base,
          bullets.map((l) => ({
            text: l.text,
            lvl: l.lvl,
            sizePt: fitSize(bh - footCy, Math.max(bullets.length, 1) * 2, 14),
          })),
          { textColor: '#333333', align: 'l', anchor: 't', noFill: true, stroke: baseHex },
        ),
      )
      sps.push(
        dgmSp(
          { x, y: y + bh - footCy, cx: bw, cy: footCy },
          base,
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(footCy, Math.max(node.texts.length, 1), 12),
          })),
          { align: 'l' },
        ),
      )
      const r = footCy * 0.55
      sps.push(
        dgmSp(
          { x: x + bw - r * 1.6, y: y + bh - footCy - r * 0.45, cx: r * 2, cy: r * 2 },
          baseHex ? dgmTint(baseHex, 0.35) : base,
          [],
          { prst: 'ellipse' },
        ),
      )
    })
  } else if (family === 'arrowBands') {

    const n = roots.length
    const OVER = 0.015
    const unit = frameCy / (1 + 1.538 * (n - 1) - OVER * (n - 1))
    const stroke = '#FFFFFF'
    const node1 = labelFills.get('node1') ?? colors
    const cellFill = labelFills.get('fgAccFollowNode1')?.[0] ?? dgmTint(colors[0]!, 0.35)
    const heads: Array<{
      node: DgmTreeNode
      box: { x: number; y: number; cx: number; cy: number }
    }> = []
    const cells: Array<{
      node: DgmTreeNode
      box: { x: number; y: number; cx: number; cy: number }
    }> = []
    let y = 0
    roots.forEach((node, i) => {
      const last = i === n - 1
      const bh = last ? unit : unit * 1.538
      const kids = node.children
      const base = node.spPr ? { spPr: node.spPr } : node1[last ? 0 : 1 % node1.length]!
      sps.push(
        dgmSp({ x: 0, y, cx: frameCx, cy: bh }, base, [], {
          prst: last ? 'rect' : 'downArrowCallout',
          stroke,
        }),
      )
      const headCy = kids.length ? bh * (last ? 0.54 : 0.351) : bh * (last ? 1 : 0.65)
      heads.push({ node, box: { x: 0, y, cx: frameCx, cy: headCy } })
      if (kids.length) {
        const top = y + bh * (last ? 0.52 : 0.351)
        const cy = bh * (last ? 0.46 : 0.299)
        const cw = frameCx / kids.length
        kids.forEach((kid, k) => {
          cells.push({ node: kid, box: { x: k * cw, y: top, cx: cw, cy } })
        })
      }
      y += bh - unit * OVER
    })

    const headPt = Math.min(
      ...heads.map((h) => h.node.sizePt ?? fitSizeW(h.box.cy * 0.78, h.box.cx, h.node.texts, 65)),
    )
    const cellPt = cells.length
      ? Math.min(
          ...cells.map(
            (c) => c.node.sizePt ?? fitSizeW(c.box.cy * 0.8, c.box.cx, c.node.texts, 65),
          ),
        )
      : 0
    for (const c of cells)
      sps.push(
        dgmSp(
          c.box,
          cellFill,
          c.node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: cellPt })),
          { stroke, textColor: '#000000' },
        ),
      )
    for (const h of heads)
      sps.push(
        dgmSp(
          h.box,
          '#000000',
          h.node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: headPt })),
          { noFill: true },
        ),
      )
  } else if (family === 'procCards') {

    const n = roots.length
    const gapX = frameCx * 0.1
    const iw = (frameCx - gapX * (n - 1)) / n
    const ih = Math.min(frameCy * 0.5, iw * 1.1)
    const y00 = (frameCy - ih) / 2
    roots.forEach((node, i) => {
      const x = i * (iw + gapX)
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : '#4472C4'
      const titleCy = ih * 0.42
      sps.push(
        dgmSp(
          { x, y: y00, cx: iw * 0.62, cy: titleCy },
          base,
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(titleCy, Math.max(node.texts.length, 1), 18),
          })),
          { prst: 'roundRect', align: 'l' },
        ),
      )
      const bullets = dgmBulletLines(node)
      sps.push(
        dgmSp(
          { x: x + iw * 0.14, y: y00 + titleCy * 0.62, cx: iw * 0.66, cy: ih - titleCy * 0.62 },
          base,
          bullets.map((l) => ({
            text: l.text,
            lvl: l.lvl,
            sizePt: fitSize(ih - titleCy, Math.max(bullets.length, 1) * 1.6, 15),
          })),
          {
            prst: 'roundRect',
            textColor: '#333333',
            align: 'l',
            anchor: 't',
            noFill: true,
            stroke: baseHex,
          },
        ),
      )
      if (i < n - 1) {
        const aw = gapX * 0.55
        sps.push(
          dgmSp(
            { x: x + iw + (gapX - aw) / 2, y: y00 + titleCy * 0.28, cx: aw, cy: titleCy * 0.45 },
            baseHex ? dgmTint(baseHex, 0.45) : base,
            [],
            { prst: 'rightArrow' },
          ),
        )
      }
    })
  } else if (family === 'pyramid') {

    const items = roots
    const n = items.length
    const w0 = Math.min(frameCx * 0.62, frameCy * 1.05)
    const x0 = (frameCx - w0) / 2
    const rowH = frameCy / n

    items.forEach((node, i) => {
      const botW = (w0 * (i + 1)) / n
      const lines = node.texts.map((tx) => ({
        text: tx,
        lvl: 0,
        sizePt: fitSize(rowH, Math.max(node.texts.length, 1), 22),
      }))
      if (i === 0) {
        sps.push(
          dgmSp({ x: x0 + (w0 - botW) / 2, y: 0, cx: botW, cy: rowH }, colorOf(node, i), lines, {
            prst: 'triangle',
            textColor: '#333333',
          }),
        )
      } else {
        const inset = w0 / (2 * n)
        const adj = (inset / Math.min(botW, rowH)) * 100000
        sps.push(
          dgmSp(
            { x: x0 + (w0 - botW) / 2, y: i * rowH, cx: botW, cy: rowH },
            colorOf(node, i),
            lines,
            { prst: 'trapezoid', textColor: '#333333', adj },
          ),
        )
      }
    })
  } else if (family === 'strips') {

    const n = roots.length
    const gap = frameCy * 0.05
    const ih = (frameCy - gap * (n - 1)) / n
    const x = frameCx * 0.2
    const w = frameCx * 0.45
    roots.forEach((node, i) => {
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : '#4472C4'
      sps.push(
        dgmSp(
          { x, y: i * (ih + gap), cx: w, cy: ih },
          base,
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(ih, Math.max(node.texts.length, 1) * 1.4, 24),
          })),
          { textColor: '#333333', align: 'l', noFill: true, stroke: baseHex },
        ),
      )
    })
  } else if (family === 'pictureList') {

    const n = roots.length
    const contCy = frameCy * 0.44
    const cont = colors[0] ? dgmTint(colors[0], 0.25) : '#DCE3F2'
    sps.push(dgmSp({ x: 0, y: 0, cx: frameCx, cy: contCy }, cont, [], { prst: 'roundRect' }))
    const gap = frameCx * 0.03
    const cw = (frameCx - gap * (n - 1) - frameCx * 0.04) / n
    roots.forEach((node, i) => {
      const x = frameCx * 0.02 + i * (cw + gap)
      sps.push(
        dgmSp(
          { x, y: contCy * 0.12, cx: cw, cy: contCy * 0.76 },
          colors[0] ? dgmTint(colors[0], 0.12) : '#E8ECF7',
          [],
          { prst: 'roundRect' },
        ),
      )
      const bullets = dgmBulletLines(node)
      const bodyCy = frameCy - contCy - frameCy * 0.02
      const t = fitSize(bodyCy, Math.max(node.texts.length + bullets.length, 1), 18)
      sps.push(
        dgmSp(
          { x, y: contCy + frameCy * 0.02, cx: cw, cy: bodyCy },
          colorOf(node, i),
          [
            ...node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
            ...bullets.map((l) => ({ text: l.text, lvl: l.lvl, sizePt: t * 0.85 })),
          ],
          { prst: 'roundRect', align: 'l', anchor: 't' },
        ),
      )
    })
  } else if (family === 'ruleArrow') {

    const n = Math.max(roots.length, 1)
    const ah = frameCy * 0.9
    const ay = (frameCy - ah) / 2
    const headLen = Math.min(frameCx * 0.255, ah * 0.554)
    sps.push(
      dgmSp({ x: 0, y: ay, cx: frameCx, cy: ah }, colorOf(roots[0]!, 0), [], {
        prst: 'rightArrow',
        adjs: [
          { name: 'adj1', val: 40400 },
          { name: 'adj2', val: Math.round((headLen / Math.min(frameCx, ah)) * 100000) },
        ],
      }),
    )
    const bodyW = frameCx - headLen
    const slot = bodyW / n
    const shaftH = ah * 0.404
    roots.forEach((node, i) => {
      sps.push(
        dgmSp(
          { x: i * slot, y: ay + (ah - shaftH) / 2, cx: slot, cy: shaftH },
          '#FFFFFF',
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(shaftH, Math.max(node.texts.length, 1), 26),
            bold: true,
          })),
          { noFill: true },
        ),
      )
    })
  } else if (family === 'boxList') {

    const n = roots.length
    const pitch = frameCy / Math.max(n, 1)
    roots.forEach((node, i) => {
      const y = i * pitch + pitch * 0.04
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : undefined
      const titleCy = pitch * 0.7
      sps.push(
        dgmSp(
          { x: frameCx * 0.053, y, cx: frameCx * 0.692, cy: titleCy },
          base,
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(titleCy, Math.max(node.texts.length, 1) * 2, 14),
          })),
          { prst: 'roundRect', align: 'l' },
        ),
      )
      const bullets = dgmBulletLines(node)
      const bodyCy = titleCy * 0.9
      sps.push(
        dgmSp(
          { x: 0, y: y + titleCy * 0.5, cx: frameCx, cy: bodyCy },
          base,
          bullets.map((l) => ({
            text: l.text,
            lvl: l.lvl,
            sizePt: fitSize(bodyCy, Math.max(bullets.length, 1), 16),
          })),
          {
            textColor: '#333333',
            align: 'l',
            anchor: 't',
            noFill: true,
            stroke: baseHex ?? '#4472C4',
          },
        ),
      )
    })
  } else {

    const n = roots.length
    const GAP = 0.115
    const ASPECT = 0.62
    const availCy = frameCy * 0.98
    let cols = 1
    let best = 0
    for (let c = 1; c <= n; c++) {
      const r = Math.ceil(n / c)
      const w = Math.min(frameCx / (c + (c - 1) * GAP), availCy / (r * ASPECT + (r - 1) * GAP))
      if (w > best) {
        best = w
        cols = c
      }
    }
    const rows = Math.ceil(n / cols)
    const bw = best
    const bh = bw * ASPECT
    const gap = bw * GAP
    const gridW = cols * bw + (cols - 1) * gap
    const gridH = rows * bh + (rows - 1) * gap

    const xOff = (frameCx - gridW) / 2
    const yOff = (frameCy - gridH) / 2
    roots.forEach((node, i) => {
      const row = Math.floor(i / cols)
      const inRow = row === rows - 1 ? n - (rows - 1) * cols : cols
      const col = i - row * cols
      const rowW = inRow * bw + (inRow - 1) * gap
      const x = xOff + (gridW - rowW) / 2 + col * (bw + gap)
      const y = yOff + row * (bh + gap)
      const bullets = dgmBulletLines(node)
      const t = fitSizeW(bh, bw, [...node.texts, ...bullets.map((l) => l.text)])
      const lines = [
        ...node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
        ...bullets.map((l) => ({ text: l.text, lvl: l.lvl, sizePt: t * 0.8 })),
      ]
      sps.push(
        dgmSp({ x, y, cx: bw, cy: bh }, colorOf(node, i), lines, { align: 'l', anchor: 'ctr' }),
      )
    })
  }

  const anchor: ByteAnchor = { spIndex: -1, originalXml: '', range: [0, 0] }
  const out: SlideElement[] = []
  for (const sp of sps) {
    const el = parseSpShape(sp, anchor, ctx)
    if (el.type !== 'passthrough') out.push(el)
  }
  return out
}

function collectDgmTexts(pt: any): string[] {
  const body = pt?.['dgm:t']
  if (!body || typeof body !== 'object') return []
  const paras: any[] = Array.isArray(body['a:p']) ? body['a:p'] : body['a:p'] ? [body['a:p']] : []
  const out: string[] = []
  for (const p of paras) {
    const runs: any[] = Array.isArray(p?.['a:r']) ? p['a:r'] : p?.['a:r'] ? [p['a:r']] : []
    const t = runs
      .map((r) => {
        const v = r?.['a:t']
        return typeof v === 'string' ? v : String(v?.['#text'] ?? '')
      })
      .join('')
    if (t) out.push(t)
  }
  return out
}

function collectDgmRunSize(pt: any): number | undefined {
  const body = pt?.['dgm:t']
  if (!body || typeof body !== 'object') return undefined
  const p = Array.isArray(body['a:p']) ? body['a:p'][0] : body['a:p']
  const r = Array.isArray(p?.['a:r']) ? p['a:r'][0] : p?.['a:r']
  const sz = parseInt(r?.['a:rPr']?.['@_sz'], 10)
  return sz > 0 ? sz / 100 : undefined
}

function findDescendantPic(node: any, depth = 0): any | undefined {
  if (!node || typeof node !== 'object' || depth > 6) return undefined
  const pics = node['p:pic']
  if (Array.isArray(pics) && pics.length) return pics[0]
  for (const [k, v] of Object.entries(node)) {
    if (k.startsWith('@_')) continue
    for (const child of Array.isArray(v) ? v : [v]) {
      const found = findDescendantPic(child, depth + 1)
      if (found) return found
    }
  }
  return undefined
}

const xsdBool = (v: unknown): boolean => {
  const s = String(v ?? '').toLowerCase()
  return s === '1' || s === 'true'
}

function parseTable(
  node: any,
  tbl: any,
  anchor: ByteAnchor,
  ctx: ParseContext,
): TableElement | null {
  const gridRaw = tbl['a:tblGrid']?.['a:gridCol']
  const gridCols: any[] = Array.isArray(gridRaw) ? gridRaw : gridRaw ? [gridRaw] : []
  const colWidths = gridCols.map((g) => intOr(g['@_w'], 0))
  const trsRaw = tbl['a:tr']
  const trs: any[] = Array.isArray(trsRaw) ? trsRaw : trsRaw ? [trsRaw] : []
  if (!colWidths.length || !trs.length) return null

  const tblPr = tbl['a:tblPr'] ?? {}
  const styleIdRaw = tblPr['a:tableStyleId']
  const styleId = typeof styleIdRaw === 'string' ? styleIdRaw : styleIdRaw?.['#text']

  const cellsDefineLines = trs.some((tr) => {
    const tcs = tr?.['a:tc']
    return (Array.isArray(tcs) ? tcs : tcs ? [tcs] : []).some((tc: any) =>
      ['a:lnL', 'a:lnR', 'a:lnT', 'a:lnB'].some((k) => tc?.['a:tcPr']?.[k] !== undefined),
    )
  })
  const styleDef = resolveTableStyle(
    styleId ?? (cellsDefineLines ? undefined : '{5940675A-B579-460E-94D1-54222C63F5DA}'),
    ctx.tableStyles,
    ctx.theme,
  )

  let bgFill = styleDef?.tblBg
  if (!bgFill && styleDef?.tblBgRef) {
    const { idx, phClr } = styleDef.tblBgRef
    const tpl =
      idx > 1000 ? ctx.theme?.bgFillStyles?.[idx - 1001] : ctx.theme?.fillStyles?.[idx - 1]
    bgFill = tpl
      ? parseFill(tpl, { ...ctx, phClr, mediaRels: ctx.themeMediaRels ?? ctx.mediaRels })
      : undefined
    if (!bgFill && phClr) bgFill = { type: 'solid', color: phClr }
  }
  const flags: TableStyleFlags = {
    firstRow: xsdBool(tblPr['@_firstRow']),
    lastRow: xsdBool(tblPr['@_lastRow']),
    firstCol: xsdBool(tblPr['@_firstCol']),
    lastCol: xsdBool(tblPr['@_lastCol']),
    bandRow: xsdBool(tblPr['@_bandRow']),
    bandCol: xsdBool(tblPr['@_bandCol']),
  }

  const nRows = trs.length
  const nCols = colWidths.length
  const rowHeights = trs.map((tr) => intOr(tr['@_h'], 0))
  const rows: TableCell[][] = trs.map((tr, r) => {
    const tcsRaw = tr['a:tc']
    const tcs: any[] = Array.isArray(tcsRaw) ? tcsRaw : tcsRaw ? [tcsRaw] : []
    const gridCols = tableRowGridCols(
      tcs.map((tc) => ({
        gridSpan: tc['@_gridSpan'] ? parseInt(tc['@_gridSpan'], 10) || 1 : 1,
        merged: xsdBool(tc['@_hMerge']) || xsdBool(tc['@_vMerge']),
      })),
    )
    return tcs.map((tc, i) => {
      const c = gridCols[i]!
      const part = styleDef ? cellPartStyle(styleDef, flags, r, c, nRows, nCols) : undefined
      const inside = styleDef ? cellStyleBorders(styleDef, flags, r, c, nRows, nCols) : undefined
      return parseTableCell(tc, ctx, part, inside)
    })
  })

  return {
    id: uid('tbl'),
    type: 'table',
    anchor,
    transform: parseXfrm(node['p:xfrm']),
    name: node['p:nvGraphicFramePr']?.['p:cNvPr']?.['@_name'],
    colWidths,
    rowHeights,
    rows,
    ...(styleId ? { styleId } : {}),
    styleFlags: { ...flags },
    ...(xsdBool(tblPr['@_rtl']) ? { rtl: true } : {}),
    ...(bgFill && bgFill.type !== 'none' ? { bgFill } : {}),
  }
}

function parseTableCell(
  tc: any,
  ctx: ParseContext,
  part?: TablePartStyle,
  inside?: { l?: Stroke; r?: Stroke; t?: Stroke; b?: Stroke },
): TableCell {
  const tcPr = tc['a:tcPr'] ?? {}
  const cell: TableCell = {}

  if (tc['a:txBody']) {

    const styleChain: TextStyleLevels[] = []
    if (part && (part.bold !== undefined || part.textColor || part.fontRef || part.font)) {
      const level: TextStyleLevels['levels'][number] = {
        ...(part.bold !== undefined ? { bold: part.bold } : {}),
        ...(part.textColor ? { color: part.textColor } : {}),
      }

      if (part.fontRef) {
        const pre = part.fontRef === 'major' ? '+mj' : '+mn'
        const latinFont = resolveFontRef(`${pre}-lt`, ctx.theme)
        const eaFont = resolveFontRef(`${pre}-ea`, ctx.theme)
        const csFont = resolveFontRef(`${pre}-cs`, ctx.theme)
        if (latinFont) Object.assign(level, { latinFont, latinFontRef: `${pre}-lt` })
        if (eaFont) Object.assign(level, { eaFont, eaFontRef: `${pre}-ea` })
        if (csFont) level.csFont = csFont
      }
      if (part.font?.latin) {
        level.latinFont = part.font.latin
        delete level.latinFontRef
      }
      if (part.font?.ea) {
        level.eaFont = part.font.ea
        delete level.eaFontRef
      }
      if (part.font?.cs) level.csFont = part.font.cs
      styleChain.push({ levels: [level], src: 'table style' })
    }

    if (ctx.defaultTextStyle)
      styleChain.push({ ...ctx.defaultTextStyle, src: 'presentation defaultTextStyle' })
    const text = parseTextBody(tc['a:txBody'], ctx, styleChain)

    const anchorMap: Record<string, TextBody['anchor']> = { t: 'top', ctr: 'middle', b: 'bottom' }
    if (tcPr['@_anchor']) text.anchor = anchorMap[tcPr['@_anchor']]
    text.insets = {
      l: intOr(tcPr['@_marL'], 91440),
      r: intOr(tcPr['@_marR'], 91440),
      t: intOr(tcPr['@_marT'], 45720),
      b: intOr(tcPr['@_marB'], 45720),
    }
    cell.text = text
  }

  // transparent and still overrides the style fill (only an absent fill falls through)
  const fill = parseFill(tcPr, ctx)
  if (fill) {
    if (fill.type !== 'none') cell.fill = fill
  } else if (part?.fill) cell.fill = part.fill

  const cell3D = tcPr['a:cell3D']
  if (cell3D && typeof cell3D === 'object') {
    const bv = cell3D['a:bevel']
    const preset = bv?.['@_prst']
    const dir = cell3D['a:lightRig']?.['@_dir']
    cell.bevel = {
      widthEmu: intOr(bv?.['@_w'], 76200),
      ...(preset ? { preset } : {}),
      ...(dir ? { lightDir: dir } : {}),
    }
  }

  const borders: TableCellBorders = {}
  for (const [key, tag] of [
    ['l', 'a:lnL'],
    ['r', 'a:lnR'],
    ['t', 'a:lnT'],
    ['b', 'a:lnB'],
  ] as const) {
    const ln = tcPr[tag]
    if (!ln || typeof ln !== 'object') continue

    if (ln['@_w'] === '0' && !('a:noFill' in ln)) continue
    const stroke = parseStroke({ 'a:ln': ln }, ctx)
    if (stroke) borders[key] = stroke
  }
  for (const k of ['l', 'r', 't', 'b'] as const) {
    if (inside?.[k] && !borders[k]) borders[k] = inside[k]
  }
  if (Object.keys(borders).length) cell.borders = borders

  const gridSpan = tc['@_gridSpan'] ? parseInt(tc['@_gridSpan'], 10) : undefined
  const rowSpan = tc['@_rowSpan'] ? parseInt(tc['@_rowSpan'], 10) : undefined
  if (gridSpan && gridSpan > 1) cell.gridSpan = gridSpan
  if (rowSpan && rowSpan > 1) cell.rowSpan = rowSpan
  if (xsdBool(tc['@_hMerge']) || xsdBool(tc['@_vMerge'])) cell.merged = true

  return cell
}

function passthrough(
  anchor: ByteAnchor,
  kind: PassthroughElement['kind'],
  node: any,
): PassthroughElement {
  const spPr = node?.['p:spPr'] ?? node?.['p:grpSpPr']
  const transform = parseXfrm(spPr?.['a:xfrm'])
  return { id: uid('pt'), type: 'passthrough', anchor, transform, kind }
}

function parseXfrm(xfrm: any): Transform {
  const zero: Transform = {
    offset: { x: 0, y: 0, cx: 0, cy: 0 },
    rot: 0,
    flipH: false,
    flipV: false,
  }
  if (!xfrm) return zero
  const off = xfrm['a:off']
  const ext = xfrm['a:ext']
  return {
    offset: {
      x: off ? parseInt(off['@_x'], 10) || 0 : 0,
      y: off ? parseInt(off['@_y'], 10) || 0 : 0,
      cx: ext ? parseInt(ext['@_cx'], 10) || 0 : 0,
      cy: ext ? parseInt(ext['@_cy'], 10) || 0 : 0,
    },
    rot: xfrm['@_rot'] ? parseInt(xfrm['@_rot'], 10) || 0 : 0,
    flipH: xfrm['@_flipH'] === '1' || xfrm['@_flipH'] === 'true',
    flipV: xfrm['@_flipV'] === '1' || xfrm['@_flipV'] === 'true',
  }
}

function lacksExt(xfrm: any): boolean {
  return !xfrm || !xfrm['a:ext']
}

function withInheritedExt(xfrm: any, own: Transform, inherited: Transform): Transform {
  if (!xfrm) return inherited
  return {
    ...own,
    offset: { ...own.offset, cx: inherited.offset.cx, cy: inherited.offset.cy },
  }
}

function parseLum(blipNode: any): { bright: number; contrast: number } | undefined {
  const lum = blipNode?.['a:lum']
  if (lum === undefined) return undefined
  const attrs = lum && typeof lum === 'object' ? lum : {}
  const pct = (v: unknown) =>
    Math.max(-1, Math.min(1, (v != null ? parseInt(String(v), 10) || 0 : 0) / 100000))
  const bright = pct(attrs['@_bright'])
  const contrast = pct(attrs['@_contrast'])
  if (!bright && !contrast) return undefined
  return { bright, contrast }
}

function parseBiLevel(blipNode: any): number | undefined {
  const bl = blipNode?.['a:biLevel']
  if (bl === undefined) return undefined

  const thresh = bl && typeof bl === 'object' ? intOr(bl['@_thresh'], 50000) : 50000
  return Math.max(0, Math.min(1, thresh / 100000))
}

function parseDuotone(blipNode: any, ctx: ParseContext): [string, string] | undefined {
  const duoRaw = blipNode?.['a:duotone']

  if (!duoRaw) return blipNode?.['a:grayscl'] !== undefined ? ['#000000', '#FFFFFF'] : undefined
  const clrs: Array<{ c: string; tag: string }> = []
  for (const tag of ['a:schemeClr', 'a:srgbClr', 'a:prstClr', 'a:sysClr']) {
    const raw = duoRaw[tag]
    const arr: any[] = Array.isArray(raw) ? raw : raw ? [raw] : []
    for (const c of arr) {
      const resolved = resolveColorNode({ [tag]: c }, ctx)
      if (resolved) clrs.push({ c: resolved, tag })
    }
  }
  if (clrs.length < 2) return undefined
  let pair = clrs.slice(0, 2)

  if (pair[0]!.tag !== pair[1]!.tag) {
    const lum = (h: string) =>
      0.299 * parseInt(h.slice(1, 3), 16) +
      0.587 * parseInt(h.slice(3, 5), 16) +
      0.114 * parseInt(h.slice(5, 7), 16)
    pair = [...pair].sort((a, b) => lum(a.c) - lum(b.c))
  }
  return [pair[0]!.c, pair[1]!.c]
}

function parseClrChange(
  blipNode: any,
  ctx: ParseContext,
): { from: string; to: string } | undefined {
  const cc = blipNode?.['a:clrChange']
  if (!cc) return undefined
  const from = resolveColorNode(cc['a:clrFrom'], ctx)
  const to = resolveColorNode(cc['a:clrTo'], ctx)
  return from && to ? { from, to } : undefined
}

function parseFill(spPr: any, ctx: ParseContext): Fill | undefined {
  if (!spPr) return undefined
  if ('a:noFill' in spPr) return { type: 'none' }

  if ('a:grpFill' in spPr) return ctx.groupFill

  const solid = spPr['a:solidFill']
  if (solid) {
    const color = resolveColorNode(solid, ctx)
    if (color) return { type: 'solid', color }
  }

  const grad = spPr['a:gradFill']
  if (grad) return parseGradFill(grad, ctx)

  const blip = spPr['a:blipFill']
  if (blip) {
    const embedId = blipEmbedId(blip['a:blip'])
    const mediaRef = blipMediaRef(blip['a:blip'], embedId, ctx)
    if (mediaRef) {
      const alphaAmt = blip['a:blip']?.['a:alphaModFix']?.['@_amt']
      const alpha =
        alphaAmt != null ? Math.max(0, Math.min(1, parseInt(alphaAmt, 10) / 100000)) : undefined
      const duotone = parseDuotone(blip['a:blip'], ctx)
      const clrChange = parseClrChange(blip['a:blip'], ctx)
      const lum = parseLum(blip['a:blip'])
      const biLevel = parseBiLevel(blip['a:blip'])
      const fr = blip['a:stretch']?.['a:fillRect']
      const pct = (v: unknown) => (v != null ? (parseInt(String(v), 10) || 0) / 100000 : 0)
      const fillRect =
        fr && (fr['@_l'] != null || fr['@_t'] != null || fr['@_r'] != null || fr['@_b'] != null)
          ? { l: pct(fr['@_l']), t: pct(fr['@_t']), r: pct(fr['@_r']), b: pct(fr['@_b']) }
          : undefined
      const tl = blip['a:tile']

      const tlAttrs = tl && typeof tl === 'object' ? tl : {}
      const tile =
        tl !== undefined
          ? {
              tx: intOr(tlAttrs['@_tx'], 0),
              ty: intOr(tlAttrs['@_ty'], 0),
              sx: intOr(tlAttrs['@_sx'], 100000) / 100000,
              sy: intOr(tlAttrs['@_sy'], 100000) / 100000,
              algn: String(tlAttrs['@_algn'] ?? 'tl'),
            }
          : undefined
      return {
        type: 'image',
        mediaRef,
        mode: 'a:tile' in blip ? 'tile' : 'stretch',
        ...(alpha != null && alpha < 1 ? { alpha } : {}),
        ...(fillRect ? { fillRect } : {}),
        ...(duotone ? { duotone } : {}),
        ...(clrChange ? { clrChange } : {}),
        ...(lum ? { lum } : {}),
        ...(biLevel != null ? { biLevel } : {}),
        ...(tile ? { tile } : {}),
      }
    }
  }

  const pat = spPr['a:pattFill']
  if (pat) {
    const fg = resolveColorNode(pat['a:fgClr'], ctx) ?? '#000000'
    const bg = resolveColorNode(pat['a:bgClr'], ctx) ?? '#FFFFFF'
    return { type: 'pattern', fg, bg, preset: String(pat['@_prst'] ?? 'pct50') }
  }

  return undefined
}

function parseGradFill(grad: any, ctx: ParseContext): Fill | undefined {
  const gsLst = grad['a:gsLst']?.['a:gs']
  const list = gsLst ? (Array.isArray(gsLst) ? gsLst : [gsLst]) : []
  const stops = list
    .map((gs: any) => {
      const pos = (parseInt(gs['@_pos'], 10) || 0) / 100000
      const color = resolveColorNode(gs, ctx)
      return color ? { pos, color } : null
    })
    .filter((s: any): s is { pos: number; color: string } => !!s)
  if (!stops.length) return undefined

  const lin = grad['a:lin']
  const pathType = grad['a:path']?.['@_path']

  const angle =
    lin != null ? parseInt(lin['@_ang'], 10) || 0 : grad['a:path'] == null ? 5400000 : undefined
  const scaled = lin != null && (lin['@_scaled'] === '1' || lin['@_scaled'] === 'true')
  const ftr = grad['a:path']?.['a:fillToRect']

  const frac = (v: unknown) => {
    if (v == null) return 0
    const str = String(v)
    const n = parseFloat(str) || 0
    return str.trim().endsWith('%') ? n / 100 : n / 100000
  }
  const tr = grad['a:tileRect']
  const tileRect =
    tr != null && typeof tr === 'object'
      ? { l: frac(tr['@_l']), t: frac(tr['@_t']), r: frac(tr['@_r']), b: frac(tr['@_b']) }
      : undefined
  return {
    type: 'gradient',
    stops,
    ...(angle != null ? { angle } : {}),
    ...(scaled ? { scaled: true } : {}),
    ...(pathType === 'circle' || pathType === 'rect' || pathType === 'shape'
      ? { path: pathType }
      : {}),
    ...(ftr
      ? {
          fillTo: {
            l: frac(ftr['@_l']),
            t: frac(ftr['@_t']),
            r: frac(ftr['@_r']),
            b: frac(ftr['@_b']),
          },
        }
      : {}),
    ...(tileRect && (tileRect.l || tileRect.t || tileRect.r || tileRect.b) ? { tileRect } : {}),
  }
}

function resolveColorNode(node: any, ctx: ParseContext): string | undefined {
  return resolveColorNodeShared(node, ctx.theme, ctx.phClr)
}

const COLOR_NODE_TAGS = [
  'a:srgbClr',
  'a:schemeClr',
  'a:sysClr',
  'a:prstClr',
  'a:hslClr',
  'a:scrgbClr',
]

const xmlAttrEsc = (v: string): string =>
  v.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')

function nonPlainColorNode(container: any): string | undefined {
  if (container == null) return undefined
  const srgb = container['a:srgbClr']
  const srgbPlain =
    srgb != null && typeof srgb === 'object' && !Object.keys(srgb).some((k) => k.startsWith('a:'))
  if (srgbPlain) return undefined
  return colorNodeXml(container)
}

function colorNodeXml(fillNode: any): string | undefined {
  for (const tag of COLOR_NODE_TAGS) {
    const n = fillNode?.[tag]
    if (n == null) continue
    const node = typeof n === 'object' ? n : {}
    const attrs = Object.keys(node)
      .filter((k) => k.startsWith('@_'))
      .map((k) => ` ${k.slice(2)}="${xmlAttrEsc(String(node[k]))}"`)
      .join('')
    const kids = Object.keys(node)
      .filter((k) => k.startsWith('a:'))
      .map((k) => {
        const arr = Array.isArray(node[k]) ? node[k] : [node[k]]
        return arr
          .map((c: any) => {
            const cAttrs = Object.keys(c ?? {})
              .filter((x) => x.startsWith('@_'))
              .map((x) => ` ${x.slice(2)}="${xmlAttrEsc(String(c[x]))}"`)
              .join('')
            return `<${k}${cAttrs}/>`
          })
          .join('')
      })
      .join('')
    return kids ? `<${tag}${attrs}>${kids}</${tag}>` : `<${tag}${attrs}/>`
  }
  return undefined
}

function parseTextBody(
  txBody: any,
  ctx: ParseContext,
  phChain: TextStyleLevels[] = [],

  // only attrs absent on this bodyPr fall through to it (then to the spec defaults)
  inheritedInsets?: { l?: number; t?: number; r?: number; b?: number },
): TextBody {
  const bodyPrRaw = txBody['a:bodyPr']
  const bodyPr = bodyPrRaw && typeof bodyPrRaw === 'object' ? bodyPrRaw : {}
  const anchorMap: Record<string, TextBody['anchor']> = { t: 'top', ctr: 'middle', b: 'bottom' }
  const paras = txBody['a:p']
    ? Array.isArray(txBody['a:p'])
      ? txBody['a:p']
      : [txBody['a:p']]
    : []

  const ownStyle = parseLstStyleLevels(txBody['a:lstStyle'], ctx.theme, {
    mediaRels: ctx.mediaRels,
  })
  const chain: Array<TextStyleLevels | undefined> = [
    ownStyle ? { ...ownStyle, src: 'shape lstStyle' } : undefined,
    ...phChain,
  ]
  const paragraphs: Paragraph[] = paras.map((p: any) => parseParagraph(p, ctx, chain))

  let autofit: TextBody['autofit'] = 'none'
  if ('a:normAutofit' in bodyPr) autofit = 'shrink'
  else if ('a:spAutoFit' in bodyPr) autofit = 'resize'

  const naf = bodyPr['a:normAutofit']
  const nafAttr = (k: string): number | undefined => {
    const v = naf && typeof naf === 'object' ? naf[k] : undefined
    const n = v != null ? parseInt(String(v), 10) : NaN
    return Number.isFinite(n) && n > 0 ? n / 100000 : undefined
  }
  const fontScale = nafAttr('@_fontScale')
  const lnSpcReduction = nafAttr('@_lnSpcReduction')
  const vertRaw = bodyPr['@_vert']
  const vert: TextBody['vert'] =
    vertRaw === 'eaVert' || vertRaw === 'vert' || vertRaw === 'vert270' || vertRaw === 'wordArtVert'
      ? vertRaw
      : undefined

  let extrusion3d: TextBody['extrusion3d']
  const bodySp3d = bodyPr['a:sp3d']
  const depthEmu = bodySp3d ? intOr(bodySp3d['@_extrusionH'], 0) : 0
  if (depthEmu > 0) {
    const extClr = bodySp3d['a:extrusionClr']
    const color =
      (extClr && typeof extClr === 'object' ? resolveColorNode(extClr, ctx) : undefined) ??
      '#808080'
    const rot = bodyPr['a:scene3d']?.['a:camera']?.['a:rot']
    extrusion3d = {
      color,
      depthEmu,
      latDeg: intOr(rot?.['@_lat'], 0) / 60000,
      lonDeg: intOr(rot?.['@_lon'], 0) / 60000,
    }
  }

  let txWarp: TextBody['txWarp']
  const warpNode = bodyPr['a:prstTxWarp']
  if (warpNode && typeof warpNode === 'object' && warpNode['@_prst']) {
    const prst = String(warpNode['@_prst'])
    if (prst !== 'textNoShape' && prst !== 'textPlain') {
      const adj: Record<string, number> = {}
      const gds = warpNode['a:avLst']?.['a:gd']
      for (const gd of Array.isArray(gds) ? gds : gds ? [gds] : []) {
        const m = /^val (-?\d+)$/.exec(String(gd['@_fmla'] ?? ''))
        if (gd['@_name'] && m) adj[String(gd['@_name'])] = parseInt(m[1]!, 10)
      }
      txWarp = { prst, ...(Object.keys(adj).length ? { adj } : {}) }
    }
  }

  return {
    paragraphs,
    anchor: bodyPr['@_anchor'] ? anchorMap[bodyPr['@_anchor']] : undefined,
    ...(bodyPr['@_anchorCtr'] != null
      ? { anchorCtr: String(bodyPr['@_anchorCtr']) === '1' || bodyPr['@_anchorCtr'] === 'true' }
      : {}),
    insets: {
      l: intOr(bodyPr['@_lIns'], inheritedInsets?.l ?? DEFAULT_BODY_INSETS.l),
      t: intOr(bodyPr['@_tIns'], inheritedInsets?.t ?? DEFAULT_BODY_INSETS.t),
      r: intOr(bodyPr['@_rIns'], inheritedInsets?.r ?? DEFAULT_BODY_INSETS.r),
      b: intOr(bodyPr['@_bIns'], inheritedInsets?.b ?? DEFAULT_BODY_INSETS.b),
    },
    autofit,
    ...(fontScale != null ? { fontScale } : {}),
    ...(lnSpcReduction != null ? { lnSpcReduction } : {}),
    wrap: bodyPr['@_wrap'] !== 'none',
    ...(vert ? { vert } : {}),
    ...(intOr(bodyPr['@_numCol'], 1) > 1
      ? { numCol: intOr(bodyPr['@_numCol'], 1), spcCol: intOr(bodyPr['@_spcCol'], 0) }
      : {}),
    ...(extrusion3d ? { extrusion3d } : {}),
    ...(txWarp ? { txWarp } : {}),
  }
}

function spcPct(node: any): number | undefined {
  const v = node?.['a:spcPct']?.['@_val']
  return v != null ? (parseInt(v, 10) || 0) / 1000 : undefined
}

function spcPts(node: any): number | undefined {
  const v = node?.['a:spcPts']?.['@_val']
  return v != null ? (parseInt(v, 10) || 0) / 100 : undefined
}

function parseParagraph(
  p: any,
  ctx: ParseContext,
  chain: Array<TextStyleLevels | undefined> = [],
): Paragraph {
  const pPr = p['a:pPr'] ?? {}
  const alignMap: Record<string, Paragraph['align']> = {
    l: 'left',
    ctr: 'center',
    r: 'right',
    just: 'justify',
  }
  const parsedLevel = pPr['@_lvl'] ? parseInt(pPr['@_lvl'], 10) : undefined
  const level =
    parsedLevel != null && Number.isFinite(parsedLevel)
      ? Math.max(0, Math.min(8, parsedLevel))
      : undefined

  const dflt = mergeTextStyleChain(chain, level ?? 0)

  const defRPrNode = pPr['a:defRPr']
  const paraStyle = parseDefRPrStyle(defRPrNode, ctx.theme, ctx.phClr)
  const runDflt = paraStyle
    ? { ...dflt, ...paraStyle, src: paragraphSources(dflt, paraStyle) }
    : dflt

  if (runDflt && paraStyle?.eaFont && !paraStyle.eaFontRef) delete runDflt.eaFontRef
  if (runDflt && paraStyle?.latinFont && !paraStyle.latinFontRef) delete runDflt.latinFontRef
  const defRPr = paraStyle ? parseParagraphDefRPr(defRPrNode, paraStyle) : undefined
  const runsRaw = p['a:r'] ? (Array.isArray(p['a:r']) ? p['a:r'] : [p['a:r']]) : []
  const runs: TextRun[] = runsRaw.map((r: any) => {
    const run = parseRun(r, ctx, runDflt)

    if (r?.['@_type']) run.field = String(r['@_type'])
    if (r?.['@_gxRaw']) {
      run.rawXml = base64ToUtf8(String(r['@_gxRaw']))
      run.equation = equationSourceFromRawXml(run.rawXml)
    }
    return run
  })

  const fldsRaw = p['a:fld'] ? (Array.isArray(p['a:fld']) ? p['a:fld'] : [p['a:fld']]) : []
  for (const f of fldsRaw) {
    const run = parseRun(f, ctx, runDflt)
    if (f?.['@_type']) run.field = String(f['@_type'])
    runs.push(run)
  }

  const endPr = p['a:endParaRPr']
  if (endPr && typeof endPr === 'object' && runs.every((r) => !r.text && !r.field && !r.rawXml)) {
    const mark = parseRun({ 'a:rPr': endPr, 'a:t': '' }, ctx, runDflt)
    mark.paraMark = true
    runs.splice(0, runs.length, mark)
  }

  const lnSpcNode = pPr['a:lnSpc']
  const lineHeight = lnSpcNode ? spcPct(lnSpcNode) : dflt?.lineHeight
  const lineExact = lnSpcNode ? spcPts(lnSpcNode) : dflt?.lineExact
  const befNode = pPr['a:spcBef']
  const spaceBefore = befNode ? spcPts(befNode) : dflt?.spaceBefore
  const spaceBeforePct = befNode ? spcPct(befNode) : dflt?.spaceBeforePct
  const aftNode = pPr['a:spcAft']
  const spaceAfter = aftNode ? spcPts(aftNode) : dflt?.spaceAfter
  const spaceAfterPct = aftNode ? spcPct(aftNode) : dflt?.spaceAfterPct

  let bullet: Paragraph['bullet']
  if (pPr['a:buNone'] !== undefined) bullet = { type: 'none' }
  else if (pPr['a:buChar']?.['@_char'] != null) {
    bullet = { type: 'char', char: decodeNumericCharRefs(String(pPr['a:buChar']['@_char'])) }
  } else if (pPr['a:buAutoNum']) {
    bullet = { type: 'number' }
    if (pPr['a:buAutoNum']['@_type']) bullet.numType = String(pPr['a:buAutoNum']['@_type'])
    const startAt = parseInt(pPr['a:buAutoNum']['@_startAt'], 10)
    if (Number.isFinite(startAt) && startAt > 1)
      bullet.startAt = Math.min(startAt, MAX_AUTO_NUM_START)
  } else if (pPr['a:buBlip'] !== undefined) {
    bullet = { type: 'blip' }
    const embed = blipEmbedId(pPr['a:buBlip']?.['a:blip'])
    if (embed) {
      bullet.blipEmbedId = embed
      const ref = ctx.mediaRels?.get(embed)
      if (ref) bullet.mediaRef = ref
    }
  }
  if (bullet && bullet.type !== 'none') {
    if (pPr['a:buClr']) {
      const c = resolveColorNode(pPr['a:buClr'], ctx)
      if (c) bullet.color = c
      const node = nonPlainColorNode(pPr['a:buClr'])
      if (node) bullet.colorNodeXml = node
    }
    if (pPr['a:buFont']?.['@_typeface']) bullet.font = String(pPr['a:buFont']['@_typeface'])
    if (pPr['a:buSzPct']?.['@_val']) {
      const v = parseInt(pPr['a:buSzPct']['@_val'], 10)
      if (Number.isFinite(v)) bullet.sizePct = v / 1000
    }
    if (pPr['a:buSzPts']?.['@_val']) {
      const v = parseInt(pPr['a:buSzPts']['@_val'], 10)
      if (Number.isFinite(v)) bullet.sizePt = v / 100
    }
  }

  const marLRaw = pPr['@_marL'] != null ? parseInt(pPr['@_marL'], 10) : undefined
  const marRRaw = pPr['@_marR'] != null ? parseInt(pPr['@_marR'], 10) : undefined
  const indentRaw = pPr['@_indent'] != null ? parseInt(pPr['@_indent'], 10) : undefined
  const defTabSzRaw = pPr['@_defTabSz'] != null ? parseInt(pPr['@_defTabSz'], 10) : undefined
  const tabNodes = pPr['a:tabLst']?.['a:tab']
  const tabStops = (Array.isArray(tabNodes) ? tabNodes : tabNodes ? [tabNodes] : [])
    .map((t: any) => ({
      pos: parseInt(t['@_pos'], 10),
      ...(t['@_algn'] ? { algn: String(t['@_algn']) } : {}),
    }))
    .filter((t: { pos: number }) => Number.isFinite(t.pos))
    .sort((a: { pos: number }, b: { pos: number }) => a.pos - b.pos)

  let effBullet = bullet ?? dflt?.bullet

  if (!bullet && effBullet && effBullet.type !== 'none') {
    const tx = (k: string) => pPr[k] !== undefined
    if (tx('a:buFontTx') || tx('a:buSzTx') || tx('a:buClrTx')) {
      effBullet = { ...effBullet }
      if (tx('a:buFontTx')) delete effBullet.font
      if (tx('a:buSzTx')) {
        delete effBullet.sizePct
        delete effBullet.sizePt
      }
      if (tx('a:buClrTx')) delete effBullet.color
    }
  }
  const hasMarL = marLRaw != null && !Number.isNaN(marLRaw)
  const hasMarR = marRRaw != null && !Number.isNaN(marRRaw)
  const hasIndent = indentRaw != null && !Number.isNaN(indentRaw)
  const hasDefTabSz = defTabSzRaw != null && !Number.isNaN(defTabSzRaw)
  const marL = hasMarL ? marLRaw : dflt?.marL
  const indent = hasIndent ? indentRaw : dflt?.indent

  const rtlAttr = pPr['@_rtl']
  const rtl =
    rtlAttr === '1' || rtlAttr === 'true'
      ? true
      : rtlAttr === '0' || rtlAttr === 'false'
        ? false
        : undefined

  const brkFlag = (k: 'hangingPunct' | 'latinLnBrk' | 'eaLnBrk'): boolean | undefined => {
    const v = pPr[`@_${k}`]
    if (v === '1' || v === 'true') return true
    if (v === '0' || v === 'false') return false
    return dflt?.[k]
  }
  const hangingPunct = brkFlag('hangingPunct')
  const latinLnBrk = brkFlag('latinLnBrk')
  const eaLnBrk = brkFlag('eaLnBrk')

  const pPrExplicit: NonNullable<Paragraph['pPrExplicit']> = {
    ...(pPr['@_algn'] ? { align: true } : {}),
    ...(lnSpcNode ? { lnSpc: true } : {}),
    ...(befNode ? { spcBef: true } : {}),
    ...(aftNode ? { spcAft: true } : {}),
    ...(bullet ? { bullet: true } : {}),
    ...(hasMarL ? { marL: true } : {}),
    ...(hasMarR ? { marR: true } : {}),
    ...(hasIndent ? { indent: true } : {}),
    ...(tabStops.length ? { tabLst: true } : {}),
    ...(hasDefTabSz ? { defTabSz: true } : {}),
    ...(pPr['@_hangingPunct'] != null ? { hangingPunct: true } : {}),
    ...(pPr['@_latinLnBrk'] != null ? { latinLnBrk: true } : {}),
    ...(pPr['@_eaLnBrk'] != null ? { eaLnBrk: true } : {}),
  }

  return {
    runs,
    align: pPr['@_algn'] ? alignMap[pPr['@_algn']] : dflt?.align,
    ...(pPr['@_algn'] || dflt?.align != null
      ? { alignSrc: pPr['@_algn'] ? 'paragraph' : (dflt?.src?.align ?? 'inherited') }
      : {}),
    ...(rtl != null ? { rtl } : {}),
    ...(hangingPunct != null ? { hangingPunct } : {}),
    ...(latinLnBrk != null ? { latinLnBrk } : {}),
    ...(eaLnBrk != null ? { eaLnBrk } : {}),
    level,
    pPrExplicit,
    ...(lineHeight != null ? { lineHeight } : {}),
    ...(lineExact != null ? { lineExact } : {}),
    ...(spaceBefore != null ? { spaceBefore } : {}),
    ...(spaceAfter != null ? { spaceAfter } : {}),
    ...(spaceBeforePct != null ? { spaceBeforePct } : {}),
    ...(spaceAfterPct != null ? { spaceAfterPct } : {}),
    ...(effBullet ? { bullet: effBullet } : {}),
    ...(marL != null ? { marL } : {}),
    ...(hasMarR ? { marR: marRRaw } : {}),
    ...(indent != null ? { indent } : {}),
    ...(tabStops.length ? { tabStops } : {}),
    ...(hasDefTabSz ? { defTabSz: defTabSzRaw } : {}),
    ...(defRPr ? { defRPr } : {}),
  }
}

function parseParagraphDefRPr(defRPrNode: any, style: LevelTextStyle): ParagraphDefaultRunProps {
  const typeface = (slot: string): string | undefined => {
    const v = defRPrNode?.[slot]?.['@_typeface']
    return v != null && v !== '' ? String(v) : undefined
  }
  const latinFont = typeface('a:latin')
  const eaFont = typeface('a:ea')
  const csFont = typeface('a:cs')
  const colorNode = nonPlainColorNode(defRPrNode?.['a:solidFill'])
  return {
    ...(style.fontSize != null ? { fontSize: style.fontSize } : {}),
    ...(style.bold != null ? { bold: style.bold } : {}),
    ...(style.italic != null ? { italic: style.italic } : {}),
    ...(style.cap != null ? { cap: style.cap } : {}),
    ...(style.color != null ? { color: style.color } : {}),
    ...(colorNode ? { colorNodeXml: colorNode } : {}),
    ...(latinFont ? { latinFont } : {}),
    ...(eaFont ? { eaFont } : {}),
    ...(csFont ? { csFont } : {}),
  }
}

const CJK_RE =
  /[\u1100-\u11ff\u2e80-\u303e\u3041-\u33ff\u3400-\u9fff\ua960-\ua97f\uac00-\ud7a3\uf900-\ufaff\ufe30-\ufe4f\uff00-\uffef]/

const CS_RE =
  /[\u0590-\u07bf\u08a0-\u08ff\u0900-\u0dff\u0e00-\u0eff\u1000-\u109f\u1780-\u17ff\ufb1d-\ufdff\ufe70-\ufeff]/

const SOURCE_FIELDS = [
  'fontSize',
  'bold',
  'italic',
  'color',
  'latinFont',
  'eaFont',
  'csFont',
  'align',
] as const

function paragraphSources(
  dflt: LevelTextStyle | undefined,
  paraStyle: LevelTextStyle,
): NonNullable<LevelTextStyle['src']> {
  const src: NonNullable<LevelTextStyle['src']> = { ...dflt?.src }
  for (const field of SOURCE_FIELDS) {
    if (paraStyle[field] != null) src[field] = 'paragraph defRPr'
  }
  return src
}

function themeFontSource(ref: string | undefined): string | undefined {
  if (!ref?.startsWith('+')) return undefined
  return ref.startsWith('+mj') ? 'theme major' : 'theme minor'
}

function parseRun(r: any, ctx: ParseContext, dflt?: LevelTextStyle): TextRun {
  const rPr = r['a:rPr'] ?? {}
  const redactLabel = readRedactLabel(rPr)
  const rawT = r['a:t']
  const text = decodeNumericCharRefs(
    typeof rawT === 'string'
      ? rawT
      : rawT == null
        ? ''
        : typeof rawT === 'object'
          ? String(rawT['#text'] ?? '')
          : String(rawT),
  )
  const hlink = rPr['a:hlinkClick']
  const hlinkNamedAction = namedActionOf(hlink?.['@_action'] ? String(hlink['@_action']) : null)
  const hlinkTarget = hlinkNamedAction
    ? `action:${hlinkNamedAction}`
    : hlink?.['@_r:id']
      ? ctx.hlinkRels?.get(String(hlink['@_r:id']))
      : undefined
  const fill = rPr['a:solidFill']

  let gradient: TextRun['gradient']
  if (rPr['a:gradFill'] && typeof rPr['a:gradFill'] === 'object') {
    const g = parseFill(rPr, ctx)
    if (g?.type === 'gradient' && g.stops.length) {
      gradient = {
        stops: g.stops,
        ...(g.angle != null ? { angle: g.angle } : {}),
        ...(g.scaled ? { scaled: true } : {}),
      }
    }
  }

  const color =
    (fill ? resolveColorNode(fill, ctx) : undefined) ??
    gradient?.stops[Math.floor(gradient.stops.length / 2)]?.color ??
    (hlinkTarget ? ctx.theme?.colors?.hlink : undefined) ??
    dflt?.color

  const srgb = fill?.['a:srgbClr']
  const srgbHasMods =
    srgb != null && typeof srgb === 'object' && Object.keys(srgb).some((k) => k.startsWith('a:'))
  const colorFollowsTheme = color != null && (!(fill && srgb) || srgbHasMods)
  const colorInherited = color != null && !fill

  const highlightNode = rPr['a:highlight']
  const highlight = highlightNode ? resolveColorNode(highlightNode, ctx) : undefined
  const langScript = eaScriptOfLang
  const runLangScript = langScript(rPr['@_altLang']) ?? langScript(rPr['@_lang'])

  const ownLang = rPr['@_altLang'] != null || rPr['@_lang'] != null
  const eaLang = ownLang ? (runLangScript ?? 'none') : dflt?.eaLang

  const eaScript: EaScript | undefined =
    runLangScript ??
    (/[\u3040-\u30ff\u31f0-\u31ff]/.test(text)
      ? 'ja'
      : /[\uac00-\ud7af\u1100-\u11ff]/.test(text)
        ? 'ko'
        : undefined) ??
    dflt?.eaScript ??
    (/[\u3400-\u9fff\uf900-\ufaff]/.test(text) ? 'han' : undefined)

  const latin =
    resolveFontRef(rPr['a:latin']?.['@_typeface'], ctx.theme, eaScript) ?? dflt?.latinFont

  const ea =
    resolveFontRef(rPr['a:ea']?.['@_typeface'] ?? dflt?.eaFontRef, ctx.theme, eaScript) ??
    dflt?.eaFont
  const cs = resolveFontRef(rPr['a:cs']?.['@_typeface'], ctx.theme, eaScript) ?? dflt?.csFont
  const sym = resolveFontRef(rPr['a:sym']?.['@_typeface'], ctx.theme)

  const puaOnly =
    sym != null && /^[\uf000-\uf0ff]+$/.test(text.replace(/\s+/g, '')) && !!text.trim()

  const CHARSET_SCRIPT: Record<number, 'ja' | 'ko' | 'sc' | 'tc'> = {
    128: 'ja',
    129: 'ko',
    130: 'ko',
    134: 'sc',
    136: 'tc',
  }
  const charsetOf = (bucket: string): ('ja' | 'ko' | 'sc' | 'tc') | undefined => {
    if (runLangScript) return runLangScript
    if (rPr[bucket]?.['@_typeface'] == null) return undefined
    const v = rPr[bucket]['@_charset']
    if (v == null) return undefined
    const n = parseInt(String(v), 10)
    return Number.isFinite(n) ? CHARSET_SCRIPT[n & 0xff] : undefined
  }

  const charsetAttrOf = (bucket: string): ('ja' | 'ko' | 'sc' | 'tc') | undefined => {
    const v = rPr[bucket]?.['@_charset']
    if (rPr[bucket]?.['@_typeface'] == null || v == null) return undefined
    const n = parseInt(String(v), 10)
    return Number.isFinite(n) ? CHARSET_SCRIPT[n & 0xff] : undefined
  }
  const csPair =
    cs != null ? { f: cs, cset: charsetOf('a:cs'), decl: charsetAttrOf('a:cs') } : undefined
  const eaPair =
    ea != null ? { f: ea, cset: charsetOf('a:ea'), decl: charsetAttrOf('a:ea') } : undefined
  const latinPair =
    latin != null
      ? { f: latin, cset: charsetOf('a:latin'), decl: charsetAttrOf('a:latin') }
      : undefined
  const picked = puaOnly
    ? sym != null
      ? { f: sym, cset: undefined, decl: undefined }
      : undefined
    : ((CS_RE.test(text)
        ? (csPair ?? latinPair ?? eaPair)
        : CJK_RE.test(text)
          ? (eaPair ?? latinPair)
          : (latinPair ?? eaPair)) ??
      (ctx.theme?.minorFont != null
        ? { f: ctx.theme.minorFont, cset: undefined, decl: undefined }
        : undefined))
  const fontFamily = picked?.f

  const latinFamily =
    picked && picked === eaPair && latinPair && latinPair.f !== picked.f ? latinPair.f : undefined

  const fontScriptHint = CJK_RE.test(text) ? picked?.cset : picked?.decl
  const bAttr = rPr['@_b']
  const iAttr = rPr['@_i']

  let outline: TextRun['outline']
  const lnNode = rPr['a:ln']
  if (lnNode && typeof lnNode === 'object' && lnNode['a:solidFill']) {
    const lnColor = resolveColorNode(lnNode['a:solidFill'], ctx)
    if (lnColor) {
      const w = lnNode['@_w'] != null ? parseInt(lnNode['@_w'], 10) : 9525
      outline = { color: lnColor, widthEmu: Number.isFinite(w) ? w : 9525 }
    }
  }
  const runShadow = parseShadow(rPr, ctx) ?? dflt?.shadow
  const runGlow = parseGlow(rPr, ctx)
  const reflection = rPr['a:effectLst']?.['a:reflection'] != null
  const uAttr = rPr['@_u']
  const strikeAttr = rPr['@_strike']
  const hasStrike = strikeAttr !== undefined && strikeAttr !== 'noStrike'
  const latinRaw = rPr['a:latin']?.['@_typeface']
  const eaRaw = rPr['a:ea']?.['@_typeface']
  const csRaw = rPr['a:cs']?.['@_typeface']

  const linkUnderline = hlinkTarget != null && uAttr === undefined
  const inherited = (field: keyof NonNullable<LevelTextStyle['src']>, has: boolean) =>
    has ? (dflt?.src?.[field] ?? 'inherited') : 'default'
  const fontSource = (): string => {
    if (picked === undefined) return 'default'
    if (puaOnly) return 'run'
    const slot =
      picked === csPair
        ? 'a:cs'
        : picked === eaPair
          ? 'a:ea'
          : picked === latinPair
            ? 'a:latin'
            : null
    if (slot === null) return 'theme minor'
    const own = rPr[slot]?.['@_typeface']
    if (own != null) return themeFontSource(String(own)) ?? 'run'
    const ref =
      slot === 'a:latin' ? dflt?.latinFontRef : slot === 'a:ea' ? dflt?.eaFontRef : undefined
    const layer =
      slot === 'a:latin'
        ? dflt?.src?.latinFont
        : slot === 'a:ea'
          ? dflt?.src?.eaFont
          : dflt?.src?.csFont
    return [themeFontSource(ref), layer ?? 'inherited'].filter(Boolean).join(' via ')
  }
  const styleSrc: RunStyleSource = {
    fontSize: rPr['@_sz'] ? 'run' : inherited('fontSize', dflt?.fontSize != null),
    bold: bAttr != null ? 'run' : inherited('bold', dflt?.bold != null),
    italic: iAttr != null ? 'run' : inherited('italic', dflt?.italic != null),
    color:
      fill || gradient
        ? 'run'
        : hlinkTarget && ctx.theme?.colors?.hlink
          ? 'theme hlink'
          : inherited('color', dflt?.color != null),
    fontFamily: fontSource(),
  }
  return {
    text,
    styleSrc,
    bold: bAttr != null ? bAttr === '1' || bAttr === 'true' : !!dflt?.bold,
    ...(bAttr == null ? { boldImplicit: true } : {}),
    italic: iAttr != null ? iAttr === '1' || iAttr === 'true' : !!dflt?.italic,
    ...(iAttr == null ? { italicImplicit: true } : {}),
    ...(() => {
      const cap = rPr['@_cap'] != null ? String(rPr['@_cap']) : dflt?.cap
      return cap && cap !== 'none' ? { cap } : {}
    })(),
    ...(rPr['@_cap'] != null ? { capExplicit: String(rPr['@_cap']) } : {}),
    underline: (uAttr !== undefined && uAttr !== 'none') || linkUnderline,
    ...(uAttr !== undefined && uAttr !== 'none' ? { underlineStyle: String(uAttr) } : {}),
    ...(uAttr === 'none' ? { underlineExplicitNone: true } : {}),
    ...(linkUnderline ? { underlineImplicit: true } : {}),

    ...(redactLabel ? { redact: redactLabel } : {}),
    ...(hasStrike ? { strike: true, strikeStyle: String(strikeAttr) } : {}),
    ...(strikeAttr === 'noStrike' ? { strikeExplicitNone: true } : {}),
    ...(latinRaw ? { latinFont: String(latinRaw) } : {}),
    ...(eaRaw ? { eaFont: String(eaRaw) } : {}),
    ...(csRaw ? { csFont: String(csRaw) } : {}),
    ...(!latinRaw && !eaRaw ? { fontImplicit: true } : {}),
    fontSize: rPr['@_sz'] ? parseInt(rPr['@_sz'], 10) / 100 : dflt?.fontSize,
    ...(rPr['@_sz'] ? {} : { fontSizeImplicit: true }),
    ...(rPr['@_spc'] ? { letterSpacing: parseInt(rPr['@_spc'], 10) / 100 } : {}),
    ...(rPr['@_kern'] != null ? { kern: (parseInt(rPr['@_kern'], 10) || 0) / 100 } : {}),
    ...(rPr['@_baseline'] ? { baseline: parseInt(rPr['@_baseline'], 10) / 1000 } : {}),
    fontFamily,
    ...(latinFamily ? { latinFamily } : {}),
    ...(fontScriptHint != null ? { fontScriptHint } : {}),
    ...(eaLang ? { eaLang } : {}),
    ...(rPr['@_lang'] != null ? { lang: String(rPr['@_lang']) } : {}),
    ...(rPr['@_altLang'] != null ? { altLang: String(rPr['@_altLang']) } : {}),
    color,
    ...(colorFollowsTheme ? { colorFollowsTheme } : {}),

    ...(fill && !(srgb != null && !srgbHasMods)
      ? (() => {
          const raw = colorNodeXml(fill)
          return raw ? { colorNodeXml: raw } : {}
        })()
      : {}),
    ...(colorInherited ? { colorInherited } : {}),
    ...(highlight ? { highlight } : {}),
    ...(outline ? { outline } : {}),
    ...(runShadow ? { shadow: runShadow } : {}),
    ...(gradient ? { gradient } : {}),
    ...(runGlow ? { glow: runGlow } : {}),
    ...(reflection ? { reflection: true } : {}),
    ...(hlink && (hlink['@_r:id'] != null || hlinkNamedAction)
      ? {
          hyperlinkRId: String(hlink['@_r:id'] ?? ''),
          ...(hlinkTarget ? { hyperlink: hlinkTarget } : {}),
          ...(hlink['@_action'] ? { hyperlinkAction: String(hlink['@_action']) } : {}),
          ...(hlink['@_tooltip'] ? { hyperlinkTooltip: String(hlink['@_tooltip']) } : {}),
        }
      : {}),
  }
}

export interface DecorationOptions {

  hfTypes?: Set<string>

  slideNum?: number

  hideShapes?: boolean
}

export function parseDecorations(
  xml: string,
  ctx: ParseContext,
  opts: DecorationOptions = {},
): SlideElement[] {
  let scan: ReturnType<typeof scanSlide>
  try {
    scan = scanSlide(xml)
  } catch {
    return []
  }
  const out: SlideElement[] = []
  scan.elements.forEach((sp, idx) => {
    const fragXml = xml.slice(sp.start, sp.end)

    const anchor: ByteAnchor = { spIndex: -(idx + 1), originalXml: '', range: [0, 0] }
    const el = parseShapeFragment(sp, fragXml, anchor, ctx)
    if (!el || el.type === 'passthrough') return
    const ph = (el as { placeholder?: string }).placeholder
    if (ph !== undefined) {
      if (!opts.hfTypes?.has(ph)) return
    } else if (/<p:ph[\s/>]/.test(fragXml) || opts.hideShapes) {

      return
    }
    if (opts.slideNum != null) substituteSlideNum(el, opts.slideNum)
    out.push(el)
  })
  return out
}

function substituteSlideNum(el: SlideElement, num: number): void {
  if (el.type === 'group') {
    for (const c of (el as GroupElement).children) substituteSlideNum(c, num)
    return
  }
  const text = (el as TextElement).text
  if (!text) return
  for (const p of text.paragraphs) {
    for (const r of p.runs) {
      if (r.field === 'slidenum') r.text = String(num)
    }
  }
}

function intOr(v: any, dflt: number): number {
  if (v === undefined || v === null) return dflt
  const n = parseInt(v, 10)
  return Number.isNaN(n) ? dflt : n
}

export { EMU_PER_PT }
