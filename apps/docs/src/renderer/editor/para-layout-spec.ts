import type { Node as PmNode } from '@tiptap/pm/model'
import { textParaLineBox } from '../text-layout/para-line-box'
import {
  asciiOnlyCjkFace,
  autoSpacingPt,
  cjkDeclaredLineFactor,
  cjkScriptRanges,
  cssCsFontFamily,
  cssExactLineCap,
  cssFontFamily,
  cssGridSpacingPt,
  cssLeadTop,
  cssLineHeight,
  cssRunFontFamily,
  cutAdjustedAlias,
  emptyEaSlotHangulFactor,
  facesDiffer,
  fontBoxCss,
  isCjkFontName,
  isEaLayoutFace,
  lineHeightFactor,
  nonCjkInkRanges,
  paraLineFactorCss,
  runLatinFactorFaces,
  SPACE_ONLY_RE,
  spaceBeforeProp,
  textHasCjk,
  textHasComplexScript,
  textHasHangul,
  textHasLatinInk,
  inheritedMarkFace,
  inheritedSlotFace,
  latinViaEastAsiaSlotOn,
  runSlotFaces,
} from '../line-metrics'
import type {
  NoteRun,
  ParaFormat,
  ParaFrame,
  ParaFrameBox,
  Run,
  TextFlowDirection,
} from '@neuprose/docx-engine'
import { inferredBidi } from './direction'
import { t } from '../i18n/locale'
import { textAlignDecl } from './text-effects'
import {
  PARA_BORDER_SHADOW,
  paraBorderCss,
  paraBorderLinesWithPad,
  paraBorderPadding,
  paraBorderPaddingDecls,
  paraBorderShadowDecls,
} from './para-border-css'
import { paraFrameCss } from './para-frame'
import { DK_SIDE, dkBackground, dkBorder } from './dark-page'
import { fillInk } from './shading-ink'
import { quarterTurnInsetPx } from './image-rotation'

export type LayoutRunAttrs = {
  font?: string | null
  fontAscii?: string | null
  eastAsiaFont?: string | null
  csFont?: string | null
  cs?: boolean | null
  sizeHalfPoints?: number | null
  csSize?: number | null
  eaSlotEmpty?: boolean | null
  rawRPr?: string | null
}

export interface LayoutRun {
  kind: 'text' | 'break' | 'image' | 'other'
  text: string

  attrs: LayoutRunAttrs | null

  bare: boolean
  bold: boolean
  italic: boolean
  pageOrColBreak: boolean
}

export interface LayoutPara {
  text: string
  runs: LayoutRun[]
  childCount: number
  lineRule?: 'auto' | 'atLeast' | 'exact' | null
}

export function slotLaidAttrs<T extends LayoutRunAttrs>(attrs: T): T {
  if (!latinViaEastAsiaSlotOn() || (!attrs.font && !attrs.fontAscii)) return attrs
  const slot = runSlotFaces(attrs)
  return {
    ...attrs,
    font: slot.eastAsia,
    fontAscii: attrs.fontAscii ? slot.ascii : attrs.fontAscii,
    eastAsiaFont: attrs.eastAsiaFont ? slot.eastAsia : attrs.eastAsiaFont,
  }
}

export function layoutParaOf(node: {
  attrs?: Record<string, unknown>
  textContent?: string
  childCount?: number
  descendants?: PmNode['descendants']
}): LayoutPara {
  const runs: LayoutRun[] = []
  node.descendants?.((child) => {
    if (child.isText) {
      const mark = child.marks.find((m) => m.type.name === 'docTextStyle')
      runs.push({
        kind: 'text',
        text: child.text ?? '',
        attrs: mark ? slotLaidAttrs(mark.attrs as LayoutRunAttrs) : null,
        bare: child.marks.length === 0,
        bold: child.marks.some((m) => m.type.name === 'bold'),
        italic: child.marks.some((m) => m.type.name === 'italic'),
        pageOrColBreak: false,
      })
      return false
    }
    const name = child.type.name
    runs.push({
      kind: name === 'hardBreak' ? 'break' : name === 'docInlineImage' ? 'image' : 'other',
      text: '',
      attrs: null,
      bare: false,
      bold: false,
      italic: false,
      pageOrColBreak: name === 'hardBreak' && !!(child.attrs.pageBreak || child.attrs.colBreak),
    })
    return true
  })
  return {
    text: node.textContent ?? '',
    runs,
    childCount: node.childCount ?? 0,
    lineRule: node.attrs?.lineRule as LayoutPara['lineRule'],
  }
}

export function isSpaceOnlyParagraph(para: LayoutPara): boolean {
  if (!para.childCount || !SPACE_ONLY_RE.test(para.text)) return false
  return para.runs.every((r) => r.kind === 'text' || r.pageOrColBreak)
}

function isBreakOnlyParagraph(para: LayoutPara): boolean {
  return para.runs.length > 0 && para.runs.every((r) => r.kind === 'break')
}

export function markSizeHalfPoints(
  attrs: Record<string, unknown> | null | undefined,
): number | null {
  return (attrs?.sizeHalfPoints ?? attrs?.csSize ?? null) as number | null
}

export function strutHalfPoints(para: LayoutPara): { halfPoints: number; mixed: boolean } | null {
  let min: number | null = null
  let mixed = false
  for (const r of para.runs) {
    if (r.kind !== 'text') continue

    if (SPACE_ONLY_RE.test(r.text)) continue
    const sz = markSizeHalfPoints(r.attrs)
    if (sz != null) min = Math.min(min ?? Infinity, sz)
    else if (!r.bare) mixed = true
    else return null
  }
  return min === null ? null : { halfPoints: min, mixed }
}

export const STRUT_MIXED_CLASS = 'doc-strut-mixed'

export function declaredCjkStrutClass(para: LayoutPara): string | undefined {
  if (!textHasCjk(para.text)) return undefined
  const twoFaces = para.runs.some(
    (r) =>
      r.kind === 'text' && textHasCjk(r.text) && facesDiffer(r.attrs?.fontAscii, r.attrs?.font),
  )
  return twoFaces ? 'doc-grid-strut' : undefined
}

function inkRuns(para: LayoutPara): LayoutRun[] {
  return para.runs.filter((r) => r.kind === 'text' && !SPACE_ONLY_RE.test(r.text))
}

function oneRunSize(runs: LayoutRun[]): boolean {
  let size: number | null | undefined
  for (const r of runs) {
    const sz = markSizeHalfPoints(r.attrs)
    if (size === undefined) size = sz
    else if (size !== sz) return false
  }
  return true
}

export function paraMixedFaceClass(para: LayoutPara, factor: string): string | undefined {
  const max = Number(factor)
  if (!Number.isFinite(max) || textHasCjk(para.text)) return undefined
  const runs = inkRuns(para)
  if (!oneRunSize(runs)) return undefined
  const mixed = runs.some((r) =>
    runLatinFactorFaces(r.text, r.attrs?.fontAscii, r.attrs?.csFont, r.attrs?.cs).some(
      (family) => family && lineHeightFactor(family) < max - 1e-3,
    ),
  )
  return mixed ? 'doc-mixed-face' : undefined
}

export function paraCsMixedClass(para: LayoutPara): string | undefined {
  const text = para.text
  if (para.lineRule === 'exact' || para.lineRule === 'atLeast') return undefined
  if (!textHasComplexScript(text) || !/[A-Za-z]/.test(text) || textHasCjk(text)) return undefined
  const runs = inkRuns(para)
  if (!oneRunSize(runs)) return undefined
  const csRun = runs.some((r) => r.attrs?.csFont && textHasComplexScript(r.text))
  return csRun ? 'doc-cs-mixed' : undefined
}

export function paraCutAdjustedClass(para: LayoutPara): string | undefined {
  if (para.lineRule === 'exact' || para.lineRule === 'atLeast') return undefined
  if (textHasCjk(para.text)) return undefined
  const runs = inkRuns(para)
  if (!oneRunSize(runs)) return undefined
  const cutRun = runs.some(
    (r) =>
      r.attrs?.fontAscii &&
      (r.bold || r.italic) &&
      cutAdjustedAlias(cssRunFontFamily(String(r.attrs.fontAscii), null)),
  )
  return cutRun ? 'doc-cut-adjusted' : undefined
}

export function latinParaFactor(para: LayoutPara, scriptVar: string, latinInkOnly = false): string {
  let declaredMax = 0
  let undeclared = false
  for (const r of para.runs) {
    if (r.kind !== 'text') continue
    if (latinInkOnly && !textHasLatinInk(r.text)) continue

    if (latinInkOnly && r.attrs && asciiOnlyCjkFace(r.attrs)) continue

    for (const family of runLatinFactorFaces(
      r.text,
      r.attrs?.fontAscii,
      r.attrs?.csFont,
      r.attrs?.cs,
    )) {
      if (family) declaredMax = Math.max(declaredMax, lineHeightFactor(family))
      else undeclared = true
    }
  }

  const inherited = inheritedSlotFace()
  const inheritedVar = inherited && undeclared ? String(lineHeightFactor(inherited)) : scriptVar
  if (declaredMax <= 0) return inheritedVar
  return undeclared ? `max(${inheritedVar}, ${declaredMax})` : String(declaredMax)
}

export function paraComplexScriptFamily(para: LayoutPara): string | null {
  const text = para.text
  if (!textHasComplexScript(text) || /[A-Za-z]/.test(text) || textHasCjk(text)) return null
  let family: string | null = null
  for (const r of inkRuns(para)) {
    const cs = r.attrs?.csFont ? String(r.attrs.csFont) : null
    if (!cs) return null

    const chain = cssCsFontFamily(
      cs,
      r.attrs?.fontAscii ? String(r.attrs.fontAscii) : undefined,
      r.attrs?.font ? String(r.attrs.font) : undefined,
    )
    if (family === null) family = chain
    else if (family !== chain) return null
  }
  return family
}

export function paraRunFontFamily(para: LayoutPara): string | null {
  let first: string | null = null
  for (const r of para.runs) {
    if (r.kind !== 'text') continue
    const ea = r.attrs?.font ? String(r.attrs.font) : null
    const ascii = r.attrs?.fontAscii ? String(r.attrs.fontAscii) : null
    if (!ea && !ascii) return null

    first ??= cssRunFontFamily(ascii, ea)
  }
  return first
}

export function paraDeclaredFontFamily(para: LayoutPara): string | null {
  return paraComplexScriptFamily(para) ?? paraRunFontFamily(para)
}

export function paraMixedDeclaredCjk(para: LayoutPara): boolean {
  let declaredCjk = false
  let inherited = false
  for (const r of para.runs) {
    if (r.kind !== 'text') continue
    const family = r.attrs?.font ?? r.attrs?.fontAscii
    if (!family) inherited = true
    else if (isEaLayoutFace(family)) declaredCjk = true
    if (declaredCjk && inherited) return true
  }
  return false
}

export function eaStrutClass(para: LayoutPara): string | undefined {
  if (paraMixedDeclaredCjk(para)) return 'doc-grid-strut'
  return textHasCjk(para.text) ? 'doc-ea-strut' : undefined
}

export function paraLineFactor(para: LayoutPara): string {
  const scriptVar = paraLineFactorCss(para.text)
  if (!textHasCjk(para.text)) return latinParaFactor(para, scriptVar)
  let declaredMax = 0
  let undeclaredCjk = false
  for (const r of para.runs) {
    if (r.kind !== 'text' || !textHasCjk(r.text)) continue
    const attrs = r.attrs

    const family =
      attrs?.eaSlotEmpty === true || (attrs && asciiOnlyCjkFace(attrs))
        ? null
        : (attrs?.font ?? attrs?.fontAscii)
    const emptySlotKr =
      attrs?.eaSlotEmpty === true ? emptyEaSlotHangulFactor(attrs.font ?? null, r.text) : null
    if (emptySlotKr !== null) declaredMax = Math.max(declaredMax, emptySlotKr)
    else if (family && isEaLayoutFace(family)) {
      declaredMax = Math.max(declaredMax, cjkDeclaredLineFactor(family) ?? lineHeightFactor(family))
    } else undeclaredCjk = true
  }
  if (declaredMax <= 0) return scriptVar
  return undeclaredCjk ? `max(${scriptVar}, ${declaredMax})` : String(declaredMax)
}

export function pictureMarkLineFactor(
  latin: string | null,
  eastAsia: string | null,
): string | null {
  if (latin) return String(lineHeightFactor(latin))
  if (eastAsia && isEaLayoutFace(eastAsia))
    return String(cjkDeclaredLineFactor(eastAsia) ?? lineHeightFactor(eastAsia))
  return null
}

export type RunFactorRange = { from: number; to: number; style: string }

export function perLineFactors(
  node: PmNode,
  para: LayoutPara = layoutParaOf(node),
): { strut: string; runs: RunFactorRange[] } | null {
  const text = node.textContent
  if (node.attrs.lineRule === 'exact' || !textHasCjk(text) || !textHasLatinInk(text)) return null
  const scriptVar = paraLineFactorCss(text)
  const lh = cssLineHeight(
    (node.attrs.lineRule as 'auto' | 'atLeast' | 'exact' | null) ?? undefined,
    node.attrs.lineRawTwips != null ? Number(node.attrs.lineRawTwips) : undefined,
    node.attrs.lineSpacing ? Number(node.attrs.lineSpacing) : undefined,
  )
  const runs: RunFactorRange[] = []
  let offset = 0
  let cjkOnLatinFace = true
  node.forEach((child) => {
    if (child.isText && child.text) {
      const mark = child.marks.find((m) => m.type.name === 'docTextStyle')
      const asciiCjk = mark ? asciiOnlyCjkFace(mark.attrs) : null
      const family =
        mark?.attrs.eaSlotEmpty === true || asciiCjk
          ? null
          : ((mark?.attrs.font ?? mark?.attrs.fontAscii) as string | null | undefined)
      const emptySlotKr =
        mark?.attrs.eaSlotEmpty === true
          ? emptyEaSlotHangulFactor(mark.attrs.font as string | null, child.text)
          : null
      const factor =
        emptySlotKr !== null
          ? String(emptySlotKr)
          : family && isEaLayoutFace(family)
            ? String(cjkDeclaredLineFactor(family) ?? lineHeightFactor(family))
            : scriptVar
      if (textHasCjk(child.text) && !(family && !isEaLayoutFace(family) && emptySlotKr === null))
        cjkOnLatinFace = false
      const style = `--doc-line-factor:${factor}${lh ? `;line-height:${lh}` : ''}`
      for (const r of cjkScriptRanges(child.text)) {
        runs.push({ from: offset + r.from, to: offset + r.to, style })
      }

      if (asciiCjk) {
        const lift = `--doc-line-factor:${lineHeightFactor(asciiCjk)}${lh ? `;line-height:${lh}` : ''}`
        for (const r of nonCjkInkRanges(child.text)) {
          runs.push({ from: offset + r.from, to: offset + r.to, style: lift })
        }
      }
    }
    offset += child.nodeSize
  })
  const strut = latinParaFactor(para, 'var(--doc-line-factor-latin,1.2)', true)

  return { strut: cjkOnLatinFace ? `min(${strut}, ${scriptVar})` : strut, runs }
}

const CLIPBOARD_PARA_ATTR_TYPES: Record<string, 'string' | 'number' | 'boolean'> = {
  styleId: 'string',
  align: 'string',
  lineSpacing: 'number',
  lineRule: 'string',
  lineRawTwips: 'number',
  snapToGrid: 'boolean',
  indentLeft: 'number',
  indentRight: 'number',
  indentFirstLine: 'number',
  indentFirstLineChars: 'number',
  spaceBefore: 'number',
  spaceAfter: 'number',
  spaceBeforeAuto: 'boolean',
  spaceAfterAuto: 'boolean',
  contextualSpacing: 'boolean',
  keepNext: 'boolean',
  keepLines: 'boolean',
  widowControl: 'boolean',
  suppressLineNumbers: 'boolean',
  pageBreakBefore: 'boolean',
  bidi: 'boolean',
  bidiInherited: 'boolean',
  bidiInferred: 'boolean',
  autoSpace: 'boolean',
  wordWrap: 'boolean',
  overflowPunct: 'boolean',
  eaLang: 'string',
  shadingFill: 'string',
  shadingDisplay: 'string',
  shadingClear: 'boolean',
  borderReset: 'string',
  frameBox: 'string',
  emptyRunSize: 'number',
  emptyRunFont: 'string',
  markSize: 'number',
  borders: 'string',
  borderLines: 'string',
  borderPad: 'string',
  outlineOnly: 'boolean',
  tabStops: 'string',
  dropCap: 'string',
  frame: 'string',
  textDirection: 'string',

  kind: 'string',
  ilvl: 'number',
}

function clipboardParaPayload(attrs: Record<string, unknown>): string | null {
  const clip: Record<string, unknown> = {}
  for (const key of Object.keys(CLIPBOARD_PARA_ATTR_TYPES)) {
    const v = attrs[key]
    if (v == null) continue

    if (
      v === false &&
      (key === 'pageBreakBefore' ||
        key === 'bidi' ||
        key === 'bidiInherited' ||
        key === 'bidiInferred')
    ) {
      continue
    }
    clip[key] = v
  }
  return Object.keys(clip).length > 0 ? JSON.stringify(clip) : null
}

export function clipboardParaAttrs(el: HTMLElement): Record<string, unknown> | null {
  const raw = el.getAttribute?.('data-para')
  if (!raw) return null
  let parsed: unknown
  try {
    parsed = JSON.parse(raw)
  } catch {
    return null
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) return null
  const attrs: Record<string, unknown> = {}
  for (const [key, type] of Object.entries(CLIPBOARD_PARA_ATTR_TYPES)) {
    const v = (parsed as Record<string, unknown>)[key]
    if (typeof v !== type && !(key === 'autoSpace' && (v === 'latin' || v === 'digits'))) continue
    if (type === 'number' && !Number.isFinite(v)) continue
    attrs[key] = v
  }
  return Object.keys(attrs).length > 0 ? attrs : null
}

function isPictureOnlyContent(node: {
  childCount?: number
  descendants?: PmNode['descendants']
}): boolean {
  if (!node.descendants) return false
  let ok = true
  node.descendants((child) => {
    if (child.type.name !== 'docInlineImage' || child.attrs.wrap || child.attrs.rule) ok = false
    return false
  })
  return ok
}

export function isBandOffsetPicture(attrs: Record<string, unknown>): boolean {
  if (attrs.wrap !== 'topBottom' || attrs.offsetYEmu == null) return false
  if (attrs.relV === 'page' || attrs.relV === 'margin') return false
  if (Number(attrs.offsetYEmu) <= 0) return false
  return !quarterTurnInsetPx(
    Number(attrs.widthPx),
    Number(attrs.heightPx),
    attrs.rotDeg as number | null,
  )
}

function hostsBandOffsetPicture(node: { descendants?: PmNode['descendants'] }): boolean {
  if (!node.descendants) return false
  let found = false
  node.descendants((child) => {
    if (child.type.name === 'docInlineImage' && isBandOffsetPicture(child.attrs)) found = true
    return !found
  })
  return found
}

function hostsColumnAnchoredPicture(node: { descendants?: PmNode['descendants'] }): boolean {
  if (!node.descendants) return false
  let found = false
  node.descendants((child) => {
    if (
      child.type.name === 'docInlineImage' &&
      child.attrs.wrap &&
      child.attrs.relH !== 'page' &&
      child.attrs.relH !== 'margin'
    )
      found = true
    return !found
  })
  return found
}

interface TblParaProps {
  align?: string
  spaceBefore?: number
  spaceAfter?: number
  line?: { rule: 'auto' | 'atLeast' | 'exact'; raw: number }
}

function tblParaOf(attrs: Record<string, unknown>): TblParaProps | undefined {
  if (typeof attrs.tblPara !== 'string') return undefined
  try {
    return JSON.parse(attrs.tblPara) as TblParaProps
  } catch {
    return undefined
  }
}

export interface ParaLayoutNode {
  attrs: Record<string, unknown>
  textContent?: string
  childCount?: number
  firstChild?: PmNode | null
  descendants?: PmNode['descendants']
}

export interface ParaLayoutOptions {
  includeIndent?: boolean
  listGeometry?: boolean
}

export interface ParaLayoutSpec {
  classes: string[]
  styles: string[]
  attrs: Record<string, string>
}

export function toStyleString(spec: ParaLayoutSpec): string {
  return spec.styles.join(';')
}

export function toAttrs(spec: ParaLayoutSpec): Record<string, string> {
  const attrs = { ...spec.attrs }
  if (spec.classes.length > 0) attrs['class'] = spec.classes.join(' ')
  if (spec.styles.length > 0) attrs['style'] = toStyleString(spec)
  return attrs
}

function numOrNull(v: unknown): number | null {
  return v == null ? null : Number(v)
}

export type ParaLayoutKind = 'body' | 'cell' | 'textbox' | 'hf' | 'note'

export interface ParaLayoutContext {
  kind: ParaLayoutKind

  includeIndent?: boolean
  listGeometry?: boolean

  anchorHost?: boolean

  styleSizeHalfPoints?: number | null
}

export interface LayoutParaFormat {
  align?: string | null
  bidi?: boolean | null
  bidiInferred?: boolean | null
  autoSpace?: unknown
  wordWrap?: boolean | null
  lineRule?: 'auto' | 'atLeast' | 'exact' | null
  lineRawTwips?: number | null
  lineSpacing?: number | null

  tableStyleLine?: { rule: 'auto' | 'atLeast' | 'exact'; raw: number } | null
  snapToGrid?: boolean | null
  indentLeft?: number | null
  indentRight?: number | null
  indentFirstLine?: number | null
  indentFirstLineChars?: number | null
  spaceBefore?: number | null
  spaceAfter?: number | null
  spaceBeforeAuto?: boolean | null
  spaceAfterAuto?: boolean | null
  contextualSpacing?: boolean | null
  emptyRunSize?: number | null
  emptyRunFont?: string | null

  picOnly: boolean
}

export interface LineBoxSpec {
  classes: string[]
  styles: string[]
}

export function lineBoxSpec(
  para: LayoutPara,
  fmt: LayoutParaFormat,
  ctx: ParaLayoutContext,
): LineBoxSpec {
  const { kind } = ctx
  const hf = kind === 'hf'

  const note = kind === 'note'
  const classes: string[] = []
  const styles: string[] = []
  const text = para.text

  if (fmt.bidi || fmt.bidiInferred) {
    styles.push('direction:rtl', 'unicode-bidi:isolate')
  } else {

    styles.push('direction:ltr')
  }

  if (kind === 'body' && fmt.autoSpace != null && fmt.autoSpace !== true) {
    styles.push('text-autospace:no-autospace')
  }

  if (kind !== 'cell' && !hf && !note && fmt.align) styles.push(textAlignDecl(String(fmt.align)))

  // glyphs fall through to another font — EA "Times New Roman" lays at 1.15em);

  const spaceOnly = isSpaceOnlyParagraph(para)
  if (text && !spaceOnly) {

    if (textHasHangul(text) && fmt.wordWrap !== false) {
      styles.push('word-break:keep-all', 'overflow-wrap:anywhere')
    }
    const box = textParaLineBox(para, { fontBox: true, leadGapZero: true, strut: !note })
    const strut = strutHalfPoints(para)

    if (hf && ctx.styleSizeHalfPoints && (!strut || strut.mixed)) {
      styles.push(`--doc-base-fs:${ctx.styleSizeHalfPoints / 2}pt`)
      if (!strut) styles.push(`font-size:${ctx.styleSizeHalfPoints / 2}pt`)
    }
    styles.push(...box.styles)
    classes.push(...box.classes)
  } else {

    if (fmt.emptyRunSize) styles.push(`font-size:${fmt.emptyRunSize / 2}pt`)
    else if (hf && ctx.styleSizeHalfPoints)
      styles.push(`font-size:${ctx.styleSizeHalfPoints / 2}pt`)

    const fam = inheritedMarkFace(fmt.emptyRunFont ?? null)
    if (fam) {
      const chain = cssFontFamily(fam)
      styles.push(
        `--doc-line-factor:${lineHeightFactor(fam)}`,
        `font-family:${chain}`,
        ...fontBoxCss(chain),
      )
      if (isCjkFontName(fam)) styles.push('--doc-lead-gap:0px')
    } else if (kind !== 'cell' && (!para.childCount || spaceOnly || isBreakOnlyParagraph(para))) {

      styles.push('--doc-line-factor:var(--doc-line-factor-latin,1.2)')
    }
  }
  if (note) return { classes, styles }
  if (hf) {

    const lh = hfParaLineHeightCss(fmt)
    if (lh) styles.push(`line-height:${lh}`)
    else if (styles.some((d) => d.startsWith('--doc-line-factor:')))
      styles.push(`line-height:${HF_FACE_LINE_HEIGHT}`)
  }
  const ownLine = fmt.lineRule != null || fmt.lineRawTwips != null || !!fmt.lineSpacing
  const tblLine = !ownLine ? fmt.tableStyleLine : undefined
  const lineRule = fmt.lineRule ?? tblLine?.rule ?? undefined
  const lineRawTwips =
    fmt.lineRawTwips != null
      ? fmt.lineRawTwips
      : tblLine && tblLine.rule !== 'auto'
        ? tblLine.raw
        : undefined
  const lineSpacing = fmt.lineSpacing
    ? fmt.lineSpacing
    : tblLine?.rule === 'auto'
      ? Math.round((tblLine.raw / 240) * 100) / 100
      : undefined
  const lh = cssLineHeight(lineRule, lineRawTwips, lineSpacing)

  const picLine = fmt.picOnly && lineRule !== 'exact' && lineRule !== 'atLeast'
  if (kind === 'cell' && fmt.picOnly) styles.push('line-height:0')
  else if (lh && !picLine && !hf) styles.push(`line-height:${lh}`)
  const lhCap = cssExactLineCap(lineRule, lineRawTwips)
  if (lhCap) styles.push(`--doc-lh-cap:${lhCap}`)

  else if (lineRule === 'atLeast') styles.push('--doc-lh-cap:initial')
  const leadTop = cssLeadTop(lineRule, lineRawTwips, lineSpacing)
  if (leadTop) styles.push(`--doc-lead-top:${leadTop}`)

  const fixedLh = (lineRule === 'exact' && lineRawTwips) || lineRule === 'atLeast'
  if (fixedLh) {
    if (kind !== 'cell') classes.push('doc-lh-fixed')
  } else {
    const mult =
      lineSpacing ?? (lineRule === 'auto' && lineRawTwips ? lineRawTwips / 240 : undefined)

    if (mult) styles.push(`--doc-line-mult:${mult}`)
  }

  if (fmt.snapToGrid === false && kind !== 'cell' && !hf) {
    styles.push('--doc-grid-pitch:0.0001px')
    classes.push('doc-nosnap')
  }

  const includeIndent = ctx.includeIndent ?? true
  const listGeometry = ctx.listGeometry ?? false
  if (includeIndent && fmt.indentLeft != null) {
    styles.push(`margin-inline-start:${fmt.indentLeft / 20}pt`)
    if (ctx.anchorHost) styles.push(`--anchor-ind:${fmt.indentLeft / 20}pt`)
  } else if (listGeometry && fmt.indentLeft != null) {
    const left = fmt.indentLeft / 20

    if (left < 0) styles.push(`margin-inline-start:${left}pt`, '--li-left:0pt')
    else styles.push(`--li-left:${left}pt`)
    if (ctx.anchorHost) styles.push(`--anchor-${left < 0 ? 'ind' : 'pad'}:${left}pt`)
  }
  if (fmt.indentRight != null) styles.push(`margin-inline-end:${fmt.indentRight / 20}pt`)
  if (fmt.indentFirstLine != null) {
    const firstLine = fmt.indentFirstLine

    const chars = Number(fmt.indentFirstLineChars)
    const indent =
      chars > 0 ? `text-indent:calc(${chars / 100}em)` : `text-indent:${firstLine / 20}pt`
    if (listGeometry && firstLine < 0) styles.push(`--li-hang:${-firstLine / 20}pt`)
    else if (!listGeometry || firstLine > 0) styles.push(indent)
  }

  if (fmt.spaceBeforeAuto) {
    styles.push(`${spaceBeforeProp()}:${cssGridSpacingPt(autoSpacingPt())}`)
    classes.push('sp-auto-b')
  } else if (fmt.spaceBefore != null)
    styles.push(`${spaceBeforeProp()}:${cssGridSpacingPt(fmt.spaceBefore / 20)}`)
  if (fmt.spaceAfterAuto) {
    styles.push(`margin-bottom:${cssGridSpacingPt(autoSpacingPt())}`)
    classes.push('sp-auto-a')
  } else if (fmt.spaceAfter != null)
    styles.push(`margin-bottom:${cssGridSpacingPt(fmt.spaceAfter / 20)}`)

  if (kind === 'body') {
    if (fmt.contextualSpacing === true) classes.push('ctx-sp')
    else if (fmt.contextualSpacing === false) classes.push('ctx-sp-off')
  }
  return { classes, styles }
}

export function layoutParaOfRuns(
  runs: Run[] | null,
  text: string,
  lineRule: LayoutPara['lineRule'],
): LayoutPara {
  if (!runs) {
    const run: LayoutRun = {
      kind: 'text',
      text,
      attrs: null,
      bare: true,
      bold: false,
      italic: false,
      pageOrColBreak: false,
    }
    return { text, runs: text ? [run] : [], childCount: text ? 1 : 0, lineRule }
  }
  const out: LayoutRun[] = []
  for (const run of runs) {
    if (run.text !== '') {
      out.push({
        kind: 'text',
        text: run.text,
        attrs: slotLaidAttrs({
          font: run.font ?? null,
          fontAscii: run.fontAscii ?? null,
          eastAsiaFont: run.eastAsiaFont ?? null,

          csFont: run.csFont && (run.cs || textHasComplexScript(run.text)) ? run.csFont : null,
          cs: run.cs ?? null,
          sizeHalfPoints: run.sizeHalfPoints ?? null,
          eaSlotEmpty: run.eaSlotEmpty ?? null,
          rawRPr: run.rawRPr ?? null,
        }),
        bare: false,
        bold: !!run.bold,
        italic: !!run.italic,
        pageOrColBreak: false,
      })
    }
    if (run.image) {
      out.push({
        kind: 'image',
        text: '',
        attrs: null,
        bare: false,
        bold: false,
        italic: false,
        pageOrColBreak: false,
      })
    }
  }
  return { text, runs: out, childCount: out.length, lineRule }
}

export function paraRtl(fmt: ParaFormat | undefined, runs: Run[] | null): boolean {
  return !!(fmt?.bidi || fmt?.bidiInherited || inferredBidi(fmt, runs ?? undefined))
}

export function wrapsLtrRuns(fmt: ParaFormat | undefined, runs: Run[] | null): boolean {
  return paraRtl(fmt, runs) && !!runs?.length && !runs.some((r) => r.cs || r.rtl)
}

export function fromRuns(
  fmt: ParaFormat | undefined,
  runs: Run[] | null,
  text: string,
  kind: 'cell' | 'textbox',
): LineBoxSpec {
  const eff = kind === 'cell' ? fmt?.effective : undefined
  const tableStyle = (k: 'spaceBefore' | 'spaceAfter') =>
    eff?.source[k] === 'tableStyle'
      ? eff.spacing[k === 'spaceBefore' ? 'before' : 'after']
      : undefined
  const picOnly = !text && !!runs?.some((r) => r.image && !r.image.rule)
  return lineBoxSpec(
    layoutParaOfRuns(runs, text, fmt?.lineRule ?? null),
    {
      align: fmt?.align ?? null,
      bidi: paraRtl(fmt, runs),
      autoSpace: fmt?.autoSpace,
      wordWrap: fmt?.wordWrap ?? null,
      lineRule: fmt?.lineRule ?? null,
      lineRawTwips: fmt?.lineRawTwips ?? null,
      lineSpacing: fmt?.lineSpacing ?? null,
      tableStyleLine: eff?.source.line === 'tableStyle' ? (eff.spacing.line ?? null) : null,
      snapToGrid: fmt?.snapToGrid ?? null,
      indentLeft: fmt?.indentLeft ?? null,
      indentRight: fmt?.indentRight ?? null,
      indentFirstLine: fmt?.indentFirstLine ?? null,
      indentFirstLineChars: fmt?.directCharIndents?.firstLine ?? null,
      spaceBefore: fmt?.spaceBefore ?? tableStyle('spaceBefore') ?? null,
      spaceAfter: fmt?.spaceAfter ?? tableStyle('spaceAfter') ?? null,
      spaceBeforeAuto: fmt?.spaceBeforeAuto ?? false,
      spaceAfterAuto: fmt?.spaceAfterAuto ?? false,
      contextualSpacing: fmt?.contextualSpacing ?? null,
      emptyRunSize: fmt?.emptyRunSizeHalfPoints ?? null,
      emptyRunFont: fmt?.emptyRunFontFamily ?? null,
      picOnly,
    },
    { kind },
  )
}

export const HF_FACE_LINE_HEIGHT = 'calc(var(--doc-line-factor, 1.2) * var(--doc-line-mult, 1))'

export function hfParaLineHeightCss(para: {
  lineRule?: 'auto' | 'atLeast' | 'exact' | null
  lineRawTwips?: number | null
  lineSpacing?: number | null
}): string | null {
  if (para.lineRule === 'exact' || para.lineRule === 'atLeast') {
    return cssLineHeight(
      para.lineRule,
      para.lineRawTwips ?? undefined,
      para.lineSpacing ?? undefined,
    )
  }
  const m =
    para.lineSpacing ??
    (para.lineRule === 'auto' && para.lineRawTwips ? para.lineRawTwips / 240 : undefined)
  return m ? `calc(var(--doc-line-factor,1.2) * ${m})` : null
}

export function hfRunFace(run: Run): {
  sizeHalfPoints?: number
  fontAscii?: string
  font?: string
  eastAsiaFont?: string
  bold?: boolean
  italic?: boolean
} {
  const eff = run.effective

  const neutralCs = eff?.cs === true && !/\p{L}/u.test(run.text ?? '')
  const fromStyle = (key: string) =>
    !neutralCs && (eff?.source[key] === 'paraStyle' || eff?.source[key] === 'tableStyle')
  const sizeHalfPoints =
    run.sizeHalfPoints ?? (fromStyle('sizeHalfPoints') ? eff?.sizeHalfPoints : undefined)
  const fontAscii = run.fontAscii ?? (fromStyle('ascii') ? eff?.fonts.ascii : undefined)
  const font =
    run.font ??
    (run.fontAscii ? undefined : fromStyle('eastAsia') ? eff?.fonts.eastAsia : undefined)

  const eastAsiaFont = run.eastAsiaFont ?? (fromStyle('eastAsia') ? eff?.fonts.eastAsia : undefined)
  const bold = run.bold ?? (fromStyle('bold') ? eff?.bold : undefined)
  const italic = run.italic ?? (fromStyle('italic') ? eff?.italic : undefined)
  return {
    ...(sizeHalfPoints ? { sizeHalfPoints } : {}),
    ...(fontAscii ? { fontAscii } : {}),
    ...(font ? { font } : {}),
    ...(eastAsiaFont ? { eastAsiaFont } : {}),
    ...(bold !== undefined ? { bold } : {}),
    ...(italic !== undefined ? { italic } : {}),
  }
}

export interface HfLayoutParagraph {
  runs?: Run[]
  lineRule?: 'auto' | 'atLeast' | 'exact'
  lineRawTwips?: number
  lineSpacing?: number
  bidi?: boolean
  wordWrap?: boolean
  emptyRunFont?: string
  emptyRunSizeHalfPoints?: number
  sizeHalfPoints?: number
}

export function hfFacedRuns(runs: readonly Run[]): Run[] {
  return runs.map((r) => ({ ...r, ...hfRunFace(r) }))
}

export function fromHfParagraph(
  para: HfLayoutParagraph,
  runs: readonly Run[] | undefined = para.runs,
): LineBoxSpec {
  const faced = hfFacedRuns(runs ?? [])
  const text = faced.map((r) => r.text).join('')
  return lineBoxSpec(
    layoutParaOfRuns(faced, text, para.lineRule ?? null),
    {
      bidi: !!para.bidi,
      wordWrap: para.wordWrap ?? null,
      lineRule: para.lineRule ?? null,
      lineRawTwips: para.lineRawTwips ?? null,
      lineSpacing: para.lineSpacing ?? null,
      emptyRunSize: para.emptyRunSizeHalfPoints ?? null,
      emptyRunFont: para.emptyRunFont ?? null,
      picOnly: false,
    },
    { kind: 'hf', styleSizeHalfPoints: para.sizeHalfPoints ?? null },
  )
}

export function fromNoteRuns(runs: readonly NoteRun[]): LineBoxSpec {
  const text = runs.map((r) => r.text).join('')
  return lineBoxSpec(
    layoutParaOfRuns(runs as Run[], text, null),
    { picOnly: false },
    { kind: 'note' },
  )
}

export function hfLineFactorNumber(runs: readonly Run[]): number | null {
  const faced = hfFacedRuns(runs).filter((r) => r.text.trim() !== '')
  const text = faced.map((r) => r.text).join('')
  const n = Number(paraLineFactor(layoutParaOfRuns(faced, text, null)))
  return Number.isFinite(n) && n > 0 ? n : null
}

export function toStyleRecord(spec: LineBoxSpec): Record<string, string> {
  const out: Record<string, string> = {}
  for (const decl of spec.styles) {
    const i = decl.indexOf(':')
    const prop = decl.slice(0, i)
    out[
      prop.startsWith('--') ? prop : prop.replace(/-([a-z])/g, (_, c: string) => c.toUpperCase())
    ] = decl.slice(i + 1)
  }
  return out
}

export function fromPmNode(
  node: ParaLayoutNode,
  { includeIndent = true, listGeometry = false }: ParaLayoutOptions = {},
): ParaLayoutSpec {
  const attrs: Record<string, string> = {}
  if (node.attrs.docxIndex !== null) attrs['data-idx'] = String(node.attrs.docxIndex)

  const clip = clipboardParaPayload(node.attrs)
  if (clip) attrs['data-para'] = clip

  if (node.attrs.styleId) attrs['data-style'] = String(node.attrs.styleId)

  if (Array.isArray(node.attrs.bookmarks) && node.attrs.bookmarks.length > 0) {
    attrs['data-bookmarks'] = (node.attrs.bookmarks as string[]).join(' ')
  }
  const classes: string[] = []
  if (node.attrs.aiChanged) classes.push('ai-changed')

  if (!node.textContent) classes.push('doc-p-empty')

  const picOnly = !node.textContent && (node.childCount ?? 0) > 0 && isPictureOnlyContent(node)
  if (picOnly) classes.push('doc-p-pic')

  const anchorHost = hostsColumnAnchoredPicture(node)
  if (anchorHost) classes.push('doc-anchor-host')

  if (hostsBandOffsetPicture(node)) classes.push('doc-band-host')

  const lead = node.firstChild
  if (lead?.type.name === 'hardBreak' && lead.attrs.colBreak && node.textContent)
    classes.push('doc-lead-col-br')
  if (node.attrs.pageBreakBefore) {
    classes.push('page-break-before')
    attrs['data-page-break-label'] = t('editorPageBreak')
  }
  if (classes.length > 0) attrs['class'] = classes.join(' ')
  const tbl = tblParaOf(node.attrs)
  const box = lineBoxSpec(
    layoutParaOf(node),
    {
      align: (node.attrs.align as string | null) ?? tbl?.align ?? null,
      bidi: !!node.attrs.bidi,
      bidiInferred: !!node.attrs.bidiInferred,
      autoSpace: node.attrs.autoSpace,
      wordWrap: node.attrs.wordWrap as boolean | null,
      lineRule: node.attrs.lineRule as LayoutParaFormat['lineRule'],
      lineRawTwips: node.attrs.lineRawTwips != null ? Number(node.attrs.lineRawTwips) : null,
      lineSpacing: node.attrs.lineSpacing ? Number(node.attrs.lineSpacing) : null,
      tableStyleLine: tbl?.line ?? null,
      snapToGrid: node.attrs.snapToGrid as boolean | null,
      indentLeft: numOrNull(node.attrs.indentLeft),
      indentRight: numOrNull(node.attrs.indentRight),
      indentFirstLine: numOrNull(node.attrs.indentFirstLine),
      indentFirstLineChars: numOrNull(node.attrs.indentFirstLineChars),
      spaceBefore: numOrNull(node.attrs.spaceBefore ?? tbl?.spaceBefore),
      spaceAfter: numOrNull(node.attrs.spaceAfter ?? tbl?.spaceAfter),
      spaceBeforeAuto: !!node.attrs.spaceBeforeAuto,
      spaceAfterAuto: !!node.attrs.spaceAfterAuto,
      contextualSpacing: node.attrs.contextualSpacing as boolean | null,
      emptyRunSize: numOrNull(node.attrs.emptyRunSize),
      emptyRunFont: node.attrs.emptyRunFont ? String(node.attrs.emptyRunFont) : null,
      picOnly,
    },
    { kind: 'body', includeIndent, listGeometry, anchorHost },
  )
  classes.push(...box.classes)
  const styles = box.styles
  if (classes.length > 0) attrs['class'] = classes.join(' ')
  const shdBg = node.attrs.shadingDisplay ?? node.attrs.shadingFill

  if (shdBg)
    styles.push(
      `background-color:#${shdBg}`,
      dkBackground(`#${shdBg}`),
      `--pbdr-fill:#${shdBg}`,
      `box-shadow:${PARA_BORDER_SHADOW}`,
    )
  else if (node.attrs.shadingClear)
    styles.push('background-color:transparent', '--pbdr-fill:transparent')
  const ink = fillInk(shdBg ? String(shdBg) : null)
  if (ink) attrs['data-ink'] = ink
  const borderPad = parseJsonAttr<Partial<Record<'t' | 'b' | 'l' | 'r', number>>>(
    node.attrs.borderPad,
  )
  if (node.attrs.borderReset) {
    for (const side of ['top', 'bottom', 'left', 'right'] as const) {
      const key = DK_SIDE[side]
      if (!String(node.attrs.borderReset).includes(key)) continue
      styles.push(`border-${side}:none`)

      if ((!listGeometry || side === 'top' || side === 'bottom') && !borderPad?.[key])
        styles.push(`padding-${side}:0`)
    }
  }
  if (node.attrs.borders || borderPad) {
    const borders = String(node.attrs.borders ?? '')
    const borderLines = paraBorderLinesWithPad(
      parseJsonAttr<Partial<Record<'t' | 'b' | 'l' | 'r', { color?: string; szPt?: number }>>>(
        node.attrs.borderLines,
      ),
      borderPad,
    )
    for (const side of ['top', 'bottom', 'left', 'right'] as const) {
      const key = DK_SIDE[side]
      if (!borders.includes(key)) continue
      const line = paraBorderCss(borderLines[key] ?? undefined)
      styles.push(`border-${side}:${line}`, dkBorder(key, line))
    }
    const padding = paraBorderPadding(borders, borderLines)

    if (listGeometry) {
      delete padding.paddingLeft
      delete padding.paddingRight
    }
    styles.push(...paraBorderPaddingDecls(padding), ...paraBorderShadowDecls(borderLines))
  }

  if (node.attrs.frameBox && !node.attrs.frame)
    styles.push(...frameBoxCss(String(node.attrs.frameBox)))
  if (node.attrs.tabStops) {

    attrs['data-tab-stops'] = String(node.attrs.tabStops)
  }
  if (node.attrs.dropCap) {
    attrs['data-drop-cap'] = String(node.attrs.dropCap)
  }
  if (node.attrs.frame) {
    try {
      const frame = JSON.parse(String(node.attrs.frame)) as ParaFrame
      if (frame && frame.wTwips > 0) {
        const fc = paraFrameCss(frame, node.attrs.textDirection as TextFlowDirection | null)
        classes.push(...fc.classes)
        attrs['class'] = classes.join(' ')
        styles.push(...fc.styles)
      }
    } catch {

    }
  }
  if (node.attrs.sdtShell) {
    attrs['data-sdt'] = 'true'
  }
  if (node.attrs.moveRevision) {
    attrs['data-move-revision'] = String(node.attrs.moveRevision)
  }
  if (node.attrs.pPrChange) {
    attrs['data-ppr-change'] = 'true'
  }
  return { classes, styles, attrs }
}

function parseJsonAttr<T>(raw: unknown): T | undefined {
  if (!raw) return undefined
  try {
    return JSON.parse(String(raw)) as T
  } catch {
    return undefined
  }
}

function frameBoxCss(json: string): string[] {
  let box: ParaFrameBox
  try {
    box = JSON.parse(json) as ParaFrameBox
  } catch {
    return []
  }
  const px = (twips: number): string => `${(twips / 15).toFixed(1)}px`
  const out: string[] = []
  if (box.wTwips) out.push(`width:${px(box.wTwips)}`, 'box-sizing:border-box')
  if (box.hTwips) {
    if (box.hRule === 'exact') out.push(`height:${px(box.hTwips)}`, 'overflow:hidden')
    else out.push(`min-height:${px(box.hTwips)}`)
  }
  if (box.floatSide) {
    out.push(`float:${box.floatSide}`)
    if (box.hSpaceTwips)
      out.push(`margin-${box.floatSide === 'left' ? 'right' : 'left'}:${px(box.hSpaceTwips)}`)
    if (box.vSpaceTwips) out.push(`margin-bottom:${px(box.vSpaceTwips)}`)
  }
  return out
}
