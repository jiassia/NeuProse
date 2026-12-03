import { inlineEqFieldResults } from './eq-field'
import { computeListMarkers, type ListItemRef } from './list-markers'
import { decodeEntities, plainText } from './parse-xml-text'
import type { Block, FieldDisplay, NumberingDef, StyleInfo, TabStop } from './types'
import {
  resolveCtxOf,
  resolveParagraphPropsXml,
  resolveRunProps,
  type EffectivePPr,
  type EffectiveRPr,
  type ResolveCtx,
} from './resolve-props'
import { nameOf, xmlParser, type XNode } from './xml-utils'

let bareCtx: ResolveCtx | undefined
function resolverOrBare(resolver: ResolveCtx | undefined): ResolveCtx {
  return resolver ?? (bareCtx ??= resolveCtxOf({ styles: new Map(), numbering: new Map() }))
}

export function rPrNodeOf(xml: string): XNode | undefined {
  const m = /<w:rPr(?:\s[^>]*)?>[\s\S]*?<\/w:rPr>/.exec(xml)
  if (!m) return undefined
  try {
    return (xmlParser.parse(m[0]) as XNode[]).find((n) => nameOf(n) === 'w:rPr')
  } catch {
    return undefined
  }
}

export function tocLevelOf(styleId: string, styles?: Map<string, StyleInfo>): number | null {
  const m =
    /^TOC ?([1-9])$/i.exec(styleId) ?? /^toc ?([1-9])$/i.exec(styles?.get(styleId)?.name ?? '')
  if (m) return parseInt(m[1], 10)

  if (
    /^TableofFigures$/i.test(styleId) ||
    /^table of figures$/i.test(styles?.get(styleId)?.name ?? '')
  )
    return 1
  return null
}

const TAB_LEADERS = ['none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'] as const

function styleStopsOf(pPr: string, style?: StyleInfo, inheritedStops: TabStop[] = []): TabStop[] {
  const tabsXml = /<w:tabs>[\s\S]*?<\/w:tabs>/.exec(pPr)?.[0]
  const cleared = new Set<number>()
  if (tabsXml)
    for (const m of tabsXml.matchAll(/<w:tab\s[^>]*\/>/g)) {
      if (!/\sw:val=(?:"clear"|'clear')/.test(m[0])) continue
      const pos = Number(/\sw:pos=(?:"([^"]+)"|'([^']+)')/.exec(m[0])?.slice(1, 3).find(Boolean))
      if (Number.isFinite(pos)) cleared.add(pos)
    }
  return (style?.display?.tabStops ?? inheritedStops).filter((t) => !cleared.has(t.pos))
}

function tocRightTabOf(
  pPr: string,
  style?: StyleInfo,
  inheritedStops: TabStop[] = [],
): { leader: TabStop['leader']; pos?: number } | undefined {
  const tabsXml = /<w:tabs>[\s\S]*?<\/w:tabs>/.exec(pPr)?.[0]
  if (tabsXml) {
    const rights = Array.from(tabsXml.matchAll(/<w:tab\s[^>]*\/>/g), (m) => m[0]).filter((t) =>
      /\sw:val=(?:"right"|'right')/.test(t),
    )
    const last = rights[rights.length - 1]
    if (last) {
      const v = /\sw:leader=(?:"([^"]+)"|'([^']+)')/.exec(last)?.slice(1, 3).find(Boolean) ?? 'none'
      const pos = Number(/\sw:pos=(?:"([^"]+)"|'([^']+)')/.exec(last)?.slice(1, 3).find(Boolean))
      return {
        leader: (TAB_LEADERS as readonly string[]).includes(v) ? (v as TabStop['leader']) : 'none',
        ...(Number.isFinite(pos) && pos > 0 ? { pos } : {}),
      }
    }
  }
  const stop = styleStopsOf(pPr, style, inheritedStops)
    .filter((t) => t.val === 'right')
    .pop()
  if (stop)
    return {
      leader: stop.leader ?? 'none',
      ...(stop.pos > 0 && !stop.rel ? { pos: stop.pos } : {}),
    }

  const cleared = (style?.display?.tabStops ?? inheritedStops).some((t) => t.val === 'right')
  return cleared ? { leader: 'none' } : undefined
}

function tocNumTabOf(
  pPr: string,
  style?: StyleInfo,
  inheritedStops: TabStop[] = [],
): number | undefined {
  const tabsXml = /<w:tabs>[\s\S]*?<\/w:tabs>/.exec(pPr)?.[0]
  if (tabsXml) {
    for (const m of tabsXml.matchAll(/<w:tab\s[^>]*\/>/g)) {
      if (!/\sw:val=(?:"left"|'left')/.test(m[0])) continue
      const pos = Number(/\sw:pos=(?:"([^"]+)"|'([^']+)')/.exec(m[0])?.slice(1, 3).find(Boolean))
      if (Number.isFinite(pos) && pos > 0) return pos
    }
  }
  const stop = styleStopsOf(pPr, style, inheritedStops).find((t) => t.val === 'left' && t.pos > 0)
  return stop?.pos
}

const CJK_INK_RE = /[\u2E80-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF\uFF00-\uFFEF]/

function directFont(r: EffectiveRPr, slot: 'ascii' | 'eastAsia'): string | undefined {
  return r.source[slot] === 'direct' ? r.fonts[slot] : undefined
}

function leadingRunFont(r: EffectiveRPr, text: string): string | undefined {
  if (r.source.ascii !== 'direct' && r.source.eastAsia !== 'direct') return undefined
  const ea = CJK_INK_RE.test(text) ? directFont(r, 'eastAsia') : undefined
  return ea ?? directFont(r, 'ascii')
}

function cjkRunFont(r: EffectiveRPr, text: string): string | undefined {
  return CJK_INK_RE.test(text) ? directFont(r, 'eastAsia') : undefined
}

const DEL_WRAPPER_RE = /<w:del(?:\s[^>]*)?(?<!\/)>[\s\S]*?<\/w:del>/g

export function tagAttr(xml: string, tag: string, name: string): string | undefined {
  return new RegExp(`<${tag}\\b[^>]*\\s${name}=(["'])([^"']*)\\1`).exec(xml)?.[2]
}

export function directParaGeometry(
  eff: EffectivePPr,
): Pick<
  FieldDisplay,
  | 'spaceBeforeTwips'
  | 'spaceAfterTwips'
  | 'spaceBeforeAuto'
  | 'spaceAfterAuto'
  | 'indentLeftTwips'
  | 'indentRightTwips'
  | 'indentFirstLineTwips'
> {
  const direct = (k: string) => eff.source[k] === 'direct'
  return {
    ...(direct('spaceBefore') ? { spaceBeforeTwips: eff.spacing.before } : {}),
    ...(direct('spaceAfter') ? { spaceAfterTwips: eff.spacing.after } : {}),
    ...(direct('spaceBeforeAuto') && eff.spacing.beforeAuto ? { spaceBeforeAuto: true } : {}),
    ...(direct('spaceAfterAuto') && eff.spacing.afterAuto ? { spaceAfterAuto: true } : {}),
    ...(direct('indentLeft') ? { indentLeftTwips: eff.indent.left } : {}),
    ...(direct('indentRight') ? { indentRightTwips: eff.indent.right } : {}),
    ...(direct('indentFirstLine') ? { indentFirstLineTwips: eff.indent.firstLine } : {}),
  }
}

export function directLineOf(
  eff: EffectivePPr,
): Pick<FieldDisplay, 'lineRule' | 'lineRawTwips' | 'lineSpacing'> {
  const line = eff.spacing.line
  if (eff.source.line !== 'direct' || !line || line.raw <= 0) return {}
  return {
    lineRule: line.rule,
    lineRawTwips: line.raw,
    ...(line.rule === 'auto' ? { lineSpacing: Math.round((line.raw / 240) * 100) / 100 } : {}),
  }
}

function tocLineOf(eff: EffectivePPr): ReturnType<typeof directLineOf> {
  const direct = directLineOf(eff)
  const line = eff.spacing.line
  if (direct.lineRule || eff.source.line !== 'paraStyle' || !line || line.rule === 'auto')
    return direct
  return { lineRule: line.rule, lineRawTwips: line.raw }
}

export function additiveSpacingOf(ctx: ResolveCtx): Pick<FieldDisplay, 'additiveSpacing'> {
  return ctx.compat.additiveParaSpacing ? { additiveSpacing: true } : {}
}

function unstyledTocEntry(xml: string, pPr: string, inheritedStops: TabStop[]): boolean {
  if (!/<w:instrText[^>]*>\s*PAGEREF\s/.test(xml)) return false
  if (/<w:tabs>[\s\S]*?<w:tab\s[^>]*w:val=(?:"right"|'right')/.test(pPr)) return true
  return (
    inheritedStops.some((t) => t.val === 'right') && /<w:tab\s*[/]>|<w:tab>\s*<[/]w:tab>/.test(xml)
  )
}

interface ResultRun {
  text: string
  run: EffectiveRPr
}

function directSize(r: EffectiveRPr): number {
  return r.source.sizeHalfPoints === 'direct' ? r.sizeHalfPoints : 0
}

function resultRuns(
  xml: string,
  eff: EffectivePPr,
  ctx: ResolveCtx,
  opts: { deleted: boolean },
): ResultRun[] {
  const out: ResultRun[] = []
  const textRe = opts.deleted ? /<w:(?:t|delText)(?:\s|>)/ : /<w:t(?:\s|>)/
  const runRe = /<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g
  let run: RegExpExecArray | null
  while ((run = runRe.exec(xml)) !== null) {
    if (!textRe.test(run[1]) || run[1].includes('<w:instrText')) continue
    const text = decodeEntities(
      Array.from(
        run[1].matchAll(/<w:(?:t|delText)(?:\s[^>]*)?>([\s\S]*?)<\/w:(?:t|delText)>/g),
        (m) => m[1],
      ).join(''),
    )
    out.push({ text, run: resolveRunProps(rPrNodeOf(run[1]), eff, ctx) })
  }
  return out
}

export function fieldDisplayOf(
  xml: string,
  styles?: Map<string, StyleInfo>,
  resolver?: ResolveCtx,
): FieldDisplay | undefined {
  const ctx = resolverOrBare(resolver)
  const styleId = tagAttr(xml, 'w:pStyle', 'w:val') ?? ''
  const pPr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(xml)?.[0] ?? ''
  const eff = resolveParagraphPropsXml(xml, ctx)
  const geometry = directParaGeometry(eff)
  const line = directLineOf(eff)
  const additive = additiveSpacingOf(ctx)
  const styledLevel = tocLevelOf(styleId, styles)

  const tabRun = /<w:tab\s*[/]>|<w:tab>\s*<[/]w:tab>|<w:delText(?:\s|>)/.test(xml)
  const tocLevel =
    styledLevel !== null && tabRun
      ? styledLevel
      : unstyledTocEntry(xml, pPr, eff.tabStops)
        ? (styledLevel ?? 1)
        : null
  if (styledLevel !== null) {
    delete geometry.indentLeftTwips
    delete geometry.indentRightTwips
    delete geometry.indentFirstLineTwips
  }
  if (tocLevel !== null) {

    const live = xml.replace(DEL_WRAPPER_RE, '')
    const deleted = !/<w:t(?:\s|>)/.test(live) && /<w:delText(?:\s|>)/.test(xml)
    const segs: string[] = ['']

    const re =
      /<w:(?:t|delText)(?:\s[^>]*)?>([\s\S]*?)<[/]w:(?:t|delText)>|<w:tab\s*[/]>|<w:tab>\s*<[/]w:tab>/g
    let m: RegExpExecArray | null
    while ((m = re.exec(deleted ? xml : live)) !== null) {
      if (m[1] === undefined) segs.push('')
      else segs[segs.length - 1] += m[1]
    }
    const right = segs.length > 1 ? segs.pop()! : ''
    const numTab = tocNumTabOf(pPr, styles?.get(styleId), eff.tabStops)

    let num: string | undefined
    if (segs.length > 1) {
      const first = decodeEntities(segs[0]).trim()
      if (
        /^\S{1,15}$/.test(first) ||
        (numTab !== undefined && /^\S(?:[^\t]{0,18}\S)?$/.test(first))
      ) {
        num = first
        segs.shift()
      }
    }
    const left = segs
      .map((s) => decodeEntities(s).trim())
      .filter(Boolean)
      .join(' ')
    const anchor = /<w:hyperlink [^>]*w:anchor="([^"]+)"/.exec(xml)?.[1]

    const rightTab = tocRightTabOf(pPr, styles?.get(styleId), eff.tabStops)
    const leader = rightTab?.leader
    const firstLine = eff.indent.firstLine ?? 0
    const firstLineStart = (eff.indent.left ?? 0) + firstLine

    const runs = resultRuns(xml, eff, ctx, { deleted: true })
    const sz = Math.max(0, ...runs.map((r) => directSize(r.run)))

    const lead = runs[0]
    const font = lead ? (leadingRunFont(lead.run, lead.text) ?? '') : undefined
    const bold = lead?.run.source.bold === 'direct' && lead.run.bold
    const runStyleId = lead?.run.styleId
    let eaFont = runs.map((r) => cjkRunFont(r.run, r.text)).find((f) => f !== undefined)
    if (eaFont === font) eaFont = undefined
    return {
      kind: 'tocLine',
      left,
      right: decodeEntities(right).trim(),
      level: tocLevel,
      ...(num ? { num } : {}),

      ...(num && numTab ? { numTabTwips: Math.max(0, numTab - firstLineStart) } : {}),
      ...(firstLine ? { hangTwips: firstLine } : {}),
      ...(anchor ? { anchor } : {}),
      ...(deleted ? { deleted } : {}),
      ...(deleted && /<w:del\b[^>]*\/>/.test(pPr) ? { markDeleted: true } : {}),
      ...(sz > 0 ? { szHalfPoints: sz } : {}),
      ...(font ? { fontFamily: font } : {}),
      ...(font && eaFont ? { eaFontFamily: eaFont } : {}),
      ...(bold ? { bold } : {}),
      ...(runStyleId ? { runStyleId } : {}),
      ...(leader ? { leader } : {}),
      ...(rightTab?.pos ? { rightTabTwips: rightTab.pos } : {}),
      ...tocLineOf(eff),
      ...geometry,
      ...additive,
    }
  }
  xml = inlineEqFieldResults(xml)
  const visible = plainText(xml).trim()
  if (visible === '' && /<w:br\s[^>]*w:type="page"/.test(xml)) {
    return { kind: 'pageBreak' }
  }
  if (visible === '' && (loneFieldEnd(xml) || styledLevel !== null)) {

    const sz = directSize(eff.mark)
    return {
      kind: 'text',
      left: '',
      emptyLine: true,
      ...(sz > 0 ? { szHalfPoints: sz } : {}),
      ...line,
      ...geometry,
      ...additive,
    }
  }
  if (visible !== '') {

    let font: string | undefined
    const szWeights = new Map<number, number>()
    for (const { text, run } of resultRuns(xml, eff, ctx, { deleted: false })) {

      const key = directSize(run)
      szWeights.set(key, (szWeights.get(key) ?? 0) + Math.max(text.length, 1))
      if (!font) font = directFont(run, 'eastAsia') ?? directFont(run, 'ascii')
    }
    let sz = 0
    let szWeight = -1
    for (const [v, w] of szWeights) {
      if (w > szWeight || (w === szWeight && v > sz)) {
        sz = v
        szWeight = w
      }
    }

    const direct = eff.source.align === 'direct' ? eff.align : undefined
    const align = direct === 'distribute' ? 'justify' : direct
    return {
      kind: 'text',
      left: visible,
      ...(sz > 0 ? { szHalfPoints: sz } : {}),
      ...(font ? { fontFamily: font } : {}),
      ...(align ? { align } : {}),
      ...line,
      ...geometry,
      ...additive,
    }
  }
  return undefined
}

export function applyTocEntryNumbers(blocks: Block[], numbering: Map<string, NumberingDef>): void {
  if (numbering.size === 0) return
  const items: ListItemRef[] = []
  const tocAt = new Map<number, FieldDisplay>()
  for (const block of blocks) {
    const list = block.list?.numId ? block.list : block.strayList
    if (list?.numId) {
      items.push({ numId: list.numId, ilvl: list.ilvl })
      continue
    }
    const fd = block.fieldDisplay
    if (block.type !== 'passthrough' || fd?.kind !== 'tocLine' || !block.originalXml) continue
    const numPr = /<w:numPr>[\s\S]*?<\/w:numPr>/.exec(block.originalXml)?.[0]
    if (!numPr) continue
    const numId = /<w:numId w:val="([^"]+)"/.exec(numPr)?.[1]
    if (!numId) continue
    const ilvl = parseInt(/<w:ilvl w:val="(\d+)"/.exec(numPr)?.[1] ?? '0', 10)
    tocAt.set(items.length, fd)
    items.push({ numId, ilvl })
  }
  if (tocAt.size === 0) return
  const markers = computeListMarkers(items, numbering)
  for (const [i, fd] of tocAt) {
    const marker = markers[i]

    if (marker && !/^[•◦▪➢❖✓]$/.test(marker)) fd.num = marker
  }
}

export function fieldStackAfter(xml: string, stack: readonly boolean[]): boolean[] {
  const next = [...stack]
  const re = /<w:fldChar\b[^>]*\bw:fldCharType=(?:"(begin|separate|end)"|'(begin|separate|end)')/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    const kind = m[1] ?? m[2]
    if (kind === 'begin') next.push(false)
    else if (kind === 'separate') {
      if (next.length > 0) next[next.length - 1] = true
    } else next.pop()
  }
  return next
}

export function markInsideFieldCode(stack: readonly boolean[]): boolean {
  return stack.length > 0 && !stack[stack.length - 1]
}

const FIELD_LABELS: Record<string, string> = {
  TOC: 'Auto TOC (updates when opened in Word)',
  PAGE: 'Page number field',
  NUMPAGES: 'Page count field',
  PAGEREF: 'Page reference field',
  REF: 'Cross-reference field',
  SEQ: 'Caption number field',
  HYPERLINK: 'Hyperlink field',
  DATE: 'Date field',
  TIME: 'Time field',
  INCLUDEPICTURE: 'Linked picture field',
  STYLEREF: 'Style reference field',
}

export function loneFieldEnd(xml: string): boolean {
  const ends = xml.match(/fldCharType=["']end["']/g)?.length ?? 0
  return (
    ends === 1 &&
    !/fldCharType=["'](?:begin|separate)["']/.test(xml) &&
    !xml.includes('<w:instrText') &&
    !xml.includes('<w:fldSimple') &&
    !xml.includes('<w:drawing') &&
    !xml.includes('<w:pict') &&
    !xml.includes('<w:object') &&
    !/<w:(?:tab|br|cr)\b/.test(xml.replace(/<w:tabs>[\s\S]*?<\/w:tabs>/g, ''))
  )
}

export function fieldLabel(xml: string): string {
  const instr =
    /<w:instrText[^>]*>([\s\S]*?)<\/w:instrText>/.exec(xml)?.[1] ??
    /<w:fldSimple[^>]*w:instr="([^"]*)"/.exec(xml)?.[1] ??
    ''
  const keyword = instr.trim().split(/\s+/)[0]?.toUpperCase() ?? ''
  if (keyword && FIELD_LABELS[keyword]) return FIELD_LABELS[keyword]
  if (keyword) return `Field (${keyword})`

  const hasEnd = xml.includes('fldCharType="end"') || xml.includes("fldCharType='end'")
  const hasBegin = xml.includes('fldCharType="begin"') || xml.includes("fldCharType='begin'")
  if (hasEnd && !hasBegin) {
    return xml.includes('w:type="page"') ? 'Field end marker + page break' : 'Field end marker'
  }
  return 'Field (TOC/page number/etc.)'
}
