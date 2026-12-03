import type { Node as PmNode } from '@tiptap/pm/model'
import type { EffectivePPr, ParsedDoc, SectionInfo, TableModel } from '@neuprose/docx-engine'
import type { BlockBox, BlockMetaOf, RowPlan } from './pagination-types'
import { outerTableRows } from './pagination-lines'
import { sectionGeoms } from './pagination-sections'
import { additiveParagraphSpacing, autoSpacingPt, spaceBeforeProp } from './line-metrics'
import {
  pictureBlockFacts,
  tableFloatFacts,
  type AnchorCtx,
  type PageRelVTarget,
} from './editor/anchor-geometry'
import type { FloatShiftState } from './editor/pagination-gaps'

export type { RowPlan } from './pagination-types'

export interface BlockPlan {
  pos: number
  node: PmNode
  docxIndex?: number
  kind: 'para' | 'table' | 'protected'

  pageBreakBeforeDirect: boolean

  pageBreakBefore: boolean

  breakCount: number

  hardBreaks: number
  hasText: boolean
  leadingBreaks: number
  trailingBreaks: number

  innerBreakIdx: number[]
  leadingBreakCut: boolean
  breakOnly: boolean
  colBreakBefore: boolean
  colBreakAfter: boolean
  hasCellBreak: boolean
  rowPlan?: RowPlan[]

  spaceBeforePt?: number

  spaceBeforeInner?: true

  dropAtPageTop: boolean

  forcedLeadSpacePt?: number

  tableGeom?: PlanFloatGeom

  anchorGeom?: PlanFloatGeom

  floatShift?: FloatShiftState
}

export interface PlanFloatGeom {

  floated: boolean

  pageRelV?: { yPx: number; band: 'page' | 'margin'; spec?: 'top' | 'center' | 'bottom' }

  liftPx?: number

  pushWhole?: boolean

  bandKeep?: boolean
}

const PLAN_ANCHOR_CTX: AnchorCtx = { kind: 'body', surface: 'editor' }

function pageRelVOf(t: PageRelVTarget | null, zeroUnderSpec: boolean): PlanFloatGeom['pageRelV'] {
  if (!t || (t.band !== 'page' && t.band !== 'margin')) return undefined
  return {
    yPx: Math.round((zeroUnderSpec && t.spec ? 0 : t.yPx) * 10) / 10,
    band: t.band,
    ...(t.spec ? { spec: t.spec } : {}),
  }
}

function tableGeomOf(node: PmNode, shift: FloatShiftState | undefined): PlanFloatGeom | undefined {
  const f = tableFloatFacts(node.attrs, PLAN_ANCHOR_CTX)
  const floated = f.floated && !shift?.flow
  const pageRelV = floated ? pageRelVOf(f.pageRelV, true) : undefined
  if (!floated && !f.liftPx && !f.pushWhole) return undefined
  return {
    floated,
    ...(pageRelV ? { pageRelV } : {}),
    ...(f.liftPx > 0 ? { liftPx: f.liftPx } : {}),
    ...(f.pushWhole ? { pushWhole: true } : {}),
  }
}

const SIDE_WRAP_CLASS = /^(?:square|tight|through)-(?:left|right)$/

function anchorGeomOf(node: PmNode): PlanFloatGeom | undefined {
  const a = node.attrs

  const boxes = a.textboxes as Array<{ floating?: boolean; bandOverflow?: boolean }> | null
  if (Array.isArray(boxes) && boxes.length > 0) {
    const diagram = a.diagramDisplay as { floating?: boolean } | null
    const anyFloating = boxes.some((b) => b.floating) && (!diagram || !!diagram.floating)
    if (!anyFloating) return undefined
    return { floated: false, ...(boxes.some((b) => b.bandOverflow) ? { bandKeep: true } : {}) }
  }
  if (!a.imageSrc && !a.imageWrap) return undefined
  const f = pictureBlockFacts(a, PLAN_ANCHOR_CTX)
  const wrap = String(a.imageWrap ?? '')
  const floated = !f.banded && SIDE_WRAP_CLASS.test(wrap)

  const pageRelV = floated || wrap === 'topBottom' ? pageRelVOf(f.pageRelV, false) : undefined
  if (!floated && !pageRelV) return undefined
  return { floated, ...(pageRelV ? { pageRelV } : {}) }
}

export interface PlanProps {

  paraEffective(docxIndex: number): EffectivePPr | undefined

  cellParaEffective?(
    docxIndex: number,
    row: number,
    cell: number,
    para: number,
  ): EffectivePPr | undefined
  tableModel?(docxIndex: number): TableModel | undefined

  additiveSpacing: boolean

  autoSpacingPt: number

  showDeleted: boolean

  forcedSectionStarts?: ReadonlySet<number>

  listGroupOf?(numId: string): string | undefined

  pageBreakBeforeKeepsSpace?: boolean
}

export function planPropsOf(
  parsed: ParsedDoc,
  sections: readonly SectionInfo[],
  showDeleted: boolean,
): PlanProps {
  const byIndex = new Map<number, ParsedDoc['blocks'][number]>()
  for (const b of parsed.blocks)
    if (b.docxIndex !== null && !byIndex.has(b.docxIndex)) byIndex.set(b.docxIndex, b)
  const forced = new Set<number>()
  sectionGeoms([...sections]).forEach((g, i) => {
    if (g.forceBreak) forced.add(sections[i].firstBlockIndex)
  })
  return {
    paraEffective: (i) => byIndex.get(i)?.format?.effective,
    pageBreakBeforeKeepsSpace: (parsed.compatibilityMode ?? 0) < 15,
    cellParaEffective: (i, r, c, p) =>
      byIndex.get(i)?.table?.rows[r]?.[c]?.richParas?.[p]?.effective,
    tableModel: (i) => byIndex.get(i)?.table ?? undefined,
    additiveSpacing: additiveParagraphSpacing(),
    autoSpacingPt: autoSpacingPt(),
    showDeleted,
    forcedSectionStarts: forced,
    listGroupOf: (numId) => parsed.numbering.get(numId)?.abstractNumId,
  }
}

const PARA_TYPES = new Set(['docParagraph', 'docHeading', 'docListItem'])

const TEXT_ATOMS = new Set(['docNoteRef', 'docInlineMath'])

export function isParaNode(node: PmNode): boolean {
  return PARA_TYPES.has(node.type.name)
}

export function isSkippedProtected(node: PmNode): boolean {
  if (node.type.name !== 'docProtected') return false
  const { label, previewText, fieldDisplay } = node.attrs
  if (previewText) return false
  if (label === 'Section break paragraph') return true
  return (
    !fieldDisplay &&
    (label === 'Auto TOC (updates when opened in Word)' || label === 'Field end marker')
  )
}

interface InlineBreak {
  kind: 'page' | 'col'
  before: boolean
  after: boolean
}

function isDeleted(node: PmNode): boolean {
  return node.marks.some((m) => m.type.name === 'del')
}

function inlineText(child: PmNode): string {
  if (child.isText) return child.text ?? ''
  if (child.type.name === 'hardBreak') return ''
  if (child.type.name === 'docInlineMath') return String(child.attrs.text ?? '')
  if (TEXT_ATOMS.has(child.type.name)) return 'x'
  return child.textContent
}

function hasPicture(child: PmNode): boolean {
  if (child.type.name === 'docInlineImage') return true
  let found = false
  child.descendants((n) => {
    if (n.type.name === 'docInlineImage') found = true
    return !found
  })
  return found
}

function paraBreaks(
  node: PmNode,
  showDeleted: boolean,
): { breaks: InlineBreak[]; text: boolean; picture: boolean; hardBreaks: number } {
  const parts: Array<{ br?: InlineBreak['kind']; text: string }> = []
  let picture = false
  let hardBreaks = 0
  node.forEach((child) => {
    if (child.type.name === 'hardBreak') {
      hardBreaks++
      const kind = child.attrs.pageBreak ? 'page' : child.attrs.colBreak ? 'col' : undefined
      if (kind && (showDeleted || !isDeleted(child))) parts.push({ br: kind, text: '' })
      return
    }
    if (hasPicture(child)) picture = true
    parts.push({ text: inlineText(child) })
  })
  const breaks: InlineBreak[] = []
  parts.forEach((p, i) => {
    if (!p.br) return
    const before = parts.slice(0, i).some((q) => !q.br && q.text.trim() !== '')
    const after = parts.slice(i + 1).some((q) => !q.br && q.text.trim() !== '')
    breaks.push({ kind: p.br, before, after })
  })
  const text = parts.some((p) => !p.br && p.text.trim() !== '')
  return { breaks, text, picture, hardBreaks }
}

function classifyBreaks(brs: InlineBreak[], fieldBreak: boolean) {
  const all = fieldBreak ? [{ kind: 'field' as const, before: false, after: false }] : brs
  const hasText = all.some((x) => x.before || x.after)
  const leading = all.filter((x) => !x.before).length
  const trailing = all.filter((x) => !x.after).length
  const inner: number[] = []
  let leadingCut = false
  all.forEach((x, i) => {
    if (!x.after || x.kind !== 'page') return
    if (!x.before && i !== leading - 1) return
    inner.push(i)
    if (!x.before) leadingCut = true
  })
  return { count: all.length, hasText, leading, trailing, inner, leadingCut }
}

function hasForcedBreakIn(node: PmNode): boolean {
  let found = false
  node.descendants((n) => {
    if (found) return false
    if (n.type.name === 'docParagraph' && n.attrs.pageBreakBefore) found = true
    return !found
  })
  return found
}

const INHERITED: ReadonlySet<string> = new Set([
  'paraStyle',
  'tableStyle',
  'numbering',
  'docDefaults',
])

function inheritedFlag(
  eff: EffectivePPr | undefined,
  key: 'keepNext' | 'pageBreakBefore',
): boolean {
  return !!eff && eff[key] && INHERITED.has(eff.source[key])
}

function rowPlanOf(table: PmNode, docxIndex: number | undefined, props: PlanProps): RowPlan[] {
  const model = docxIndex === undefined ? undefined : props.tableModel?.(docxIndex)
  const rows: RowPlan[] = []
  table.forEach((row, _off, ri) => {
    if (row.type.name !== 'docTableRow') return
    const modelRow = model?.rows[ri]
    const plan: RowPlan = {
      isHeader: !!row.attrs.repeatHeader,
      cantSplit: !!row.attrs.cantSplit,
    }
    const h = Number(row.attrs.heightTwips)
    if (h > 0 && row.attrs.heightRule !== 'exact') plan.minHPt = Math.min(h, 31680) / 20
    if (modelRow && modelRow.length > 0 && modelRow.every((c) => c.vMerge === 'continue'))
      plan.vMergeContinue = true

    let firstPara: PmNode | undefined
    row.firstChild?.forEach((child) => {
      if (!firstPara && isParaNode(child)) firstPara = child
    })
    if (firstPara) {
      const direct = firstPara.attrs.keepNext
      if (direct === true) plan.keepNext = true
      else if (direct == null && docxIndex !== undefined) {

        const modelCell = modelRow?.findIndex((c) => c.vMerge !== 'continue') ?? -1
        const eff =
          modelCell >= 0 ? props.cellParaEffective?.(docxIndex, ri, modelCell, 0) : undefined
        if (inheritedFlag(eff, 'keepNext')) plan.keepNext = true
      }
    }
    if (hasForcedBreakIn(row)) plan.hasForcedBreak = true
    rows.push(plan)
  })
  return rows
}

function listGroup(node: PmNode, props: PlanProps): string | undefined {
  if (node.type.name !== 'docListItem') return undefined
  const numId = node.attrs.numId == null ? null : String(node.attrs.numId)
  if (numId === null) return 'none'
  return props.listGroupOf?.(numId) ?? numId
}

function paraSpaceBeforePt(
  node: PmNode,
  eff: EffectivePPr | undefined,
  prev: PmNode | undefined,
  index: number,
  props: PlanProps,
): number | undefined {
  const a = node.attrs
  const auto = a.spaceBeforeAuto ?? (a.spaceBefore == null && eff?.spacing.beforeAuto) ?? false
  let pt: number | undefined
  if (auto) pt = props.autoSpacingPt
  else if (a.spaceBefore != null) pt = Number(a.spaceBefore) / 20
  else if (eff) pt = eff.spacing.before / 20
  if (pt === undefined) return undefined
  if (auto) {
    if (index === 0) pt = 0
    else if (prev) {
      const g = listGroup(node, props)
      if (g !== undefined && listGroup(prev, props) === g) pt = 0
    }
  }
  const styleId = (a.styleId as string | null) ?? null

  const prevPara =
    !!prev && isParaNode(prev) && (!!styleId || (isBodyLook(prev) && isBodyLook(node)))
  const prevStyle = prevPara ? ((prev.attrs.styleId as string | null) ?? null) : undefined
  const ctx = styleId
    ? !!eff?.contextualSpacing && a.contextualSpacing !== false
    : a.contextualSpacing === true
  if (ctx && prevPara && prevStyle === styleId) pt = 0
  return Math.round(pt * 10) / 10
}

function prevSpaceAfterPt(prev: PmNode | undefined, props: PlanProps): number {
  if (!prev || !isParaNode(prev)) return 0
  const a = prev.attrs
  const idx = typeof a.docxIndex === 'number' ? (a.docxIndex as number) : undefined
  const eff = idx === undefined ? undefined : props.paraEffective(idx)
  const auto = a.spaceAfterAuto ?? (a.spaceAfter == null && eff?.spacing.afterAuto) ?? false
  if (auto) return props.autoSpacingPt
  if (a.spaceAfter != null) return Number(a.spaceAfter) / 20
  return (eff?.spacing.after ?? 0) / 20
}

function isBodyLook(node: PmNode): boolean {
  return node.type.name !== 'docHeading' || !!node.attrs.outlineOnly
}

export function buildBlockPlan(
  doc: PmNode,
  props: PlanProps,

  shiftOf?: (pos: number) => FloatShiftState | undefined,
): Map<PmNode, BlockPlan> {
  const plans = new Map<PmNode, BlockPlan>()
  let prev: PmNode | undefined
  let index = 0
  doc.forEach((node, pos) => {
    if (isSkippedProtected(node)) return
    const docxIndex =
      typeof node.attrs.docxIndex === 'number' ? (node.attrs.docxIndex as number) : undefined
    const base = {
      pos,
      node,
      ...(docxIndex !== undefined ? { docxIndex } : {}),
      colBreakBefore: false,
      colBreakAfter: false,
      hasCellBreak: false,
      innerBreakIdx: [] as number[],
      leadingBreakCut: false,
      breakOnly: false,
      hasText: false,
      leadingBreaks: 0,
      trailingBreaks: 0,
      breakCount: 0,
      hardBreaks: 0,
    }
    let plan: BlockPlan
    const shift = shiftOf?.(pos)
    if (node.type.name === 'docTable') {
      const tableGeom = tableGeomOf(node, shift)
      plan = {
        ...base,
        kind: 'table',
        pageBreakBeforeDirect: false,
        pageBreakBefore: false,
        hasCellBreak: hasForcedBreakIn(node),
        rowPlan: rowPlanOf(node, docxIndex, props),
        dropAtPageTop: !(
          index === 0 ||
          (docxIndex !== undefined && props.forcedSectionStarts?.has(docxIndex))
        ),
        ...(tableGeom ? { tableGeom } : {}),
        ...(shift ? { floatShift: shift } : {}),
      }
    } else if (isParaNode(node)) {
      const eff = docxIndex === undefined ? undefined : props.paraEffective(docxIndex)
      const { breaks, text, picture, hardBreaks } = paraBreaks(node, props.showDeleted)
      const pageBrs = breaks.filter((b) => b.kind === 'page')
      const colBrs = breaks.filter((b) => b.kind === 'col')
      const c = classifyBreaks(pageBrs, false)
      const direct = !!node.attrs.pageBreakBefore

      const leadingCol = colBrs.length === 1 && !colBrs[0].before
      const pageBreakBefore = direct || inheritedFlag(eff, 'pageBreakBefore')
      const leadingBr = c.hasText && c.leading > 0 && !c.leadingCut
      const spaceBeforePt = paraSpaceBeforePt(node, eff, prev, index, props)
      const forcedLeadSpacePt =
        pageBreakBefore && props.pageBreakBeforeKeepsSpace && index > 0 && spaceBeforePt
          ? Math.max(0, Math.round((spaceBeforePt - prevSpaceAfterPt(prev, props)) * 10) / 10)
          : undefined
      plan = {
        ...base,
        kind: 'para',
        pageBreakBeforeDirect: direct,
        pageBreakBefore,
        breakCount: c.count,
        hardBreaks,
        hasText: c.hasText,
        leadingBreaks: c.leading,
        trailingBreaks: c.trailing,
        innerBreakIdx: c.inner,
        leadingBreakCut: c.leadingCut,
        breakOnly: c.count > 0 && !text && !picture,
        colBreakBefore: leadingCol,
        colBreakAfter: colBrs.length > 0 && !leadingCol,
        spaceBeforePt,
        dropAtPageTop: !(
          index === 0 ||
          pageBreakBefore ||
          leadingBr ||
          (docxIndex !== undefined && props.forcedSectionStarts?.has(docxIndex))
        ),
        ...(forcedLeadSpacePt !== undefined ? { forcedLeadSpacePt } : {}),
      }
    } else {
      const field = node.attrs.fieldDisplay as { kind?: string } | null
      const c = classifyBreaks([], field?.kind === 'pageBreak')
      const direct = !!node.attrs.pageBreakBefore

      const sb = node.attrs.imageParagraphSpaceBeforeAuto
        ? index === 0
          ? 0
          : props.autoSpacingPt
        : node.attrs.imageParagraphSpaceBefore != null
          ? Number(node.attrs.imageParagraphSpaceBefore) / 20
          : undefined
      const anchorGeom = anchorGeomOf(node)

      const boxes = node.attrs.textboxes as unknown[] | null
      const inlinePicture =
        !(Array.isArray(boxes) && boxes.length > 0) &&
        node.attrs.blockType === 'image' &&
        !!node.attrs.imageDataUrl &&
        !node.attrs.imageWrap
      plan = {
        ...base,
        kind: 'protected',
        pageBreakBeforeDirect: direct,
        pageBreakBefore: direct,
        breakCount: c.count,
        leadingBreaks: c.leading,
        trailingBreaks: c.trailing,
        ...(sb !== undefined ? { spaceBeforePt: Math.round(sb * 10) / 10 } : {}),
        ...(sb !== undefined && !inlinePicture ? { spaceBeforeInner: true as const } : {}),
        ...(anchorGeom ? { anchorGeom } : {}),
        ...(shift ? { floatShift: shift } : {}),
        dropAtPageTop: !(
          index === 0 ||
          direct ||
          (docxIndex !== undefined && props.forcedSectionStarts?.has(docxIndex))
        ),
      }
    }
    plans.set(node, plan)

    if (node.attrs.invisibleMarker) return
    prev = node
    index++
  })
  return plans
}

export type PlanOf = (el: HTMLElement) => BlockPlan | undefined

export function planByElement(
  doc: PmNode,
  view: { nodeDOM(pos: number): Node | null },
  props: PlanProps,
  shiftOf?: (pos: number) => FloatShiftState | undefined,
): PlanOf {
  const byEl = new Map<HTMLElement, BlockPlan>()
  for (const p of buildBlockPlan(doc, props, shiftOf).values()) {
    const dom = view.nodeDOM(p.pos)
    if (dom instanceof HTMLElement) byEl.set(dom, p)
  }
  return (el) => byEl.get(el)
}

export function planBreakFlags(p: BlockPlan): {
  breakBefore?: true
  breakBeforeBr?: true
  extraBreaksBefore?: number
  breakAfter?: true
  extraBreaksAfter?: number
  innerBreakCount: number
  leadingBreakCut?: true
  colBreakBefore?: true
  colBreakAfter?: true
  hasCellBreak?: true
} {
  const leadingBr = p.hasText && p.leadingBreaks > 0 && !p.leadingBreakCut
  return {
    ...(p.pageBreakBeforeDirect || leadingBr ? { breakBefore: true } : {}),
    ...(leadingBr ? { breakBeforeBr: true } : {}),
    ...(p.hasText && p.leadingBreaks > 1 ? { extraBreaksBefore: p.leadingBreaks - 1 } : {}),
    ...(p.trailingBreaks > 0 ? { breakAfter: true } : {}),
    ...(p.trailingBreaks > 1 ? { extraBreaksAfter: p.trailingBreaks - 1 } : {}),
    innerBreakCount: p.innerBreakIdx.length,
    ...(p.leadingBreakCut ? { leadingBreakCut: true } : {}),
    ...(p.colBreakBefore ? { colBreakBefore: true } : {}),
    ...(p.colBreakAfter ? { colBreakAfter: true } : {}),
    ...(p.hasCellBreak ? { hasCellBreak: true } : {}),
  }
}

export interface PlanDiff {

  cls: string
  block: number
  docxIndex?: number
  plan: unknown
  scrape: unknown
}

export function comparePlanToBlocks(
  blocks: BlockBox[],
  planOf: (el: HTMLElement) => BlockPlan | undefined,
  metaOf?: BlockMetaOf,
): PlanDiff[] {
  const diffs: PlanDiff[] = []
  blocks.forEach((b, i) => {

    if (!b.el || b.el.classList.contains('ProseMirror-widget')) return
    const p = planOf(b.el)
    const push = (cls: string, plan: unknown, scrape: unknown) =>
      diffs.push({
        cls,
        block: i,
        ...(b.docxIndex !== undefined ? { docxIndex: b.docxIndex } : {}),
        plan,
        scrape,
      })
    if (!p) {
      push('unplanned', undefined, b.el.className.slice(0, 40))
      return
    }
    const meta = b.docxIndex === undefined ? undefined : metaOf?.(b.docxIndex)
    const f = planBreakFlags(p)
    const flag = (
      cls: string,
      plan: boolean | number | undefined,
      scrape: boolean | number | undefined,
    ) => {
      if ((plan ?? false) !== (scrape ?? false)) push(cls, plan ?? false, scrape ?? false)
    }
    flag('pageBreakBefore', p.pageBreakBeforeDirect, b.el.classList.contains('page-break-before'))
    if (metaOf)
      flag(
        'pageBreakBeforeStyle',
        p.pageBreakBefore,
        p.pageBreakBeforeDirect || !!meta?.breakBefore,
      )

    const sc: Record<string, unknown> = b.shadowScrape ?? {
      ...b,
      innerBreakCount: b.innerBreaks?.length ?? 0,
      breakOnly: b.breakOnlyLineH !== undefined,
    }
    flag('breakBefore', f.breakBefore, sc.breakBefore as boolean | undefined)
    flag('breakBeforeBr', f.breakBeforeBr, sc.breakBeforeBr as boolean | undefined)
    flag('extraBreaksBefore', f.extraBreaksBefore, sc.extraBreaksBefore as number | undefined)
    flag('breakAfter', f.breakAfter, sc.breakAfter as boolean | undefined)
    flag('extraBreaksAfter', f.extraBreaksAfter, sc.extraBreaksAfter as number | undefined)
    flag('innerBreakCount', f.innerBreakCount, sc.innerBreakCount as number)
    flag('leadingBreakCut', f.leadingBreakCut, sc.leadingBreakCut as boolean | undefined)
    flag('breakOnly', p.breakOnly, sc.breakOnly as boolean)
    flag('colBreakBefore', f.colBreakBefore, sc.colBreakBefore as boolean | undefined)
    flag('colBreakAfter', f.colBreakAfter, sc.colBreakAfter as boolean | undefined)
    flag('hasCellBreak', f.hasCellBreak, sc.hasCellBreak as boolean | undefined)
    if (p.rowPlan) {
      const trs = outerTableRows(b.el)
      if (trs.length !== p.rowPlan.length) push('row.count', p.rowPlan.length, trs.length)
      const rowFlags = meta?.tableRowFlags
      p.rowPlan.forEach((r, ri) => {
        const tr = trs[ri]
        if (!tr) return
        const live = (attr: string) =>
          tr.hasAttribute(attr) ? tr.getAttribute(attr) === '1' : undefined
        flag(`row.isHeader`, r.isHeader, live('data-repeat-header') ?? !!rowFlags?.[ri]?.isHeader)
        flag(`row.cantSplit`, r.cantSplit, live('data-cant-split') ?? !!rowFlags?.[ri]?.cantSplit)
        if (metaOf) {
          flag(`row.keepNext`, r.keepNext, rowFlags?.[ri]?.keepNext)
          const minPt =
            rowFlags?.[ri]?.minHPx === undefined ? undefined : (rowFlags[ri].minHPx! * 72) / 96
          if (Math.abs((r.minHPt ?? 0) - (minPt ?? 0)) > 0.05) push('row.minH', r.minHPt, minPt)
        }
        flag(`row.forcedBreak`, r.hasForcedBreak, !!tr.querySelector('p.page-break-before'))
      })
    }
    compareFloatGeom(p, sc, push)

    const afterGap = b.el.previousElementSibling?.classList.contains('page-gap') ?? false
    if (
      p.spaceBeforePt !== undefined &&
      p.kind !== 'table' &&
      !p.pageBreakBeforeDirect &&
      !afterGap &&
      typeof getComputedStyle === 'function'
    ) {
      const prop = spaceBeforeProp()
      const host = p.spaceBeforeInner
        ? b.el.querySelector<HTMLElement>(':scope > .doc-anchor-line, :scope > .doc-textbox-stray')
        : b.el
      const css =
        host && getComputedStyle(host)[prop === 'padding-top' ? 'paddingTop' : 'marginTop']
      const pt = css ? cssLengthPt(css) : undefined
      if (pt !== undefined && Math.abs(pt - p.spaceBeforePt) > 0.15)
        push('spaceBefore', p.spaceBeforePt, Math.round(pt * 100) / 100)
    }

    const leadPx = b.shadowScrape?.leadPx
    if (
      typeof leadPx === 'number' &&
      !p.pageBreakBeforeDirect &&
      typeof getComputedStyle === 'function' &&
      cssLengthPt(getComputedStyle(b.el).marginTop) !== undefined
    ) {
      const planPt = ((b.leadFoldPx ?? 0) * 72) / 96
      const domPt = (leadPx * 72) / 96

      if (Math.abs(planPt - domPt) > 0.375)
        push('lead', Math.round(planPt * 100) / 100, Math.round(domPt * 100) / 100)
    }
  })
  return diffs
}

function compareFloatGeom(
  p: BlockPlan,
  sc: Record<string, unknown>,
  push: (cls: string, plan: unknown, scrape: unknown) => void,
): void {
  const g = p.tableGeom ?? p.anchorGeom
  const num = (cls: string, plan: number | undefined, scrape: unknown) => {
    const s = typeof scrape === 'number' ? scrape : undefined
    if (Math.abs((plan ?? 0) - (s ?? 0)) > 0.05) push(cls, plan, s)
  }
  const same = (cls: string, plan: unknown, scrape: unknown) => {
    if ((plan ?? false) !== (scrape ?? false)) push(cls, plan ?? false, scrape ?? false)
  }
  num('float.pageRelVy', g?.pageRelV?.yPx, sc.pageRelVyPx)
  same('float.pageRelVAnchor', g?.pageRelV?.band, sc.pageRelVAnchor)
  same('float.pageRelVSpec', g?.pageRelV?.spec, sc.pageRelVSpec)
  num('float.lift', g?.liftPx, sc.liftPx)
  same('float.pushWhole', g?.pushWhole, sc.floatPushWhole)
  same('float.bandKeep', g?.bandKeep, sc.bandKeep)
  if (g?.pageRelV || sc.pageRelVyPx !== undefined)
    num('float.shift', p.floatShift?.flow ? 0 : p.floatShift?.dyPx, sc.floatShiftPx)
  if (p.tableGeom) same('float.flowed', p.floatShift?.flow, sc.floatFlowed)
}

function cssLengthPt(css: string): number | undefined {
  const v = parseFloat(css)
  if (!Number.isFinite(v)) return undefined
  return css.trim().endsWith('pt') ? v : (v * 72) / 96
}

export function planDiffHistogram(diffs: readonly PlanDiff[]): Record<string, number> {
  const out: Record<string, number> = {}
  for (const d of diffs) out[d.cls] = (out[d.cls] ?? 0) + 1
  return out
}
