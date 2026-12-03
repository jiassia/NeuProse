import { BlockIndex } from './pagination-index'
import { formatPageNumber, hfVariantOf, hfVariantReservedPx, type HfVariant } from './pagination-hf'
import {
  applyLeadSpills,
  applyLiftTops,
  markTableSeamSlices,
  pageCapacityPx,
  pageNoAfterOf,
  pageOfY,
  pinnedFloatPage,
  sectionFirstPages,
} from './pagination-slices'
import type {
  BlockBox,
  FloatSplitPatch,
  PageRegion,
  PageSlice,
  SectionGeom,
  SectionHfHeights,
} from './pagination-types'

export const LEAD_ROW_TOL_PX = 1.5

export function leadDropsSpaceBefore(blocks: { section?: number }[], i: number): boolean {
  return i > 0 && (blocks[i].section ?? 0) === (blocks[i - 1].section ?? 0)
}

export type PageLeadKind = 'block' | 'row' | 'cell' | 'line' | 'tail'

export interface PageLead {

  block: number
  kind: PageLeadKind

  row?: number

  lineOffset?: number
}

export interface PageCut {
  start: number
  end: number
  section: number
  regions?: PageRegion[]
  repeatHeader?: PageSlice['repeatHeader']
  continuedSection?: true
  physHeight?: number
  liftTop?: number
  leadSpill?: number
  leadTable?: true
  cutTable?: true
  tailTable?: true
  lead: PageLead

  capacityPx: number

  usedPx: number

  physUsedPx: number

  padPx: number
  hf: { variant: HfVariant; headerPx: number; footerPx: number }

  leadDropsSpaceBefore: boolean

  leadMtPx?: number
  pageNo: number
  display: string

  blank: boolean

  floats: number[]

  gap?: PageGapFacts

  gapOffsetPx: number

  flowOffsetPx: number
}

export type PageGapKind = 'block' | 'inline' | 'table' | 'cell' | 'cut'

export interface PageGapFacts {
  kind: PageGapKind

  heightPx: number

  marginBottomPx: number

  marginTopPx: number

  marginLeftPx: number

  topPushPx?: number

  pullUpPx: number

  repeatHeaderPx: number

  floatGap?: true

  flowTopPx?: number

  pageBox?: { left: number; width: number }
}

export interface FlowCarry {
  y: number
  px: number
}

export interface GapLedgerEntry extends PageGapFacts {

  page: number
}

export function applyGapLedger(cuts: PageCut[], ledger: readonly GapLedgerEntry[]): void {
  const byPage = new Map<number, PageGapFacts>()
  for (const { page, ...facts } of ledger) byPage.set(page, facts)
  let gapOffsetPx = 0
  let flowOffsetPx = 0
  cuts.forEach((cut, i) => {
    const gap = byPage.get(i)
    if (gap) {
      cut.gap = gap
      gapOffsetPx += gap.heightPx - gap.pullUpPx
      if (!gap.floatGap) flowOffsetPx += gap.heightPx - gap.pullUpPx + gap.repeatHeaderPx
    } else delete cut.gap
    cut.gapOffsetPx = gapOffsetPx
    cut.flowOffsetPx = flowOffsetPx
  })
}

export function flowOffsetAt(
  cuts: readonly PageCut[],
  carries: readonly FlowCarry[],
  y: number,
  tol = 0,
): number {
  let off = 0
  for (const cut of cuts) {
    const gap = cut.gap
    if (!gap || gap.floatGap || (gap.flowTopPx ?? cut.start) > y + tol) continue
    off += gap.heightPx - gap.pullUpPx + gap.repeatHeaderPx
  }
  return carries.reduce((s, c) => (c.y <= y + tol ? s + c.px : s), off)
}

export function learnGapFlowTops(cuts: readonly PageCut[], widgetTops: readonly number[]): boolean {
  const turns = cuts.filter((c, i) => i > 0 && c.gap && c.gap.kind !== 'cut')
  if (turns.length !== widgetTops.length) return false
  turns.forEach((cut, i) => {
    const prev = cuts[cuts.indexOf(cut) - 1]
    cut.gap!.flowTopPx = widgetTops[i] - prev.gapOffsetPx
  })
  return true
}

export function topPushAt(cuts: readonly PageCut[], page: number): number | undefined {
  for (let p = page; p >= 0; p--) {
    const push = cuts[p].gap?.topPushPx
    if (push !== undefined) return push
  }
  return undefined
}

export interface PagePaperEdge {
  page: number
  gap: PageGapFacts

  top: number

  prevBottom: number
  gapTop: number
  gapBottom: number
}

export function pagePaperEdges(cuts: readonly PageCut[], firstMarginTop: number): PagePaperEdge[] {
  const out: PagePaperEdge[] = []
  cuts.forEach((cut, page) => {
    const gap = cut.gap
    if (!gap || page === 0) return
    const gapTop =
      gap.flowTopPx === undefined
        ? firstMarginTop + cut.start + cut.gapOffsetPx - gap.heightPx
        : firstMarginTop + gap.flowTopPx + cuts[page - 1].gapOffsetPx
    const gapBottom = gapTop + gap.heightPx
    out.push({
      page,
      gap,
      top: gapBottom - gap.marginTopPx,
      prevBottom: gapTop + gap.marginBottomPx,
      gapTop,
      gapBottom,
    })
  })
  return out
}

export function floatPageOf(cuts: readonly PageCut[], block: number): number | undefined {
  const i = cuts.findIndex((c) => c.floats.includes(block))
  return i >= 0 ? i : undefined
}

export const pageReaderShadow = {
  enabled: false,
  count: 0,
  diag: [] as string[],
  report(reader: string, dom: unknown, cut: unknown, detail = ''): void {
    this.count++
    if (this.diag.length < 40)
      this.diag.push(
        `${reader}: dom ${String(dom)} vs cut ${String(cut)}${detail ? ` ${detail}` : ''}`,
      )
  },
}

export interface PageCutOptions {
  evenOddHf?: boolean
  titlePgOf?: (section: number) => boolean | undefined
  pageNumberFmtOf?: (section: number) => string | undefined
  floatSplits?: FloatSplitPatch[]
}

export function applyPageWindows(cuts: PageCut[], blocks: BlockBox[], geoms: SectionGeom[]): void {
  markTableSeamSlices(cuts, blocks)
  applyLiftTops(cuts, blocks)
  applyLeadSpills(cuts, blocks, geoms)
}

export function hoistWindow(
  slice: Pick<PageSlice, 'start' | 'end' | 'regions'>,
  anchorTop: number,
): { start: number; end: number; dy: number; multiCol: boolean } | null {
  if (!slice.regions) {
    return { start: slice.start, end: slice.end, dy: anchorTop - slice.start, multiCol: false }
  }
  for (const region of slice.regions) {
    for (const col of region.columns) {
      if (anchorTop >= col.start && anchorTop < col.end) {
        return {
          start: col.start,
          end: col.end,
          dy: region.top + anchorTop - col.start,
          multiCol: region.columns.length > 1,
        }
      }
    }
  }
  return null
}

export function headingPagesOf(
  blocks: readonly BlockBox[],
  cuts: readonly PageCut[],
  headings: ReadonlyArray<HTMLElement | null>,
): { pages: number[]; misses: number } {
  const byEl = new Map<HTMLElement, BlockBox>()
  const byIdx = new Map<string, BlockBox>()
  for (const b of blocks) {
    if (!b.el) continue
    byEl.set(b.el, b)
    if (b.docxIndex !== undefined && !byIdx.has(String(b.docxIndex)))
      byIdx.set(String(b.docxIndex), b)
  }
  let misses = 0
  const pages = headings.map((el) => {
    const idx = el?.dataset.idx
    const block = el
      ? (byEl.get(el) ?? (idx !== undefined ? byIdx.get(idx) : undefined))
      : undefined
    if (!block) {
      misses++
      return cuts[0].pageNo
    }
    const i = pageOfY(cuts as PageCut[], block.top)
    return cuts[Math.min(Math.max(i, 0), cuts.length - 1)].pageNo
  })
  return { pages, misses }
}

const px1 = (v: number | undefined) => (v === undefined ? '' : v.toFixed(1))

export function pageCutSignature(cuts: readonly PageCut[]): string {
  return cuts
    .map((c) =>
      [
        c.start.toFixed(1),
        c.end.toFixed(1),
        c.section,
        `${c.lead.kind}${c.lead.block}${c.lead.row ?? ''}`,
        c.hf.variant,
        c.pageNo,
        c.regions?.length ?? 0,
        px1(c.repeatHeader?.height),
        px1(c.liftTop),
        px1(c.leadSpill),
        `${c.leadTable ? 'L' : ''}${c.cutTable ? 'C' : ''}${c.tailTable ? 'T' : ''}`,
      ].join(':'),
    )
    .join('|')
}

export function pageCutDiffs(a: readonly PageCut[], b: readonly PageCut[]): string[] {
  const out: string[] = []
  if (a.length !== b.length) out.push(`pages ${a.length} vs ${b.length}`)
  const n = Math.min(a.length, b.length)
  const near = (x: number | undefined, y: number | undefined) => Math.abs((x ?? 0) - (y ?? 0)) < 0.5
  for (let i = 0; i < n; i++) {
    const x = a[i]
    const y = b[i]
    const facts: Array<[string, boolean, unknown, unknown]> = [
      ['start', near(x.start, y.start), x.start, y.start],
      ['end', near(x.end, y.end), x.end, y.end],
      ['section', x.section === y.section, x.section, y.section],
      [
        'lead',
        x.lead.kind === y.lead.kind && x.lead.block === y.lead.block && x.lead.row === y.lead.row,
        `${x.lead.kind}${x.lead.block}${x.lead.row ?? ''}`,
        `${y.lead.kind}${y.lead.block}${y.lead.row ?? ''}`,
      ],
      ['capacity', near(x.capacityPx, y.capacityPx), x.capacityPx, y.capacityPx],
      ['hf', x.hf.variant === y.hf.variant, x.hf.variant, y.hf.variant],
      ['pageNo', x.pageNo === y.pageNo, x.pageNo, y.pageNo],
      [
        'regions',
        (x.regions?.length ?? 0) === (y.regions?.length ?? 0),
        x.regions?.length,
        y.regions?.length,
      ],
      [
        'repeatHeader',
        near(x.repeatHeader?.height, y.repeatHeader?.height),
        x.repeatHeader?.height,
        y.repeatHeader?.height,
      ],
      ['liftTop', near(x.liftTop, y.liftTop), x.liftTop, y.liftTop],
      ['leadSpill', near(x.leadSpill, y.leadSpill), x.leadSpill, y.leadSpill],
      ['leadTable', !!x.leadTable === !!y.leadTable, x.leadTable, y.leadTable],
      ['cutTable', !!x.cutTable === !!y.cutTable, x.cutTable, y.cutTable],
      ['tailTable', !!x.tailTable === !!y.tailTable, x.tailTable, y.tailTable],
    ]
    for (const [name, same, va, vb] of facts)
      if (!same) out.push(`p${i + 1} ${name} ${String(va)} vs ${String(vb)}`)
  }
  return out
}

function leadOf(
  blocks: BlockBox[],
  index: BlockIndex,
  y: number,
  floatSplits: FloatSplitPatch[] | undefined,
): PageLead {
  const fsplit = floatSplits?.find((f) => f.cutYs.some((c) => Math.abs(c - y) < 0.5))
  const fsIdx = fsplit ? index.firstAtTop(fsplit.blockTop, (bb) => !!bb.el && !!bb.floatTable) : -1
  const fsBlock = fsIdx >= 0 ? blocks[fsIdx] : undefined
  const i = fsBlock ? -1 : index.firstAtTop(y)
  if (i >= 0 && blocks[i].el) return { block: i, kind: 'block' }
  const b = fsBlock ?? index.containing(y, (bb) => !!bb.el)
  if (!b?.el) return { block: -1, kind: 'tail' }
  const bi = blocks.indexOf(b)
  const cutOff = y - b.top - (b.spaceBeforePx ?? 0) - (fsBlock ? fsplit!.dyPx : 0)
  const rows = b.tableRows
  if (rows && rows.length > 0) {
    let top = 0
    let inside = -1
    for (let r = 0; r < rows.length; r++) {
      if (top <= cutOff + 0.5) inside = r
      if (Math.abs(top - cutOff) < LEAD_ROW_TOL_PX) return { block: bi, kind: 'row', row: r }
      top += rows[r].height
    }
    return { block: bi, kind: 'cell', row: inside, lineOffset: cutOff }
  }
  return { block: bi, kind: 'line', lineOffset: cutOff }
}

export function buildPageCuts(
  blocks: BlockBox[],
  slices: PageSlice[],
  geoms: SectionGeom[],
  hfHeights: SectionHfHeights[],
  opts: PageCutOptions = {},
): PageCut[] {
  const index = new BlockIndex(blocks)
  const firsts = sectionFirstPages(slices)
  const geomOf = (s: number) => geoms[Math.max(0, Math.min(s, geoms.length - 1))]
  const floats: number[][] = slices.map(() => [])
  blocks.forEach((b, i) => {
    if (b.el && (b.floated || b.floatTable) && slices.length > 0)
      floats[pinnedFloatPage(slices, b.top)].push(i)
  })
  let prevNo = 0
  let prevSection = -1
  const cuts: PageCut[] = slices.map((s, i) => {
    const g = geomOf(s.section)
    const pageNo = pageNoAfterOf(geomOf, prevNo, prevSection, s.section)
    prevNo = pageNo
    prevSection = s.section
    const capacityPx = pageCapacityPx(g, firsts[i], pageNo)
    const usedPx = s.end - s.start + (s.repeatHeader?.height ?? 0)
    const physUsedPx = s.regions ? (s.physHeight ?? usedPx) : usedPx
    const bodyPx = g.vertical
      ? firsts[i] && g.firstBodyHeight !== undefined
        ? g.firstBodyHeight
        : g.evenBodyHeight !== undefined && pageNo % 2 === 0
          ? g.evenBodyHeight
          : (g.contentWidth ?? capacityPx)
      : capacityPx
    const lead = leadOf(blocks, index, s.start, opts.floatSplits)
    const lb = lead.kind === 'block' ? blocks[lead.block] : undefined
    const leadKeepsPx = lb?.leadMtPx
    const leadDrops =
      !!lb &&
      (!!blocks[lead.block - 1]?.breakAfter ||
        (leadKeepsPx === undefined &&
          (!!lb.breakBefore || (lb.dropAtPageTop ?? leadDropsSpaceBefore(blocks, lead.block)))))
    const variant = hfVariantOf(opts.titlePgOf?.(s.section), firsts[i], !!opts.evenOddHf, pageNo)
    const h = hfHeights[Math.max(0, Math.min(s.section, hfHeights.length - 1))] ?? {
      headerPx: 0,
      footerPx: 0,
    }
    const hf = hfVariantReservedPx(h, variant)
    return {
      start: s.start,
      end: s.end,
      section: s.section,
      ...(s.regions ? { regions: s.regions } : {}),
      ...(s.repeatHeader ? { repeatHeader: s.repeatHeader } : {}),
      ...(s.continuedSection ? { continuedSection: true } : {}),
      ...(s.physHeight !== undefined ? { physHeight: s.physHeight } : {}),
      lead,
      capacityPx,
      usedPx,
      physUsedPx,
      padPx: Math.max(0, bodyPx - physUsedPx),
      hf: { variant, ...hf },
      leadDropsSpaceBefore: leadDrops,
      ...(!leadDrops && leadKeepsPx !== undefined ? { leadMtPx: leadKeepsPx } : {}),
      pageNo,
      display: formatPageNumber(pageNo, opts.pageNumberFmtOf?.(s.section)),
      blank: s.end === s.start,
      floats: floats[i],
      gapOffsetPx: 0,
      flowOffsetPx: 0,
    }
  })
  applyPageWindows(cuts, blocks, geoms)
  return cuts
}
