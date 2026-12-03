import { alignedOffset } from './editor/anchor-geometry'
import { FOOTNOTE_SEPARATOR_H } from './line-metrics'
import type {
  BlockBox,
  PageSlice,
  RowCellBox,
  RowSplitRule,
  SectionGeom,
  SliceOutputs,
  TableRowBox,
  ColumnLineSplit,
  LineBox,
} from './pagination-types'

export function pinnedFloatPage(slices: PageSlice[], anchorTop: number): number {
  const idx = slices.findIndex((s) => anchorTop >= s.start && anchorTop < s.end)
  if (idx >= 0) return idx
  return anchorTop < (slices[0]?.start ?? 0) ? 0 : Math.max(0, slices.length - 1)
}

export function anchorBoxLift(
  top: number,
  bottom: number,
  winStart: number,
  winEnd: number,
): number {
  if (top < winStart) return winStart - top
  if (bottom > winEnd) return Math.max(winEnd - bottom, winStart - top)
  return 0
}

export const TABLE_SEAM_PX = 1

export const ROW_SEAM_TOL_PX = 0.5

export interface SeamDecision {
  row: number
  offset: number
}

export function seamDecision(rowTops: readonly number[], cutY: number): SeamDecision | null {
  let best: SeamDecision | null = null
  for (let i = 0; i < rowTops.length; i++) {
    const offset = cutY - rowTops[i]
    if (Math.abs(offset) <= ROW_SEAM_TOL_PX && (!best || Math.abs(offset) < Math.abs(best.offset)))
      best = { row: i, offset }
  }
  return best
}

export function tableRowTops(table: {
  top: number
  tableRows?: ReadonlyArray<{ height: number }>
}): number[] {
  const tops: number[] = []
  let y = table.top
  for (const row of table.tableRows ?? []) {
    tops.push(y)
    y += row.height
  }
  return tops
}

export function seamWindow(
  slice: PageSlice,
  next: PageSlice | undefined,
): { lift: number; extend: number } {
  const lift = slice.cutTable
    ? TABLE_SEAM_PX
    : slice.tailTable && !slice.liftTop
      ? -TABLE_SEAM_PX
      : 0
  const extend = next?.leadTable
    ? -TABLE_SEAM_PX
    : next?.cutTable || next?.tailTable
      ? TABLE_SEAM_PX
      : 0
  return { lift, extend }
}

export function applyLiftTops(slices: PageSlice[], blocks: BlockBox[]): void {
  const lifted = blocks.filter((b) => b.liftPx)
  const hung = blocks.filter((b) => pageRelHang(b) < 0)
  if (lifted.length === 0 && hung.length === 0) return
  for (const s of slices) {
    const lift = Math.max(
      0,
      ...lifted
        .filter((b) => b.top < s.start && b.top + b.liftPx! >= s.start)
        .map((b) => s.start - b.top),
      ...hung
        .filter((b) => b.top >= s.start - 0.5 && b.top < s.end && b.top + pageRelHang(b) < s.start)
        .map((b) => s.start - (b.top + pageRelHang(b))),
    )
    if (lift > 0) s.liftTop = lift
  }
}

export function pageRelHang(b: BlockBox): number {
  if (b.pageRelVyPx === undefined) return 0
  const dy = b.floatShiftPx ?? 0
  return dy < 0 ? dy : 0
}

function leadSpillAt(blocks: BlockBox[], end: number, bottom: number): number | undefined {
  if (end <= bottom + 0.5) return undefined
  let lo = 0
  let hi = blocks.length - 1
  let k = -1
  while (lo <= hi) {
    const mid = (lo + hi) >> 1
    if (blocks[mid].top < end - 0.5) {
      k = mid
      lo = mid + 1
    } else hi = mid - 1
  }
  for (; k >= 0; k--) {
    const b = blocks[k]
    if (b.floated || b.floatTable) continue
    const textBottom = b.top + b.height - (b.spaceAfterPx ?? 0)
    const spill = Math.min(b.lineLeadPx ?? 0, textBottom - bottom)
    return spill > 0.5 ? spill : undefined
  }
  return undefined
}

export function applyLeadSpills(
  slices: PageSlice[],
  blocks: BlockBox[],
  geoms: SectionGeom[],
): void {
  const firsts = sectionFirstPages(slices)
  slices.forEach((s, i) => {
    delete s.leadSpill
    const g = geoms[Math.max(0, Math.min(s.section, geoms.length - 1))]

    if (g?.vertical) return
    if (s.regions) {
      for (const r of s.regions)
        for (const c of r.columns) {
          delete c.leadSpill
          const spill = leadSpillAt(
            blocks,
            c.end,
            c.start + r.height - (c.repeatHeader?.height ?? 0),
          )
          if (spill !== undefined) c.leadSpill = spill
        }
      return
    }
    const cap = (firsts[i] ? g?.firstContentHeight : undefined) ?? g?.contentHeight
    if (!cap) return
    const spill = leadSpillAt(blocks, s.end, s.start + cap - (s.repeatHeader?.height ?? 0))
    if (spill !== undefined) s.leadSpill = spill
  })
}

export function markTableSeamSlices(slices: PageSlice[], blocks: BlockBox[]): void {
  let bi = 0
  for (let i = 1; i < slices.length; i++) {
    const s = slices[i]
    if (s.regions) continue
    while (bi < blocks.length && blocks[bi].top < s.start - ROW_SEAM_TOL_PX) bi++
    const lead = blocks[bi]
    if (lead?.el?.tagName === 'TABLE' && seamDecision([lead.top], s.start)) {
      s.leadTable = true
      continue
    }
    const prev = blocks[bi - 1]
    if (prev?.el?.tagName !== 'TABLE') continue

    const boxBottom =
      prev.top + prev.height - (prev.spaceAfterPx ?? 0) - (prev.footnoteExtraPx ?? 0)
    if (boxBottom > s.start + ROW_SEAM_TOL_PX) {

      if (cutOnRowSeam(prev, s.start)) s.cutTable = true
      continue
    }
    if (seamDecision([boxBottom], s.start)) s.tailTable = true
  }
}

function cutOnRowSeam(table: BlockBox, y: number): boolean {
  if (!table.tableRows?.length) return true
  return seamDecision(tableRowTops(table), y) !== null
}

const BAND_KEEP_MIN_H = 14

const WRAP_SLIVER_PX = 36

export function computePageSlices(
  blocks: BlockBox[],
  contentHeight: number,
  totalHeight: number,
): PageSlice[] {
  return computeSectionedSlices(blocks, [{ contentHeight, forceBreak: false }], totalHeight)
}

function lineCut(block: BlockBox, pageStart: number, limit: number): number | null {
  const offs = block.lineOffsets
  if (!offs || offs.length === 0) return null
  const minLines = block.splitMinLines ?? 1
  const headMinIdx = block.top >= pageStart ? minLines - 1 : 0
  const tailMaxIdx = offs.length - minLines
  let cut: number | null = null
  for (let k = headMinIdx; k <= tailMaxIdx; k++) {
    const y = block.top + offs[k]
    if (y > limit) break
    if (y > pageStart) cut = y
  }
  return cut
}

export function computeSectionedSlices(
  blocks: BlockBox[],
  geoms: SectionGeom[],
  totalHeight: number,
): PageSlice[] {
  const total = Math.max(totalHeight, 0)

  const sectionHasBlocks = new Set<number>()
  for (const b of blocks) sectionHasBlocks.add(b.section ?? 0)
  const firstSection = blocks[0]?.section ?? 0
  if (geoms.length === 0 || geoms.every((g) => g.contentHeight <= 0)) {
    return [{ start: 0, end: total, section: firstSection }]
  }
  const geomOf = (s: number) => geoms[Math.max(0, Math.min(s, geoms.length - 1))]
  const emptySectionClaimsPage = (s: number) => {

    const st = geomOf(s).startType
    return (
      (st === undefined || st === 'nextPage' || st === 'evenPage' || st === 'oddPage') &&
      !sectionHasBlocks.has(s - 1)
    )
  }
  const initSection = firstSection > 0 && emptySectionClaimsPage(1) ? 0 : firstSection

  const starts: Array<{ y: number; section: number }> = [{ y: 0, section: initSection }]
  let pageStart = 0
  let curSection = initSection
  let contentH = Math.max(geomOf(curSection).contentHeight, 1)
  let pendingBreak = false
  const newPage = (y: number, section: number) => {
    pageStart = y
    starts.push({ y, section })
    contentH = Math.max(geomOf(section).contentHeight, 1)
  }
  for (const block of blocks) {
    const bSection = block.section ?? curSection
    if (bSection !== curSection) {
      let claimed = false
      for (let s = curSection + 1; s <= bSection; s++) {
        const gs = geomOf(s)
        if (gs.forceBreak && (block.top > pageStart || emptySectionClaimsPage(s))) {
          newPage(block.top, s)
          claimed = true
        }
      }
      curSection = bSection

      if (!claimed && block.top <= pageStart + 0.01) {
        starts[starts.length - 1].section = bSection
        contentH = Math.max(geomOf(bSection).contentHeight, 1)
      }
    }
    if ((pendingBreak || block.breakBefore) && block.top > pageStart) {
      newPage(block.top, curSection)
    }
    pendingBreak = false
    const bottom = block.top + block.height

    while (bottom > pageStart + contentH) {
      const cut = lineCut(block, pageStart, pageStart + contentH)
      if (cut !== null) {
        newPage(cut, curSection)
      } else if (block.top > pageStart && (block.height <= contentH || block.lineOffsets?.length)) {
        newPage(block.top, curSection)
      } else {
        newPage(pageStart + contentH, curSection)
      }
    }
    if (block.breakAfter) pendingBreak = true
  }
  if (pendingBreak) newPage(Math.max(total, pageStart), curSection)

  const end = Math.max(total, pageStart)
  return starts.map((s, i) => ({
    start: s.y,
    end: i + 1 < starts.length ? starts[i + 1].y : end,
    section: s.section,
  }))
}

export interface SliceResume {

  y: number
  section: number

  firstOfSection: boolean

  continued: boolean

  pageNo?: number
}

let rowSplitOverflows = 0

export function pageBottomSlackPx(g: SectionGeom, firstOfSection: boolean, pageNo: number): number {
  if (firstOfSection && g.firstMarginBottomPx !== undefined) return g.firstMarginBottomPx
  if (g.evenMarginBottomPx !== undefined && pageNo % 2 === 0) return g.evenMarginBottomPx
  return g.marginBottomPx ?? 0
}

export function pageCapacityPx(g: SectionGeom, firstOfSection: boolean, pageNo: number): number {
  if (firstOfSection && g.firstContentHeight !== undefined) return g.firstContentHeight
  if (g.evenContentHeight !== undefined && pageNo % 2 === 0) return g.evenContentHeight
  return g.contentHeight
}

export function pageNoAfterOf(
  geomOf: (s: number) => SectionGeom,
  prevNo: number,
  prevSection: number,
  section: number,
): number {
  if (prevSection === section) return prevNo + 1
  const g = geomOf(section)
  if (g.pageNumberStart !== undefined) return g.pageNumberStart
  let n = prevNo + 1
  if (prevSection !== -1) {
    if (g.startType === 'evenPage' && n % 2 === 1) n += 1
    if (g.startType === 'oddPage' && n % 2 === 0) n += 1
  }
  return n
}

export function computeSectionedSlicesF2(
  blocks: BlockBox[],
  geoms: SectionGeom[],
  totalHeight: number,
  out?: SliceOutputs,
  resume?: SliceResume,
): PageSlice[] {
  if (out?.rowFills) out.rowFills.length = 0
  if (out?.rowSplits) out.rowSplits.length = 0
  if (out?.floatVShifts) out.floatVShifts.length = 0
  if (out?.floatPullUps) out.floatPullUps.length = 0
  if (out?.floatCarries) out.floatCarries.length = 0
  if (out?.floatFlows) out.floatFlows.length = 0
  if (out?.floatSplits) out.floatSplits.length = 0
  if (out?.oversizeClips) out.oversizeClips.length = 0
  if (out?.colWrapRequests) out.colWrapRequests.length = 0
  rowSplitOverflows = 0
  const total = Math.max(totalHeight, 0)

  const sectionHasBlocks = new Set<number>()
  for (const b of blocks) sectionHasBlocks.add(b.section ?? 0)
  const firstSection = blocks[0]?.section ?? 0
  if (geoms.length === 0 || geoms.every((g) => g.contentHeight <= 0)) {
    return [{ start: resume?.y ?? 0, end: total, section: firstSection }]
  }
  const geomOf = (s: number) => geoms[Math.max(0, Math.min(s, geoms.length - 1))]
  const colsOf = (s: number) => Math.max(1, geomOf(s).cols ?? 1)
  const emptySectionClaimsPage = (s: number) => {

    const st = geomOf(s).startType
    return (
      (st === undefined || st === 'nextPage' || st === 'evenPage' || st === 'oddPage') &&
      !sectionHasBlocks.has(s - 1)
    )
  }
  const initSection = resume
    ? resume.section
    : firstSection > 0 && emptySectionClaimsPage(1)
      ? 0
      : firstSection

  type ColEntry = { y: number; repeatHeader?: { top: number; height: number } }
  type Region = { top: number; height: number; section: number; cols: number; entries: ColEntry[] }
  const pages: Array<{ section: number; regions: Region[]; continued?: true }> = []

  const midPageStart = new Map<number, number>()

  let pageStart = 0
  let curSection = initSection
  let contentH = Math.max(geomOf(curSection).contentHeight, 1)

  let curPageNo = 0
  let prevPageNo = 0
  const pageNoAfter = (prevNo: number, prevSection: number, section: number) =>
    pageNoAfterOf(geomOf, prevNo, prevSection, section)
  let regionTop = 0
  let colCount = 1
  let colH = contentH
  let colIdx = 0
  let usedInCol = 0
  let pendingBreak = false
  let pendingForce = false
  let pendingExtraBreaks = 0
  let pendingColBreak = false

  const placeSplit = (b: BlockBox, headH: number) => {
    place(headH)
    newColumn(b.top + headH, curSection)
    const lead = b.lineLeadPx ?? 0
    const ls = b.lineBoxes ?? []
    let acc = b.spaceBeforePx ?? 0
    let i = 0
    for (; i < ls.length && acc + ls[i].height <= headH + 0.01; i++) acc += ls[i].height
    let extra = false
    for (; i < ls.length; i++) {
      if (!fits(ls[i].height - lead) && !colEmpty()) {
        newColumn(b.top + acc, curSection)
        extra = true
      }
      place(ls[i].height)
      acc += ls[i].height
    }
    place(b.height - acc)
    queueBreakAfter(b)
    if (b.colBreakAfter) pendingColBreak = true

    if (extra) {
      for (const k of [...chainColStarts]) if (k > curBi) chainColStarts.delete(k)
      for (const k of [...chainSplits.keys()]) if (k > curBi) chainSplits.delete(k)
      reheadChain(curBi + 1)
    }
  }

  const reheadChain = (h: number) => {
    let j = h
    while (j < blocks.length - 1 && blocks[j].keepNext) j++
    while (h < j && (blocks[h].tableRows?.length || blocks[h].oversizeLineH !== undefined)) h++
    if (h < j) chainStart.fill(h, h, j + 1)
  }
  const queueBreakAfter = (b: BlockBox) => {
    if (!b.breakAfter) return
    pendingBreak = true
    if (b.breakForce) pendingForce = true
    pendingExtraBreaks = b.extraBreaksAfter ?? 0
  }

  let pageNoteSepPx = 0

  let pageFloatBottom = 0

  const breakY = (y: number) => Math.max(y, pageFloatBottom, pageStart)

  let pendingBandBottom = 0

  let pendingBandCarry = false
  let curFirstOfSection = true
  const bottomSlack = () => pageBottomSlackPx(geomOf(curSection), curFirstOfSection, curPageNo)
  let curBlockNotes = false

  const maxColumnTurns = Math.max(65536, blocks.length * 8)
  let columnTurns = 0
  let runaway = false

  let regionStartBi = 0

  let regionBroke = false

  let curBi = 0
  let pageFirstBi = 0

  const pushColumn = (y: number, headerH = 0, headerTop = 0) => {
    if (++columnTurns > maxColumnTurns && !runaway) {
      runaway = true
      console.warn(
        `[pagination] column-turn limit ${maxColumnTurns} exceeded at y=${y}; placing remaining content without page breaks`,
      )
    }
    const page = pages[pages.length - 1]
    page.regions[page.regions.length - 1].entries.push({
      y,
      ...(headerH > 0 ? { repeatHeader: { top: headerTop, height: headerH } } : {}),
    })
    usedInCol = headerH
  }

  const openRegion = (y: number, section: number, headerH = 0, headerTop = 0) => {
    colCount = colsOf(section)
    colH = Math.max(contentH - regionTop, 1)
    colIdx = 0
    regionStartBi = curBi
    regionBroke = false
    pages[pages.length - 1].regions.push({
      top: regionTop,
      height: colH,
      section,
      cols: colCount,
      entries: [],
    })
    pushColumn(y, headerH, headerTop)
  }
  const startPage = (y: number, section: number, headerH = 0, headerTop = 0) => {

    if (pendingBandBottom > 0) {
      const b = blocks[curBi]
      if (pendingBandCarry && b && y >= b.top - 0.5) {

        const natural = b.top - (b.carryAppliedPx ?? 0)
        if (pendingBandBottom > natural + 0.5) {
          const carryPx = Math.ceil((pendingBandBottom - natural) * 10) / 10 + 0.1
          out?.floatCarries?.push({ blockTop: natural, carryPx })
        }
      }
      y = Math.max(y, pendingBandBottom)
      pendingBandBottom = 0
      pendingBandCarry = false
    }
    pageStart = y
    regionTop = 0
    pagePlaced = false
    pageFirstBi = curBi

    const continued = (midPageStart.get(section) ?? Infinity) < y - 0.5
    if (!continued) midPageStart.delete(section)
    const firstOfSection =
      !continued &&
      (pages.length === 0
        ? (resume?.firstOfSection ?? true)
        : pages[pages.length - 1].section !== section)
    const g = geomOf(section)
    const lastPage = pages[pages.length - 1]
    prevPageNo = curPageNo
    curPageNo =
      !lastPage && resume?.pageNo !== undefined
        ? resume.pageNo
        : pageNoAfter(curPageNo, lastPage?.section ?? -1, section)
    contentH = Math.max(pageCapacityPx(g, firstOfSection, curPageNo), 1)
    curFirstOfSection = firstOfSection
    pages.push({ section, regions: [], ...(continued ? { continued: true } : {}) })
    openRegion(y, section, headerH, headerTop)
    pageNoteSepPx = curBlockNotes ? FOOTNOTE_SEPARATOR_H : 0
    pageFloatBottom = 0
  }

  const newColumn = (y: number, section: number, headerH = 0, headerTop = 0) => {
    if (colIdx + 1 < colCount) {
      colIdx += 1
      pushColumn(y, headerH, headerTop)
    } else {
      startPage(y, section, headerH, headerTop)
    }
  }

  const tryBalanceRegion = (endBi: number, endY: number): number | null => {
    const page = pages[pages.length - 1]
    const region = page.regions[page.regions.length - 1]
    if (region.cols <= 1 || regionBroke || runaway) return null
    const startY = region.entries[0]?.y
    if (startY === undefined || region.entries[0].repeatHeader) return null
    const colWs = geomOf(region.section).colWidths
    if (colWs && colWs.length === region.cols) return balanceUnequal(region, endBi, endY, colWs)

    type Unit = { y: number; h: number; cut: boolean }
    const units: Unit[] = []

    let contentEnd = startY
    for (let i = regionStartBi; i < endBi; i++) {
      const b = blocks[i]
      if (b.tableRows) return null
      if (b.floated) continue
      if (b.top + b.height < startY + 0.01 || b.top > endY - 0.01) continue
      const bottom = Math.min(b.top + b.height, endY)

      if (!b.emptyPara) contentEnd = Math.max(contentEnd, bottom)
      const minKeep = b.widowControl !== false ? 2 : 1
      const lbs = b.lineBoxes && b.lineBoxes.length > 0 ? b.lineBoxes : null
      const n = lbs ? lbs.length : 1
      for (let k = 0; k < n; k++) {

        const rawY = lbs ? b.top + lbs[k].offsetInBlock : b.top
        if (rawY > endY - 0.01) break
        const next = lbs && k + 1 < n ? Math.min(b.top + lbs[k + 1].offsetInBlock, bottom) : bottom
        if (next < startY + 0.01) continue
        const y = Math.max(rawY, startY)
        units.push({
          y,
          h: b.emptyPara ? 0 : Math.max(next - y, 0),
          cut: rawY >= startY - 0.01 && (k === 0 || (k >= minKeep && n - k >= minKeep)),
        })
      }
    }
    const countedH = units.reduce((s, u) => s + u.h, 0)
    if (countedH <= 0.01 || contentEnd - startY <= 0.01) return null
    const target = countedH / region.cols
    const cuts: number[] = []
    let acc = 0
    let prevCut = startY
    for (const u of units) {
      if (cuts.length >= region.cols - 1) break
      if (acc >= target - 0.01 && u.cut && u.y > prevCut + 0.01) {
        cuts.push(u.y)
        prevCut = u.y
        acc = 0
      }
      acc += u.h
    }
    while (cuts.length < region.cols - 1) cuts.push(endY)
    region.entries = [region.entries[0], ...cuts.map((y) => ({ y }))]

    const cutEdges = [startY, ...cuts, endY].map((y) => Math.min(y, contentEnd))
    let maxExtent = 0
    for (let k = 1; k < cutEdges.length; k++)
      maxExtent = Math.max(maxExtent, cutEdges[k] - cutEdges[k - 1])
    region.height = maxExtent
    return maxExtent
  }

  const balanceUnequal = (
    region: Region,
    endBi: number,
    endY: number,
    colWs: number[],
  ): number | null => {
    const startY = region.entries[0].y
    type Piece = { y: number; h: number; w?: number; cut: boolean; b: BlockBox }
    const pieces: Piece[] = []
    let contentEnd = startY
    for (let i = regionStartBi; i < endBi; i++) {
      const b = blocks[i]
      if (b.tableRows) return null
      if (b.floated) continue
      if (b.top + b.height < startY + 0.01 || b.top > endY - 0.01) continue
      const y = Math.max(b.top, startY)
      const bottom = Math.min(b.top + b.height, endY)
      if (!b.emptyPara) contentEnd = Math.max(contentEnd, bottom)
      pieces.push({
        y,
        h: b.emptyPara ? 0 : Math.max(bottom - y, 0),
        ...(b.fixedWidthPx === undefined && b.widthPx ? { w: b.widthPx } : {}),
        cut: b.top >= startY - 0.01,
        b,
      })
    }
    if (contentEnd - startY <= 0.01) return null
    const sumW = colWs.reduce((a, w) => a + w, 0)
    const avgW = sumW / colWs.length
    const totalInk = pieces.reduce((a, p) => a + p.h * (p.w ?? avgW), 0)
    if (totalInk <= 0.01) return null
    const targetH = totalInk / sumW
    const extentIn = (p: Piece, c: number) => (p.w ? (p.h * p.w) / colWs[c] : p.h)
    const trailOf = (b: BlockBox) => (b.spaceAfterPx ?? 0) + (b.footnoteExtraPx ?? 0)

    const tableOf = (p: Piece, c: number) => {
      if (!p.w || !p.b.el || p.b.keepLines || p.h <= 0.01) return undefined
      if (Math.abs(colWs[c] - colWs[c + 1]) < 0.5) return undefined
      return (
        p.b.colWraps?.find(
          (t) =>
            Math.abs(t.headWidthPx - colWs[c]) < 0.5 &&
            Math.abs(t.tailWidthPx - colWs[c + 1]) < 0.5,
        ) ?? null
      )
    }
    type Cand = { y: number; left: number; right: number; next: number; carry: number }
    const cuts: number[] = []
    let acc = 0
    let prevCut = startY
    let from = 0
    for (let c = 0; c < colWs.length - 1; c++) {
      const last = c === colWs.length - 2

      const nextExt = (p: Piece) => {
        const t = tableOf(p, c)
        return t ? t.tailH[0] + trailOf(p.b) : extentIn(p, c + 1)
      }
      const rest: number[] = new Array(pieces.length + 1).fill(0)
      for (let j = pieces.length - 1; j >= from; j--) rest[j] = rest[j + 1] + nextExt(pieces[j])

      const want = new Set<number>()
      let q = acc
      for (let j = from; j < pieces.length; j++) {
        const ext = extentIn(pieces[j], c)
        if (q < targetH + 0.01 && q + ext > targetH - 0.01) {
          for (const m of [j - 1, j, j + 1]) if (m >= from && m < pieces.length) want.add(m)
        }
        q += ext
      }
      let best: Cand | null = null
      const better = (x: Cand, y: Cand) =>
        last
          ? Math.max(x.left, x.right) < Math.max(y.left, y.right) - 0.01 ||
            (Math.abs(Math.max(x.left, x.right) - Math.max(y.left, y.right)) <= 0.01 &&
              x.left > y.left + 0.01)
          : Math.abs(x.left - targetH) < Math.abs(y.left - targetH) - 0.01 ||
            (Math.abs(Math.abs(x.left - targetH) - Math.abs(y.left - targetH)) <= 0.01 &&
              x.left > y.left + 0.01)
      const consider = (x: Cand) => {
        if (x.left <= 0.01) return
        if (!best || better(x, best)) best = x
      }
      let a = acc
      for (let j = from; j < pieces.length; j++) {
        const p = pieces[j]
        const ext = extentIn(p, c)
        if (p.cut && p.y > prevCut + 0.01)
          consider({ y: p.y, left: a, right: rest[j], next: j, carry: 0 })
        const table = tableOf(p, c)
        if (table === null) {
          if (want.has(j))
            out?.colWrapRequests?.push({
              blockTop: p.b.top,
              headWidthPx: colWs[c],
              tailWidthPx: colWs[c + 1],
            })
        } else if (table) {
          const minKeep = p.b.widowControl !== false ? 2 : 1
          for (let k = minKeep; k <= table.n - minKeep; k++) {
            const y = p.b.top + table.headH[k]
            if (y <= p.y + 0.01 || y >= endY - 0.01) continue
            const tail = Math.min(table.tailH[k] + trailOf(p.b), p.h)
            consider({
              y,
              left: a + (y - p.y),
              right: tail + rest[j + 1],
              next: j + 1,
              carry: tail,
            })
          }
        }
        a += ext
      }
      consider({ y: endY, left: a, right: 0, next: pieces.length, carry: 0 })
      const pick: Cand = best ?? { y: endY, left: a, right: 0, next: pieces.length, carry: 0 }
      cuts.push(pick.y)
      prevCut = pick.y
      acc = pick.carry
      from = pick.next
    }
    region.entries = [region.entries[0], ...cuts.map((y) => ({ y }))]
    const cutEdges = [startY, ...cuts, endY].map((y) => Math.min(y, contentEnd))
    let maxExtent = 0
    for (let k = 1; k < cutEdges.length; k++)
      maxExtent = Math.max(maxExtent, cutEdges[k] - cutEdges[k - 1])
    region.height = maxExtent
    return maxExtent
  }

  const capColH = () => colH - pageNoteSepPx

  const freshColH = () => {
    const g = geomOf(curSection)
    const continued = (midPageStart.get(curSection) ?? Infinity) < blocks[curBi].top - 0.5
    const last = pages[pages.length - 1]

    const fresh =
      last?.section === curSection
        ? colIdx + 1 < colCount
          ? colH
          : Math.max(pageCapacityPx(g, false, pageNoAfter(curPageNo, curSection, curSection)), 1)
        : Math.max(
            pageCapacityPx(g, !continued, pageNoAfter(curPageNo, last?.section ?? -1, curSection)),
            1,
          )
    return fresh - (curBlockNotes ? FOOTNOTE_SEPARATOR_H : 0)
  }

  const fits = (h: number): boolean => runaway || usedInCol + h <= capColH() + 0.01

  const colEmpty = () => usedInCol <= 0.01

  let pagePlaced = false
  const pageBlank = () => colIdx === 0 && regionTop <= 0.01 && usedInCol <= 0.01 && !pagePlaced

  const pageInkless = () =>
    colIdx === 0 &&
    regionTop <= 0.01 &&
    pageFirstBi < curBi &&
    blocks.slice(pageFirstBi, curBi).every((b) => b.emptyPara)

  const pageOccupied = () => blocks[curBi].top > pageStart || pagePlaced

  let anyContent = false
  const place = (h: number) => {
    usedInCol += h
    anyContent = true
    pagePlaced = true
  }

  if (resume?.continued) midPageStart.set(resume.section, -Infinity)
  startPage(resume?.y ?? 0, initSection)

  const chainStart = new Int32Array(blocks.length).fill(-1)

  const chainColStarts = new Set<number>()

  const chainSplits = new Map<number, number>()
  for (let i = 0; i < blocks.length; i++) {
    if (blocks[i].keepNext) {
      let j = i
      while (j < blocks.length - 1 && blocks[j].keepNext) j++
      for (let k = i; k <= j; k++) chainStart[k] = i
      i = j
    }
  }

  for (let bi = 0; bi < blocks.length; bi++) {
    const block = blocks[bi]
    curBi = bi
    curBlockNotes = (block.footnoteExtraPx ?? 0) > 0
    if (curBlockNotes) pageNoteSepPx = FOOTNOTE_SEPARATOR_H

    const bSection = block.section ?? curSection
    if (bSection !== curSection) {

      let claimed = false
      for (let s = curSection + 1; s < bSection; s++) {
        const gs = geomOf(s)
        if (gs.forceBreak && (pageOccupied() || emptySectionClaimsPage(s))) {
          startPage(breakY(block.top), s)
          claimed = true
        }
      }
      const g = geomOf(bSection)
      const newCols = colsOf(bSection)
      curSection = bSection

      if (g.forceBreak && (pageOccupied() || emptySectionClaimsPage(bSection))) {
        startPage(breakY(block.top), bSection)
      } else if (pageBlank() && !claimed && pageFloatBottom <= 0) {
        const page = pages[pages.length - 1]
        page.section = bSection
        delete page.continued
        page.regions.pop()
        curPageNo = pageNoAfter(prevPageNo, pages[pages.length - 2]?.section ?? -1, bSection)
        contentH = Math.max(pageCapacityPx(g, true, curPageNo), 1)
        openRegion(block.top, bSection)
      } else if (newCols !== colCount || (colCount > 1 && !g.colBreakStart && !g.forceBreak)) {

        const balancedH = tryBalanceRegion(bi, block.top)
        const region = pages[pages.length - 1].regions.at(-1)
        const entries = region?.entries ?? []

        const edges = [...entries.map((e) => e.y), block.top]
        const extents = edges.slice(1).map((end, k) => {
          const start = edges[k]
          let bottom = start
          for (let i = regionStartBi; i < bi; i++) {
            const b = blocks[i]
            if (b.floated || (balancedH !== null && b.emptyPara)) continue
            if (b.top >= end - 0.01 || b.top + b.height <= start + 0.01) continue
            bottom = Math.max(bottom, Math.min(b.top + b.height - (b.spaceAfterPx ?? 0), end))
          }
          return bottom - start
        })
        const segMax = entries.length ? Math.max(...extents) : usedInCol
        let prev: BlockBox | undefined
        for (let i = bi - 1; i >= regionStartBi && !prev; i--)
          if (!blocks[i].floated) prev = blocks[i]
        const closeGap =
          prev && prev.top + prev.height >= block.top - 0.01
            ? Math.max(0, Math.min(prev.spaceAfterPx ?? 0, block.top - prev.top))
            : 0
        if (balancedH !== null && region) region.height = segMax
        const regionBottom =
          regionTop + (balancedH !== null ? segMax : Math.min(Math.max(segMax, 0), colH)) + closeGap
        if (regionBottom >= contentH - 1) {
          startPage(block.top, bSection)
        } else {
          if (!g.forceBreak) midPageStart.set(bSection, block.top)
          regionTop = regionBottom
          openRegion(block.top, bSection)
        }
      } else {

        if (!g.forceBreak) midPageStart.set(bSection, block.top)
        if (g.colBreakStart && !colEmpty()) {
          regionBroke = true
          newColumn(block.top, bSection)
        }
      }
    }

    const doubleBreak = pendingBreak && block.breakBeforeBr && !pageBlank()
    if (doubleBreak) startPage(breakY(block.top), curSection)

    if (
      (pendingBreak || block.breakBefore) &&
      (doubleBreak ||
        pendingForce ||
        !pageBlank() ||
        (block.breakBeforeBr && !anyContent && pages.length === 1 && !resume))
    ) {
      startPage(breakY(block.top), curSection)
    }

    const extraBreaks = pendingExtraBreaks + (block.extraBreaksBefore ?? 0)
    for (let k = 0; k < extraBreaks; k++) startPage(breakY(block.top), curSection)
    pendingBreak = false
    pendingForce = false
    pendingExtraBreaks = 0

    if ((pendingColBreak || block.colBreakBefore) && !colEmpty()) {
      regionBroke = true
      newColumn(block.top, curSection)
    }
    pendingColBreak = false

    const advance =
      block.fixedWidthPx === undefined
        ? newColumn
        : (y: number, section: number, headerH = 0, headerTop = 0) => {
            const ws = geomOf(section).colWidths
            if (
              colIdx + 1 < colCount &&
              ws &&
              (ws[colIdx + 1] ?? Infinity) < block.fixedWidthPx! - 0.5
            ) {
              startPage(y, section, headerH, headerTop)
            } else {
              newColumn(y, section, headerH, headerTop)
            }
          }

    const advancePastPad = (): void => {
      const pad = block.padBeforePx ?? 0
      advance(block.top + pad, curSection)
      usedInCol -= pad
    }

    let flowing = false
    if (block.floatTable && out?.floatFlows) {
      const rows = block.tableRows
      flowing =
        block.height > contentH + 0.01 &&
        !!rows?.length &&
        rows.some((r) => !r.vMergeContinue && r.height > contentH + 0.01)
      if (flowing) out.floatFlows.push({ blockTop: block.top })
    }

    const pageRelShift = (): number => {
      const topPx = geomOf(curSection).topPx ?? 0
      const pageRel = block.pageRelVAnchor === 'page'
      const spanH = pageRel ? (geomOf(curSection).pageHeightPx ?? topPx + contentH) : contentH
      const spec = block.pageRelVSpec
      const alignY = spec ? alignedOffset(spec, spanH, block.height) : block.pageRelVyPx!
      const target = pageRel ? alignY - topPx : alignY

      const flowY = colCount === 1 ? block.top - pageStart : regionTop + usedInCol
      const dy = target - flowY
      if (dy >= 0) return dy
      return pageBlank() || pageInkless() ? Math.max(dy, pageRel ? -topPx - flowY : -flowY) : 0
    }

    if (block.floated) {

      const splitRows =
        block.floatTable && !flowing && block.tableRows?.length
          ? block.tableRows.map(
              ({ height, cantSplit, isHeader, vMergeContinue, minHPx, notesPx }) => ({
                height,
                cantSplit,
                isHeader,
                vMergeContinue,
                minHPx,
                notesPx,
              }),
            )
          : undefined

      const leadH =
        splitRows && !block.floatPushWhole ? floatLeadHeight(splitRows, contentH) : block.height

      const leadNeed =
        block.lifted && colCount === 1
          ? Math.max(0, block.top - pageStart + leadH - usedInCol)
          : leadH
      const pageRelShifts = block.pageRelVyPx !== undefined && !flowing

      const lift = pageRelShifts ? Math.min(pageRelShift(), 0) : 0

      const sidePicture = !!block.floatPicture && !pageRelShifts
      const anchorDy = block.anchorDyPx ?? 0
      const legacyPicture = sidePicture && !block.modernFloatTurn
      const blocksColumn =
        (block.widthPx ?? block.fixedWidthPx ?? 0) >=
        (geomOf(curSection).contentWidth ?? Infinity) - WRAP_SLIVER_PX
      const next = blocks[bi + 1]
      const anchorLineH = next?.emptyPara && !next.floated ? next.height : 0
      const legacyTurn = blocksColumn && !fits(anchorDy + block.height + anchorLineH)
      if ((legacyPicture ? legacyTurn : !fits(leadNeed + lift)) && !colEmpty()) {
        advance(
          block.lifted && colCount === 1 ? pageStart + regionTop + usedInCol : block.top,
          curSection,
        )
      }
      let floatDy = 0
      if (pageRelShifts) {
        floatDy = pageRelShift()
        out?.floatVShifts?.push({ blockTop: block.top, dyPx: floatDy })
      } else if (sidePicture) {

        const slack = block.modernFloatTurn ? 0 : bottomSlack()
        const over = usedInCol + anchorDy + block.height - capColH()
        const pullUp = Math.max(0, Math.min(over - slack, usedInCol + anchorDy))
        if (pullUp > 0.5) {
          floatDy = -pullUp
          out?.floatPullUps?.push({ blockTop: block.top, dyPx: floatDy })
        }
        if (over - pullUp > 0.01) {
          pendingBandBottom = Math.max(
            pendingBandBottom,
            block.top + anchorDy + floatDy + block.height,
          )
          pendingBandCarry = true
        }
      }
      pageFloatBottom = Math.max(pageFloatBottom, block.top + anchorDy + floatDy + block.height)
      if (splitRows && !fits(floatDy + block.height)) {

        const used0 = usedInCol
        place(floatDy)
        const cutYs: number[] = []
        _placeTable(
          { ...block, top: block.top + floatDy },
          splitRows,
          freshColH(),
          fits,
          place,
          () => Math.max(capColH() - usedInCol, 0),
          colEmpty,
          (y, section, headerH = 0) => {
            advance(y, section, headerH, block.top)
            cutYs.push(y)
          },
          curSection,
        )
        if (cutYs.length > 0) place(-usedInCol)
        else place(used0 - usedInCol)

        pageFloatBottom = Math.max(pageFloatBottom, block.top + floatDy + block.height)

        const cuts = cutYs.filter((y) => y > block.top + floatDy + 0.5)
        if (cuts.length > 0) {
          out?.floatSplits?.push({
            blockTop: block.top,
            dyPx: floatDy,
            cutYs: cuts,
            carryPx: cuts[cuts.length - 1] - block.top,
          })
        }
      } else {
        place(0)
      }
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    if (block.pageRelVyPx !== undefined && !block.floated) {
      const dy = pageRelShift()
      out?.floatVShifts?.push({ blockTop: block.top, dyPx: dy })
      usedInCol += dy - (block.pageRelVApplied ?? 0)
    }

    if (block.bandKeep && !fits(block.height)) {
      if (!fits(BAND_KEEP_MIN_H) && !colEmpty()) advance(block.top, curSection)
      const bandBottom = Math.max(block.top + block.height, block.floatBottom ?? 0)
      pageFloatBottom = Math.max(pageFloatBottom, bandBottom)
      if (!fits(block.height)) pendingBandBottom = Math.max(pendingBandBottom, bandBottom)
      place(Math.min(block.height, Math.max(capColH() - usedInCol, 0)))
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    if (block.breakOnlyLineH !== undefined) {
      if (!fits(block.breakOnlyLineH) && !pageBlank()) startPage(block.top, curSection)
      place(block.height)
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    if (block.anchorOnly && colIdx === colCount - 1 && !colEmpty()) {
      const sec = block.section ?? curSection
      const nextSec = blocks[bi + 1]?.section
      const closesSection = nextSec !== undefined && nextSec > sec && geomOf(sec + 1).forceBreak
      const textH = block.height - (block.spaceAfterPx ?? 0) - (block.lineLeadPx ?? 0)
      if (closesSection && !fits(textH)) {
        place(Math.min(block.height, Math.max(capColH() - usedInCol, 0)))
        queueBreakAfter(block)
        continue
      }
    }

    if (block.liftPx) {
      if (!colEmpty()) place(-block.liftPx)
      else if (
        colIdx === 0 &&
        regionTop <= 0.01 &&
        block.top < pageStart &&
        block.top + block.liftPx >= pageStart
      ) {

        const hang = pageStart - block.top
        place(-Math.min(hang, geomOf(curSection).topPx ?? hang))
      }
    }

    if (block.floatPushWhole && !colEmpty() && !fits(block.height)) startPage(block.top, curSection)

    if (block.floatKeepWhole && block.floatBottom !== undefined && block.floatMaxH !== undefined) {
      const boxTop = block.floatBottom - block.top - block.floatMaxH
      const over = () => usedInCol + (block.floatBottom! - block.top) - capColH()
      if (block.modernFloatTurn && over() > 0.01 && !colEmpty() && !fits(block.floatMaxH)) {
        startPage(breakY(block.top), curSection)
      }
      const slack = block.modernFloatTurn ? 0 : bottomSlack()
      const pullUp = Math.max(0, Math.min(over() - slack, usedInCol + boxTop))
      if (pullUp > 0.5) out?.floatPullUps?.push({ blockTop: block.top, dyPx: -pullUp })
      const bottom = block.floatBottom - pullUp
      pageFloatBottom = Math.max(pageFloatBottom, bottom)
      if (over() - pullUp > 0.01) {
        pendingBandBottom = Math.max(pendingBandBottom, bottom)
        pendingBandCarry = true
      }
    }

    if (chainColStarts.has(bi) && !colEmpty()) advancePastPad()
    const plannedHead = chainSplits.get(bi)
    if (plannedHead !== undefined) {
      placeSplit(block, plannedHead)
      continue
    }

    if (block.tableRows && block.tableRows.length > 0) {
      const chargedNotes = _placeTable(
        block,
        block.tableRows,
        freshColH(),
        fits,
        place,
        () => Math.max(capColH() - usedInCol, 0),
        colEmpty,
        advance,
        curSection,
        out?.rowFills
          ? (row, targetPx, extraPx) =>
              out.rowFills!.push({
                blockTop: block.top,
                row,
                targetPx,
                ...(extraPx ? { extraPx } : {}),
              })
          : undefined,
        out?.rowSplits
          ? (row, rules) => out.rowSplits!.push({ blockTop: block.top, row, rules })
          : undefined,
      )
      if (block.spaceAfterPx) place(block.spaceAfterPx)

      const restNotes = (block.footnoteExtraPx ?? 0) - chargedNotes
      if (restNotes > 0) place(restNotes)
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    if (block.oversizeLineH !== undefined) {

      const keptWithPrev = bi > 0 && blocks[bi - 1].keepNext === true
      if (!keptWithPrev && !colEmpty() && !fits(block.height - (block.spaceAfterPx ?? 0))) {
        advance(block.top, curSection)
      }
      out?.oversizeClips?.push({
        blockTop: block.top,
        clipPx: Math.max(capColH() - usedInCol, 1),
      })
      place(block.height)
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    const lineBoxes = block.lineBoxes
    const hasLines = lineBoxes && lineBoxes.length > 0
    const widowOn = block.widowControl !== false
    const spaceBeforePx = block.spaceBeforePx ?? 0
    const spaceAfterPx = block.spaceAfterPx ?? 0

    const innerBroken = (b: BlockBox) => (b.innerBreaks?.length ?? 0) > 0
    if (block.keepNext && !innerBroken(block) && chainStart[bi] === bi && bi < blocks.length - 1) {

      const chainEnd = (() => {
        let j = bi
        while (j < blocks.length - 1 && blocks[j].keepNext) j++

        return j
      })()

      const lastKeepNextIdx = chainEnd - 1

      const forcedSectStart = (k: number) => {
        const sec = blocks[k]?.section ?? 0
        return k > 0 && sec !== (blocks[k - 1].section ?? sec) && !!geomOf(sec).forceBreak
      }

      let effectiveChainEnd = lastKeepNextIdx
      for (let k = bi; k <= lastKeepNextIdx; k++) {
        if (k > bi && (blocks[k].breakBefore || innerBroken(blocks[k]) || forcedSectStart(k))) {
          effectiveChainEnd = k - 1
          break
        }
        if (blocks[k].breakAfter) {
          effectiveChainEnd = k
          break
        }
      }

      if (effectiveChainEnd < lastKeepNextIdx)
        chainStart.fill(effectiveChainEnd + 1, effectiveChainEnd + 1, chainEnd + 1)

      const anchorIdx = effectiveChainEnd + 1
      const anchorBlock = blocks[anchorIdx]
      const anchorHasBreak =
        (anchorBlock?.breakBefore ?? false) ||
        forcedSectStart(anchorIdx) ||
        !!blocks[effectiveChainEnd].breakAfter

      let chainH = 0
      for (let k = bi; k <= effectiveChainEnd; k++) chainH += blocks[k].height

      let anchorNeedH = 0
      if (!anchorHasBreak && anchorBlock) {
        const aLines = anchorBlock.lineBoxes
        if (anchorBlock.keepLines)
          anchorNeedH = anchorBlock.height - (anchorBlock.spaceAfterPx ?? 0)
        else if (anchorBlock.tableRows?.length) {
          const head = anchorBlock.tableRows[0]
          anchorNeedH = tableOpenDemand(
            anchorBlock,
            anchorBlock.tableRows,
            freshColH(),
            !!out?.rowSplits,
          )

          if (head.notesPx && !pageNoteSepPx) anchorNeedH += FOOTNOTE_SEPARATOR_H
        } else if (anchorBlock.oversizeLineH !== undefined) {

          anchorNeedH = Math.max(freshColH() - chainH - 0.5, 0)
        } else if (aLines?.length) {
          const need = keepDemandLines(anchorBlock.widowControl !== false, aLines.length)
          anchorNeedH = anchorBlock.spaceBeforePx ?? 0
          for (let li = 0; li < need; li++) anchorNeedH += aLines[li].height
        } else {
          anchorNeedH = anchorBlock.height
        }
      }

      const openColumnAt = (k: number) => {
        chainColStarts.add(k)
        reheadChain(k)
      }
      const firstLinesOf = (b: BlockBox): number => {
        if (b.tableRows?.length)
          return tableOpenDemand(b, b.tableRows, freshColH(), !!out?.rowSplits)
        const ls = b.lineBoxes
        if (b.keepLines || !ls?.length) return b.height - (b.spaceAfterPx ?? 0)
        const need = keepDemandLines(b.widowControl !== false, ls.length)
        let h = b.spaceBeforePx ?? 0
        for (let li = 0; li < need; li++) h += ls[li].height
        return h
      }

      const requestLines = (b: BlockBox) => {
        if (!b.lineBoxes && b.el && !b.tableRows && !b.keepLines && b.oversizeLineH === undefined)
          out?.lineRequests?.add(b)
      }
      const splitHead = (b: BlockBox, room: number): number | undefined => {
        const ls = b.lineBoxes
        const minL = b.widowControl !== false ? 2 : 1
        if (b.keepLines || b.footnoteExtraPx || b.oversizeLineH !== undefined) return undefined
        requestLines(b)
        if (!ls || ls.length < 2 * minL) return undefined
        let h = b.spaceBeforePx ?? 0
        let n = 0
        for (; n < ls.length - minL && h + ls[n].height - (b.lineLeadPx ?? 0) <= room + 0.01; n++)
          h += ls[n].height
        if (n < minL || b.height - h > freshColH()) return undefined
        return h
      }

      const splitTail = (b: BlockBox): number | undefined => {
        const ls = b.lineBoxes
        const minL = b.widowControl !== false ? 2 : 1
        if (b.keepLines || b.footnoteExtraPx || b.oversizeLineH !== undefined) return undefined
        requestLines(b)
        if (!ls || ls.length < 2 * minL) return undefined
        let h = b.spaceBeforePx ?? 0
        for (let n = 0; n < ls.length - minL; n++) h += ls[n].height
        return b.height - h > freshColH() ? undefined : h
      }
      let avail = capColH() - usedInCol
      let used = 0
      let colTop = colEmpty()
      let segStart = bi
      chain: for (let k = bi; k <= effectiveChainEnd; k++) {
        const b = blocks[k]
        const next = k < effectiveChainEnd ? blocks[k + 1] : undefined
        const demand = next ? firstLinesOf(next) : anchorNeedH
        const lead = demand > 0 ? ((next ?? anchorBlock)?.lineLeadPx ?? 0) : (b.lineLeadPx ?? 0)
        for (;;) {
          if (used + b.height + demand - lead <= avail + 0.01) {
            used += b.height
            continue chain
          }

          if (next) requestLines(next)
          const head = splitHead(b, avail - used)
          if (head !== undefined) {
            chainSplits.set(k, head)
            avail = freshColH()
            used = b.height - head
            colTop = true
            segStart = k + 1
            continue chain
          }
          if (colTop) break

          let tailed = false
          for (let j = k - 1; j >= segStart; j--) {
            const head = splitTail(blocks[j])
            if (head === undefined) continue
            chainSplits.set(j, head)
            avail = freshColH()
            used = blocks[j].height - head
            for (let i = j + 1; i < k; i++) used += blocks[i].height
            colTop = true
            segStart = j + 1
            tailed = true
            break
          }
          if (tailed) continue

          if (segStart > bi) {
            openColumnAt(segStart)
            break chain
          }

          const moved = !colEmpty()
          if (moved) advancePastPad()
          avail = freshColH()
          used = moved ? -(block.padBeforePx ?? 0) : 0
          for (let j = bi; j < k; j++) used += blocks[j].height
          colTop = true
        }

        if (used + b.height - (b.spaceAfterPx ?? 0) - (b.lineLeadPx ?? 0) <= avail + 0.01) {
          used += b.height
          segStart = k + 1
          colTop = false
          continue
        }
        if (used > 0.01) {
          openColumnAt(k)
          break
        }
        avail = freshColH()
        used = b.height
        colTop = true
        segStart = k
      }
      const headSplit = chainSplits.get(bi)
      if (headSplit !== undefined) {
        placeSplit(block, headSplit)
        continue
      }
      if (!block.keepLines) {

        _placeParaBlock(
          block,
          hasLines ? lineBoxes! : null,
          widowOn,
          spaceBeforePx,
          spaceAfterPx,
          freshColH(),
          fits,
          place,
          colEmpty,
          advance,
          curSection,
          colCount > 1,
          (y, section) => startPage(breakY(y), section),
          colCount > 1 && geomOf(curSection).colWidths === undefined
            ? () => Math.min(capColH(), freshColH())
            : undefined,
        )
        queueBreakAfter(block)
        if (block.colBreakAfter) pendingColBreak = true
        continue
      }
      // keepLines head falls through to the keepLines branch (must not split)
    }

    if (block.keepLines && !innerBroken(block)) {
      const textH = block.height - spaceAfterPx - (block.lineLeadPx ?? 0)
      if (!fits(textH) && textH <= freshColH() && !colEmpty()) {
        advancePastPad()
      }
      if (!fits(textH)) {

        if (hasLines) {
          _hardCutLines(
            block,
            lineBoxes!,
            spaceBeforePx,
            spaceAfterPx,
            fits,
            place,
            colEmpty,
            advance,
            curSection,
          )
        } else {

          let offset = 0
          while (block.height - offset > capColH() - usedInCol + 0.01 && !runaway) {
            offset += Math.max(capColH() - usedInCol, 1)
            advance(block.top + Math.min(offset, block.height), curSection)
          }
          place(block.height - offset)
        }
      } else {
        place(textH + spaceAfterPx + (block.lineLeadPx ?? 0))
      }
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    _placeParaBlock(
      block,
      hasLines ? lineBoxes! : null,
      widowOn,
      spaceBeforePx,
      spaceAfterPx,
      freshColH(),
      fits,
      place,
      colEmpty,
      advance,
      curSection,
      colCount > 1,
      (y, section) => startPage(breakY(y), section),
      colCount > 1 && geomOf(curSection).colWidths === undefined
        ? () => Math.min(capColH(), freshColH())
        : undefined,
    )
    queueBreakAfter(block)
    if (block.colBreakAfter) pendingColBreak = true
  }

  if (pendingBreak) {
    for (let k = 0; k <= pendingExtraBreaks; k++) startPage(Math.max(total, pageStart), curSection)
  } else if (pendingColBreak && !colEmpty()) {
    newColumn(Math.max(total, pageStart), curSection)
  }

  const flat: ColEntry[] = []
  for (const p of pages) for (const r of p.regions) for (const e of r.entries) flat.push(e)
  const flowEnd = Math.max(total, pageStart)
  const endOf = new Map<ColEntry, number>()
  flat.forEach((e, i) => endOf.set(e, i + 1 < flat.length ? flat[i + 1].y : flowEnd))
  if (out) {
    out.runaway = runaway
    out.rowSplitOverflows = rowSplitOverflows
  }

  return pages.map((p) => {
    const entries = p.regions.flatMap((r) => r.entries)
    const first = entries[0]
    const multiCol = p.regions.length > 1 || p.regions.some((r) => r.cols > 1)
    const last = p.regions[p.regions.length - 1]
    const lastExtent = Math.min(
      last.height,
      Math.max(...last.entries.map((e) => endOf.get(e)! - e.y + (e.repeatHeader?.height ?? 0)), 0),
    )
    return {
      start: first.y,
      end: endOf.get(entries[entries.length - 1])!,
      section: p.section,
      ...(p.continued ? { continuedSection: true } : {}),
      ...(first.repeatHeader ? { repeatHeader: first.repeatHeader } : {}),
      ...(multiCol
        ? {
            regions: p.regions.map((r) => ({
              top: r.top,
              height: r.height,
              section: r.section,
              columns: r.entries.map((e) => ({
                start: e.y,
                end: endOf.get(e)!,
                ...(e.repeatHeader ? { repeatHeader: e.repeatHeader } : {}),
              })),
            })),
            physHeight: last.top + lastExtent,
          }
        : {}),
    }
  })
}

const childAfter = (c: RowCellBox, ch: number) => c.childAfter?.[ch] ?? 0

const childBefore = (c: RowCellBox, i: number) =>
  i === 0 || c.childOf[i - 1] !== c.childOf[i] ? (c.childBefore?.[c.childOf[i]] ?? 0) : 0

function rowBottomPad(row: TableRowBox): number {
  const naturalH = row.height - (row.splitExtra ?? 0)
  const lastBottom = (c: RowCellBox) => (c.lines.length ? c.lines[c.lines.length - 1][1] : 0)
  return Math.max(0, naturalH - Math.max(0, ...(row.cells ?? []).map(lastBottom)))
}

export function planRowSplit(
  row: TableRowBox,
  firstAvail: number,
  contentH: number,
  turn: (placed: number, y: number) => number,
  widow = true,
  forcedCuts: readonly number[] = row.forcedCuts ?? [],
): { lastFragment: number; target: number; rules: RowSplitRule[] } | 'nofit' | null {
  const cells = row.cells ?? []
  const next = cells.map(() => 0)
  const dy = cells.map(() => 0)
  const rules: RowSplitRule[] = []
  const lastBottom = (c: RowCellBox) => (c.lines.length ? c.lines[c.lines.length - 1][1] : 0)

  const childTop = (c: RowCellBox, ch: number) =>
    c.childBox?.[ch]?.[0] ??
    Math.min(...c.lines.filter((_, i) => c.childOf[i] === ch).map((l) => l[0]))
  const childBottom = (c: RowCellBox, ch: number) =>
    c.childBox?.[ch]?.[1] ??
    Math.max(...c.lines.filter((_, i) => c.childOf[i] === ch).map((l) => l[1]))

  const lineTop = (c: RowCellBox, i: number) =>
    i > 0 && c.childOf[i - 1] === c.childOf[i]
      ? (c.lines[i - 1][1] + c.lines[i][0]) / 2
      : Math.min(c.lines[i][0], childTop(c, c.childOf[i]))
  const naturalH = row.height - (row.splitExtra ?? 0)
  const padB = rowBottomPad(row)

  const boxBottom = (pick: (c: RowCellBox) => number) =>
    Math.max(0, ...cells.filter((c) => c.lines.length && c.childBox).map(pick))
  const trailingEmpty = Math.max(
    0,
    boxBottom((c) => c.childBox![c.childBox!.length - 1][1]) -
      boxBottom((c) => c.childBox![c.childOf[c.lines.length - 1]]?.[1] ?? 0),
  )
  const padFrag = Math.max(0, padB - trailingEmpty)
  let y = 0
  let avail = firstAvail
  let stalled = false
  for (let frag = 0; frag < 256; frag++) {
    let progressed = false
    let held = false

    const forceHit = cells.map(() => false)
    const cutIdx = cells.map((c, k) => {
      const j = next[k]
      let fit = j

      for (let i = j; i < c.lines.length; i++) {
        const last = i === c.lines.length - 1
        const after = !last && c.childOf[i + 1] !== c.childOf[i] ? childAfter(c, c.childOf[i]) : 0
        const pad = last ? padB : padFrag + after
        if (c.lines[i][1] + dy[k] - y + pad <= avail + 0.5) fit = i + 1
        else break
      }
      const raw = fit

      if (widow && fit < c.lines.length && fit > j && c.paraOf[fit - 1] === c.paraOf[fit]) {
        const p = c.paraOf[fit]
        let start = fit
        while (start > 0 && c.paraOf[start - 1] === p) start--
        let end = fit
        while (end < c.lines.length && c.paraOf[end] === p) end++
        if (end - fit < 2) fit = end - 2
        if (start >= j && fit - start < 2) fit = start
      }

      if (forcedCuts.length > 0) {
        for (let i = j; i < c.lines.length; i++) {
          if (forcedCuts.some((fc) => lineTop(c, i) >= fc - 0.5)) {
            if (i > j && i <= fit) {
              fit = i
              forceHit[k] = true
            }
            break
          }
        }
      }
      if (fit > j) progressed = true

      else if (raw > j || (frag === 0 && j < c.lines.length)) held = true
      return fit
    })

    if (frag === 0 && held && firstAvail < contentH - 0.5) return 'nofit'
    if (!progressed) {
      if (frag === 0) return 'nofit'

      if (!held || stalled) {
        held = false
        cells.forEach((c, k) => {
          if (next[k] < c.lines.length) cutIdx[k] = next[k] + 1
        })
      }
    }
    stalled = !progressed && held
    const allDone = cutIdx.every((f, k) => f >= cells[k].lines.length)

    if (allDone && frag === 0) return { lastFragment: naturalH, target: naturalH, rules: [] }
    let target = 0
    if (allDone) {
      target = Math.max(0, ...cells.map((c, k) => lastBottom(c) + dy[k])) + padB
      if (row.minHPx !== undefined) target = Math.max(target, y + Math.min(row.minHPx, contentH))
      target = Math.max(target, naturalH)
    }

    let step = avail
    if (forcedCuts.length > 0) {
      const cutY = Math.max(
        -Infinity,
        ...cells.map((c, k) => (forceHit[k] ? lineTop(c, cutIdx[k]) : -Infinity)),
      )
      if (cutY > y) step = Math.min(avail, cutY - y)
    }

    cells.forEach((c, k) => {
      const start = next[k]
      const end = cutIdx[k]
      const from = y
      if (c.lines.length === 0) return

      if (start >= c.lines.length) {
        rules.push({ from, cell: k, child: 0, tail: true, hide: true })
        return
      }
      if (start > 0 && c.alignDy > 0.5)
        rules.push({ from, cell: k, child: 0, tail: true, dy: -c.alignDy })
      let d = dy[k] - c.alignDy
      if (start === 0 && end >= c.lines.length) {
        const bottom = allDone ? target - padB : y + step
        d += c.alignFrac * Math.max(0, bottom - (lastBottom(c) + dy[k]))
      }
      const first = c.childOf[start]
      if (Math.abs(d) > 0.05) rules.push({ from, cell: k, child: first, tail: true, dy: d })
      const clipTop =
        start > 0 && c.childOf[start - 1] === first
          ? lineTop(c, start) - childTop(c, first)
          : undefined
      if (end >= c.lines.length) {
        if (clipTop !== undefined) rules.push({ from, cell: k, child: first, clipTop })
        return
      }
      const last = c.childOf[end]
      if (end > 0 && c.childOf[end - 1] === last) {
        const clipBottom = childBottom(c, last) - lineTop(c, end)
        if (last === first && clipTop !== undefined)
          rules.push({ from, cell: k, child: last, clipTop, clipBottom })
        else {
          if (clipTop !== undefined) rules.push({ from, cell: k, child: first, clipTop })
          rules.push({ from, cell: k, child: last, clipBottom })
        }
        rules.push({ from, cell: k, child: last + 1, tail: true, hide: true })
      } else {
        if (clipTop !== undefined) rules.push({ from, cell: k, child: first, clipTop })
        rules.push({ from, cell: k, child: last, tail: true, hide: true })
      }
    })
    if (allDone) return { lastFragment: target - y, target, rules }

    cells.forEach((c, k) => {
      const fit = cutIdx[k]
      next[k] = fit
      if (fit < c.lines.length) dy[k] = y + step - lineTop(c, fit) + childBefore(c, fit)
    })
    y += step
    avail = turn(step, y)
  }
  return null
}

function firstLegalCut(
  row: TableRowBox,
  widow: boolean,
  contentH: number,
  cellSplit: boolean,
): number {
  const minH = Math.min(row.minHPx ?? 0, contentH)
  if (row.cantSplit) return row.height
  if (!row.cells?.length || !cellSplit) return Math.max(row.cutYs?.[0] ?? row.height, minH)
  let cut = 0
  for (const c of row.cells) {
    if (c.lines.length === 0) continue
    let n = 0
    while (n < c.lines.length && c.paraOf[n] === c.paraOf[0]) n++
    const keep = !widow ? 1 : n >= 4 ? 2 : n
    const after = keep === n && n < c.lines.length ? childAfter(c, c.childOf[n - 1]) : 0
    cut = Math.max(cut, c.lines[keep - 1][1] + after)
  }
  return Math.max(Math.min(cut + rowBottomPad(row), row.height), minH)
}

function tableOpenDemand(
  block: BlockBox,
  rows: TableRowBox[],
  contentH: number,
  cellSplit: boolean,
): number {
  const first = rows[0]
  const rowH = (r: TableRowBox) => r.height + (r.notesPx ?? 0)
  const firstH = rowH(first)
  const widow = block.modernTableHeaders === true && !block.cellWidowOff
  const openCut = (r: TableRowBox) =>
    firstLegalCut(r, widow, contentH, cellSplit) + (r.notesPx ?? 0)

  const bodyDemand = (i: number): number => {
    const open = openCut(rows[i])
    if (!rows[i].keepNext) return open
    let h = 0
    let k = i
    for (; k < rows.length && rows[k].keepNext; k++) h += rowH(rows[k])
    const anchor = rows[k]
    if (anchor) h += openCut(anchor)
    return h <= contentH + 0.01 ? h : open
  }
  if (!first.isHeader) return bodyDemand(0)
  if (!block.modernTableHeaders) return firstH
  let h = 0
  let i = 0
  for (; i < rows.length && rows[i].isHeader; i++) h += rowH(rows[i])
  if (h > contentH + 0.01) return firstH
  while (i < rows.length && rows[i].vMergeContinue) i++
  if (!rows[i]) return h
  return h + bodyDemand(i)
}

function floatLeadHeight(rows: TableRowBox[], contentH: number): number {
  let h = 0
  let i = 0
  for (; i < rows.length && rows[i].isHeader; i++) h += rows[i].height
  if (h > contentH + 0.01) return rows[0].height
  while (i < rows.length && rows[i].vMergeContinue) i++
  return h + (rows[i]?.height ?? 0)
}

function _placeTable(
  block: BlockBox,
  rows: TableRowBox[],
  contentH: number,
  fits: (h: number) => boolean,
  place: (h: number) => void,
  remain: () => number,
  pageEmpty: () => boolean,
  newPage: (y: number, section: number, headerH?: number, headerTop?: number) => void,
  curSection: number,
  onRowFill?: (row: number, targetPx: number, extraPx?: number) => void,
  onRowSplit?: (row: number, rules: RowSplitRule[]) => void,
): number {

  let headerHeight = 0
  let leadHeaderRows = 0
  for (const r of rows) {
    if (!r.isHeader) break
    headerHeight += r.height
    leadHeaderRows++
  }
  const headerBlockH = headerHeight

  let headerRows = leadHeaderRows
  if (headerHeight > contentH) {
    headerHeight = 0
    headerRows = 0
  }

  if (block.modernTableHeaders && leadHeaderRows > 0 && !pageEmpty() && headerBlockH > remain()) {
    newPage(block.top, curSection)
  }

  let rowCursor = block.top
  let placedHeader = false

  let chargedNotes = 0

  let firstBodyRow = leadHeaderRows
  while (firstBodyRow < rows.length && rows[firstBodyRow].vMergeContinue) firstBodyRow++
  let headerPlacedPx = 0
  let headerNotes = 0
  let chainUntil = -1
  let retractable =
    block.modernTableHeaders && leadHeaderRows > 0 && headerBlockH <= contentH && !pageEmpty()
  const turnBeforeRow = (ri: number, repeatH: number): boolean => {
    if (retractable && ri === firstBodyRow) {
      retractable = false
      place(-headerPlacedPx)
      chargedNotes -= headerNotes
      headerPlacedPx = 0
      headerNotes = 0
      chainUntil = -1
      placedHeader = false
      rowCursor = block.top
      newPage(block.top, curSection)
      return true
    }
    newPage(rowCursor, curSection, repeatH, block.top)
    return false
  }

  const widow = block.modernTableHeaders === true && !block.cellWidowOff
  for (let ri = 0; ri < rows.length; ri++) {
    const row = rows[ri]

    if (row.vMergeContinue) {

      if (!fits(row.height) && !pageEmpty()) {
        retractable = false
        newPage(
          rowCursor,
          curSection,
          placedHeader && ri >= headerRows ? headerHeight : 0,
          block.top,
        )
      }
      place(row.height)
      rowCursor += row.height
      continue
    }

    const repeatH = placedHeader && ri >= headerRows ? headerHeight : 0
    const notes = row.notesPx ?? 0
    chargedNotes += notes
    if (ri < leadHeaderRows) {
      headerPlacedPx += row.height + notes
      headerNotes += notes
    }

    if (row.keepNext && ri > chainUntil) {
      let k = ri
      let need = 0
      for (; k < rows.length && rows[k].keepNext; k++)
        need += rows[k].height + (rows[k].notesPx ?? 0)
      chainUntil = k - 1
      const anchor = rows[k]
      if (anchor)
        need += firstLegalCut(anchor, widow, contentH, !!onRowSplit) + (anchor.notesPx ?? 0)
      if (need <= contentH + 0.01 && !fits(need) && !pageEmpty()) {
        chargedNotes -= notes
        if (turnBeforeRow(ri, repeatH)) {
          ri = -1
          continue
        }
        chargedNotes += notes
      }
    }

    if (!fits(row.height + notes) || (row.forcedCuts?.length ?? 0) > 0) {
      const contentEnd =
        row.contentBottom !== undefined ? Math.min(row.contentBottom, row.height) : row.height

      let turnedForMinH = false
      if (row.minHPx !== undefined && row.minHPx > remain() + 0.01 && !pageEmpty()) {
        if (turnBeforeRow(ri, repeatH)) {
          ri = -1
          continue
        }
        turnedForMinH = true
      }
      const keepWhole = row.isHeader && ri < leadHeaderRows && row.height <= contentH + 0.01
      if (row.cells && !row.cantSplit && !keepWhole && onRowSplit) {
        let firstFragment = true
        const turn = (placed: number, y: number) => {

          place(placed + (firstFragment ? notes : 0))
          firstFragment = false
          newPage(rowCursor + y, curSection, repeatH, block.top)
          return remain()
        }
        let plan = planRowSplit(row, remain() - notes, contentH, turn, widow)
        if (plan === 'nofit' && !pageEmpty() && !turnedForMinH) {
          if (turnBeforeRow(ri, repeatH)) {
            ri = -1
            continue
          }
          turnedForMinH = true
          plan = planRowSplit(row, remain() - notes, contentH, turn, widow)
        }
        if (plan === null) rowSplitOverflows++
        if (plan && plan !== 'nofit') {
          place(plan.lastFragment + (firstFragment ? notes : 0))
          const naturalH = row.height - (row.splitExtra ?? 0)
          if (plan.target > naturalH + 0.5) onRowFill?.(ri, plan.target, plan.target - naturalH)
          if (plan.rules.length > 0)
            onRowSplit(
              ri,
              plan.rules.map((r) => ({ ...r, from: r.from + rowCursor })),
            )
          rowCursor += row.height
          if (row.isHeader && ri < headerRows) placedHeader = true
          continue
        }
      }
      let cuts = !row.cantSplit && !keepWhole && row.cutYs ? [...row.cutYs] : []
      let segTurns = 0
      let lastTurnPrev = 0

      const forced = !row.cantSplit && !keepWhole ? (row.forcedCuts ?? []) : []
      const placeSegments = (bounds: number[]) => {
        let prev = 0
        for (const cut of bounds) {
          const seg = cut - prev
          if (seg <= 0.5) continue

          const need = seg + (prev === 0 ? notes : 0)
          const breakHere = prev > 0 && forced.some((fc) => Math.abs(fc - prev) < 0.5)
          if ((breakHere || !fits(need)) && !pageEmpty()) {
            newPage(rowCursor + prev, curSection, repeatH, block.top)
            segTurns++
            lastTurnPrev = prev
          }
          place(need)
          prev = cut
        }
        return prev
      }

      const firstSegment = (bounds: number[]) => bounds.find((c) => c > 0.5) ?? 0
      const headTurns = (bounds: number[]) =>
        !fits(firstSegment(bounds) + notes) && !pageEmpty() && !turnedForMinH

      const continuationFill = () => {
        if (segTurns === 0 || row.minHPx === undefined || !onRowFill) return
        const want = Math.min(row.minHPx, contentH)
        const contentB = Math.min(row.contentBottom ?? row.height, row.height)
        const target = lastTurnPrev + Math.max(contentB - lastTurnPrev, want)
        const extra = target - row.height
        if (extra > 0.5) place(Math.min(extra, remain()))

        onRowFill(ri, target)
      }

      if (row.height > contentH + 0.01) {
        if (!row.cantSplit && contentEnd > contentH) {

          const bounded: number[] = []
          let previous = 0
          for (const candidate of [...cuts, contentEnd]) {
            while (candidate - previous > contentH + 0.01) {
              previous += contentH
              bounded.push(previous)
            }
            if (candidate < row.height - 0.5 && candidate > previous + 0.5) {
              bounded.push(candidate)
              previous = candidate
            }
          }
          cuts = bounded
        }
        cuts = cuts.filter((c) => c < contentEnd - 0.01)
        if (cuts.length > 0 || contentEnd < row.height - 0.5) {
          if (headTurns([...cuts, contentEnd]) && turnBeforeRow(ri, repeatH)) {
            ri = -1
            continue
          }
          const prev = placeSegments([...cuts, contentEnd])
          const fill = row.height - prev
          if (fill > 0.5) place(Math.min(fill, remain()))
          continuationFill()
          rowCursor += row.height
          if (row.isHeader && ri < headerRows) placedHeader = true
          continue
        }
      } else if (cuts.length > 0) {
        if (headTurns([...cuts, row.height]) && turnBeforeRow(ri, repeatH)) {
          ri = -1
          continue
        }
        placeSegments([...cuts, row.height])
        continuationFill()
        rowCursor += row.height
        if (row.isHeader && ri < headerRows) placedHeader = true
        continue
      }

      if (!pageEmpty() && !turnedForMinH && turnBeforeRow(ri, repeatH)) {
        ri = -1
        continue
      }
    }
    place(row.height + notes)
    rowCursor += row.height
    if (row.isHeader && ri < headerRows) placedHeader = true
  }
  return chargedNotes
}

function noteBandHeights(block: BlockBox, lineBoxes: LineBox[]): Float64Array | null {
  const fnExtra = block.footnoteExtraPx ?? 0
  if (fnExtra <= 0) return null
  const bands =
    block.noteBands && block.noteBands.length > 0
      ? block.noteBands
      : [{ offset: Infinity, height: fnExtra }]
  const bandH = new Float64Array(lineBoxes.length)
  for (const band of bands) {
    let li = lineBoxes.length - 1
    for (let k = 1; k < lineBoxes.length; k++) {
      if (band.offset < lineBoxes[k].offsetInBlock) {
        li = k - 1
        break
      }
    }
    bandH[li] += band.height
  }
  return bandH
}

export function keepDemandLines(widowOn: boolean, nLines: number): number {
  if (!widowOn) return 1
  return nLines <= 3 ? nLines : 2
}

function _placeParaBlock(
  block: BlockBox,
  lineBoxes: LineBox[] | null,
  widowOn: boolean,
  spaceBeforePx: number,
  spaceAfterPx: number,
  contentH: number,
  fits: (h: number) => boolean,
  place: (h: number) => void,
  pageEmpty: () => boolean,
  newPage: (y: number, section: number) => void,
  curSection: number,
  multiCol = false,
  forcePage?: (y: number, section: number) => void,

  noCutColH?: () => number,
) {
  if (
    block.innerBreaks?.length &&
    forcePage &&
    _placeBrokenPara(
      block,
      lineBoxes,
      widowOn,
      spaceBeforePx,
      spaceAfterPx,
      contentH,
      fits,
      place,
      pageEmpty,
      newPage,
      curSection,
      multiCol,
      forcePage,
      noCutColH,
    )
  )
    return
  const totalH = block.height

  const lead = block.lineLeadPx ?? 0

  const pad = block.padBeforePx ?? 0
  const newPagePastPad = (): void => {
    newPage(block.top + pad, curSection)
    place(-pad)
  }
  const pushWhole = (): void => {
    if (!pageEmpty()) newPagePastPad()
    place(totalH)
  }

  if (fits(totalH - spaceAfterPx - lead)) {
    place(totalH)
    return
  }

  if (!lineBoxes || lineBoxes.length === 0) {

    if (totalH <= contentH) {
      pushWhole()
      return
    } else if (multiCol && !pageEmpty()) {

      newPagePastPad()
    }

    place(totalH)
    return
  }

  const nLines = lineBoxes.length
  const bandH = noteBandHeights(block, lineBoxes)

  if (totalH > contentH) {

    if (widowOn && nLines >= 2 && !pageEmpty() && !lineBoxes[0].lead) {
      let sumH = spaceBeforePx
      let fitting = 0
      for (; fitting < 2; fitting++) {
        sumH += lineBoxes[fitting].height + (bandH?.[fitting] ?? 0)
        if (!fits(sumH - lead)) break
      }
      if (fitting < 2) newPagePastPad()
    }

    _hardCutLines(
      block,
      lineBoxes,
      spaceBeforePx,
      spaceAfterPx,
      fits,
      place,
      pageEmpty,
      newPage,
      curSection,
    )
    return
  }

  let splitLine = -1

  if (widowOn && nLines >= 2) {
    let sumH = spaceBeforePx
    for (let li = 0; li < nLines; li++) {
      sumH += lineBoxes[li].height + (bandH?.[li] ?? 0)
      if (!fits(sumH - lead)) {
        splitLine = li
        break
      }
    }
    if (splitLine === -1) {

      place(totalH)
      return
    }

    const tailLines = splitLine

    if (tailLines === 0) {

      splitLine = -1
    } else if (tailLines === 1) {

      if (splitLine - 1 <= 0) {

        splitLine = -1
      } else {
        splitLine -= 1
      }
    }

    if (splitLine > 0) {
      const newHead = nLines - splitLine
      if (newHead === 1) {

        splitLine -= 1

        if (splitLine < 2) splitLine = -1
      }
    }
  } else if (!widowOn) {

    let sumH = spaceBeforePx
    for (let li = 0; li < nLines; li++) {
      sumH += lineBoxes[li].height + (bandH?.[li] ?? 0)
      if (!fits(sumH - lead)) {
        splitLine = li
        break
      }
    }
    if (splitLine === -1) {

      place(totalH)
      return
    }
  } else {

    splitLine = -1
  }

  if (noCutColH && splitLine > 0 && totalH - spaceAfterPx - lead <= noCutColH() + 0.01) {
    splitLine = -1
  }

  if (splitLine <= 0) {

    pushWhole()
  } else {

    if (spaceBeforePx > 0) place(spaceBeforePx)
    for (let li = 0; li < splitLine; li++) place(lineBoxes[li].height + (bandH?.[li] ?? 0))

    newPage(block.top + spaceBeforePx + lineBoxes[splitLine].offsetInBlock, curSection)

    for (let li = splitLine; li < nLines; li++) place(lineBoxes[li].height + (bandH?.[li] ?? 0))
    if (spaceAfterPx > 0) place(spaceAfterPx)
  }
}

function _placeBrokenPara(
  block: BlockBox,
  lineBoxes: LineBox[] | null,
  widowOn: boolean,
  spaceBeforePx: number,
  spaceAfterPx: number,
  contentH: number,
  fits: (h: number) => boolean,
  place: (h: number) => void,
  pageEmpty: () => boolean,
  newPage: (y: number, section: number) => void,
  curSection: number,
  multiCol: boolean,
  forcePage: (y: number, section: number) => void,
  noCutColH?: () => number,
): boolean {
  const footnoteExtra = block.footnoteExtraPx ?? 0
  const textH = block.height - spaceBeforePx - spaceAfterPx - footnoteExtra
  const snap = (y: number): number => {
    const lb = lineBoxes?.find((l) => l.offsetInBlock <= y && y < l.offsetInBlock + l.height)
    return lb ? lb.offsetInBlock : y
  }
  const snapped = [...new Set((block.innerBreaks ?? []).map(snap))]
  const cuts = snapped.filter((y) => y > 0.5 && y < textH - 0.5).sort((a, b) => a - b)

  if (snapped.some((y) => y <= 0.5) && !pageEmpty()) forcePage(block.top, curSection)
  if (cuts.length === 0) return false
  let segStart = 0
  cuts.push(textH)
  cuts.forEach((segEnd, i) => {
    const first = i === 0
    const last = i === cuts.length - 1
    const segLines = lineBoxes
      ?.filter((l) => l.offsetInBlock >= segStart - 0.5 && l.offsetInBlock < segEnd - 0.5)
      .map((l) => ({ offsetInBlock: l.offsetInBlock - segStart, height: l.height }))
    const bands = block.noteBands
      ?.filter((b) => b.offset >= segStart && (last || b.offset < segEnd))
      .map((b) => ({ offset: b.offset - segStart, height: b.height }))

    const segNotes = block.noteBands
      ? (bands ?? []).reduce((sum, b) => sum + b.height, 0)
      : last
        ? footnoteExtra
        : 0
    const sb = first ? spaceBeforePx : 0
    const sa = last ? spaceAfterPx : 0
    const seg: BlockBox = {
      ...block,
      top: block.top + (first ? 0 : spaceBeforePx + segStart),
      height: sb + (segEnd - segStart) + sa + segNotes,
      innerBreaks: undefined,
      lineBoxes: segLines?.length ? segLines : undefined,
      noteBands: bands?.length ? bands : undefined,
      footnoteExtraPx: segNotes || undefined,
    }
    if (!first && !pageEmpty()) forcePage(seg.top, curSection)

    if (first && block.leadingBreakCut && !pageEmpty()) {
      place(0)
      segStart = segEnd
      return
    }
    _placeParaBlock(
      seg,
      seg.lineBoxes ?? null,
      widowOn,
      sb,
      sa,
      contentH,
      fits,
      place,
      pageEmpty,
      newPage,
      curSection,
      multiCol,
      undefined,
      noCutColH,
    )
    segStart = segEnd
  })
  return true
}

function _hardCutLines(
  block: BlockBox,
  lineBoxes: LineBox[],
  spaceBeforePx: number,
  spaceAfterPx: number,
  fits: (h: number) => boolean,
  place: (h: number) => void,
  pageEmpty: () => boolean,
  newPage: (y: number, section: number) => void,
  curSection: number,
) {
  const bandH = noteBandHeights(block, lineBoxes)
  const lead = block.lineLeadPx ?? 0
  if (spaceBeforePx > 0) {
    if (!fits(spaceBeforePx) && !pageEmpty()) {
      newPage(block.top, curSection)
    }
    place(spaceBeforePx)
  }
  for (let li = 0; li < lineBoxes.length; li++) {
    const lb = lineBoxes[li]
    const need = lb.height + (bandH?.[li] ?? 0)
    if (!lb.lead && !fits(need - lead) && !pageEmpty()) {
      newPage(block.top + spaceBeforePx + lb.offsetInBlock, curSection)
    }
    place(need)
  }
  if (spaceAfterPx > 0) {
    if (!fits(spaceAfterPx) && !pageEmpty()) {

      newPage(block.top + block.height - spaceAfterPx - (block.footnoteExtraPx ?? 0), curSection)
    }
    place(spaceAfterPx)
  }
}

export function insertParityBlanks(slices: PageSlice[], geoms: SectionGeom[]): PageSlice[] {
  const parityOf = (g: SectionGeom | undefined) =>
    g?.startType === 'evenPage' || g?.startType === 'oddPage' ? g.startType : g?.numberingParity
  if (!geoms.some((g) => parityOf(g))) return slices
  const out: PageSlice[] = []
  for (const s of slices) {
    const prev = out[out.length - 1]
    if (prev && s.section !== prev.section) {
      const st = parityOf(geoms[Math.max(0, Math.min(s.section, geoms.length - 1))])
      const ordinal = out.length + 1
      if ((st === 'evenPage' && ordinal % 2 === 1) || (st === 'oddPage' && ordinal % 2 === 0)) {
        out.push({ start: s.start, end: s.start, section: prev.section })
      }
    }
    out.push(s)
  }
  return out
}

export function sectionFirstPages(slices: PageSlice[]): boolean[] {
  let prev = -1
  return slices.map((s) => {
    const first = s.section !== prev && !s.continuedSection
    prev = s.section
    return first
  })
}

export function pageAt(slices: ReadonlyArray<{ start: number }>, y: number): number {
  let page = 1
  for (let i = 1; i < slices.length; i++) {
    if (y >= slices[i].start) page = i + 1
  }
  return page
}

export function pageOfY(slices: ReadonlyArray<{ start: number }>, top: number, tol = 0.5): number {
  return pageAt(slices, top + tol) - 1
}

export function visiblePageCount(slices: PageSlice[], upTo = slices.length): number {
  let n = 0
  for (let i = 0; i < Math.min(upTo, slices.length); i++) {

    if (
      i === 0 ||
      slices[i].start !== slices[i - 1].start ||
      slices[i - 1].end === slices[i - 1].start
    )
      n++
  }
  return n
}

export function sectionPageCounts(slices: PageSlice[]): number[] {
  const counts: number[] = []
  let runStart = 0
  let visible = 0
  const close = (end: number) => counts.push(...Array<number>(end - runStart).fill(visible))
  for (let i = 0; i < slices.length; i++) {
    if (i > 0 && slices[i].section !== slices[i - 1].section) {
      close(i)
      runStart = i
      visible = 0
    }
    if (
      i === 0 ||
      slices[i].start !== slices[i - 1].start ||
      slices[i - 1].end === slices[i - 1].start
    )
      visible++
  }
  close(slices.length)
  return counts
}

export function columnLineSplits(
  blocks: BlockBox[],
  slices: PageSlice[],
  colWidthsOf: (section: number) => number[] | undefined,
): ColumnLineSplit[] {
  const out: ColumnLineSplit[] = []
  type Win = { start: number; w?: number }
  const wins: Win[] = []
  for (const slice of slices) {
    if (!slice.regions) {
      wins.push({ start: slice.start })
      continue
    }
    for (const region of slice.regions) {
      const ws = colWidthsOf(region.section)
      region.columns.forEach((col, c) => wins.push({ start: col.start, w: ws?.[c] }))
    }
  }
  const seen = new Set<number>()
  let bi = 0
  for (let i = 0; i + 1 < wins.length; i++) {
    const wc = wins[i].w
    const wn = wins[i + 1].w
    if (wc === undefined || wn === undefined || Math.abs(wc - wn) < 0.5) continue
    const cut = wins[i + 1].start
    while (bi < blocks.length && blocks[bi].top + blocks[bi].height <= cut + 0.5) bi++
    let idx = -1
    for (let j = bi; j < blocks.length && blocks[j].top < cut - 0.5; j++) {
      const x = blocks[j]
      if (x.floated || x.tableRows || x.fixedWidthPx !== undefined || !x.el) continue
      if (cut < x.top + x.height - 0.5) {
        idx = j
        break
      }
    }
    if (idx < 0 || seen.has(idx)) continue
    const b = blocks[idx]
    const off = cut - b.top
    const table = b.colWraps?.find(
      (t) => Math.abs(t.headWidthPx - wc) < 0.5 && Math.abs(t.tailWidthPx - wn) < 0.5,
    )

    let k = -1
    if (table) {
      for (let m = 1; m < table.n; m++) {
        if (Math.abs(table.headH[m] - off) < 1.5) {
          k = m
          break
        }
      }
    }
    const fromTable = k >= 1
    if (!fromTable && b.lineBoxes) {
      k = b.lineBoxes.findIndex((lb, m) => m >= 1 && Math.abs(lb.offsetInBlock - off) < 1.5)
    }
    if (k < 1) continue
    seen.add(idx)
    out.push({
      bi: idx,
      line: k,
      headWidthPx: wc,
      tailWidthPx: wn,
      cutY: off,
      ...(fromTable && table ? { tailBottom: table.tailBottom[k], shapeY: table.shapeY[k] } : {}),
    })
  }
  return out
}
