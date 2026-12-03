import type { Interval, Rect } from '../geometry'
import { intersectArea, median, mergeIntervals, rectUnion, rectUnionAll } from '../geometry'
import type { Fill, PageShapes, TableBlock, TableCellBlock } from '../ir'
import { isNearWhite } from './shapes'
import { groupIntoBlocks, isVerseStack } from './blocks'
import { buildStackCell } from './zones'
import { analyzeChars } from './chars'
import type { LineUnit, UnitRow } from './units'
import { clusterUnitRows } from './units'

const STREAM_MIN_ROWS = 2
const STREAM_MIN_COLS = 2

const COL_ALIGN_MIN_ROW_RATIO = 0.6

const ALIGN_TOL_EMS = 0.4

const VALLEY_MIN_EMS = 0.4

const ROW_GAP_MAX_RATIO = 1.6

const CONTENT_GAP_RATIO_MAX = 10

const PARA_FILL_MIN = 0.85

const PROSE_WIDTH_EMS = 10

const SENTENCE_WORDS_MIN = 5

const PAGE_COVER_RATIO = 0.7

const PAGE_COLUMN_MIN_WORDS = 4

const PITCH_MAD_RATIO = 0.2

const STREAM_CONF_MIN = 0.5

const EVIDENCE_SPAN_MIN = 0.5

interface CellEntry {
  units: LineUnit[]
  box: Rect
}

interface Candidate {
  rows: UnitRow[]
  box: Rect

  columns: Interval[]

  entries: Array<Array<CellEntry | null>>
  fontSize: number
}

const ABSORB_MAX_WIDTH_RATIO = 0.5

const ABSORB_X_TOL_PT = 2

function rowFitsRun(run: UnitRow[], row: UnitRow): boolean {
  const x0 = Math.min(...run.map((r) => r.box.x0))
  const x1 = Math.max(...run.map((r) => r.box.x1))
  if (row.box.x1 - row.box.x0 > ABSORB_MAX_WIDTH_RATIO * (x1 - x0)) return false
  return row.units.every(
    (u) => u.box.x0 >= x0 - ABSORB_X_TOL_PT && u.box.x1 <= x1 + ABSORB_X_TOL_PT,
  )
}

const SPARSE_MIN_UNITS = 5

const SPARSE_GAP_MAX_RATIO = 3.5

const PITCH_CONT_RATIO = 1.35

const KV_GAP_MAX_RATIO = 4

const KV_MIN_UNIT_GAP_EMS = 2.5

const KV_COLUMN_MIN_SHARE = 0.6

function kvColumnShare(cand: Candidate, col: number): number {
  let n = 0
  let kv = 0
  for (const row of cand.entries) {
    const e = row[col]
    if (!e) continue
    n++
    const text = e.units
      .map((u) => u.chars.map((c) => c.text).join(''))
      .join(' ')
      .trim()
    if (/^[^:：]{1,40}[:：]/.test(text)) kv++
  }
  return n > 0 ? kv / n : 0
}

function isKeyValueRow(row: UnitRow): boolean {
  if (row.units.length < STREAM_MIN_COLS) return false
  const sorted = [...row.units].sort((a, b) => a.box.x0 - b.box.x0)
  let minGap = Infinity
  for (let i = 1; i < sorted.length; i++) {
    minGap = Math.min(minGap, sorted[i]!.box.x0 - sorted[i - 1]!.box.x1)
  }
  const em = median(row.units.map((u) => u.fontSize)) || 12
  return minGap >= KV_MIN_UNIT_GAP_EMS * em
}

function findCandidates(
  rows: UnitRow[],
  absorbNarrowRows = false,
  maxRowGapRatio = ROW_GAP_MAX_RATIO,
  strongRunsOnly = false,
  relaxKeyValue = false,
): UnitRow[][] {
  const runs: UnitRow[][] = []
  let run: UnitRow[] = []
  const flush = (): void => {

    while (run.length > 0 && run[run.length - 1]!.units.length < STREAM_MIN_COLS) run.pop()
    if (run.length >= STREAM_MIN_ROWS) runs.push(run)
  }
  for (const row of rows) {
    const prev = run[run.length - 1]
    const rowH = row.box.y1 - row.box.y0

    const anchorRows = run.filter((r) => r.units.length >= STREAM_MIN_COLS)
    const runStrong =
      anchorRows.length > 0 && median(anchorRows.map((r) => r.units.length)) >= SPARSE_MIN_UNITS
    let gapOk = false
    if (prev !== undefined) {
      const gap = prev.box.y0 - row.box.y1
      const refH = Math.max(prev.box.y1 - prev.box.y0, rowH)
      gapOk = gap <= maxRowGapRatio * refH

      if (!gapOk && row.units.length >= SPARSE_MIN_UNITS && prev.units.length >= SPARSE_MIN_UNITS) {
        gapOk = gap <= SPARSE_GAP_MAX_RATIO * refH
      }

      if (!gapOk && relaxKeyValue && isKeyValueRow(row) && isKeyValueRow(prev)) {
        gapOk = gap <= KV_GAP_MAX_RATIO * refH
      }

      if (!gapOk && run.length >= 2 && runStrong) {
        const pitches: number[] = []
        for (let i = 1; i < run.length; i++) pitches.push(run[i - 1]!.box.y1 - run[i]!.box.y1)
        const pitch = median(pitches)
        gapOk = pitch > 0 && prev.box.y1 - row.box.y1 <= PITCH_CONT_RATIO * pitch
      }
    }
    if (row.units.length >= STREAM_MIN_COLS && (run.length === 0 || gapOk)) {
      run.push(row)
      continue
    }

    if (
      absorbNarrowRows &&
      run.length > 0 &&
      gapOk &&
      (!strongRunsOnly || runStrong) &&
      rowFitsRun(run, row)
    ) {
      run.push(row)
      continue
    }
    flush()
    run = row.units.length >= STREAM_MIN_COLS ? [row] : []
  }
  flush()
  return runs
}

const RUN_SPLIT_MAX_DEPTH = 2

function collectCandidates(
  run: UnitRow[],
  out: Candidate[],
  depth: number,
  alignSplitRetry = false,
): void {
  let lo = 0
  let hi = run.length
  while (lo < hi && run[lo]!.units.length < STREAM_MIN_COLS) lo++
  while (hi > lo && run[hi - 1]!.units.length < STREAM_MIN_COLS) hi--
  const piece = run.slice(lo, hi)
  if (piece.length < STREAM_MIN_ROWS) return
  const cand = solveColumns(piece)
  if (cand) {

    const minAlign =
      alignSplitRetry &&
      !cand.columns.every((_, c) => kvColumnShare(cand, c) >= KV_COLUMN_MIN_SHARE)
        ? Math.min(...cand.columns.map((_, c) => columnAlignRatio(cand, c)))
        : 1
    if (
      minAlign >= COL_ALIGN_MIN_ROW_RATIO ||
      depth >= RUN_SPLIT_MAX_DEPTH ||
      piece.length < 2 * STREAM_MIN_ROWS
    ) {
      out.push(cand)
      return
    }
  }
  if (depth >= RUN_SPLIT_MAX_DEPTH || piece.length < 2 * STREAM_MIN_ROWS) return
  let cut = -1
  let widest = -Infinity
  for (let i = 1; i < piece.length; i++) {
    const gap = piece[i - 1]!.box.y0 - piece[i]!.box.y1
    if (gap > widest) {
      widest = gap
      cut = i
    }
  }
  if (cut <= 0) return
  collectCandidates(piece.slice(0, cut), out, depth + 1, alignSplitRetry)
  collectCandidates(piece.slice(cut), out, depth + 1, alignSplitRetry)
}

function solveColumns(rows: UnitRow[]): Candidate | null {
  const units = rows.flatMap((r) => r.units)
  const box = rectUnionAll(units.map((u) => u.box))
  const fontSize = median(units.map((u) => u.fontSize)) || 12
  const columns = mergeIntervals(
    units.map((u) => ({ lo: u.box.x0, hi: u.box.x1 })),
    VALLEY_MIN_EMS * fontSize,
  )
  if (columns.length < STREAM_MIN_COLS) return null

  const entries: Candidate['entries'] = rows.map((row) => {
    const per: Array<CellEntry | null> = columns.map(() => null)
    for (const unit of row.units) {
      const cx = (unit.box.x0 + unit.box.x1) / 2
      const col = columns.findIndex((c) => cx >= c.lo && cx <= c.hi)
      if (col < 0) continue
      const entry = per[col]
      if (entry) {
        entry.units.push(unit)
        entry.box = rectUnion(entry.box, unit.box)
      } else {
        per[col] = { units: [unit], box: unit.box }
      }
    }
    return per
  })
  return { rows, box, columns, entries, fontSize }
}

function columnAlignRatio(cand: Candidate, col: number): number {
  const boxes = cand.entries.map((row) => row[col]?.box ?? null)
  const present = boxes.filter((b): b is Rect => b !== null)
  if (present.length < 2) return 1
  const tol = ALIGN_TOL_EMS * cand.fontSize
  const hits = (edge: (b: Rect) => number): number => {
    const m = median(present.map(edge))
    return present.filter((b) => Math.abs(edge(b) - m) <= tol).length
  }
  const best = Math.max(
    hits((b) => b.x0),
    hits((b) => b.x1),
    hits((b) => (b.x0 + b.x1) / 2),
  )
  return best / present.length
}

function entryStats(cand: Candidate): {
  fill: number
  widthEms: number
  words: number
  fullShare: number
} {
  let fillSum = 0
  let widthSum = 0
  let wordSum = 0
  let full = 0
  let n = 0
  for (const row of cand.entries) {
    for (const [col, entry] of row.entries()) {
      if (!entry) continue
      const colWidth = Math.max(cand.columns[col]!.hi - cand.columns[col]!.lo, 1)
      const width = entry.box.x1 - entry.box.x0
      fillSum += width / colWidth
      if (width / colWidth >= PARA_FILL_MIN) full++
      widthSum += width / Math.max(cand.fontSize, 1)
      wordSum += entry.units.reduce((s, u) => s + u.wordCount, 0)
      n++
    }
  }
  if (n === 0) return { fill: 0, widthEms: 0, words: 0, fullShare: 0 }
  return { fill: fillSum / n, widthEms: widthSum / n, words: wordSum / n, fullShare: full / n }
}

const PARA_FULL_SHARE_MIN = 0.5

function isParagraphLike(cand: Candidate): boolean {
  const s = entryStats(cand)
  return s.fill >= PARA_FILL_MIN && (s.widthEms >= PROSE_WIDTH_EMS || s.words >= SENTENCE_WORDS_MIN)
}

function isMajorityFullProse(cand: Candidate): boolean {
  const s = entryStats(cand)
  if (s.widthEms < PROSE_WIDTH_EMS && s.words < SENTENCE_WORDS_MIN) return false
  return s.fullShare >= PARA_FULL_SHARE_MIN
}

function isPageColumns(cand: Candidate, totalUnits: number): boolean {
  const candUnits = cand.rows.reduce((s, r) => s + r.units.length, 0)
  if (candUnits / Math.max(totalUnits, 1) < PAGE_COVER_RATIO) return false
  const pitches: number[] = []
  for (let i = 1; i < cand.rows.length; i++) {
    pitches.push(cand.rows[i - 1]!.baseline - cand.rows[i]!.baseline)
  }
  const pitch = median(pitches)
  if (pitch <= 0) return false
  const mad = median(pitches.map((p) => Math.abs(p - pitch)))
  if (mad > PITCH_MAD_RATIO * pitch) return false

  const s = entryStats(cand)
  return s.widthEms >= 0.8 * PROSE_WIDTH_EMS && s.words >= PAGE_COLUMN_MIN_WORDS
}

const VERSE_COL_MIN_WORDS = 3

const VERSE_ORPHAN_PITCH_EMS = 1.9

function absorbVerseOrphans(cand: Candidate, allRows: readonly UnitRow[]): void {
  const inRun = new Set(cand.rows)
  const maxGap = VERSE_ORPHAN_PITCH_EMS * cand.fontSize
  const xs: number[] = [cand.box.x0]
  for (let c = 1; c < cand.columns.length; c++) {
    xs.push((cand.columns[c - 1]!.hi + cand.columns[c]!.lo) / 2)
  }
  xs.push(cand.box.x1)
  const fits = (row: UnitRow): boolean =>
    row.units.length <= cand.columns.length &&
    row.units.every((u) => {
      const cx = (u.box.x0 + u.box.x1) / 2
      return cx >= cand.box.x0 - cand.fontSize && cx <= cand.box.x1 + cand.fontSize
    })
  let changed = true
  while (changed) {
    changed = false
    const top = cand.rows[0]!.baseline
    const bottom = cand.rows[cand.rows.length - 1]!.baseline
    for (const row of allRows) {
      if (inRun.has(row)) continue
      const gapAbove = row.baseline - top
      const gapBelow = bottom - row.baseline
      const adjacent = (gapAbove > 0 && gapAbove <= maxGap) || (gapBelow > 0 && gapBelow <= maxGap)
      if (!adjacent || !fits(row)) continue
      cand.rows.push(row)
      inRun.add(row)
      cand.box = rectUnion(cand.box, row.box)
      cand.rows.sort((a, b) => b.baseline - a.baseline)
      changed = true
    }
  }
}

function buildVerseTable(cand: Candidate, confidence: number): TableBlock {
  const xs: number[] = [cand.box.x0]
  for (let c = 1; c < cand.columns.length; c++) {
    xs.push((cand.columns[c - 1]!.hi + cand.columns[c]!.lo) / 2)
  }
  xs.push(cand.box.x1)
  const height = cand.box.y1 - cand.box.y0

  const all = cand.rows.flatMap((r) => r.units)
  const cells = cand.columns.map((_, c) => {
    const units = all.filter((u) => {
      const cx = (u.box.x0 + u.box.x1) / 2
      return cx >= xs[c]! && cx < xs[c + 1]! + (c === cand.columns.length - 1 ? 1 : 0)
    })
    const box: Rect = { x0: xs[c]!, x1: xs[c + 1]!, y0: cand.box.y0, y1: cand.box.y1 }

    return buildStackCell(units, box, height, { allowVAlignCenter: false })
  })
  return {
    kind: 'table',
    box: cand.box,
    colWidthsPt: xs.slice(1).map((x, i) => x - xs[i]!),
    rows: [cells],
    confidence,
  }
}

function isVerseColumns(cand: Candidate): boolean {
  return cand.columns.every((_, c) => {
    const entries = cand.entries
      .map((row) => row[c])
      .filter((e): e is CellEntry => e !== null && e !== undefined)
    if (entries.length < cand.rows.length) return false
    const words = median(entries.map((e) => e.units.reduce((s, u) => s + u.wordCount, 0)))
    if (words < VERSE_COL_MIN_WORDS) return false
    const chars = entries.flatMap((e) => e.units.flatMap((u) => u.chars))
    const lines = analyzeChars(chars).sort((a, b) => b.baseline - a.baseline)
    return isVerseStack(lines)
  })
}

interface Evidence {
  stroke: boolean
  fill: boolean
}

function findEvidence(cand: Candidate, shapes: PageShapes): Evidence {
  const rowH = median(cand.rows.map((r) => r.box.y1 - r.box.y0)) || cand.fontSize
  const y0 = cand.box.y0 - rowH
  const y1 = cand.box.y1 + rowH
  const width = cand.box.x1 - cand.box.x0
  const stroke = shapes.strokes.some((s) => {
    if (s.orientation !== 'h') return false
    const cy = (s.box.y0 + s.box.y1) / 2
    if (cy < y0 || cy > y1) return false
    const span = Math.min(s.box.x1, cand.box.x1) - Math.max(s.box.x0, cand.box.x0)
    return span >= EVIDENCE_SPAN_MIN * width
  })
  const fill = shapes.fills.some((f) => {
    if (f.box.y1 > y1 || f.box.y0 < y0 - rowH) return false
    if (f.box.y1 - f.box.y0 > 2.5 * rowH) return false
    const span = Math.min(f.box.x1, cand.box.x1) - Math.max(f.box.x0, cand.box.x0)
    return span >= EVIDENCE_SPAN_MIN * width
  })
  return { stroke, fill }
}

function confidenceOf(cand: Candidate, minAlign: number, evidence: Evidence): number {
  let conf = 0.3
  const rows = cand.rows.length
  if (rows >= 3) conf += 0.15 + Math.min(0.1, 0.02 * (rows - 3))
  conf += (0.15 * (minAlign - COL_ALIGN_MIN_ROW_RATIO)) / (1 - COL_ALIGN_MIN_ROW_RATIO)
  if (evidence.stroke) conf += 0.2
  if (evidence.fill) conf += 0.15
  return Math.min(1, conf)
}

const CELL_FILL_MIN_COVER = 0.6

function cellFillOf(box: Rect, fills: readonly Fill[]): string | undefined {
  const cx = (box.x0 + box.x1) / 2
  const cy = (box.y0 + box.y1) / 2
  const area = Math.max((box.x1 - box.x0) * (box.y1 - box.y0), 1)
  for (const f of fills) {
    if (cx < f.box.x0 || cx > f.box.x1 || cy < f.box.y0 || cy > f.box.y1) continue
    if (isNearWhite(f.color)) continue
    if (intersectArea(box, f.box) / area < CELL_FILL_MIN_COVER) continue
    return f.color
  }
  return undefined
}

function buildTable(cand: Candidate, confidence: number, fills: readonly Fill[] = []): TableBlock {

  const xs: number[] = [cand.box.x0]
  for (let c = 1; c < cand.columns.length; c++) {
    xs.push((cand.columns[c - 1]!.hi + cand.columns[c]!.lo) / 2)
  }
  xs.push(cand.box.x1)
  const ys: number[] = [cand.box.y1]
  for (let r = 1; r < cand.rows.length; r++) {
    ys.push((cand.rows[r]!.box.y1 + cand.rows[r - 1]!.box.y0) / 2)
  }
  ys.push(cand.box.y0)

  const rows: TableCellBlock[][] = cand.entries.map((row, r) =>
    row.map((entry, c) => {
      const box: Rect = { x0: xs[c]!, x1: xs[c + 1]!, y0: ys[r + 1]!, y1: ys[r]! }
      const cell: TableCellBlock = { box, gridSpan: 1, blocks: [] }
      const fill = cellFillOf(box, fills)
      if (fill) cell.fill = fill
      if (entry) {
        const chars = entry.units
          .slice()
          .sort((a, b) => a.box.x0 - b.box.x0)
          .flatMap((u) => u.chars)
        cell.blocks = groupIntoBlocks(analyzeChars(chars))
      }
      return cell
    }),
  )
  const colWidthsPt = xs.slice(1).map((x, i) => x - xs[i]!)
  return { kind: 'table', box: cand.box, colWidthsPt, rows, confidence }
}

export interface DetectedStreamTables {
  tables: TableBlock[]

  remainingUnits: LineUnit[]
}

export function detectStreamTables(
  units: readonly LineUnit[],
  shapes: PageShapes,
  latticeBoxes: readonly Rect[] = [],
  opts: StreamOptions = {},
): DetectedStreamTables {

  const base = detectPass(units, shapes, latticeBoxes, {
    absorbNarrowRows: true,
    strongRunsOnly: true,
    relaxKeyValue: opts.relaxKeyValue,
  })
  if (!opts.slideRegions) return base

  const claimed = [...latticeBoxes, ...base.tables.map((t) => t.box)]
  const region = regionPass(base.remainingUnits, shapes, claimed, 0)
  if (region.tables.length === 0) return base
  const tables = [...base.tables, ...region.tables].sort((a, b) => b.box.y1 - a.box.y1)
  return { tables, remainingUnits: region.remainingUnits }
}

export interface StreamOptions {

  slideRegions?: boolean

  relaxKeyValue?: boolean
}

interface PassOptions {

  absorbNarrowRows?: boolean

  strongGrid?: boolean

  maxRowGapRatio?: number

  strongRunsOnly?: boolean

  relaxKeyValue?: boolean
}

const SLIDE_ROW_GAP_MAX_RATIO = 3.5

const REGION_VALLEY_MIN_PT = 40

const REGION_MAX_DEPTH = 3
const STRONG_GRID_MIN_ROWS = 3
const STRONG_GRID_MIN_COLS = 3

function splitAtWidestValley(units: readonly LineUnit[]): [LineUnit[], LineUnit[]] | null {
  if (units.length < 2) return null
  const spans = mergeIntervals(units.map((u) => ({ lo: u.box.x0, hi: u.box.x1 })))
  let bestGap = 0
  let cut = Number.NaN
  for (let i = 1; i < spans.length; i++) {
    const gap = spans[i]!.lo - spans[i - 1]!.hi
    if (gap > bestGap) {
      bestGap = gap
      cut = (spans[i - 1]!.hi + spans[i]!.lo) / 2
    }
  }
  if (bestGap < REGION_VALLEY_MIN_PT) return null
  const left: LineUnit[] = []
  const right: LineUnit[] = []
  for (const u of units) ((u.box.x0 + u.box.x1) / 2 < cut ? left : right).push(u)
  if (left.length === 0 || right.length === 0) return null
  return [left, right]
}

function regionPass(
  units: readonly LineUnit[],
  shapes: PageShapes,
  claimed: readonly Rect[],
  depth: number,
): DetectedStreamTables {
  const res = detectPass(units, shapes, claimed, {
    absorbNarrowRows: true,
    strongGrid: true,
    maxRowGapRatio: SLIDE_ROW_GAP_MAX_RATIO,
  })
  if (res.tables.length > 0 || depth >= REGION_MAX_DEPTH) return res
  const halves = splitAtWidestValley(units)
  if (!halves) return res
  const a = regionPass(halves[0], shapes, claimed, depth + 1)
  const b = regionPass(halves[1], shapes, claimed, depth + 1)
  return {
    tables: [...a.tables, ...b.tables],
    remainingUnits: [...a.remainingUnits, ...b.remainingUnits],
  }
}

function detectPass(
  units: readonly LineUnit[],
  shapes: PageShapes,
  latticeBoxes: readonly Rect[],
  o: PassOptions,
): DetectedStreamTables {
  const rows = clusterUnitRows(units)
  const tables: TableBlock[] = []
  const consumed = new Set<LineUnit>()

  const cands: Candidate[] = []
  for (const run of findCandidates(
    rows,
    o.absorbNarrowRows === true,
    o.maxRowGapRatio,
    o.strongRunsOnly === true,
    o.relaxKeyValue === true,
  )) {
    collectCandidates(run, cands, 0, o.relaxKeyValue === true)
  }
  for (const cand of cands) {
    if (latticeBoxes.some((b) => intersectArea(cand.box, b) > 0)) continue
    if (
      o.strongGrid &&
      (cand.rows.length < STRONG_GRID_MIN_ROWS || cand.columns.length < STRONG_GRID_MIN_COLS)
    ) {
      continue
    }

    const alignRatios = cand.columns.map((_, c) => columnAlignRatio(cand, c))
    const minAlign = Math.min(...alignRatios)

    const kvGrid =
      minAlign < COL_ALIGN_MIN_ROW_RATIO &&
      o.relaxKeyValue === true &&
      cand.columns.every((_, c) => kvColumnShare(cand, c) >= KV_COLUMN_MIN_SHARE)
    if (minAlign < COL_ALIGN_MIN_ROW_RATIO && !kvGrid) continue

    const entryWidths: number[] = []
    for (const row of cand.entries) {
      for (const e of row) if (e) entryWidths.push(e.box.x1 - e.box.x0)
    }
    const gapWidths = cand.columns.slice(1).map((c, i) => c.lo - cand.columns[i]!.hi)
    if (median(entryWidths) / Math.max(median(gapWidths), 0.1) > CONTENT_GAP_RATIO_MAX) continue

    if (isParagraphLike(cand)) continue
    if (isPageColumns(cand, units.length)) continue

    const evidence = findEvidence(cand, shapes)
    const confidence = confidenceOf(
      cand,
      kvGrid ? Math.max(minAlign, COL_ALIGN_MIN_ROW_RATIO) : minAlign,
      evidence,
    )
    if (confidence < STREAM_CONF_MIN) continue

    if (isVerseColumns(cand)) {
      absorbVerseOrphans(cand, rows)
      tables.push(buildVerseTable(cand, confidence))
    } else {
      if (isMajorityFullProse(cand)) continue
      tables.push(buildTable(cand, confidence, shapes.fills))
    }
    for (const row of cand.rows) for (const u of row.units) consumed.add(u)
  }

  tables.sort((a, b) => b.box.y1 - a.box.y1)
  return { tables, remainingUnits: units.filter((u) => !consumed.has(u)) }
}
