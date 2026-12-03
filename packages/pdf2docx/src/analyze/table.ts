import type { Rect } from '../geometry'
import { overlapRatio, rectArea, rectCenterX, rectCenterY, rectUnionAll } from '../geometry'
import type { Fill, PageShapes, PdfChar, Stroke, TableBlock, TableCellBlock } from '../ir'
import { groupIntoBlocks } from './blocks'
import { analyzeChars } from './chars'

const CONNECT_TOL = 2.5

const POS_TOL = 2.0

const MIN_CELL_DIM = 3

const BORDER_COVER_MIN = 0.5

const MIN_TABLE_W = 24
const MIN_TABLE_H = 16

const GRID_COVER_MIN = 0.25

const BOX_EDGE_COVER_MIN = 0.85

const BOX_MIN_CHARS = 4

const BOX_MAX_PAGE_SHARE = 0.55

const BOX_MIN_H_PT = 38

const FILL_MAX_AREA_RATIO = 1.5

const BORDER_COLOR_DOMINANCE = 0.8

const touches = (a: Rect, b: Rect, tol: number): boolean =>
  a.x0 <= b.x1 + tol && b.x0 <= a.x1 + tol && a.y0 <= b.y1 + tol && b.y0 <= a.y1 + tol

const GROUP_CELL_PT = 24

export function groupStrokes(strokes: readonly Stroke[]): Stroke[][] {
  const parent = strokes.map((_, i) => i)
  const find = (i: number): number => {
    while (parent[i] !== i) {
      parent[i] = parent[parent[i]!]!
      i = parent[i]!
    }
    return i
  }
  const union = (a: number, b: number): void => {
    const ra = find(a)
    const rb = find(b)
    if (ra !== rb) parent[rb] = ra
  }
  const buckets = new Map<number, number[]>()
  for (let i = 0; i < strokes.length; i++) {
    const b = strokes[i]!.box
    const cx0 = Math.floor((b.x0 - CONNECT_TOL) / GROUP_CELL_PT)
    const cx1 = Math.floor((b.x1 + CONNECT_TOL) / GROUP_CELL_PT)
    const cy0 = Math.floor((b.y0 - CONNECT_TOL) / GROUP_CELL_PT)
    const cy1 = Math.floor((b.y1 + CONNECT_TOL) / GROUP_CELL_PT)
    for (let cx = cx0; cx <= cx1; cx++) {
      for (let cy = cy0; cy <= cy1; cy++) {
        const key = cx * 0x10000 + cy
        let list = buckets.get(key)
        if (!list) buckets.set(key, (list = []))
        list.push(i)
      }
    }
  }
  for (const list of buckets.values()) {
    for (let a = 0; a < list.length; a++) {
      const i = list[a]!
      for (let b = a + 1; b < list.length; b++) {
        const j = list[b]!
        if (find(i) === find(j)) continue
        if (touches(strokes[i]!.box, strokes[j]!.box, CONNECT_TOL)) union(i, j)
      }
    }
  }
  const byRoot = new Map<number, Stroke[]>()
  for (let i = 0; i < strokes.length; i++) {
    const root = find(i)
    let list = byRoot.get(root)
    if (!list) byRoot.set(root, (list = []))
    list.push(strokes[i]!)
  }
  return [...byRoot.values()]
}

interface BoundaryLine {
  pos: number

  segments: Array<[number, number]>
  virtual: boolean
}

export interface TableGrid {
  box: Rect

  xs: number[]

  ys: number[]

  hLines: BoundaryLine[]
  vLines: BoundaryLine[]

  lowRank?: boolean
}

function clusterLines(
  strokes: Stroke[],
  pos: (s: Stroke) => number,
  span: (s: Stroke) => [number, number],
  tol: number,
): BoundaryLine[] {
  const sorted = [...strokes].sort((a, b) => pos(a) - pos(b))
  const clusters: BoundaryLine[] = []
  for (const s of sorted) {
    const p = pos(s)
    const last = clusters[clusters.length - 1]
    if (last && p - last.pos <= tol) {
      last.segments.push(span(s))

      last.pos = (last.pos + p) / 2
    } else {
      clusters.push({ pos: p, segments: [span(s)], virtual: false })
    }
  }
  return clusters
}

function coverage(line: BoundaryLine, lo: number, hi: number): number {
  if (hi <= lo) return 0
  const clipped = line.segments
    .map(([a, b]): [number, number] => [Math.max(Math.min(a, b), lo), Math.min(Math.max(a, b), hi)])
    .filter(([a, b]) => b > a)
    .sort((a, b) => a[0] - b[0])
  let total = 0
  let cursor = lo
  for (const [a, b] of clipped) {
    const start = Math.max(a, cursor)
    if (b > start) {
      total += b - start
      cursor = b
    }
  }
  return total
}

const borderPresent = (line: BoundaryLine, lo: number, hi: number): boolean =>
  line.virtual || coverage(line, lo, hi) >= BORDER_COVER_MIN * (hi - lo)

export function solveGrid(group: readonly Stroke[], allowLowRank = false): TableGrid | null {
  const h = group.filter((s) => s.orientation === 'h')
  const v = group.filter((s) => s.orientation === 'v')

  if (h.length === 0 || v.length === 0) return null

  const box = rectUnionAll(group.map((s) => s.box))
  if (box.x1 - box.x0 < MIN_TABLE_W || box.y1 - box.y0 < MIN_TABLE_H) return null

  let hLines = clusterLines(
    h,
    (s) => rectCenterY(s.box),
    (s) => [s.box.x0, s.box.x1],
    POS_TOL,
  )
  let vLines = clusterLines(
    v,
    (s) => rectCenterX(s.box),
    (s) => [s.box.y0, s.box.y1],
    POS_TOL,
  )

  const frame = (
    lines: BoundaryLine[],
    lo: number,
    hi: number,
    seg: [number, number],
  ): BoundaryLine[] => {
    const out = [...lines]
    if (!out.some((l) => Math.abs(l.pos - lo) <= MIN_CELL_DIM)) {
      out.unshift({ pos: lo, segments: [seg], virtual: true })
    }
    if (!out.some((l) => Math.abs(l.pos - hi) <= MIN_CELL_DIM)) {
      out.push({ pos: hi, segments: [seg], virtual: true })
    }
    return out.sort((a, b) => a.pos - b.pos)
  }
  hLines = frame(hLines, box.y0, box.y1, [box.x0, box.x1])
  vLines = frame(vLines, box.x0, box.x1, [box.y0, box.y1])

  const dedupe = (lines: BoundaryLine[]): BoundaryLine[] => {
    const out: BoundaryLine[] = []
    for (const line of lines) {
      const last = out[out.length - 1]
      if (last && line.pos - last.pos < MIN_CELL_DIM) {
        last.segments.push(...line.segments)
        last.virtual = last.virtual && line.virtual
      } else {
        out.push({ ...line, segments: [...line.segments] })
      }
    }
    return out
  }
  hLines = dedupe(hLines)
  vLines = dedupe(vLines)

  const rows = hLines.length - 1
  const cols = vLines.length - 1
  let lowRank = false
  if (rows < 2 || cols < 2) {

    if (!allowLowRank || rows < 1 || cols < 1) return null
    const closed =
      [hLines[0]!, hLines[hLines.length - 1]!].every(
        (l) => !l.virtual && coverage(l, box.x0, box.x1) >= BOX_EDGE_COVER_MIN * (box.x1 - box.x0),
      ) &&
      [vLines[0]!, vLines[vLines.length - 1]!].every(
        (l) => !l.virtual && coverage(l, box.y0, box.y1) >= BOX_EDGE_COVER_MIN * (box.y1 - box.y0),
      )
    if (!closed) return null
    lowRank = true
  }

  const width = box.x1 - box.x0
  const height = box.y1 - box.y0
  let covered = 0
  for (const line of hLines) if (!line.virtual) covered += coverage(line, box.x0, box.x1)
  for (const line of vLines) if (!line.virtual) covered += coverage(line, box.y0, box.y1)
  const totalLen = hLines.length * width + vLines.length * height
  if (covered < GRID_COVER_MIN * totalLen) return null

  return {
    box,
    xs: vLines.map((l) => l.pos),
    ys: hLines.map((l) => l.pos).reverse(),
    hLines: [...hLines].reverse(),
    vLines,
    ...(lowRank ? { lowRank: true } : {}),
  }
}

export interface CellLayout {
  rows: number
  cols: number

  anchorOf: Array<Array<{ r: number; c: number }>>

  spanOf: Map<string, { colSpan: number; rowSpan: number }>
}

export function layoutCells(grid: TableGrid): CellLayout {
  const rows = grid.ys.length - 1
  const cols = grid.xs.length - 1

  const rowBand = (r: number): [number, number] => [grid.ys[r + 1]!, grid.ys[r]!]
  const vPresent = (boundary: number, r: number): boolean => {
    const [lo, hi] = rowBand(r)
    return borderPresent(grid.vLines[boundary]!, lo, hi)
  }
  const hPresent = (boundary: number, x0: number, x1: number): boolean =>
    borderPresent(grid.hLines[boundary]!, x0, x1)

  const anchorOf: CellLayout['anchorOf'] = Array.from({ length: rows }, () =>
    Array.from({ length: cols }, () => ({ r: -1, c: -1 })),
  )
  const spanOf = new Map<string, { colSpan: number; rowSpan: number }>()
  const taken = Array.from({ length: rows }, () => Array.from({ length: cols }, () => false))

  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      if (taken[r]![c]!) continue
      let colSpan = 1
      while (c + colSpan < cols && !taken[r]![c + colSpan]! && !vPresent(c + colSpan, r)) colSpan++
      let rowSpan = 1
      expand: while (r + rowSpan < rows) {
        const below = r + rowSpan

        if (hPresent(below, grid.xs[c]!, grid.xs[c + colSpan]!)) break

        for (let k = 1; k < colSpan; k++) if (vPresent(c + k, below)) break expand
        for (let k = 0; k < colSpan; k++) if (taken[below]![c + k]!) break expand
        rowSpan++
      }
      spanOf.set(`${r}:${c}`, { colSpan, rowSpan })
      for (let dr = 0; dr < rowSpan; dr++) {
        for (let dc = 0; dc < colSpan; dc++) {
          taken[r + dr]![c + dc] = true
          anchorOf[r + dr]![c + dc] = { r, c }
        }
      }
    }
  }
  return { rows, cols, anchorOf, spanOf }
}

const GHOST_H_REACH_RATIO = 0.3

const GHOST_H_REACH_MIN_PT = 2

export function trimGhostEdgeColumns(
  grid: TableGrid,
  chars: readonly PdfChar[],
  fills: readonly Fill[],
): TableGrid {
  const tableArea = rectArea(grid.box)

  const internalH = grid.hLines.slice(1, -1)
  if (internalH.length < 2) return grid

  const rowStructured = (line: BoundaryLine): boolean =>
    line.segments.length >= 2 &&
    line.segments.some(([a, b]) =>
      internalH.some(
        (h) =>
          Math.abs(Math.min(a, b) - h.pos) <= POS_TOL ||
          Math.abs(Math.max(a, b) - h.pos) <= POS_TOL,
      ),
    )

  const isGhost = (inner: BoundaryLine, outer: BoundaryLine, x0: number, x1: number): boolean => {
    const bandW = x1 - x0
    if (bandW <= 0) return false
    if (!outer.virtual && !rowStructured(inner)) return false
    const reach = Math.max(GHOST_H_REACH_MIN_PT, GHOST_H_REACH_RATIO * bandW)
    for (const line of internalH) {
      if (line.virtual || coverage(line, x0, x1) >= reach) return false
    }
    for (const c of chars) {
      if (c.code <= 0x20) continue
      const cx = rectCenterX(c.box)
      const cy = rectCenterY(c.box)
      if (cx >= x0 && cx <= x1 && cy >= grid.box.y0 && cy <= grid.box.y1) return false
    }
    for (const fill of fills) {
      if (WHITE.test(fill.color)) continue
      if (rectArea(fill.box) > FILL_MAX_AREA_RATIO * tableArea) continue
      const ix = Math.min(fill.box.x1, x1) - Math.max(fill.box.x0, x0)
      const iy = Math.min(fill.box.y1, grid.box.y1) - Math.max(fill.box.y0, grid.box.y0)
      if (ix >= 0.5 * bandW && iy >= MIN_CELL_DIM) return false
    }
    return true
  }

  const xs = [...grid.xs]
  const vLines = [...grid.vLines]
  while (
    xs.length > 3 &&
    isGhost(
      vLines[vLines.length - 2]!,
      vLines[vLines.length - 1]!,
      xs[xs.length - 2]!,
      xs[xs.length - 1]!,
    )
  ) {
    xs.pop()
    vLines.pop()
  }
  while (xs.length > 3 && isGhost(vLines[1]!, vLines[0]!, xs[0]!, xs[1]!)) {
    xs.shift()
    vLines.shift()
  }
  if (xs.length === grid.xs.length) return grid
  return {
    ...grid,
    xs,
    vLines,
    box: { ...grid.box, x0: xs[0]!, x1: xs[xs.length - 1]! },
  }
}

const VALIGN_MIN_SLACK = 1.25

const VALIGN_TOL_PT = 1.5
const VALIGN_TOL_RATIO = 0.08

export function detectCellVAlign(
  cellBox: Rect,
  chars: readonly PdfChar[],
): 'center' | 'bottom' | undefined {
  let y0 = Infinity
  let y1 = -Infinity
  for (const c of chars) {
    if (c.code <= 0x20) continue
    y0 = Math.min(y0, c.box.y0)
    y1 = Math.max(y1, c.box.y1)
  }
  if (y1 <= y0) return undefined
  const cellH = cellBox.y1 - cellBox.y0
  if (cellH <= (y1 - y0) * VALIGN_MIN_SLACK) return undefined
  const tol = Math.max(VALIGN_TOL_PT, VALIGN_TOL_RATIO * cellH)
  if (Math.abs((y0 + y1) / 2 - (cellBox.y0 + cellBox.y1) / 2) < tol) return 'center'
  if (y0 - cellBox.y0 < tol) return 'bottom'
  return undefined
}

const HALIGN_MIN_SLACK = 1.15

const HALIGN_TOL_PT = 1.5
const HALIGN_TOL_RATIO = 0.04

export function detectCellHAlign(
  cellBox: Rect,
  lines: readonly { box: Rect }[],
): 'center' | 'right' | undefined {
  if (lines.length === 0) return undefined
  const cellW = cellBox.x1 - cellBox.x0
  const tol = Math.max(HALIGN_TOL_PT, HALIGN_TOL_RATIO * cellW)
  const cx = (cellBox.x0 + cellBox.x1) / 2
  let widest = 0
  let centered = true
  let righted = true
  for (const line of lines) {
    widest = Math.max(widest, line.box.x1 - line.box.x0)
    if (Math.abs((line.box.x0 + line.box.x1) / 2 - cx) >= tol) centered = false
    if (cellBox.x1 - line.box.x1 >= tol || line.box.x0 - cellBox.x0 < tol) righted = false
  }
  if (cellW <= widest * HALIGN_MIN_SLACK) return undefined
  if (centered) return 'center'
  if (righted) return 'right'
  return undefined
}

const WHITE = /^F[EF]F[EF]F[EF]$/i

function latticeBorderColor(gridBox: Rect, strokes: readonly Stroke[]): string | undefined {
  const byColor = new Map<string, number>()
  let total = 0
  for (const s of strokes) {
    if (s.fromForm) continue
    const cx = rectCenterX(s.box)
    const cy = rectCenterY(s.box)
    if (cx < gridBox.x0 - CONNECT_TOL || cx > gridBox.x1 + CONNECT_TOL) continue
    if (cy < gridBox.y0 - CONNECT_TOL || cy > gridBox.y1 + CONNECT_TOL) continue
    const len = Math.max(s.box.x1 - s.box.x0, s.box.y1 - s.box.y0)
    total += len
    byColor.set(s.color, (byColor.get(s.color) ?? 0) + len)
  }
  if (total <= 0) return undefined
  let best: string | undefined
  let bestLen = 0
  for (const [color, len] of byColor) {
    if (len > bestLen) {
      best = color
      bestLen = len
    }
  }
  if (best === undefined || bestLen / total < BORDER_COLOR_DOMINANCE) return undefined
  return best === '000000' ? undefined : best
}

function cellFill(cellBox: Rect, fills: readonly Fill[], tableArea: number): string | undefined {
  let color: string | undefined
  for (const fill of fills) {
    if (rectArea(fill.box) > FILL_MAX_AREA_RATIO * tableArea) continue
    if (WHITE.test(fill.color)) continue
    if (overlapRatio(cellBox, fill.box) > 0.5) color = fill.color
  }
  return color
}

export interface DetectedTables {
  tables: TableBlock[]

  remainingChars: PdfChar[]
}

const FORM_GRID_MIN_ROWS = 3
const FORM_GRID_MIN_COLS = 3

const PAGE_FRAME_COVER = 0.96

export function solveLatticeGrids(strokes: readonly Stroke[]): TableGrid[] {
  const grids: TableGrid[] = []
  for (const group of groupStrokes(strokes.filter((s) => !s.fromForm))) {
    const grid = solveGrid(group, true)
    if (grid) grids.push(grid)
  }
  for (const group of groupStrokes(strokes.filter((s) => s.fromForm))) {
    const grid = solveGrid(group, false)
    if (
      grid &&
      grid.ys.length - 1 >= FORM_GRID_MIN_ROWS &&
      grid.xs.length - 1 >= FORM_GRID_MIN_COLS
    ) {
      grids.push(grid)
    }
  }
  return grids
}

const SPLIT_CROSS_SHARE = 0.3

const SPLIT_BOUNDARY_GAP_EM = 0.5

const JUNCTION_MIN_STROKES = 3

const COLUMN_FLOW_GAP_EMS = 0.4

const SHADING_MIN_WIDTH_PT = 14

const SHADING_EDGE_MIN_FILLS = 2

function augmentGridRowBoundaries(grid: TableGrid, chars: readonly PdfChar[]): void {
  const ends: number[] = []
  for (const line of grid.vLines) {
    if (line.virtual) continue
    for (const [a, b] of line.segments) {
      ends.push(Math.min(a, b))
      ends.push(Math.max(a, b))
    }
  }
  if (ends.length === 0) return
  ends.sort((a, b) => a - b)
  const clusters: Array<{ pos: number; n: number }> = []
  for (const e of ends) {
    const last = clusters[clusters.length - 1]
    if (last && e - last.pos <= POS_TOL) {
      last.pos = (last.pos + e) / 2
      last.n++
    } else {
      clusters.push({ pos: e, n: 1 })
    }
  }
  const inner: number[] = []
  for (const c of clusters) {
    if (c.n < JUNCTION_MIN_STROKES) continue
    if (c.pos <= grid.box.y0 + MIN_CELL_DIM || c.pos >= grid.box.y1 - MIN_CELL_DIM) continue
    if (grid.ys.some((y) => Math.abs(y - c.pos) < MIN_CELL_DIM)) continue

    let crossed = false
    for (const ch of chars) {
      if (ch.code <= 0x20) continue
      const over = SPLIT_CROSS_SHARE * (ch.box.y1 - ch.box.y0)
      if (ch.box.y0 < c.pos - over && ch.box.y1 > c.pos + over) {
        crossed = true
        break
      }
    }
    if (!crossed) inner.push(c.pos)
  }
  if (inner.length === 0) return
  const kept: number[] = []
  for (const pos of inner) {

    if (kept.some((o) => Math.abs(o - pos) < MIN_CELL_DIM)) continue
    kept.push(pos)
    grid.hLines.push({ pos, segments: [[grid.box.x0, grid.box.x1]], virtual: true })
  }
  grid.hLines.sort((a, b) => b.pos - a.pos)
  grid.ys = grid.hLines.map((l) => l.pos)
}

function augmentGridColumnBoundaries(
  grid: TableGrid,
  chars: readonly PdfChar[],
  fills: readonly Fill[],
): void {

  if (grid.xs.length - 1 >= 2) return

  const inside = fills.filter(
    (f) =>
      f.box.x0 >= grid.box.x0 - POS_TOL &&
      f.box.x1 <= grid.box.x1 + POS_TOL &&
      f.box.y0 >= grid.box.y0 - POS_TOL &&
      f.box.y1 <= grid.box.y1 + POS_TOL,
  )
  const isSliver = (f: Fill): boolean => f.box.x1 - f.box.x0 < SHADING_MIN_WIDTH_PT
  const bodies = inside
    .filter((f) => !isSliver(f))
    .map((f) => ({ color: f.color, box: { ...f.box } }))
  const slivers = inside.filter(isSliver)
  for (const body of bodies) {
    let grew = true
    while (grew) {
      grew = false
      for (const f of slivers) {
        if (f.color !== body.color) continue
        if (
          Math.abs(f.box.y0 - body.box.y0) > POS_TOL ||
          Math.abs(f.box.y1 - body.box.y1) > POS_TOL
        ) {
          continue
        }
        if (f.box.x0 > body.box.x1 + POS_TOL || f.box.x1 < body.box.x0 - POS_TOL) continue
        const x0 = Math.min(body.box.x0, f.box.x0)
        const x1 = Math.max(body.box.x1, f.box.x1)
        if (x0 !== body.box.x0 || x1 !== body.box.x1) {
          body.box.x0 = x0
          body.box.x1 = x1
          grew = true
        }
      }
    }
  }
  const edges: number[] = []
  for (const body of bodies) edges.push(body.box.x0, body.box.x1)
  if (edges.length === 0) return
  edges.sort((a, b) => a - b)
  const clusters: Array<{ pos: number; n: number }> = []
  for (const e of edges) {
    const last = clusters[clusters.length - 1]
    if (last && e - last.pos <= POS_TOL) {
      last.pos = (last.pos + e) / 2
      last.n++
    } else {
      clusters.push({ pos: e, n: 1 })
    }
  }

  const visible = chars.filter((ch) => ch.code > 0x20)
  const byLine = new Map<number, PdfChar[]>()
  for (const ch of visible) {
    const key = Math.round(ch.originY / 2)
    let list = byLine.get(key)
    if (!list) byLine.set(key, (list = []))
    list.push(ch)
  }
  for (const list of byLine.values()) list.sort((a, b) => a.box.x0 - b.box.x0)

  const refuted = (pos: number): boolean => {
    for (const ch of visible) {
      const over = SPLIT_CROSS_SHARE * (ch.box.x1 - ch.box.x0)
      if (ch.box.x0 < pos - over && ch.box.x1 > pos + over) return true
    }
    for (const list of byLine.values()) {
      for (let i = 1; i < list.length; i++) {
        const a = list[i - 1]!
        const b = list[i]!
        if (a.box.x1 > pos || b.box.x0 < pos) continue
        if (b.box.x0 - a.box.x1 < COLUMN_FLOW_GAP_EMS * a.fontSize) return true
      }
    }
    return false
  }

  const inner: number[] = []
  for (const c of clusters) {
    if (c.n < SHADING_EDGE_MIN_FILLS) continue
    if (c.pos <= grid.box.x0 + MIN_CELL_DIM || c.pos >= grid.box.x1 - MIN_CELL_DIM) continue
    if (grid.xs.some((x) => Math.abs(x - c.pos) < MIN_CELL_DIM)) continue
    if (!refuted(c.pos)) inner.push(c.pos)
  }
  if (inner.length === 0) return
  for (const pos of inner) {
    grid.vLines.push({ pos, segments: [[grid.box.y0, grid.box.y1]], virtual: true })
  }
  grid.vLines.sort((a, b) => a.pos - b.pos)
  grid.xs = grid.vLines.map((l) => l.pos)
}

function splitRunByColumns(
  xs: readonly number[],
  c0: number,
  colSpan: number,
  chars: readonly PdfChar[],
): PdfChar[][] | null {
  const parts: PdfChar[][] = Array.from({ length: colSpan }, () => [])
  for (const ch of chars) {
    const w = ch.box.x1 - ch.box.x0
    if (ch.code > 0x20) {
      for (let b = 1; b < colSpan; b++) {
        const bx = xs[c0 + b]!
        const over = SPLIT_CROSS_SHARE * w
        if (ch.box.x0 < bx - over && ch.box.x1 > bx + over) return null
      }
    }
    const cx = rectCenterX(ch.box)
    let k = colSpan - 1
    for (let b = 1; b < colSpan; b++) {
      if (cx < xs[c0 + b]!) {
        k = b - 1
        break
      }
    }
    parts[k]!.push(ch)
  }
  let populated = 0
  for (const p of parts) if (p.some((ch) => ch.code > 0x20)) populated++
  if (populated < 2) return null

  let emSum = 0
  let emN = 0
  for (const ch of chars) {
    if (ch.code > 0x20) {
      emSum += ch.box.y1 - ch.box.y0
      emN++
    }
  }
  const minGap = SPLIT_BOUNDARY_GAP_EM * (emN > 0 ? emSum / emN : 0)
  for (let b = 1; b < colSpan; b++) {
    const bx = xs[c0 + b]!
    let leftEdge = -Infinity
    let rightEdge = Infinity
    for (const ch of chars) {
      if (ch.code <= 0x20) continue
      if (rectCenterX(ch.box) < bx) leftEdge = Math.max(leftEdge, ch.box.x1)
      else rightEdge = Math.min(rightEdge, ch.box.x0)
    }
    if (leftEdge === -Infinity || rightEdge === Infinity) continue
    if (rightEdge - leftEdge < minGap) return null
  }
  return parts
}

const BAND_MAX_H_PT = 42

function bandEdgeStrokes(fills: readonly Fill[], strokes: readonly Stroke[]): Stroke[] {
  const verts = strokes.filter((s) => s.orientation === 'v' && !s.fromForm)
  if (verts.length < 2) return []
  const out: Stroke[] = []
  for (const fill of fills) {
    if (WHITE.test(fill.color)) continue
    const w = fill.box.x1 - fill.box.x0
    const h = fill.box.y1 - fill.box.y0
    if (h > BAND_MAX_H_PT || w < 2 * MIN_TABLE_W || w < 2 * h) continue
    let touching = 0
    for (const v of verts) {
      if (touches(v.box, fill.box, CONNECT_TOL) && ++touching >= 2) break
    }
    if (touching < 2) continue

    for (const y of [fill.box.y0, fill.box.y1]) {
      out.push({
        box: { x0: fill.box.x0, y0: y - 0.25, x1: fill.box.x1, y1: y + 0.25 },
        orientation: 'h',
        widthPt: 0.5,
        color: fill.color,
      })
    }
    for (const x of [fill.box.x0, fill.box.x1]) {
      out.push({
        box: { x0: x - 0.25, y0: fill.box.y0, x1: x + 0.25, y1: fill.box.y1 },
        orientation: 'v',
        widthPt: 0.5,
        color: fill.color,
      })
    }
  }
  return out
}

export function solvePageGrids(shapes: PageShapes): TableGrid[] {
  const baseGrids = solveLatticeGrids(shapes.strokes)
  const uncovered = shapes.fills.filter(
    (f) => !baseGrids.some((g) => overlapRatio(f.box, g.box) >= 0.5),
  )
  const bandEdges = bandEdgeStrokes(uncovered, shapes.strokes)
  return bandEdges.length > 0 ? solveLatticeGrids([...shapes.strokes, ...bandEdges]) : baseGrids
}

export function detectTables(
  shapes: PageShapes,
  chars: readonly PdfChar[],
  pageHeightPt?: number,
  pageWidthPt?: number,
): DetectedTables {
  let grids: TableGrid[] = []
  for (const grid of solvePageGrids(shapes)) {
    grids.push(grid.lowRank ? grid : trimGhostEdgeColumns(grid, chars, shapes.fills))
  }

  if (pageWidthPt !== undefined && pageHeightPt !== undefined) {
    grids = grids.filter(
      (g) =>
        !(
          g.box.x1 - g.box.x0 >= PAGE_FRAME_COVER * pageWidthPt &&
          g.box.y1 - g.box.y0 >= PAGE_FRAME_COVER * pageHeightPt
        ),
    )
  }

  const inside = (cx: number, cy: number, r: Rect): boolean =>
    cx >= r.x0 && cx <= r.x1 && cy >= r.y0 && cy <= r.y1
  grids = grids.filter((g) => {
    if (!g.lowRank) return true

    if (pageWidthPt !== undefined && pageHeightPt !== undefined && pageWidthPt > pageHeightPt)
      return false
    if (pageHeightPt !== undefined && g.box.y1 - g.box.y0 > BOX_MAX_PAGE_SHARE * pageHeightPt)
      return false
    if (g.box.y1 - g.box.y0 < BOX_MIN_H_PT) return false
    if (grids.some((o) => o !== g && inside(rectCenterX(o.box), rectCenterY(o.box), g.box)))
      return false
    let n = 0
    for (const c of chars) {
      if (c.code > 0x20 && inside(rectCenterX(c.box), rectCenterY(c.box), g.box)) n++
      if (n >= BOX_MIN_CHARS) return true
    }
    return false
  })
  if (grids.length === 0) return { tables: [], remainingChars: [...chars] }

  const remainingChars: PdfChar[] = []
  const perGrid = grids.map(() => [] as PdfChar[])

  const routeOrder = [...grids.entries()].sort(([, a], [, b]) => rectArea(a.box) - rectArea(b.box))
  outer: for (const c of chars) {
    const cx = rectCenterX(c.box)
    const cy = rectCenterY(c.box)
    for (const [i, grid] of routeOrder) {
      if (cx >= grid.box.x0 && cx <= grid.box.x1 && cy >= grid.box.y0 && cy <= grid.box.y1) {
        perGrid[i]!.push(c)
        continue outer
      }
    }
    remainingChars.push(c)
  }

  const tables: TableBlock[] = []
  for (const [i, grid] of grids.entries()) {

    if (!grid.lowRank) {
      augmentGridRowBoundaries(grid, perGrid[i]!)
      augmentGridColumnBoundaries(grid, perGrid[i]!, shapes.fills)
    } else {

      augmentGridColumnBoundaries(grid, perGrid[i]!, shapes.fills)
      if (grid.xs.length - 1 >= 2 && grid.ys.length - 1 >= 2) {
        delete grid.lowRank
        augmentGridRowBoundaries(grid, perGrid[i]!)
      }
    }
    const layout = layoutCells(grid)
    const tableArea = rectArea(grid.box)

    const cellChars = new Map<string, PdfChar[]>()
    for (const c of perGrid[i]!) {
      const cy = rectCenterY(c.box)
      const cx = rectCenterX(c.box)
      let r = grid.ys.findIndex((y, idx) => idx > 0 && cy >= y) - 1
      if (r < 0) r = cy > grid.ys[0]! ? 0 : layout.rows - 1
      r = Math.min(Math.max(r, 0), layout.rows - 1)
      let col = grid.xs.findIndex((x, idx) => idx > 0 && cx <= x) - 1
      if (col < 0) col = cx < grid.xs[0]! ? 0 : layout.cols - 1
      col = Math.min(Math.max(col, 0), layout.cols - 1)
      const anchor = layout.anchorOf[r]![col]!
      const key = `${anchor.r}:${anchor.c}`
      let list = cellChars.get(key)
      if (!list) cellChars.set(key, (list = []))
      list.push(c)
    }

    const rows: TableCellBlock[][] = []
    for (let r = 0; r < layout.rows; r++) {
      const rowCells: TableCellBlock[] = []
      for (let c = 0; c < layout.cols; c++) {
        const anchor = layout.anchorOf[r]![c]!
        if (anchor.c !== c) continue
        const span = layout.spanOf.get(`${anchor.r}:${anchor.c}`)!
        const box: Rect = {
          x0: grid.xs[c]!,
          x1: grid.xs[c + span.colSpan]!,
          y0: grid.ys[anchor.r + span.rowSpan]!,
          y1: grid.ys[anchor.r]!,
        }
        const cell: TableCellBlock = { box, gridSpan: span.colSpan, blocks: [] }
        if (anchor.r === r) {
          if (span.rowSpan > 1) cell.vMerge = 'restart'
          const inside = cellChars.get(`${r}:${c}`) ?? []

          if (span.rowSpan === 1 && span.colSpan > 1 && inside.length > 0) {
            const parts = splitRunByColumns(grid.xs, c, span.colSpan, inside)
            if (parts) {
              for (let k = 0; k < span.colSpan; k++) {
                const partBox: Rect = {
                  x0: grid.xs[c + k]!,
                  x1: grid.xs[c + k + 1]!,
                  y0: box.y0,
                  y1: box.y1,
                }
                const part: TableCellBlock = {
                  box: partBox,
                  gridSpan: 1,
                  blocks: [],
                  softEdges: {
                    ...(k > 0 ? { left: true } : {}),
                    ...(k < span.colSpan - 1 ? { right: true } : {}),
                  },
                }
                const partChars = parts[k]!
                if (partChars.length > 0) {
                  part.blocks = groupIntoBlocks(analyzeChars(partChars))
                  const vAlign = detectCellVAlign(partBox, partChars)
                  if (vAlign) part.vAlign = vAlign
                }
                const partFill = cellFill(partBox, shapes.fills, tableArea)
                if (partFill) part.fill = partFill
                rowCells.push(part)
              }
              continue
            }
          }
          if (inside.length > 0) {
            cell.blocks = groupIntoBlocks(analyzeChars(inside))
            const vAlign = detectCellVAlign(box, inside)
            if (vAlign) cell.vAlign = vAlign
          }
          const fill = cellFill(box, shapes.fills, tableArea)
          if (fill) cell.fill = fill
        } else {
          cell.vMerge = 'continue'
        }
        rowCells.push(cell)
      }
      rows.push(rowCells)
    }

    const colWidthsPt: number[] = []
    for (let c = 0; c < layout.cols; c++) colWidthsPt.push(grid.xs[c + 1]! - grid.xs[c]!)
    const borderColor = latticeBorderColor(grid.box, shapes.strokes)
    tables.push({
      kind: 'table',
      box: grid.box,
      colWidthsPt,
      rows,
      ...(borderColor !== undefined ? { borderColor } : {}),
    })
  }

  tables.sort((a, b) => b.box.y1 - a.box.y1)
  return { tables, remainingChars }
}
