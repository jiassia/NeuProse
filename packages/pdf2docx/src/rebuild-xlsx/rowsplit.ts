import { maxOf, minOf } from '../geometry'
import type { Line, TableBlock, TableCellBlock, TextBlock } from '../ir'

const ROW_TOP_TOL_PT = 2

const ROW_BOUNDARY_COL_SHARE = 0.5

const MIN_SPLIT_ROWS = 3

const BAND_MIN_LINES = 4

interface CellLine {
  line: Line
  src: TextBlock
  col: number
}

const linesOf = (cell: TableCellBlock): Array<{ line: Line; src: TextBlock }> =>
  cell.blocks.flatMap((b) =>
    b.lines
      .filter((l) => l.spans.some((s) => s.text.trim() !== ''))
      .map((line) => ({ line, src: b })),
  )

const MIN_ROW_PITCH_PT = 6

interface BoundaryCluster {
  top: number
  cols: Set<number>
  members: CellLine[]
}

function rowBoundaries(all: CellLine[], lineBearingCols: number): BoundaryCluster[] {
  const sorted = [...all].sort((a, b) => b.line.box.y1 - a.line.box.y1)
  const clusters: BoundaryCluster[] = []
  for (const entry of sorted) {
    const last = clusters[clusters.length - 1]
    if (last && last.top - entry.line.box.y1 <= ROW_TOP_TOL_PT) {
      last.cols.add(entry.col)
      last.members.push(entry)
    } else {
      clusters.push({ top: entry.line.box.y1, cols: new Set([entry.col]), members: [entry] })
    }
  }
  const need = Math.max(2, Math.ceil(lineBearingCols * ROW_BOUNDARY_COL_SHARE))
  const bounds: BoundaryCluster[] = []
  for (const c of clusters) {
    if (c.cols.size < need) continue
    const last = bounds[bounds.length - 1]
    if (last && last.top - c.top < MIN_ROW_PITCH_PT) continue
    bounds.push(c)
  }
  return bounds
}

function subCell(
  cell: TableCellBlock,
  rowLines: Array<{ line: Line; src: TextBlock }>,
  edge: { top: boolean; bottom: boolean },
  band: { y0: number; y1: number },
): TableCellBlock {
  const softEdges = {
    ...(cell.softEdges ?? {}),
    ...(edge.top ? {} : { top: true }),
    ...(edge.bottom ? {} : { bottom: true }),
  }
  const box = { x0: cell.box.x0, x1: cell.box.x1, y0: band.y0, y1: band.y1 }
  const base: TableCellBlock = {
    box,
    gridSpan: cell.gridSpan,
    ...(cell.fill ? { fill: cell.fill } : {}),
    ...(cell.vAlign ? { vAlign: cell.vAlign } : {}),
    ...(Object.keys(softEdges).length > 0 ? { softEdges } : {}),
    blocks: [],
  }
  if (rowLines.length === 0) return base

  const groups: Array<{ src: TextBlock; lines: Line[] }> = []
  for (const r of rowLines) {
    const last = groups[groups.length - 1]
    if (last && last.src === r.src) last.lines.push(r.line)
    else groups.push({ src: r.src, lines: [r.line] })
  }
  base.blocks = groups.map(({ src, lines }) => {
    const owned = linesOf({ box: src.box, gridSpan: 1, blocks: [src] }).map((l) => l.line)
    const hasFirst = lines.includes(owned[0]!)
    const hasLast = lines.includes(owned[owned.length - 1]!)
    return {
      kind: 'text',
      lines,
      box: {
        x0: minOf(lines.map((l) => l.box.x0)),
        x1: maxOf(lines.map((l) => l.box.x1)),
        y0: minOf(lines.map((l) => l.box.y0)),
        y1: maxOf(lines.map((l) => l.box.y1)),
      },
      align: src.align,
      firstLineIndentPt: 0,
      dir: src.dir,
      ...(hasFirst && src.list ? { list: src.list } : {}),
      ...(hasLast && src.tocEntry ? { tocEntry: src.tocEntry } : {}),
    }
  })
  return base
}

function splitRow(row: TableCellBlock[]): TableCellBlock[][] | null {
  if (row.some((c) => c.gridSpan > 1 || c.vMerge !== undefined)) return null
  const perCell = row.map(linesOf)
  const bearing = perCell.filter((l) => l.length > 0).length
  if (bearing < 2) return null
  if (maxOf(perCell.map((l) => l.length)) < BAND_MIN_LINES) return null
  const all: CellLine[] = perCell.flatMap((ls, col) => ls.map((l) => ({ ...l, col })))
  const bounds = rowBoundaries(all, bearing)
  if (bounds.length < MIN_SPLIT_ROWS) return null

  const memberRow = new Map<Line, number>()
  bounds.forEach((c, i) => {
    for (const m of c.members) memberRow.set(m.line, i)
  })
  const rowIdx = (line: Line): number => {
    const member = memberRow.get(line)
    if (member !== undefined) return member
    const top = line.box.y1
    for (let i = 0; i < bounds.length; i++) {
      if (top > bounds[i]!.top + ROW_TOP_TOL_PT) return i - 1
    }
    return bounds.length - 1
  }
  const hasLead = all.some(({ line }) => rowIdx(line) < 0)
  const lead = hasLead ? 1 : 0
  const total = bounds.length + lead
  const rowY = (i: number): { y0: number; y1: number } => ({
    y1: i === 0 ? maxOf(row.map((c) => c.box.y1)) : bounds[i - lead]!.top,
    y0: i - lead + 1 < bounds.length ? bounds[i - lead + 1]!.top : minOf(row.map((c) => c.box.y0)),
  })
  const out: TableCellBlock[][] = []
  for (let i = 0; i < total; i++) {
    const edge = { top: i === 0, bottom: i === total - 1 }
    out.push(
      row.map((cell, col) =>
        subCell(
          cell,
          perCell[col]!.filter(({ line }) => rowIdx(line) + lead === i),
          edge,
          rowY(i),
        ),
      ),
    )
  }
  return out
}

export function splitBandRows(block: TableBlock): TableBlock {
  let changed = false
  const rows: TableCellBlock[][] = []
  for (const row of block.rows) {
    const split = splitRow(row)
    if (split) {
      rows.push(...split)
      changed = true
    } else {
      rows.push(row)
    }
  }
  return changed ? { ...block, rows } : block
}
