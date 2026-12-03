import type { Fragment, Node as PmNode, Schema } from '@tiptap/pm/model'
import type { Command, EditorState, Transaction } from '@tiptap/pm/state'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import {
  CellSelection,
  TableMap,
  deleteColumn,
  deleteRow,
  isInTable,
  mergeCells,
  selectedRect,
} from '@tiptap/pm/tables'
import { alignAttrFor, effectiveBidi } from './direction'
import { showToast } from '../components/toast-bus'
import { t } from '../i18n/locale'
import {
  columnWidthsPx,
  copyCellFormatting,
  insertColumnAt,
  insertRowAt,
  pctOf,
  reflowColumns,
} from '../ai/table-ops'
import { TRACK_IGNORE, activeTracking, revisionDateNow, withTrackMarker } from './revisions'

function columnCells(table: PmNode, map: TableMap, left: number, right: number): number[] {
  const seen = new Set<number>()
  for (let row = 0; row < map.height; row++)
    for (let col = left; col < right; col++) seen.add(map.map[row * map.width + col]!)
  return [...seen]
}

function recordColumnInsert(
  tr: Transaction,
  tablePos: number,
  left: number,
  right: number,
  author: string,
): void {
  const table = tr.doc.nodeAt(tablePos)!
  const map = TableMap.get(table)
  const date = revisionDateNow()
  for (const pos of columnCells(table, map, left, right)) {
    const rect = map.findCell(pos)

    if (rect.left < left || rect.right > right) continue
    const cell = table.nodeAt(pos)!
    tr.setNodeMarkup(tablePos + 1 + pos, undefined, {
      ...cell.attrs,
      cellRevision: { kind: 'ins', author, date },
      rawTcPr: withTrackMarker(
        cell.attrs.rawTcPr as string | null,
        'w:cellIns',
        'w:tcPr',
        author,
        date,
      ),
    })
  }
  tr.setMeta(TRACK_IGNORE, true)
}

function recordColumnDelete(
  state: EditorState,
  tablePos: number,
  left: number,
  right: number,
  author: string,
): Transaction | null {
  const table = state.doc.nodeAt(tablePos)!
  const map = TableMap.get(table)

  const cells = columnCells(table, map, left, right).filter((pos) => {
    const rect = map.findCell(pos)
    return rect.left >= left && rect.right <= right
  })
  if (cells.length === 0) return null
  const ownInsertion = (pos: number) => {
    const rev = table.nodeAt(pos)!.attrs.cellRevision as { kind?: string; author?: string } | null
    return rev?.kind === 'ins' && rev.author === author
  }
  if (cells.every(ownInsertion)) return null
  const date = revisionDateNow()
  const tr = state.tr.setMeta(TRACK_IGNORE, true)
  const del = state.schema.marks.del.create({ author, date })
  for (const pos of cells.sort((a, b) => b - a)) {
    const cell = table.nodeAt(pos)!
    const at = tablePos + 1 + pos
    tr.setNodeMarkup(at, undefined, {
      ...cell.attrs,
      cellRevision: { kind: 'del', author, date },
      rawTcPr: withTrackMarker(
        cell.attrs.rawTcPr as string | null,
        'w:cellDel',
        'w:tcPr',
        author,
        date,
      ),
    })
    tr.addMark(at + 1, at + cell.nodeSize - 1, del)
  }
  return tr
}

interface GridCell {
  node: PmNode
  top: number
  left: number
  rowspan: number
  colspan: number
}

interface Grid {
  map: TableMap
  cells: GridCell[]
  rows: PmNode[]
}

const clamp = (n: number, lo: number, hi: number) => Math.min(hi, Math.max(lo, Math.floor(n)))

const partition = (total: number, parts: number): number[] =>
  Array.from({ length: parts }, (_, i) => Math.floor(total / parts) + (i < total % parts ? 1 : 0))

function gridOf(table: PmNode): Grid {
  const map = TableMap.get(table)
  const cells: GridCell[] = []
  const seen = new Set<number>()
  for (const pos of map.map) {
    if (seen.has(pos)) continue
    seen.add(pos)
    const r = map.findCell(pos)
    cells.push({
      node: table.nodeAt(pos)!,
      top: r.top,
      left: r.left,
      rowspan: r.bottom - r.top,
      colspan: r.right - r.left,
    })
  }
  const rows: PmNode[] = []
  table.forEach((row) => rows.push(row))
  return { map, cells, rows }
}

function buildTable(
  table: PmNode,
  rows: PmNode[],
  cells: GridCell[],
  attrs: Record<string, unknown> = table.attrs,
): PmNode {
  const byRow: GridCell[][] = rows.map(() => [])
  for (const c of cells) byRow[c.top]?.push(c)
  return table.type.create(
    attrs,
    rows.map((row, i) =>
      row.type.create(
        row.attrs,
        byRow[i]
          .sort((a, b) => a.left - b.left)
          .map((c) =>
            c.node.type.create(
              { ...c.node.attrs, colspan: c.colspan, rowspan: c.rowspan },
              c.node.content,
            ),
          ),
      ),
    ),
  )
}

function blankCellContent(schema: Schema, like: PmNode): Fragment | PmNode {
  const first = like.firstChild
  const attrs =
    first?.type.name === 'docParagraph' ? { ...first.attrs, docxIndex: null } : { docxIndex: null }
  return schema.nodes.docParagraph.create(attrs)
}

function cellWidths(cell: GridCell): number[] | null {
  const w = cell.node.attrs.colwidth as number[] | null
  return Array.isArray(w) && w.length === cell.colspan && w.every((v) => v > 0) ? w : null
}

const blankRowAttrs = (row: PmNode): Record<string, unknown> => ({
  ...row.attrs,
  heightTwips: null,
  heightRule: null,
  repeatHeader: false,
  repeatHeaderEdited: false,

  cantSplitEdited: true,
  rawTrPr: null,
  rowRevision: null,
})

export function splitGridCell(
  table: PmNode,
  at: { row: number; col: number },
  rowsN: number,
  colsN: number,
): { table: PmNode; focus: { top: number; left: number } } | null {
  const R = clamp(rowsN, 1, 50)
  const C = clamp(colsN, 1, 50)
  const g = gridOf(table)
  const T = g.cells.find(
    (c) =>
      c.top <= at.row &&
      at.row < c.top + c.rowspan &&
      c.left <= at.col &&
      at.col < c.left + c.colspan,
  )
  if (!T || T.node.attrs.gridGap || (R === 1 && C === 1)) return null
  const { colspan: cs, rowspan: rs } = T

  const extraCols = Math.max(0, C - cs)
  const k = extraCols > 0 ? partition(C, cs) : Array.from({ length: cs }, () => 1)
  const prefix = (i: number) => k.slice(0, i).reduce((a, b) => a + b, 0)
  const newCol = (x: number) =>
    x <= T.left ? x : x < T.left + cs ? T.left + prefix(x - T.left) : x + extraCols
  const remapWidths = (cell: GridCell): number[] | null => {
    const w = cellWidths(cell)
    if (!w) return null
    const out: number[] = []
    for (let x = cell.left; x < cell.left + cell.colspan; x++) {
      const inSpan = x >= T.left && x < T.left + cs
      const kk = inSpan ? k[x - T.left] : 1
      for (let j = 0; j < kk; j++) out.push(w[x - cell.left] / kk)
    }
    return out
  }
  const placed: GridCell[] = g.cells
    .filter((c) => c !== T)
    .map((c) => {
      const left = newCol(c.left)
      const colspan = newCol(c.left + c.colspan) - left
      const colwidth = remapWidths(c)
      const node =
        colwidth || c.node.attrs.colwidth
          ? c.node.type.create({ ...c.node.attrs, colwidth }, c.node.content)
          : c.node
      return { ...c, node, left, colspan }
    })

  const extraRows = Math.max(0, R - rs)
  const insertAt = T.top + rs
  const rows = [...g.rows]
  for (let i = 0; i < extraRows; i++) {
    const template = g.rows[insertAt - 1]
    rows.splice(insertAt, 0, template.type.create(blankRowAttrs(template)))
  }
  for (const c of placed) {
    if (c.top >= insertAt) c.top += extraRows
    else if (c.top + c.rowspan >= insertAt) c.rowspan += extraRows
  }

  const spans = partition(Math.max(cs, C), C)
  const heights = partition(Math.max(rs, R), R)
  const tW = cellWidths(T)
  const regionWidths = tW
    ? k.flatMap((kk, i) => Array.from({ length: kk }, () => tW[i] / kk))
    : null
  const blank = blankCellContent(table.type.schema, T.node)
  let top = T.top
  for (let ri = 0; ri < R; ri++) {
    let left = T.left
    let cursor = 0
    for (let ci = 0; ci < C; ci++) {
      const span = spans[ci]
      const colwidth = regionWidths ? regionWidths.slice(cursor, cursor + span) : null
      const node = T.node.type.create(
        { ...T.node.attrs, colwidth },
        ri === 0 && ci === 0 ? T.node.content : blank,
      )
      placed.push({ node, top, left, rowspan: heights[ri], colspan: span })
      left += span
      cursor += span
    }
    top += heights[ri]
  }

  const attrs = { ...table.attrs }
  const pct = table.attrs.colWidthsPct as number[] | null
  if (pct && pct.length === g.map.width) {
    attrs.colWidthsPct = pct.flatMap((p, x) =>
      x >= T.left && x < T.left + cs
        ? Array.from({ length: k[x - T.left] }, () => p / k[x - T.left])
        : [p],
    )
  }
  return { table: buildTable(table, rows, placed, attrs), focus: { top: T.top, left: T.left } }
}

function caretIntoCell(
  tr: Transaction,
  tablePos: number,
  table: PmNode,
  top: number,
  left: number,
) {
  const map = TableMap.get(table)
  const pos = tablePos + 1 + map.map[top * map.width + left]
  tr.setSelection(TextSelection.near(tr.doc.resolve(pos + 1)))
}

export function splitCellsInto(rows: number, cols: number, mergeFirst: boolean): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const rect = selectedRect(state)
    const tablePos = rect.tableStart - 1
    let tr = state.tr

    const sel = state.selection
    if (mergeFirst && sel instanceof CellSelection && sel.ranges.length > 1) {
      const captured: { tr?: Transaction } = {}
      if (!mergeCells(state, (t) => (captured.tr = t)) || !captured.tr) return false
      tr = captured.tr
    }
    const table = tr.doc.nodeAt(tablePos)
    if (!table) return false

    const targets: Array<{ row: number; col: number }> = []
    if (sel instanceof CellSelection && !tr.docChanged) {
      const map = TableMap.get(table)
      const seen = new Set<number>()
      for (let r = rect.top; r < rect.bottom; r++) {
        for (let c = rect.left; c < rect.right; c++) {
          const pos = map.map[r * map.width + c]
          if (seen.has(pos)) continue
          seen.add(pos)
          const cellRect = map.findCell(pos)
          targets.push({ row: cellRect.top, col: cellRect.left })
        }
      }
      targets.sort((a, b) => b.row - a.row || b.col - a.col)
    } else {
      targets.push({ row: rect.top, col: rect.left })
    }
    let current = table
    let focus: { top: number; left: number } | null = null
    for (const target of targets) {
      const result = splitGridCell(current, target, rows, cols)
      if (!result) continue
      current = result.table
      focus = result.focus
    }
    if (!focus || current === table) return false
    tr.replaceWith(tablePos, tablePos + table.nodeSize, current)
    caretIntoCell(tr, tablePos, current, focus.top, focus.left)
    dispatch?.(tr.scrollIntoView())
    return true
  }
}

export function splitTableAtSelection(): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const rect = selectedRect(state)
    const row = rect.top
    if (row <= 0) return false
    const { table } = rect
    const tablePos = rect.tableStart - 1
    const g = gridOf(table)
    const schema = table.type.schema
    const upper: GridCell[] = []
    const lower: GridCell[] = []
    for (const c of g.cells) {
      const bottom = c.top + c.rowspan
      if (bottom <= row) upper.push(c)
      else if (c.top >= row) lower.push({ ...c, top: c.top - row })
      else {

        upper.push({ ...c, rowspan: row - c.top })
        lower.push({
          node: c.node.type.create(c.node.attrs, blankCellContent(schema, c.node)),
          top: 0,
          left: c.left,
          rowspan: bottom - row,
          colspan: c.colspan,
        })
      }
    }
    const upperTable = buildTable(table, g.rows.slice(0, row), upper)

    const lowerTable = buildTable(table, g.rows.slice(row), lower, {
      ...table.attrs,
      docxIndex: null,
      sdtShell: null,
      blockRevision: null,
      originalStructure: null,
      originalFormatting: null,
      tblCaption: null,
      tblDescription: null,
      tblAltEdited: false,
    })
    const gap = schema.nodes.docParagraph.create()
    const tr = state.tr.replaceWith(tablePos, tablePos + table.nodeSize, [
      upperTable,
      gap,
      lowerTable,
    ])
    caretIntoCell(tr, tablePos + upperTable.nodeSize + gap.nodeSize, lowerTable, 0, 0)
    dispatch?.(tr.scrollIntoView())
    return true
  }
}

function rowRange(rect: ReturnType<typeof selectedRect>): [number, number] {
  return rect.bottom - rect.top > 1 ? [rect.top, rect.bottom] : [0, rect.map.height]
}

function zoomOf(view: EditorView): number {
  const zoomEl = view.dom.closest('.doc-zoom') as HTMLElement | null
  return zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
}

export function distributeRowsEvenly(view: EditorView): boolean {
  const { state } = view
  if (!isInTable(state)) return false
  const rect = selectedRect(state)
  const [from, to] = rowRange(rect)
  const offsets: number[] = []
  rect.table.forEach((_row, offset) => offsets.push(rect.tableStart + offset))
  const zoom = zoomOf(view)
  const heights: number[] = []
  for (let i = from; i < to; i++) {
    const dom = view.nodeDOM(offsets[i])
    if (dom instanceof HTMLElement) heights.push(dom.getBoundingClientRect().height / zoom)
  }
  const avgPx = heights.reduce((a, b) => a + b, 0) / Math.max(1, heights.length)
  if (!(avgPx > 0)) return false
  const twips = Math.round(avgPx * 15)
  let tr = state.tr
  for (let i = from; i < to; i++) {
    const row = rect.table.child(i)
    tr = tr.setNodeMarkup(offsets[i], undefined, {
      ...row.attrs,
      heightTwips: twips,
      heightRule: 'atLeast',
    })
  }
  view.dispatch(tr)
  return true
}

export function insertRowsOrColumns(
  count: number,
  where: 'above' | 'below' | 'left' | 'right',
  maxWidthPx: number,
): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const rect = selectedRect(state)
    const tablePos = rect.tableStart - 1
    const tr = state.tr
    const n = clamp(count, 1, 100)
    if (where === 'above' || where === 'below') {
      const at = where === 'above' ? rect.top : rect.bottom
      const refIndex = where === 'above' ? rect.top : rect.bottom - 1
      const ref = rect.table.child(refIndex)
      try {
        for (let i = 0; i < n; i++) insertRowAt(tr, tablePos, at)
      } catch {

        return false
      }

      copyCellFormatting(
        tr,
        tablePos,
        (r) => r.top >= at && r.top < at + n && r.bottom === r.top + 1,
        (r) => [where === 'above' ? at + n : at - 1, r.left],
      )
      const table = tr.doc.nodeAt(tablePos)!
      let rowPos = tablePos + 1
      table.forEach((row, offset, index) => {
        if (index < at || index >= at + n) return
        rowPos = tablePos + 1 + offset
        tr.setNodeMarkup(rowPos, undefined, {
          ...row.attrs,
          heightTwips: ref.attrs.heightTwips,
          heightRule: ref.attrs.heightRule,
          cantSplit: ref.attrs.cantSplit,
          cantSplitEdited: !!ref.attrs.cantSplit,
        })
      })
      dispatch?.(tr)
      return true
    }
    const at = where === 'left' ? rect.left : rect.right
    const ref = where === 'left' ? rect.left : rect.right - 1
    const widths = columnWidthsPx(rect.table, rect.map)
    const pct = pctOf(rect.table, rect.map, widths)
    const newWidths = widths ? [...widths] : null
    const newPct = [...pct]
    for (let i = 0; i < n; i++) {
      insertColumnAt(tr, tablePos, at + i)
      newWidths?.splice(at + i, 0, widths![ref])
      newPct.splice(at + i, 0, pct[ref])
    }
    copyCellFormatting(
      tr,
      tablePos,
      (r) => r.left >= at && r.left < at + n && r.right === r.left + 1,
      (r) => [r.top, where === 'left' ? at + n : at - 1],
    )
    const total = newWidths?.reduce((sum, w) => sum + w, 0) ?? 0

    const fitted =
      newWidths && total > maxWidthPx ? newWidths.map((w) => (w * maxWidthPx) / total) : newWidths
    reflowColumns(tr, tablePos, fitted, newPct)
    const track = activeTracking(state)
    if (track) recordColumnInsert(tr, tablePos, at, at + n, track.author)
    dispatch?.(tr)
    return true
  }
}

export const deleteTableColumn: Command = (state, dispatch) => {
  if (!isInTable(state)) return false
  const rect = selectedRect(state)
  const tablePos = rect.tableStart - 1
  const track = activeTracking(state)
  const recorded = track && recordColumnDelete(state, tablePos, rect.left, rect.right, track.author)
  if (recorded) {
    dispatch?.(recorded)
    return true
  }
  const widths = columnWidthsPx(rect.table, rect.map)
  const pct = pctOf(rect.table, rect.map, widths)
  const captured: { tr?: Transaction } = {}
  if (!deleteColumn(state, (t) => (captured.tr = t)) || !captured.tr) return false
  const tr = captured.tr
  if (!tr.doc.nodeAt(tablePos)) return false

  const keep = (col: number) => col < rect.left || col >= rect.right
  reflowColumns(
    tr,
    tablePos,
    widths ? widths.filter((_, col) => keep(col)) : null,
    pct.filter((_, col) => keep(col)),
  )
  dispatch?.(tr)
  return true
}

export type DeleteCellsMode = 'shiftLeft' | 'shiftUp' | 'row' | 'column'

export function canShiftCells(state: EditorState): boolean {
  if (!isInTable(state)) return false
  const rect = selectedRect(state)
  return gridOf(rect.table).cells.every((c) => c.colspan === 1 && c.rowspan === 1)
}

export function deleteCells(mode: DeleteCellsMode): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    if (mode === 'row') return deleteRow(state, dispatch)
    if (mode === 'column') return deleteTableColumn(state, dispatch)
    if (!canShiftCells(state)) return false
    const rect = selectedRect(state)
    const { table } = rect
    const tablePos = rect.tableStart - 1
    const g = gridOf(table)
    const schema = table.type.schema
    const doomed = new Set<GridCell>()
    for (const c of g.cells) {
      if (c.top >= rect.top && c.top < rect.bottom && c.left >= rect.left && c.left < rect.right)
        doomed.add(c)
    }
    if (doomed.size === 0) return false
    const width = rect.right - rect.left
    const height = rect.bottom - rect.top
    const placed: GridCell[] = []
    if (mode === 'shiftLeft') {

      for (const c of g.cells) {
        if (doomed.has(c)) continue
        const inRows = c.top >= rect.top && c.top < rect.bottom
        placed.push(inRows && c.left >= rect.right ? { ...c, left: c.left - width } : c)
      }
      for (let r = rect.top; r < rect.bottom; r++) {
        for (let i = 0; i < width; i++) {
          const gone = [...doomed].find((c) => c.top === r && c.left === rect.left + i)!
          placed.push({
            node: gone.node.type.create(
              { ...gone.node.attrs, gridGap: true, fill: null, borders: null },
              blankCellContent(schema, gone.node),
            ),
            top: r,
            left: g.map.width - width + i,
            rowspan: 1,
            colspan: 1,
          })
        }
      }
    } else {
      for (const c of g.cells) {
        if (doomed.has(c)) continue
        const inCols = c.left >= rect.left && c.left < rect.right
        placed.push(inCols && c.top >= rect.bottom ? { ...c, top: c.top - height } : c)
      }
      for (let col = rect.left; col < rect.right; col++) {
        for (let i = 0; i < height; i++) {
          const last = g.cells.find((c) => c.left === col && c.top === g.map.height - 1)!
          placed.push({
            node: last.node.type.create(last.node.attrs, blankCellContent(schema, last.node)),
            top: g.map.height - height + i,
            left: col,
            rowspan: 1,
            colspan: 1,
          })
        }
      }
    }

    const liveRows = new Set(placed.filter((c) => !c.node.attrs.gridGap).map((c) => c.top))
    if (liveRows.size === 0) {
      dispatch?.(
        state.tr.replaceWith(
          tablePos,
          tablePos + table.nodeSize,
          schema.nodes.docParagraph.create(),
        ),
      )
      return true
    }
    const keep = g.rows.map((_, i) => i).filter((i) => liveRows.has(i))
    const rowIndex = new Map(keep.map((from, to) => [from, to]))
    const kept = placed
      .filter((c) => liveRows.has(c.top))
      .map((c) => ({ ...c, top: rowIndex.get(c.top)! }))
    const next = buildTable(
      table,
      keep.map((i) => g.rows[i]),
      kept,
    )
    const tr = state.tr.replaceWith(tablePos, tablePos + table.nodeSize, next)
    caretIntoCell(
      tr,
      tablePos,
      next,
      Math.min(rect.top, keep.length - 1),
      Math.min(rect.left, g.map.width - 1),
    )
    dispatch?.(tr)
    return true
  }
}

function selectedCells(state: EditorState): Array<[number, PmNode]> {
  const rect = selectedRect(state)
  const out: Array<[number, PmNode]> = []
  const seen = new Set<number>()
  for (let row = rect.top; row < rect.bottom; row++) {
    for (let col = rect.left; col < rect.right; col++) {
      const cellPos = rect.map.map[row * rect.map.width + col]
      if (seen.has(cellPos)) continue
      seen.add(cellPos)
      const node = state.doc.nodeAt(rect.tableStart + cellPos)
      if (node && !node.attrs.gridGap) out.push([rect.tableStart + cellPos, node])
    }
  }
  return out
}

export type CellVAlign = 'top' | 'center' | 'bottom'
export type CellHAlign = 'left' | 'center' | 'right'

export function setCellAlignment(v: CellVAlign, h: CellHAlign): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    let tr = state.tr
    for (const [pos, cell] of selectedCells(state)) {
      tr = tr.setNodeMarkup(pos, undefined, { ...cell.attrs, vAlign: v === 'top' ? null : v })
      cell.forEach((child, offset) => {
        if (child.type.name !== 'docParagraph' && child.type.name !== 'docListItem') return
        tr = tr.setNodeMarkup(pos + 1 + offset, undefined, {
          ...child.attrs,
          align: alignAttrFor(h, effectiveBidi(child.attrs)),
        })
      })
    }
    dispatch?.(tr)
    return true
  }
}

export type CellTextDirection = 'lrTb' | 'tbRl' | 'btLr'

export function setCellTextDirection(dir: CellTextDirection): Command {
  return setCellProps({ textDirection: dir === 'lrTb' ? null : dir })
}

export function setCellProps(patch: Record<string, unknown>): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    let tr = state.tr
    for (const [pos, cell] of selectedCells(state)) {
      tr = tr.setNodeMarkup(pos, undefined, { ...cell.attrs, ...patch, tcPrEdited: true })
    }
    dispatch?.(tr)
    return true
  }
}

export function setRowProps(patch: Record<string, unknown>): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const rect = selectedRect(state)
    let tr = state.tr
    rect.table.forEach((row, offset, index) => {
      if (index < rect.top || index >= rect.bottom) return
      tr = tr.setNodeMarkup(rect.tableStart + offset, undefined, { ...row.attrs, ...patch })
    })
    dispatch?.(tr)
    return true
  }
}

export function moveCaretInTable(dRow: number, dCol: number): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const rect = selectedRect(state)
    const row = rect.top + dRow
    const col = rect.left + dCol
    if (row < 0 || row >= rect.map.height || col < 0 || col >= rect.map.width) return false
    const tr = state.tr
    caretIntoCell(tr, rect.tableStart - 1, rect.table, row, col)
    dispatch?.(tr)
    return true
  }
}

export function inTableOrSelected(state: EditorState): boolean {
  const sel = state.selection
  return isInTable(state) || (sel instanceof NodeSelection && sel.node.type.name === 'docTable')
}

export function tableCellsSelection(state: EditorState): CellSelection | null {
  const sel = state.selection
  if (!(sel instanceof NodeSelection) || sel.node.type.name !== 'docTable') return null
  const map = TableMap.get(sel.node)
  const start = sel.from + 1
  return CellSelection.create(state.doc, start + map.map[0], start + map.map[map.map.length - 1])
}

export function enterSelectedTable(
  state: EditorState,
  dispatch?: (tr: Transaction) => void,
): boolean {
  if (isInTable(state)) return true
  const cells = tableCellsSelection(state)
  if (!cells) return false
  dispatch?.(state.tr.setSelection(cells))
  return true
}

export function ensureCaretInTable(
  state: EditorState,
  dispatch?: (tr: Transaction) => void,
): boolean {
  if (isInTable(state)) return true
  const sel = state.selection
  if (sel instanceof NodeSelection && sel.node.type.name === 'docTable') {
    dispatch?.(state.tr.setSelection(TextSelection.near(state.doc.resolve(sel.from + 1))))
    return true
  }
  return false
}

export type TableSelectKind = 'cell' | 'row' | 'column' | 'table'

export function selectTablePart(kind: TableSelectKind): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false
    const rect = selectedRect(state)
    if (kind === 'table') {
      dispatch?.(state.tr.setSelection(NodeSelection.create(state.doc, rect.tableStart - 1)))
      return true
    }
    const $cell = state.doc.resolve(
      rect.tableStart + rect.map.map[rect.top * rect.map.width + rect.left],
    )
    const selection =
      kind === 'row'
        ? CellSelection.rowSelection($cell)
        : kind === 'column'
          ? CellSelection.colSelection($cell)
          : new CellSelection($cell)
    dispatch?.(state.tr.setSelection(selection))
    return true
  }
}

export function editableOrToast(editor: { isEditable: boolean }): boolean {
  if (editor.isEditable) return true
  showToast(t('ribbonReadOnlyEdit'), 'error')
  return false
}
