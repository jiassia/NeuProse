import { HF_PAGE_MARK, type FurnitureHf } from '../analyze/furniture'
import type { Span, TableBlock, TableCellBlock, TextBlock, IrPage } from '../ir'
import { blockRuns } from '../rebuild-pptx/text'
import { parseCellValue } from './numbers'
import { splitBandRows } from './rowsplit'
import {
  buildXlsxPackage,
  cellRef,
  normalizeSheetSpec,
  MAX_XLSX_ROW_HEIGHT_PT,
  StylePool,
  type AlignmentSpec,
  type BorderEdges,
  type CellStyleSpec,
  type FontSpec,
  type SheetCell,
  type SheetSpec,
} from './workbook'

export function ptToColumnChars(pt: number): number {
  return Math.max(2, (pt * (4 / 3) - 5) / 7)
}

const MAX_ROW_HEIGHT_PT = MAX_XLSX_ROW_HEIGHT_PT

export function flattenBlockText(block: TextBlock): string {
  let text = blockRuns(block, 1)
    .map((r) => r.text)
    .join('')
  if (block.list?.marker !== undefined && text !== '') {
    text = `${block.list.marker.trimEnd()} ${text}`
  }
  if (block.tocEntry && text !== '') text = `${text}\t${block.tocEntry.pageNumber}`
  return text
}

function dominantFont(blocks: TextBlock[]): FontSpec | undefined {
  const weights = new Map<string, { font: FontSpec; chars: number }>()
  for (const block of blocks) {
    for (const line of block.lines) {
      for (const span of line.spans) {
        if (span.invisible || span.text === '') continue
        const font = fontOfSpan(span)
        const key = JSON.stringify(font)
        const entry = weights.get(key)
        if (entry) entry.chars += span.text.length
        else weights.set(key, { font, chars: span.text.length })
      }
    }
  }
  let best: { font: FontSpec; chars: number } | undefined
  for (const entry of weights.values()) {
    if (!best || entry.chars > best.chars) best = entry
  }
  return best?.font
}

function fontOfSpan(span: Span): FontSpec {
  const font: FontSpec = {}
  if (span.bold) font.bold = true
  if (span.italic) font.italic = true
  if (span.color && span.color !== '000000') font.color = span.color
  if (span.fontSize > 0) font.sizePt = Math.round(span.fontSize * 2) / 2
  if (span.fontFamily) font.name = span.fontFamily
  return font
}

function colStarts(row: TableCellBlock[]): number[] {
  const starts: number[] = []
  let col = 0
  for (const cell of row) {
    starts.push(col)
    col += Math.max(1, cell.gridSpan)
  }
  return starts
}

function rowSpanOf(block: TableBlock, rowIdx: number, colStart: number): number {
  let span = 1
  for (let r = rowIdx + 1; r < block.rows.length; r++) {
    const row = block.rows[r]!
    const starts = colStarts(row)
    const idx = starts.indexOf(colStart)
    if (idx < 0 || row[idx]!.vMerge !== 'continue') break
    span++
  }
  return span
}

function tableRowHeightsPt(block: TableBlock): number[] {
  const tops: number[] = []
  for (const [r, row] of block.rows.entries()) {
    const anchor = row.find((c) => c.vMerge !== 'continue') ?? row[0]
    tops.push(anchor ? anchor.box.y1 : block.box.y1 - r)
  }
  const heights: number[] = []
  for (let r = 0; r < tops.length; r++) {
    const bottom = r + 1 < tops.length ? tops[r + 1]! : block.box.y0
    heights.push(Math.max(1, tops[r]! - bottom))
  }
  return heights
}

const totalColumns = (block: TableBlock): number => block.colWidthsPt.length

function tableBounds(block: TableBlock): number[] {
  const bounds: number[] = [block.box.x0]
  for (const w of block.colWidthsPt) bounds.push(bounds[bounds.length - 1]! + w)
  return bounds
}

const RUN_GEOM_TOL_PT = 2

const RUN_HEADER_MIN_CELLS = 2

const tableCellText = (cell: TableCellBlock): string => cell.blocks.map(flattenBlockText).join('\n')

const headerTexts = (t: TableBlock): string[] =>
  (t.rows[0] ?? []).map((c) => tableCellText(c).replace(/\s+/g, ' ').trim())

const firstTableOf = (page: IrPage): TableBlock | undefined =>
  page.blocks.find((b): b is TableBlock => b.kind === 'table')

const lastTableOf = (page: IrPage): TableBlock | undefined => {
  for (let i = page.blocks.length - 1; i >= 0; i--) {
    const b = page.blocks[i]!
    if (b.kind === 'table') return b
  }
  return undefined
}

function tableContinues(a: TableBlock, b: TableBlock): boolean {
  if (a.colWidthsPt.length !== b.colWidthsPt.length) return false
  if (Math.abs(a.box.x0 - b.box.x0) > RUN_GEOM_TOL_PT) return false
  if (Math.abs(a.box.x1 - b.box.x1) > RUN_GEOM_TOL_PT) return false
  for (let i = 0; i < a.colWidthsPt.length; i++) {
    if (Math.abs(a.colWidthsPt[i]! - b.colWidthsPt[i]!) > RUN_GEOM_TOL_PT) return false
  }
  const ha = headerTexts(a)
  const hb = headerTexts(b)
  if (ha.filter((t) => t !== '').length < RUN_HEADER_MIN_CELLS) return false
  return ha.length === hb.length && ha.every((t, i) => t === hb[i])
}

export function planPageGroups(pages: IrPage[]): number[][] {
  const groups: number[][] = []
  for (let i = 0; i < pages.length; i++) {
    const page = pages[i]!
    const prev = i > 0 ? pages[i - 1] : undefined
    const group = groups[groups.length - 1]
    if (group && prev && !prev.scanned && !prev.degraded && !page.scanned && !page.degraded) {
      const a = lastTableOf(prev)
      const b = firstTableOf(page)
      if (a && b && tableContinues(a, b)) {
        group.push(i)
        continue
      }
    }
    groups.push([i])
  }
  return groups
}

interface SheetBuilder {
  cells: SheetCell[]
  merges: string[]
  rowHeightsPt: Map<number, number>

  colWidthsPt: number[]
  row: number

  slots: number[]
}

const SLOT_TOL_PT = 1.5

function planColumnSlots(
  pages: readonly IrPage[],
  boundsFor?: Map<TableBlock, number[]>,
): number[] {
  const xs: number[] = []
  for (const page of pages) {
    for (const block of page.blocks) {
      if (block.kind === 'image') continue
      if (block.kind === 'table') {
        xs.push(...(boundsFor?.get(block) ?? tableBounds(block)))
      } else {
        xs.push(block.box.x0)
      }
    }
    for (const note of page.footnotes ?? []) {
      for (const block of note.blocks) xs.push(block.box.x0)
    }
  }
  xs.sort((a, b) => a - b)
  const slots: number[] = []
  for (const x of xs) {
    const last = slots[slots.length - 1]
    if (last === undefined || x - last > SLOT_TOL_PT) slots.push(x)
  }
  return slots
}

function slotOf(slots: number[], x: number): number {
  let best = 0
  let bestDist = Infinity
  for (const [i, s] of slots.entries()) {
    const d = Math.abs(s - x)
    if (d < bestDist) {
      bestDist = d
      best = i
    }
  }
  return best
}

function cellBorder(
  block: TableBlock,
  colStart: number,
  span: number,
  softEdges?: { left?: boolean; right?: boolean; top?: boolean; bottom?: boolean },
): BorderEdges | undefined {
  if (block.confidence === undefined) {
    const color = block.borderColor ?? '000000'
    const edges: BorderEdges = { top: color, right: color, bottom: color, left: color }

    if (softEdges?.left) delete edges.left
    if (softEdges?.right) delete edges.right
    if (softEdges?.top) delete edges.top
    if (softEdges?.bottom) delete edges.bottom
    return edges
  }
  if (block.sepRule) {
    const color = block.borderColor ?? '000000'
    const edges: BorderEdges = {}
    if (colStart > 0) edges.left = color
    if (colStart + span < totalColumns(block)) edges.right = color
    return edges.left || edges.right ? edges : undefined
  }
  return undefined
}

function emitTable(
  sheet: SheetBuilder,
  styles: StylePool,
  block: TableBlock,
  dropHeaderRow = false,
  boundsOverride?: number[],
): void {
  const startRow = sheet.row
  const heights = tableRowHeightsPt(block)

  const bounds = boundsOverride ?? tableBounds(block)
  const sheetColOf = (gridCol: number): number => slotOf(sheet.slots, bounds[gridCol]!)
  for (const [i, w] of block.colWidthsPt.entries()) {
    const sc = sheetColOf(i)
    sheet.colWidthsPt[sc] = Math.max(sheet.colWidthsPt[sc] ?? 0, w)
  }

  const skip = dropHeaderRow ? 1 : 0
  for (const [r, row] of block.rows.entries()) {
    if (r < skip) continue
    const sheetRow = startRow + r - skip
    const height = heights[r]
    if (height !== undefined) {
      sheet.rowHeightsPt.set(sheetRow, Math.min(MAX_ROW_HEIGHT_PT, height))
    }
    const starts = colStarts(row)
    for (const [i, cell] of row.entries()) {
      const colStart = starts[i]!
      const span = Math.max(1, cell.gridSpan)
      const border = cellBorder(block, colStart, span, cell.softEdges)
      const sheetCol = sheetColOf(colStart)

      const sheetColEnd = Math.max(sheetCol, sheetColOf(colStart + span) - 1)
      const sheetSpan = sheetColEnd - sheetCol + 1

      if (cell.vMerge === 'continue') {

        emitCoveredCells(sheet, styles, sheetRow, sheetCol, sheetSpan, cell.fill, border)
        continue
      }

      const rowSpan = cell.vMerge === 'restart' ? rowSpanOf(block, r, colStart) : 1
      if (sheetSpan > 1 || rowSpan > 1) {
        sheet.merges.push(
          `${cellRef(sheetRow, sheetCol)}:${cellRef(sheetRow + rowSpan - 1, sheetColEnd)}`,
        )
      }

      const text = cell.blocks.map(flattenBlockText).join('\n')
      const parsed = parseCellValue(text)
      const align: AlignmentSpec = { vertical: cell.vAlign ?? 'top' }
      if (text.includes('\n')) align.wrapText = true
      if (parsed.kind === 'text') {
        const blockAlign = cell.blocks[0]?.align
        if (blockAlign === 'center' || blockAlign === 'right') align.horizontal = blockAlign
      }
      const style: CellStyleSpec = { align }
      const font = dominantFont(cell.blocks)
      if (font && Object.keys(font).length > 0) style.font = font
      if (cell.fill) style.fill = cell.fill
      if (border) style.border = border
      if (parsed.kind === 'number' && parsed.numFmt !== 'General') style.numFmt = parsed.numFmt

      const spec: SheetCell = { row: sheetRow, col: sheetCol, styleId: styles.cellXf(style) }
      if (text !== '') {
        spec.value =
          parsed.kind === 'number'
            ? { kind: 'number', value: parsed.value }
            : { kind: 'text', text }
      }
      sheet.cells.push(spec)

      emitCoveredCells(sheet, styles, sheetRow, sheetCol + 1, sheetSpan - 1, cell.fill, border)
    }
  }
  sheet.row = startRow + block.rows.length - skip
}

function emitCoveredCells(
  sheet: SheetBuilder,
  styles: StylePool,
  row: number,
  colStart: number,
  count: number,
  fill: string | undefined,
  border: BorderEdges | undefined,
): void {
  for (let c = 0; c < count; c++) {
    const style: CellStyleSpec = {}
    if (fill) style.fill = fill
    if (border) style.border = border
    sheet.cells.push({ row, col: colStart + c, styleId: styles.cellXf(style) })
  }
}

function emitTextRow(sheet: SheetBuilder, styles: StylePool, block: TextBlock): void {
  const text = flattenBlockText(block)
  if (text.trim() === '') return
  const parsed = parseCellValue(text)
  const style: CellStyleSpec = {}
  const font = dominantFont([block])
  if (font && Object.keys(font).length > 0) style.font = font
  if (text.includes('\n')) style.align = { wrapText: true }
  if (parsed.kind === 'number' && parsed.numFmt !== 'General') style.numFmt = parsed.numFmt
  const col = slotOf(sheet.slots, block.box.x0)
  const spec: SheetCell = { row: sheet.row, col, styleId: styles.cellXf(style) }
  spec.value =
    parsed.kind === 'number' ? { kind: 'number', value: parsed.value } : { kind: 'text', text }
  sheet.cells.push(spec)
  sheet.row += 1
}

function emitGroup(groupPages: readonly IrPage[], styles: StylePool): SheetSpec {
  const first = groupPages[0]!
  const last = groupPages[groupPages.length - 1]!
  const name =
    groupPages.length === 1
      ? `Page ${first.index + 1}`
      : `Pages ${first.index + 1}-${last.index + 1}`

  const runBounds = new Map<TableBlock, number[]>()
  for (let pi = 1; pi < groupPages.length; pi++) {
    const prevLast = lastTableOf(groupPages[pi - 1]!)
    const t = firstTableOf(groupPages[pi]!)
    if (prevLast && t) runBounds.set(t, runBounds.get(prevLast) ?? tableBounds(prevLast))
  }
  const sheet: SheetBuilder = {
    cells: [],
    merges: [],
    rowHeightsPt: new Map(),
    colWidthsPt: [],
    row: 0,
    slots: planColumnSlots(groupPages, runBounds),
  }

  if (first.scanned || first.degraded) {
    const kind = first.scanned
      ? 'scanned page'
      : `degraded page (${first.degradedReason ?? 'unknown'})`
    sheet.cells.push({
      row: 0,
      col: 0,
      styleId: 0,
      value: {
        kind: 'text',
        text: `Page ${first.index + 1}: ${kind} — not convertible to cells`,
      },
    })
    return { name, cells: sheet.cells }
  }

  let lastWasTable = false
  for (const [pi, page] of groupPages.entries()) {

    const continuation = pi > 0 ? firstTableOf(page) : undefined
    for (const block of page.blocks) {
      if (block.kind === 'image') continue
      if (block.kind === 'table') {
        if (block === continuation) {
          emitTable(sheet, styles, splitBandRows(block), true, runBounds.get(block))
        } else {

          if (lastWasTable) sheet.row += 1
          emitTable(sheet, styles, splitBandRows(block))
        }
        lastWasTable = true
      } else {
        emitTextRow(sheet, styles, block)
        lastWasTable = false
      }
    }
    for (const note of page.footnotes ?? []) {
      for (const block of note.blocks) emitTextRow(sheet, styles, block)
    }
  }

  const spec: SheetSpec = { name, cells: sheet.cells }
  if (sheet.merges.length > 0) spec.merges = sheet.merges
  if (sheet.rowHeightsPt.size > 0) spec.rowHeightsPt = sheet.rowHeightsPt
  if (sheet.colWidthsPt.length > 0) {
    spec.colWidths = sheet.colWidthsPt.map((w) => (w > 0 ? ptToColumnChars(w) : undefined))
  }
  return spec
}

export interface RebuildXlsxResult {
  xlsx: Uint8Array

  warnings: string[]

  sheets: SheetSpec[]
}

const PAPER_SIZES: Array<[number, number, number]> = [
  [612, 792, 1],
  [612, 1008, 5],
  [842, 1191, 8],
  [595, 842, 9],
  [420, 595, 11],
  [516, 729, 13],
]
const PAPER_TOL_PT = 3

function paperOf(page: IrPage | undefined): {
  paperSize?: number
  orientation: 'portrait' | 'landscape'
} {
  if (!page) return { orientation: 'portrait' }
  const w = Math.min(page.widthPt, page.heightPt)
  const h = Math.max(page.widthPt, page.heightPt)
  const match = PAPER_SIZES.find(
    ([pw, ph]) => Math.abs(pw - w) <= PAPER_TOL_PT && Math.abs(ph - h) <= PAPER_TOL_PT,
  )
  return {
    ...(match ? { paperSize: match[2] } : {}),
    orientation: page.widthPt > page.heightPt ? 'landscape' : 'portrait',
  }
}

const hfLine = (hf: FurnitureHf): string =>
  hf.text.replaceAll('&', '&&').replaceAll(HF_PAGE_MARK, '&P')

function headerFooterOf(
  furnitureHf: readonly FurnitureHf[],
  pageWidthPt: number,
): SheetSpec['headerFooter'] {
  const bands = {
    top: { L: [] as string[], C: [] as string[], R: [] as string[] },
    bottom: { L: [] as string[], C: [] as string[], R: [] as string[] },
  }

  const ordered = [...furnitureHf].sort((a, b) =>
    a.band === 'top' ? a.edgeDistPt - b.edgeDistPt : b.edgeDistPt - a.edgeDistPt,
  )
  for (const hf of ordered) {
    const cx = (hf.x0 + hf.x1) / 2
    const sec = cx < pageWidthPt / 3 ? 'L' : cx > (2 * pageWidthPt) / 3 ? 'R' : 'C'
    bands[hf.band][sec].push(hfLine(hf))
  }
  const encode = (b: { L: string[]; C: string[]; R: string[] }): string =>
    (b.L.length ? `&L${b.L.join('\n')}` : '') +
    (b.C.length ? `&C${b.C.join('\n')}` : '') +
    (b.R.length ? `&R${b.R.join('\n')}` : '')
  const oddHeader = encode(bands.top)
  const oddFooter = encode(bands.bottom)
  if (!oddHeader && !oddFooter) return undefined
  return {
    ...(oddHeader ? { oddHeader } : {}),
    ...(oddFooter ? { oddFooter } : {}),
  }
}

export async function rebuildXlsx(
  pages: IrPage[],
  furnitureHf: readonly FurnitureHf[] = [],
): Promise<RebuildXlsxResult> {
  const styles = new StylePool()
  const groups = planPageGroups(pages)
  let sheets: SheetSpec[] = groups.map((g) =>
    emitGroup(
      g.map((i) => pages[i]!),
      styles,
    ),
  )

  if (sheets.length === 0) sheets.push({ name: 'Page 1', cells: [] })
  const pageWidthPt = pages[0]?.widthPt ?? 612
  const headerFooter = headerFooterOf(furnitureHf, pageWidthPt)

  const firstPageHf = headerFooterOf(
    furnitureHf.filter((hf) => hf.coversFirstPage),
    pageWidthPt,
  )
  if (headerFooter) {
    const trackedPageNo = furnitureHf.some((hf) => hf.pageNo)
    for (const [gi, sheet] of sheets.entries()) {
      const firstPage = groups[gi]?.[0] ?? 0
      const hf = firstPage === 0 ? firstPageHf : headerFooter
      if (!hf) continue
      sheet.headerFooter = hf

      sheet.pageSetup = {
        ...paperOf(pages[firstPage]),
        ...(trackedPageNo ? { firstPageNumber: firstPage + 1 } : {}),
      }
    }
  }

  const warnings: string[] = []
  sheets = sheets.map((sheet) => {
    const normalized = normalizeSheetSpec(sheet)
    warnings.push(...normalized.warnings.map((warning) => `${sheet.name}: ${warning}`))
    return normalized.sheet
  })

  const hasTable = pages.some((p) => p.blocks.some((b) => b.kind === 'table'))
  const hasOkPage = pages.some((p) => !p.scanned && !p.degraded)
  if (!hasTable && hasOkPage) warnings.push('no tables detected')

  const xlsx = await buildXlsxPackage(sheets, styles)
  return { xlsx, warnings, sheets }
}
