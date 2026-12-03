import type { CellBorders, SectionSettings } from '@neuprose/docx-engine'
import type { PmNode } from '../editor/convert'

export interface MergePageLayout {

  pageWidth: number
  pageHeight: number

  marginTop: number
  marginRight: number
  marginBottom: number
  marginLeft: number

  grid?: {
    columns: number
    rows: number

    gapX: number
    gapY: number
  }
}

export const TWIPS_PER_INCH = 1440

export const twipsOfInches = (inches: number): number => Math.round(inches * TWIPS_PER_INCH)

export const twipsOfMm = (mm: number): number => Math.round((mm * TWIPS_PER_INCH) / 25.4)

const TWIPS_PER_PX = 15

const BORDERLESS_CELLS: CellBorders = {
  top: { style: 'none' },
  left: { style: 'none' },
  bottom: { style: 'none' },
  right: { style: 'none' },
}

export const MAX_CUSTOM_GRID = 20

export function clampGridCount(value: number, fallback = 1): number {
  const count = Math.trunc(value)
  return Number.isFinite(count) ? Math.min(MAX_CUSTOM_GRID, Math.max(1, count)) : fallback
}

export const AVERY_5160: MergePageLayout = {
  pageWidth: twipsOfInches(8.5),
  pageHeight: twipsOfInches(11),
  marginTop: twipsOfInches(0.5),
  marginRight: twipsOfInches(0.1875),
  marginBottom: twipsOfInches(0.5),
  marginLeft: twipsOfInches(0.1875),
  grid: {
    columns: 3,
    rows: 10,
    gapX: twipsOfInches(0.125),
    gapY: 0,
  },
}

export const ENVELOPE_PRESETS = [
  { id: 'size10', width: twipsOfInches(9.5), height: twipsOfInches(4.125) },
  { id: 'dl', width: twipsOfMm(220), height: twipsOfMm(110) },
  { id: 'c5', width: twipsOfMm(229), height: twipsOfMm(162) },
  { id: 'c6', width: twipsOfMm(162), height: twipsOfMm(114) },
] as const

export type EnvelopePresetId = (typeof ENVELOPE_PRESETS)[number]['id']

export function envelopeLayout(id: EnvelopePresetId): MergePageLayout {
  const preset = ENVELOPE_PRESETS.find((entry) => entry.id === id) ?? ENVELOPE_PRESETS[0]!
  return {
    pageWidth: preset.width,
    pageHeight: preset.height,
    marginTop: TWIPS_PER_INCH / 2,
    marginRight: TWIPS_PER_INCH / 2,
    marginBottom: TWIPS_PER_INCH / 2,
    marginLeft: TWIPS_PER_INCH / 2,
  }
}

export function customGridLayout(
  paper: 'letter' | 'a4',
  columns: number,
  rows: number,
): MergePageLayout {
  const pageWidth = paper === 'a4' ? twipsOfMm(210) : twipsOfInches(8.5)
  const pageHeight = paper === 'a4' ? twipsOfMm(297) : twipsOfInches(11)
  return {
    pageWidth,
    pageHeight,
    marginTop: TWIPS_PER_INCH / 2,
    marginRight: TWIPS_PER_INCH / 2,
    marginBottom: TWIPS_PER_INCH / 2,
    marginLeft: TWIPS_PER_INCH / 2,
    grid: { columns: clampGridCount(columns), rows: clampGridCount(rows), gapX: 0, gapY: 0 },
  }
}

export function layoutSection(
  layout: MergePageLayout,
  base: SectionSettings | null,
): SectionSettings {
  return {
    ...(base ?? ({ pageBorder: false, orientation: 'portrait' } as SectionSettings)),
    pageWidth: layout.pageWidth,
    pageHeight: layout.pageHeight,
    orientation: layout.pageWidth > layout.pageHeight ? 'landscape' : 'portrait',
    marginTop: layout.marginTop,
    marginRight: layout.marginRight,
    marginBottom: layout.marginBottom,
    marginLeft: layout.marginLeft,
  }
}

export function labelCellSize(layout: MergePageLayout): { width: number; height: number } {
  const grid = layout.grid!
  const usableWidth =
    layout.pageWidth - layout.marginLeft - layout.marginRight - grid.gapX * (grid.columns - 1)
  const usableHeight =
    layout.pageHeight - layout.marginTop - layout.marginBottom - grid.gapY * (grid.rows - 1)
  return {
    width: Math.floor(usableWidth / grid.columns),
    height: Math.floor(usableHeight / grid.rows),
  }
}

export function emptyParagraph(): PmNode {
  return { type: 'docParagraph', content: [] }
}

export function cellContentOf(doc: PmNode): PmNode[] {
  const out: PmNode[] = []
  for (const block of doc.content ?? []) {
    if (block.type === 'docParagraph' || block.type === 'docListItem') out.push(block)
    else if (block.type === 'docHeading') out.push({ ...block, type: 'docParagraph' })
  }
  return out.length > 0 ? out : [emptyParagraph()]
}

export function unsupportedLabelBlocks(doc: PmNode): number {
  return (doc.content ?? []).filter(
    (block) =>
      block.type !== 'docParagraph' && block.type !== 'docListItem' && block.type !== 'docHeading',
  ).length
}

function tableColumnCount(grid: NonNullable<MergePageLayout['grid']>): number {
  return grid.gapX > 0 ? grid.columns * 2 - 1 : grid.columns
}

const cellWidthPx = (layout: MergePageLayout): number =>
  Math.max(1, Math.round(labelCellSize(layout).width / TWIPS_PER_PX))

const gutterWidthPx = (twips: number): number => Math.max(1, Math.round(twips / TWIPS_PER_PX))

export function labelSheetDoc(cells: readonly PmNode[][], layout: MergePageLayout): PmNode {
  const grid = layout.grid!
  const size = labelCellSize(layout)
  const labelWidth = cellWidthPx(layout)
  const gutterWidth = grid.gapX > 0 ? gutterWidthPx(grid.gapX) : 0
  const columns = tableColumnCount(grid)

  const labelCell = (cellContent: PmNode[] | undefined): PmNode => ({
    type: 'docTableCell',
    attrs: { colspan: 1, rowspan: 1, colwidth: [labelWidth], borders: BORDERLESS_CELLS },
    content: cellContent ?? [emptyParagraph()],
  })
  const gutterCell = (): PmNode => ({
    type: 'docTableCell',
    attrs: { colspan: 1, rowspan: 1, colwidth: [gutterWidth], borders: BORDERLESS_CELLS },
    content: [emptyParagraph()],
  })

  const gutterRow = (): PmNode => ({
    type: 'docTableRow',
    attrs: { heightTwips: grid.gapY, heightRule: 'exact' },
    content: [
      {
        type: 'docTableCell',
        attrs: { colspan: columns, rowspan: 1, borders: BORDERLESS_CELLS },
        content: [emptyParagraph()],
      },
    ],
  })

  const rows: PmNode[] = []
  for (let first = 0; first < cells.length; first += grid.columns) {
    const content: PmNode[] = []
    for (let column = 0; column < grid.columns; column++) {
      content.push(labelCell(cells[first + column]))
      if (gutterWidth > 0 && column < grid.columns - 1) content.push(gutterCell())
    }
    rows.push({
      type: 'docTableRow',
      attrs: { heightTwips: size.height, heightRule: 'exact' },
      content,
    })
    if (grid.gapY > 0 && first + grid.columns < cells.length) rows.push(gutterRow())
  }
  return {
    type: 'doc',
    content: [
      {
        type: 'docTable',
        attrs: { docxIndex: null },
        content: rows,
      },
      emptyParagraph(),
    ],
  }
}
