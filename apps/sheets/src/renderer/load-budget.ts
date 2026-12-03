import {
  FORMULA_MODE_MAX_CELLS,
  FULL_LOAD_MAX_CELLS,
  FULL_LOAD_MAX_GRID_CELLS,
  FULL_LOAD_MAX_STORED_CELLS,
} from './app-constants'

export interface CellCountedSheet {
  readonly rowCount: number
  readonly columnCount: number
  readonly storedCellCount?: number | undefined
  readonly valueCellCount?: number | undefined
  readonly valueRowCount?: number | undefined
  readonly valueColumnCount?: number | undefined
}

export interface WorkbookCellCounts {

  readonly gridCells: number

  readonly storedCells: number

  readonly valueCells: number
}

export function workbookCellCounts(sheets: readonly CellCountedSheet[]): WorkbookCellCounts {
  let gridCells = 0
  let storedCells = 0
  let valueCells = 0
  for (const sheet of sheets) {
    const box = sheet.rowCount * sheet.columnCount
    const stored = sheet.storedCellCount ?? box
    const hasValueBox = sheet.valueRowCount !== undefined && sheet.valueColumnCount !== undefined
    gridCells += hasValueBox ? sheet.valueRowCount * sheet.valueColumnCount : box
    storedCells += stored
    valueCells += sheet.valueCellCount ?? stored
  }
  return { gridCells, storedCells, valueCells }
}

export function opensInFormulaMode(counts: WorkbookCellCounts): boolean {
  return counts.storedCells <= FORMULA_MODE_MAX_CELLS && fitsFullLoad(counts)
}

export function fitsFullLoad(counts: WorkbookCellCounts): boolean {
  return (
    counts.valueCells <= FULL_LOAD_MAX_CELLS &&
    counts.storedCells <= FULL_LOAD_MAX_STORED_CELLS &&
    counts.gridCells <= FULL_LOAD_MAX_GRID_CELLS
  )
}
