import {
  parseAddress,
  parseRange,
  type CellCoordinates,
  type RangeBounds,
} from '@neuprose/xlsx-gateway/domain/cell-address'

import { calculateNow, isManualCalculation } from './calc-options'
import { t } from './i18n/locale'
import { beginUndoBatch } from './op-executor'
import type { UniverRuntime, UniverWorksheet } from './univer-state'

export const MAX_DATA_TABLE_CELLS = 10_000

export type DataTableKind = 'column' | 'row' | 'grid'

export type DataTablePlanError =
  'noInputCell' | 'sameInputCell' | 'badShape' | 'inputInsideTable' | 'tooManyCells'

export interface DataTablePlan {
  readonly kind: DataTableKind

  readonly formulaCell: CellCoordinates

  readonly rowValueCells: readonly CellCoordinates[]

  readonly columnValueCells: readonly CellCoordinates[]

  readonly resultStart: CellCoordinates
  readonly resultRows: number
  readonly resultColumns: number
}

const inside = (bounds: RangeBounds, cell: CellCoordinates): boolean =>
  cell.row >= bounds.startRow &&
  cell.row <= bounds.endRow &&
  cell.column >= bounds.startColumn &&
  cell.column <= bounds.endColumn

const cellsDownColumn = (bounds: RangeBounds): CellCoordinates[] =>
  Array.from({ length: bounds.endRow - bounds.startRow }, (_, index) => ({
    row: bounds.startRow + 1 + index,
    column: bounds.startColumn,
  }))

const cellsAcrossRow = (bounds: RangeBounds): CellCoordinates[] =>
  Array.from({ length: bounds.endColumn - bounds.startColumn }, (_, index) => ({
    row: bounds.startRow,
    column: bounds.startColumn + 1 + index,
  }))

export function planDataTable(
  bounds: RangeBounds,
  rowInput: CellCoordinates | null,
  columnInput: CellCoordinates | null,
): DataTablePlan | DataTablePlanError {
  if (!rowInput && !columnInput) return 'noInputCell'
  if (
    rowInput &&
    columnInput &&
    rowInput.row === columnInput.row &&
    rowInput.column === columnInput.column
  ) {
    return 'sameInputCell'
  }
  for (const input of [rowInput, columnInput]) {
    if (input && inside(bounds, input)) return 'inputInsideTable'
  }
  const rows = bounds.endRow - bounds.startRow + 1
  const columns = bounds.endColumn - bounds.startColumn + 1

  let plan: DataTablePlan
  if (rowInput && columnInput) {

    if (rows < 2 || columns < 2) return 'badShape'
    const rowValueCells = cellsAcrossRow(bounds)
    const columnValueCells = cellsDownColumn(bounds)
    plan = {
      kind: 'grid',
      formulaCell: { row: bounds.startRow, column: bounds.startColumn },
      rowValueCells,
      columnValueCells,
      resultStart: { row: bounds.startRow + 1, column: bounds.startColumn + 1 },
      resultRows: rows - 1,
      resultColumns: columns - 1,
    }
  } else if (columnInput) {

    if (rows < 2 || columns !== 2) return 'badShape'
    const columnValueCells = cellsDownColumn(bounds)
    plan = {
      kind: 'column',
      formulaCell: { row: bounds.startRow, column: bounds.endColumn },
      rowValueCells: [],
      columnValueCells,
      resultStart: { row: bounds.startRow + 1, column: bounds.endColumn },
      resultRows: rows - 1,
      resultColumns: 1,
    }
  } else if (rowInput) {

    if (columns < 2 || rows !== 2) return 'badShape'
    const rowValueCells = cellsAcrossRow(bounds)
    plan = {
      kind: 'row',
      formulaCell: { row: bounds.endRow, column: bounds.startColumn },
      rowValueCells,
      columnValueCells: [],
      resultStart: { row: bounds.endRow, column: bounds.startColumn + 1 },
      resultRows: 1,
      resultColumns: columns - 1,
    }
  } else {

    return 'noInputCell'
  }
  if (plan.resultRows * plan.resultColumns > MAX_DATA_TABLE_CELLS) return 'tooManyCells'
  return plan
}

function mutateAndAwaitRecalc(runtime: UniverRuntime, mutate: () => void): Promise<void> {
  const formula = runtime.univerAPI.getFormula()
  return new Promise((resolve) => {
    let settled = false
    let timer: ReturnType<typeof setTimeout> | null = null
    const finish = (): void => {
      if (settled) return
      settled = true
      disposable.dispose()
      if (timer) clearTimeout(timer)
      resolve()
    }
    const disposable = formula.calculationEnd(finish)
    timer = setTimeout(finish, 2_000)
    mutate()
    if (isManualCalculation(runtime)) calculateNow(runtime)
  })
}

export interface DataTableInput {

  readonly tableRange: string

  readonly rowInputCell: string | null

  readonly columnInputCell: string | null

  readonly onProgress?: (done: number, total: number) => void
}

export interface DataTableOutcome {
  readonly kind: DataTableKind

  readonly cells: number
}

type ScalarValue = number | string | boolean | null

const errorMessage = (reason: DataTablePlanError): string => {
  if (reason === 'noInputCell') return t('dlgDataTableNeedInput')
  if (reason === 'sameInputCell') return t('dlgDataTableSameInput')
  if (reason === 'inputInsideTable') return t('dlgDataTableInputInside')
  if (reason === 'tooManyCells')
    return t('dlgDataTableTooManyCells', { limit: MAX_DATA_TABLE_CELLS })
  return t('dlgDataTableBadShape')
}

export async function applyDataTable(
  runtime: UniverRuntime,
  input: DataTableInput,
): Promise<DataTableOutcome> {
  const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
  if (!worksheet) throw new Error(t('appNoActiveSheet'))

  let bounds: RangeBounds
  let rowInput: CellCoordinates | null = null
  let columnInput: CellCoordinates | null = null
  try {
    bounds = parseRange(input.tableRange.trim().toUpperCase())
    if (input.rowInputCell) rowInput = parseAddress(input.rowInputCell.trim().toUpperCase())
    if (input.columnInputCell)
      columnInput = parseAddress(input.columnInputCell.trim().toUpperCase())
  } catch {
    throw new Error(t('dlgDataTableBadRange'))
  }
  const plan = planDataTable(bounds, rowInput, columnInput)
  if (typeof plan === 'string') throw new Error(errorMessage(plan))

  const formulaRange = worksheet.getRange(plan.formulaCell.row, plan.formulaCell.column, 1, 1)
  if (!formulaRange.getFormula()) throw new Error(t('dlgDataTableNeedsFormula'))

  type InputCell = { range: ReturnType<UniverWorksheet['getRange']> }
  const inputRanges: InputCell[] = []
  if (rowInput) inputRanges.push({ range: worksheet.getRange(rowInput.row, rowInput.column, 1, 1) })
  if (columnInput) {
    inputRanges.push({ range: worksheet.getRange(columnInput.row, columnInput.column, 1, 1) })
  }
  const originals: (number | null)[] = []
  for (const { range } of inputRanges) {
    const raw = range.getValue()
    if (range.getFormula() || (raw != null && typeof raw !== 'number')) {
      throw new Error(t('dlgDataTableInputNotNumber'))
    }
    originals.push(typeof raw === 'number' ? raw : null)
  }

  const readNumbers = (cells: readonly CellCoordinates[]): number[] => {
    const values: number[] = []
    for (const cell of cells) {
      const raw = worksheet.getRange(cell.row, cell.column, 1, 1).getValue()
      if (typeof raw !== 'number') throw new Error(t('dlgDataTableValuesNotNumber'))
      values.push(raw)
    }
    return values
  }
  const rowValues = readNumbers(plan.rowValueCells)
  const columnValues = readNumbers(plan.columnValueCells)
  const total = plan.resultRows * plan.resultColumns

  const results: ScalarValue[][] = []
  let done = 0
  const report = (): void => {
    done += 1
    input.onProgress?.(done, total)
  }
  const undoBatch = beginUndoBatch(runtime)
  const restoreInputs = async (): Promise<void> => {
    for (let index = 0; index < inputRanges.length; index += 1) {
      const { range } = inputRanges[index]!
      const original = originals[index] ?? null
      await mutateAndAwaitRecalc(runtime, () =>
        original === null ? range.setValue({ v: null }) : range.setValue(original),
      )
    }
  }
  try {
    const readFormula = (): ScalarValue => {
      const value = formulaRange.getValue()
      return typeof value === 'number' || typeof value === 'string' || typeof value === 'boolean'
        ? value
        : null
    }
    if (plan.kind === 'grid') {
      const rowInputRange = inputRanges[0]!.range
      const columnInputRange = inputRanges[1]!.range
      for (const columnValue of columnValues) {
        const row: ScalarValue[] = []
        await mutateAndAwaitRecalc(runtime, () => columnInputRange.setValue(columnValue))
        for (const rowValue of rowValues) {
          await mutateAndAwaitRecalc(runtime, () => rowInputRange.setValue(rowValue))
          row.push(readFormula())
          report()
        }
        results.push(row)
      }
    } else {
      const axisRange = inputRanges[0]!.range
      const values = plan.kind === 'column' ? columnValues : rowValues
      const evaluated: ScalarValue[] = []
      for (const value of values) {
        await mutateAndAwaitRecalc(runtime, () => axisRange.setValue(value))
        evaluated.push(readFormula())
        report()
      }

      results.push(...(plan.kind === 'column' ? evaluated.map((value) => [value]) : [evaluated]))
    }

    const target = worksheet.getRange(
      plan.resultStart.row,
      plan.resultStart.column,
      plan.resultRows,
      plan.resultColumns,
    )
    await mutateAndAwaitRecalc(runtime, () =>
      target.setValues(results.map((row) => row.map((value) => ({ v: value })))),
    )
    await restoreInputs()
    return { kind: plan.kind, cells: total }
  } catch (error) {

    await restoreInputs()
    throw error
  } finally {
    undoBatch.settle()
  }
}
