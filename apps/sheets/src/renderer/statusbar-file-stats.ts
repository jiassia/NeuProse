import { RANGE_TYPE } from '@univerjs/core'
import type { IRange } from '@univerjs/core'
import { FUNCTION_NAMES_MATH, FUNCTION_NAMES_STATISTICAL } from '@univerjs/engine-formula'
import { SheetsSelectionsService } from '@univerjs/sheets'
import { IStatusBarService } from '@univerjs/sheets-ui'
import type { RangeBounds } from '@neuprose/xlsx-gateway/domain/cell-address'

import type { RangeAggregate } from './ai/aggregate'
import type { LazyWorkbookState, UniverRuntime } from './univer-state'

const MAX_STATUSBAR_AGGREGATE_CELLS = 1_000_000

const RECOMPUTE_DEBOUNCE_MS = 150

const MAX_VISIBLE_BANDS = 64

interface StatusBarValue {
  func: string
  value: number
}

interface StatusBarState {
  values: StatusBarValue[]
  pattern: string | null
}

interface StatusBarServiceLike {
  state$: {
    subscribe(next: (state: StatusBarState | null) => void): { unsubscribe(): void }
  }
  setState(state: StatusBarState | null): void
}

export interface StatusBarFileStatsDeps {
  runtime: UniverRuntime
  lazyWorkbookRef: { readonly current: LazyWorkbookState | null }
  aggregate: (
    sheetId: string,
    bounds: RangeBounds,
  ) => Promise<{ ok: true; aggregate: RangeAggregate } | { ok: false; error: string }>
}

function selectionBounds(range: IRange, maxRows: number, maxColumns: number): RangeBounds {
  const rows = range.rangeType === RANGE_TYPE.COLUMN || range.rangeType === RANGE_TYPE.ALL
  const columns = range.rangeType === RANGE_TYPE.ROW || range.rangeType === RANGE_TYPE.ALL
  return {
    startRow: rows ? 0 : range.startRow,
    endRow: rows ? maxRows - 1 : range.endRow,
    startColumn: columns ? 0 : range.startColumn,
    endColumn: columns ? maxColumns - 1 : range.endColumn,
  }
}

export function visibleRowBands(
  bounds: RangeBounds,
  isRowVisible: (row: number) => boolean,
  maxBands = MAX_VISIBLE_BANDS,
): RangeBounds[] | null {
  const bands: RangeBounds[] = []
  let start: number | null = null
  for (let row = bounds.startRow; row <= bounds.endRow + 1; row += 1) {
    const visible = row <= bounds.endRow && isRowVisible(row)
    if (visible) {
      if (start === null) start = row
    } else if (start !== null) {
      bands.push({ ...bounds, startRow: start, endRow: row - 1 })
      if (bands.length > maxBands) return null
      start = null
    }
  }
  return bands
}

function combine(parts: readonly RangeAggregate[]): {
  nonEmpty: number
  numericCount: number
  sum: number
  min: number | null
  max: number | null
} {
  let nonEmpty = 0
  let numericCount = 0
  let sum = 0
  let min: number | null = null
  let max: number | null = null
  for (const part of parts) {
    nonEmpty += part.nonEmpty
    numericCount += part.numericCount
    sum += part.sum
    if (part.min !== null) min = min === null ? part.min : Math.min(min, part.min)
    if (part.max !== null) max = max === null ? part.max : Math.max(max, part.max)
  }
  return { nonEmpty, numericCount, sum, min, max }
}

export function installStatusBarFileStats(deps: StatusBarFileStatsDeps): { dispose(): void } {
  const { runtime, lazyWorkbookRef, aggregate } = deps
  const injector = runtime.univer.__getInjector()
  const statusBarService = injector.get(IStatusBarService) as unknown as StatusBarServiceLike
  const selectionsService = injector.get(SheetsSelectionsService)

  let applying = false
  let seq = 0
  let timer: ReturnType<typeof setTimeout> | null = null

  const selectionSignature = (): string =>
    JSON.stringify(
      (selectionsService.getCurrentSelections() ?? []).map((selection) => selection.range),
    )

  const recompute = async (incomingPattern: string | null): Promise<void> => {
    const token = ++seq
    const state = lazyWorkbookRef.current

    if (!state || state.formulaMode) return
    const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
    if (!worksheet) return
    const sheetId = worksheet.getSheetId()
    const sheetMeta = state.file.sheets.find((candidate) => candidate.id === sheetId)

    if (!sheetMeta) return

    if ((state.editJournal.structuralOps.get(sheetId) ?? []).length > 0) return
    const selections = selectionsService.getCurrentSelections()
    if (!selections || selections.length === 0) return

    const maxRows = worksheet.getMaxRows()
    const maxColumns = worksheet.getMaxColumns()
    const sheet = worksheet.getSheet()
    const boundsList: RangeBounds[] = []
    for (const selection of selections) {
      const bands = visibleRowBands(selectionBounds(selection.range, maxRows, maxColumns), (row) =>
        sheet.getRowVisible(row),
      )
      if (!bands) return
      boundsList.push(...bands)
    }

    const clampedCells = boundsList.reduce((total, bounds) => {
      const endRow = Math.min(bounds.endRow, sheetMeta.rowCount - 1)
      const endColumn = Math.min(bounds.endColumn, sheetMeta.columnCount - 1)
      if (endRow < bounds.startRow || endColumn < bounds.startColumn) return total
      return total + (endRow - bounds.startRow + 1) * (endColumn - bounds.startColumn + 1)
    }, 0)

    if (clampedCells < 2 || clampedCells > MAX_STATUSBAR_AGGREGATE_CELLS) return

    const signature = selectionSignature()
    const parts: RangeAggregate[] = []
    for (const bounds of boundsList) {
      const outcome = await aggregate(sheetId, bounds)
      if (!outcome.ok) return
      parts.push(outcome.aggregate)
    }

    if (token !== seq || lazyWorkbookRef.current !== state) return
    if (runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId() !== sheetId) return
    if (selectionSignature() !== signature) return

    const totals = combine(parts)
    const values: StatusBarValue[] = [
      { func: FUNCTION_NAMES_STATISTICAL.COUNTA, value: totals.nonEmpty },
      { func: FUNCTION_NAMES_STATISTICAL.COUNT, value: totals.numericCount },
      { func: FUNCTION_NAMES_MATH.SUM, value: totals.sum },
    ]
    if (totals.min !== null)
      values.push({ func: FUNCTION_NAMES_STATISTICAL.MIN, value: totals.min })
    if (totals.max !== null)
      values.push({ func: FUNCTION_NAMES_STATISTICAL.MAX, value: totals.max })
    if (totals.numericCount > 0) {
      values.push({
        func: FUNCTION_NAMES_STATISTICAL.AVERAGE,
        value: totals.sum / totals.numericCount,
      })
    }
    applying = true
    try {
      statusBarService.setState({ values, pattern: incomingPattern })
    } finally {
      applying = false
    }
  }

  const subscription = statusBarService.state$.subscribe((incoming) => {
    if (applying) return
    if (timer) clearTimeout(timer)
    timer = null
    seq += 1

    if (!incoming) return
    timer = setTimeout(() => {
      timer = null
      void recompute(incoming.pattern)
    }, RECOMPUTE_DEBOUNCE_MS)
  })

  return {
    dispose() {
      if (timer) clearTimeout(timer)
      subscription.unsubscribe()
    },
  }
}
