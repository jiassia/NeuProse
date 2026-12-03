import type { IRange } from '@univerjs/core'
import { ERROR_VALUE_RE, FILE_READ_BATCH_CELLS, MAX_SCAN_CELLS } from './ai/workbook-search'
import { formatAddress } from '@neuprose/xlsx-gateway/domain/cell-address'
import { t } from './i18n/locale'
import { netAxisDelta } from './view-transform'
import type { LazyWorkbookState, UniverRuntime } from './univer-state'
import { ensureLazyRangeLoaded, readSheetRangeMapped } from './univer-sync'

export interface SheetError {
  readonly sheetId: string
  readonly row: number
  readonly column: number
  readonly value: string
}

export interface StreamedErrorScan {
  readonly errors: SheetError[]
  readonly truncated: boolean
}

export function pickNextError(
  errors: readonly SheetError[],
  sheetOrder: ReadonlyMap<string, number>,
  activeSheetId: string,
  activeRow: number,
  activeColumn: number,
): SheetError | null {
  if (errors.length === 0) return null
  const rank = (error: SheetError): [number, number, number] => [
    sheetOrder.get(error.sheetId) ?? Number.MAX_SAFE_INTEGER,
    error.row,
    error.column,
  ]
  const activeRank: [number, number, number] = [
    sheetOrder.get(activeSheetId) ?? Number.MAX_SAFE_INTEGER,
    activeRow,
    activeColumn,
  ]
  const compare = (a: [number, number, number], b: [number, number, number]): number =>
    a[0] - b[0] || a[1] - b[1] || a[2] - b[2]
  const ordered = [...errors].sort((a, b) => compare(rank(a), rank(b)))
  return ordered.find((error) => compare(rank(error), activeRank) > 0) ?? ordered[0]!
}

export interface StreamedErrorScanOptions {

  liveSheetIds?: readonly string[]

  resolveFormulaValue?: (sheetId: string, row: number, column: number) => unknown

  isStale?: () => boolean
}

export async function scanStreamedWorkbookErrors(
  state: LazyWorkbookState,
  options?: StreamedErrorScanOptions,
): Promise<StreamedErrorScan> {
  const errors: SheetError[] = []
  let truncated = false

  let scanBudget = MAX_SCAN_CELLS
  const sheetIds = options?.liveSheetIds ?? state.file.sheets.map((meta) => meta.id)
  for (const sheetId of sheetIds) {
    const meta = state.file.sheets.find((candidate) => candidate.id === sheetId)

    const shadowed = new Set<string>()
    const journal = state.editJournal.cells.get(sheetId)
    for (const entry of journal?.values() ?? []) {
      if (!entry.hasValue) continue
      shadowed.add(`${entry.row}:${entry.column}`)
      let value: unknown = entry.value
      if (entry.formula && value === null) {
        value = options?.resolveFormulaValue?.(sheetId, entry.row, entry.column) ?? null
      }
      if (typeof value === 'string' && ERROR_VALUE_RE.test(value)) {
        errors.push({ sheetId, row: entry.row, column: entry.column, value })
      }
    }

    if (!meta || meta.rowCount <= 0 || meta.columnCount <= 0) continue
    const ops = state.editJournal.structuralOps.get(sheetId) ?? []
    const screenRows = Math.max(meta.rowCount + netAxisDelta(ops, 'row'), 0)
    const screenColumns = Math.max(meta.columnCount + netAxisDelta(ops, 'column'), 0)
    if (screenRows <= 0 || screenColumns <= 0) continue
    const batchRows = Math.max(1, Math.floor(FILE_READ_BATCH_CELLS / screenColumns))
    for (let startRow = 0; startRow < screenRows; startRow += batchRows) {
      if (truncated) break

      if (options?.isStale?.()) return { errors, truncated: true }
      if (scanBudget <= 0) {
        truncated = true
        break
      }
      const endRow = Math.min(startRow + batchRows - 1, screenRows - 1)
      scanBudget -= (endRow - startRow + 1) * screenColumns
      let mapped
      try {
        mapped = await readSheetRangeMapped(
          state,
          sheetId,
          { startRow, endRow, startColumn: 0, endColumn: screenColumns - 1 },
          meta,
        )
      } catch {
        truncated = true
        break
      }
      if (!mapped) continue
      if (
        !mapped.raw.indexingComplete &&
        (mapped.indexedThroughScreen === null || mapped.indexedThroughScreen < endRow)
      ) {
        truncated = true
      }
      for (const cell of mapped.screen.cells) {
        if (shadowed.has(`${cell.row}:${cell.column}`)) continue
        if (typeof cell.value === 'string' && ERROR_VALUE_RE.test(cell.value)) {
          errors.push({
            sheetId,
            row: cell.row,
            column: cell.column,
            value: cell.value,
          })
        }
      }
    }
    if (truncated) break
  }
  return { errors, truncated }
}

export interface StreamedErrorCheckDeps {
  runtime: UniverRuntime
  lazyWorkbookRef: { current: LazyWorkbookState | null }
  setMessage: (message: string) => void
  refreshSelectionEcho: () => void
}

const scanInFlight = { current: false }

export async function runStreamedErrorCheck(deps: StreamedErrorCheckDeps): Promise<void> {
  const state = deps.lazyWorkbookRef.current
  if (!state || scanInFlight.current) return
  scanInFlight.current = true
  try {
    deps.setMessage(t('appCheckingErrors'))
    const workbook = deps.runtime.univerAPI.getActiveWorkbook()
    if (!workbook) return
    const sheets = workbook.getSheets()

    const stale = () => deps.lazyWorkbookRef.current !== state
    const scan = await scanStreamedWorkbookErrors(state, {
      liveSheetIds: sheets.map((sheet) => sheet.getSheetId()),
      resolveFormulaValue: (sheetId, row, column) => {
        try {
          return workbook.getSheetBySheetId(sheetId)?.getRange(row, column, 1, 1).getValue()
        } catch {
          return null
        }
      },
      isStale: stale,
    })
    if (stale()) return
    if (scan.errors.length === 0) {
      deps.setMessage(
        scan.truncated
          ? t('appFindScanTruncated', { cells: MAX_SCAN_CELLS.toLocaleString() })
          : t('appNoErrorsFound'),
      )
      return
    }
    const order = new Map(sheets.map((sheet, index) => [sheet.getSheetId(), index] as const))
    const activeSheet = workbook.getActiveSheet()
    let activeRow = -1
    let activeColumn = -1
    try {
      const range = workbook.getActiveRange()
      if (range) {
        activeRow = range.getRow()
        activeColumn = range.getColumn()
      }
    } catch {

    }
    const next = pickNextError(
      scan.errors,
      order,
      activeSheet?.getSheetId() ?? '',
      activeRow,
      activeColumn,
    )
    if (!next) return
    const target = workbook.getSheetBySheetId(next.sheetId)
    if (!target) return
    if (target.getSheetId() !== activeSheet?.getSheetId()) workbook.setActiveSheet(target)

    const bounds: IRange = {
      startRow: next.row,
      endRow: next.row,
      startColumn: next.column,
      endColumn: next.column,
    }
    await ensureLazyRangeLoaded(deps.runtime, deps.lazyWorkbookRef, target, bounds, deps.setMessage)
    if (stale()) return
    target.getRange(next.row, next.column, 1, 1).activate()

    deps.refreshSelectionEcho()
    void deps.runtime.univerAPI.executeCommand('sheet.command.scroll-to-cell', { range: bounds })
    deps.setMessage(
      t('appErrorsFound', {
        count: scan.errors.length,
        cell: formatAddress(next.row, next.column),
        value: next.value,
      }),
    )
  } finally {
    scanInFlight.current = false
  }
}
