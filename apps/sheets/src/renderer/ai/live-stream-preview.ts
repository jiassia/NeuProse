import { CellValueType, type ICellData, type IStyleData } from '@univerjs/core'
import { applyFormatPatchToRange } from '../univer-sync'
import { journalSuppression, type UniverRuntime, type UniverWorksheet } from '../univer-state'
import { subscribeSheetsStreamOps, type SheetsStreamOp, type SheetsStreamOpsState } from './SheetsStreamOverlay'

interface CellSnapshot {
  readonly sheetId: string
  readonly row: number
  readonly column: number
  readonly hadCell: boolean
  readonly cellData: ICellData | null
  readonly styleData: IStyleData | null
}

const MAX_PREVIEW_CELLS = 4000

let activeRuntimeGetter: (() => UniverRuntime | null) | null = null
let activeCallId: string | null = null
let appliedOpCount = 0
const snapshots = new Map<string, CellSnapshot>()

function cellKey(sheetId: string, row: number, column: number): string {
  return `${sheetId}:${row}:${column}`
}

function captureCellSnapshot(sheet: UniverWorksheet, sheetId: string, row: number, column: number): void {
  const key = cellKey(sheetId, row, column)
  if (snapshots.has(key) || snapshots.size >= MAX_PREVIEW_CELLS) return
  if (row < 0 || column < 0 || row >= sheet.getMaxRows() || column >= sheet.getMaxColumns()) return

  const range = sheet.getRange(row, column, 1, 1)
  const raw = range.getCellDatas()?.[0]?.[0]
  const bg = range.getBackground?.() ?? null
  const style: IStyleData | null = raw?.s && typeof raw.s === 'object' ? { ...(raw.s as IStyleData) } : null
  const capturedStyle: IStyleData | null =
    style || bg
      ? {
          ...(style ?? {}),
          ...(bg ? { bg: { rgb: bg } } : {}),
        }
      : null

  snapshots.set(key, {
    sheetId,
    row,
    column,
    hadCell: Boolean(raw),
    cellData: raw ? { ...raw } : null,
    styleData: capturedStyle,
  })
}

function applyOpToSheet(sheet: UniverWorksheet, sheetId: string, op: SheetsStreamOp): void {
  const maxRows = sheet.getMaxRows()
  const maxCols = sheet.getMaxColumns()

  if (op.kind === 'cell') {
    if (op.row < 0 || op.column < 0 || op.row >= maxRows || op.column >= maxCols) return
    captureCellSnapshot(sheet, sheetId, op.row, op.column)
    const values: Record<number, Record<number, unknown>> = {
      [op.row]: {
        [op.column]:
          op.mode === 'formula' && op.formula
            ? { f: op.formula, v: null, si: null, p: null }
            : {
                v: op.mode === 'literal' ? op.value : null,
                f: null,
                si: null,
                p: null,
                t:
                  op.mode === 'literal' && typeof op.value === 'string'
                    ? CellValueType.FORCE_STRING
                    : null,
              },
      },
    }
    sheet.getRange(op.row, op.column, 1, 1).setValues(values as never)
    return
  }

  const r0 = Math.max(0, op.rowStart)
  const c0 = Math.max(0, op.columnStart)
  const r1 = Math.min(maxRows, op.rowEnd)
  const c1 = Math.min(maxCols, op.columnEnd)
  if (r1 <= r0 || c1 <= c0) return
  if ((r1 - r0) * (c1 - c0) > 2000) return

  for (let r = r0; r < r1; r += 1) {
    for (let c = c0; c < c1; c += 1) {
      captureCellSnapshot(sheet, sheetId, r, c)
    }
  }
  applyFormatPatchToRange(sheet.getRange(r0, c0, r1 - r0, c1 - c0), op.format)
}

export function rollbackSheetsStreamPreview(): void {
  if (snapshots.size === 0) {
    activeCallId = null
    appliedOpCount = 0
    return
  }
  const runtime = activeRuntimeGetter?.() ?? null
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  const prevSuppression = journalSuppression.active
  journalSuppression.active = true
  try {
    if (workbook) {
      for (const snap of snapshots.values()) {
        const sheet = workbook.getSheetBySheetId(snap.sheetId)
        if (!sheet) continue
        const range = sheet.getRange(snap.row, snap.column, 1, 1)
        const restoredValue: Record<number, Record<number, unknown>> = {
          [snap.row]: {
            [snap.column]: snap.hadCell && snap.cellData ? snap.cellData : { v: null, f: null, p: null, si: null },
          },
        }
        range.setValues(restoredValue as never)
        const prevBg = snap.styleData?.bg?.rgb ?? null
        range.setBackgroundColor?.(prevBg as never)
        const prevFc = snap.styleData?.cl?.rgb ?? null
        range.setFontColor?.(prevFc as never)
      }
    }
  } finally {
    journalSuppression.active = prevSuppression
    snapshots.clear()
    activeCallId = null
    appliedOpCount = 0
  }
}

function handleStreamOps(state: SheetsStreamOpsState | null): void {
  if (!state) {
    rollbackSheetsStreamPreview()
    return
  }
  if (activeCallId !== state.callId) {
    rollbackSheetsStreamPreview()
    activeCallId = state.callId
    appliedOpCount = 0
  }
  if (state.ops.length <= appliedOpCount) return

  const runtime = activeRuntimeGetter?.() ?? null
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return

  const prevSuppression = journalSuppression.active
  journalSuppression.active = true
  try {
    for (let i = appliedOpCount; i < state.ops.length; i += 1) {
      const op = state.ops[i]!
      const sheet =
        (op.kind === 'format' && op.sheetId ? workbook.getSheetBySheetId(op.sheetId) : null) ??
        workbook.getActiveSheet()
      if (!sheet) continue
      applyOpToSheet(sheet, sheet.getSheetId(), op)
    }
    appliedOpCount = state.ops.length
  } finally {
    journalSuppression.active = prevSuppression
  }
}

export function installSheetsStreamPreview(getRuntime: () => UniverRuntime | null): () => void {
  activeRuntimeGetter = getRuntime
  const unsubscribe = subscribeSheetsStreamOps(handleStreamOps)
  return () => {
    unsubscribe()
    rollbackSheetsStreamPreview()
    if (activeRuntimeGetter === getRuntime) {
      activeRuntimeGetter = null
    }
  }
}
