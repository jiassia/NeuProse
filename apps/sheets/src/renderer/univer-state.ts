import type { SheetPasswordHash } from '@neuprose/xlsx-gateway/gateway/xlsx-protection-hash'
import type { SheetProtectionInfo } from './sheet-protection'
import { BorderType, LocalUndoRedoService, Worksheet, type IRange } from '@univerjs/core'
import { SheetInterceptorService } from '@univerjs/sheets'

import type {
  WorkbookFile,
  WorkbookPagePrintSettings,
  WorkbookPivotDefinition,
} from '../shared/desktop-api'
import type { createUniver } from './create-univer'
import type { EditJournal } from './edit-journal'
import type { SharedFormulaLookup } from './shared-formula-index'
import type { SheetOutlineState } from './outline-model'
import { netAxisDelta } from './view-transform'

export type UniverRuntime = ReturnType<typeof createUniver>
export type ActiveWorkbook = NonNullable<
  ReturnType<UniverRuntime['univerAPI']['getActiveWorkbook']>
>
export type UniverWorksheet = NonNullable<ReturnType<ActiveWorkbook['getActiveSheet']>>

export interface ActiveCellEditor {
  isCellEditing(): boolean
  endEditingAsync(save?: boolean): Promise<boolean>
}

export function pendingEditsForClose(journalSize: number, editorDirty: boolean): number {
  return journalSize + (editorDirty ? 1 : 0)
}

export async function commitActiveCellEditor(
  editor: ActiveCellEditor | null | undefined,
): Promise<boolean> {
  if (!editor?.isCellEditing()) return true
  return editor.endEditingAsync(true)
}

export async function runAfterCellEditorCommit(
  editor: ActiveCellEditor | null | undefined,
  action: () => void | Promise<unknown>,
): Promise<boolean> {
  if (!(await commitActiveCellEditor(editor))) return false
  await action()
  return true
}

export type WrapMeasureCoverage = Array<readonly [number, number]>

export interface LazyWorkbookState {

  file: WorkbookFile
  readonly generation: number
  readonly loadedRanges: Map<string, IRange>

  readonly streamAliases: Map<string, string>
  readonly loadingKeys: Map<string, string>
  readonly retryTimers: Map<string, ReturnType<typeof setTimeout>>
  readonly appliedMerges: Map<string, Set<string>>
  readonly appliedRowKeys: Map<string, Set<string>>

  readonly measuredWrapRows: Map<string, Map<number, WrapMeasureCoverage>>

  readonly rowColStyleKeys: Map<string, Set<string>>
  readonly appliedCfSheets: Set<string>
  readonly appliedFilterSheets: Set<string>
  readonly appliedDvSheets: Set<string>

  readonly decorationsPendingSheets: Set<string>

  readonly sheetProtections: Map<string, SheetProtectionInfo>

  readonly sheetPageBreaks: Map<string, { rowBreaks: number[]; colBreaks: number[] }>

  readonly sheetFilePageSetups: Map<string, WorkbookPagePrintSettings>

  readonly sheetProtectedRanges: Map<
    string,
    {
      name: string
      sqref: string
      hasPassword: boolean
      password?: SheetPasswordHash
    }[]
  >

  readonly uninstalledDefinedNames: Set<string>
  readonly hyperlinkTargets: Map<string, Map<string, string>>
  readonly frozenStripKeys: Map<string, string>

  readonly frozenRowStripKeys: Map<string, string>

  readonly filterOrigins: Map<string, { origin: 'worksheet' | 'table'; range: IRange }>

  readonly restoredFilterSpans: Map<string, { startRow: number; endRow: number }>

  readonly showFormulaSheets: Set<string>

  readonly formulaMode: boolean
  readonly editJournal: EditJournal

  readonly flags: { preloadComplete: boolean; preloadRunning: boolean }

  readonly closure: {
    status: 'idle' | 'pending' | 'active' | 'unavailable'
    readonly pinned: Map<string, Map<string, PinnedClosureCell>>
  }

  readonly formulaText: Map<string, Map<string, string>>

  readonly formulaTextTruncated: Set<string>

  readonly sharedFormulaGroups: Map<string, SharedFormulaLookup>

  readonly cachedFormulaValues: Map<string, Map<string, string | number | boolean>>

  readonly pivotDefinitions: Map<string, WorkbookPivotDefinition>

  readonly hiddenFileRows: Map<string, Set<number>>

  readonly hiddenRowsCoveredThrough: Map<string, number>

  readonly outline: Map<string, SheetOutlineState>

  readonly recalc: {
    timer: ReturnType<typeof setTimeout> | null
    generation: number

    failures: number

    engineOverBudget: boolean
    readonly formulaCells: Map<string, ReadonlySet<number>>
    readonly overlay: Map<string, Map<string, PinnedClosureCell>>

    readonly incompleteRuns: Set<string>

    readonly externalOverlay: Map<string, Map<string, PinnedClosureCell>>

    readonly follow: Map<string, { anchorRow: number; complete: boolean }>

    running: boolean
    lastRunAt: number
  }
}

export interface PinnedClosureCell {
  readonly f?: string
  readonly v?: string | number | boolean | null
  readonly isError?: boolean
}

export function lazySheetScreenExtent(
  state: LazyWorkbookState,
  sheetId: string,
): { rows: number; columns: number } | null {
  const sheet = lazySheetMeta(state, sheetId)
  if (!sheet) return null
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  return {
    rows: Math.max(sheet.rowCount + netAxisDelta(ops, 'row'), 0),
    columns: Math.max(sheet.columnCount + netAxisDelta(ops, 'column'), 0),
  }
}

export function lazyFileSheetId(state: LazyWorkbookState, sheetId: string): string {
  let current = sheetId
  for (let hops = 0; hops < 64; hops += 1) {
    const source = state.streamAliases?.get(current)
    if (source === undefined) break
    current = source
  }
  return current
}

export function lazySheetMeta(
  state: LazyWorkbookState,
  sheetId: string,
): WorkbookFile['sheets'][number] | undefined {
  const fileSheetId = lazyFileSheetId(state, sheetId)
  return state.file.sheets.find((candidate) => candidate.id === fileSheetId)
}

export const CLOSURE_MAX_CELLS = 50_000

export const journalSuppression = { active: false }

export const AI_UNDO_CELL_BUDGET = 100_000

export const aiBulkUndoGate = { active: false, dropped: false, cells: 0, pushed: 0 }

export interface UndoRedoItemLike {
  readonly unitID: string
  readonly redoMutations?: readonly { params?: unknown }[]
}

export function undoPayloadCells(item: UndoRedoItemLike, cap: number): number {
  let cells = 0
  for (const mutation of item.redoMutations ?? []) {
    const cellValue = (mutation.params as { cellValue?: Record<string, object> } | undefined)
      ?.cellValue
    if (!cellValue || typeof cellValue !== 'object') continue
    for (const rowKey in cellValue) {
      const row = cellValue[rowKey]
      if (!row || typeof row !== 'object') continue
      cells += Object.keys(row).length
      if (cells > cap) return cells
    }
  }
  return cells
}

let undoFilterInstalled = false

export function installJournalSuppressionUndoFilter(): void {
  if (undoFilterInstalled) return
  undoFilterInstalled = true
  const proto = LocalUndoRedoService.prototype as unknown as {
    pushUndoRedo(item: UndoRedoItemLike): void
  }
  const originalPush = proto.pushUndoRedo
  proto.pushUndoRedo = function (this: unknown, item: UndoRedoItemLike) {
    if (journalSuppression.active) return
    if (aiBulkUndoGate.active) {
      if (aiBulkUndoGate.dropped) return
      aiBulkUndoGate.cells += undoPayloadCells(item, AI_UNDO_CELL_BUDGET + 1)
      if (aiBulkUndoGate.cells > AI_UNDO_CELL_BUDGET) {
        aiBulkUndoGate.dropped = true

        const service = this as {
          _getUndoStack?: (unitId: string) => unknown[] | undefined
          _getRedoStack?: (unitId: string) => unknown[] | undefined
          _updateStatus?: () => void
        }
        if (aiBulkUndoGate.pushed > 0) {
          const stack = service._getUndoStack?.(item.unitID)
          if (Array.isArray(stack) && stack.length > 0) stack.pop()
        }

        const redoStack = service._getRedoStack?.(item.unitID)
        if (Array.isArray(redoStack)) redoStack.length = 0
        service._updateStatus?.()
        return
      }
      aiBulkUndoGate.pushed += 1
    }
    originalPush.call(this, item)
  }
}

export const loadAutoHeightSuppression = { active: false }

let autoHeightGateInstalled = false

export function installLoadAutoHeightGate(): void {
  if (autoHeightGateInstalled) return
  autoHeightGateInstalled = true
  type AutoHeightMutations = {
    preUndos: unknown[]
    undos: unknown[]
    preRedos: unknown[]
    redos: unknown[]
  }
  const proto = SheetInterceptorService.prototype as unknown as {
    generateMutationsOfAutoHeight(ctx: unknown): AutoHeightMutations
  }
  const original = proto.generateMutationsOfAutoHeight
  proto.generateMutationsOfAutoHeight = function (this: unknown, ctx: unknown) {
    if (loadAutoHeightSuppression.active) {
      return { preUndos: [], undos: [], preRedos: [], redos: [] }
    }
    return original.call(this, ctx)
  }

  const worksheetProto = Worksheet.prototype as unknown as {
    getCellHeight(row: number, col: number): number
  }
  const originalCellHeight = worksheetProto.getCellHeight
  worksheetProto.getCellHeight = function (this: unknown, row: number, col: number) {
    if (loadAutoHeightSuppression.active) return 0
    return originalCellHeight.call(this, row, col)
  }
}

export const BORDER_COMMAND_TYPES: Record<string, BorderType> = {
  all: BorderType.ALL,
  outer: BorderType.OUTSIDE,
  'thick-outer': BorderType.OUTSIDE,
  top: BorderType.TOP,
  bottom: BorderType.BOTTOM,
  left: BorderType.LEFT,
  right: BorderType.RIGHT,
  none: BorderType.NONE,
}
