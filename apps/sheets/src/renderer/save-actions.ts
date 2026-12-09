import type { WorkbookFile, WorkbookSaveRequest } from '../shared/desktop-api'
import {
  carryLateJournalCells,
  isSheetRemoved,
  journalSize,
  snapshotJournalCells,
  type JournalCellSnapshot,
  toSaveChartEdits,
  toSaveBulkConstantFills,
  toSaveEdits,
  toSaveHyperlinkEdits,
  toSavePageSetupStates,
  toSavePivotAdds,
  toSaveSheetOps,
  toSaveSparklineAdds,
  toSaveStructuralOps,
  toSaveTableAdds,
  toSaveTableEdits,
  toSaveVisualAdds,
  toSaveVisualEdits,
  toSaveCellImageAdds,
} from './edit-journal'
import {
  activeCsvSheet,
  cellPatternLookup,
  handleExportCsv,
  serializeActiveSheetCsv,
} from './csv-export'
import type { CellScalar, CellState } from '@neuprose/xlsx-gateway/domain/workbook.types'
import type { SheetRedactionState } from '@neuprose/xlsx-gateway/gateway/xlsx-redaction'

type WorkbookSlicerSaveState = NonNullable<WorkbookSaveRequest['slicerState']>
import type { ExternalLinkOps } from '../shared/desktop-api'
import { formatAddress } from '@neuprose/xlsx-gateway/domain/cell-address'
import { isErrorResult, verifiedFormulaValues } from './formula-values'
import { COORDINATE_SHIFTING_OPS } from './formula-cached-fallback'
import { t } from './i18n/locale'
import { abortStagedEditsTransfer, stageEditsForSave, type StagedEdits } from './save-edits-staging'
import { showToast } from './toast-bus'
import { captureUndoCarry, hasPendingUndoCarry, stashUndoCarry } from './undo-carry'
import {
  collectCfStates,
  getScrollAnchor,
  collectDefinedNamesState,
  collectDvStates,
  collectFilterStates,
  collectNoteStates,
  modelCellValue,
  recalcResultKeepsCache,
} from './univer-sync'
import type { LazyWorkbookState, PinnedClosureCell, UniverRuntime } from './univer-state'

export interface SaveContext {
  univerRef: { readonly current: UniverRuntime | null }
  lazyWorkbookRef: { readonly current: LazyWorkbookState | null }
  setMessage: (message: string) => void

  openLazyWorkbook: (
    opened: WorkbookFile,
    opts?: { onInitialRangeLoaded?: () => void; canReplace?: () => boolean },
  ) => void | Promise<boolean>

  setPendingEdits?: (count: number) => void
  forceWriteBack?(): boolean

  readCells?: (addresses: string[], sheetId: string) => Record<string, CellState>

  redactionStates?: () => readonly SheetRedactionState[] | null

  slicerState?: (() => WorkbookSlicerSaveState | null) | undefined

  externalLinkOps?: () => ExternalLinkOps | null

  stashViewRestore: (
    view: {
      sheetId: string
      row: number
      column: number
      viewRow: number
      viewColumn: number
    } | null,
  ) => void
}

const confirmedCsvSaves = new Set<string>()
const committedNeedsReopen = new WeakMap<LazyWorkbookState, string>()

export type RecalculatedFormulaValue = {
  sheetId: string
  row: number
  column: number
  value: string | number | boolean | null | { error: string }
}

function formulaValueEntry(
  state: LazyWorkbookState,
  sheetId: string,
  key: string,
  cell: PinnedClosureCell,
): RecalculatedFormulaValue | null {

  if (cell.v === undefined || cell.v === '#ERROR!') return null
  if (state.editJournal.cells.get(sheetId)?.get(key)?.formula !== undefined) return null
  const [row, column] = key.split(':').map(Number)
  if (row === undefined || column === undefined) return null
  const value = cell.isError && typeof cell.v === 'string' ? { error: cell.v } : cell.v
  return { sheetId, row, column, value }
}

function externalLinkFormulaValues(state: LazyWorkbookState): RecalculatedFormulaValue[] {
  const values: RecalculatedFormulaValue[] = []
  for (const [sheetId, cells] of state.recalc?.externalOverlay ?? []) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    for (const [key, cell] of cells) {
      const entry = formulaValueEntry(state, sheetId, key, cell)
      if (entry !== null) values.push(entry)
    }
  }
  return values
}

export function externalLinkFormulaValueCount(state: LazyWorkbookState): number {
  return externalLinkFormulaValues(state).length
}

export function recalculatedFormulaValues(state: LazyWorkbookState): RecalculatedFormulaValue[] {

  const values = new Map<string, RecalculatedFormulaValue>()
  const add = (entry: RecalculatedFormulaValue) =>
    values.set(entry.sheetId + '|' + entry.row + ':' + entry.column, entry)
  for (const [sheetId, cells] of state.recalc?.overlay ?? []) {
    if (isSheetRemoved(state.editJournal, sheetId) || state.recalc?.incompleteRuns?.has(sheetId)) {
      continue
    }
    for (const [key, cell] of cells) {
      const entry = formulaValueEntry(state, sheetId, key, cell)
      if (entry !== null) add(entry)
    }
  }
  for (const entry of externalLinkFormulaValues(state)) add(entry)
  return [...values.values()]
}

function dedupeFormulaValues(values: RecalculatedFormulaValue[]): RecalculatedFormulaValue[] {
  const byCell = new Map<string, RecalculatedFormulaValue>()
  for (const value of values) {
    byCell.set(value.sheetId + '|' + value.row + ':' + value.column, value)
  }
  return [...byCell.values()]
}

const CACHE_COMPARE_MAX = 50_000

function agreesWithCache(cache: string | number | boolean, live: CellScalar): boolean {
  if (typeof cache === 'number' && typeof live === 'number') {
    if (!Number.isFinite(live)) return false
    return Math.abs(cache - live) <= 1e-9 * Math.max(1, Math.abs(cache), Math.abs(live))
  }
  return cache === live
}

interface PendingFormulaRead {
  readonly key: string
  readonly address: string
  readonly row: number
  readonly column: number
  readonly cache?: string | number | boolean
}

function locateKey(key: string): { address: string; row: number; column: number } | null {
  const [rowText, columnText] = key.split(':')
  const row = Number(rowText)
  const column = Number(columnText)
  if (!Number.isInteger(row) || !Number.isInteger(column) || row < 0 || column < 0) return null
  return { address: formatAddress(row, column), row, column }
}

function hasCoordinateShift(state: LazyWorkbookState, sheetId: string): boolean {
  const ops = state.editJournal.structuralOps.get(sheetId)
  return ops !== undefined && ops.some((op) => COORDINATE_SHIFTING_OPS.has(op.kind))
}

function formulaTextOf(
  state: LazyWorkbookState,
  sheetId: string,
  pending: PendingFormulaRead,
): string | undefined {
  return (
    state.formulaText.get(sheetId)?.get(pending.key) ??
    state.sharedFormulaGroups.get(sheetId)?.textAt(pending.row, pending.column)
  )
}

export function liveFormulaCacheValues(
  state: LazyWorkbookState,
  read: (addresses: string[], sheetId: string) => Record<string, CellState>,
): RecalculatedFormulaValue[] {
  const journalCells = new Map<string, Set<string>>()
  const journalFormulaCells = new Map<string, string[]>()

  let hasEdits = false
  for (const [sheetId, cells] of state.editJournal.cells) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    let owned = journalCells.get(sheetId)
    if (!owned) {
      owned = new Set()
      journalCells.set(sheetId, owned)
    }
    for (const [key, entry] of cells) {
      owned.add(key)
      if (entry.hasValue || entry.formula !== undefined) hasEdits = true
      if (entry.formula !== undefined) {
        const formulas = journalFormulaCells.get(sheetId)
        if (formulas) formulas.push(key)
        else journalFormulaCells.set(sheetId, [key])
      }
    }
  }

  const reads = new Map<string, PendingFormulaRead[]>()
  const queue = (sheetId: string, key: string, cache?: string | number | boolean): void => {
    const at = locateKey(key)
    if (at === null) return
    const pending: PendingFormulaRead = cache === undefined ? { key, ...at } : { key, ...at, cache }
    const list = reads.get(sheetId)
    if (list) list.push(pending)
    else reads.set(sheetId, [pending])
  }
  for (const [sheetId, keys] of journalFormulaCells) {
    for (const key of keys) queue(sheetId, key)
  }
  let compared = 0
  compare: for (const [sheetId, cells] of state.formulaText) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue

    if (hasCoordinateShift(state, sheetId)) continue
    const cached = state.cachedFormulaValues.get(sheetId)
    if (!cached) continue
    const owned = journalCells.get(sheetId)
    const overlay = state.recalc?.overlay.get(sheetId)
    const external = state.recalc?.externalOverlay.get(sheetId)
    for (const key of cells.keys()) {
      if (owned?.has(key)) continue

      if (overlay?.has(key) || external?.has(key)) continue
      const cache = cached.get(key)
      if (cache === undefined) continue
      if (compared >= CACHE_COMPARE_MAX) break compare
      compared++
      queue(sheetId, key, cache)
    }
  }

  const values: RecalculatedFormulaValue[] = []
  for (const [sheetId, pending] of reads) {
    let cells: Record<string, CellState>
    try {
      cells = read(
        pending.map((entry) => entry.address),
        sheetId,
      )
    } catch {
      continue
    }
    for (const entry of pending) {
      const cell = cells[entry.address]

      if (!cell || cell.formula === undefined) continue
      const live = modelCellValue(cell)

      if (live === null || live === undefined || live === '#ERROR!') continue
      if (entry.cache !== undefined) {
        if (agreesWithCache(entry.cache, live)) continue

        const formatted = typeof live === 'string' ? live : String(live)
        const formulaText = formulaTextOf(state, sheetId, entry)
        if (recalcResultKeepsCache(formatted, formulaText, entry.cache, hasEdits)) continue
      }
      values.push({
        sheetId,
        row: entry.row,
        column: entry.column,
        value: isErrorResult(live) ? { error: live } : live,
      })
    }
  }
  return values
}

export interface SaveOutcome {
  ok: boolean

  path?: string

  error?: string

  reason?: 'no-edits'
}

export function captureWorkbookSaveRequest(ctx: SaveContext) {
  const state = ctx.lazyWorkbookRef.current
  if (!state) throw new Error('DOCUMENT_NOT_READY: no native workbook session')
  const edits = toSaveEdits(state.editJournal)
  const cellsAtSave = snapshotJournalCells(state.editJournal)
  const bulkConstantFills = toSaveBulkConstantFills(state.editJournal)
  const structuralOps = toSaveStructuralOps(state.editJournal)
  const chartEdits = toSaveChartEdits(state.editJournal)
  const visualEdits = toSaveVisualEdits(state.editJournal)
  const visualAdditions = toSaveVisualAdds(state.editJournal)
  const cellImageAdditions = toSaveCellImageAdds(state.editJournal)
  const tableAdditions = toSaveTableAdds(state.editJournal)
  const tableEdits = toSaveTableEdits(state.editJournal)
  const pivotAdditions = toSavePivotAdds(state.editJournal)
  const sparklineAdditions = toSaveSparklineAdds(state.editJournal)
  const sheetOps = toSaveSheetOps(state.editJournal)
  const hyperlinkEdits = toSaveHyperlinkEdits(state.editJournal)
  const filterStates = collectFilterStates(ctx.univerRef.current, state)
  const cfStates = collectCfStates(ctx.univerRef.current, state)
  const dvStates = collectDvStates(ctx.univerRef.current, state)
  const sheetProtections = [...state.editJournal.sheetProtection]
    .filter(([sheetId]) => !isSheetRemoved(state.editJournal, sheetId))
    .map(([sheetId, desired]) => ({
      sheetId,
      protected: desired.protected,
      allow: desired.allow,
      password: desired.password,
      verified: true,
    }))
  const pageSetupStates = toSavePageSetupStates(state.editJournal)
  const noteStates = collectNoteStates(ctx.univerRef.current, state)
  const pivotCacheRefreshPaths = [...state.editJournal.pivotCacheRefresh]

  const pivotRefreshUpdates = [...state.editJournal.pivotRefreshUpdates].map(
    ([cachePath, update]) => ({
      cachePath,
      sheetId: update.sheetId,
      newOutputRef: update.newOutputRef,
      ...(update.relayout === undefined ? {} : { relayout: update.relayout }),
    }),
  )
  const definedNamesState = collectDefinedNamesState(ctx.univerRef.current, state)
  const workbookProtectionState =
    state.editJournal.workbookProtection.desired === null
      ? null
      : { lockStructure: state.editJournal.workbookProtection.desired }
  const protectedRangeStates = [...state.editJournal.protectedRangesDirty]
    .filter((sheetId) => !isSheetRemoved(state.editJournal, sheetId))
    .map((sheetId) => ({
      sheetId,
      ranges: (state.sheetProtectedRanges.get(sheetId) ?? []).map(({ name, sqref, password }) => ({
        name,
        sqref,
        ...(password ? { password } : {}),
      })),
    }))
  const themeState =
    state.editJournal.theme.colors === undefined && state.editJournal.theme.fonts === undefined
      ? null
      : {
          ...(state.editJournal.theme.colors === undefined
            ? {}
            : { colors: state.editJournal.theme.colors }),
          ...(state.editJournal.theme.fonts === undefined
            ? {}
            : { fonts: state.editJournal.theme.fonts }),
        }

  const journaledValues = ctx.readCells ? verifiedFormulaValues(ctx.readCells) : []

  const refreshedValues = ctx.readCells ? liveFormulaCacheValues(state, ctx.readCells) : []

  const formulaValues = dedupeFormulaValues([
    ...recalculatedFormulaValues(state),
    ...refreshedValues,
    ...journaledValues,
  ])

  const redactionStates =
    (ctx.redactionStates?.() ?? null)?.map((state) => ({
      sheetName: state.sheetName,
      marks: state.marks.map((mark) => ({ ...mark })),
    })) ?? null

  const slicerState = ctx.slicerState?.() ?? null

  const externalLinkOps = ctx.externalLinkOps?.() ?? null
  const sheetOrder =
    sheetOps.length === 0
      ? []
      : (ctx.univerRef.current?.univerAPI
          .getActiveWorkbook()
          ?.getSheets()
          .map((sheet) => sheet.getSheetId()) ?? [])
  if (sheetOps.length && !sheetOrder.length) throw new Error(t('appSheetOrderReadFailed'))
  return {
    cellsAtSave,
    request: structuredClone({
      sessionId: state.file.sessionId,
      mode: 'save' as const,
      restoreWriteBack: true,
      edits,
      bulkConstantFills,
      structuralOps,
      chartEdits,
      visualEdits,
      visualAdditions,
      cellImageAdditions,
      tableAdditions,
      tableEdits,
      pivotAdditions,
      sheetOps,
      sheetOrder,
      filterStates,
      hyperlinkEdits,
      cfStates,
      dvStates,
      pageSetupStates,
      noteStates,
      pivotCacheRefreshPaths,
      pivotRefreshUpdates,
      sheetProtections,
      sparklineAdditions,
      formulaValues,
      definedNamesState,
      themeState,
      workbookProtectionState,
      protectedRangeStates,
      redactionStates,
      slicerState,
      externalLinkOps,
    }),
  }
}

export async function handleSave(
  ctx: SaveContext,
  mode: 'save' | 'save-as' | 'recovery',
  quiet = false,
  explicitTarget?: { path: string; overwrite: boolean },
  defaultName?: string,
): Promise<SaveOutcome> {
  const state = ctx.lazyWorkbookRef.current

  const viewAtSave = (() => {
    const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    if (!workbook || !sheet) return null

    const range = (() => {
      try {
        return workbook.getActiveRange()
      } catch {
        return null
      }
    })()

    const anchor = getScrollAnchor(workbook, sheet)
    const row = range?.getRow() ?? 0
    const column = range?.getColumn() ?? 0
    return {
      sheetId: sheet.getSheetId(),
      row,
      column,
      viewRow: anchor?.row ?? row,
      viewColumn: anchor?.column ?? column,
    }
  })()
  if (!state) {
    if (mode !== 'recovery') ctx.setMessage(t('appDemoNoSave'))
    return { ok: false }
  }
  const previouslyCommitted = committedNeedsReopen.get(state)
  if (previouslyCommitted && mode === 'save') {
    ctx.setMessage(previouslyCommitted)
    return {ok: false, error: previouslyCommitted}
  }
  let nativeCapture: ReturnType<typeof captureWorkbookSaveRequest>
  try {
    nativeCapture = captureWorkbookSaveRequest(ctx)
  } catch (error) {
    const failed = error instanceof Error ? error.message : t('appFilterSnapshotFailed')
    ctx.setMessage(failed)
    if (mode !== 'recovery' && !quiet) showToast(failed, 'error')
    return { ok: false }
  }
  const { cellsAtSave } = nativeCapture
  const {
    edits,
    bulkConstantFills,
    structuralOps,
    chartEdits,
    visualEdits,
    visualAdditions,
    cellImageAdditions,
    tableAdditions,
    tableEdits,
    pivotAdditions,
    sheetOps,
    sheetOrder,
    filterStates,
    hyperlinkEdits,
    cfStates,
    dvStates,
    pageSetupStates,
    noteStates,
    pivotCacheRefreshPaths,
    pivotRefreshUpdates,
    sheetProtections,
    sparklineAdditions,
    formulaValues,
    definedNamesState,
    themeState,
    workbookProtectionState,
    protectedRangeStates,
    redactionStates,
    slicerState,
    externalLinkOps,
  } = nativeCapture.request

  const sheetStructureOps = sheetOps.filter((op) => op.kind !== 'set-sheet-tab-color')
  const hasShifts = structuralOps.length > 0 || sheetStructureOps.length > 0
  const heldPivots = hasShifts ? pivotAdditions : []
  const heldTables = structuralOps.length > 0 ? tableAdditions : []

  const heldTableEdits =
    structuralOps.length > 0 ? tableEdits.filter((edit) => edit.area !== undefined) : []
  const heldNames = hasShifts ? definedNamesState : null

  const heldSlicerState = hasShifts ? slicerState : null
  const splitSave =
    heldPivots.length > 0 ||
    heldTables.length > 0 ||
    heldTableEdits.length > 0 ||
    heldNames !== null ||
    heldSlicerState !== null
  const total =
    edits.length +
    bulkConstantFills.length +
    structuralOps.length +
    chartEdits.length +
    sheetOps.length +
    filterStates.length +
    hyperlinkEdits.length +
    cfStates.length +
    dvStates.length +
    pageSetupStates.length +
    noteStates.length +
    pivotCacheRefreshPaths.length +
    sheetProtections.length +
    (definedNamesState === null ? 0 : 1) +
    (workbookProtectionState === null ? 0 : 1) +
    (themeState === null ? 0 : 1) +
    protectedRangeStates.length +
    visualAdditions.length +
    cellImageAdditions.length +
    visualEdits.length +
    tableAdditions.length +
    tableEdits.length +
    pivotAdditions.length +
    sparklineAdditions.length +

    (redactionStates?.length ?? 0) +
    (slicerState === null ? 0 : 1) +

    (externalLinkOps === null ? 0 : 1) +

    externalLinkFormulaValueCount(state)

  const restoreWriteBack =
    mode === 'save' && (state.file.restoredFromRecovery === true || ctx.forceWriteBack?.() === true)

  const firstSaveAs = mode === 'save' && state.file.unsavedNew === true && !quiet
  if (total === 0 && mode !== 'save-as' && !restoreWriteBack && !firstSaveAs) {

    if (mode !== 'recovery' && !quiet) ctx.setMessage(t('appNoEditsToSave'))
    return { ok: false, reason: 'no-edits' }
  }

  let csvContent: string | undefined
  if (mode === 'save' && state.file.csvPath !== undefined) {
    const csvPath = state.file.csvPath
    const openedSheetId = state.file.sheets?.[0]?.id
    const liveSheets = ctx.univerRef.current?.univerAPI.getActiveWorkbook()?.getSheets()
    // CSV has no sheet identity on disk. Once the original sole sheet is no
    // longer the only one, ordinary Save must never silently discard other sheets.
    if (liveSheets && (liveSheets.length !== 1 || liveSheets[0]?.getSheetId() !== openedSheetId)) {
      if (quiet) return { ok: false }
      return await handleSave(ctx, 'save-as', quiet, explicitTarget, defaultName)
    }

    if (!confirmedCsvSaves.has(csvPath)) {
      const choice = await window.desktopApi.confirmCsvSave()
      if (choice === 'cancel') {
        ctx.setMessage(t('appSaveCanceled'))
        return { ok: false }
      }
      if (choice === 'xlsx') {
        return await handleSave(ctx, 'save-as', quiet, explicitTarget)
      }
      if (state.flags.preloadComplete) confirmedCsvSaves.add(csvPath)
    }
    if (!state.flags.preloadComplete) {
      ctx.setMessage(t('appCsvExportNeedsFullLoad'))
      return { ok: false }
    }
    const active = activeCsvSheet(ctx.univerRef.current)
    const runtime = ctx.univerRef.current
    const serialized =
      active === null || runtime === null || active.sheetCount !== 1 ||
      openedSheetId === undefined || active.sheet.getSheetId() !== openedSheetId
        ? null
        : serializeActiveSheetCsv(
            active.sheet,
            state,
            cellPatternLookup(runtime, active.sheet.getSheetId(), state.file.date1904 === true),
          )
    if (serialized === 'too-large') {
      ctx.setMessage(t('appCsvExportTooLarge'))
      return { ok: false }
    }
    if (serialized === null) {
      ctx.setMessage(t('appSaveFailed'))
      return { ok: false }
    }
    csvContent = serialized
  }

  let staged: StagedEdits
  try {
    staged = await stageEditsForSave(window.desktopApi, state.file.sessionId, edits)
  } catch (error: unknown) {
    if (mode === 'recovery') return { ok: false }
    const message = stripIpcErrorWrapper(error instanceof Error ? error.message : '')
    const failed = message || t('appSaveFailed')
    ctx.setMessage(failed)
    if (!quiet) showToast(failed, 'error')
    return { ok: false }
  }
  const payload = {
    sessionId: state.file.sessionId,
    mode: mode === 'recovery' ? ('save' as const) : mode,

    ...(explicitTarget
      ? { targetPath: explicitTarget.path, overwrite: explicitTarget.overwrite }
      : {}),
    edits: staged.edits,
    bulkConstantFills,
    ...(staged.editsTransferId === undefined ? {} : { editsTransferId: staged.editsTransferId }),
    structuralOps,
    chartEdits,
    visualEdits,
    visualAdditions,
    cellImageAdditions,
    tableAdditions,
    tableEdits,
    pivotAdditions,
    sheetOps,
    sheetOrder,
    filterStates,
    hyperlinkEdits,
    cfStates,
    dvStates,
    pageSetupStates,
    noteStates,
    pivotCacheRefreshPaths,
    pivotRefreshUpdates,
    sheetProtections,
    sparklineAdditions,
    formulaValues,
    definedNamesState,
    themeState,
    workbookProtectionState,
    protectedRangeStates,
    redactionStates,
    slicerState,
    externalLinkOps,
  }
  if (mode === 'recovery') {

    const written = await window.desktopApi.writeWorkbookRecovery(payload).catch(async () => {
      await abortStagedEditsTransfer(
        window.desktopApi,
        state.file.sessionId,
        staged.editsTransferId,
      )
      return { ok: false }
    })
    return { ok: written.ok === true }
  }
  try {
    ctx.setMessage(t('appSavingEdits', { count: total }))
    const result = await window.desktopApi.saveWorkbookEdits({
      sessionId: state.file.sessionId,
      mode,
      ...(restoreWriteBack ? { restoreWriteBack: true } : {}),
      ...(quiet ? { quiet: true } : {}),
      ...(csvContent === undefined ? {} : { csvContent, csvSheetId: state.file.sheets[0]!.id }),

      ...(defaultName === undefined ? {} : { defaultName }),

      ...(explicitTarget
        ? { targetPath: explicitTarget.path, overwrite: explicitTarget.overwrite }
        : {}),
      edits: staged.edits,
      bulkConstantFills,
      ...(staged.editsTransferId === undefined ? {} : { editsTransferId: staged.editsTransferId }),
      structuralOps,
      chartEdits,
      visualEdits,
      visualAdditions,
      cellImageAdditions,
      tableAdditions,
      tableEdits,
      pivotAdditions,
      sheetOps,
      sheetOrder,
      filterStates,
      hyperlinkEdits,
      cfStates,
      dvStates,
      pageSetupStates,
      noteStates,
      pivotCacheRefreshPaths,
      pivotRefreshUpdates,
      sheetProtections,
      sparklineAdditions,
      formulaValues,
      definedNamesState,
      themeState,
      workbookProtectionState,
      protectedRangeStates,
      redactionStates,

      slicerState,
      externalLinkOps,
    })
    if (ctx.lazyWorkbookRef.current !== state) {
      if (!result.canceled) discardUnadoptedSave(result.file)
      return { ok: false }
    }
    if (result.canceled) {
      if (result.csvSaveAsPath !== undefined) {

        await handleExportCsv(
          {
            univerRef: ctx.univerRef,
            lazyWorkbookRef: ctx.lazyWorkbookRef,
            setMessage: ctx.setMessage,
            requestSaveAs: () => void handleSave(ctx, 'save-as', quiet),
          },
          result.csvSaveAsPath,
        )
        return { ok: false }
      }
      ctx.setMessage(t('appSaveCanceled'))
      return { ok: false }
    }
    // Both phases are complete on disk before the main process acknowledges this snapshot.
    stashUndoCarry(
      !splitSave && sheetStructureOps.length === 0 && !hasPendingUndoCarry()
        ? captureUndoCarry(ctx.univerRef.current, result.file.sha256)
        : null,
    )
    try {
      const captureStillCompatible = () => {
        if (ctx.lazyWorkbookRef.current !== state) return false
        try {
          return nonCellOperations(captureWorkbookSaveRequest(ctx).request) === nonCellOperations(nativeCapture.request)
        } catch { return false }
      }
      if (!captureStillCompatible() ||
          !(await reopenCarryingLateEdits(ctx, state, cellsAtSave, result.file, sheetOps, viewAtSave, captureStillCompatible)))
        throw new Error('reopen failed')
    } catch {
      stashUndoCarry(null)
      ctx.stashViewRestore(null)
      if (ctx.lazyWorkbookRef.current === state) discardUnadoptedSave(result.file)
      const message = t('appCommittedReopen', {path: result.file.csvPath ?? result.file.path ?? state.file.path ?? ''})
      committedNeedsReopen.set(state, message)
      ctx.setMessage(message)
      if (!quiet) showToast(message, 'error')
      return {ok: false, error: message}
    }
    const saved = t('appSaved')
    ctx.setMessage(saved)
    if (!quiet) showToast(saved)
    return { ok: true, ...(result.file.path !== undefined ? { path: result.file.path } : {}) }
  } catch (error: unknown) {

    await abortStagedEditsTransfer(window.desktopApi, state.file.sessionId, staged.editsTransferId)
    const message = stripIpcErrorWrapper(error instanceof Error ? error.message : '')
    const failed = localizeSaveError(message) ?? (message || t('appSaveFailed'))
    if (message.includes('SAVE_COMMITTED_REOPEN:')) committedNeedsReopen.set(state, failed)
    ctx.setMessage(failed)
    if (!quiet) showToast(failed, 'error')
    return { ok: false, error: message || failed }
  }
}

function nonCellOperations(request: WorkbookSaveRequest): string {
  // Formula caches may update on recalculation; the journal contains cell edits.
  const { edits: _edits, formulaValues: _formulaValues, ...other } = request
  return JSON.stringify(other)
}

function discardUnadoptedSave(file: WorkbookFile) {
  void window.desktopApi.closeWorkbook?.(file.sessionId).catch(() => undefined)
}

async function reopenCarryingLateEdits(
  ctx: SaveContext,
  state: LazyWorkbookState,
  cellsAtSave: JournalCellSnapshot,
  file: WorkbookFile,
  ops: WorkbookSaveRequest['sheetOps'],
  view: Parameters<SaveContext['stashViewRestore']>[0],
  canReplace: () => boolean,
): Promise<boolean> {
  const sheetRemap = reopenedSheetRemap(state.file.sheets, file.sheets, ops)
  if (!sheetRemap) return false
  const active = view && sheetRemap(view.sheetId)
  ctx.stashViewRestore(view && active ? { ...view, sheetId: active } : null)
  if ((await ctx.openLazyWorkbook(file, { canReplace })) === false) return false
  const next = ctx.lazyWorkbookRef.current
  if (!next || next === state) return true
  if (carryLateJournalCells(state.editJournal, cellsAtSave, next.editJournal, sheetRemap) > 0) {
    ctx.setPendingEdits?.(journalSize(next.editJournal))
  }
  return true
}

export function reopenedSheetRemap(
  before: readonly { id: string; name: string }[] | undefined,
  after: readonly { id: string; name: string }[] | undefined,
  ops: WorkbookSaveRequest['sheetOps'],
): ((oldId: string) => string | undefined) | null {
  const names = new Map((before ?? []).map(s => [s.id, s.name]))
  for (const op of ops) {
    if (op.kind === 'rename-sheet') names.set(op.sheetId, op.newName)
    else if (op.kind === 'add-sheet' || op.kind === 'duplicate-sheet') names.set(op.sheetId, op.name)
    else if (op.kind === 'remove-sheet') names.delete(op.sheetId)
  }
  const ids = new Map((after ?? []).map(s => [s.name, s.id]))
  if ([...names.values()].some(name => !ids.has(name))) return null
  return (oldId: string) => names.size === 0 ? oldId : ids.get(names.get(oldId) ?? '')
}

export function stripIpcErrorWrapper(message: string): string {
  return message.replace(/^Error invoking remote method '[^']+': (?:Error: )?/, '')
}

const SAVE_ERROR_PATTERNS = [
  ['cannot shift here', 'appStructuralShiftBlocked'],
  ['Multi-select list rules', 'appSaveErrMultiSelectList'],
  ['extended conditional formatting (x14)', 'appSaveErrX14Cf'],
  ['data-bar extension format (x14)', 'appSaveErrX14Cf'],
  ['A new pivot cannot be saved together with sheet management', 'appSaveErrPivotWithSheetOps'],
  ['A new pivot cannot be saved together with row/column', 'appSaveErrPivotWithRowCol'],
  ['A new table cannot be saved together with row/column', 'appSaveErrTableWithRowCol'],
  ['Defined-name edits cannot be saved together', 'appSaveErrNamesWithStructural'],

  ['The workbook changed on disk while saving', 'appSaveErrChangedOnDisk'],
  ['The save target is locked by another program', 'appSaveErrTargetLocked'],
  ['style edits cannot be saved', 'appSaveErrStylesheetLimited'],
  ['Saving would change the workbook package structure', 'appSaveErrPackageGuard'],
  ['charts support', 'appSaveErrChartUnsupported'],
  ['Converting a', 'appSaveErrChartUnsupported'],
  ['Replacing series on a', 'appSaveErrChartUnsupported'],
  ['overlaps the moved rows', 'appSaveErrMoveOverlap'],
  ['Moving the header row of table', 'appSaveErrMoveOverlap'],
  ['Moving the totals row of table', 'appSaveErrMoveOverlap'],
] as const

export function localizeSaveError(message: string): string | null {
  const saved = /SAVE_COMMITTED_REOPEN: ([^\r\n]+)/.exec(message)?.[1]
  if (saved) return t('appCommittedReopen', {path: saved})
  const hit = SAVE_ERROR_PATTERNS.find(([pattern]) => message.includes(pattern))
  return hit ? t(hit[1]) : null
}
