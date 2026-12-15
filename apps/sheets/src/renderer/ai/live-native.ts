import { z } from 'zod'
import { offsetFormulaRefs } from '@neuprose/xlsx-gateway/domain/formula-shift'
import type { LiveAuthorityWriteTool } from '@neuprose/electron-utils/agent-workspace-live'
import type { AgentWorkspaceRequest } from '@neuprose/electron-utils/agent-workspace-wire'
import { BorderStyleTypes, CellValueType, type IRange, type IStyleData } from '@univerjs/core'
import { FormulaDataModel } from '@univerjs/engine-formula'
import { AgentWorkspaceAuthorityError } from '@neuprose/electron-utils/agent-workspace-wire'
import type { LiveAuthoritySource } from '@neuprose/electron-utils/agent-workspace-live'
import type { CellFormatPatch } from '@neuprose/xlsx-gateway/domain/workbook-dsl'
import { columnIndex, columnLabel, parseRange } from '@neuprose/xlsx-gateway/domain/cell-address'
import { buildChartVisual } from '@neuprose/xlsx-gateway/domain/chart-visual'
import { computeSortedRowOrder } from '@neuprose/xlsx-gateway/domain/sort-range'
import { MAX_PATCH_ENTRY_BYTES } from '../../shared/desktop-api'
import { beginUndoBatch } from '../op-executor'
import { lazyGateFailure, structuralDeleteFormulaErrorSync } from '../plan-operations'
import {
  applyFormatPatchToRange,
  ensureSheetFileState,
  pushVisualUndo,
  queueVisualInstall,
  readChartGridValues,
  readCopySourceDirect,
  workbookStructureLocked,
} from '../univer-sync'
import { journalSize, recordVisualAdd, removeVisualAdd } from '../edit-journal'
import { effectiveSheetProtection } from '../sheet-protection'
import type { UniverWorksheet } from '../univer-state'
import type { SaveGate } from '../save-scheduler'
import { createSheetsNativeSaveAdapter } from './live-save'
import { createSheetsNativeCheckpoint } from './native-checkpoint'
import { createSheetsLiveFocus, type SheetsFocusRange } from './live-focus'
import {
  getActiveSheetInfo,
  readSheetFeatures,
  redactionsOf,
  type WorkbookReadContext,
} from './workbook-readers'
import { placeholderSource } from './redact'
import {
  selectionPreview,
  type SelectionPreviewLayout,
  type SelectionPreviewStyle,
} from './selection-preview'
import {
  createSheetsLiveAuthority,
  sheetsLiveRangeSchema,
  normalizeSheetsFormatEntries,
  type SheetsLiveAddSheet,
  type SheetsLiveAutofitColumns,
  type SheetsLiveDeleteSheet,
  type SheetsLiveFormat,
  type SheetsLiveFreezePanes,
  type SheetsLivePatch,
  type SheetsLiveRange,
  type SheetsLiveRenameSheet,
  type SheetsLiveSortRange,
} from './live-authority'
import { WORKBOOK_TOOLS, executeWorkbookTool, type SheetsSkillDeps } from './tools'
import { sheetsVisual } from './live-visual'

function refuse(code: string, message: string): never {
  throw new AgentWorkspaceAuthorityError(code, message)
}
function canonical(value: unknown): string {
  return JSON.stringify(value, (_key, item) =>
    item instanceof Map ? [...item.entries()] : item instanceof Set ? [...item] : item,
  )
}

function previewStyle(style: IStyleData | null | undefined, value: unknown): SelectionPreviewStyle {
  const safeColor = (color: unknown) =>
    typeof color === 'string' && /^(#[0-9a-fA-F]{3,8}|rgba?\([\d ,.%]+\))$/.test(color) ? color : undefined
  const family = style?.ff?.replace(/[^\p{L}\p{N} \-_.]/gu, '').slice(0, 100)
  const borders: NonNullable<SelectionPreviewStyle['borders']> = {}
  const sides = [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']] as const
  for (const [source, target] of sides) {
    const edge = style?.bd?.[source]
    if (!edge || edge.s === BorderStyleTypes.NONE) continue
    const width = edge.s === BorderStyleTypes.THICK ? 3 :
      [BorderStyleTypes.MEDIUM, BorderStyleTypes.MEDIUM_DASHED, BorderStyleTypes.MEDIUM_DASH_DOT, BorderStyleTypes.MEDIUM_DASH_DOT_DOT].includes(edge.s) ? 2 : 1
    borders[target] = { width, color: safeColor(edge.cl?.rgb) ?? '#000000' }
  }
  return {
    fontFamily: family || undefined,
    fontSize: style?.fs,
    bold: style?.bl === 1,
    italic: style?.it === 1,
    underline: style?.ul?.s === 1,
    strike: style?.st?.s === 1,
    color: safeColor(style?.cl?.rgb),
    background: safeColor(style?.bg?.rgb),
    horizontal: style?.ht ?? undefined,
    vertical: style?.vt ?? undefined,
    wrap: style?.tb === 3,
    numeric: typeof value === 'number',
    boolean: typeof value === 'boolean',
    borders,
  }
}
export function createNativeSheetsLiveAuthority(options: {
  skillDeps?(): SheetsSkillDeps
  renderPdf?(): Promise<Uint8Array>
  context(): WorkbookReadContext
  isEditing(): boolean
  changed(count: number): void
  cellsCommitted?(location: string): void
  captureSavePayload?(): unknown
  saveGate?: SaveGate
  forceDirty?(): boolean
  nativeSaved?(): void
  focusSelection?(): SheetsFocusRange | null
  focusSelectionLabel?(): string | undefined
  focusSelectionExcerpt?(): string | undefined
  checkpointSide?: {
    capture(): Record<string, unknown>
    restore(side: Record<string, unknown>): void
    beforeRestore?(): void
    restoredDirty(): void
  }
}) {
  let revisionSerial = 0,
    prior = '',
    structureSerial = 0,
    priorStructure = ''
  const live = () => {
    const ctx = options.context()
    const runtime = ctx.univerRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    if (!runtime || !workbook) refuse('DOCUMENT_NOT_READY', 'Workbook is not open')
    return { ctx, runtime, workbook, state: ctx.lazyWorkbookRef.current }
  }
  const structureRevision = () => {
    const { workbook, state } = live()
    const next = canonical([
      workbook.getId(),
      state?.generation,
      workbook
        .getSheets()
        .map((s) => [
          s.getSheetId(),
          s.getSheetName(),
          s.getMaxRows(),
          s.getMaxColumns(),
          s.getMergedRanges().map((r) => r.getRange()),
        ]),
      state?.editJournal.structuralOps,
    ])
    if (next !== priorStructure) {
      priorStructure = next
      structureSerial++
    }
    return `sheets-structure-${structureSerial}`
  }
  const liveInfo = () => {
    const { ctx, state, workbook } = live()
    const info = getActiveSheetInfo(ctx)
    if (state) return info
    return {
      ...info,
      sheets: workbook.getSheets().map((sheet) => {
        let rows = 0,
          columns = 0
        sheet
          .getSheet()
          .getCellMatrix()
          .forValue((row, column, cell) => {
            if (cell?.v != null || cell?.f || cell?.p?.body?.dataStream) {
              rows = Math.max(rows, row + 1)
              columns = Math.max(columns, column + 1)
            }
          })
        return { id: sheet.getSheetId(), name: sheet.getSheetName(), rows, columns }
      }),
    }
  }
  const spillRanges = () => {
    const { runtime, workbook } = live()
    const bySheet =
      runtime.univer.__getInjector().get(FormulaDataModel).getArrayFormulaRange()[
        workbook.getId()
      ] ?? {}
    return bySheet as Record<string, Record<number, Record<number, IRange>>>
  }
  const currentRevision = () => {
    const { ctx, workbook, state } = live()

    const next = canonical([
      structureRevision(),
      state?.file.sessionId,
      state?.editJournal,
      !state || state.flags.preloadComplete ? workbook.save() : null,
      ctx.redactionIndexRef?.current,
      options.isEditing(),
      state && options.captureSavePayload ? options.captureSavePayload() : null,
    ])
    if (next !== prior) {
      prior = next
      revisionSerial++
    }
    return `sheets-live-${revisionSerial}`
  }
  const snapshot = () => {
    const { ctx, workbook, state } = live()
    return {
      kind: 'sheets',
      workbookId: workbook.getId(),
      title: state?.file.name ?? 'Untitled',
      structureRevision: structureRevision(),
      ...liveInfo(),
      dateSystem: state?.file.date1904 ? '1904' : '1900',
      locale: workbook.save().locale,
      formulaDialect: 'Excel A1',
      decimalSeparator: '.',
      calculation: 'unknown',
      features: readSheetFeatures(ctx),
      capabilities: {
        readRange: true,
        patchCells: true,
        formatCells: true,
        addSheet: true,
        renameSheet: true,
        deleteSheet: true,
        sortRange: true,
        freezePanes: true,
        autofitColumns: true,
        insertChart: true,
        sourceRead: true,
        synchronousWrites: [
          'literal',
          'formula',
          'clear-content',
          'format',
          'add-sheet',
          'rename-sheet',
          'delete-sheet',
          'sort-range',
          'freeze-panes',
          'autofit-columns',
          'insert-chart',
        ],
        unsupportedWrites: ['pivot'],
      },
    }
  }
  const readRange = async (
    area: SheetsLiveRange,
    collectPreviewLayout?: (layout: SelectionPreviewLayout) => void,
  ) => {
    const { ctx, workbook, state } = live()
    const worksheet = workbook.getSheetBySheetId(area.sheetId)
    const dimensions = (s: typeof worksheet & {}) => ({ sheetId: s.getSheetId(), sheetName: s.getSheetName(), maxRows: s.getMaxRows(), maxColumns: s.getMaxColumns() })
    if (!worksheet) refuse('INVALID_ARGUMENT', `Unknown sheetId. Available: ${JSON.stringify(workbook.getSheets().map(dimensions))}`)
    if (area.rowEnd > worksheet.getMaxRows() || area.columnEnd > worksheet.getMaxColumns())
      refuse('INVALID_ARGUMENT', `Range exceeds worksheet bounds: ${JSON.stringify(dimensions(worksheet))}`)
    const bounds = {
      startRow: area.rowStart,
      endRow: area.rowEnd - 1,
      startColumn: area.columnStart,
      endColumn: area.columnEnd - 1,
    }
    let direct: Awaited<ReturnType<typeof readCopySourceDirect>> = null
    if (
      state &&
      !state.flags.preloadComplete &&
      state.file.sheets.some((s) => s.id === area.sheetId)
    ) {
      direct = await readCopySourceDirect(ctx.lazyWorkbookRef, area.sheetId, bounds, () => {})
      if (!direct)
        refuse('SOURCE_INCOMPLETE', 'The sidecar has not indexed the requested source range')
      if (
        (state.editJournal.structuralOps.get(area.sheetId)?.length ?? 0) > 0 &&
        state.formulaText.size
      )
        refuse(
          'SOURCE_INCOMPLETE',
          'Formula references after streamed structural edits require a complete workbook load',
        )
    }
    const protection = state ? effectiveSheetProtection(state, area.sheetId) : null
    const cells: Record<string, unknown>[] = []
    const styles: { row: number; column: number; style: SelectionPreviewStyle; withheld: boolean }[] = []
    const hiddenRows: number[] = [],
      filteredRows: number[] = []
    const merged = worksheet.getMergedRanges().map((r) => r.getRange())
    const spills = Object.values(spillRanges()[area.sheetId] ?? {}).flatMap((row) =>
      Object.values(row),
    )
    for (let row = area.rowStart; row < area.rowEnd; row++) {
      if (!worksheet.getSheet().getRowRawVisible(row)) hiddenRows.push(row)
      if (worksheet.getSheet().isRowFiltered(row)) filteredRows.push(row)
      for (let column = area.columnStart; column < area.columnEnd; column++) {
        const address = `${columnLabel(column)}${row + 1}`
        const one = worksheet.getRange(row, column, 1, 1)
        const native = one.getCellDatas()[0]?.[0]
        const backing = direct?.[row - area.rowStart]?.[column - area.columnStart]
        const withheld = redactionsOf(ctx).labelAt(area.sheetId, row, column)
        const formula =
          withheld === null ? (backing ? (backing.f ?? backing.fileFormula) : native?.f) : undefined
        const raw =
          withheld !== null
            ? placeholderSource(withheld)
            : backing
              ? backing.v
              : (native?.v ?? native?.p?.body?.dataStream?.replace(/\r\n$/, '') ?? null)
        const text =
          withheld !== null
            ? placeholderSource(withheld)
            : backing
              ? String(raw ?? '')
              : (one.getDisplayValues()[0]?.[0] ?? String(raw ?? ''))
        if (collectPreviewLayout) {
          const style = (backing?.s as IStyleData | null | undefined) ?? one.getCellStyleData()
          styles.push({ row, column, style: previewStyle(style, raw), withheld: withheld !== null })
        }
        const merge = merged.find(
          (m) =>
            row >= m.startRow &&
            row <= m.endRow &&
            column >= m.startColumn &&
            column <= m.endColumn,
        )
        const spill = spills.find(
          (r) =>
            row >= r.startRow &&
            row <= r.endRow &&
            column >= r.startColumn &&
            column <= r.endColumn,
        )
        const numberFormat = backing?.s
          ? (backing.s.n as { pattern?: string } | undefined)?.pattern
          : worksheet.getSheet().getCellStyle(row, column)?.n?.pattern
        cells.push({
          row,
          column,
          address,
          raw,
          type: raw === null ? 'empty' : typeof raw,
          ...(formula ? { formula } : {}),
          formattedText: text,
          ...(numberFormat ? { numberFormat } : {}),
          calculation: formula ? 'unknown' : 'current',
          protected: protection ? protection.protected : state ? 'unknown' : false,
          ...(merge ? { mergedAnchor: { row: merge.startRow, column: merge.startColumn } } : {}),
          ...(spill ? { spillOwner: { row: spill.startRow, column: spill.startColumn } } : {}),
          spill: spill ? 'array' : native?.si ? 'shared' : 'none',
          withheld: withheld !== null,
        })
      }
    }
    if (collectPreviewLayout) {
      const sheet = worksheet.getSheet()
      collectPreviewLayout({
        rows: Array.from({ length: area.rowEnd - area.rowStart }, (_, offset) => {
          const index = area.rowStart + offset
          return { index, size: worksheet.getRowHeight(index), visible: sheet.getRowVisible(index) }
        }),
        columns: Array.from({ length: area.columnEnd - area.columnStart }, (_, offset) => {
          const index = area.columnStart + offset
          return { index, size: worksheet.getColumnWidth(index), visible: sheet.getColVisible(index) }
        }),
        merges: merged.filter((merge) =>
          merge.startRow < area.rowEnd && merge.endRow >= area.rowStart &&
          merge.startColumn < area.columnEnd && merge.endColumn >= area.columnStart),
        styles,
      })
    }
    return {
      workbookId: workbook.getId(),
      range: area,
      cells,
      hiddenRows,
      filteredRows,
      dateSystem: state?.file.date1904 ? '1904' : '1900',
      locale: workbook.save().locale,
      decimalSeparator: '.',
      formulaDialect: 'Excel A1',
      coverage: { complete: true },
      protectedRanges: state?.sheetProtectedRanges.get(area.sheetId) ?? [],
      features: readSheetFeatures(ctx, area.sheetId),
    }
  }
  const validatePatch = (patch: SheetsLivePatch) => {
    const { ctx, workbook, state } = live()
    if (state?.file.readOnly) refuse('CAPABILITY_DENIED', 'The workbook is read-only')
    if (options.isEditing())
      refuse('REVISION_CONFLICT', 'Finish the active cell edit before an Agent commit')
    const sheet = workbook.getSheetBySheetId(patch.range.sheetId)
    if (!sheet) refuse('REVISION_CONFLICT', 'Target sheet no longer exists')
    const protection = state ? effectiveSheetProtection(state, patch.range.sheetId) : null
    if (
      (state?.file.sheets.find((s) => s.id === patch.range.sheetId)?.sourceXmlBytes ?? 0) >
      MAX_PATCH_ENTRY_BYTES
    )
      refuse('CAPABILITY_DENIED', 'The worksheet exceeds the native save-patch size limit')
    if (state && (!protection || protection.protected))
      refuse(
        'CAPABILITY_DENIED',
        'The target sheet is protected or its protection state is unavailable',
      )
    if (state && !state.formulaMode && patch.cells.some((c) => c.mode === 'formula'))
      refuse('CAPABILITY_UNSUPPORTED', 'Load the workbook completely before writing formulas')
    const spills = Object.values(spillRanges()[patch.range.sheetId] ?? {}).flatMap((row) =>
      Object.values(row),
    )
    for (const c of patch.cells) {
      if (redactionsOf(ctx).labelAt(patch.range.sheetId, c.row, c.column) !== null)
        refuse('CAPABILITY_DENIED', 'The target contains a withheld cell')
      if (
        sheet.getMergedRanges().some((m) => {
          const r = m.getRange()
          return (
            c.row >= r.startRow &&
            c.row <= r.endRow &&
            c.column >= r.startColumn &&
            c.column <= r.endColumn
          )
        })
      )
        refuse('CAPABILITY_UNSUPPORTED', 'Merged cells require a native merge-aware operation')
      const data = sheet.getRange(c.row, c.column, 1, 1).getCellDatas()[0]?.[0]
      if (data?.si)
        refuse(
          'CAPABILITY_UNSUPPORTED',
          'Shared and spill formula cells require an explicit native operation',
        )
      if (
        spills.some(
          (r) =>
            c.row >= r.startRow &&
            c.row <= r.endRow &&
            c.column >= r.startColumn &&
            c.column <= r.endColumn,
        )
      )
        refuse(
          'CAPABILITY_DENIED',
          'Array formula spill cells require an explicit native operation',
        )
      const pivotRanges =
        state?.file.sheets.find((s) => s.id === patch.range.sheetId)?.pivotRanges ?? []
      if (
        pivotRanges.some(
          (r) =>
            c.row >= r.startRow &&
            c.row <= r.endRow &&
            c.column >= r.startColumn &&
            c.column <= r.endColumn,
        )
      )
        refuse('CAPABILITY_DENIED', 'Pivot output cells are read-only')
    }
    return { ctx, runtime: live().runtime, sheet, state }
  }
  const validateFormat = (patch: SheetsLiveFormat) => {
    const { ctx, runtime, workbook, state } = live()
    if (options.isEditing())
      refuse('REVISION_CONFLICT', 'Finish the active cell edit before an Agent commit')
    if (state?.file.readOnly) refuse('CAPABILITY_DENIED', 'The workbook is read-only')
    const entries = normalizeSheetsFormatEntries(patch)
    const targetSheetId = entries[0]!.range.sheetId
    const sheet = workbook.getSheetBySheetId(targetSheetId)
    if (!sheet) refuse('REVISION_CONFLICT', 'Target sheet no longer exists')
    const protection = state ? effectiveSheetProtection(state, targetSheetId) : null
    if (
      (state?.file.sheets.find((s) => s.id === targetSheetId)?.sourceXmlBytes ?? 0) >
      MAX_PATCH_ENTRY_BYTES
    )
      refuse('CAPABILITY_DENIED', 'The worksheet exceeds the native save-patch size limit')
    if (state && (!protection || protection.protected))
      refuse(
        'CAPABILITY_DENIED',
        'The target sheet is protected or its protection state is unavailable',
      )
    for (const entry of entries) {
      if (
        entry.range.rowEnd > sheet.getMaxRows() ||
        entry.range.columnEnd > sheet.getMaxColumns()
      )
        refuse('INVALID_ARGUMENT', 'Range exceeds the current worksheet dimensions')
      for (let row = entry.range.rowStart; row < entry.range.rowEnd; row++) {
        for (let column = entry.range.columnStart; column < entry.range.columnEnd; column++) {
          if (redactionsOf(ctx).labelAt(targetSheetId, row, column) !== null)
            refuse('CAPABILITY_DENIED', 'The target contains a withheld cell')
        }
      }
    }
    return { runtime, sheet, state, targetSheetId, entries }
  }
  const validateAddSheet = (input: SheetsLiveAddSheet) => {
    const { runtime, workbook, state } = live()
    if (options.isEditing())
      refuse('REVISION_CONFLICT', 'Finish the active cell edit before an Agent commit')
    if (state?.file.readOnly) refuse('CAPABILITY_DENIED', 'The workbook is read-only')
    if (workbookStructureLocked(state))
      refuse('CAPABILITY_DENIED', 'Workbook structure is protected')
    if (
      workbook
        .getSheets()
        .some((existing) => existing.getSheetName().toLowerCase() === input.name.toLowerCase())
    )
      refuse('INVALID_ARGUMENT', `A worksheet named "${input.name}" already exists`)
    return { runtime, workbook, state }
  }
  const validateEditableSheet = (sheetId: string, checkProtection = true) => {
    const { ctx, runtime, workbook, state } = live()
    if (options.isEditing())
      refuse('REVISION_CONFLICT', 'Finish the active cell edit before an Agent commit')
    if (state?.file.readOnly) refuse('CAPABILITY_DENIED', 'The workbook is read-only')
    const sheet = workbook.getSheetBySheetId(sheetId)
    if (!sheet) refuse('REVISION_CONFLICT', 'Target sheet no longer exists')
    if (
      checkProtection &&
      (state?.file.sheets.find((s) => s.id === sheetId)?.sourceXmlBytes ?? 0) >
        MAX_PATCH_ENTRY_BYTES
    )
      refuse('CAPABILITY_DENIED', 'The worksheet exceeds the native save-patch size limit')
    if (checkProtection && state) {
      const protection = effectiveSheetProtection(state, sheetId)
      if (!protection || protection.protected)
        refuse(
          'CAPABILITY_DENIED',
          'The target sheet is protected or its protection state is unavailable',
        )
    }
    return { ctx, runtime, workbook, sheet, state }
  }
  const validateRenameSheet = (input: SheetsLiveRenameSheet) => {
    const { runtime, workbook, sheet, state } = validateEditableSheet(input.sheetId, false)
    if (workbookStructureLocked(state))
      refuse('CAPABILITY_DENIED', 'Workbook structure is protected')
    if (
      workbook
        .getSheets()
        .some(
          (existing) =>
            existing.getSheetId() !== input.sheetId &&
            existing.getSheetName().toLowerCase() === input.name.toLowerCase(),
        )
    )
      refuse('INVALID_ARGUMENT', `A worksheet named "${input.name}" already exists`)
    return { runtime, workbook, sheet, state }
  }
  const validateDeleteSheet = (input: SheetsLiveDeleteSheet) => {
    const { runtime, workbook, sheet, state } = validateEditableSheet(input.sheetId, false)
    if (workbookStructureLocked(state))
      refuse('CAPABILITY_DENIED', 'Workbook structure is protected')
    if (workbook.getSheets().length <= 1)
      refuse('INVALID_ARGUMENT', 'Cannot delete the last remaining worksheet')
    return { runtime, workbook, sheet, state }
  }
  const resolveSortCol = (input: SheetsLiveSortRange): number => {
    const col =
      typeof input.byColumn === 'number'
        ? input.byColumn
        : columnIndex(input.byColumn.toUpperCase())
    if (col < input.range.columnStart || col >= input.range.columnEnd) {
      refuse('INVALID_ARGUMENT', 'byColumn must fall inside the sort range columns')
    }
    return col
  }
  const validateSortRange = (input: SheetsLiveSortRange) => {
    const { ctx, runtime, sheet, state } = validateEditableSheet(input.range.sheetId, true)
    if (
      input.range.rowEnd > sheet.getMaxRows() ||
      input.range.columnEnd > sheet.getMaxColumns()
    )
      refuse('INVALID_ARGUMENT', 'Range exceeds the current worksheet dimensions')
    const byCol = resolveSortCol(input)
    const headerRows = input.hasHeader ? 1 : 0
    if (input.range.rowEnd - input.range.rowStart <= headerRows)
      refuse('INVALID_ARGUMENT', 'Sort range must include at least one data row')
    const merged = sheet.getMergedRanges().map((m) => m.getRange())
    const spills = Object.values(spillRanges()[input.range.sheetId] ?? {}).flatMap((row) =>
      Object.values(row),
    )
    const pivotRanges =
      state?.file.sheets.find((s) => s.id === input.range.sheetId)?.pivotRanges ?? []
    for (let row = input.range.rowStart; row < input.range.rowEnd; row++) {
      for (let column = input.range.columnStart; column < input.range.columnEnd; column++) {
        if (redactionsOf(ctx).labelAt(input.range.sheetId, row, column) !== null)
          refuse('CAPABILITY_DENIED', 'The sort range contains a withheld cell')
        if (
          merged.some(
            (r) =>
              row >= r.startRow &&
              row <= r.endRow &&
              column >= r.startColumn &&
              column <= r.endColumn,
          )
        )
          refuse('CAPABILITY_UNSUPPORTED', 'Cannot sort a range containing merged cells')
        if (
          spills.some(
            (r) =>
              row >= r.startRow &&
              row <= r.endRow &&
              column >= r.startColumn &&
              column <= r.endColumn,
          )
        )
          refuse('CAPABILITY_DENIED', 'Cannot sort a range containing array formula spill cells')
        if (
          pivotRanges.some(
            (r) =>
              row >= r.startRow &&
              row <= r.endRow &&
              column >= r.startColumn &&
              column <= r.endColumn,
          )
        )
          refuse('CAPABILITY_DENIED', 'Cannot sort PivotTable output cells')
      }
    }
    const height = input.range.rowEnd - input.range.rowStart
    const width = input.range.columnEnd - input.range.columnStart
    const targetRange = sheet.getRange(
      input.range.rowStart,
      input.range.columnStart,
      height,
      width,
    )
    const rawCells = targetRange.getCellDatas()
    const formulas = targetRange.getFormulas()
    type SortCell = { v: string | number | boolean | null; t: number | null; f: string | null }
    const rows: SortCell[][] = []
    for (let r = 0; r < height; r++) {
      const rowCells: SortCell[] = []
      for (let c = 0; c < width; c++) {
        const formula = formulas[r]?.[c] ?? rawCells[r]?.[c]?.f ?? null
        if (r >= headerRows && formula) {
          refuse(
            'CAPABILITY_UNSUPPORTED',
            'Cannot sort a range containing formulas in data rows; convert formulas to values first',
          )
        }
        const raw = rawCells[r]?.[c]
        const richText = raw?.p?.body?.dataStream?.replace(/\r\n$/, '')
        rowCells.push({
          v:
            (raw?.v as string | number | boolean | null | undefined) ??
            (richText !== undefined ? richText : null),
          t: raw?.p != null && raw?.v == null ? null : (raw?.t ?? null),
          f: formula,
        })
      }
      rows.push(rowCells)
    }
    return { runtime, sheet, state, byCol, headerRows, rows }
  }
  const validateFreezePanes = (input: SheetsLiveFreezePanes) => {
    const { runtime, sheet, state } = validateEditableSheet(input.sheetId, true)
    if (input.rows >= sheet.getMaxRows() || input.columns >= sheet.getMaxColumns())
      refuse('INVALID_ARGUMENT', 'Freeze split exceeds the current worksheet dimensions')
    return { runtime, sheet, state }
  }
  const validateAutofitColumns = (input: SheetsLiveAutofitColumns) => {
    const { runtime, sheet, state } = validateEditableSheet(input.sheetId, true)
    if (input.columnEnd > sheet.getMaxColumns())
      refuse('INVALID_ARGUMENT', 'Column range exceeds the current worksheet dimensions')
    return { runtime, sheet, state }
  }
  const visualDisposablesRef: { current: { dispose(): void }[] } = { current: [] }
  const visualInstallTimerRef: { current: ReturnType<typeof setTimeout> | null } = { current: null }
  const source = async (): Promise<LiveAuthoritySource> => {
    const { ctx, state, workbook } = live()
    const info = liveInfo()
    const lines = [
      JSON.stringify({
        workbookId: workbook.getId(),
        title: state?.file.name ?? 'Untitled',
        dateSystem: state?.file.date1904 ? '1904' : '1900',
      }),
    ]
    const datasets: unknown[] = []
    let textUnits = lines[0]!.length
    for (const sheet of info.sheets) {
      lines.push(
        JSON.stringify({
          sheetId: sheet.id,
          name: sheet.name,
          rows: sheet.rows ?? 0,
          columns: sheet.columns ?? 0,
          features: readSheetFeatures(ctx, sheet.id),
        }),
      )
      const width = sheet.columns ?? 0,
        height = sheet.rows ?? 0
      if (width * height > 1_000_000)
        refuse(
          'PAYLOAD_LIMIT',
          'Complete source exceeds the cell scan budget; use bounded range reads',
        )
      datasets.push({
        id: sheet.id,
        name: sheet.name,
        rows: height,
        columns: width,
        kind: 'worksheet',
        coverage: 'complete',
      })

      for (let column = 0; column < width; column += 2000) {
        const columnEnd = Math.min(width, column + 2000)
        const chunkRows = Math.max(1, Math.floor(2000 / (columnEnd - column)))
        for (let row = 0; row < height; row += chunkRows) {
          const result = await readRange({
            sheetId: sheet.id,
            structureRevision: structureRevision(),
            rowStart: row,
            rowEnd: Math.min(height, row + chunkRows),
            columnStart: column,
            columnEnd,
          })
          for (const c of result.cells)
            if (c.raw !== null || c.formula) {
              const line = JSON.stringify({ sheetId: sheet.id, ...c })
              textUnits += line.length + 1
              if (textUnits > 7_900_000)
                refuse(
                  'PAYLOAD_LIMIT',
                  'Workbook source exceeds the complete-source budget; use bounded range reads',
                )
              lines.push(line)
            }
        }
      }
    }
    return {
      text: lines.join('\n'),
      complete: true,
      datasets,
      assets: [],
      assetCoverage: {
        complete: false,
        discovered: state?.file.visuals.filter((v) => v.kind === 'image').length ?? 0,
        captured: 0,
        totalOriginalBytes: 0,
        omissions: [
          {
            usage: 'picture',
            code: 'SHEETS_ORIGINAL_ASSETS_UNAVAILABLE',
            message: 'Original worksheet image bytes are not exposed by this live source reader',
          },
        ],
      },
    }
  }
  const save =
    options.captureSavePayload && options.saveGate
      ? createSheetsNativeSaveAdapter({
          reserve: () => {
            if (live().state?.file.readOnly)
              refuse('CAPABILITY_DENIED', 'The workbook is read-only')
            return options.saveGate!.reserve()
          },
          current: () => {
            const { state, workbook } = live()
            const file = state?.file
            const needsPath =
              !file?.path || file.unsavedNew || file.needsSaveAs || file.csvPath
                ? 'Choose an XLSX or XLSM destination with the native Save As command first'
                : undefined
            return {
              identity: state ?? workbook,
              revision: currentRevision(),
              dirty:
                (state ? journalSize(state.editJournal) > 0 : true) ||
                options.forceDirty?.() === true,
              payload: state ? options.captureSavePayload!() : null,
              editing: options.isEditing(),
              ...(needsPath ? { needsPath } : {}),
            }
          },
          saved: (matches) => {
            if (matches) {
              options.nativeSaved?.()
              options.changed(0)
            }
          },
        })
      : undefined
  const previewRead = async (area: SheetsFocusRange) => {
    let layout: SelectionPreviewLayout | undefined
    const result = await readRange(
      { ...area, structureRevision: structureRevision() },
      (value) => { layout = value },
    )
    return {
      cells: result.cells.map((cell) => ({ address: String(cell.address), formattedText: String(cell.formattedText) })),
      ...(layout ? { layout } : {}),
    }
  }
  const reportCellsCommitted = (sheet: UniverWorksheet, range: SheetsLiveRange) => {
    const first = `${columnLabel(range.columnStart)}${range.rowStart + 1}`
    const last = `${columnLabel(range.columnEnd - 1)}${range.rowEnd}`
    const address = first === last ? first : `${first}:${last}`
    options.cellsCommitted?.(`${sheet.getSheetName()} · ${address}`)
  }
  const focus = createSheetsLiveFocus(() => {
    const { workbook } = live()
    return {
      workbookId: workbook.getId(),
      structureRevision: structureRevision(),
      attentionSheetId: workbook.getActiveSheet()?.getSheetId() ?? '',
      selection: options.focusSelection?.() ?? null,
      selectionLabel: options.focusSelectionLabel?.(),
      selectionExcerpt: options.focusSelectionExcerpt?.(),
    }
  }, Date.now, currentRevision)
  const extraTool = <T>(
    name: string,
    description: string,
    schema: z.ZodType<T>,
    prepare: (input: T, request: AgentWorkspaceRequest) => () => void,
  ): LiveAuthorityWriteTool => ({
    definition: {
      name,
      description,
      effect: 'write',
      inputSchema: z.toJSONSchema(schema) as Record<string, unknown>,
    },
    prepare(input, request) {
      const result = schema.safeParse(input)
      if (!result.success)
        refuse(
          'INVALID_ARGUMENT',
          result.error.issues.map((i) => `${i.path.join('.')}: ${i.message}`).join('; '),
        )
      return prepare(result.data, request)
    },
    commit(prepared) {
      const { runtime, state } = live()
      const batch = beginUndoBatch(runtime)
      try {
        ;(prepared as () => void)()
      } finally {
        batch.settle()
      }
      options.changed(state ? journalSize(state.editJournal) : 1)
      return {
        committed: true,
        structureRevision: structureRevision(),
        durability: 'unsaved-editor-state',
      }
    },
  })
  const editable = (sheetId: string, version: string) => {
    if (version !== structureRevision())
      refuse('REVISION_CONFLICT', `Current structureRevision=${structureRevision()}`)
    const res = validateEditableSheet(sheetId)
    if (res.state && !res.state.flags.preloadComplete)
      refuse('DOCUMENT_NOT_READY', 'Fully load the worksheet before using this operation')
    return res
  }
  const verifyArea = (area: SheetsLiveRange, request: AgentWorkspaceRequest) => {
    const res = editable(area.sheetId, area.structureRevision)
    focus.assertWrite(area, request)
    if (area.rowEnd > res.sheet.getMaxRows() || area.columnEnd > res.sheet.getMaxColumns())
      refuse('INVALID_ARGUMENT', 'Range exceeds worksheet bounds')
    const cells: SheetsLivePatch['cells'] = []
    for (let row = area.rowStart; row < area.rowEnd; row++)
      for (let column = area.columnStart; column < area.columnEnd; column++)
        cells.push({ mode: 'clear-content', row, column })
    return {
      ...res,
      cells,
      native: res.sheet.getRange(
        area.rowStart,
        area.columnStart,
        area.rowEnd - area.rowStart,
        area.columnEnd - area.columnStart,
      ),
    }
  }
  const extraWrites = [
    extraTool(
      'sheets_fill_range',
      'Tile a source range across a target on the same fully loaded sheet, preserving relative formulas. Both ranges use zero-based exclusive ends.',
      z.object({ source: sheetsLiveRangeSchema, target: sheetsLiveRangeSchema }).strict(),
      ({ source, target }, request) => {
        if (source.sheetId !== target.sheetId)
          refuse('INVALID_ARGUMENT', 'Use source and target on the same sheet')
        const src = verifyArea(source, request),
          dst = verifyArea(target, request)
        validatePatch({ range: source, cells: src.cells })
        validatePatch({ range: target, cells: dst.cells })
        const values = src.native.getCellDatas()
        const matrix = Array.from({ length: target.rowEnd - target.rowStart }, (_, r) =>
          Array.from({ length: target.columnEnd - target.columnStart }, (_, c) => {
            const sr = r % (source.rowEnd - source.rowStart),
              sc = c % (source.columnEnd - source.columnStart),
              cell = values[sr]?.[sc]
            return {
              v: cell?.f ? null : (cell?.v ?? null),
              f: cell?.f
                ? offsetFormulaRefs(
                    cell.f,
                    target.rowStart + r - source.rowStart - sr,
                    target.columnStart + c - source.columnStart - sc,
                  )
                : null,
              si: null,
              p: cell?.p ? structuredClone(cell.p) : null,
              t: cell?.t ?? null,
              s: cell?.s ?? null,
            }
          }),
        )
        return () => {
          dst.native.setValues(matrix as never)
        }
      },
    ),
    extraTool(
      'sheets_merge_cells',
      'Merge an unmerged range or unmerge one exact merged rectangle. Refuses destructive merges.',
      z.object({ range: sheetsLiveRangeSchema, action: z.enum(['merge', 'unmerge']) }).strict(),
      ({ range, action }, request) => {
        const { sheet, state, native, cells, ctx } = verifyArea(range, request)
        if (cells.some((c) => redactionsOf(ctx).labelAt(range.sheetId, c.row, c.column) !== null))
          refuse('CAPABILITY_DENIED', 'Withheld cells cannot be merged or unmerged')
        const a1 = `${columnLabel(range.columnStart)}${range.rowStart + 1}:${columnLabel(range.columnEnd - 1)}${range.rowEnd}`
        const gate =
          state &&
          lazyGateFailure(state, {
            op: action === 'merge' ? 'merge_cells' : 'unmerge_cells',
            sheetId: range.sheetId,
            range: a1,
          })
        if (gate) refuse('CAPABILITY_DENIED', gate.reason)
        if (action === 'merge') {
          validatePatch({ range, cells })
          if (
            native
              .getCellDatas()
              .some((row, r) => row.some((c, i) => (r || i) && (c?.v != null || c?.f || c?.p)))
          )
            refuse('DATA_INVALID', 'Merge would discard another cell')
        } else if (
          !sheet.getMergedRanges().some((m) => {
            const b = m.getRange()
            return (
              b.startRow === range.rowStart &&
              b.endRow + 1 === range.rowEnd &&
              b.startColumn === range.columnStart &&
              b.endColumn + 1 === range.columnEnd
            )
          })
        )
          refuse('INVALID_ARGUMENT', 'Unmerge requires an exact existing merged range')
        return () => {
          if (action === 'merge') native.merge()
          else native.breakApart()
        }
      },
    ),
    extraTool(
      'sheets_insert_delete_rows_cols',
      'Insert or delete a bounded row or column span at a zero-based index; whole-workbook authority required.',
      z
        .object({
          sheetId: z.string().min(1),
          structureRevision: z.string().min(1),
          action: z.enum(['insert', 'delete']),
          axis: z.enum(['rows', 'columns']),
          index: z.number().int().nonnegative(),
          count: z.number().int().min(1).max(2000),
        })
        .strict(),
      (input, request) => {
        const { sheet, ctx, state, workbook } = editable(input.sheetId, input.structureRevision)
        if (
          focus.resolve(request).limitToFocus ||
          !redactionsOf(ctx).isEmpty ||
          workbookStructureLocked(state)
        )
          refuse(
            'CAPABILITY_DENIED',
            'Structural edits require an unrestricted, unprotected workbook',
          )
        const { index, count, sheetId } = input,
          rows = input.axis === 'rows',
          insert = input.action === 'insert',
          max = rows ? sheet.getMaxRows() : sheet.getMaxColumns()
        if (
          index >= max ||
          (insert ? max + count > (rows ? 1048576 : 16384) : index + count > max || count >= max)
        )
          refuse('INVALID_ARGUMENT', 'Invalid structural span for worksheet dimensions')
        if (Object.keys(spillRanges()[sheetId] ?? {}).length)
          refuse(
            'CAPABILITY_DENIED',
            'Structural edits on sheets with array spills are unavailable',
          )
        const op = rows
          ? {
              op: insert ? ('insert_rows' as const) : ('delete_rows' as const),
              sheetId,
              row: index + 1,
              count,
            }
          : {
              op: insert ? ('insert_cols' as const) : ('delete_cols' as const),
              sheetId,
              column: columnLabel(index),
              count,
            }
        const gate = state && lazyGateFailure(state, op)
        if (gate) refuse('CAPABILITY_DENIED', gate.reason)
        if (state && (op.op === 'delete_rows' || op.op === 'delete_cols')) {
          const reason = structuralDeleteFormulaErrorSync(
            state,
            workbook,
            op.op === 'delete_rows'
              ? { op: 'delete_rows', sheetId, row: index + 1, count }
              : { op: 'delete_cols', sheetId, column: columnLabel(index), count },
          )
          if (reason) refuse('DATA_INVALID', reason)
        }
        return () => {
          if (rows) {
            if (insert) sheet.insertRowsBefore(index, count)
            else sheet.deleteRows(index, count)
          } else if (insert) sheet.insertColumnsBefore(index, count)
          else sheet.deleteColumns(index, count)
        }
      },
    ),
  ]
  // 以已解析的请求对象作为键，同时到达的准备阶段不会串用工作表或排序结果。
  const preparedNative = new WeakMap<object, unknown>()
  const authority = createSheetsLiveAuthority({
    focus,
    writeTools: extraWrites,
    ...(options.renderPdf
      ? {
          visual: sheetsVisual(currentRevision, options.renderPdf, (request) => {
            if (focus.resolve(request).limitToFocus || !redactionsOf(options.context()).isEmpty)
              refuse(
                'CAPABILITY_DENIED',
                'Workbook page capture is unavailable for selection-only tasks or withheld cells',
              )
          }),
        }
      : {}),
    ...(options.skillDeps
      ? {
          readTools: WORKBOOK_TOOLS.filter((tool) =>
            [
              'find_cells',
              'aggregate_range',
              'read_formats',
              'read_sheet_features',
              'trace_precedents',
              'trace_dependents',
            ].includes(tool.name),
          ).map((tool) => ({
            definition: {
              ...tool,
              name: `sheets_${tool.name}`,
              effect: 'read' as const,
              capturesLiveState: true,
            },
            async read(input, request) {
              if (!input || typeof input !== 'object' || Array.isArray(input))
                refuse('INVALID_ARGUMENT', 'Expected a tool argument object')
              const args = { ...input } as Record<string, unknown>,
                scope = focus.resolve(request)
              if (scope.limitToFocus) {
                if (
                  !['read_formats', 'aggregate_range'].includes(tool.name) ||
                  typeof args.range !== 'string'
                )
                  refuse(
                    'CAPABILITY_DENIED',
                    'Workbook-wide searches, sheet features and formula tracing are not selection-bounded',
                  )
                const allowed = scope.range
                if (!allowed) refuse('FOCUS_REQUIRED', 'A captured selection is required')
                args.sheetId ??= allowed.sheetId
                let bounds: ReturnType<typeof parseRange>
                try {
                  bounds = parseRange(args.range.trim().toUpperCase())
                } catch {
                  refuse('INVALID_ARGUMENT', 'Expected a valid A1 range')
                }
                focus.assertWrite(
                  {
                    sheetId: String(args.sheetId),
                    structureRevision: structureRevision(),
                    rowStart: bounds.startRow,
                    rowEnd: bounds.endRow + 1,
                    columnStart: bounds.startColumn,
                    columnEnd: bounds.endColumn + 1,
                  },
                  request,
                )
              }
              const result = await executeWorkbookTool(
                { id: tool.name, name: tool.name, input: args },
                options.skillDeps!(),
              )
              if (result.isError) refuse('INVALID_ARGUMENT', result.output)
              return { output: result.output, revision: currentRevision() }
            },
          })),
        }
      : {}),
    ...(save ? { save } : {}),
    ...(options.checkpointSide
      ? {
          checkpoint: createSheetsNativeCheckpoint({
            context: options.context,
            captureSide: () => options.checkpointSide!.capture(),
            restoreSide: (side) => options.checkpointSide!.restore(side),
            canRestore: () =>
              !options.isEditing() && !options.saveGate?.busy && !live().state?.file.readOnly,
            beforeRestore: () => options.checkpointSide!.beforeRestore?.(),
            restoredDirty: () => options.checkpointSide!.restoredDirty(),
          }),
        }
      : {}),
    currentRevision,
    structureRevision,
    snapshot,
    source,

    readRange: (area) => readRange(area),
    selectionQuote: async ({ focus: captured, label, excerpt }) => {
      if (!captured.range || !label) return null
      if (excerpt === undefined) return { label }
      try {
        return { label, excerpt: await selectionPreview(captured.range, previewRead) }
      } catch {
        return { label, excerpt: '选区内容暂时无法读取' }
      }
    },
    preparePatch: async (patch) => {
      const { ctx, state } = live()
      if (state && !(await ensureSheetFileState(state, patch.range.sheetId, ctx.lazyWorkbookRef)))
        refuse('DOCUMENT_NOT_READY', 'Worksheet protection has not finished indexing')
      await readRange(patch.range)
      preparedNative.set(patch, validatePatch(patch))
    },
    commitPatch: (patch) => {
      const { runtime, sheet, state } = preparedNative.get(patch) as ReturnType<
        typeof validatePatch
      >
      const batch = beginUndoBatch(runtime)
      try {
        const values: Record<number, Record<number, unknown>> = {}
        for (const c of patch.cells) {
          const row = c.row,
            column = c.column
          ;(values[row] ??= {})[column] =
            c.mode === 'formula'
              ? { f: c.formula, v: null, si: null, p: null }
              : {
                  v: c.mode === 'literal' ? c.value : null,
                  f: null,
                  si: null,
                  p: null,
                  t:
                    c.mode === 'literal' && typeof c.value === 'string'
                      ? CellValueType.FORCE_STRING
                      : null,
                }
        }
        sheet
          .getRange(
            patch.range.rowStart,
            patch.range.columnStart,
            patch.range.rowEnd - patch.range.rowStart,
            patch.range.columnEnd - patch.range.columnStart,
          )
          .setValues(values as never)
        for (const c of patch.cells) {
          const actual = sheet.getRange(c.row, c.column, 1, 1).getCellDatas()[0]?.[0]
          if (
            c.mode === 'formula'
              ? actual?.f !== c.formula
              : actual?.f != null || (actual?.v ?? null) !== (c.mode === 'literal' ? c.value : null)
          )
            throw new AgentWorkspaceAuthorityError(
              'COMMIT_UNCERTAIN',
              'Native command did not produce the requested cell state',
              'may-have-occurred',
            )
        }
      } finally {
        batch.settle()
      }
      options.changed(state ? journalSize(state.editJournal) : patch.cells.length)
      if (patch.cells.length) reportCellsCommitted(sheet, patch.range)
      return {
        committed: true,
        cellCount: patch.cells.length,
        calculation: patch.cells.some((c) => c.mode === 'formula') ? 'pending' : 'current',
        durability: 'unsaved-editor-state',
      }
    },
    prepareFormat: async (patch) => {
      const { ctx, state } = live()
      const sheetId = normalizeSheetsFormatEntries(patch)[0]!.range.sheetId
      if (state && !(await ensureSheetFileState(state, sheetId, ctx.lazyWorkbookRef)))
        refuse('DOCUMENT_NOT_READY', 'Worksheet protection has not finished indexing')
      preparedNative.set(patch, validateFormat(patch))
    },
    commitFormat: (patch) => {
      const { runtime, sheet, state, entries } = preparedNative.get(patch) as ReturnType<
        typeof validateFormat
      >
      const batch = beginUndoBatch(runtime)
      let cellCount = 0
      try {
        for (const entry of entries) {
          applyFormatPatchToRange(
            sheet.getRange(
              entry.range.rowStart,
              entry.range.columnStart,
              entry.range.rowEnd - entry.range.rowStart,
              entry.range.columnEnd - entry.range.columnStart,
            ),
            entry.format as CellFormatPatch,
          )
          cellCount +=
            (entry.range.rowEnd - entry.range.rowStart) *
            (entry.range.columnEnd - entry.range.columnStart)
        }
      } finally {
        batch.settle()
      }
      options.changed(state ? journalSize(state.editJournal) : cellCount)
      if (entries.length === 1) reportCellsCommitted(sheet, entries[0]!.range)
      return {
        committed: true,
        cellCount,
        durability: 'unsaved-editor-state',
      }
    },
    prepareAddSheet: async (input) => {
      preparedNative.set(input, validateAddSheet(input))
    },
    commitAddSheet: (input) => {
      const { runtime, workbook, state } = preparedNative.get(input) as ReturnType<
        typeof validateAddSheet
      >
      const batch = beginUndoBatch(runtime)
      let createdName: string
      let createdId: string
      try {
        const created = workbook.insertSheet(input.name, {
          sheet: {
            ...(input.rows !== undefined ? { rowCount: input.rows } : {}),
            columnCount: input.columns ?? 26,
          },
        })
        createdId = created.getSheetId()
        createdName = created.getSheetName()
      } finally {
        batch.settle()
      }
      options.changed(state ? journalSize(state.editJournal) : 1)
      return {
        committed: true,
        sheetId: createdId,
        name: createdName,
        structureRevision: structureRevision(),
        durability: 'unsaved-editor-state',
      }
    },
    prepareRenameSheet: async (input) => {
      preparedNative.set(input, validateRenameSheet(input))
    },
    commitRenameSheet: (input) => {
      const { runtime, sheet, state } = preparedNative.get(input) as ReturnType<
        typeof validateRenameSheet
      >
      const batch = beginUndoBatch(runtime)
      try {
        sheet.setName(input.name)
      } finally {
        batch.settle()
      }
      options.changed(state ? journalSize(state.editJournal) : 1)
      return {
        committed: true,
        sheetId: input.sheetId,
        name: sheet.getSheetName(),
        structureRevision: structureRevision(),
        durability: 'unsaved-editor-state',
      }
    },
    prepareDeleteSheet: async (input) => {
      preparedNative.set(input, validateDeleteSheet(input))
    },
    commitDeleteSheet: (input) => {
      const { runtime, workbook, state } = preparedNative.get(input) as ReturnType<
        typeof validateDeleteSheet
      >
      const batch = beginUndoBatch(runtime)
      try {
        workbook.deleteSheet(input.sheetId)
      } finally {
        batch.settle()
      }
      options.changed(state ? journalSize(state.editJournal) : 1)
      return {
        committed: true,
        deletedSheetId: input.sheetId,
        structureRevision: structureRevision(),
        durability: 'unsaved-editor-state',
      }
    },
    prepareSortRange: async (input) => {
      const { ctx, state } = live()
      if (state && !(await ensureSheetFileState(state, input.range.sheetId, ctx.lazyWorkbookRef)))
        refuse('DOCUMENT_NOT_READY', 'Worksheet protection has not finished indexing')
      await readRange(input.range)
      preparedNative.set(input, validateSortRange(input))
    },
    commitSortRange: (input) => {
      const { runtime, sheet, state, byCol, headerRows, rows } = preparedNative.get(
        input,
      ) as ReturnType<typeof validateSortRange>
      const dataRows = rows.slice(headerRows)
      const order = computeSortedRowOrder(
        dataRows.map((row) => row.map((cell) => cell.v)),
        byCol - input.range.columnStart,
        input.order === 'asc',
      )
      const movedCount = order.filter((src, dst) => src !== dst).length
      if (movedCount > 0) {
        const batch = beginUndoBatch(runtime)
        try {
          const width = input.range.columnEnd - input.range.columnStart
          const values: Record<number, Record<number, unknown>> = {}
          for (let dst = 0; dst < order.length; dst++) {
            const srcRow = dataRows[order[dst]!]!
            const targetRow = input.range.rowStart + headerRows + dst
            const rowMap: Record<number, unknown> = {}
            for (let c = 0; c < width; c++) {
              const cell = srcRow[c]!
              rowMap[input.range.columnStart + c] = {
                v: cell.v,
                f: null,
                si: null,
                p: null,
                t: cell.t ?? (typeof cell.v === 'string' ? CellValueType.FORCE_STRING : null),
              }
            }
            values[targetRow] = rowMap
          }
          sheet
            .getRange(
              input.range.rowStart + headerRows,
              input.range.columnStart,
              dataRows.length,
              width,
            )
            .setValues(values as never)
        } finally {
          batch.settle()
        }
        options.changed(state ? journalSize(state.editJournal) : dataRows.length)
      }
      return {
        committed: true,
        sortedRows: dataRows.length,
        movedRows: movedCount,
        structureRevision: structureRevision(),
        durability: 'unsaved-editor-state',
      }
    },
    prepareFreezePanes: async (input) => {
      const { ctx, state } = live()
      if (state && !(await ensureSheetFileState(state, input.sheetId, ctx.lazyWorkbookRef)))
        refuse('DOCUMENT_NOT_READY', 'Worksheet protection has not finished indexing')
      preparedNative.set(input, validateFreezePanes(input))
    },
    commitFreezePanes: (input) => {
      const { runtime, sheet, state } = preparedNative.get(input) as ReturnType<
        typeof validateFreezePanes
      >
      const batch = beginUndoBatch(runtime)
      try {
        if (input.rows === 0 && input.columns === 0) {
          sheet.cancelFreeze()
        } else {
          sheet.setFreeze({
            startRow: input.rows > 0 ? input.rows : -1,
            startColumn: input.columns > 0 ? input.columns : -1,
            xSplit: input.columns,
            ySplit: input.rows,
          })
        }
      } finally {
        batch.settle()
      }
      options.changed(state ? journalSize(state.editJournal) : 1)
      return {
        committed: true,
        sheetId: input.sheetId,
        rows: input.rows,
        columns: input.columns,
        structureRevision: structureRevision(),
        durability: 'unsaved-editor-state',
      }
    },
    prepareAutofitColumns: async (input) => {
      const { ctx, state } = live()
      if (state && !(await ensureSheetFileState(state, input.sheetId, ctx.lazyWorkbookRef)))
        refuse('DOCUMENT_NOT_READY', 'Worksheet protection has not finished indexing')
      preparedNative.set(input, validateAutofitColumns(input))
    },
    commitAutofitColumns: (input) => {
      const { runtime, sheet, state } = preparedNative.get(input) as ReturnType<
        typeof validateAutofitColumns
      >
      const batch = beginUndoBatch(runtime)
      try {
        void runtime.univerAPI.executeCommand('sheet.command.set-col-auto-width', {
          ranges: [
            {
              startRow: 0,
              endRow: Math.max(0, sheet.getMaxRows() - 1),
              startColumn: input.columnStart,
              endColumn: input.columnEnd - 1,
            },
          ],
        })
      } finally {
        batch.settle()
      }
      options.changed(state ? journalSize(state.editJournal) : input.columnEnd - input.columnStart)
      return {
        committed: true,
        sheetId: input.sheetId,
        columnStart: input.columnStart,
        columnEnd: input.columnEnd,
        structureRevision: structureRevision(),
        durability: 'unsaved-editor-state',
      }
    },
    prepareInsertChart: async (input) => {
      const { ctx, runtime, sheet, state } = validateEditableSheet(input.sheetId, true)
      if (!state) {
        refuse(
          'CAPABILITY_UNSUPPORTED',
          'Chart insertion through this live adapter requires an opened xlsx workbook',
        )
      }
      const gate = lazyGateFailure(state, {
        op: 'add_chart',
        sheetId: input.sheetId,
        chartType: input.chartType,
        dataRange: input.dataRange,
        ...(input.columns ? { columns: input.columns } : {}),
        ...(input.title ? { title: input.title } : {}),
        ...(input.anchorCell ? { anchorCell: input.anchorCell } : {}),
      })
      if (gate) refuse('CAPABILITY_DENIED', gate.reason)
      const values = await readChartGridValues(state, runtime, input.sheetId, input.dataRange)
      const visual = buildChartVisual({
        id: `added-chart-${Date.now().toString(36)}-${state.editJournal.visualAdds.length + 1}`,
        sheetId: input.sheetId,
        sheetName: sheet.getSheetName(),
        chartType: input.chartType,
        dataRange: input.dataRange,
        title: input.title,
        anchorCell: input.anchorCell,
        columns: input.columns,
        values,
      })
      return { ctx, runtime, state, visual }
    },
    commitInsertChart: (prepared, input) => {
      const { ctx, runtime, state, visual } = prepared as ReturnType<typeof live> & {
        state: NonNullable<ReturnType<typeof live>['state']>
        visual: ReturnType<typeof buildChartVisual>
      }
      recordVisualAdd(state.editJournal, visual)
      pushVisualUndo(runtime, {
        undo: () => {
          removeVisualAdd(state.editJournal, visual.id)
          options.changed(journalSize(state.editJournal))
          queueVisualInstall(
            runtime,
            ctx.lazyWorkbookRef,
            visualDisposablesRef,
            visualInstallTimerRef,
          )
        },
        redo: () => {
          recordVisualAdd(state.editJournal, visual)
          options.changed(journalSize(state.editJournal))
          queueVisualInstall(
            runtime,
            ctx.lazyWorkbookRef,
            visualDisposablesRef,
            visualInstallTimerRef,
          )
        },
      })
      queueVisualInstall(runtime, ctx.lazyWorkbookRef, visualDisposablesRef, visualInstallTimerRef)
      options.changed(journalSize(state.editJournal))
      return {
        committed: true,
        visualId: visual.id,
        sheetId: input.sheetId,
        chartType: input.chartType,
        structureRevision: structureRevision(),
        durability: 'unsaved-editor-state',
      }
    },
  })
  const baseDispose = authority.dispose.bind(authority)
  return Object.assign(authority, {

    readSelectionPreview: previewRead,
    selectionRevision: currentRevision,

    hasUnsavedChanges: () => save?.isDirty(),
    dispose() {
      if (visualInstallTimerRef.current) clearTimeout(visualInstallTimerRef.current)
      for (const disposable of visualDisposablesRef.current.splice(0)) disposable.dispose()
      baseDispose()
    },
  })
}
