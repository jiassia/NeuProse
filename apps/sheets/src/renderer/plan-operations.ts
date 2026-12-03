import {
  columnIndex,
  columnLabel,
  formatAddress,
  parseAddress,
  parseRange,
  rangeCellCount,
  type RangeBounds,
} from '@neuprose/xlsx-gateway/domain/cell-address'
import {
  CHART_EDIT_TYPES,
  chartDataFromColumns,
  chartDataFromValues,
} from '@neuprose/xlsx-gateway/domain/chart-visual'
import type { InMemoryWorkbookAdapter } from '@neuprose/xlsx-gateway/domain/in-memory-workbook'
import {
  convertToValuesBatchError,
  copyTargetBounds,
  expandToPrimitiveOps,
  isLayoutOp,
  isStructuralOp,
  MAX_EXPANDED_CELL_OPS,
  workbookCommandBatchSchema,
  type PrimitiveOperation,
  type WorkbookOperation,
} from '@neuprose/xlsx-gateway/domain/workbook-dsl'
import type { ApplyOutcome, ChangePlan } from '@neuprose/xlsx-gateway/domain/workbook.types'
import { offsetFormulaRefs } from '@neuprose/xlsx-gateway/domain/formula-shift'
import {
  qualifierMatches,
  shiftCellArea,
  shiftFormulaText,
  StructuralShiftError,
} from '@neuprose/xlsx-gateway/gateway/xlsx-structure'
import { MAX_PATCH_ENTRY_BYTES } from '../shared/desktop-api'
import { isSheetRemoved } from './edit-journal'
import { cellKey, parseFormulaReferences } from './formula-closure'
import { fillFormulaCostError, quadraticFormulaError, type FormulaCostSheet } from './formula-cost'
import { t, type StringKey } from './i18n/locale'
import { buildLazyChangePlan } from './lazy-plan'
import {
  lazyCellEditable,
  lazyRangeEditable,
  lazyWorkbookCellReader,
  normalizeLinkTarget,
  protectSheetGuard,
} from './univer-sync'
import { SharedFormulaLookup, indexedFormulas, sharedFormulaText } from './shared-formula-index'
import { CLOSURE_MAX_CELLS, type LazyWorkbookState, type UniverRuntime } from './univer-state'
import { convertibleType } from './WorkbookVisuals'

export interface PlanContext {
  readonly adapterRef: { readonly current: InMemoryWorkbookAdapter }
  readonly univerRef: { readonly current: UniverRuntime | null }
  readonly lazyWorkbookRef: { readonly current: LazyWorkbookState | null }
  readonly lazyPreviewRef: {
    current: { sessionId: string; sheetId: string; plan: ChangePlan } | null
  }
  readonly setPreview: (plan: ChangePlan | null) => void
  readonly autoApplySafePlan: (plan: ChangePlan) => Promise<ApplyOutcome>
}

export function proposeOperations(
  ctx: PlanContext,
  operations: readonly WorkbookOperation[],
  summary: string,
): { ok: true; plan: ChangePlan; applied: Promise<ApplyOutcome> } | { ok: false; error: string } {
  const state = ctx.lazyWorkbookRef.current
  if (state) {
    const worksheet = ctx.univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
    if (!worksheet) return { ok: false, error: 'No workbook is open.' }
    const sheetId = worksheet.getSheetId()
    try {
      const batch = workbookCommandBatchSchema.parse({
        dslVersion: 1,
        transactionId: `agent-${crypto.randomUUID()}`,
        baseRevision: 0,
        summary,
        operations,
      })

      for (const operation of batch.operations) {
        if (operation.op !== 'find_replace' && operation.op !== 'sort_range') continue
        const bounds = parseRange(operation.range)
        if (rangeCellCount(bounds) > MAX_EXPANDED_CELL_OPS) continue
        const loaded = state.loadedRanges.get(operation.sheetId)
        const rangeLoaded =
          state.formulaMode ||
          (loaded !== undefined &&
            bounds.startRow >= loaded.startRow &&
            bounds.endRow <= loaded.endRow &&
            bounds.startColumn >= loaded.startColumn &&
            bounds.endColumn <= loaded.endColumn)
        if (!rangeLoaded) {
          return {
            ok: false,
            error: `The ${operation.op} range is not fully loaded yet — read_range it first (that loads it), then retry.`,
          }
        }
      }
      const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
      if (!workbook) return { ok: false, error: 'No workbook is open.' }
      const reader = lazyWorkbookCellReader(workbook)

      const streamedNeeds = new Map<string, Set<number>>()
      let streamedRefSheetsCache: StreamedRefSheet[] | undefined
      const streamedRefSheets = (): StreamedRefSheet[] | null => {
        if (state.formulaMode) return null
        streamedRefSheetsCache ??= streamedRefSheetList(state, workbook)
        return streamedRefSheetsCache
      }

      type CellBounds = { startRow: number; endRow: number; startColumn: number; endColumn: number }
      const pendingBulkWrites = new Map<string, CellBounds[]>()
      const recordPendingWrite = (sheetId: string, range: CellBounds) => {
        const ranges = pendingBulkWrites.get(sheetId) ?? []
        ranges.push(range)
        pendingBulkWrites.set(sheetId, ranges)
      }
      for (const operation of expandToPrimitiveOps(batch.operations, reader)) {
        if (operation.op === 'fill_range') {
          recordPendingWrite(operation.sheetId, parseRange(operation.target))
        } else if (operation.op === 'copy_range') {
          recordPendingWrite(operation.sheetId, copyTargetBounds(operation))
        }

        if (
          'sheetId' in operation &&
          typeof operation.sheetId === 'string' &&
          !workbook.getSheetBySheetId(operation.sheetId)
        ) {
          return {
            ok: false,
            error: `Unknown sheet: ${operation.sheetId} (use an id from get_workbook_context)`,
          }
        }
        const gateError = lazyGateError(state, operation)
        if (gateError) return { ok: false, error: gateError }
        if (operation.op === 'edit_chart') {
          const visual = [...state.file.visuals, ...state.editJournal.visualAdds].find(
            (candidate) =>
              candidate.chartPath === operation.chartPath || candidate.id === operation.chartPath,
          )
          if (!visual) {
            return { ok: false, error: `Unknown chart: ${operation.chartPath}` }
          }

          if (
            operation.chartType !== undefined &&
            (!visual.chart || convertibleType(visual.chart) === null)
          ) {
            return {
              ok: false,
              error: `Chart ${operation.chartPath} cannot be converted to another type (single-plot column/bar/line/area/pie/doughnut charts and bar+line combos can).`,
            }
          }
          if (
            operation.axisTitles !== undefined &&
            visual.chart?.chartTypes.some((type) => /pie|doughnut/i.test(type))
          ) {
            return {
              ok: false,
              error: 'Pie/doughnut charts have no axes — axisTitles does not apply.',
            }
          }
          if (operation.grouping !== undefined) {
            const targetTypes =
              operation.chartType !== undefined
                ? (CHART_EDIT_TYPES[operation.chartType]?.chartTypes ?? [])
                : (visual.chart?.chartTypes ?? [])
            if (!targetTypes.some((type) => /^(barChart|lineChart|areaChart)$/.test(type))) {
              return { ok: false, error: 'Only bar, line, and area charts support grouping.' }
            }
          }
          for (const entry of operation.seriesData ?? []) {
            const seriesCount = visual.chart?.series.length ?? 0
            if (entry.index >= seriesCount) {
              return {
                ok: false,
                error: `Chart ${operation.chartPath} has no series #${entry.index} (it has ${seriesCount}).`,
              }
            }
            if (entry.sheetId !== undefined && !workbook?.getSheetBySheetId(entry.sheetId)) {
              return { ok: false, error: `Unknown sheet: ${entry.sheetId}` }
            }
            for (const vector of [entry.valuesRange, entry.categoriesRange]) {
              if (vector === undefined) continue
              const bounds = parseRange(vector)
              if (bounds.startRow !== bounds.endRow && bounds.startColumn !== bounds.endColumn) {
                return {
                  ok: false,
                  error: `${vector} must be a single row or a single column of cells.`,
                }
              }
              if (rangeCellCount(bounds) > 1000) {
                return { ok: false, error: `${vector} covers more than 1000 cells.` }
              }
            }
          }
          continue
        }
        if (operation.op === 'edit_shape') {
          const visual = state.editJournal.visualAdds.find(
            (candidate) => candidate.id === operation.visualId,
          )
          if (!visual || visual.kind !== 'shape') {
            return {
              ok: false,
              error:
                `No editable shape "${operation.visualId}" — only shapes added this session can be edited` +
                ' (ids come from read_sheet_features); shapes that came with the file cannot be modified.',
            }
          }
          continue
        }
        if (operation.op === 'delete_visual') {
          const exists = [...state.file.visuals, ...state.editJournal.visualAdds].some(
            (candidate) =>
              candidate.id === operation.visualId || candidate.chartPath === operation.visualId,
          )
          if (!exists) return { ok: false, error: `Unknown visual: ${operation.visualId}` }
          continue
        }
        if (operation.op === 'delete_table') {
          const exists = state.editJournal.tableAdds.some(
            (table) =>
              table.sheetId === operation.sheetId &&
              table.name.toLowerCase() === operation.tableName.toLowerCase(),
          )
          if (!exists) {
            return {
              ok: false,
              error: `Table "${operation.tableName}" does not exist or was not created this session — tables that came with the file cannot be deleted yet.`,
            }
          }
          continue
        }
        if (
          operation.op === 'add_chart' ||
          operation.op === 'add_shape' ||
          operation.op === 'add_image'
        ) {
          if (
            operation.op === 'add_image' &&
            !/^https?:\/\//i.test(operation.path) &&
            !/\.(png|jpe?g|gif)$/i.test(operation.path)
          ) {
            return {
              ok: false,
              error:
                'Only PNG/JPEG/GIF images are supported (judged by extension; URLs are validated on download).',
            }
          }
          const targetSheet = workbook?.getSheetBySheetId(operation.sheetId)
          if (!targetSheet || isSheetRemoved(state.editJournal, operation.sheetId)) {
            return { ok: false, error: `Unknown sheet: ${operation.sheetId}` }
          }
          if (operation.op === 'add_chart') {
            const bounds = parseRange(operation.dataRange)
            if (rangeCellCount(bounds) > 2000) {
              return { ok: false, error: 'add_chart dataRange covers more than 2000 cells.' }
            }

            if (operation.columns) {
              for (const letter of operation.columns) {
                const column = parseAddress(`${letter.toUpperCase()}1`).column
                if (column < bounds.startColumn || column > bounds.endColumn) {
                  return {
                    ok: false,
                    error: `add_chart column ${letter.toUpperCase()} lies outside the dataRange.`,
                  }
                }
              }
            }

            const loaded = state.loadedRanges.get(operation.sheetId)
            const rangeLoaded =
              state.formulaMode ||
              (loaded !== undefined &&
                bounds.startRow >= loaded.startRow &&
                bounds.endRow <= loaded.endRow &&
                bounds.startColumn >= loaded.startColumn &&
                bounds.endColumn <= loaded.endColumn)

            const writtenThisBatch = (pendingBulkWrites.get(operation.sheetId) ?? []).some(
              (write) =>
                write.startRow <= bounds.endRow &&
                write.endRow >= bounds.startRow &&
                write.startColumn <= bounds.endColumn &&
                write.endColumn >= bounds.startColumn,
            )
            const values = targetSheet.getRange(operation.dataRange).getRawValues() as (
              string | number | boolean | null | undefined
            )[][]
            if (rangeLoaded && !writtenThisBatch) {
              if (operation.columns) {

                try {
                  chartDataFromColumns(values, operation.columns, bounds)
                } catch (error: unknown) {
                  return {
                    ok: false,
                    error: error instanceof Error ? error.message : String(error),
                  }
                }
              } else if (!chartDataFromValues(values)) {
                return {
                  ok: false,
                  error:
                    'The chart dataRange needs at least one numeric column. ' +
                    'set_cell/set_range data lands after charts within a batch — write the data in ' +
                    'one batch, then add the chart in the next.',
                }
              }
            }
          }
          continue
        }
        if (operation.op === 'add_pivot') {

          if (!state.formulaMode || !state.flags.preloadComplete) {
            return {
              ok: false,
              error:
                'add_pivot needs the fully-loaded mode — this workbook is streamed in partially. ' +
                'Build a formula aggregation table instead (SUMIFS fallback in the pivot guide), ' +
                'and tell the user the result is a formula summary, not a native pivot table.',
            }
          }
          continue
        }
        if (operation.op === 'refresh_pivot') {
          const sheetMeta = state.file.sheets.find((sheet) => sheet.id === operation.sheetId)
          if (!sheetMeta) return { ok: false, error: `Unknown sheet: ${operation.sheetId}` }
          if (sheetMeta.pivotTables.length === 0) {
            return { ok: false, error: 'This sheet has no pivot tables.' }
          }
          if (!state.formulaMode || !state.flags.preloadComplete) {
            return {
              ok: false,
              error:
                'Refreshing pivot tables needs the fully-loaded mode — this workbook is too large and was only streamed in.',
            }
          }
          for (const pivot of sheetMeta.pivotTables) {
            const definition = state.pivotDefinitions.get(pivot.path)
            if (definition && definition.unsupported.length > 0) {
              return {
                ok: false,
                error: `Pivot table ${pivot.path} does not support recompute: ${definition.unsupported.join('; ')}`,
              }
            }
          }
          continue
        }
        if (operation.op === 'set_hyperlink') {
          if (operation.target !== null && normalizeLinkTarget(operation.target) === null) {
            return {
              ok: false,
              error:
                'set_hyperlink target must be a URL (https://…) or a sheet reference like Sheet1!A1.',
            }
          }
          continue
        }
        if (operation.op === 'protect_sheet') {
          const guard = protectSheetGuard(
            state,
            operation.sheetId,
            operation.protected,
            operation.password !== undefined,
          )
          if (guard) return { ok: false, error: guard }
          continue
        }
        if (operation.op === 'duplicate_sheet') {
          const isAdded = state.editJournal.sheets.added.has(operation.sheetId)
          if (!isAdded && (!state.formulaMode || !state.flags.preloadComplete)) {
            return {
              ok: false,
              error:
                'Duplicating a sheet needs the fully-loaded mode — this workbook is too large and streams partially.',
            }
          }
          const sheetMeta = state.file.sheets.find((sheet) => sheet.id === operation.sheetId)
          if (sheetMeta && sheetMeta.pivotRanges.length > 0) {
            return {
              ok: false,
              error: 'This sheet contains a PivotTable — duplicating it is not supported yet.',
            }
          }

          const fileIndex = state.file.sheets.findIndex((sheet) => sheet.id === operation.sheetId)
          const scopedNames =
            sheetMeta?.hasScopedDefinedNames ??
            (fileIndex >= 0 &&
              (state.file.definedNames ?? []).some((name) => name.sheetIndex === fileIndex))
          if (!isAdded && scopedNames) {
            return {
              ok: false,
              error:
                'This sheet has sheet-scoped defined names — duplicating it is not supported yet. ' +
                'Copy its data instead: add_sheet a new sheet and copy_range the used range across.',
            }
          }
          continue
        }
        if (
          operation.op === 'fill_range' ||
          operation.op === 'clear_range' ||
          operation.op === 'copy_range' ||
          operation.op === 'convert_to_values' ||
          operation.op === 'find_replace' ||
          operation.op === 'sort_range'
        ) {

          const sheetMeta = state.file.sheets.find((sheet) => sheet.id === operation.sheetId)
          const targetSheet = workbook?.getSheetBySheetId(operation.sheetId)
          if (!targetSheet || isSheetRemoved(state.editJournal, operation.sheetId)) {
            return { ok: false, error: `Unknown sheet: ${operation.sheetId}` }
          }
          const bounds =
            operation.op === 'fill_range'
              ? parseRange(operation.target)
              : operation.op === 'copy_range'
                ? copyTargetBounds(operation)
                : parseRange(operation.range)

          const gridBounds =
            operation.op === 'copy_range' && operation.filterColumn !== undefined
              ? { ...bounds, endRow: bounds.startRow }
              : bounds
          if (
            gridBounds.endRow >= targetSheet.getMaxRows() ||
            gridBounds.endColumn >= targetSheet.getMaxColumns()
          ) {
            return {
              ok: false,
              error:
                `The target range extends beyond the sheet grid (${targetSheet.getMaxRows()} rows × ` +
                `${targetSheet.getMaxColumns()} columns) — stay within it, or insert rows/columns first.`,
            }
          }
          if (
            sheetMeta?.pivotRanges.some(
              (range) =>
                bounds.startRow <= range.endRow &&
                bounds.endRow >= range.startRow &&
                bounds.startColumn <= range.endColumn &&
                bounds.endColumn >= range.startColumn,
            )
          ) {
            return {
              ok: false,
              error:
                'The target range overlaps a pivot table output region; those cells are read-only. ' +
                'If the source data changed, recompute with refresh_pivot instead.',
            }
          }
          if (operation.op === 'sort_range') {
            const keyColumn = columnIndex(operation.byColumn)
            if (keyColumn < bounds.startColumn || keyColumn > bounds.endColumn) {
              return {
                ok: false,
                error: `Sort column ${operation.byColumn} is outside the range ${operation.range}.`,
              }
            }
            if (bounds.startRow + (operation.hasHeader ? 1 : 0) >= bounds.endRow) {
              return { ok: false, error: 'The sort range needs at least two data rows.' }
            }
          }
          if (operation.op === 'copy_range') {

            const sourceSheetId = operation.sourceSheetId ?? operation.sheetId
            const sourceSheet = workbook?.getSheetBySheetId(sourceSheetId)
            if (!sourceSheet || isSheetRemoved(state.editJournal, sourceSheetId)) {
              return { ok: false, error: `Unknown sheet: ${sourceSheetId}` }
            }
            const sourceBounds = parseRange(operation.source)
            if (
              sourceBounds.endRow >= sourceSheet.getMaxRows() ||
              sourceBounds.endColumn >= sourceSheet.getMaxColumns()
            ) {
              return {
                ok: false,
                error:
                  `The source range ${operation.source} extends beyond the source sheet grid ` +
                  `(${sourceSheet.getMaxRows()} rows × ${sourceSheet.getMaxColumns()} columns) — ` +
                  'copy only cells that exist.',
              }
            }
          }
          if (operation.op === 'fill_range') {
            const sourceSheetId = operation.sourceSheetId ?? operation.sheetId
            const sourceSheet = workbook?.getSheetBySheetId(sourceSheetId)
            if (!sourceSheet || isSheetRemoved(state.editJournal, sourceSheetId)) {
              return { ok: false, error: `Unknown sheet: ${sourceSheetId}` }
            }
            const sourceBounds = parseRange(operation.source)

            if (!lazyRangeEditable(state, sourceSheetId, sourceBounds)) {
              return {
                ok: false,
                error:
                  'The fill source is not loaded yet — read_range the source first (that loads it), then retry the fill.',
              }
            }

            const copies = rangeCellCount(bounds) / rangeCellCount(sourceBounds)
            const hostName =
              state.file.sheets.find((sheet) => sheet.id === operation.sheetId)?.name ??
              workbook?.getSheetBySheetId(operation.sheetId)?.getSheetName() ??
              ''
            for (let row = sourceBounds.startRow; row <= sourceBounds.endRow; row += 1) {
              for (
                let column = sourceBounds.startColumn;
                column <= sourceBounds.endColumn;
                column += 1
              ) {
                const formula = sourceSheet.getRange(formatAddress(row, column)).getFormula()
                if (!formula) continue
                const costError = fillFormulaCostError(
                  formula,
                  copies,
                  bounds.endRow - sourceBounds.endRow,
                  bounds.endColumn - sourceBounds.endColumn,
                  hostName,
                  lazyFormulaCostSheets(state),
                )
                if (costError) return { ok: false, error: costError }
              }
            }
          }
          continue
        }
        if (
          operation.op === 'rename_sheet' ||
          operation.op === 'format_range' ||
          isLayoutOp(operation) ||
          isStructuralOp(operation)
        ) {

          if (
            operation.op === 'insert_rows' ||
            operation.op === 'delete_rows' ||
            operation.op === 'insert_cols' ||
            operation.op === 'delete_cols'
          ) {
            const targetSheet = workbook?.getSheetBySheetId(operation.sheetId)
            if (!targetSheet || isSheetRemoved(state.editJournal, operation.sheetId)) {
              return { ok: false, error: `Unknown sheet: ${operation.sheetId}` }
            }
            const maxRows = targetSheet.getMaxRows()
            const maxColumns = targetSheet.getMaxColumns()
            const lastColumn = columnLabel(maxColumns - 1)
            if (operation.op === 'insert_rows' && operation.row > maxRows) {
              return {
                ok: false,
                error:
                  `insert_rows: row=${operation.row} is beyond the sheet grid (${maxRows} rows) — ` +
                  `rows can only be inserted before an existing row (1–${maxRows}). ` +
                  'To add data below the last row, write into the empty rows instead.',
              }
            }
            if (operation.op === 'delete_rows' && operation.row + operation.count - 1 > maxRows) {
              return {
                ok: false,
                error: `delete_rows: rows ${operation.row}–${operation.row + operation.count - 1} extend beyond the sheet grid (${maxRows} rows).`,
              }
            }
            if (operation.op === 'insert_cols' && columnIndex(operation.column) >= maxColumns) {
              return {
                ok: false,
                error:
                  `insert_cols: column ${operation.column} is beyond the sheet grid (last column ${lastColumn}) — ` +
                  `columns can only be inserted before an existing column (A–${lastColumn}). ` +
                  `To add a new column near the right edge, insert before the last column ${lastColumn} ` +
                  '(the current last column shifts right and stays last).',
              }
            }
            if (
              operation.op === 'delete_cols' &&
              columnIndex(operation.column) + operation.count > maxColumns
            ) {
              return {
                ok: false,
                error: `delete_cols: columns ${operation.column} + count=${operation.count} extend beyond the sheet grid (last column ${lastColumn}).`,
              }
            }
            continue
          }

          if (
            operation.op === 'add_table_row' ||
            operation.op === 'add_table_column' ||
            operation.op === 'delete_table_row' ||
            operation.op === 'delete_table_column'
          ) {
            const tableEntry = state.editJournal.tableAdds.find(
              (t) =>
                t.sheetId === operation.sheetId &&
                t.name.toLowerCase() === operation.tableName.toLowerCase(),
            )
            if (!tableEntry) {
              return {
                ok: false,
                error:
                  `Table "${operation.tableName}" does not exist in this session. Only tables created via add_table can be modified — ` +
                  'for tables that came with the file, save and reopen before modifying.',
              }
            }
            const dataRows = tableEntry.area.endRow - tableEntry.area.startRow
            if (operation.op === 'add_table_row') {
              const insertRow = operation.row ?? dataRows + 1
              if (insertRow < 1 || insertRow > dataRows + 1) {
                return {
                  ok: false,
                  error: `add_table_row: row=${insertRow} is out of range (the data area has ${dataRows} rows; valid insert positions are 1–${dataRows + 1}).`,
                }
              }
            }
            if (operation.op === 'delete_table_row') {
              const { row, count = 1 } = operation
              if (row < 1 || row + count - 1 > dataRows) {
                return {
                  ok: false,
                  error: `delete_table_row: row=${row} count=${count} is outside the table data area (${dataRows} rows total).`,
                }
              }
              if (dataRows - count < 1) {
                return {
                  ok: false,
                  error:
                    'delete_table_row: at least 1 data row must remain — cannot delete them all.',
                }
              }
            }
            const tableCols = tableEntry.area.endColumn - tableEntry.area.startColumn + 1
            if (operation.op === 'add_table_column') {
              const insertCol = operation.column ?? tableCols + 1
              if (insertCol < 1 || insertCol > tableCols + 1) {
                return {
                  ok: false,
                  error: `add_table_column: column=${insertCol} is out of range (${tableCols} columns total).`,
                }
              }
              if (
                tableEntry.columnNames.some(
                  (n) => n.toLowerCase() === operation.columnName.toLowerCase(),
                )
              ) {
                return {
                  ok: false,
                  error: `add_table_column: table "${operation.tableName}" already has a column "${operation.columnName}" — column names must be unique.`,
                }
              }
            }
            if (operation.op === 'delete_table_column') {
              const { column, count = 1 } = operation
              if (column < 1 || column + count - 1 > tableCols) {
                return {
                  ok: false,
                  error: `delete_table_column: column=${column} count=${count} is out of range (${tableCols} columns total).`,
                }
              }
              if (tableCols - count < 1) {
                return {
                  ok: false,
                  error:
                    'delete_table_column: at least 1 column must remain — cannot delete them all.',
                }
              }
            }
          }
          continue
        }

        if (operation.op === 'set_formula') {
          const hostName =
            state.file.sheets.find((sheet) => sheet.id === operation.sheetId)?.name ??
            workbook?.getSheetBySheetId(operation.sheetId)?.getSheetName() ??
            ''
          const costError = quadraticFormulaError(
            operation.formula,
            hostName,
            lazyFormulaCostSheets(state),
          )
          if (costError) return { ok: false, error: costError }
          const refSheets = streamedRefSheets()
          if (refSheets) {
            collectStreamedFormulaPrecedents(
              operation.formula,
              operation.sheetId,
              refSheets,
              streamedNeeds,
              state.closure.pinned,
            )
            const budgetError = streamedPinBudgetError(state, streamedNeeds)
            if (budgetError) return { ok: false, error: budgetError }
          }
        }
        const target = parseAddress(operation.address)

        const sheetMeta = state.file.sheets.find((sheet) => sheet.id === operation.sheetId)
        if (
          sheetMeta?.pivotRanges.some(
            (range) =>
              target.row >= range.startRow &&
              target.row <= range.endRow &&
              target.column >= range.startColumn &&
              target.column <= range.endColumn,
          )
        ) {
          return {
            ok: false,
            error:
              `${operation.address} is inside a pivot table output region; those cells are read-only. ` +
              'If the source data changed, recompute with refresh_pivot; for a new pivot analysis, build one in a blank area with add_pivot.',
          }
        }
        if (!lazyCellEditable(state, operation.sheetId, target.row, target.column)) {
          return { ok: false, error: 'That cell is still streaming in — try again in a moment.' }
        }
      }
      const plan = buildLazyChangePlan(batch, reader, (id) => {
        const sheet = workbook.getSheetBySheetId(id)
        if (!sheet) throw new Error(`Unknown sheet: ${id}`)
        return sheet.getSheetName()
      })
      ctx.lazyPreviewRef.current = { sessionId: state.file.sessionId, sheetId, plan }
      ctx.setPreview(plan)

      return { ok: true, plan, applied: ctx.autoApplySafePlan(plan) }
    } catch (error: unknown) {
      return {
        ok: false,
        error: error instanceof Error ? error.message : 'Unable to create a preview.',
      }
    }
  }
  try {
    const snapshot = ctx.adapterRef.current.getSnapshot()
    const demoSheets = demoFormulaCostSheets(snapshot.sheets)

    const convertBatchError = convertToValuesBatchError(operations)
    if (convertBatchError) return { ok: false, error: convertBatchError }
    const demoWorkbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
    const prepared: WorkbookOperation[] = []
    for (const operation of operations) {
      if (operation.op !== 'convert_to_values') {
        prepared.push(operation)
        continue
      }
      const bounds = parseRange(operation.range)
      if (rangeCellCount(bounds) > MAX_EXPANDED_CELL_OPS) {
        return {
          ok: false,
          error: `convert_to_values on an in-memory workbook is limited to ${MAX_EXPANDED_CELL_OPS} cells per operation (imported xlsx files allow up to 200,000).`,
        }
      }
      const snapshotSheet = snapshot.sheets.find((sheet) => sheet.id === operation.sheetId)
      if (!snapshotSheet) {
        return { ok: false, error: `Unknown sheet: ${operation.sheetId}` }
      }
      const gridSheet = demoWorkbook?.getSheetBySheetId(operation.sheetId)
      for (let row = bounds.startRow; row <= bounds.endRow; row += 1) {
        for (let column = bounds.startColumn; column <= bounds.endColumn; column += 1) {
          const address = formatAddress(row, column)
          if (!snapshotSheet.cells[address]?.formula) continue
          const raw = gridSheet?.getRange(address).getValue()
          const value =
            typeof raw === 'string' || typeof raw === 'number' || typeof raw === 'boolean'
              ? raw
              : null
          prepared.push({ op: 'set_cell', sheetId: operation.sheetId, address, value })
        }
      }
    }
    if (prepared.length === 0) {
      return {
        ok: false,
        error: 'The convert_to_values range contains no formula cells — nothing to convert.',
      }
    }
    for (const formulaOp of formulaOperations(prepared)) {
      const hostName = snapshot.sheets.find((sheet) => sheet.id === formulaOp.sheetId)?.name ?? ''
      const costError = quadraticFormulaError(formulaOp.formula, hostName, demoSheets)
      if (costError) return { ok: false, error: costError }
    }

    for (const operation of prepared) {
      if (operation.op !== 'fill_range') continue
      const sourceSheet = snapshot.sheets.find(
        (sheet) => sheet.id === (operation.sourceSheetId ?? operation.sheetId),
      )
      if (!sourceSheet) continue
      const sourceBounds = parseRange(operation.source)
      const targetBounds = parseRange(operation.target)
      const copies = rangeCellCount(targetBounds) / rangeCellCount(sourceBounds)
      const hostName = snapshot.sheets.find((sheet) => sheet.id === operation.sheetId)?.name ?? ''
      for (const [address, cell] of Object.entries(sourceSheet.cells)) {
        if (!cell.formula) continue
        const position = parseAddress(address)
        if (
          position.row < sourceBounds.startRow ||
          position.row > sourceBounds.endRow ||
          position.column < sourceBounds.startColumn ||
          position.column > sourceBounds.endColumn
        ) {
          continue
        }
        const costError = fillFormulaCostError(
          cell.formula,
          copies,
          targetBounds.endRow - sourceBounds.endRow,
          targetBounds.endColumn - sourceBounds.endColumn,
          hostName,
          demoSheets,
        )
        if (costError) return { ok: false, error: costError }
      }
    }
    const plan = ctx.adapterRef.current.plan({
      dslVersion: 1,
      transactionId: `agent-${crypto.randomUUID()}`,
      baseRevision: snapshot.revision,
      summary,
      operations: prepared,
    })
    ctx.setPreview(plan)

    return { ok: true, plan, applied: ctx.autoApplySafePlan(plan) }
  } catch (error: unknown) {
    return {
      ok: false,
      error: error instanceof Error ? error.message : 'Unable to create a preview.',
    }
  }
}

const PIVOT_GATED_OPS = new Set([
  'insert_rows',
  'delete_rows',
  'insert_cols',
  'delete_cols',
  'merge_cells',
  'unmerge_cells',
])
const FILTER_GATED_OPS = new Set(['set_filter', 'clear_filter', 'set_filter_criteria'])

const SHEET_PART_EXEMPT_OPS = new Set([
  'rename_sheet',
  'move_sheet',
  'set_sheet_hidden',
  'delete_sheet',
])

export interface GateFailure {
  readonly reason: string
  readonly messageKey?: StringKey
}

export function lazyGateError(
  state: LazyWorkbookState,
  operation: WorkbookOperation | PrimitiveOperation,
): string | null {
  return lazyGateFailure(state, operation)?.reason ?? null
}

export function lazyGateFailure(
  state: LazyWorkbookState,
  operation: WorkbookOperation | PrimitiveOperation,
): GateFailure | null {
  const sheetId =
    'sheetId' in operation && typeof operation.sheetId === 'string' ? operation.sheetId : undefined
  if (sheetId === undefined) return null
  const isAddedSheet = state.editJournal.sheets.added.has(sheetId)

  const writeSheetId = operation.op === 'add_pivot' ? (operation.targetSheetId ?? sheetId) : sheetId
  if (
    !state.editJournal.sheets.added.has(writeSheetId) &&
    !SHEET_PART_EXEMPT_OPS.has(operation.op)
  ) {
    const sheetMeta = state.file.sheets.find((sheet) => sheet.id === writeSheetId)
    if (sheetMeta !== undefined && (sheetMeta.sourceXmlBytes ?? 0) > MAX_PATCH_ENTRY_BYTES) {
      return {
        reason:
          `Sheet "${sheetMeta.name}" is read-only this session: its worksheet XML is ` +
          `${Math.round((sheetMeta.sourceXmlBytes ?? 0) / 1024 / 1024)}MB uncompressed, above the ` +
          `${Math.round(MAX_PATCH_ENTRY_BYTES / 1024 / 1024)}MB save limit, so edits there can never be saved. ` +
          'Write results to another sheet instead — copy_range (with filterColumn/filterValues to ' +
          'extract rows) and aggregate_range both read it fine.',
      }
    }
  }
  if (PIVOT_GATED_OPS.has(operation.op)) {
    const sheetMeta = state.file.sheets.find((sheet) => sheet.id === sheetId)
    if (sheetMeta && sheetMeta.pivotRanges.length > 0) {
      return {
        reason:
          `Sheet "${sheetMeta.name}" contains a PivotTable — row/column inserts, deletions, and merges ` +
          'are blocked there because a shift would desync the baked pivot output. ' +
          'Make the change on a sheet without pivot tables.',
        messageKey: 'appPivotSheetNoStructural',
      }
    }
    if (operation.op === 'merge_cells') {

      const table = tableOverlapping(state, sheetId, parseRange(operation.range))
      if (table !== null) {
        return {
          reason:
            `Merging cells over table "${table}" is not supported. ` +
            'Merge outside the table range, or convert the table to a plain range first.',
          messageKey: 'appMergeOverTable',
        }
      }
    }
    return null
  }
  if (FILTER_GATED_OPS.has(operation.op)) {
    if (!isAddedSheet && (!state.formulaMode || !state.flags.preloadComplete)) {
      return state.formulaMode
        ? {
            reason:
              'Filter changes need the workbook fully loaded — it is still loading; retry after loading completes.',
            messageKey: 'appFullLoadRunning',
          }
        : {
            reason:
              'Filter changes need the fully-loaded mode — this workbook is too large and streams partially, so filters cannot be edited.',
          }
    }

    return null
  }
  if (
    operation.op === 'set_data_validation' &&
    !isAddedSheet &&
    !state.appliedDvSheets.has(sheetId)
  ) {
    return {
      reason:
        "This sheet's data-validation rules are still being indexed — retry after workbook indexing completes.",
      messageKey: 'appSheetStillIndexing',
    }
  }
  return null
}

function tableOverlapping(
  state: LazyWorkbookState,
  sheetId: string,
  bounds: RangeBounds,
): string | null {
  const overlaps = (area: RangeBounds): boolean =>
    bounds.startRow <= area.endRow &&
    bounds.endRow >= area.startRow &&
    bounds.startColumn <= area.endColumn &&
    bounds.endColumn >= area.startColumn
  const sheetMeta = state.file.sheets.find((sheet) => sheet.id === sheetId)
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  for (const table of sheetMeta?.tables ?? []) {
    let area: RangeBounds | null
    try {
      area = shiftCellArea(table.range, ops)
    } catch (error) {

      if (error instanceof StructuralShiftError) return table.name ?? '(unnamed)'
      throw error
    }
    if (area !== null && overlaps(area)) return table.name ?? '(unnamed)'
  }
  for (const table of state.editJournal.tableAdds) {
    if (table.sheetId === sheetId && overlaps(table.area)) return table.name
  }
  return null
}

export interface StreamedRefSheet {
  readonly id: string

  readonly name: string

  readonly fileExtent?: { readonly rows: number; readonly columns: number } | undefined
}

export function streamedRefSheetList(
  state: LazyWorkbookState,
  workbook: { getSheets(): { getSheetId(): string; getSheetName(): string }[] },
): StreamedRefSheet[] {
  return workbook.getSheets().map((sheet) => {
    const meta = state.file.sheets.find((candidate) => candidate.id === sheet.getSheetId())
    return {
      id: sheet.getSheetId(),
      name: sheet.getSheetName(),
      ...(meta ? { fileExtent: { rows: meta.rowCount, columns: meta.columnCount } } : {}),
    }
  })
}

function resolveQualifiedSheet(
  qualifier: string,
  sheets: readonly StreamedRefSheet[],
): StreamedRefSheet | undefined {
  const exact = sheets.find((sheet) => qualifierMatches(qualifier, sheet.name))
  if (exact) return exact
  const unquoted = (
    qualifier.startsWith("'") ? qualifier.slice(1, -1).replaceAll("''", "'") : qualifier
  ).toLowerCase()
  return sheets.find((sheet) => sheet.name.toLowerCase() === unquoted)
}

export function collectStreamedFormulaPrecedents(
  formula: string,
  hostSheetId: string,
  sheets: readonly StreamedRefSheet[],
  out: Map<string, Set<number>>,
  alreadyPinned?: ReadonlyMap<string, ReadonlyMap<string, unknown>>,
): void {
  let total = 0
  for (const cells of out.values()) total += cells.size
  for (const reference of parseFormulaReferences(formula)) {
    const target =
      reference.qualifier === undefined
        ? sheets.find((sheet) => sheet.id === hostSheetId)
        : resolveQualifiedSheet(reference.qualifier, sheets)
    if (!target?.fileExtent) continue
    const { token } = reference
    const lastRow = target.fileExtent.rows - 1
    const lastColumn = target.fileExtent.columns - 1
    const startRow = Math.max(token.startRow ?? 0, 0)
    const endRow = Math.min(token.endRow ?? lastRow, lastRow)
    const startColumn = Math.max(token.startColumn ?? 0, 0)
    const endColumn = Math.min(token.endColumn ?? lastColumn, lastColumn)
    if (endRow < startRow || endColumn < startColumn) continue
    const pinned = alreadyPinned?.get(target.id)
    let cells = out.get(target.id)
    for (let row = startRow; row <= endRow; row += 1) {
      for (let column = startColumn; column <= endColumn; column += 1) {
        if (total > CLOSURE_MAX_CELLS) return
        if (pinned?.has(`${row}:${column}`)) continue
        const key = cellKey(row, column)
        if (cells?.has(key)) continue
        if (!cells) {
          cells = new Set()
          out.set(target.id, cells)
        }
        cells.add(key)
        total += 1
      }
    }
  }
}

export function carryCopyFormulasPlan(
  state: LazyWorkbookState,
  workbook: { getSheets(): { getSheetId(): string; getSheetName(): string }[] },
  targetSheetId: string,
  targetSheetName: string,
  carried: ReadonlyMap<string, string>,
  rowDelta: number,
  columnDelta: number,
): { ok: true; needs: Map<string, Set<number>> } | { ok: false; reason: string } {
  const offsetTexts = new Set<string>()
  for (const text of carried.values()) {
    offsetTexts.add(offsetFormulaRefs(text, rowDelta, columnDelta))
  }
  const costSheets = lazyFormulaCostSheets(state)
  for (const text of offsetTexts) {
    if (quadraticFormulaError(text, targetSheetName, costSheets) !== null) {
      return {
        ok: false,
        reason:
          'a copied formula would be too expensive to evaluate live ' +
          '(criteria/lookup function over a large range)',
      }
    }
  }
  const needs = new Map<string, Set<number>>()
  const refSheets = streamedRefSheetList(state, workbook)
  for (const text of offsetTexts) {
    collectStreamedFormulaPrecedents(text, targetSheetId, refSheets, needs, state.closure.pinned)
  }
  if (streamedPinBudgetError(state, needs) !== null) {
    return {
      ok: false,
      reason:
        'their references exceed the live-formula session budget. Copy a smaller block, ' +
        'or rebuild the formulas that must stay live with fill_range/set_formula',
    }
  }
  return { ok: true, needs }
}

type DeleteSpanOp =
  | { op: 'delete_rows'; sheetId: string; row: number; count: number }
  | { op: 'delete_cols'; sheetId: string; column: string; count: number }

function deleteSpanSpec(
  state: LazyWorkbookState,
  sheetNameOf: (sheetId: string) => string | undefined,
  operation: DeleteSpanOp,
): {
  axis: 'row' | 'column'
  shift: { boundary: number; delta: number; deleted: { start: number; end: number } }
  deletedSheetName: string
} {
  const axis = operation.op === 'delete_cols' ? ('column' as const) : ('row' as const)
  const index = operation.op === 'delete_cols' ? columnIndex(operation.column) : operation.row - 1
  return {
    axis,
    shift: {
      boundary: index,
      delta: -operation.count,
      deleted: { start: index, end: index + operation.count - 1 },
    },
    deletedSheetName:
      state.file.sheets.find((sheet) => sheet.id === operation.sheetId)?.name ??
      sheetNameOf(operation.sheetId) ??
      '',
  }
}

function removedWithSpan(
  spec: ReturnType<typeof deleteSpanSpec>,
  row: number,
  column: number,
): boolean {
  const index = spec.axis === 'column' ? column : row
  return index >= spec.shift.deleted.start && index <= spec.shift.deleted.end
}

function deletedSpanTextError(
  texts: readonly string[],
  spec: ReturnType<typeof deleteSpanSpec>,
  qualifiedOnly: boolean,
): string | null {
  for (const text of texts) {
    try {
      shiftFormulaText(text, spec.deletedSheetName, spec.shift, spec.axis, qualifiedOnly)
    } catch (error) {
      if (error instanceof StructuralShiftError) {
        const span = spec.axis === 'column' ? 'columns' : 'rows'
        return (
          `A formula (${text.length > 80 ? `${text.slice(0, 80)}…` : text}) references only the ` +
          `deleted ${span} — the save cannot rewrite it to #REF! yet, so the deletion would ` +
          'fail there. Update or remove such formulas first (find_cells locates them), then retry.'
        )
      }
      throw error
    }
  }
  return null
}

export async function structuralDeleteFormulaError(
  state: LazyWorkbookState,
  workbook: { getSheets(): { getSheetId(): string; getSheetName(): string }[] },
  operation: DeleteSpanOp,
): Promise<string | null> {
  if ([...state.editJournal.structuralOps.values()].some((ops) => ops.length > 0)) return null
  const sheets = workbook.getSheets()
  const spec = deleteSpanSpec(
    state,
    (id) => sheets.find((sheet) => sheet.getSheetId() === id)?.getSheetName(),
    operation,
  )
  const fileSheetIds = new Set(state.file.sheets.map((sheet) => sheet.id))
  for (const sheet of sheets) {
    const sheetId = sheet.getSheetId()
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    const targetSheet = sheetId === operation.sheetId
    const removed = (row: number, column: number) =>
      targetSheet && removedWithSpan(spec, row, column)
    const journalCells = state.editJournal.cells.get(sheetId)
    const texts: string[] = []
    if (journalCells) {
      for (const entry of journalCells.values()) {
        if (entry.formula && !removed(entry.row, entry.column)) texts.push(entry.formula)
      }
    }
    if (fileSheetIds.has(sheetId)) {
      let result
      try {
        result = await window.desktopApi.readWorkbookFormulas({
          sessionId: state.file.sessionId,
          sheetId,
        })
      } catch {
        return null
      }
      if (result.truncated || !result.indexingComplete) return null
      for (const cell of indexedFormulas(
        result.cells,
        new SharedFormulaLookup(result.sharedGroups),
      )) {

        const entry = journalCells?.get(`${cell.row}:${cell.column}`)
        if (entry && (entry.hasValue || entry.formula)) continue
        if (removed(cell.row, cell.column)) continue
        texts.push(cell.formula)
      }
    }

    const error = deletedSpanTextError(texts, spec, !targetSheet)
    if (error) return error
  }
  return null
}

export function structuralDeleteFormulaErrorSync(
  state: LazyWorkbookState,
  workbook: {
    getSheets(): {
      getSheetId(): string
      getSheetName(): string
      getMaxRows(): number
      getMaxColumns(): number
      getRange(
        row: number,
        column: number,
        rows: number,
        columns: number,
      ): { getFormulas(): string[][] }
    }[]
  },
  operation: DeleteSpanOp,
): string | null {

  const structuralShifted = [...state.editJournal.structuralOps.values()].some(
    (ops) => ops.length > 0,
  )
  if (!state.formulaMode && structuralShifted) return null
  const sheets = workbook.getSheets()
  const spec = deleteSpanSpec(
    state,
    (id) => sheets.find((sheet) => sheet.getSheetId() === id)?.getSheetName(),
    operation,
  )
  for (const sheet of sheets) {
    const sheetId = sheet.getSheetId()
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    const targetSheet = sheetId === operation.sheetId
    const removed = (row: number, column: number) =>
      targetSheet && removedWithSpan(spec, row, column)
    const texts: string[] = []
    if (state.formulaMode) {

      const formulas = sheet.getRange(0, 0, sheet.getMaxRows(), sheet.getMaxColumns()).getFormulas()
      formulas.forEach((cells, row) =>
        cells.forEach((formula, column) => {
          if (formula && !removed(row, column)) texts.push(formula)
        }),
      )
    } else {
      const journalCells = state.editJournal.cells.get(sheetId)
      if (journalCells) {
        for (const entry of journalCells.values()) {
          if (entry.formula && !removed(entry.row, entry.column)) texts.push(entry.formula)
        }
      }
      const harvested = state.formulaText.get(sheetId)
      if (harvested) {
        for (const [key, text] of harvested) {
          const entry = journalCells?.get(key)
          if (entry && (entry.hasValue || entry.formula)) continue
          const [row, column] = key.split(':').map(Number)
          if (removed(row ?? -1, column ?? -1)) continue
          texts.push(text)
        }
      }
      state.sharedFormulaGroups.get(sheetId)?.forEachFollower((row, column, group) => {
        const entry = journalCells?.get(`${row}:${column}`)
        if (entry && (entry.hasValue || entry.formula)) return
        if (removed(row, column)) return
        texts.push(sharedFormulaText(group, row, column))
      })
    }
    const error = deletedSpanTextError(texts, spec, !targetSheet)
    if (error) return error
  }
  return null
}

export function streamedPinBudgetError(
  state: LazyWorkbookState,
  needs: ReadonlyMap<string, ReadonlySet<number>>,
): string | null {
  let needed = 0
  for (const cells of needs.values()) needed += cells.size
  if (needed === 0) return null
  let pinnedCount = 0
  for (const pinned of state.closure.pinned.values()) pinnedCount += pinned.size
  if (pinnedCount + needed <= CLOSURE_MAX_CELLS) return null
  return (
    'This workbook is too large for a full load — formulas stay live here by loading the file cells they reference ' +
    `into the engine, within a session budget of ${CLOSURE_MAX_CELLS.toLocaleString('en-US')} cells. This batch's formulas need ` +
    `~${needed.toLocaleString('en-US')} more cells (${pinnedCount.toLocaleString('en-US')} already loaded) and exceed it. ` +
    'For statistics over bigger ranges use aggregate_range and write the result as a static value; to extract matching ' +
    'rows use copy_range filterColumn/filterValues (static values, reads the real file data). Formulas referencing only ' +
    'sheets added this session are always fine.'
  )
}

function* formulaOperations(
  operations: readonly WorkbookOperation[],
): Generator<{ sheetId: string; formula: string }> {
  for (const operation of operations) {
    if (operation.op === 'set_formula') {
      yield { sheetId: operation.sheetId, formula: operation.formula }
    } else if (operation.op === 'set_range') {
      for (const row of operation.values) {
        for (const value of row) {
          if (typeof value === 'string' && value.startsWith('=')) {
            yield { sheetId: operation.sheetId, formula: value }
          }
        }
      }
    }
  }
}

function lazyFormulaCostSheets(state: LazyWorkbookState): FormulaCostSheet[] {
  return state.file.sheets.map((sheet) => ({
    name: sheet.name,
    rows: sheet.rowCount,
    columns: sheet.columnCount,
  }))
}

function demoFormulaCostSheets(
  sheets: readonly { name: string; cells: Readonly<Record<string, unknown>> }[],
): FormulaCostSheet[] {
  return sheets.map((sheet) => {
    let rows = 1
    let columns = 1
    for (const address of Object.keys(sheet.cells)) {
      const cell = parseAddress(address)
      rows = Math.max(rows, cell.row + 1)
      columns = Math.max(columns, cell.column + 1)
    }
    return { name: sheet.name, rows, columns }
  })
}
