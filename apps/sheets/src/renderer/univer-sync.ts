import { keepActiveSheet } from './sheet-focus'

import {
  BaselineOffset,
  BooleanNumber,
  BorderStyleTypes,
  CellValueType,
  CommandType,
  DataValidationRenderMode,
  HorizontalAlign,
  type ICellData,
  ICommandService,
  type IRange,
  type IStyleData,
  IUndoRedoService,
  IUniverInstanceService,
  LifecycleStages,
  type Nullable,
  RANGE_TYPE,
  VerticalAlign,
  WrapStrategy,
  type CustomData,
} from '@univerjs/core'
import { IFindReplaceService } from '@univerjs/preset-sheets-find-replace'
import type { IFilterColumn } from '@univerjs/preset-sheets-filter'
import { CustomFilterOperator, SheetsFilterService } from '@univerjs/sheets-filter'
import { FontCache, getFontStyleString, IRenderManagerService } from '@univerjs/engine-render'
import { SheetSkeletonManagerService } from '@univerjs/sheets-ui'
import { CFValueType, type IValueConfig } from '@univerjs/preset-sheets-conditional-formatting'

import { CENTER_ACROSS_END_KEY } from './center-continuous'
import { notifyCfStreamWindow } from './cf-formula-fold'
import {
  THRESHOLD_RANGE_CELL_CAP,
  clampColorScaleStops,
  dataBarNeedsLayout,
  dataBarNeedsValues,
  defaultThreshold,
  evaluateThresholdFormula,
  isSelfContainedFormula,
  layoutDataBar,
  type ThresholdReader,
} from './cf-thresholds'

import type {
  AddConditionalFormatOperation,
  CellFormatPatch,
  StyleColorInput,
  SetDataValidationOperation,
  SetHyperlinkOperation,
} from '@neuprose/xlsx-gateway/domain/workbook-dsl'
import {
  columnIndex,
  columnLabel,
  parseAddress,
  parseRange,
  rangeCellCount,
} from '@neuprose/xlsx-gateway/domain/cell-address'
import { splitSheetRef, type CellBounds } from '@neuprose/xlsx-gateway/domain/chart-visual'
import { InMemoryWorkbookAdapter } from '@neuprose/xlsx-gateway/domain/in-memory-workbook'
import { normalizeStyleColor, resolveStyleColor } from '@neuprose/xlsx-gateway/domain/style-color'
import { WORST_FIRST_ICON_SETS } from '@neuprose/xlsx-gateway/gateway/xlsx-cf'
import type {
  CellFormatState,
  CellScalar,
  CellState,
  WorkbookSnapshot,
} from '@neuprose/xlsx-gateway/domain/workbook.types'
import type {
  WorkbookCellStyle,
  WorkbookCfState,
  WorkbookChartEdit,
  WorkbookDvState,
  WorkbookFile,
  WorkbookFilterState,
  WorkbookFormulaCellsResult,
  WorkbookNoteState,
  WorkbookRangeResult,
  WorkbookRichRun,
  WorkbookVisualObject,
} from '../shared/desktop-api'
import {
  buildStreamedChartGrid,
  hasPendingFormulaCells,
  type ChartGridValue,
  type StreamedCellLike,
  type StreamedChartGrid,
} from './chart-sync-pending'
import {
  escapeCssLeadingDigit,
  fromNeutralStyle,
  bulkConstantFillValueAt,
  journalCellContentAt,
  isSheetRemoved,
  journalEntriesInRange,
  NO_BORDER_STYLE,
  NO_FILL_STYLE,
  notePicturesFor,
  ooxmlTextRotationToUniver,
  plainCellValue,
  recordHyperlinkEdit,
  recordSetRangeValues,
  toRecalcUserInput,
  type CellImageAdd,
  type EditJournal,
  type VisualEditEntry,
} from './edit-journal'
import { sharedFormulaResolverFor } from './shared-formula-journal'
import {
  containsUnresolvedNames,
  cellKey,
  closureFetchRanges,
  computeFormulaClosure,
  keyColumn,
  keyRow,
  recalcReadRanges,
  type ClosureSheetInput,
} from './formula-closure'
import { isPlainArithmeticFormula } from './formula-cached-fallback'
import { degradeQuadraticFormulaCells } from './formula-cost'
import { extractFunctionNames } from './formula-functions'
import { DEFAULT_SHORT_DATE, setSystemShortDate } from '@neuprose/xlsx-gateway/shared/short-date'
import { getWorkbookMdw, REORDER_JOURNAL_MAX_CELLS, setWorkbookMdw } from './app-constants'
import { excelRowPitchPx } from './autofit-line-pitch'
import { batchWrapRowHeights, createUniverWrapMeasurer } from './wrap-row-height-batch'
import {
  EXCEL_DIGIT_PER_PT,
  fontAvailable,
  formatForMeasure,
  SHRINK_TO_FIT_KEY,
} from './numfmt-fix'
import { t } from './i18n/locale'
import { mapProtectedRanges } from './protected-ranges'
import {
  CELL_HIDDEN_KEY,
  CELL_LOCKED_KEY,
  effectiveSheetProtection,
  fileSheetProtection,
} from './sheet-protection'
import { INDENT_STEP_PX } from './selection-format'
import {
  fileRangeToScreenRange,
  fileRangeToScreenRanges,
  indexedThroughScreenRow,
  mapRangeResultToScreen,
  netAxisDelta,
  screenRangeToFileRange,
  screenToFile,
} from './view-transform'
import {
  buildCustomFilters,
  type AdvancedFilterColumn,
  type AdvancedFilterCondition,
} from './AdvancedFilterDialog'
import {
  installCellImages,
  installSparklines,
  installWorkbookVisuals,
  isChartEditorOpen,
  isVisualDragActive,
  type CellImageState,
  type ChartEditData,
  type ChartVectorRead,
  type ShapeEditChanges,
  type SparklineGroupState,
} from './WorkbookVisuals'
import { VISUAL_UNDO_COMMAND_ID } from './undo-carry'
import { largeFilterHiddenRows, largeFilterOwnsSpan } from './large-filter-state'
import {
  BORDER_COMMAND_TYPES,
  CLOSURE_MAX_CELLS,
  journalSuppression,
  lazySheetScreenExtent,
  loadAutoHeightSuppression,
  lazyFileSheetId,
  lazySheetMeta,
  type ActiveWorkbook,
  type LazyWorkbookState,
  type PinnedClosureCell,
  type UniverRuntime,
  type UniverWorksheet,
  type WrapMeasureCoverage,
} from './univer-state'
import type { SheetOutlineState } from './outline-model'
import { externalLinkOverlayCell } from './external-link-values'
import type { ExternalLinkCell } from '../shared/desktop-api'
import { isManualCalculation } from './calc-options'
import {
  registerCellFontAliases,
  richRunFamilies,
  untilCellFontsLoaded,
} from './cell-font-fallback'
import { noteFormulaStreamChunk, requestFullRecalcAfterStream } from './formula-stream-hold'
import { SharedFormulaLookup, indexedFormulas } from './shared-formula-index'
import { threadStore } from './threaded-comments'

export const MINIMUM_SHEET_ROW_COUNT = 1000

function clearUnitUndoHistory(runtime: UniverRuntime, unitId: string): void {
  ;(runtime.univer as unknown as { __getInjector(): { get<T>(token: unknown): T } })
    .__getInjector()
    .get<{ clearUndoRedo(unitId: string): void }>(IUndoRedoService)
    .clearUndoRedo(unitId)
}

function focusCreatedUnit(runtime: UniverRuntime, unitId: string): void {
  runtime.univer.__getInjector().get(IUniverInstanceService).focusUnit(unitId)
}

export const MINIMUM_SHEET_COLUMN_COUNT = 26

export function syncUniver(runtime: UniverRuntime | null, snapshot: WorkbookSnapshot): void {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return
  for (const sheet of snapshot.sheets) {
    const worksheet = workbook.getSheetBySheetId(sheet.id)
    if (!worksheet) continue
    worksheet.setName(sheet.name)
    for (const [address, cell] of Object.entries(sheet.cells)) {
      const range = worksheet.getRange(address)
      if (cell.formula) range.setFormula(cell.formula)
      else if (cell.value === null) range.clearContent()
      else range.setValue(cell.value)
    }
  }
}

export function loadSnapshotIntoUniver(
  runtime: UniverRuntime | null,
  snapshot: WorkbookSnapshot,
  workbookId: string,
  workbookName: string,
): void {
  if (!runtime) return

  // and the QAT undo falls through to the adapter's revision history.
  journalSuppression.active = true
  try {
    loadSnapshotIntoUniverInner(runtime, snapshot, workbookId, workbookName)
  } finally {
    journalSuppression.active = false
  }
}

function loadSnapshotIntoUniverInner(
  runtime: UniverRuntime,
  snapshot: WorkbookSnapshot,
  workbookId: string,
  workbookName: string,
): void {
  const activeWorkbook = runtime.univerAPI.getActiveWorkbook()
  if (activeWorkbook) {
    clearUnitUndoHistory(runtime, activeWorkbook.getId())
    runtime.univerAPI.disposeUnit(activeWorkbook.getId())
  }

  // undo steps so ⌘Z falls through to the adapter's revision history instead

  clearUnitUndoHistory(runtime, workbookId)

  runtime.univerAPI.createWorkbook({
    id: workbookId,
    name: workbookName,
    sheetOrder: snapshot.sheets.map((sheet) => sheet.id),
    sheets: Object.fromEntries(
      snapshot.sheets.map((sheet) => {
        const cellData: Record<
          number,
          Record<number, { v?: string | number | boolean; f?: string }>
        > = {}
        let maximumRow = 0
        let maximumColumn = 0
        for (const [address, cell] of Object.entries(sheet.cells)) {
          const coordinates = parseAddress(address)
          maximumRow = Math.max(maximumRow, coordinates.row)
          maximumColumn = Math.max(maximumColumn, coordinates.column)
          const rowData = cellData[coordinates.row] ?? {}
          rowData[coordinates.column] = cell.formula
            ? { f: cell.formula }
            : cell.value === null
              ? {}
              : { v: cell.value }
          cellData[coordinates.row] = rowData
        }
        return [
          sheet.id,
          {
            id: sheet.id,
            name: sheet.name,
            rowCount: Math.max(MINIMUM_SHEET_ROW_COUNT, maximumRow + 100, sheet.gridRows ?? 0),
            columnCount: Math.max(
              MINIMUM_SHEET_COLUMN_COUNT,
              maximumColumn + 10,
              sheet.gridColumns ?? 0,
            ),
            cellData,
          },
        ]
      }),
    ),
  })
  focusCreatedUnit(runtime, workbookId)

  const workbook = runtime.univerAPI.getActiveWorkbook()
  for (const sheet of snapshot.sheets) {
    const worksheet = workbook?.getSheetBySheetId(sheet.id)
    if (!worksheet) continue
    for (const [address, style] of Object.entries(sheet.styles ?? {})) {
      applyFormatPatchToRange(worksheet.getRange(address), style)
    }
    for (const merge of sheet.merges ?? []) {
      worksheet.getRange(merge).merge()
    }
    for (const [row, heightPoints] of Object.entries(sheet.rowHeights ?? {})) {
      worksheet.setRowHeights(Number(row) - 1, 1, Math.round((heightPoints * 96) / 72))
    }
    for (const [column, widthPx] of Object.entries(sheet.colWidths ?? {})) {
      worksheet.setColumnWidths(columnIndex(column), 1, Math.round(widthPx))
    }
  }
}

export const AGG_CAPTIONS: Record<'sum' | 'count' | 'average' | 'max' | 'min', string> = {
  sum: 'Sum',
  count: 'Count',
  average: 'Average',
  max: 'Max',
  min: 'Min',
}

export function nextSessionPivotName(journal: EditJournal): string {
  const taken = new Set(journal.pivotAdds.map((pivot) => pivot.name.toLowerCase()))
  let index = journal.pivotAdds.length + 1
  while (taken.has(`pivot${index}`)) index += 1
  return `Pivot${index}`
}

export function nextSessionTableName(
  journal: EditJournal,
  reserved: Iterable<string> = [],
): string {
  const taken = new Set(journal.tableAdds.map((table) => table.name.toLowerCase()))
  for (const name of reserved) taken.add(name.toLowerCase())
  let index = journal.tableAdds.length + 1
  while (taken.has(`table${index}`)) index += 1
  return `Table${index}`
}

export function applyFormatPatchToRange(
  range: ReturnType<UniverWorksheet['getRange']>,
  format: CellFormatPatch | CellFormatState,
): void {
  const patch = format as CellFormatPatch
  if (patch.bold !== undefined) range.setFontWeight(patch.bold ? 'bold' : null)
  if (patch.italic !== undefined) range.setFontStyle(patch.italic ? 'italic' : null)
  if (patch.underline !== undefined) range.setFontLine(patch.underline ? 'underline' : null)
  if (patch.strikethrough !== undefined) {

    range.setValue({
      s: { st: patch.strikethrough ? { s: BooleanNumber.TRUE } : null },
    } as unknown as ICellData)
  }
  if (patch.fontFamily !== undefined) {
    if (patch.fontFamily === null) range.setValue({ s: { ff: null } } as unknown as ICellData)
    else range.setFontFamily(patch.fontFamily)
  }
  if (patch.fontSize !== undefined) {
    if (patch.fontSize === null) range.setValue({ s: { fs: null } } as unknown as ICellData)
    else range.setFontSize(patch.fontSize)
  }
  if (patch.fontColor !== undefined) range.setFontColor(displayColor(patch.fontColor))
  if (patch.fill !== undefined) {
    const display =
      patch.fill === null
        ? null
        : 'gradient' in patch.fill
          ? (patch.fill.gradient.stops[0]?.color ?? null)
          : patch.fill.fg
    range.setBackground(displayColor(display) as unknown as string)
  } else if (patch.fillColor !== undefined) {
    range.setBackground(displayColor(patch.fillColor) as unknown as string)
  }
  if (patch.numberFormat !== undefined) range.setNumberFormat(patch.numberFormat ?? 'General')
  if (patch.horizontalAlign !== undefined) {

    if (patch.horizontalAlign === null) range.setValue({ s: { ht: null } } as unknown as ICellData)
    else
      range.setHorizontalAlignment(
        patch.horizontalAlign === 'right' ? 'normal' : patch.horizontalAlign,
      )
  }
  if (patch.verticalAlign !== undefined) {
    if (patch.verticalAlign === null) range.setValue({ s: { vt: null } } as unknown as ICellData)
    else
      range.setVerticalAlignment(patch.verticalAlign === 'center' ? 'middle' : patch.verticalAlign)
  }
  if (patch.wrapText !== undefined) {
    if (patch.wrapText === null) range.setValue({ s: { tb: null } } as unknown as ICellData)
    else range.setWrap(patch.wrapText)
  }
  if (patch.textRotation !== undefined) {
    const rotation =
      patch.textRotation === null
        ? null
        : patch.textRotation === 'vertical'
          ? { v: BooleanNumber.TRUE }
          : { a: patch.textRotation }
    range.setValue({ s: { tr: rotation } } as unknown as ICellData)
  }
  if (patch.indent !== undefined) {

    range.setValue({
      s: { pd: patch.indent ? { l: patch.indent * INDENT_STEP_PX } : null },
    } as unknown as ICellData)
  }
  if (patch.border !== undefined && patch.border !== null) {
    const type = BORDER_COMMAND_TYPES[patch.border.type]
    if (type) {
      range.setBorder(type, BorderStyleTypes.THIN, displayColor(patch.border.color ?? '#000000')!)
    }
  }
}

function displayColor(color: StyleColorInput | null): string | null {
  return color === null ? null : resolveStyleColor(normalizeStyleColor(color))
}

export function toUniverFreeze(freeze: { frozenRows: number; frozenColumns: number } | null): {
  freeze?: { xSplit: number; ySplit: number; startRow: number; startColumn: number }
} {
  if (freeze === null) return {}
  return {
    freeze: {
      xSplit: freeze.frozenColumns,
      ySplit: freeze.frozenRows,
      startRow: freeze.frozenRows === 0 ? -1 : freeze.frozenRows,
      startColumn: freeze.frozenColumns === 0 ? -1 : freeze.frozenColumns,
    },
  }
}

export function loadWorkbookSkeleton(runtime: UniverRuntime | null, file: WorkbookFile): void {
  if (!runtime) return
  const activeWorkbook = runtime.univerAPI.getActiveWorkbook()
  if (activeWorkbook) {
    clearUnitUndoHistory(runtime, activeWorkbook.getId())
    runtime.univerAPI.disposeUnit(activeWorkbook.getId())
  }

  clearUnitUndoHistory(runtime, `file-${file.sha256}`)
  setWorkbookMdw(measureNormalFontMdw(file))
  setSystemShortDate(file.shortDateFormat ?? DEFAULT_SHORT_DATE)
  const created = runtime.univerAPI.createWorkbook({
    id: `file-${file.sha256}`,
    name: file.name,
    sheetOrder: file.sheets.map((sheet) => sheet.id),
    sheets: Object.fromEntries(
      file.sheets.map((sheet) => {
        const visuals = file.visuals.filter((visual) => visual.sheetId === sheet.id)
        const visualRowCount = visuals.reduce(
          (maximum, visual) => Math.max(maximum, visual.anchor.toRow + 1),
          0,
        )
        const visualColumnCount = visuals.reduce(
          (maximum, visual) => Math.max(maximum, visual.anchor.toColumn + 1),
          0,
        )
        const columnCount = Math.max(
          MINIMUM_SHEET_COLUMN_COUNT,
          sheet.columnCount,
          visualColumnCount,
        )
        return [
          sheet.id,
          {
            id: sheet.id,
            name: sheet.name,
            rowCount: Math.max(MINIMUM_SHEET_ROW_COUNT, sheet.rowCount, visualRowCount),
            columnCount,
            hidden: sheet.hidden ? BooleanNumber.TRUE : BooleanNumber.FALSE,
            showGridlines: sheet.showGridLines ? BooleanNumber.TRUE : BooleanNumber.FALSE,
            ...(sheet.rightToLeft ? { rightToLeft: BooleanNumber.TRUE } : {}),
            ...(sheet.showRowColHeaders === false
              ? {
                  rowHeader: { width: 46, hidden: BooleanNumber.TRUE },
                  columnHeader: { height: 20, hidden: BooleanNumber.TRUE },
                }
              : {}),
            ...(sheet.tabColor === null ? {} : { tabColor: sheet.tabColor }),
            defaultRowHeight: (resolveDefaultRowHeightPt(file, sheet) * 96) / 72,

            defaultColumnWidth: characterWidthToPixels(
              sheet.defaultColumnWidth ?? paddedBaseColumnWidth(sheet.baseColumnWidth),
            ),
            ...toUniverFreeze(sheet.freeze),

            ...(sheet.zoomScale === undefined ? {} : { zoomRatio: sheet.zoomScale / 100 }),
            columnData: createColumnData(sheet, file.styles, columnCount),
            cellData: {},
          },
        ]
      }),
    ),
  })
  focusCreatedUnit(runtime, `file-${file.sha256}`)

  const activeMeta = [file.sheets[file.activeTab], ...file.sheets].find(
    (sheet) => sheet && !sheet.hidden,
  )
  if (created && activeMeta) {
    const sheet = created.getSheetBySheetId(activeMeta.id)
    if (sheet) created.setActiveSheet(sheet)
  }
}

export function characterWidthToPixels(width: number): number {
  if (width === 0) return 0
  const mdwPt = getWorkbookMdw() * 0.75
  return (Math.trunc(((256 * width + Math.trunc(128 / mdwPt)) / 256) * mdwPt) * 4) / 3
}

export function paddedBaseColumnWidth(base: number | null | undefined): number {
  const chars = base ?? 8
  const mdw = getWorkbookMdw()
  return Math.trunc(((chars * mdw + 5) / mdw) * 256) / 256
}

const CJK_FAMILY_NAME =
  /[\u1100-\u11ff\u3000-\u303f\u3040-\u30ff\u3130-\u318f\u3400-\u4dbf\u4e00-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef]/

const clampMdw = (mdw: number): number => Math.max(4, Math.min(30, mdw))

export function resolveNormalMdwFamily(file: WorkbookFile): string {
  const normal = file.styles?.[0]
  const themeResolved = normal?.fontFamily ?? 'Calibri'

  let literal = (file.normalFontName ?? '').replace(/^@/, '')
  if (literal === '' && normal?.fontScheme === 'minor') {
    literal = file.themeFonts?.minorEa ?? ''
  }
  if (literal === '' || literal === themeResolved) return themeResolved
  if (
    EXCEL_DIGIT_PER_PT[literal] !== undefined ||
    CJK_FAMILY_NAME.test(literal) ||
    fontAvailable(literal)
  ) {
    return literal
  }
  return themeResolved
}

export function resolveDefaultRowHeightPt(
  file: WorkbookFile,
  sheet: Pick<WorkbookFile['sheets'][number], 'defaultRowHeight' | 'defaultRowHeightFixed'>,
): number {
  const declared = sheet.defaultRowHeight
  if (sheet.defaultRowHeightFixed && declared !== null) return declared
  const size = file.styles?.[0]?.fontSize ?? 11
  const pitchPx = excelRowPitchPx(resolveNormalMdwFamily(file), size, {
    fontBoundingBoxAscent: 0,
    fontBoundingBoxDescent: 0,
  })
  if (pitchPx === 0) return declared ?? 15
  const pitch = (pitchPx * 72) / 96

  if (declared === null) return pitch
  return declared <= pitch + 0.75 ? declared : pitch
}

const MAC_EXCEL_MDW_8_AT_11 = new Set(['Calibri', 'Malgun Gothic', '맑은 고딕'])

export function measureNormalFontMdw(file: WorkbookFile): number {
  const size = file.styles?.[0]?.fontSize ?? 11
  const family = resolveNormalMdwFamily(file)

  if (MAC_EXCEL_MDW_8_AT_11.has(family) && size === 11) return 8
  const perPt = EXCEL_DIGIT_PER_PT[family]
  if (perPt !== undefined) return clampMdw(Math.round(perPt * size))

  if (CJK_FAMILY_NAME.test(family)) return clampMdw(Math.round((8 / 11) * size))
  if (typeof document === 'undefined') return 7
  try {
    const context = document.createElement('canvas').getContext('2d')
    if (!context) return 7

    context.font = `${(size * 96) / 72}px "${family.replace(/["\\]/g, '')}"`
    const width = context.measureText('0').width

    return width > 0 ? clampMdw(Math.floor(width + 0.6)) : 7
  } catch {
    return 7
  }
}

export function normalizeLinkTarget(input: string): string | null {
  const trimmed = input.trim()
  if (trimmed.length === 0 || trimmed.length > 2083) return null
  if (/^(https?:\/\/|mailto:)/i.test(trimmed)) return trimmed
  if (/^#?'?[^'!]+'?!\$?[A-Za-z]{1,3}\$?[0-9]+$/.test(trimmed)) {
    return trimmed.startsWith('#') ? trimmed : `#${trimmed}`
  }
  if (/^[\w-]+(\.[\w-]+)+(\/\S*)?$/.test(trimmed)) return `https://${trimmed}`
  return null
}

export function workbookStructureLocked(state: LazyWorkbookState | null): boolean {
  if (!state) return false
  return (
    state.editJournal.workbookProtection.desired ??
    state.file.workbookProtection?.lockStructure ??
    false
  )
}

export function protectSheetGuard(
  state: LazyWorkbookState,
  sheetId: string,
  nextProtected: boolean,
  hasPasswordInput: boolean,
): string | null {
  if (isSheetRemoved(state.editJournal, sheetId)) return `Unknown sheet: ${sheetId}`
  const current = effectiveSheetProtection(state, sheetId)
  if (!current) return t('appProtectionNeedsIndexed')
  if (!nextProtected && current.hasPassword && !hasPasswordInput) {
    return t('appProtectedWithPassword')
  }
  return null
}

export function applyAiHyperlink(
  state: LazyWorkbookState,
  worksheet: UniverWorksheet,
  op: SetHyperlinkOperation,
): void {
  const sheetId = worksheet.getSheetId()
  const { row, column } = parseAddress(op.address)
  if (op.target === null) {
    recordHyperlinkEdit(state.editJournal, sheetId, row, column, null)
    state.hyperlinkTargets.get(sheetId)?.delete(`${row}:${column}`)
    worksheet.getRange(op.address).setValue({ s: { ul: null, cl: null } } as unknown as ICellData)
    return
  }
  const target = normalizeLinkTarget(op.target)
  if (target === null) {
    throw new Error(
      'set_hyperlink target must be a URL (https://…) or a sheet reference like Sheet1!A1.',
    )
  }
  recordHyperlinkEdit(state.editJournal, sheetId, row, column, target)
  worksheet.getRange(op.address).setValue({
    s: { cl: { rgb: '#0563C1' }, ul: { s: BooleanNumber.TRUE } },
  } as unknown as ICellData)
}

export function applyAiConditionalFormat(
  worksheet: UniverWorksheet,
  op: AddConditionalFormatOperation,
): void {
  const bounds = parseRange(op.range)
  const ranges: IRange[] = [
    {
      startRow: bounds.startRow,
      startColumn: bounds.startColumn,
      endRow: bounds.endRow,
      endColumn: bounds.endColumn,
    },
  ]
  const builder = worksheet.newConditionalFormattingRule()
  const rule = op.rule
  if (rule.kind === 'colorScale') {
    const stops = [
      rule.minColor,
      ...(rule.midColor === undefined ? [] : [rule.midColor]),
      rule.maxColor,
    ]
    const config = stops.map((color, index) => ({
      index,
      color,
      value:
        index === 0
          ? { type: CFValueType.min }
          : index === stops.length - 1
            ? { type: CFValueType.max }
            : { type: CFValueType.percentile, value: 50 },
    }))
    worksheet.addConditionalFormattingRule(
      builder
        .setColorScale(config as Parameters<typeof builder.setColorScale>[0])
        .setRanges(ranges)
        .build(),
    )
    return
  }
  if (rule.kind === 'dataBar') {
    worksheet.addConditionalFormattingRule(
      builder
        .setDataBar({
          min: { type: CFValueType.min },
          max: { type: CFValueType.max },
          positiveColor: rule.color ?? '#638EC6',
          nativeColor: '#FF555A',
          isShowValue: true,
        } as Parameters<typeof builder.setDataBar>[0])
        .setRanges(ranges)
        .build(),
    )
    return
  }
  let styled = buildAiHighlight(builder, rule)
  if (rule.format.fillColor !== undefined) styled = styled.setBackground(rule.format.fillColor)
  if (rule.format.fontColor !== undefined) styled = styled.setFontColor(rule.format.fontColor)
  if (rule.format.bold) styled = styled.setBold(true)
  if (rule.format.italic) styled = styled.setItalic(true)
  worksheet.addConditionalFormattingRule(styled.setRanges(ranges).build())
}

function buildAiHighlight(
  builder: ReturnType<UniverWorksheet['newConditionalFormattingRule']>,
  rule: Exclude<
    AddConditionalFormatOperation['rule'],
    { kind: 'colorScale' } | { kind: 'dataBar' }
  >,
): CfHighlightBuilder {
  switch (rule.kind) {
    case 'number':
      switch (rule.operator) {
        case 'greaterThan':
          return builder.whenNumberGreaterThan(rule.value)
        case 'greaterThanOrEqual':
          return builder.whenNumberGreaterThanOrEqualTo(rule.value)
        case 'lessThan':
          return builder.whenNumberLessThan(rule.value)
        case 'lessThanOrEqual':
          return builder.whenNumberLessThanOrEqualTo(rule.value)
        case 'equal':
          return builder.whenNumberEqualTo(rule.value)
        case 'notEqual':
          return builder.whenNumberNotEqualTo(rule.value)
        case 'between':
          return builder.whenNumberBetween(rule.value, rule.value2 ?? rule.value)
        case 'notBetween':
          return builder.whenNumberNotBetween(rule.value, rule.value2 ?? rule.value)
      }
      break
    case 'text':
      switch (rule.operator) {
        case 'contains':
          return builder.whenTextContains(rule.text)
        case 'notContains':
          return builder.whenTextDoesNotContain(rule.text)
        case 'beginsWith':
          return builder.whenTextStartsWith(rule.text)
        case 'endsWith':
          return builder.whenTextEndsWith(rule.text)
      }
      break
    case 'blank':
      return rule.blank ? builder.whenCellEmpty() : builder.whenCellNotEmpty()
    case 'duplicate':
      return rule.unique ? builder.setUniqueValues() : builder.setDuplicateValues()
    case 'top10':
      return builder.setRank({
        isBottom: rule.bottom === true,
        isPercent: rule.percent === true,
        value: rule.rank,
      })
    case 'formula':
      return builder.whenFormulaSatisfied(rule.formula)
  }
  throw new Error('Unsupported conditional-format rule.')
}

export function applyAiDataValidation(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  op: SetDataValidationOperation,
): void {
  const range = worksheet.getRange(op.range)
  if (op.validation === null) {
    range.setDataValidation(null)
    return
  }
  const rule = op.validation
  const builder = runtime.univerAPI.newDataValidation()
  const built =
    rule.kind === 'list'
      ? builder.requireValueInList([...rule.values], false, true)
      : rule.kind === 'listRef'
        ? builder.requireValueInRange(worksheet.getRange(rule.range), false, true)
        : rule.kind === 'numberBetween'
          ? builder.requireNumberBetween(rule.min, rule.max)
          : rule.kind === 'dateBetween'
            ? builder.requireDateBetween(new Date(rule.start), new Date(rule.end))
            : rule.kind === 'checkbox'
              ? builder.requireCheckbox()
              : builder.requireFormulaSatisfied(rule.formula)
  range.setDataValidation(built.build())
}

let revealGeneration = 0

function isRtlFacadeSheet(sheet: {
  getSheet?(): { getConfig(): { rightToLeft?: BooleanNumber } }
}): boolean {
  try {
    return sheet.getSheet?.().getConfig().rightToLeft === BooleanNumber.TRUE
  } catch {
    return false
  }
}

export async function revealCellBelowFreeze(
  sheet: {
    scrollToCell(row: number, column: number): unknown
    getVisibleRange(): IRange | null
    getSheet?(): { getConfig(): { rightToLeft?: BooleanNumber } }
  },
  row: number,
  column: number,
): Promise<void> {

  const generation = ++revealGeneration
  if (isRtlFacadeSheet(sheet)) {

    await new Promise((resolve) => setTimeout(resolve, 60))
    if (generation !== revealGeneration) return
    let visible: IRange | null
    try {
      visible = sheet.getVisibleRange()
    } catch {
      return
    }
    if (
      visible &&
      row >= visible.startRow &&
      row <= visible.endRow &&
      column >= visible.startColumn &&
      column <= visible.endColumn
    )
      return
  }

  try {
    const visible = sheet.getVisibleRange()
    if (
      visible &&
      row >= visible.startRow &&
      row <= visible.endRow &&
      column >= visible.startColumn &&
      column <= visible.endColumn
    ) {
      return
    }
  } catch {

  }
  const aimRow = Math.max(0, row - 1)
  let scrollRow = aimRow
  let scrollColumn = column
  let lastStartRow = -1
  let lastStartColumn = -1
  sheet.scrollToCell(scrollRow, scrollColumn)
  for (let attempt = 0; attempt < 4; attempt += 1) {
    await new Promise((resolve) => setTimeout(resolve, 60))
    if (generation !== revealGeneration) return
    let visible: IRange | null
    try {
      visible = sheet.getVisibleRange()
    } catch {
      return
    }
    if (!visible) return

    const overRows = Math.max(0, visible.startRow - aimRow)
    const underRows = Math.max(0, row - visible.endRow)
    const overColumns = Math.max(0, visible.startColumn - column)
    const underColumns = Math.max(0, column - visible.endColumn)
    if (overRows === 0 && overColumns === 0 && underRows === 0 && underColumns === 0) return

    if (visible.startRow === lastStartRow && visible.startColumn === lastStartColumn) return
    lastStartRow = visible.startRow
    lastStartColumn = visible.startColumn
    scrollRow = Math.max(0, scrollRow - overRows + underRows)
    scrollColumn = Math.max(0, scrollColumn - overColumns + underColumns)
    sheet.scrollToCell(scrollRow, scrollColumn)
  }
}

export function installInjectorResolutionGuard(runtime: UniverRuntime): void {
  const injector = runtime.univer.__getInjector() as unknown as Record<string, unknown> & {
    resolutionOngoing?: number
  }
  for (const method of ['createInstance', 'get', 'invoke']) {
    const original = injector[method] as (...args: unknown[]) => unknown
    if (typeof original !== 'function') continue
    injector[method] = function guarded(this: unknown, ...args: unknown[]) {
      const depth = injector.resolutionOngoing ?? 0
      try {
        return original.apply(this, args)
      } catch (error) {
        if (typeof injector.resolutionOngoing === 'number') {
          injector.resolutionOngoing = depth
        }
        throw error
      }
    }
  }
}

export function installFindRevealFix(runtime: UniverRuntime): () => void {
  const injector = (
    runtime.univer as unknown as { __getInjector(): { get<T>(token: unknown): T } }
  ).__getInjector()
  let service: {
    currentMatch$: { subscribe(next: (match: unknown) => void): { unsubscribe(): void } }
  } | null
  try {
    service = injector.get(IFindReplaceService)
  } catch {
    return () => {}
  }

  let lastRevealed: string | null = null
  const NAV_OPERATIONS = new Set([
    'ui.operation.go-to-next-match',
    'ui.operation.go-to-previous-match',
    'ui.operation.open-find-dialog',
    'ui.operation.open-replace-dialog',
    'ui.operation.focus-selection',
  ])

  const navListener = runtime.univerAPI.onBeforeCommandExecute((command: { id: string }) => {
    if (NAV_OPERATIONS.has(command.id)) lastRevealed = null
  })
  const subscription = service?.currentMatch$?.subscribe((match) => {
    const typed = match as {
      unitId?: string
      range?: { subUnitId?: string; range?: IRange }
    } | null
    const range = typed?.range?.range
    if (!range) return
    const key = `${typed?.unitId}:${typed?.range?.subUnitId}:${range.startRow}:${range.startColumn}`
    if (key === lastRevealed) return
    lastRevealed = key

    window.setTimeout(() => {
      const sheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
      if (!sheet) return
      void revealCellBelowFreeze(sheet, range.startRow, range.startColumn)
    }, 0)
  })
  return () => {
    navListener.dispose()
    subscription?.unsubscribe()
  }
}

export function navigateToAnchor(
  runtime: UniverRuntime,
  location: string,
  setMessage: (message: string) => void,
): void {
  const match = /^'?([^'!]+)'?!(\$?[A-Z]+\$?[0-9]+)/.exec(location)
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!match?.[1] || !match[2] || !workbook) {
    setMessage(t('appLinkInternal', { location }))
    return
  }
  const sheet = workbook.getSheets().find((candidate) => candidate.getSheetName() === match[1])
  if (!sheet) {
    setMessage(t('appLinkSheetNotFound', { name: match[1] }))
    return
  }
  try {
    workbook.setActiveSheet(sheet)
    const coordinates = parseAddress(match[2].replace(/\$/g, ''))
    void revealCellBelowFreeze(sheet, coordinates.row, coordinates.column)
  } catch {
    setMessage(t('appLinkJumpFailed', { location }))
  }
}

export function applyDefinedNames(
  runtime: UniverRuntime | null,
  file: WorkbookFile,
  state: LazyWorkbookState,
): void {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return

  const groups = new Map<string, typeof file.definedNames>()
  for (const defined of file.definedNames) {
    const list = groups.get(defined.name) ?? []
    list.push(defined)
    groups.set(defined.name, list)
  }
  const rank = (defined: (typeof file.definedNames)[number]): number =>
    defined.formula.includes('#REF!') ? 2 : defined.sheetIndex === undefined ? 0 : 1
  const ordered = [...groups.values()].flatMap((list) =>
    [...list].sort((a, b) => rank(a) - rank(b)),
  )
  journalSuppression.active = true
  try {
    for (const defined of ordered) {
      try {
        const localSheetId =
          defined.sheetIndex === undefined ? undefined : file.sheets[defined.sheetIndex]?.id
        if (defined.sheetIndex !== undefined && localSheetId === undefined) {
          throw new Error('Scope index out of range.')
        }
        const wb = workbook as unknown as {
          newDefinedNameBuilder(): {
            load(param: Record<string, unknown>): { build(): unknown }
          }
          insertDefinedNameBuilder(param: unknown): void
        }
        wb.insertDefinedNameBuilder(
          wb
            .newDefinedNameBuilder()
            .load({
              name: defined.name,
              formulaOrRefString: defined.formula,

              localSheetId: localSheetId ?? 'AllDefaultWorkbook',
            })
            .build(),
        )
      } catch {

        state.uninstalledDefinedNames.add(defined.name)
      }
    }
  } finally {
    journalSuppression.active = false
  }
}

function encodeNoteText(author: string, text: string): string {
  return author ? `${author}:\n${text}` : text
}

export function applyWorkbookNotes(runtime: UniverRuntime | null, file: WorkbookFile): void {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return

  journalSuppression.active = true
  try {
    applyWorkbookNotesInner(workbook, file)
  } finally {
    journalSuppression.active = false
  }
}

function applyWorkbookNotesInner(
  workbook: NonNullable<ReturnType<UniverRuntime['univerAPI']['getActiveWorkbook']>>,
  file: WorkbookFile,
): void {
  for (const sheet of file.sheets) {
    if (sheet.comments.length === 0) continue
    const worksheet = workbook.getSheetBySheetId(sheet.id)
    if (!worksheet) continue
    for (const comment of sheet.comments) {

      if (comment.thread) continue
      try {
        worksheet.getRange(comment.row, comment.column).createOrUpdateNote({
          id: `note-${sheet.id}-${comment.row}-${comment.column}`,
          row: comment.row,
          col: comment.column,
          width: 220,
          height: 90,
          note: encodeNoteText(comment.author, comment.text),
        })
      } catch {

      }
    }
  }
}

function createColumnData(
  sheet: WorkbookFile['sheets'][number],
  styles: WorkbookFile['styles'],

  columnCount: number,
): Record<number, { w?: number; hd?: BooleanNumber; s?: IStyleData; custom?: CustomData }> {
  const data: Record<
    number,
    { w?: number; hd?: BooleanNumber; s?: IStyleData; custom?: CustomData }
  > = {}
  for (const columnWidth of sheet.columnWidths) {
    const endColumn = Math.min(columnWidth.endColumn, columnCount - 1)

    const width = columnWidth.width
    const pixelWidth = width === undefined ? undefined : characterWidthToPixels(width)

    const style = columnWidth.styleIndex === undefined ? undefined : styles[columnWidth.styleIndex]
    for (let column = columnWidth.startColumn; column <= endColumn; column += 1) {

      data[column] = {
        ...data[column],
        ...(pixelWidth !== undefined && ((width ?? 0) > 0 || !columnWidth.hidden)
          ? { w: pixelWidth }
          : {}),
        ...(columnWidth.hidden ? { hd: BooleanNumber.TRUE } : {}),

        ...(style
          ? { s: toUniverStyle(style), custom: protectionCustom(style).custom ?? null }
          : {}),
      }
    }
  }
  return data
}

export function getScrollAnchor(
  workbook: {
    getScrollStateBySheetId(
      sheetId: string,
    ): { sheetViewStartRow?: number; sheetViewStartColumn?: number } | null | undefined | void
  },
  sheet: {
    getSheetId(): string
    getSheet(): { getFreeze(): { xSplit: number; ySplit: number } }
  },
): { row: number; column: number } | null {
  try {
    const scroll = workbook.getScrollStateBySheetId(sheet.getSheetId())
    if (scroll?.sheetViewStartRow == null || scroll.sheetViewStartColumn == null) return null
    const freeze = sheet.getSheet().getFreeze()
    return {
      row: scroll.sheetViewStartRow + freeze.ySplit,
      column: scroll.sheetViewStartColumn + freeze.xSplit,
    }
  } catch {

    return null
  }
}

export async function loadVisibleRange(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  setMessage: (message: string) => void,
  viewportStart?: { row: number; column: number },
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state) return
  const sheetId = worksheet.getSheetId()
  const sheet = lazySheetMeta(state, sheetId)
  if (!sheet) return

  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  const screenRowCount = sheet.rowCount + netAxisDelta(ops, 'row')
  const screenColumnCount = sheet.columnCount + netAxisDelta(ops, 'column')
  if (screenRowCount <= 0 || screenColumnCount <= 0) return
  let visible: IRange | null = null
  try {
    visible = worksheet.getVisibleRange()
  } catch {

  }

  if (viewportStart) {
    const columnSpan = visible ? visible.endColumn - visible.startColumn : 15

    const startColumn = sheet.rightToLeft
      ? Math.max(0, viewportStart.column - columnSpan)
      : viewportStart.column
    visible = {
      startRow: viewportStart.row,
      endRow: viewportStart.row + (visible ? visible.endRow - visible.startRow : 79),
      startColumn,
      endColumn: startColumn + columnSpan,
    }
  }
  const range = createBufferedRange(
    normalizeVisibleRange(visible, screenRowCount, screenColumnCount),
    screenRowCount,
    screenColumnCount,
  )
  const generation = bumpViewportGeneration(state, sheetId)
  await loadRange(runtime, lazyWorkbookRef, worksheet, range, setMessage)
  await loadFrozenColumnStrip(lazyWorkbookRef, worksheet, sheet, range)
  await loadFrozenRowStrip(lazyWorkbookRef, worksheet, sheet, range)
  await extendWindowPastHiddenRows(
    runtime,
    lazyWorkbookRef,
    worksheet,
    range,
    setMessage,
    screenRowCount,
    generation,
  )
}

const viewportGenerations = new WeakMap<LazyWorkbookState, Map<string, number>>()

function bumpViewportGeneration(state: LazyWorkbookState, sheetId: string): number {
  let perSheet = viewportGenerations.get(state)
  if (!perSheet) {
    perSheet = new Map()
    viewportGenerations.set(state, perSheet)
  }
  const next = (perSheet.get(sheetId) ?? 0) + 1
  perSheet.set(sheetId, next)
  return next
}

function viewportGenerationIs(
  state: LazyWorkbookState,
  sheetId: string,
  generation: number,
): boolean {
  return viewportGenerations.get(state)?.get(sheetId) === generation
}

const HIDDEN_ROW_EXTEND_CELL_CAP = 300_000

export interface HiddenRowWindowInput {
  readonly window: IRange
  readonly hidden: ReadonlySet<number>
  readonly loaded: IRange | undefined
  readonly targetVisibleRows: number
  readonly screenRowCount: number
  readonly cellCap: number
}

export function nextHiddenRowWindow(input: HiddenRowWindowInput): IRange | null {
  const { window, hidden, loaded, targetVisibleRows, screenRowCount, cellCap } = input
  if (window.endRow >= screenRowCount - 1) return null
  if (!loaded || loaded.startRow > window.startRow || loaded.endRow < window.startRow) return null
  const knownEnd = Math.min(window.endRow, loaded.endRow)
  let visibleRows = 0
  for (let row = window.startRow; row <= knownEnd; row += 1) {
    if (!hidden.has(row)) visibleRows += 1
  }
  if (visibleRows >= targetVisibleRows) return null
  const columnSpan = window.endColumn - window.startColumn + 1
  const maxEndRow = Math.min(
    screenRowCount - 1,
    window.startRow + Math.floor(cellCap / columnSpan) - 1,
  )
  const nextEnd = Math.min(maxEndRow, window.endRow + (window.endRow - window.startRow + 1))
  if (nextEnd <= window.endRow) return null
  return { ...window, endRow: nextEnd }
}

async function extendWindowPastHiddenRows(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  range: IRange,
  setMessage: (message: string) => void,
  screenRowCount: number,
  generation: number,
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state) return
  const sheetId = worksheet.getSheetId()
  const sheet = lazySheetMeta(state, sheetId)
  if (!sheet) return
  const current = () =>
    lazyWorkbookRef.current === state && viewportGenerationIs(state, sheetId, generation)

  for (let attempt = 0; attempt < 20; attempt += 1) {
    if (!current()) return
    if (largeFilterOwnsSpan(state, sheetId)) break
    if ((state.hiddenFileRows.get(sheetId)?.size ?? 0) > 0) break
    if (!state.decorationsPendingSheets.has(sheetId)) return
    await new Promise((resolve) => setTimeout(resolve, 250))
  }
  const targetVisibleRows = range.endRow - range.startRow + 1
  let window = range
  while (current()) {
    const hidden = largeFilterHiddenRows(state, sheetId) ?? state.hiddenFileRows.get(sheetId)
    if (!hidden || hidden.size === 0) return
    const next = nextHiddenRowWindow({
      window,
      hidden,
      loaded: state.loadedRanges.get(sheetId),
      targetVisibleRows,
      screenRowCount,
      cellCap: HIDDEN_ROW_EXTEND_CELL_CAP,
    })
    if (!next) return
    window = next
    await loadRange(runtime, lazyWorkbookRef, worksheet, window, setMessage)
    if (!current()) return
    await loadFrozenColumnStrip(lazyWorkbookRef, worksheet, sheet, window)
    await loadFrozenRowStrip(lazyWorkbookRef, worksheet, sheet, window)
  }
}

function degradeCostlyFormulas(
  state: LazyWorkbookState,
  sheetName: string,
  cells: WorkbookRangeResult['cells'],
): WorkbookRangeResult['cells'] {
  return degradeQuadraticFormulaCells(
    cells,
    sheetName,
    state.file.sheets.map((sheet) => ({
      name: sheet.name,
      rows: sheet.rowCount,
      columns: sheet.columnCount,
    })),
  )
}

export async function activateFormulaClosure(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  setMessage: (message: string) => void,
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state || state.formulaMode || state.closure.status !== 'idle') return
  state.closure.status = 'pending'
  const giveUp = (): void => {
    if (lazyWorkbookRef.current !== state) return
    state.closure.status = 'unavailable'

    queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
  }

  const inputs: ClosureSheetInput[] = []
  let indexedCount = 0
  for (const sheet of state.file.sheets) {
    const deadline = Date.now() + 180_000
    for (;;) {
      if (lazyWorkbookRef.current !== state) return
      let result
      try {
        result = await window.desktopApi.readWorkbookFormulas({
          sessionId: state.file.sessionId,
          sheetId: sheet.id,
        })
      } catch {
        return giveUp()
      }
      if (result.truncated) {
        recordCachedFormulaValues(state, sheet.id, result.cells)
        if (truncatedIndexRetiresEngine(state)) state.recalc.engineOverBudget = true
        return giveUp()
      }
      if (result.indexingComplete) {
        storeFormulaText(state, sheet.id, result.cells)
        const shared = storeSharedFormulaGroups(state, sheet.id, result.sharedGroups)
        recordCachedFormulaValues(state, sheet.id, result.cells)

        indexedCount += result.cells.length + shared.followerCount
        if (indexedCount <= CLOSURE_MAX_CELLS) {
          inputs.push({
            id: sheet.id,
            name: sheet.name,
            rowCount: sheet.rowCount,
            columnCount: sheet.columnCount,
            formulas: indexedFormulas(result.cells, shared),
          })
        }
        break
      }
      if (Date.now() > deadline) return giveUp()
      await new Promise((resolve) => setTimeout(resolve, 400))
    }
  }
  if (indexedCount > CLOSURE_MAX_CELLS) return giveUp()
  if (inputs.every((sheet) => sheet.formulas.length === 0)) return giveUp()
  const closure = computeFormulaClosure(inputs, CLOSURE_MAX_CELLS)
  if (!closure.ok) return giveUp()

  if (state.editJournal.structuralOps.size > 0) return giveUp()
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return giveUp()

  for (const [sheetId, cells] of closure.cellsBySheet) {
    const worksheet = workbook.getSheetBySheetId(sheetId)
    const sheetMeta = state.file.sheets.find((candidate) => candidate.id === sheetId)
    if (!worksheet || !sheetMeta) continue
    const pinned = new Map<string, PinnedClosureCell>()
    for (const range of closureFetchRanges(cells)) {
      let result
      try {
        result = await window.desktopApi.readWorkbookRange({
          sessionId: state.file.sessionId,
          sheetId,
          range,
        })
      } catch {
        return giveUp()
      }
      if (lazyWorkbookRef.current !== state) return

      if (state.editJournal.structuralOps.size > 0) {
        state.closure.pinned.clear()
        return giveUp()
      }
      const picked = result.cells.filter((cell) => cells.has(cellKey(cell.row, cell.column)))
      recordCachedFormulaValues(state, sheetId, picked)
      const wanted = degradeCostlyFormulas(state, sheetMeta.name, picked)
      recordRowStyleKeys(state, sheetId, result.rows)
      recordHiddenFileRows(state, sheetId, result.rows, range)
      patchWorksheetRange(
        worksheet,
        undefined,
        range,
        wanted,
        state.file.styles,
        [],
        sheetMeta.tables,
        sheetMeta.pivotTables,
        sheetMeta.freeze,
        true,
        state.editJournal,
        undefined,
        undefined,
        undefined,
        sheetRowColStyleKeys(state, sheetId),
        inheritedWrapLookup(state.file.styles, result.rows, sheetMeta.columnWidths),
        hiddenRowsInfo(state, sheetId),
      )

      for (const cell of wanted) {
        pinned.set(
          `${cell.row}:${cell.column}`,
          cell.formula && !formulaCellKeepsCache(cell)
            ? { f: cell.formula, v: cell.value }
            : { v: cell.value },
        )
      }
    }
    state.closure.pinned.set(sheetId, pinned)
  }
  state.closure.status = 'active'
  setMessage(t('appClosureActive', { count: closure.formulaCount.toLocaleString() }))
}

export interface RawCopyCell {
  v: string | number | boolean | null
  t: number | null
  s: Record<string, unknown> | null

  f: string | null

  fileFormula: string | null
}

export async function readCopySourceDirect(
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  sheetId: string,
  bounds: IRange,
  setMessage: (message: string) => void,
): Promise<RawCopyCell[][] | null> {
  const state = lazyWorkbookRef.current
  if (!state) return null
  const sheetMeta = lazySheetMeta(state, sheetId)
  if (!sheetMeta) return null
  const journal = state.editJournal
  const journalCells = journal.cells.get(sheetId)

  const fileFormulasReliable = (journal.structuralOps.get(sheetId)?.length ?? 0) === 0
  const width = bounds.endColumn - bounds.startColumn + 1
  const rows = bounds.endRow - bounds.startRow + 1
  const out: RawCopyCell[][] = Array.from({ length: rows }, () =>
    Array.from({ length: width }, () => ({
      v: null,
      t: null,
      s: null,
      f: null,
      fileFormula: null,
    })),
  )
  const chunkRows = Math.max(1, Math.floor(SIDECAR_RANGE_CELL_LIMIT / width))
  let showedStreaming = false
  for (let startRow = bounds.startRow; startRow <= bounds.endRow; startRow += chunkRows) {
    if (lazyWorkbookRef.current !== state) return null
    const chunk: IRange = {
      startRow,
      endRow: Math.min(bounds.endRow, startRow + chunkRows - 1),
      startColumn: bounds.startColumn,
      endColumn: bounds.endColumn,
    }
    if (rows > chunkRows) {
      showedStreaming = true
      setMessage(
        t('appStreamingRows', {
          name: state.file.name,
          rows: `${(startRow - bounds.startRow).toLocaleString()} / ${rows.toLocaleString()}`,
        }),
      )
    }

    const deadline = Date.now() + 120_000
    let mapped: MappedRangeRead | null
    for (;;) {
      try {
        mapped = await readSheetRangeMapped(state, sheetId, chunk, sheetMeta)
      } catch {
        return null
      }
      if (lazyWorkbookRef.current !== state) return null
      if (
        mapped === null ||
        mapped.raw.indexingComplete ||
        (mapped.raw.indexedThroughRow !== null && mapped.raw.indexedThroughRow >= mapped.fileEndRow)
      ) {
        break
      }
      if (Date.now() > deadline) return null
      await new Promise((resolve) => setTimeout(resolve, 400))
    }

    for (const cell of mapped?.screen.cells ?? []) {
      if (
        cell.row < chunk.startRow ||
        cell.row > chunk.endRow ||
        cell.column < chunk.startColumn ||
        cell.column > chunk.endColumn
      ) {
        continue
      }
      const target = out[cell.row - bounds.startRow]?.[cell.column - bounds.startColumn]
      if (!target) continue
      const style = cell.styleIndex === undefined ? undefined : state.file.styles[cell.styleIndex]
      if (style) target.s = toUniverStyle(style) as unknown as Record<string, unknown>
      if (cell.formula && fileFormulasReliable) target.fileFormula = cell.formula
      const value = cell.value
      if (typeof value === 'string') {
        target.v = value
        target.t = CellValueType.STRING
      } else if (value !== null && value !== undefined) {
        target.v = value
      }
    }
  }
  if (showedStreaming) setMessage('')

  if (journalCells || journal.bulkConstantFills.get(sheetId)?.length) {
    for (let row = bounds.startRow; row <= bounds.endRow; row += 1) {
      for (let column = bounds.startColumn; column <= bounds.endColumn; column += 1) {
        const entry = journalCells?.get(`${row}:${column}`)
        const target = out[row - bounds.startRow]?.[column - bounds.startColumn]
        if (!target) continue
        if (entry?.styleReset) target.s = null
        if (entry?.style) {
          target.s = {
            ...(target.s ?? {}),
            ...(fromNeutralStyle(entry.style) as Record<string, unknown>),
          }
        }
        const content = journalCellContentAt(journal, sheetId, row, column)
        if (!content.found) continue
        target.fileFormula = null
        if (content.formula) {
          target.f = content.formula
          target.v = null
          target.t = null
        } else {
          target.f = null
          const value = content.value
          if (typeof value === 'string') {
            target.v = value
            target.t = CellValueType.STRING
          } else {
            target.v = value ?? null
            target.t = null
          }
        }
      }
    }
  }
  return out
}

export async function pinStreamedPrecedents(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  needs: ReadonlyMap<string, ReadonlySet<number>>,
): Promise<boolean> {
  const state = lazyWorkbookRef.current
  if (!state || state.formulaMode) return true
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return false
  for (const [sheetId, keys] of needs) {
    const worksheet = workbook.getSheetBySheetId(sheetId)
    const sheetMeta = state.file.sheets.find((candidate) => candidate.id === sheetId)
    if (!worksheet || !sheetMeta || keys.size === 0) continue
    let pinned = state.closure.pinned.get(sheetId)
    if (!pinned) {
      pinned = new Map()
      state.closure.pinned.set(sheetId, pinned)
    }
    const missing = new Set<number>()
    for (const key of keys) {
      if (!pinned.has(`${keyRow(key)}:${keyColumn(key)}`)) missing.add(key)
    }
    if (missing.size === 0) continue
    for (const range of closureFetchRanges(missing)) {

      const deadline = Date.now() + 60_000
      let mapped: MappedRangeRead | null
      for (;;) {
        try {
          mapped = await readSheetRangeMapped(state, sheetId, range, sheetMeta)
        } catch {
          return false
        }
        if (lazyWorkbookRef.current !== state) return false
        if (
          mapped === null ||
          mapped.raw.indexingComplete ||
          (mapped.raw.indexedThroughRow !== null &&
            mapped.raw.indexedThroughRow >= mapped.fileEndRow)
        ) {
          break
        }
        if (Date.now() > deadline) return false
        await new Promise((resolve) => setTimeout(resolve, 400))
      }

      if (!mapped) continue
      recordRowStyleKeys(state, sheetId, mapped.screen.rows)
      recordHiddenFileRows(state, sheetId, mapped.screen.rows, range)

      patchWorksheetRange(
        worksheet,
        undefined,
        range,
        mapped.screen.cells,
        state.file.styles,
        mapped.screen.hyperlinks,
        sheetMeta.tables,
        sheetMeta.pivotTables,
        sheetMeta.freeze,
        false,
        state.editJournal,
        pinned,
        state.recalc.overlay.get(sheetId),
        undefined,
        sheetRowColStyleKeys(state, sheetId),
        inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheetMeta.columnWidths),
        hiddenRowsInfo(state, sheetId),
      )
      for (const cell of mapped.screen.cells) {
        const key = cellKey(cell.row, cell.column)
        if (!missing.has(key)) continue
        pinned.set(`${cell.row}:${cell.column}`, { v: cell.value ?? null })
      }
    }
  }
  return true
}

export interface MappedRangeRead {

  readonly screen: Pick<WorkbookRangeResult, 'cells' | 'rows' | 'merges' | 'hyperlinks'>
  readonly raw: WorkbookRangeResult
  readonly indexedThroughScreen: number | null

  readonly fileEndRow: number
}

const SIDECAR_READ_BATCH_CELLS = 90_000

let sidecarCrashNotified = false

export function noteSidecarCrash(): void {
  sidecarCrashNotified = true
}

let sessionRecoveryInFlight: Promise<boolean> | null = null

const sessionRecoveryAttempted = new WeakSet<object>()

export async function recoverSidecarSession(state: LazyWorkbookState): Promise<boolean> {

  sidecarCrashNotified = false
  if (sessionRecoveryInFlight) return sessionRecoveryInFlight
  if (sessionRecoveryAttempted.has(state)) return false
  sessionRecoveryInFlight = (async () => {
    const path = state.file.path

    if (!path) return false

    const reopened = await window.desktopApi.reopenWorkbook(path)
    if (!reopened) return false

    sessionRecoveryAttempted.add(state)
    state.file = { ...state.file, sessionId: reopened.sessionId }
    for (const timer of state.retryTimers.values()) clearTimeout(timer)
    state.retryTimers.clear()
    state.loadedRanges.clear()
    state.loadingKeys.clear()
    state.frozenStripKeys.clear()
    state.frozenRowStripKeys.clear()
    return true
  })()
  try {
    return await sessionRecoveryInFlight
  } catch {

    return false
  } finally {
    sessionRecoveryInFlight = null
  }
}

export async function readSheetRangeMapped(
  state: LazyWorkbookState,
  sheetId: string,
  screenRange: IRange,
  sheet: WorkbookFile['sheets'][number],
): Promise<MappedRangeRead | null> {
  try {
    return await readSheetRangeMappedOnce(state, sheetId, screenRange, sheet)
  } catch (error: unknown) {

    if (!sidecarCrashNotified || !(await recoverSidecarSession(state))) throw error
    return await readSheetRangeMappedOnce(state, sheetId, screenRange, sheet)
  }
}

async function readSheetRangeMappedOnce(
  state: LazyWorkbookState,
  sheetId: string,
  screenRange: IRange,
  sheet: WorkbookFile['sheets'][number],
): Promise<MappedRangeRead | null> {
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  const fileSheetId = lazyFileSheetId(state, sheetId)
  if (ops.length === 0) {
    const width = screenRange.endColumn - screenRange.startColumn + 1
    const batchRows = Math.max(1, Math.floor(SIDECAR_READ_BATCH_CELLS / width))
    const cells: WorkbookRangeResult['cells'] = []
    const rows: WorkbookRangeResult['rows'] = []
    const merges: WorkbookRangeResult['merges'] = []
    const hyperlinks: WorkbookRangeResult['hyperlinks'] = []
    let raw: WorkbookRangeResult | null = null
    for (
      let startRow = screenRange.startRow;
      startRow <= screenRange.endRow;
      startRow += batchRows
    ) {
      const endRow = Math.min(startRow + batchRows - 1, screenRange.endRow)
      const batch = await window.desktopApi.readWorkbookRange({
        sessionId: state.file.sessionId,
        sheetId: fileSheetId,
        range: { ...screenRange, startRow, endRow },
      })
      cells.push(...batch.cells)
      rows.push(...batch.rows)
      merges.push(...batch.merges)
      hyperlinks.push(...batch.hyperlinks)
      raw = batch

      if (batch.indexedThroughRow === null || batch.indexedThroughRow < endRow) break
    }
    if (!raw) {

      raw = await window.desktopApi.readWorkbookRange({
        sessionId: state.file.sessionId,
        sheetId: fileSheetId,
        range: screenRange,
      })
    }
    return {
      screen: { ...raw, cells, rows, merges, hyperlinks },
      raw,
      indexedThroughScreen: raw.indexedThroughRow,
      fileEndRow: screenRange.endRow,
    }
  }
  const mappedRange = screenRangeToFileRange(ops, screenRange)
  if (
    !mappedRange ||
    mappedRange.startRow >= sheet.rowCount ||
    mappedRange.startColumn >= sheet.columnCount
  ) {
    return null
  }
  const fileRange: IRange = {
    startRow: mappedRange.startRow,
    endRow: Math.min(mappedRange.endRow, sheet.rowCount - 1),
    startColumn: mappedRange.startColumn,
    endColumn: Math.min(mappedRange.endColumn, sheet.columnCount - 1),
  }
  const width = fileRange.endColumn - fileRange.startColumn + 1
  const batchRows = Math.max(1, Math.floor(SIDECAR_READ_BATCH_CELLS / width))
  const cells: WorkbookRangeResult['cells'] = []
  const rows: WorkbookRangeResult['rows'] = []
  const merges: WorkbookRangeResult['merges'] = []
  const hyperlinks: WorkbookRangeResult['hyperlinks'] = []
  let raw: WorkbookRangeResult | null = null
  for (let startRow = fileRange.startRow; startRow <= fileRange.endRow; startRow += batchRows) {
    const endRow = Math.min(startRow + batchRows - 1, fileRange.endRow)
    const batch = await window.desktopApi.readWorkbookRange({
      sessionId: state.file.sessionId,
      sheetId: fileSheetId,
      range: { ...fileRange, startRow, endRow },
    })
    cells.push(...batch.cells)
    rows.push(...batch.rows)
    merges.push(...batch.merges)
    hyperlinks.push(...batch.hyperlinks)
    raw = batch

    if (batch.indexedThroughRow === null || batch.indexedThroughRow < endRow) break
  }
  if (!raw) return null
  return {
    screen: mapRangeResultToScreen(ops, { ...raw, cells, rows, merges, hyperlinks }),
    raw,
    indexedThroughScreen: indexedThroughScreenRow(ops, raw.indexedThroughRow),
    fileEndRow: fileRange.endRow,
  }
}

interface VisualUndoStep {
  undo(): void
  redo(): void
}

const visualUndoRegistry = new Map<number, VisualUndoStep>()
let visualUndoSequence = 0
const visualUndoRuntimes = new WeakSet<object>()

export const VISUAL_UNDO_REGISTRY_CAP = 100

function registerVisualUndoStep(step: VisualUndoStep): number {
  const token = ++visualUndoSequence
  visualUndoRegistry.set(token, step)
  while (visualUndoRegistry.size > VISUAL_UNDO_REGISTRY_CAP) {
    const coldest = visualUndoRegistry.keys().next()
    if (coldest.done) break
    visualUndoRegistry.delete(coldest.value)
  }
  return token
}

export function topUndoElement(runtime: UniverRuntime): unknown {
  try {
    const injector = (
      runtime.univer as unknown as {
        __getInjector(): { get<T>(token: unknown): T }
      }
    ).__getInjector()
    return injector.get<{ pitchTopUndoElement(): unknown }>(IUndoRedoService).pitchTopUndoElement()
  } catch {
    return null
  }
}

export function attachVisualUndoToLastStep(
  runtime: UniverRuntime,
  step: VisualUndoStep,

  notThisElement?: unknown,
): void {
  const unitId = runtime.univerAPI.getActiveWorkbook()?.getId()
  if (!unitId) return
  const injector = (
    runtime.univer as unknown as {
      __getInjector(): { get<T>(token: unknown): T }
    }
  ).__getInjector()
  ensureVisualUndoCommand(injector, runtime)
  const token = registerVisualUndoStep(step)
  const mutation = (direction: 'undo' | 'redo') => ({
    id: VISUAL_UNDO_COMMAND_ID,
    params: { token, direction },
  })
  const service = injector.get<{
    pitchTopUndoElement(): {
      unitID: string
      undoMutations: { id: string; params: unknown }[]
      redoMutations: { id: string; params: unknown }[]
    } | null
    pushUndoRedo(item: {
      unitID: string
      undoMutations: { id: string; params: unknown }[]
      redoMutations: { id: string; params: unknown }[]
    }): void
  }>(IUndoRedoService)
  const top = service.pitchTopUndoElement()
  if (top && top.unitID === unitId && top !== notThisElement) {
    top.undoMutations.push(mutation('undo'))
    top.redoMutations.push(mutation('redo'))
    return
  }
  service.pushUndoRedo({
    unitID: unitId,
    undoMutations: [mutation('undo')],
    redoMutations: [mutation('redo')],
  })
}

function ensureVisualUndoCommand(
  injector: { get<T>(token: unknown): T },
  runtime: UniverRuntime,
): void {
  if (visualUndoRuntimes.has(runtime)) return
  visualUndoRuntimes.add(runtime)
  injector
    .get<{
      registerCommand(command: {
        id: string
        type: unknown
        handler: (
          accessor: unknown,
          params?: { token: number; direction: 'undo' | 'redo' },
        ) => boolean
      }): unknown
    }>(ICommandService)
    .registerCommand({
      id: VISUAL_UNDO_COMMAND_ID,
      type: CommandType.MUTATION,
      handler: (_accessor, params) => {
        const entry = params ? visualUndoRegistry.get(params.token) : undefined
        if (!entry || !params) return false

        visualUndoRegistry.delete(params.token)
        visualUndoRegistry.set(params.token, entry)
        if (params.direction === 'undo') entry.undo()
        else entry.redo()
        return true
      },
    })
}

export function pushVisualUndo(runtime: UniverRuntime, step: VisualUndoStep): void {
  const unitId = runtime.univerAPI.getActiveWorkbook()?.getId()
  if (!unitId) return
  const injector = (
    runtime.univer as unknown as {
      __getInjector(): { get<T>(token: unknown): T }
    }
  ).__getInjector()
  ensureVisualUndoCommand(injector, runtime)
  const token = registerVisualUndoStep(step)
  injector
    .get<{
      pushUndoRedo(item: {
        unitID: string
        undoMutations: { id: string; params: { token: number; direction: 'undo' | 'redo' } }[]
        redoMutations: { id: string; params: { token: number; direction: 'undo' | 'redo' } }[]
      }): void
    }>(IUndoRedoService)
    .pushUndoRedo({
      unitID: unitId,
      undoMutations: [{ id: VISUAL_UNDO_COMMAND_ID, params: { token, direction: 'undo' } }],
      redoMutations: [{ id: VISUAL_UNDO_COMMAND_ID, params: { token, direction: 'redo' } }],
    })
}

export function cellValueBounds(cellValue: unknown): CellBounds | null {
  if (typeof cellValue !== 'object' || cellValue === null) return null
  let bounds: CellBounds | null = null
  for (const [rowKey, rowValue] of Object.entries(cellValue)) {
    const row = Number(rowKey)
    if (!Number.isInteger(row) || row < 0) continue
    if (typeof rowValue !== 'object' || rowValue === null) continue
    for (const columnKey of Object.keys(rowValue as Record<string, unknown>)) {
      const column = Number(columnKey)
      if (!Number.isInteger(column) || column < 0) continue
      bounds =
        bounds === null
          ? { startRow: row, endRow: row, startColumn: column, endColumn: column }
          : {
              startRow: Math.min(bounds.startRow, row),
              endRow: Math.max(bounds.endRow, row),
              startColumn: Math.min(bounds.startColumn, column),
              endColumn: Math.max(bounds.endColumn, column),
            }
    }
  }
  return bounds
}

export async function readDemoChartRangeVector(
  runtime: UniverRuntime,
  adapter: InMemoryWorkbookAdapter,
  visualId: string,
  rangeText: string,
): Promise<ChartVectorRead> {
  const visual = adapter.findVisual(visualId)
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const split = splitSheetRef(rangeText)
  const target = split
    ? workbook
        ?.getSheets()
        .find(
          (candidate) => candidate.getSheetName().toLowerCase() === split.sheetName.toLowerCase(),
        )
    : visual
      ? workbook?.getSheetBySheetId(visual.sheetId)
      : null
  if (!target) throw new Error('Unknown sheet for the chart data.')
  const range = (split?.range ?? rangeText).toUpperCase().replace(/\$/g, '')
  const bounds = parseRange(range)
  if (bounds.startRow !== bounds.endRow && bounds.startColumn !== bounds.endColumn) {
    throw new Error(t('appRangeMustBeVector', { range }))
  }
  if (rangeCellCount(bounds) > 1000)
    throw new Error(t('appRangeTooManyCells', { range, max: 1000 }))
  const vector = (
    target.getRange(range).getRawValues() as (string | number | boolean | null | undefined)[][]
  ).flat()
  return { vector, ref: absRangeRef(target.getSheetName(), range) }
}

export function projectVisualEdits(
  visuals: readonly WorkbookVisualObject[],
  visualEdits: ReadonlyMap<string, VisualEditEntry>,
): WorkbookVisualObject[] {
  const projected = visuals
    .filter((visual) => !visualEdits.get(visual.id)?.remove)
    .map((visual) => {
      const edit = visualEdits.get(visual.id)
      if (!edit) return visual
      return {
        ...visual,
        ...(edit.anchor ? { anchor: edit.anchor } : {}),

        ...(edit.fillColor
          ? { fillColor: edit.fillColor, fillGradient: undefined, fillMediaPath: undefined }
          : {}),
        ...(edit.lineColor ? { lineColor: edit.lineColor } : {}),

        ...(edit.frameSize
          ? { frameWidth: edit.frameSize.width, frameHeight: edit.frameSize.height }
          : {}),
        ...(edit.rotation === undefined ? {} : { rotation: edit.rotation || undefined }),
        ...(edit.flipH === undefined ? {} : { flipH: edit.flipH }),
        ...(edit.flipV === undefined ? {} : { flipV: edit.flipV }),
        ...(edit.altText === undefined ? {} : { altText: edit.altText }),
        ...(edit.editAs === undefined ? {} : { editAs: edit.editAs }),
        ...(edit.hyperlink === undefined ? {} : { hyperlink: edit.hyperlink }),
      }
    })

  const key = (visual: WorkbookVisualObject): number | undefined =>
    visualEdits.get(visual.id)?.zIndex
  const byPart = new Map<string, number[]>()
  projected.forEach((visual, at) => {
    if (key(visual) === undefined) return
    const part = visual.drawingPath ?? visual.sheetId
    byPart.set(part, [...(byPart.get(part) ?? []), at])
  })
  if (byPart.size === 0) return projected
  const result = [...projected]
  for (const slots of byPart.values()) {
    const sorted = slots
      .map((at) => projected[at]!)
      .sort(
        (left, right) =>
          key(left)! - key(right)! || (left.drawingIndex ?? 0) - (right.drawingIndex ?? 0),
      )
    slots.forEach((at, index) => {
      result[at] = sorted[index]!
    })
  }
  return result
}

interface VisualJournalSnapshot {
  readonly add: WorkbookVisualObject | undefined
  readonly edit: VisualEditEntry | undefined
  readonly chartEdit: Omit<WorkbookChartEdit, 'chartPath'> | undefined
}

export function captureVisualJournal(
  state: LazyWorkbookState,
  visualId: string,
  chartPath: string | undefined,
): VisualJournalSnapshot {
  return {
    add: state.editJournal.visualAdds.find((candidate) => candidate.id === visualId),
    edit: state.editJournal.visualEdits.get(visualId),
    chartEdit: chartPath === undefined ? undefined : state.editJournal.chartEdits.get(chartPath),
  }
}

export function restoreVisualJournal(
  state: LazyWorkbookState,
  visualId: string,
  chartPath: string | undefined,
  snapshot: VisualJournalSnapshot,
): void {
  const adds = state.editJournal.visualAdds
  const index = adds.findIndex((candidate) => candidate.id === visualId)
  if (snapshot.add === undefined) {
    if (index >= 0) adds.splice(index, 1)
  } else if (index >= 0) {
    adds[index] = snapshot.add
  } else {
    adds.push(snapshot.add)
  }
  if (snapshot.edit === undefined) state.editJournal.visualEdits.delete(visualId)
  else state.editJournal.visualEdits.set(visualId, snapshot.edit)
  if (chartPath !== undefined) {
    if (snapshot.chartEdit === undefined) state.editJournal.chartEdits.delete(chartPath)
    else state.editJournal.chartEdits.set(chartPath, snapshot.chartEdit)
  }
}

export async function readChartGridValues(
  state: LazyWorkbookState,
  runtime: UniverRuntime,
  sheetId: string,
  rangeText: string,
): Promise<ChartGridValue[][]> {
  return (await readChartGrid(state, runtime, sheetId, rangeText)).values
}

export async function readChartGrid(
  state: LazyWorkbookState,
  runtime: UniverRuntime,
  sheetId: string,
  rangeText: string,
): Promise<StreamedChartGrid> {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const target = workbook?.getSheetBySheetId(sheetId)
  if (!target) throw new Error(`Unknown sheet: ${sheetId}`)
  const range = rangeText.toUpperCase().replace(/\$/g, '')
  const bounds = parseRange(range)
  if (rangeCellCount(bounds) > 2000)
    throw new Error(t('appRangeTooManyCells', { range, max: 2000 }))
  if (state.formulaMode) {

    const fRange = target.getRange(range)
    return {
      values: fRange.getRawValues() as ChartGridValue[][],
      pendingFormula: hasPendingFormulaCells(fRange.getCellDatas().flat()),
    }
  }
  let screenCells: StreamedCellLike[] = []
  const sheetMeta = state.file.sheets.find((candidate) => candidate.id === sheetId)
  if (sheetMeta) {
    const mapped = await readSheetRangeMapped(state, sheetId, { ...bounds }, sheetMeta)
    if (
      mapped &&
      !mapped.raw.indexingComplete &&
      (mapped.indexedThroughScreen === null || mapped.indexedThroughScreen < bounds.endRow)
    ) {
      throw new Error(t('appSheetStillIndexing'))
    }
    screenCells = mapped?.screen.cells ?? []
  }
  return buildStreamedChartGrid(
    bounds,
    screenCells,
    journalEntriesInRange(state.editJournal, sheetId, bounds),
    (row, column) => bulkConstantFillValueAt(state.editJournal, sheetId, row, column),
  )
}

export async function readChartRangeVector(
  state: LazyWorkbookState,
  runtime: UniverRuntime,
  chartPath: string,
  rangeText: string,
): Promise<ChartVectorRead> {
  const workbook = runtime.univerAPI.getActiveWorkbook()

  const split = splitSheetRef(rangeText)
  let sheetId: string | undefined
  if (split) {
    sheetId = state.file.sheets.find(
      (candidate) => candidate.name.toLowerCase() === split.sheetName.toLowerCase(),
    )?.id
  } else {
    sheetId = [...state.file.visuals, ...state.editJournal.visualAdds].find(
      (candidate) => candidate.chartPath === chartPath || candidate.id === chartPath,
    )?.sheetId
  }
  const target = sheetId === undefined ? null : workbook?.getSheetBySheetId(sheetId)
  if (sheetId === undefined || !target) throw new Error('Unknown sheet for the chart data.')
  const range = (split?.range ?? rangeText).toUpperCase().replace(/\$/g, '')
  const bounds = parseRange(range)
  if (bounds.startRow !== bounds.endRow && bounds.startColumn !== bounds.endColumn) {
    throw new Error(t('appRangeMustBeVector', { range }))
  }
  if (rangeCellCount(bounds) > 1000)
    throw new Error(t('appRangeTooManyCells', { range, max: 1000 }))
  const ref = absRangeRef(target.getSheetName(), range)
  if (state.formulaMode) {

    const vector = (
      target.getRange(range).getRawValues() as (string | number | boolean | null | undefined)[][]
    ).flat()
    return { vector, ref }
  }
  const cells = new Map<string, string | number | boolean | null | undefined>()
  const sheetMeta = state.file.sheets.find((candidate) => candidate.id === sheetId)
  if (sheetMeta) {
    const mapped = await readSheetRangeMapped(state, sheetId, { ...bounds }, sheetMeta)
    if (
      mapped &&
      !mapped.raw.indexingComplete &&
      (mapped.indexedThroughScreen === null || mapped.indexedThroughScreen < bounds.endRow)
    ) {
      throw new Error(t('appSheetStillIndexing'))
    }
    for (const cell of mapped?.screen.cells ?? []) {
      cells.set(`${cell.row}:${cell.column}`, cell.value)
    }
  }
  for (const entry of journalEntriesInRange(state.editJournal, sheetId, bounds)) {
    if (entry.hasValue) cells.set(`${entry.row}:${entry.column}`, entry.value)
  }
  for (let row = bounds.startRow; row <= bounds.endRow; row += 1) {
    for (let column = bounds.startColumn; column <= bounds.endColumn; column += 1) {
      const fill = bulkConstantFillValueAt(state.editJournal, sheetId, row, column)
      if (fill.found) cells.set(`${row}:${column}`, fill.value)
    }
  }
  const vector: (string | number | boolean | null | undefined)[] = []
  for (let row = bounds.startRow; row <= bounds.endRow; row += 1) {
    for (let column = bounds.startColumn; column <= bounds.endColumn; column += 1) {
      vector.push(cells.get(`${row}:${column}`))
    }
  }
  return { vector, ref }
}

const RECALC_DEBOUNCE_MS = 600

const RECALC_BUSY_RETRY_MS = 5000
const RECALC_READ_BUDGET = 20_000
const RECALC_MAX_EDITS = 10_000

export const RECALC_MAX_FAILURES = 3

export const RECALC_MAX_FILE_BYTES = 64 * 1024 * 1024
export const RECALC_MAX_GRID_CELLS = 2_000_000

export function recalcOverBudgetAtOpen(
  fileBytes: number | undefined,
  gridCellCount: number,
): boolean {
  return (fileBytes ?? 0) > RECALC_MAX_FILE_BYTES || gridCellCount > RECALC_MAX_GRID_CELLS
}

export function queueFormulaRecalc(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  setMessage: (message: string) => void,
): void {
  const state = lazyWorkbookRef.current
  if (!state || state.formulaMode || state.closure.status !== 'unavailable') return

  if (!state.recalc || state.recalc.failures >= RECALC_MAX_FAILURES) return
  if (state.recalc.engineOverBudget) return

  if ([...state.editJournal.structuralOps.values()].some((ops) => ops.length > 0)) return
  if (state.recalc.timer) clearTimeout(state.recalc.timer)
  state.recalc.timer = setTimeout(() => {
    state.recalc.timer = null
    if (lazyWorkbookRef.current !== state) return
    void runFormulaRecalc(runtime, lazyWorkbookRef, state, setMessage)
  }, RECALC_DEBOUNCE_MS)
}

export function truncatedIndexRetiresEngine(state: {
  readonly cachedFormulaValues: ReadonlyMap<string, ReadonlyMap<string, unknown>>
}): boolean {
  for (const cached of state.cachedFormulaValues.values()) if (cached.size > 0) return true
  return false
}

async function recalcFormulaCellKeys(
  state: LazyWorkbookState,
  sheetId: string,
): Promise<ReadonlySet<number> | null> {
  const cached = state.recalc.formulaCells.get(sheetId)
  if (cached) return cached
  const result = await window.desktopApi.readWorkbookFormulas({
    sessionId: state.file.sessionId,
    sheetId,
  })
  if (result.truncated) {
    state.recalc.formulaCells.set(sheetId, new Set())
    recordCachedFormulaValues(state, sheetId, result.cells)
    if (truncatedIndexRetiresEngine(state)) state.recalc.engineOverBudget = true
    return null
  }
  if (!result.indexingComplete) return null
  storeFormulaText(state, sheetId, result.cells)
  const shared = storeSharedFormulaGroups(state, sheetId, result.sharedGroups)

  recordCachedFormulaValues(state, sheetId, result.cells)
  const keys = new Set<number>()
  for (const cell of result.cells) keys.add(cellKey(cell.row, cell.column))
  shared.forEachFollower((row, column) => keys.add(cellKey(row, column)))
  state.recalc.formulaCells.set(sheetId, keys)
  return keys
}

function storeSharedFormulaGroups(
  state: LazyWorkbookState,
  sheetId: string,
  groups: WorkbookFormulaCellsResult['sharedGroups'],
): SharedFormulaLookup {
  const lookup = new SharedFormulaLookup(groups)
  state.sharedFormulaGroups.set(sheetId, lookup)
  return lookup
}

function storeFormulaText(
  state: LazyWorkbookState,
  sheetId: string,
  cells: readonly { row: number; column: number; formula?: string | undefined }[],
): void {
  let bySheet = state.formulaText.get(sheetId)
  if (!bySheet) {
    bySheet = new Map()
    state.formulaText.set(sheetId, bySheet)
  }

  if (bySheet.size > 200_000) {
    bySheet.clear()
    state.formulaTextTruncated.add(sheetId)
  }
  for (const cell of cells) {
    if (cell.formula) bySheet.set(`${cell.row}:${cell.column}`, cell.formula)
  }
}

async function runFormulaRecalc(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  state: LazyWorkbookState,
  setMessage: (message: string) => void,
): Promise<void> {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  if (!workbook || !worksheet) return
  const sheetId = worksheet.getSheetId()
  if (state.editJournal.sheets.added.has(sheetId)) return
  const edits: { sheetId: string; row: number; column: number; input: string }[] = []
  for (const [editSheetId, entries] of state.editJournal.cells) {
    if (isSheetRemoved(state.editJournal, editSheetId)) continue

    if (state.editJournal.sheets.added.has(editSheetId)) return
    for (const entry of entries.values()) {
      if (!entry.hasValue && !entry.formula) continue
      if (edits.length >= RECALC_MAX_EDITS) return
      edits.push({
        sheetId: editSheetId,
        row: entry.row,
        column: entry.column,
        input: toRecalcUserInput(entry),
      })
    }
  }
  const generation = ++state.recalc.generation
  state.recalc.running = true
  state.recalc.lastRunAt = Date.now()
  try {
    const keys = await recalcFormulaCellKeys(state, sheetId)
    if (lazyWorkbookRef.current !== state) return
    if (!keys || keys.size === 0) {

      if (keys) state.recalc.follow.set(sheetId, { anchorRow: 0, complete: true })
      return
    }
    const viewportStartRow = state.loadedRanges.get(sheetId)?.startRow ?? 0
    const reads = recalcReadRanges(keys, viewportStartRow, RECALC_READ_BUDGET)
    if (reads.length === 0) {
      state.recalc.follow.set(sheetId, { anchorRow: viewportStartRow, complete: true })
      return
    }
    const windowComplete = reads.length === closureFetchRanges(keys).length
    const result = await window.desktopApi.recalcWorkbook({
      sessionId: state.file.sessionId,
      edits,
      reads: reads.map((range) => ({ sheetId, range })),
    })

    if (lazyWorkbookRef.current !== state || state.recalc.generation !== generation) return
    const overlay = new Map<string, PinnedClosureCell>()
    let unsupported = 0
    const journalCells = state.editJournal.cells.get(sheetId)
    const formulaTextBySheet = state.formulaText.get(sheetId)
    const sharedBySheet = state.sharedFormulaGroups.get(sheetId)
    const cachedBySheet = state.cachedFormulaValues.get(sheetId)
    const candidates: { key: string; cell: PinnedClosureCell; cached: CachedFormulaValue }[] = []
    for (const cell of result.cells) {
      if (cell.sheetId !== sheetId || !cell.isFormula) continue

      if (journalCells?.has(`${cell.row}:${cell.column}`)) continue
      const key = `${cell.row}:${cell.column}`
      const formulaText =
        formulaTextBySheet?.get(key) ?? sharedBySheet?.textAt(cell.row, cell.column)
      const cached = cachedBySheet?.get(key)
      if (recalcResultKeepsCache(cell.formatted, formulaText, cached, edits.length > 0)) {
        unsupported += 1
        continue
      }
      candidates.push({
        key,
        cell: {
          v: cell.number ?? cell.formatted,
          ...(cell.isError ? { isError: true } : {}),
        },
        cached,
      })
    }

    const incompleteRun = unsupported > 0
    for (const candidate of candidates) {
      if (
        incompleteRun &&
        edits.length === 0 &&
        overlayBetraysCache(candidate.cell.v, candidate.cached)
      ) {
        unsupported += 1
        continue
      }
      overlay.set(candidate.key, candidate.cell)
    }
    if (incompleteRun) state.recalc.incompleteRuns.add(sheetId)
    else state.recalc.incompleteRuns.delete(sheetId)
    state.recalc.overlay.set(sheetId, overlay)
    state.recalc.follow.set(sheetId, { anchorRow: viewportStartRow, complete: windowComplete })
    const loaded = state.loadedRanges.get(sheetId)
    if (loaded && overlay.size > 0) {
      journalSuppression.active = true
      loadAutoHeightSuppression.active = true
      try {
        applyPinnedOverlay(worksheet, overlay, undefined, loaded)
      } finally {
        journalSuppression.active = false
        loadAutoHeightSuppression.active = false
      }
    }
    state.recalc.failures = 0
    if (isActiveSheet(runtime, sheetId)) {
      setMessage(
        unsupported > 0
          ? t('appRecalcPartial', { count: unsupported })
          : t('appRecalcDone', { count: overlay.size }),
      )
    }
  } catch (error: unknown) {

    if (lazyWorkbookRef.current !== state || state.recalc.generation !== generation) return
    const busy = error instanceof Error && error.message.includes('busy with another recalculation')
    if (!busy) state.recalc.failures += 1

    if (busy) {
      setTimeout(() => {
        if (lazyWorkbookRef.current !== state) return
        queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
      }, RECALC_BUSY_RETRY_MS)
    }
  } finally {
    if (state.recalc.generation === generation) {
      state.recalc.running = false

      try {
        const activeId = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
        if (
          activeId &&
          activeId !== sheetId &&
          lazyWorkbookRef.current === state &&
          state.closure.status === 'unavailable' &&
          state.recalc.failures < RECALC_MAX_FAILURES &&
          !state.recalc.follow.has(activeId)
        ) {
          queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
        }
      } catch {

      }
    }
  }
}

async function loadFrozenColumnStrip(
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  sheet: WorkbookFile['sheets'][number],
  viewportRange: IRange,
): Promise<void> {
  const state = lazyWorkbookRef.current
  const frozenColumns = sheet.freeze?.frozenColumns ?? 0
  if (!state || frozenColumns === 0 || frozenColumns > 8) return
  if (viewportRange.startColumn < frozenColumns) return
  const sheetId = worksheet.getSheetId()
  const stripRange: IRange = {
    startRow: viewportRange.startRow,
    endRow: viewportRange.endRow,
    startColumn: 0,
    endColumn: frozenColumns - 1,
  }
  const stripKey = `${sheetId}:${stripRange.startRow}:${stripRange.endRow}`
  if (state.frozenStripKeys.get(sheetId) === stripKey) return
  state.frozenStripKeys.set(sheetId, stripKey)
  try {
    const mapped = await readSheetRangeMapped(state, sheetId, stripRange, sheet)
    if (lazyWorkbookRef.current !== state || !mapped) {
      state.frozenStripKeys.delete(sheetId)
      return
    }
    const availableEndRow =
      mapped.indexedThroughScreen === null
        ? null
        : Math.min(mapped.indexedThroughScreen, stripRange.endRow)
    if (availableEndRow === null || availableEndRow < stripRange.startRow) {

      state.frozenStripKeys.delete(sheetId)
      return
    }
    if (state.formulaMode) recordCachedFormulaValues(state, sheetId, mapped.screen.cells)
    const stripPatchRange = { ...stripRange, endRow: availableEndRow }
    recordRowStyleKeys(state, sheetId, mapped.screen.rows)
    recordHiddenFileRows(state, sheetId, mapped.screen.rows, stripPatchRange)
    patchWorksheetRange(
      worksheet,
      undefined,
      stripPatchRange,
      state.formulaMode
        ? degradeCostlyFormulas(state, sheet.name, mapped.screen.cells)
        : mapped.screen.cells,
      state.file.styles,
      mapped.screen.hyperlinks,
      sheet.tables,
      sheet.pivotTables,
      sheet.freeze,
      state.formulaMode,
      state.editJournal,
      state.closure.pinned.get(sheetId),
      state.recalc.overlay.get(sheetId),
      undefined,
      sheetRowColStyleKeys(state, sheetId),
      inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheet.columnWidths),
      hiddenRowsInfo(state, sheetId),
    )
    const stripQualifying = wrapAutoFitRows(
      mapped.screen.cells,
      state.file.styles,
      mapped.screen.rows,
      sheet.columnWidths,
      sheet.defaultRowHeightFixed,
      resolveDefaultRowHeightPt(state.file, sheet),
      stripPatchRange,
      mapped.screen.merges,
    )
    measureWrapRowsFromCells(worksheet, stripQualifying, {
      cells: mapped.screen.cells,
      styles: state.file.styles,
      merges: mapped.screen.merges,
      inheritedWrap: inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheet.columnWidths),
      defaultRowHeightPx: defaultRowHeightPx(state, sheetId),
    })
    trackPreIndexMeasuredRows(`file-${state.file.sha256}:${sheetId}`, stripQualifying)
  } catch {
    state.frozenStripKeys.delete(sheetId)
  }
}

async function loadFrozenRowStrip(
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  sheet: WorkbookFile['sheets'][number],
  viewportRange: IRange,
): Promise<void> {
  const state = lazyWorkbookRef.current
  const frozenRows = sheet.freeze?.frozenRows ?? 0
  if (!state || frozenRows === 0 || frozenRows > 8) return
  if (viewportRange.startRow < frozenRows) return
  const sheetId = worksheet.getSheetId()
  const stripRange: IRange = {
    startRow: 0,
    endRow: frozenRows - 1,
    startColumn: viewportRange.startColumn,
    endColumn: viewportRange.endColumn,
  }
  const stripKey = `${sheetId}:${stripRange.startColumn}:${stripRange.endColumn}`
  if (state.frozenRowStripKeys.get(sheetId) === stripKey) return
  state.frozenRowStripKeys.set(sheetId, stripKey)
  try {
    const mapped = await readSheetRangeMapped(state, sheetId, stripRange, sheet)
    if (lazyWorkbookRef.current !== state || !mapped) {
      state.frozenRowStripKeys.delete(sheetId)
      return
    }
    const availableEndRow =
      mapped.indexedThroughScreen === null
        ? null
        : Math.min(mapped.indexedThroughScreen, stripRange.endRow)
    if (availableEndRow === null || availableEndRow < stripRange.startRow) {

      state.frozenRowStripKeys.delete(sheetId)
      return
    }
    if (state.formulaMode) recordCachedFormulaValues(state, sheetId, mapped.screen.cells)
    const stripPatchRange = { ...stripRange, endRow: availableEndRow }
    recordRowStyleKeys(state, sheetId, mapped.screen.rows)
    recordHiddenFileRows(state, sheetId, mapped.screen.rows, stripPatchRange)
    patchWorksheetRange(
      worksheet,
      undefined,
      stripPatchRange,
      state.formulaMode
        ? degradeCostlyFormulas(state, sheet.name, mapped.screen.cells)
        : mapped.screen.cells,
      state.file.styles,
      mapped.screen.hyperlinks,
      sheet.tables,
      sheet.pivotTables,
      sheet.freeze,
      state.formulaMode,
      state.editJournal,
      state.closure.pinned.get(sheetId),
      state.recalc.overlay.get(sheetId),
      undefined,
      sheetRowColStyleKeys(state, sheetId),
      inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheet.columnWidths),
      hiddenRowsInfo(state, sheetId),
      false,
    )
    const stripQualifying = wrapAutoFitRows(
      mapped.screen.cells,
      state.file.styles,
      mapped.screen.rows,
      sheet.columnWidths,
      sheet.defaultRowHeightFixed,
      resolveDefaultRowHeightPt(state.file, sheet),
      stripPatchRange,
      mapped.screen.merges,
    )
    measureWrapRowsFromCells(worksheet, stripQualifying, {
      cells: mapped.screen.cells,
      styles: state.file.styles,
      merges: mapped.screen.merges,
      inheritedWrap: inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheet.columnWidths),
      defaultRowHeightPx: defaultRowHeightPx(state, sheetId),
    })
    trackPreIndexMeasuredRows(`file-${state.file.sha256}:${sheetId}`, stripQualifying)
  } catch {
    state.frozenRowStripKeys.delete(sheetId)
  }
}

const WRAP_REMEASURE_CELL_CAP = 200_000

async function remeasureWrapRowsAcrossSheet(
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheet: WorkbookFile['sheets'][number],
  window: IRange,
  qualifying: readonly number[],
  owner: string | undefined,
): Promise<void> {
  if (state.flags.preloadRunning || state.flags.preloadComplete) return
  const sheetId = worksheet.getSheetId()
  if (!wrapMeasureGate.ready) {

    wrapMeasureGate.deferred.push(() => {
      void remeasureWrapRowsAcrossSheet(
        lazyWorkbookRef,
        worksheet,
        state,
        sheet,
        window,
        qualifying,
        undefined,
      )
    })
    return
  }
  const lastColumn = sheet.columnCount - 1
  const coverage = wrapCoverage(state, sheetId)
  const rows = qualifying.filter((row) => coverageGaps(coverage.get(row), 0, lastColumn).length > 0)
  if (rows.length === 0) return

  const loaded = state.loadedRanges.get(sheetId)
  const resident = loaded
    ? {
        startColumn: Math.min(window.startColumn, loaded.startColumn),
        endColumn: Math.max(window.endColumn, loaded.endColumn),
      }
    : window
  const frozenRows = sheet.freeze?.frozenRows ?? 0
  const frozenColumns = sheet.freeze?.frozenColumns ?? 0

  const bands = coverageGaps(
    [
      [resident.startColumn, resident.endColumn],
      [0, frozenColumns - 1],
    ],
    0,
    lastColumn,
  )
  if (bands.length === 0) {
    coverWrapRows(coverage, rows, 0, lastColumn)
    return
  }
  const bandWidth = bands.reduce((sum, [from, to]) => sum + to - from + 1, 0)
  const requested = (runs: Array<[number, number]>): number =>
    runs.reduce((sum, [from, to]) => sum + (to - from + 1) * bandWidth, 0)
  let runs = groupRowRuns(rows, 40)
  if (requested(runs) > WRAP_REMEASURE_CELL_CAP) runs = groupRowRuns(rows, 0)

  if (requested(runs) > WRAP_REMEASURE_CELL_CAP) return
  const reads: Array<{ range: IRange; mapped: MappedRangeRead }> = []
  for (const [startRow, endRow] of runs) {
    for (const [startColumn, endColumn] of bands) {
      const range = { startRow, endRow, startColumn, endColumn }
      const mapped = await readSheetRangeMapped(state, sheetId, range, sheet)

      if (
        lazyWorkbookRef.current !== state ||
        state.loadingKeys.get(sheetId) !== owner ||
        state.loadedRanges.get(sheetId) !== loaded
      ) {
        return
      }
      if (mapped) reads.push({ range, mapped })
    }
  }
  if (reads.length === 0) return
  const pinned = state.closure.pinned.get(sheetId)
  const pinnedKeys = pinned?.size ? new Set(pinned.keys()) : undefined
  const suppressed = (run: () => void): void => {
    journalSuppression.active = true
    loadAutoHeightSuppression.active = true
    try {
      keepActiveSheet(worksheet, run)
    } finally {
      journalSuppression.active = false
      loadAutoHeightSuppression.active = false
    }
  }

  keepActiveSheet(worksheet, () => {
    for (const { mapped } of reads) applyMerges(worksheet, state, sheetId, mapped.screen.merges)
  })
  suppressed(() => {
    for (const { range, mapped } of reads) {
      patchWorksheetRangeInner(
        worksheet,
        undefined,
        range,
        state.formulaMode
          ? degradeCostlyFormulas(state, sheet.name, mapped.screen.cells)
          : mapped.screen.cells,
        state.file.styles,
        sheet.tables,
        sheet.pivotTables,
        sheet.freeze,
        state.formulaMode,
        undefined,
        sheetRowColStyleKeys(state, sheetId),
        inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheet.columnWidths),
        pinnedKeys,
        hiddenRowsInfo(state, sheetId),
      )
    }
  })
  measureWrapAutoFitRows(worksheet, rows)
  suppressed(() => {
    for (const { range } of reads) {
      const clearStartRow = Math.max(range.startRow, frozenRows)
      const clearStartColumn = Math.max(range.startColumn, frozenColumns)
      if (clearStartRow <= range.endRow && clearStartColumn <= range.endColumn) {
        const clearRows = range.endRow - clearStartRow + 1
        const clearColumns = range.endColumn - clearStartColumn + 1
        const wipe: ICellData[][] = Array.from({ length: clearRows }, (_unused, rowOffset) =>
          Array.from({ length: clearColumns }, (_unusedColumn, columnOffset) =>
            pinnedKeys?.has(`${clearStartRow + rowOffset}:${clearStartColumn + columnOffset}`)
              ? {}
              : { v: null, f: null, si: null, p: null, s: null, t: null, custom: null },
          ),
        )
        worksheet.getRange(clearStartRow, clearStartColumn, clearRows, clearColumns).setValues(wipe)
      }
      if (range.startRow < frozenRows) {

        const kept = { ...range, endRow: Math.min(range.endRow, frozenRows - 1) }
        const overlay = state.recalc.overlay.get(sheetId)
        if (overlay?.size) applyPinnedOverlay(worksheet, overlay, undefined, kept)
        applyJournalOverlay(worksheet, state.editJournal, kept)
      }
    }
  })
  coverWrapRows(coverage, rows, 0, lastColumn)
}

export function groupRowRuns(rows: readonly number[], maxGap: number): Array<[number, number]> {
  const runs: Array<[number, number]> = []
  for (const row of rows) {
    const last = runs[runs.length - 1]
    if (last && row - last[1] <= maxGap + 1) last[1] = row
    else runs.push([row, row])
  }
  return runs
}

const INDEX_WAIT_STALL_LIMIT = 40

export function nextIndexWaitStall(
  stalls: number,
  lastIndexedRow: number | null,
  indexedThroughRow: number | null,
): number | null {
  const progressed =
    indexedThroughRow !== null && (lastIndexedRow === null || indexedThroughRow > lastIndexedRow)
  const next = progressed ? 0 : stalls + 1
  return next >= INDEX_WAIT_STALL_LIMIT ? null : next
}

async function loadRange(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  range: IRange,
  setMessage: (message: string) => void,
  isRetry = false,
  waitForRequestedRange = false,
  waitStalls = 0,
  lastIndexedRow: number | null = null,
  bulk = false,
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state) return
  const sheetId = worksheet.getSheetId()
  const loaded = state.loadedRanges.get(sheetId)

  if (
    !isRetry &&
    loaded &&
    containsRange(loaded, range) &&
    !state.decorationsPendingSheets.has(sheetId)
  ) {
    return
  }
  const requestKey = `${range.startRow}:${range.endRow}:${range.startColumn}:${range.endColumn}`
  if (!isRetry && state.loadingKeys.get(sheetId) === requestKey) return
  const previousTimer = state.retryTimers.get(sheetId)
  if (previousTimer) clearTimeout(previousTimer)
  state.retryTimers.delete(sheetId)
  state.loadingKeys.set(sheetId, requestKey)

  try {
    const sheetMeta = lazySheetMeta(state, sheetId)
    if (!sheetMeta) return
    const mapped = await readSheetRangeMapped(state, sheetId, range, sheetMeta)
    if (lazyWorkbookRef.current !== state || state.loadingKeys.get(sheetId) !== requestKey) {
      return
    }
    const richFamilies = mapped ? richRunFamilies(mapped.screen.cells) : null
    if (richFamilies?.size) {
      await untilCellFontsLoaded(registerCellFontAliases(richFamilies))
      if (lazyWorkbookRef.current !== state || state.loadingKeys.get(sheetId) !== requestKey) {
        return
      }
    }
    if (!mapped) {

      patchWorksheetRange(
        worksheet,

        state.flags.preloadRunning ? undefined : loaded,
        range,
        [],
        state.file.styles,
        [],
        sheetMeta.tables,
        sheetMeta.pivotTables,
        sheetMeta.freeze,
        state.formulaMode,
        state.editJournal,
        state.closure.pinned.get(sheetId),
        state.recalc.overlay.get(sheetId),
        undefined,
        undefined,
        undefined,
        hiddenRowsInfo(state, sheetId),
      )
      if (!state.flags.preloadRunning) state.loadedRanges.set(sheetId, range)
      return
    }
    const availableEndRow =
      mapped.indexedThroughScreen === null
        ? null
        : Math.min(mapped.indexedThroughScreen, range.endRow)

    keepActiveSheet(worksheet, () => applyMerges(worksheet, state, sheetId, mapped.screen.merges))
    let patchedRange: IRange | undefined
    if (availableEndRow !== null && availableEndRow >= range.startRow) {
      const availableRange = { ...range, endRow: availableEndRow }
      const alreadyLoaded = state.loadedRanges.get(sheetId)
      if (!alreadyLoaded || !containsRange(alreadyLoaded, availableRange)) {
        if (state.formulaMode) recordCachedFormulaValues(state, sheetId, mapped.screen.cells)
        recordRowStyleKeys(state, sheetId, mapped.screen.rows)
        recordHiddenFileRows(state, sheetId, mapped.screen.rows, availableRange)
        patchWorksheetRange(
          worksheet,

          state.flags.preloadRunning ? undefined : alreadyLoaded,
          availableRange,
          state.formulaMode
            ? degradeCostlyFormulas(state, sheetMeta.name, mapped.screen.cells)
            : mapped.screen.cells,
          state.file.styles,
          mapped.screen.hyperlinks,
          sheetMeta.tables,
          sheetMeta.pivotTables,
          sheetMeta.freeze,
          state.formulaMode,
          state.editJournal,
          state.closure.pinned.get(sheetId),
          state.recalc.overlay.get(sheetId),
          undefined,
          sheetRowColStyleKeys(state, sheetId),
          inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheetMeta.columnWidths),
          hiddenRowsInfo(state, sheetId),
        )
        if (!state.flags.preloadRunning) state.loadedRanges.set(sheetId, availableRange)
        patchedRange = availableRange

        const recalc = state.recalc
        const follow = recalc.follow.get(sheetId)
        if (
          !state.formulaMode &&
          state.closure.status === 'unavailable' &&
          !recalc.running &&

          recalc.timer === null &&
          Date.now() - recalc.lastRunAt > 3000 &&
          (!follow ||
            (!follow.complete && Math.abs(availableRange.startRow - follow.anchorRow) > 200))
        ) {
          queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
        }
      }
    }
    const result = mapped.raw
    const hasStructuralOps = (state.editJournal.structuralOps.get(sheetId)?.length ?? 0) > 0

    storeFormulaText(state, sheetId, hasStructuralOps ? result.cells : mapped.screen.cells)

    if (!hasStructuralOps) recordCachedFormulaValues(state, sheetId, mapped.screen.cells)
    recordHyperlinks(state, sheetId, mapped.screen.hyperlinks)
    keepActiveSheet(worksheet, () =>
      applyRowProperties(runtime, worksheet, state, sheetId, mapped.screen.rows),
    )

    const wrapWindow = patchedRange ?? (result.indexingComplete ? range : undefined)
    if (wrapWindow && !bulk) {
      const qualifyingCells = wrapAutoFitCells(
        mapped.screen.cells,
        state.file.styles,
        mapped.screen.rows,
        sheetMeta.columnWidths,
        sheetMeta.defaultRowHeightFixed,
        resolveDefaultRowHeightPt(state.file, sheetMeta),
        wrapWindow,
        mapped.screen.merges,
      )
      const qualifying = [...qualifyingCells.keys()].sort((a, b) => a - b)

      const coverage = wrapCoverage(state, sheetId)
      const freshRows = patchedRange ? wrapRowsOutsideCoverage(coverage, qualifyingCells) : []
      const inheritedWrap = inheritedWrapLookup(
        state.file.styles,
        mapped.screen.rows,
        sheetMeta.columnWidths,
      )
      if (freshRows.length > 0) {
        measureWrapRowsFromCells(worksheet, freshRows, {
          cells: mapped.screen.cells,
          styles: state.file.styles,
          merges: mapped.screen.merges,
          inheritedWrap: inheritedWrap,
          defaultRowHeightPx: defaultRowHeightPx(state, sheetId),
        })
        coverWrapRows(coverage, freshRows, wrapWindow.startColumn, wrapWindow.endColumn)
      }
      const sheetKey = `file-${state.file.sha256}:${sheetId}`
      if (result.indexingComplete) {
        const qualifyingWithoutMerges = wrapAutoFitRows(
          mapped.screen.cells,
          state.file.styles,
          mapped.screen.rows,
          sheetMeta.columnWidths,
          sheetMeta.defaultRowHeightFixed,
          resolveDefaultRowHeightPt(state.file, sheetMeta),
          wrapWindow,
        )
        const stale = takeContaminatedRows(
          sheetKey,
          qualifyingWithoutMerges,
          qualifying,
          mapped.screen.merges,
        )
        resetStaleWrapAutoHeights(
          runtime,
          `file-${state.file.sha256}`,
          worksheet,
          stale.reset,
          mapped.screen.rows,
          resolveDefaultRowHeightPt(state.file, sheetMeta),
        )
        measureWrapRowsFromCells(
          worksheet,
          stale.remeasure,
          {
            cells: mapped.screen.cells,
            styles: state.file.styles,
            merges: mapped.screen.merges,
            inheritedWrap: inheritedWrap,
            defaultRowHeightPx: defaultRowHeightPx(state, sheetId),
          },
          false,
        )
        await remeasureWrapRowsAcrossSheet(
          lazyWorkbookRef,
          worksheet,
          state,
          sheetMeta,
          wrapWindow,
          qualifying,
          requestKey,
        )
      } else if (patchedRange) {

        trackPreIndexMeasuredRows(sheetKey, freshRows)
      }
    }

    if (!hasStructuralOps) {
      await applyConditionalRules(worksheet, state, sheetId, result.conditionalRules)
      if (result.indexingComplete) {
        applySheetFilter(
          runtime,
          worksheet,
          state,
          sheetId,
          result.autoFilter,
          result.autoFilterColumns,
        )
        applyDataValidations(runtime, state, sheetId, result.dataValidations)
        state.decorationsPendingSheets.delete(sheetId)
      } else {
        state.decorationsPendingSheets.add(sheetId)
      }
    } else {

      state.decorationsPendingSheets.delete(sheetId)
    }
    if (result.indexingComplete) captureSheetFileState(state, sheetId, result)
    const sheet = sheetMeta
    if (!result.indexingComplete) {

      const indexedRows = (result.indexedThroughRow ?? -1) + 1
      if (
        isActiveSheet(runtime, sheetId) &&
        (result.indexedThroughRow === null || result.indexedThroughRow < mapped.fileEndRow)
      ) {
        setMessage(
          t('appIndexing', { name: sheet?.name ?? sheetId, rows: indexedRows.toLocaleString() }),
        )
      }
      const nextStalls =
        waitForRequestedRange && (availableEndRow === null || availableEndRow < range.endRow)
          ? nextIndexWaitStall(waitStalls, lastIndexedRow, result.indexedThroughRow)
          : null
      if (waitForRequestedRange && nextStalls !== null) {
        await new Promise((resolve) => setTimeout(resolve, 250))
        if (lazyWorkbookRef.current === state) {
          state.loadingKeys.delete(sheetId)
          await loadRange(
            runtime,
            lazyWorkbookRef,
            worksheet,
            range,
            setMessage,
            true,
            true,
            nextStalls,
            result.indexedThroughRow,
            bulk,
          )
        }
      } else {
        const timer = setTimeout(() => {
          if (lazyWorkbookRef.current !== state) return
          state.loadingKeys.delete(sheetId)
          void loadRange(runtime, lazyWorkbookRef, worksheet, range, setMessage, true).then(() =>
            loadFrozenColumnStrip(lazyWorkbookRef, worksheet, sheet, range),
          )
        }, 250)
        state.retryTimers.set(sheetId, timer)
      }
    } else if (isRetry && isActiveSheet(runtime, sheetId)) {

      setMessage('')
    }
  } catch (error: unknown) {
    if (lazyWorkbookRef.current === state && isActiveSheet(runtime, sheetId)) {
      setMessage(error instanceof Error ? error.message : t('appLoadRangeFailed'))
    }
  } finally {
    if (state.loadingKeys.get(sheetId) === requestKey) {
      state.loadingKeys.delete(sheetId)
    }
  }
}

export async function ensureLazyRangeLoaded(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  range: IRange,
  setMessage: (message: string) => void,
  bulk = false,
): Promise<boolean> {
  const initialState = lazyWorkbookRef.current
  if (!initialState) return false
  const extent = lazySheetScreenExtent(initialState, worksheet.getSheetId())
  if (
    !extent ||
    range.startRow < 0 ||
    range.startColumn < 0 ||
    range.endRow >= extent.rows ||
    range.endColumn >= extent.columns
  ) {
    return false
  }
  await loadRange(
    runtime,
    lazyWorkbookRef,
    worksheet,
    range,
    setMessage,
    false,
    true,
    0,
    null,
    bulk,
  )
  const state = lazyWorkbookRef.current
  const loaded = state?.loadedRanges.get(worksheet.getSheetId())
  return state === initialState && loaded !== undefined && containsRange(loaded, range)
}

const SIDECAR_RANGE_CELL_LIMIT = 100_000

export async function applyRangeInLoadedChunks(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  bounds: IRange,
  applyChunk: (chunk: IRange) => void,
  setMessage: (message: string) => void,
  options?: { neighborColumns?: boolean },
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state) throw new Error('No workbook is open.')
  const sheetId = worksheet.getSheetId()

  const extent = lazySheetScreenExtent(state, sheetId)
  const width = bounds.endColumn - bounds.startColumn + 1

  const fullWidth = (options?.neighborColumns ?? true) && extent !== null && extent.columns <= 200
  const loadStartColumn = fullWidth ? 0 : bounds.startColumn
  const loadEndColumn = fullWidth && extent !== null ? extent.columns - 1 : bounds.endColumn
  const loadWidth = Math.max(width, loadEndColumn - loadStartColumn + 1)
  const chunkRows = state.flags.preloadComplete
    ? bounds.endRow - bounds.startRow + 1
    : Math.max(1, Math.floor(SIDECAR_RANGE_CELL_LIMIT / loadWidth))
  const totalRows = bounds.endRow - bounds.startRow + 1

  const lastLoadRow = extent ? Math.min(bounds.endRow, extent.rows - 1) : bounds.endRow
  let showedStreaming = false
  try {
    for (let startRow = bounds.startRow; startRow <= bounds.endRow; startRow += chunkRows) {
      const chunk: IRange = {
        startRow,
        endRow: Math.min(bounds.endRow, startRow + chunkRows - 1),
        startColumn: bounds.startColumn,
        endColumn: bounds.endColumn,
      }
      if (totalRows > chunkRows && isActiveSheet(runtime, sheetId)) {
        showedStreaming = true
        setMessage(
          t('appStreamingRows', {
            name: state.file.name,
            rows: `${(startRow - bounds.startRow).toLocaleString()} / ${totalRows.toLocaleString()}`,
          }),
        )
      }
      if (!state.flags.preloadComplete && extent) {

        const load: IRange = {
          startRow: chunk.startRow,
          endRow: Math.min(chunk.endRow, extent.rows - 1),
          startColumn: loadStartColumn,
          endColumn: Math.min(loadEndColumn, extent.columns - 1),
        }
        const inExtent = load.startRow <= load.endRow && load.startColumn <= load.endColumn
        const loaded = state.loadedRanges.get(sheetId)
        if (inExtent && (!loaded || !containsRange(loaded, load))) {
          const ok = await ensureLazyRangeLoaded(
            runtime,
            lazyWorkbookRef,
            worksheet,
            load,
            setMessage,
            load.endRow < lastLoadRow,
          )
          if (!ok) {
            throw new Error(
              'Part of the target range could not be loaded — retry after the workbook finishes indexing.',
            )
          }
        }
      }
      applyChunk(chunk)
    }
  } finally {

    if (!state.flags.preloadComplete && lazyWorkbookRef.current === state) {
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
      if (active?.getSheetId() === sheetId) {
        void loadVisibleRange(runtime, lazyWorkbookRef, active, setMessage)
      }
    }
    if (showedStreaming && lazyWorkbookRef.current === state && isActiveSheet(runtime, sheetId)) {
      setMessage('')
    }
  }
}

function defaultRowHeightPx(state: LazyWorkbookState, sheetId: string): number {
  const sheet = lazySheetMeta(state, sheetId)
  const points = sheet ? resolveDefaultRowHeightPt(state.file, sheet) : 15
  return Math.round((points * 96) / 72)
}

export function sheetRowColStyleKeys(state: LazyWorkbookState, sheetId: string): Set<string> {
  let keys = state.rowColStyleKeys.get(sheetId)
  if (!keys) {
    keys = new Set()
    const sheet = lazySheetMeta(state, sheetId)
    for (const columnWidth of sheet?.columnWidths ?? []) {
      if (columnWidth.styleIndex === undefined) continue
      const style = state.file.styles[columnWidth.styleIndex]
      if (style) for (const key of Object.keys(toUniverStyle(style))) keys.add(key)
    }
    state.rowColStyleKeys.set(sheetId, keys)
  }
  return keys
}

export interface HiddenRowsInfo {
  readonly rows: ReadonlySet<number>
  readonly coveredThrough: number
}

export function hiddenRowsInfo(
  state: LazyWorkbookState,
  sheetId: string,
): HiddenRowsInfo | undefined {
  const rows = state.hiddenFileRows.get(sheetId)
  if (!rows?.size) return undefined
  return { rows, coveredThrough: state.hiddenRowsCoveredThrough.get(sheetId) ?? -1 }
}

export function recordHiddenFileRows(
  state: LazyWorkbookState,
  sheetId: string,
  rows: WorkbookRangeResult['rows'],
  range: IRange,
): void {
  let hiddenSet = state.hiddenFileRows.get(sheetId)
  for (const row of rows) {
    if (!row.hidden) continue
    if (!hiddenSet) {
      hiddenSet = new Set()
      state.hiddenFileRows.set(sheetId, hiddenSet)
    }
    hiddenSet.add(row.row)
  }
  const covered = state.hiddenRowsCoveredThrough.get(sheetId) ?? -1
  if (range.startRow <= covered + 1 && range.endRow > covered) {
    state.hiddenRowsCoveredThrough.set(sheetId, range.endRow)
  }
}

export function recordRowStyleKeys(
  state: LazyWorkbookState,
  sheetId: string,
  rows: WorkbookRangeResult['rows'],
): void {
  for (const row of rows) {
    if (row.styleIndex === undefined) continue
    const style = state.file.styles[row.styleIndex]
    if (!style) continue
    const keys = sheetRowColStyleKeys(state, sheetId)
    for (const key of Object.keys(toUniverStyle(style))) keys.add(key)
  }
}

function bleedOverrideValue(key: string, normal: WorkbookCellStyle | undefined): unknown {
  switch (key) {
    case 'cl':
      return { rgb: '#000000' }
    case 'bg':
      return { rgb: '#FFFFFF' }
    case 'bd':
      return { t: { ...NO_BORDER_STYLE.t } }
    case 'ul':
    case 'st':
      return { s: BooleanNumber.FALSE }
    case 'ht':
      return HorizontalAlign.UNSPECIFIED
    case 'vt':
      return VerticalAlign.UNSPECIFIED
    case 'tr':
      return { a: 0 }
    case 'n':
      return { pattern: 'General' }
    case 'ff':
      return normal?.fontFamily === undefined ? 'Calibri' : escapeCssLeadingDigit(normal.fontFamily)
    case 'fs':
      return normal?.fontSize ?? 11
    default:
      return undefined
  }
}

export function withRowColOverrides(
  style: IStyleData,
  bleedKeys: ReadonlySet<string> | undefined,
  normal: WorkbookCellStyle | undefined,
): IStyleData {
  if (bleedKeys?.size) {
    const record = style as Record<string, unknown>
    for (const key of bleedKeys) {
      if (record[key] !== undefined) continue
      const override = bleedOverrideValue(key, normal)
      if (override !== undefined) record[key] = override
    }
  }
  return style
}

export function applyRowProperties(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheetId: string,
  rows: WorkbookRangeResult['rows'],
): void {
  if (rows.length === 0) return
  noteFormulaStreamChunk()
  recordRowStyleKeys(state, sheetId, rows)
  let applied = state.appliedRowKeys.get(sheetId)
  if (!applied) {
    applied = new Set()
    state.appliedRowKeys.set(sheetId, applied)
  }
  journalSuppression.active = true
  loadAutoHeightSuppression.active = true
  try {

    const heights: { row: number; px: number }[] = []
    const autoRows: number[] = []
    const hiddenRows: number[] = []

    const claimedFilterRows: number[] = []
    for (const row of rows) {
      if (row.outlineLevel !== undefined || row.collapsed) {
        const outline = sheetOutline(state, sheetId)

        if (!outline.seededRows.has(row.row)) {
          outline.seededRows.add(row.row)
          if (!outline.rows.has(row.row)) {
            outline.rows.set(row.row, {
              level: row.outlineLevel ?? 0,
              collapsed: row.collapsed ?? false,
              fileHidden: row.hidden,
            })
            outline.version += 1
          }
        }
      }
      const key = `${row.row}:${row.height ?? ''}:${row.customHeight ?? false}:${row.hidden}:${row.styleIndex ?? ''}`
      if (applied.has(key)) continue
      applied.add(key)
      if (row.styleIndex !== undefined) {

        const style = state.file.styles[row.styleIndex]
        if (style) {
          worksheet.getSheet().setRowStyle(row.row, toUniverStyle(style))
          const custom = protectionCustom(style).custom
          if (custom) worksheet.getSheet().getRowManager().getRowOrCreate(row.row).custom = custom
        }
      }
      if (row.height !== undefined) {
        const px = Math.round((row.height * 96) / 72)

        heights.push({ row: row.row, px })
        if (!row.customHeight && px >= defaultRowHeightPx(state, sheetId)) {

          autoRows.push(row.row)
        }
      }
      if (row.hidden) {
        const span = state.restoredFilterSpans.get(sheetId)
        if (span && row.row >= span.startRow && row.row <= span.endRow) {

          if (!largeFilterOwnsSpan(state, sheetId)) claimedFilterRows.push(row.row)
        } else {
          hiddenRows.push(row.row)
        }
      }
    }
    if (hiddenRows.length > 0) {
      let hiddenSet = state.hiddenFileRows.get(sheetId)
      if (!hiddenSet) {
        hiddenSet = new Set()
        state.hiddenFileRows.set(sheetId, hiddenSet)
      }
      for (const row of hiddenRows) hiddenSet.add(row)
    }
    heights.sort((a, b) => a.row - b.row)
    let run: { start: number; count: number; px: number } | null = null
    for (const h of heights) {
      if (run && h.row === run.start + run.count && h.px === run.px) {
        run.count += 1
      } else {
        if (run) worksheet.setRowHeightsForced(run.start, run.count, run.px)
        run = { start: h.row, count: 1, px: h.px }
      }
    }
    if (run) worksheet.setRowHeightsForced(run.start, run.count, run.px)

    const unitId = worksheet.getSheet().getUnitId()
    const subUnitId = worksheet.getSheetId()
    const rowRanges = (list: number[]) => {
      const ranges: IRange[] = []
      forEachRowRun(list, (start, count) => {
        ranges.push({
          startRow: start,
          endRow: start + count - 1,
          startColumn: 0,
          endColumn: worksheet.getSheet().getColumnCount() - 1,
        })
      })
      return ranges
    }
    if (autoRows.length > 0) {
      runtime.univerAPI.syncExecuteCommand('sheet.command.set-row-is-auto-height', {
        unitId,
        subUnitId,
        ranges: rowRanges(autoRows),
      })
    }
    if (hiddenRows.length > 0) {

      runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-row-hidden', {
        unitId,
        subUnitId,
        ranges: rowRanges(hiddenRows).map((range) => ({ ...range, rangeType: RANGE_TYPE.ROW })),
      })
    }
    if (claimedFilterRows.length > 0) {
      const filterModel = runtime.univer
        .__getInjector()
        .get(SheetsFilterService)
        .getFilterModel(unitId, subUnitId)
      if (filterModel) {
        const merged = new Set(filterModel.filteredOutRows)
        for (const row of claimedFilterRows) merged.add(row)
        filterModel.filteredOutRows = merged
      } else {

        runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-row-hidden', {
          unitId,
          subUnitId,
          ranges: rowRanges(claimedFilterRows).map((range) => ({
            ...range,
            rangeType: RANGE_TYPE.ROW,
          })),
        })
      }
    }
  } finally {
    journalSuppression.active = false
    loadAutoHeightSuppression.active = false
  }
}

function forEachRowRun(rows: number[], apply: (start: number, count: number) => void): void {
  rows.sort((a, b) => a - b)
  let start = -1
  let count = 0
  for (const row of rows) {
    if (count > 0 && row === start + count) {
      count += 1
    } else {
      if (count > 0) apply(start, count)
      start = row
      count = 1
    }
  }
  if (count > 0) apply(start, count)
}

export function sheetOutline(state: LazyWorkbookState, sheetId: string): SheetOutlineState {
  let outline = state.outline.get(sheetId)
  if (!outline) {
    const meta = lazySheetMeta(state, sheetId)
    outline = {
      rows: new Map(),
      cols: new Map(),
      summaryBelow: meta?.outlineSummaryBelow !== false,
      summaryRight: meta?.outlineSummaryRight !== false,
      version: 0,
      seededRows: new Set(),
    }
    state.outline.set(sheetId, outline)
  }
  return outline
}

function applyMerges(
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheetId: string,
  merges: WorkbookRangeResult['merges'],
): void {
  if (merges.length === 0) return
  let applied = state.appliedMerges.get(sheetId)
  if (!applied) {
    applied = new Set()
    state.appliedMerges.set(sheetId, applied)
  }
  journalSuppression.active = true

  let activeBefore: string | null
  try {
    activeBefore = worksheet.getSelection()?.getActiveRange()?.getA1Notation() ?? null
  } catch {
    activeBefore = null
  }
  let appliedAny = false
  try {
    for (const merge of merges) {
      const key = `${merge.startRow}:${merge.startColumn}:${merge.endRow}:${merge.endColumn}`
      if (applied.has(key)) continue
      applied.add(key)
      try {
        worksheet
          .getRange(
            merge.startRow,
            merge.startColumn,
            merge.endRow - merge.startRow + 1,
            merge.endColumn - merge.startColumn + 1,
          )
          .merge()
        appliedAny = true
      } catch {

      }
    }
  } finally {
    journalSuppression.active = false
  }
  if (appliedAny && activeBefore) {
    try {
      worksheet.getRange(activeBefore).activate()
    } catch {

    }
  }
}

function isActiveSheet(runtime: UniverRuntime, sheetId: string): boolean {
  return runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId() === sheetId
}

export function normalizeVisibleRange(
  visible: IRange | null | undefined,
  rowCount: number,
  columnCount: number,
): IRange {
  const fallback = {
    startRow: 0,
    endRow: Math.min(79, Math.max(0, rowCount - 1)),
    startColumn: 0,
    endColumn: Math.min(25, Math.max(0, columnCount - 1)),
  }
  if (
    !visible ||
    !Number.isFinite(visible.startRow) ||
    !Number.isFinite(visible.endRow) ||
    !Number.isFinite(visible.startColumn) ||
    !Number.isFinite(visible.endColumn) ||
    visible.startRow > visible.endRow ||
    visible.startColumn > visible.endColumn ||
    visible.startRow >= rowCount ||
    visible.startColumn >= columnCount
  ) {
    return fallback
  }
  return {
    startRow: Math.max(0, Math.trunc(visible.startRow)),
    endRow: Math.min(rowCount - 1, Math.max(0, Math.trunc(visible.endRow))),
    startColumn: Math.max(0, Math.trunc(visible.startColumn)),
    endColumn: Math.min(columnCount - 1, Math.max(0, Math.trunc(visible.endColumn))),
  }
}

function createBufferedRange(visible: IRange, rowCount: number, columnCount: number): IRange {
  const rowBuffer = 80
  const columnBuffer = 8

  return {
    startRow: Math.max(0, visible.startRow - rowBuffer),
    endRow: Math.min(rowCount - 1, visible.endRow + rowBuffer),
    startColumn: Math.max(0, visible.startColumn - columnBuffer),
    endColumn: Math.min(columnCount - 1, visible.endColumn + columnBuffer),
  }
}

function containsRange(container: IRange, requested: IRange): boolean {
  return (
    container.startRow <= requested.startRow &&
    container.endRow >= requested.endRow &&
    container.startColumn <= requested.startColumn &&
    container.endColumn >= requested.endColumn
  )
}

const CACHED_FORMULA_VALUES_MAX = 200_000

function recordCachedFormulaValues(
  state: LazyWorkbookState,
  sheetId: string,
  cells: WorkbookRangeResult['cells'],
): void {
  let cached = state.cachedFormulaValues.get(sheetId)
  for (const cell of cells) {
    if (!cell.formula || cell.value === null || cell.value === undefined) continue
    if (cached && cached.size >= CACHED_FORMULA_VALUES_MAX) return
    if (!cached) {
      cached = new Map()
      state.cachedFormulaValues.set(sheetId, cached)
    }
    cached.set(`${cell.row}:${cell.column}`, cell.value)
  }
}

function patchWorksheetRange(
  worksheet: UniverWorksheet,
  previousRange: IRange | undefined,
  range: IRange,
  cells: WorkbookRangeResult['cells'],
  styles: readonly WorkbookCellStyle[],
  hyperlinks: WorkbookRangeResult['hyperlinks'],
  tables: WorkbookFile['sheets'][number]['tables'],
  pivotTables: WorkbookFile['sheets'][number]['pivotTables'],
  freeze: WorkbookFile['sheets'][number]['freeze'],
  useFormulas = false,
  journal?: EditJournal,
  pinned?: ReadonlyMap<string, PinnedClosureCell>,
  recalcOverlay?: ReadonlyMap<string, PinnedClosureCell>,
  arrayFollowers?: ReadonlySet<string>,
  rowColStyleKeys?: ReadonlySet<string>,
  inheritedWrap?: (row: number, column: number) => boolean,
  hiddenRows?: HiddenRowsInfo,
  isViewportWindow = true,
): void {
  noteFormulaStreamChunk()

  const streamSheetId = (worksheet as { getSheet?: () => { getSheetId?: () => string } })
    .getSheet?.()
    ?.getSheetId?.()
  if (streamSheetId && isViewportWindow)
    notifyCfStreamWindow(streamSheetId, range.startRow, range.endRow)
  journalSuppression.active = true

  loadAutoHeightSuppression.active = true
  try {
    keepActiveSheet(worksheet, () => {
      patchWorksheetRangeInner(
        worksheet,
        previousRange,
        range,
        cells,
        styles,
        tables,
        pivotTables,
        freeze,
        useFormulas,
        arrayFollowers,
        rowColStyleKeys,
        inheritedWrap,
        pinned?.size ? new Set(pinned.keys()) : undefined,
        hiddenRows,
      )

      if (recalcOverlay?.size) applyPinnedOverlay(worksheet, recalcOverlay, previousRange, range)
      if (journal) applyJournalOverlay(worksheet, journal, range)
    })
  } finally {
    journalSuppression.active = false
    loadAutoHeightSuppression.active = false
  }
}

function applyPinnedOverlay(
  worksheet: UniverWorksheet,
  pinned: ReadonlyMap<string, PinnedClosureCell>,
  previousRange: IRange | undefined,
  range: IRange,
): void {
  const covers = (candidate: IRange, row: number, column: number): boolean =>
    row >= candidate.startRow &&
    row <= candidate.endRow &&
    column >= candidate.startColumn &&
    column <= candidate.endColumn
  for (const [key, cell] of pinned) {
    const [rowText, columnText] = key.split(':')
    const row = Number(rowText)
    const column = Number(columnText)
    if (!covers(range, row, column) && !(previousRange && covers(previousRange, row, column))) {
      continue
    }
    worksheet
      .getRange(row, column, 1, 1)
      .setValues([
        [
          cell.f !== undefined
            ? cachedFormulaCellData(cell.f, cell.v)
            : typeof cell.v === 'string' && cell.v !== ''
              ? { v: cell.v, t: CellValueType.STRING }
              : { v: cell.v ?? null },
        ],
      ])
  }
}

export function applyJournalOverlay(
  worksheet: UniverWorksheet,
  journal: EditJournal,
  range: IRange,
): void {
  const sheetId = worksheet.getSheetId()
  const fills = journal.bulkConstantFills?.get(sheetId) ?? []
  for (const fill of fills) {
    const startRow = Math.max(range.startRow, fill.startRow)
    const endRow = Math.min(range.endRow, fill.endRow)
    const startColumn = Math.max(range.startColumn, fill.startColumn)
    const endColumn = Math.min(range.endColumn, fill.endColumn)
    if (startRow > endRow || startColumn > endColumn) continue
    const rows = endRow - startRow + 1
    const columns = endColumn - startColumn + 1
    const matrix = Array.from({ length: rows }, (_unused, rowOffset) =>
      Array.from({ length: columns }, (_unusedColumn, columnOffset) => {
        const result = bulkConstantFillValueAt(
          journal,
          sheetId,
          startRow + rowOffset,
          startColumn + columnOffset,
        )
        return result.found ? { v: result.value } : {}
      }),
    )
    worksheet.getRange(startRow, startColumn, rows, columns).setValues(matrix)
  }
  for (const entry of journalEntriesInRange(journal, sheetId, range)) {
    const cellRange = worksheet.getRange(entry.row, entry.column, 1, 1)
    if (entry.hasValue) {

      const baseFont = (): IStyleData =>
        fontTextStyleOf(worksheet.getSheet().getComposedCellStyle(entry.row, entry.column))
      if (entry.formula) cellRange.setValues([[{ f: entry.formula }]])
      else if (entry.value === null) cellRange.clearContent()
      else if (entry.rich && typeof entry.value === 'string') {
        cellRange.setValues([[{ p: toRichTextDocument(entry.value, [...entry.rich], baseFont()) }]])
      } else if (typeof entry.value === 'string' && entry.value.includes('\n')) {
        cellRange.setValues([[{ p: toRichTextDocument(entry.value, [], baseFont()) }]])
      } else cellRange.setValues([[{ v: entry.value }]])
    }

    if (entry.styleReset) {
      cellRange.setValues([[{ s: null } as unknown as ICellData]])
    }
    if (entry.style) {
      cellRange.setValues([[{ s: fromNeutralStyle(entry.style) as IStyleData }]])
      const flags = {
        ...(entry.style.protectionLocked === undefined
          ? {}
          : { [CELL_LOCKED_KEY]: entry.style.protectionLocked }),
        ...(entry.style.protectionHidden === undefined
          ? {}
          : { [CELL_HIDDEN_KEY]: entry.style.protectionHidden }),
      }
      if (Object.keys(flags).length > 0) {
        const existing = worksheet.getSheet().getCellRaw(entry.row, entry.column)?.custom
        cellRange.setValues([[{ custom: { ...existing, ...flags } }]])
      }
    }
  }
}

export const EXCEL_ERROR_LITERALS = new Set([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#SPILL!',
  '#CALC!',
  '#ERROR!',
])

export function engineResultKeepsCache(
  formatted: string,
  formulaText: string | undefined,
): boolean {
  if (formatted === '#NAME?' || formatted === '#ERROR!') return true
  return formulaText !== undefined && usesLocaleDependentFunction(formulaText)
}

export function recalcResultKeepsCache(
  formatted: string,
  formulaText: string | undefined,
  cached: string | number | boolean | null | undefined,
  hasEdits: boolean,
): boolean {
  if (engineResultKeepsCache(formatted, formulaText)) return true
  if (hasEdits) return false
  return (formatted === '' || EXCEL_ERROR_LITERALS.has(formatted)) && hasUsableCachedValue(cached)
}

type CachedFormulaValue = string | number | boolean | undefined

export function overlayBetraysCache(
  value: string | number | boolean | null | undefined,
  cached: CachedFormulaValue,
): boolean {
  if (!hasUsableCachedValue(cached)) return false
  if (value === null || value === undefined) return true
  return String(value) !== String(cached)
}

export function cachedFormulaCellData(
  formula: string,
  value: string | number | boolean | null | undefined,
): { f: string; v?: string | number | boolean; t?: CellValueType } {
  if (value === null || value === undefined) return { f: formula }
  return typeof value === 'string'
    ? { f: formula, v: value, t: CellValueType.STRING }
    : { f: formula, v: value }
}

const LOCALE_DEPENDENT_FUNCTION = /(?:^|[^A-Z0-9_.])(?:NUMBERSTRING|DOLLAR)\s*\(/
export function usesLocaleDependentFunction(formula: string): boolean {
  const segments = formula.split('"')
  for (let index = 0; index < segments.length; index += 2) {
    if (LOCALE_DEPENDENT_FUNCTION.test((segments[index] ?? '').toUpperCase())) return true
  }
  return false
}

const keepsCacheMemo = new Map<string, boolean>()

export interface SupportedFunctionProbe {

  readonly ready: () => boolean

  readonly supports: (name: string) => boolean
}

let supportedFunctionProbe: SupportedFunctionProbe | null = null

export function setSupportedFunctionProbe(probe: SupportedFunctionProbe | null): void {
  supportedFunctionProbe = probe

  keepsCacheMemo.clear()
}

function callsUnsupportedFunction(formula: string, probe: SupportedFunctionProbe): boolean {
  return extractFunctionNames(formula).some((name) => !probe.supports(name))
}

export function formulaKeepsCache(formula: string, hasCachedValue = true): boolean {
  let verdict = keepsCacheMemo.get(formula)
  if (verdict === undefined) {
    if (keepsCacheMemo.size > 20_000) keepsCacheMemo.clear()

    const probe = supportedFunctionProbe
    const registryReady = probe === null || probe.ready()
    verdict =
      formula.includes('__xludf.') ||
      usesLocaleDependentFunction(formula) ||
      containsUnresolvedNames(formula) ||
      (probe !== null && registryReady && callsUnsupportedFunction(formula, probe))

    if (registryReady) keepsCacheMemo.set(formula, verdict)
  }
  return hasCachedValue && verdict
}

export function formulaCellKeepsCache(cell: {
  readonly formula?: string | undefined
  readonly arrayRef?: string | undefined
  readonly value?: string | number | boolean | null | undefined
}): boolean {
  if (!cell.formula) return false
  const usable = hasUsableCachedValue(cell.value)
  if (cell.arrayRef && usable) return true
  return formulaKeepsCache(cell.formula, usable)
}

export function hasUsableCachedValue(value: string | number | boolean | null | undefined): boolean {
  if (value === null || value === undefined) return false
  return !(typeof value === 'string' && EXCEL_ERROR_LITERALS.has(value))
}

export function numericWrapOverride(value: unknown, wrapText: boolean | undefined): boolean {
  return typeof value === 'number' && wrapText === true
}

export function shrinkToFitApplies(
  style: WorkbookCellStyle | undefined,
  text: string,
  formulaPending: boolean,
): style is WorkbookCellStyle {
  return style?.shrinkToFit === true && !style.wrapText && text !== '' && !formulaPending
}

export function joinManualBreaks(value: string): string {
  return value.replace(/\r\n?|\n/g, '')
}

export function inheritedWrapLookup(
  styles: readonly WorkbookCellStyle[],
  rows: WorkbookRangeResult['rows'],
  columnWidths: WorkbookFile['sheets'][number]['columnWidths'],
): (row: number, column: number) => boolean {
  const rowWrap = new Map<number, boolean>()
  for (const row of rows) {
    if (row.styleIndex === undefined) continue
    rowWrap.set(row.row, styles[row.styleIndex]?.wrapText === true)
  }
  const columnSpans = columnWidths
    .filter((span) => span.styleIndex !== undefined)
    .map((span) => ({
      start: span.startColumn,
      end: span.endColumn,
      wrap: styles[span.styleIndex as number]?.wrapText === true,
    }))
  return (row, column) => {
    const fromRow = rowWrap.get(row)
    if (fromRow !== undefined) return fromRow

    let wrap = false
    for (const span of columnSpans) {
      if (column >= span.start && column <= span.end) wrap = span.wrap
    }
    return wrap
  }
}

export function wrapAutoFitRows(
  cells: WorkbookRangeResult['cells'],
  styles: readonly WorkbookCellStyle[],
  rows: WorkbookRangeResult['rows'],
  columnWidths: WorkbookFile['sheets'][number]['columnWidths'],
  defaultRowHeightFixed: boolean | undefined,
  defaultRowHeight: number | null | undefined,
  range: IRange,
  merges?: WorkbookRangeResult['merges'],
): number[] {
  return [
    ...wrapAutoFitCells(
      cells,
      styles,
      rows,
      columnWidths,
      defaultRowHeightFixed,
      defaultRowHeight,
      range,
      merges,
    ).keys(),
  ].sort((a, b) => a - b)
}

export function wrapAutoFitCells(
  cells: WorkbookRangeResult['cells'],
  styles: readonly WorkbookCellStyle[],
  rows: WorkbookRangeResult['rows'],
  columnWidths: WorkbookFile['sheets'][number]['columnWidths'],
  defaultRowHeightFixed: boolean | undefined,
  defaultRowHeight: number | null | undefined,
  range: IRange,
  merges?: WorkbookRangeResult['merges'],
): Map<number, number[]> {
  const qualifying = new Map<number, number[]>()
  if (defaultRowHeightFixed) return qualifying
  const inheritedWrap = inheritedWrapLookup(styles, rows, columnWidths)

  const mergedIntervals = new Map<number, Array<readonly [number, number]>>()
  for (const merge of merges ?? []) {
    for (let row = merge.startRow; row <= merge.endRow; row += 1) {
      if (row < range.startRow || row > range.endRow) continue
      let intervals = mergedIntervals.get(row)
      if (!intervals) {
        intervals = []
        mergedIntervals.set(row, intervals)
      }
      intervals.push([merge.startColumn, merge.endColumn])
    }
  }
  const inMerge = (row: number, column: number): boolean => {
    const intervals = mergedIntervals.get(row)
    if (!intervals) return false
    return intervals.some(([start, end]) => column >= start && column <= end)
  }
  const lockedHeights = new Set<number>()
  const defaultPt = defaultRowHeight ?? 15
  for (const row of rows) {
    if (row.customHeight || (row.height !== undefined && row.height < defaultPt)) {
      lockedHeights.add(row.row)
    }
  }
  for (const cell of cells) {
    if (cell.row < range.startRow || cell.row > range.endRow) continue
    if (cell.column < range.startColumn || cell.column > range.endColumn) continue
    if (lockedHeights.has(cell.row)) continue
    if (inMerge(cell.row, cell.column)) continue
    const style = cell.styleIndex === undefined ? undefined : styles[cell.styleIndex]
    const wraps = style ? style.wrapText === true : inheritedWrap(cell.row, cell.column)
    if (!wraps) continue
    const value = cell.value ?? ''
    if (typeof value !== 'string' || value === '') continue
    let columns = qualifying.get(cell.row)
    if (!columns) qualifying.set(cell.row, (columns = []))
    columns.push(cell.column)
  }
  return qualifying
}

export function coverageGaps(
  covered: WrapMeasureCoverage | undefined,
  start: number,
  end: number,
): Array<[number, number]> {
  const gaps: Array<[number, number]> = []
  let cursor = start
  for (const [from, to] of [...(covered ?? [])].sort((a, b) => a[0] - b[0])) {
    if (to < cursor) continue
    if (from > end) break
    if (from > cursor) gaps.push([cursor, from - 1])
    cursor = Math.max(cursor, to + 1)
    if (cursor > end) break
  }
  if (cursor <= end) gaps.push([cursor, end])
  return gaps
}

export function wrapRowsOutsideCoverage(
  coverage: ReadonlyMap<number, WrapMeasureCoverage>,
  qualifyingCells: ReadonlyMap<number, readonly number[]>,
): number[] {
  const rows: number[] = []
  for (const [row, columns] of qualifyingCells) {
    const covered = coverage.get(row)
    const seen = (column: number): boolean =>
      covered !== undefined && covered.some(([from, to]) => column >= from && column <= to)
    if (!columns.every(seen)) rows.push(row)
  }
  return rows.sort((a, b) => a - b)
}

export function coverWrapRows(
  coverage: Map<number, WrapMeasureCoverage>,
  rows: readonly number[],
  startColumn: number,
  endColumn: number,
): void {
  for (const row of rows) {
    const covered = coverage.get(row) ?? []
    covered.push([startColumn, endColumn])
    coverage.set(row, covered)
  }
}

function wrapCoverage(state: LazyWorkbookState, sheetId: string): Map<number, WrapMeasureCoverage> {
  let coverage = state.measuredWrapRows.get(sheetId)
  if (!coverage) state.measuredWrapRows.set(sheetId, (coverage = new Map()))
  return coverage
}

export interface WrapMeasureFromCells {
  cells: WorkbookRangeResult['cells']
  styles: readonly WorkbookCellStyle[]
  merges: WorkbookRangeResult['merges'] | undefined
  inheritedWrap: (row: number, column: number) => boolean
  defaultRowHeightPx: number
}

export interface PendingWrapMeasure {
  worksheet: UniverWorksheet
  rows: readonly number[]
  keepTaller: boolean

  fromCells?: WrapMeasureFromCells
}

export const wrapMeasureGate: {
  ready: boolean
  runtime: UniverRuntime | null
  pending: PendingWrapMeasure[]
  deferred: Array<() => void>
} = { ready: false, runtime: null, pending: [], deferred: [] }

export function installWrapMeasureLifecycle(runtime: UniverRuntime): { dispose(): void } {
  wrapMeasureGate.ready = false
  wrapMeasureGate.runtime = runtime
  wrapMeasureGate.pending.length = 0
  wrapMeasureGate.deferred.length = 0
  preIndexMeasuredRows.clear()
  return runtime.univerAPI.addEvent(runtime.univerAPI.Event.LifeCycleChanged, (params) => {
    const { stage } = params as { stage: LifecycleStages }
    if (stage < LifecycleStages.Rendered || wrapMeasureGate.ready) return
    wrapMeasureGate.ready = true

    setTimeout(() => {
      for (const item of wrapMeasureGate.pending.splice(0)) {
        if (item.fromCells) {
          measureWrapRowsFromCells(item.worksheet, item.rows, item.fromCells, item.keepTaller)
        } else {
          measureWrapAutoFitRows(item.worksheet, item.rows, item.keepTaller)
        }
      }
      for (const run of wrapMeasureGate.deferred.splice(0)) run()
    }, 0)
  })
}

const preIndexMeasuredRows = new Map<string, Set<number>>()

export function trackPreIndexMeasuredRows(key: string, rows: readonly number[]): void {
  if (rows.length === 0) return
  let tracked = preIndexMeasuredRows.get(key)
  if (!tracked) {
    tracked = new Set()
    preIndexMeasuredRows.set(key, tracked)
  }
  for (const row of rows) tracked.add(row)
}

export function takeContaminatedRows(
  key: string,
  qualifyingWithoutMerges: readonly number[],
  qualifying: readonly number[],
  merges: WorkbookRangeResult['merges'] = [],
): { reset: number[]; remeasure: number[] } {
  const reset: number[] = []
  const remeasure: number[] = []
  const tracked = preIndexMeasuredRows.get(key)
  if (!tracked || tracked.size === 0) return { reset, remeasure }
  const stillQualified = new Set(qualifying)
  const inMergedRow = (row: number): boolean =>
    merges.some((merge) => row >= merge.startRow && row <= merge.endRow)
  for (const row of qualifyingWithoutMerges) {
    if (!tracked.delete(row)) continue
    if (!stillQualified.has(row)) reset.push(row)
    else if (inMergedRow(row)) remeasure.push(row)
  }
  return { reset, remeasure }
}

export function resetStaleWrapAutoHeights(
  runtime: UniverRuntime,
  unitId: string,
  worksheet: UniverWorksheet,
  candidates: readonly number[],
  rows: WorkbookRangeResult['rows'],
  defaultRowHeight: number | null | undefined,
): void {
  if (candidates.length === 0) return

  const defaultPt = defaultRowHeight ?? 15
  const locked = new Set<number>()
  for (const row of rows) {
    if (row.customHeight || (row.height !== undefined && row.height < defaultPt)) {
      locked.add(row.row)
    }
  }
  const resetRows = candidates.filter((row) => !locked.has(row))
  if (resetRows.length === 0) return

  const sheetId = worksheet.getSheetId()
  const resetSet = new Set(resetRows)
  for (const [index, item] of wrapMeasureGate.pending.entries()) {
    if (item.worksheet.getSheetId() !== sheetId) continue
    wrapMeasureGate.pending[index] = {
      ...item,
      rows: item.rows.filter((row) => !resetSet.has(row)),
    }
  }
  const snapshot = worksheet.getSheet().getSnapshot()
  const rowData = snapshot.rowData as
    Record<number, { ah?: number; h?: number } | undefined> | undefined
  if (!rowData) return
  const stale: Array<{ row: number; autoHeight: undefined }> = []
  for (const row of resetRows) {
    if (rowData[row]?.ah === undefined) continue
    stale.push({ row, autoHeight: undefined })
  }
  if (stale.length === 0) return
  journalSuppression.active = true
  try {
    runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-worksheet-row-auto-height', {
      unitId,
      subUnitId: worksheet.getSheetId(),
      rowsAutoHeightInfo: stale,
    })
  } finally {
    journalSuppression.active = false
  }
}

export function measureWrapAutoFitRows(
  worksheet: UniverWorksheet,
  rowsToMeasure: readonly number[],
  keepTaller = true,
): void {
  if (rowsToMeasure.length === 0) return
  if (!wrapMeasureGate.ready) {
    wrapMeasureGate.pending.push({ worksheet, rows: rowsToMeasure, keepTaller })
    return
  }
  const before = keepTaller ? readAutoHeights(worksheet, rowsToMeasure) : new Map<number, number>()
  journalSuppression.active = true
  try {
    let start = rowsToMeasure[0] as number
    let previous = start
    for (const row of rowsToMeasure.slice(1)) {
      if (row === previous + 1) {
        previous = row
        continue
      }
      worksheet.setRowAutoHeight(start, previous - start + 1)
      start = row
      previous = row
    }
    worksheet.setRowAutoHeight(start, previous - start + 1)
  } finally {
    journalSuppression.active = false
  }
  if (before.size > 0) restoreTallerAutoHeights(worksheet, before)
}

export function measureWrapRowsFromCells(
  worksheet: UniverWorksheet,
  rows: readonly number[],
  fromCells: WrapMeasureFromCells,
  keepTaller = true,
): void {
  if (rows.length === 0) return
  const runtime = wrapMeasureGate.runtime
  if (!wrapMeasureGate.ready || !runtime) {

    wrapMeasureGate.pending.push({ worksheet, rows, keepTaller, fromCells })
    return
  }
  const sheet = worksheet.getSheet()
  const current = readAutoHeights(worksheet, rows)
  const { heights, fallbackRows } = batchWrapRowHeights(
    {
      ...fromCells,
      rows,
      columnWidthPx: (column) => sheet.getColumnWidth(column),
      currentAutoHeight: (row) => current.get(row),
      keepTaller,
    },
    createUniverWrapMeasurer(toUniverStyle),
  )
  if (heights.length > 0) {
    journalSuppression.active = true
    try {
      runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-worksheet-row-auto-height', {
        unitId: sheet.getUnitId(),
        subUnitId: worksheet.getSheetId(),
        rowsAutoHeightInfo: heights,
      })
    } finally {
      journalSuppression.active = false
    }
  }
  measureWrapAutoFitRows(worksheet, fallbackRows, keepTaller)
}

function readAutoHeights(worksheet: UniverWorksheet, rows: readonly number[]): Map<number, number> {
  const heights = new Map<number, number>()

  const rowData = (
    worksheet as {
      getSheet?: () => { getSnapshot?: () => { rowData?: Record<number, { ah?: number }> } }
    }
  )
    .getSheet?.()
    ?.getSnapshot?.()?.rowData
  if (!rowData) return heights
  for (const row of rows) {
    const ah = rowData[row]?.ah
    if (ah !== undefined) heights.set(row, ah)
  }
  return heights
}

function restoreTallerAutoHeights(worksheet: UniverWorksheet, before: Map<number, number>): void {
  const runtime = wrapMeasureGate.runtime
  if (!runtime) return
  const after = readAutoHeights(worksheet, [...before.keys()])
  const taller: Array<{ row: number; autoHeight: number }> = []
  for (const [row, autoHeight] of before) {
    if ((after.get(row) ?? 0) < autoHeight) taller.push({ row, autoHeight })
  }
  if (taller.length === 0) return
  journalSuppression.active = true
  try {
    runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-worksheet-row-auto-height', {
      unitId: worksheet.getSheet().getUnitId(),
      subUnitId: worksheet.getSheetId(),
      rowsAutoHeightInfo: taller,
    })
  } finally {
    journalSuppression.active = false
  }
}

export function patchWorksheetRangeInner(
  worksheet: UniverWorksheet,
  previousRange: IRange | undefined,
  range: IRange,
  cells: WorkbookRangeResult['cells'],
  styles: readonly WorkbookCellStyle[],
  tables: WorkbookFile['sheets'][number]['tables'],
  pivotTables: WorkbookFile['sheets'][number]['pivotTables'],
  freeze: WorkbookFile['sheets'][number]['freeze'],
  useFormulas: boolean,
  arrayFollowers?: ReadonlySet<string>,
  rowColStyleKeys?: ReadonlySet<string>,
  inheritedWrap?: (row: number, column: number) => boolean,
  pinnedKeys?: ReadonlySet<string>,
  hiddenRows?: HiddenRowsInfo,
): void {
  if (previousRange) {

    const clearStartRow = Math.max(previousRange.startRow, freeze?.frozenRows ?? 0)
    const clearStartColumn = Math.max(previousRange.startColumn, freeze?.frozenColumns ?? 0)
    if (clearStartRow <= previousRange.endRow && clearStartColumn <= previousRange.endColumn) {

      const clearRows = previousRange.endRow - clearStartRow + 1
      const clearColumns = previousRange.endColumn - clearStartColumn + 1
      const wipe: ICellData[][] = Array.from({ length: clearRows }, (_unused, rowOffset) =>
        Array.from({ length: clearColumns }, (_unusedColumn, columnOffset) =>
          pinnedKeys?.has(`${clearStartRow + rowOffset}:${clearStartColumn + columnOffset}`)
            ? {}
            : { v: null, f: null, si: null, p: null, s: null, t: null, custom: null },
        ),
      )
      worksheet.getRange(clearStartRow, clearStartColumn, clearRows, clearColumns).setValues(wipe)
    }
  }
  const rows = range.endRow - range.startRow + 1
  const columns = range.endColumn - range.startColumn + 1
  const matrix: ICellData[][] = Array.from({ length: rows }, () =>
    Array.from({ length: columns }, () => ({})),
  )
  const overrideCells: Array<[number, number]> = []
  const centerAcrossEnds = centerContinuousRunEnds(cells, range, styles)
  for (const cell of cells) {
    if (
      cell.row < range.startRow ||
      cell.row > range.endRow ||
      cell.column < range.startColumn ||
      cell.column > range.endColumn
    ) {
      continue
    }

    if (pinnedKeys?.has(`${cell.row}:${cell.column}`)) continue
    const keepsCache = useFormulas && formulaCellKeepsCache(cell)

    const displayValue =
      cell.value ?? (cell.formula ? (useFormulas && !keepsCache ? cell.formula : '') : '') ?? ''
    const row = matrix[cell.row - range.startRow]
    const style = cell.styleIndex === undefined ? undefined : styles[cell.styleIndex]

    if (useFormulas && arrayFollowers?.has(`${cell.row}:${cell.column}`)) {
      if (row) {
        row[cell.column - range.startColumn] = {
          v: null,
          f: null,
          si: null,
          p: null,
          t: null,
          s: style ? toUniverStyle(style) : null,
          ...(style ? protectionCustom(style) : {}),
        }
        if (style && rowColStyleKeys?.size) {
          overrideCells.push([cell.row - range.startRow, cell.column - range.startColumn])
        }
      }
      continue
    }
    const multiline = typeof displayValue === 'string' && displayValue.includes('\n')

    const wrapsEffective = style
      ? style.wrapText === true
      : (inheritedWrap?.(cell.row, cell.column) ?? false)
    const joinLines = multiline && !wrapsEffective

    const numericNoWrap = numericWrapOverride(displayValue, wrapsEffective)

    const shrinkText =
      typeof displayValue === 'string'
        ? displayValue
        : typeof displayValue === 'number'
          ? formatForMeasure(style?.numberFormat, displayValue)
          : ''
    const shrinks = shrinkToFitApplies(style, shrinkText, Boolean(useFormulas && cell.formula))
    const shrinkScale = shrinks
      ? shrinkScaleFor(
          worksheet,
          cell.row,
          cell.column,

          joinLines ? joinManualBreaks(shrinkText) : shrinkText,
          style,
          cell.rich,
          centerAcrossEnds.get(cell.row)?.get(cell.column),
        )
      : 1
    const effectiveStyle =
      shrinkScale >= 1 || !style
        ? style
        : { ...style, fontSize: scaledFontSize(style.fontSize ?? 11, shrinkScale) }
    if (row) {
      row[cell.column - range.startColumn] = {

        ...(cell.rich && typeof displayValue === 'string'
          ? {
              p: toRichTextDocument(
                joinLines ? joinManualBreaks(displayValue) : displayValue,
                joinLines
                  ? cell.rich.map((run) => ({ ...run, text: joinManualBreaks(run.text) }))
                  : cell.rich,
                cellFontTextStyle(effectiveStyle),
                shrinkScale,
              ),

              ...(joinLines ? { v: displayValue, t: CellValueType.STRING } : {}),
            }
          : useFormulas && cell.formula && !keepsCache
            ?

              cell.value === null ||
              cell.value === undefined ||
              (typeof cell.value === 'string' && EXCEL_ERROR_LITERALS.has(cell.value)) ||
              isPlainArithmeticFormula(cell.formula)
              ? { f: cell.formula }
              : cachedFormulaCellData(cell.formula, cell.value)
            : typeof displayValue === 'string' && joinLines
              ?

                {
                  v: displayValue,
                  t: CellValueType.STRING,
                  p: toRichTextDocument(
                    joinManualBreaks(displayValue),
                    [],
                    cellFontTextStyle(effectiveStyle),
                  ),
                }
              : typeof displayValue === 'string' && multiline
                ?
                  { p: toRichTextDocument(displayValue, [], cellFontTextStyle(effectiveStyle)) }
                : typeof displayValue === 'string' && displayValue !== ''
                  ? { v: displayValue, t: CellValueType.STRING }
                  : displayValue === ''
                    ? cell.value === ''
                      ?

                        { v: '', t: CellValueType.STRING }
                      :

                        { v: null }
                    : { v: displayValue }),
        ...(effectiveStyle || numericNoWrap
          ? {
              s: {

                ...(effectiveStyle ? toUniverStyle(effectiveStyle) : {}),
                ...(numericNoWrap ? { tb: WrapStrategy.CLIP } : {}),
              },
            }
          : {}),
        ...installCustom(shrinks && typeof displayValue === 'number', effectiveStyle),
      }

      if (effectiveStyle && rowColStyleKeys?.size) {
        overrideCells.push([cell.row - range.startRow, cell.column - range.startColumn])
      }
    }
  }

  for (const [rowIndex, rowEnds] of centerAcrossEnds) {
    for (const [columnIndex, end] of rowEnds) {
      const anchor = matrix[rowIndex - range.startRow]?.[columnIndex - range.startColumn]
      if (anchor) anchor.custom = { ...anchor.custom, [CENTER_ACROSS_END_KEY]: end }
    }
  }
  applyTableBanding(matrix, range, tables, hiddenRows)
  applyPivotStyling(matrix, range, pivotTables)

  for (const [rowIndex, columnIndex] of overrideCells) {
    const s = matrix[rowIndex]?.[columnIndex]?.s
    if (s && typeof s === 'object') {
      withRowColOverrides(s as IStyleData, rowColStyleKeys, styles[0])
    }
  }

  worksheet.getRange(range.startRow, range.startColumn, rows, columns).setValues(matrix)
}

function styleHasFill(style: IStyleData): boolean {
  return Boolean((style.bg as { rgb?: string } | null | undefined)?.rgb)
}

export function applyTableBanding(
  matrix: ICellData[][],
  range: IRange,
  tables: WorkbookFile['sheets'][number]['tables'],
  hiddenRows?: HiddenRowsInfo,
): void {
  for (const table of tables) {
    const rowStart = Math.max(range.startRow, table.range.startRow)
    const rowEnd = Math.min(range.endRow, table.range.endRow)
    const columnStart = Math.max(range.startColumn, table.range.startColumn)
    const columnEnd = Math.min(range.endColumn, table.range.endColumn)
    if (rowStart > rowEnd || columnStart > columnEnd) continue

    if (!table.styleName && !table.headerFill && !table.headerFontColor && !table.stripeFill) {
      continue
    }

    const headerFill = table.headerFill
    const headerFont = table.headerFontColor ?? '#FFFFFF'

    const stripeFill = table.stripeFill
    const dataStartRow = table.range.startRow + table.headerRowCount
    const totalsStartRow = table.range.endRow - (table.totalsRowCount ?? 0) + 1

    let visibleParity: Map<number, number> | undefined
    const scanEnd = Math.min(rowEnd, totalsStartRow - 1)
    if (
      table.filterActive &&
      table.showRowStripes &&
      hiddenRows &&
      hiddenRows.rows.size > 0 &&
      scanEnd <= hiddenRows.coveredThrough
    ) {
      visibleParity = new Map()
      let ordinal = 0
      for (let row = dataStartRow; row <= scanEnd; row += 1) {
        if (hiddenRows.rows.has(row)) continue
        if (row >= rowStart) visibleParity.set(row, ordinal % 2)
        ordinal += 1
      }
    }
    for (let row = rowStart; row <= rowEnd; row += 1) {
      const isHeader = row < dataStartRow
      const isTotals = !isHeader && row >= totalsStartRow

      const rowParity = visibleParity?.get(row) ?? (row - dataStartRow) % 2
      const isStripe = !isHeader && !isTotals && table.showRowStripes && rowParity === 0
      const secondStripeFill =
        !isHeader && !isTotals && table.showRowStripes && rowParity === 1
          ? table.secondRowStripeFill
          : undefined
      for (let column = columnStart; column <= columnEnd; column += 1) {
        const cell = matrix[row - range.startRow]?.[column - range.startColumn]
        if (!cell) continue
        let style = (cell.s ?? {}) as IStyleData
        const hasCustomBorders =
          table.wholeTableBorderColor !== undefined ||
          table.innerHorizontalBorderColor !== undefined ||
          table.innerVerticalBorderColor !== undefined ||
          table.headerBottomBorderColor !== undefined
        if (table.borderColor || hasCustomBorders || (isTotals && table.totalRowBorderColor)) {
          const edges: IStyleData['bd'] = {}
          if (table.borderColor) {
            if (row === table.range.startRow) {
              edges.t = { s: BorderStyleTypes.MEDIUM, cl: { rgb: table.borderColor } }
            }
            if (isHeader && row === dataStartRow - 1) {
              edges.b = { s: BorderStyleTypes.THIN, cl: { rgb: table.borderColor } }
            }
            if (row === table.range.endRow) {
              edges.b = { s: BorderStyleTypes.MEDIUM, cl: { rgb: table.borderColor } }
            }
          }

          if (table.innerHorizontalBorderColor && row < table.range.endRow) {
            edges.b = {
              s: mapBorderStyle(table.innerHorizontalBorderStyle ?? 'thin'),
              cl: { rgb: table.innerHorizontalBorderColor },
            }
          }
          if (table.innerVerticalBorderColor && column < table.range.endColumn) {
            edges.r = {
              s: mapBorderStyle(table.innerVerticalBorderStyle ?? 'thin'),
              cl: { rgb: table.innerVerticalBorderColor },
            }
          }
          if (table.headerBottomBorderColor && isHeader && row === dataStartRow - 1) {
            edges.b = {
              s: mapBorderStyle(table.headerBottomBorderStyle ?? 'thin'),
              cl: { rgb: table.headerBottomBorderColor },
            }
          }
          if (table.wholeTableBorderColor) {
            const outline = {
              s: mapBorderStyle(table.wholeTableBorderStyle ?? 'thin'),
              cl: { rgb: table.wholeTableBorderColor },
            }
            if (row === table.range.startRow) edges.t = outline
            if (row === table.range.endRow) edges.b = outline
            if (column === table.range.startColumn) edges.l = outline
            if (column === table.range.endColumn) edges.r = outline
          }
          if (isTotals && row === totalsStartRow && table.totalRowBorderColor) {
            edges.t = {
              s: mapBorderStyle(table.totalRowBorderStyle ?? 'thin'),
              cl: { rgb: table.totalRowBorderColor },
            }
          }
          if (edges.t || edges.b || edges.l || edges.r) {
            cell.s = { ...style, bd: { ...(style.bd ?? {}), ...edges } }
            style = cell.s as IStyleData
          }
        }
        if (isHeader) {
          const fontColor =
            column === table.range.startColumn && table.firstHeaderCellFontColor
              ? table.firstHeaderCellFontColor
              : headerFill
                ? headerFont
                : (table.headerFontColor ?? '#333333')
          if (styleHasFill(style)) {

            const cellFont = (style.cl as { rgb?: string } | undefined)?.rgb
            if (headerFill && (!cellFont || cellFont === '#000000')) {
              cell.s = { ...style, cl: { rgb: fontColor }, bl: BooleanNumber.TRUE }
            }
            continue
          }

          const explicitFont = (style.cl as { rgb?: string } | undefined)?.rgb
          cell.s = {
            ...style,
            ...(headerFill ? { bg: { rgb: headerFill } } : {}),
            ...(explicitFont && explicitFont !== '#000000' ? {} : { cl: { rgb: fontColor } }),
            bl: BooleanNumber.TRUE,
          }
          continue
        }
        if (styleHasFill(style)) continue
        if (isTotals) {
          cell.s = {
            ...style,
            ...(table.totalRowFill ? { bg: { rgb: table.totalRowFill } } : {}),
            ...(table.totalRowFontColor ? { cl: { rgb: table.totalRowFontColor } } : {}),
            bl: BooleanNumber.TRUE,
          }
          continue
        }

        const isFirstColumn = column === table.range.startColumn && table.firstColumnFill
        const isLastColumn = column === table.range.endColumn && table.lastColumnFill
        const columnStripeFill = table.showColumnStripes
          ? (column - table.range.startColumn) % 2 === 0
            ? table.columnStripeFill
            : table.secondColumnStripeFill
          : undefined
        const fill = isFirstColumn
          ? table.firstColumnFill
          : isLastColumn
            ? table.lastColumnFill
            : ((isStripe ? stripeFill : undefined) ??
              secondStripeFill ??
              columnStripeFill ??
              table.wholeTableFill)
        if (fill) {

          const cellFont = (style.cl as { rgb?: string } | undefined)?.rgb
          const fontPatch =
            table.bodyFontColor && (!cellFont || cellFont === '#000000')
              ? { cl: { rgb: table.bodyFontColor } }
              : {}
          cell.s = { ...style, bg: { rgb: fill }, ...fontPatch }
        }
      }
    }
  }
}

interface PivotBand {
  fill?: string | undefined
  fontColor?: string | undefined
  bold?: boolean | undefined
}

export function preloadInstallRange(
  block: IRange,
  cells: ReadonlyArray<{ readonly row: number; readonly column: number }>,
  hyperlinks: ReadonlyArray<{ readonly row: number; readonly column: number }>,
  merges: readonly IRange[],
  tables: WorkbookFile['sheets'][number]['tables'],
  pivotTables: WorkbookFile['sheets'][number]['pivotTables'],
): IRange | null {
  let box: IRange | null = null
  const extend = (startRow: number, endRow: number, startColumn: number, endColumn: number) => {
    const sr = Math.max(startRow, block.startRow)
    const er = Math.min(endRow, block.endRow)
    const sc = Math.max(startColumn, block.startColumn)
    const ec = Math.min(endColumn, block.endColumn)
    if (sr > er || sc > ec) return
    box = box
      ? {
          startRow: Math.min(box.startRow, sr),
          endRow: Math.max(box.endRow, er),
          startColumn: Math.min(box.startColumn, sc),
          endColumn: Math.max(box.endColumn, ec),
        }
      : { startRow: sr, endRow: er, startColumn: sc, endColumn: ec }
  }
  for (const cell of cells) extend(cell.row, cell.row, cell.column, cell.column)
  for (const link of hyperlinks) extend(link.row, link.row, link.column, link.column)
  for (const merge of merges) {
    extend(merge.startRow, merge.endRow, merge.startColumn, merge.endColumn)
  }
  for (const table of tables) {
    extend(table.range.startRow, table.range.endRow, table.range.startColumn, table.range.endColumn)
  }
  for (const pivot of pivotTables) {
    try {
      const area = parseRange(pivot.outputRef)
      extend(area.startRow, area.endRow, area.startColumn, area.endColumn)
    } catch {

    }
  }
  return box
}

export function applyPivotStyling(
  matrix: ICellData[][],
  range: IRange,
  pivotTables: WorkbookFile['sheets'][number]['pivotTables'],
): void {
  for (const pivot of pivotTables) {

    if (!pivot.styled && !pivot.headerFill && !pivot.wholeTableFill && !pivot.stripeFill) continue
    let bounds: ReturnType<typeof parseRange>
    try {
      bounds = parseRange(pivot.outputRef)
    } catch {
      continue
    }
    const headerEndRow = bounds.startRow + (pivot.firstDataRow ?? 1) - 1
    const firstDataColumn = bounds.startColumn + (pivot.firstDataCol ?? 1)
    const rowGrandTotals = pivot.rowGrandTotals ?? true
    const rowKinds = pivot.rowKinds ?? ''
    const rowStart = Math.max(range.startRow, bounds.startRow)
    const rowEnd = Math.min(range.endRow, bounds.endRow)
    const columnStart = Math.max(range.startColumn, bounds.startColumn)
    const columnEnd = Math.min(range.endColumn, bounds.endColumn)

    const resolved =
      pivot.headerBold !== undefined ||
      pivot.totalRowBold !== undefined ||
      pivot.headerFill !== undefined ||
      pivot.wholeTableFill !== undefined
    const fallbackBold = resolved ? undefined : true
    const wholeTable: PivotBand = {
      fill: pivot.wholeTableFill,
      fontColor: pivot.wholeTableFontColor,
    }
    const firstColumn: PivotBand = { fill: pivot.firstColumnFill, bold: pivot.firstColumnBold }
    const header: PivotBand = {
      fill: pivot.headerFill,
      fontColor: pivot.headerFontColor,
      bold: pivot.headerBold ?? fallbackBold,
    }
    const firstHeaderCell: PivotBand = {
      fontColor: pivot.firstHeaderCellFontColor,
      bold: pivot.firstHeaderCellBold,
    }
    const rowBands: Record<string, PivotBand | undefined> = {
      s: {
        fill: pivot.subheadingFill,
        fontColor: pivot.subheadingFontColor,
        bold: pivot.subheadingBold,
      },
      S: {
        fill: pivot.subheading2Fill,
        fontColor: pivot.subheading2FontColor,
        bold: pivot.subheading2Bold,
      },
      t: {
        fill: pivot.subtotalFill,
        fontColor: pivot.subtotalFontColor,
        bold: pivot.subtotalBold,
      },
      g: {
        fill: pivot.totalRowFill,
        fontColor: pivot.totalRowFontColor,
        bold: pivot.totalRowBold ?? fallbackBold,
      },
    }
    for (let row = rowStart; row <= rowEnd; row += 1) {
      const isHeader = row <= headerEndRow
      const rowOffset = row - headerEndRow - 1
      const kind = isHeader
        ? 'h'
        : (rowKinds[rowOffset] ?? (rowGrandTotals && row === bounds.endRow ? 'g' : 'd'))
      const rowStripe = isHeader
        ? undefined
        : rowOffset % 2 === 0
          ? pivot.stripeFill
          : pivot.secondRowStripeFill
      const rowBand = rowBands[kind]
      for (let column = columnStart; column <= columnEnd; column += 1) {
        const cell = matrix[row - range.startRow]?.[column - range.startColumn]
        if (!cell) continue
        const isFirstColumn = column < firstDataColumn
        const columnStripe =
          isHeader || isFirstColumn
            ? undefined
            : (column - firstDataColumn) % 2 === 0
              ? pivot.columnStripeFill
              : pivot.secondColumnStripeFill
        const layers: (PivotBand | undefined)[] = [
          wholeTable,
          { fill: rowStripe },
          { fill: columnStripe },
          isFirstColumn ? firstColumn : undefined,
          rowBand,
          isHeader ? header : undefined,
          isHeader && row === bounds.startRow && column === bounds.startColumn
            ? firstHeaderCell
            : undefined,
        ]
        let fill: string | undefined
        let fontColor: string | undefined
        let bold = false
        for (const layer of layers) {
          if (!layer) continue
          if (layer.fill !== undefined) fill = layer.fill
          if (layer.fontColor !== undefined) fontColor = layer.fontColor
          if (layer.bold !== undefined) bold = layer.bold
        }
        if (!fill && !fontColor && !bold) continue
        const style = (cell.s ?? {}) as IStyleData

        const cellFont = (style.cl as { rgb?: string } | undefined)?.rgb
        const paintFill = fill && !styleHasFill(style)
        const paintFont = fontColor && (!cellFont || cellFont === '#000000')
        if (!paintFill && !paintFont && !bold) continue
        cell.s = {
          ...style,
          ...(paintFill ? { bg: { rgb: fill } } : {}),
          ...(paintFont ? { cl: { rgb: fontColor } } : {}),
          ...(bold ? { bl: BooleanNumber.TRUE } : {}),
        }
      }
    }
  }
}

export function cellFontTextStyle(style: WorkbookCellStyle | undefined): IStyleData {
  if (!style) return {}
  return {
    ...(style.fontFamily ? { ff: escapeCssLeadingDigit(style.fontFamily) } : {}),
    ...(style.fontSize ? { fs: style.fontSize } : {}),
    ...(style.bold ? { bl: BooleanNumber.TRUE } : {}),
    ...(style.italic ? { it: BooleanNumber.TRUE } : {}),
    ...(style.underline ? { ul: { s: BooleanNumber.TRUE } } : {}),
    ...(style.strikethrough ? { st: { s: BooleanNumber.TRUE } } : {}),
    ...(style.vertAlign ? { va: baselineOffsetOf(style.vertAlign) } : {}),
    ...(style.fontColor ? { cl: { rgb: style.fontColor } } : {}),
  }
}

export function baselineOffsetOf(vertAlign: 'superscript' | 'subscript'): BaselineOffset {
  return vertAlign === 'subscript' ? BaselineOffset.SUBSCRIPT : BaselineOffset.SUPERSCRIPT
}

export function fontTextStyleOf(s: IStyleData | null | undefined): IStyleData {
  if (!s) return {}
  return {
    ...(s.ff ? { ff: s.ff } : {}),
    ...(s.fs ? { fs: s.fs } : {}),
    ...(s.bl ? { bl: s.bl } : {}),
    ...(s.it ? { it: s.it } : {}),
    ...(s.ul?.s ? { ul: { s: BooleanNumber.TRUE } } : {}),
    ...(s.st?.s ? { st: { s: BooleanNumber.TRUE } } : {}),
    ...(s.va ? { va: s.va } : {}),
    ...(s.cl?.rgb ? { cl: { rgb: s.cl.rgb } } : {}),
  }
}

function scaledFontSize(size: number, scale: number): number {
  return Math.max(1, Math.floor(size * scale + 1e-6))
}

export function shrinkToFitFontSize(
  text: string,
  fontSize: number,
  availablePx: number,
  measure: (line: string) => number,
): number | null {
  if (!(availablePx > 0)) return null
  let widest = 0
  for (const line of text.split(/\r\n|[\r\n]/)) widest = Math.max(widest, measure(line))
  if (!(widest > availablePx)) return null
  return Math.max(1, Math.floor((fontSize * availablePx) / widest))
}

export function centerContinuousRunEnds(
  cells: WorkbookRangeResult['cells'],
  range: IRange,
  styles: readonly WorkbookCellStyle[],
): Map<number, Map<number, number>> {
  const content = new Map<number, Map<number, boolean>>()
  for (const cell of cells) {
    if (
      cell.row < range.startRow ||
      cell.row > range.endRow ||
      cell.column < range.startColumn ||
      cell.column > range.endColumn
    ) {
      continue
    }
    const style = cell.styleIndex === undefined ? undefined : styles[cell.styleIndex]
    if (style?.horizontalAlignment !== 'centerContinuous') continue
    let rowRuns = content.get(cell.row)
    if (!rowRuns) content.set(cell.row, (rowRuns = new Map()))
    rowRuns.set(cell.column, (cell.value != null && cell.value !== '') || Boolean(cell.formula))
  }
  const ends = new Map<number, Map<number, number>>()
  for (const [row, rowRuns] of content) {
    for (const [column, hasContent] of rowRuns) {
      if (!hasContent) continue
      let end = column
      while (rowRuns.get(end + 1) === false) end += 1
      if (end === column) continue
      let rowEnds = ends.get(row)
      if (!rowEnds) ends.set(row, (rowEnds = new Map()))
      rowEnds.set(column, end)
    }
  }
  return ends
}

function shrinkScaleFor(
  worksheet: UniverWorksheet,
  row: number,
  column: number,
  text: string,
  style: WorkbookCellStyle,
  runs?: readonly WorkbookRichRun[],
  centerAcrossEnd?: number,
): number {
  const sheet = worksheet.getSheet()

  const merge = sheet.getMergedCell(row, column)
  if (merge && (row !== merge.startRow || column !== merge.startColumn)) return 1
  let cellWidth = 0
  const endColumn = merge?.endColumn ?? centerAcrossEnd ?? column
  for (let c = merge?.startColumn ?? column; c <= endColumn; c += 1) {
    cellWidth += sheet.getColumnWidth(c)
  }
  const measureSize = Math.max(style.fontSize ?? 11, ...(runs ?? []).map((run) => run.size ?? 0))
  const { fontString } = getFontStyleString({ ...cellFontTextStyle(style), fs: measureSize })

  const available = cellWidth - 5 - (style.indent ? style.indent * INDENT_STEP_PX : 0)
  const shrunk = shrinkToFitFontSize(text, measureSize, available, (line) =>
    line === '' ? 0 : FontCache.getMeasureText(line, fontString).width,
  )
  return shrunk === null ? 1 : shrunk / measureSize
}

function runHasFormatting(run: WorkbookRichRun): boolean {
  return (
    run.bold ||
    run.italic ||
    run.underline ||
    run.strikethrough ||
    run.color !== undefined ||
    run.size !== undefined ||
    run.family !== undefined ||
    run.vertAlign !== undefined
  )
}

export function toRichTextDocument(
  text: string,
  runs: readonly WorkbookRichRun[] = [],

  base: IStyleData = {},

  fontScale = 1,
): ICellData['p'] {

  const normalize = (value: string): string => value.replace(/\r\n?/g, '\n')
  const normalized = normalize(text)
  const hasBase = Object.keys(base).length > 0
  const textRuns = []
  let cursor = 0
  for (const run of runs) {
    const end = cursor + normalize(run.text).length
    textRuns.push({
      st: cursor,
      ed: end,
      ts: runHasFormatting(run)
        ? {
            ...base,
            ...(run.family ? { ff: escapeCssLeadingDigit(run.family) } : {}),
            ...(run.size ? { fs: scaledFontSize(run.size, fontScale) } : {}),
            bl: run.bold ? BooleanNumber.TRUE : BooleanNumber.FALSE,
            it: run.italic ? BooleanNumber.TRUE : BooleanNumber.FALSE,
            ul: { s: run.underline ? BooleanNumber.TRUE : BooleanNumber.FALSE },
            st: { s: run.strikethrough ? BooleanNumber.TRUE : BooleanNumber.FALSE },
            ...(run.color ? { cl: { rgb: run.color } } : {}),
            ...(run.vertAlign
              ? {
                  va:
                    run.vertAlign === 'subscript'
                      ? BaselineOffset.SUBSCRIPT
                      : BaselineOffset.SUPERSCRIPT,
                }
              : {}),
          }
        : base,
    })
    cursor = end
  }
  if (hasBase && cursor < normalized.length) {
    textRuns.push({ st: cursor, ed: normalized.length, ts: base })
  }

  const dataStream = `${normalized.replace(/\n/g, '\r')}\r\n`
  const paragraphs: Array<{ startIndex: number }> = []
  for (let i = 0; i < dataStream.length; i += 1) {
    if (dataStream[i] === '\r') paragraphs.push({ startIndex: i })
  }
  return {
    id: 'rich-cell',
    body: {
      dataStream,
      textRuns,
      paragraphs,
      sectionBreaks: [{ startIndex: dataStream.length - 1 }],
    },
    documentStyle: {},
  }
}

export function collectArrayFollowers(
  followers: Set<string>,
  cells: WorkbookRangeResult['cells'],
  ops: Parameters<typeof fileRangeToScreenRange>[0],
): void {
  for (const cell of cells) {
    if (!cell.arrayRef || !cell.formula) continue

    if (formulaCellKeepsCache(cell)) continue
    let bounds: IRange
    try {
      bounds = parseRange(cell.arrayRef)
    } catch {
      continue
    }
    if (rangeCellCount(bounds) > 100_000) continue

    const rects = ops.length > 0 ? fileRangeToScreenRanges(ops, bounds) : [bounds]
    for (const rect of rects) {
      for (let row = rect.startRow; row <= rect.endRow; row += 1) {
        for (let column = rect.startColumn; column <= rect.endColumn; column += 1) {
          if (row === cell.row && column === cell.column) continue
          followers.add(`${row}:${column}`)
        }
      }
    }
  }
}

export async function preloadEntireWorkbook(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  setMessage: (message: string) => void,
): Promise<void> {
  const state = lazyWorkbookRef.current
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!state || !workbook) return
  state.flags.preloadRunning = true
  try {
    await preloadEntireWorkbookInner(runtime, state, workbook, lazyWorkbookRef, setMessage)
  } finally {
    state.flags.preloadRunning = false
  }
}

async function preloadEntireWorkbookInner(
  runtime: UniverRuntime,
  state: LazyWorkbookState,
  workbook: NonNullable<ReturnType<UniverRuntime['univerAPI']['getActiveWorkbook']>>,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  setMessage: (message: string) => void,
): Promise<void> {
  for (const sheet of state.file.sheets) {
    const worksheet = workbook.getSheetBySheetId(sheet.id)
    if (!worksheet) continue
    const sheetId = sheet.id
    const rowsPerBlock = Math.max(1, Math.floor(SIDECAR_RANGE_CELL_LIMIT / sheet.columnCount))
    const arrayFollowers = new Set<string>()
    for (let startRow = 0; startRow < sheet.rowCount; startRow += rowsPerBlock) {
      if (lazyWorkbookRef.current !== state) return
      const range: IRange = {
        startRow,
        endRow: Math.min(sheet.rowCount - 1, startRow + rowsPerBlock - 1),
        startColumn: 0,
        endColumn: sheet.columnCount - 1,
      }
      let result
      try {
        result = await window.desktopApi.readWorkbookRange({
          sessionId: state.file.sessionId,
          sheetId,
          range,
        })
        let guard = 0
        while (
          !result.indexingComplete &&
          (result.indexedThroughRow === null || result.indexedThroughRow < range.endRow) &&
          guard < 400
        ) {
          await new Promise((resolve) => setTimeout(resolve, 150))
          guard += 1
          result = await window.desktopApi.readWorkbookRange({
            sessionId: state.file.sessionId,
            sheetId,
            range,
          })
        }
      } catch {
        return
      }
      if (lazyWorkbookRef.current !== state) return

      const ops = state.editJournal.structuralOps.get(sheetId) ?? []
      const screenRange = ops.length === 0 ? range : fileRangeToScreenRange(ops, range)
      if (screenRange === null) continue
      const screen = ops.length === 0 ? result : mapRangeResultToScreen(ops, result)
      if (state.formulaMode) recordCachedFormulaValues(state, sheetId, screen.cells)

      const installable = state.formulaMode
        ? degradeCostlyFormulas(state, sheet.name, screen.cells)
        : screen.cells
      if (state.formulaMode) collectArrayFollowers(arrayFollowers, installable, ops)
      recordRowStyleKeys(state, sheetId, screen.rows)
      recordHiddenFileRows(state, sheetId, screen.rows, screenRange)
      const installRange = preloadInstallRange(
        screenRange,
        installable,
        screen.hyperlinks,
        screen.merges,
        sheet.tables,
        sheet.pivotTables,
      )

      keepActiveSheet(worksheet, () => applyMerges(worksheet, state, sheetId, screen.merges))
      if (installRange) {
        patchWorksheetRange(
          worksheet,
          undefined,
          installRange,
          installable,
          state.file.styles,
          screen.hyperlinks,
          sheet.tables,
          sheet.pivotTables,
          sheet.freeze,
          state.formulaMode,
          state.editJournal,
          state.closure.pinned.get(sheetId),
          state.recalc.overlay.get(sheetId),
          state.formulaMode ? arrayFollowers : undefined,
          sheetRowColStyleKeys(state, sheetId),
          inheritedWrapLookup(state.file.styles, screen.rows, sheet.columnWidths),
          hiddenRowsInfo(state, sheetId),
        )
      }

      storeFormulaText(state, sheetId, result.cells)
      recordHyperlinks(state, sheetId, screen.hyperlinks)
      keepActiveSheet(worksheet, () =>
        applyRowProperties(runtime, worksheet, state, sheetId, screen.rows),
      )
      const qualifying = wrapAutoFitRows(
        screen.cells,
        state.file.styles,
        screen.rows,
        sheet.columnWidths,
        sheet.defaultRowHeightFixed,
        resolveDefaultRowHeightPt(state.file, sheet),
        screenRange,
        screen.merges,
      )
      const inheritedWrap = inheritedWrapLookup(state.file.styles, screen.rows, sheet.columnWidths)
      measureWrapRowsFromCells(worksheet, qualifying, {
        cells: screen.cells,
        styles: state.file.styles,
        merges: screen.merges,
        inheritedWrap: inheritedWrap,
        defaultRowHeightPx: defaultRowHeightPx(state, sheetId),
      })
      const sheetKey = `file-${state.file.sha256}:${sheetId}`
      if (result.indexingComplete) {
        const qualifyingWithoutMerges = wrapAutoFitRows(
          screen.cells,
          state.file.styles,
          screen.rows,
          sheet.columnWidths,
          sheet.defaultRowHeightFixed,
          resolveDefaultRowHeightPt(state.file, sheet),
          screenRange,
        )
        const stale = takeContaminatedRows(
          sheetKey,
          qualifyingWithoutMerges,
          qualifying,
          screen.merges,
        )
        resetStaleWrapAutoHeights(
          runtime,
          `file-${state.file.sha256}`,
          worksheet,
          stale.reset,
          screen.rows,
          resolveDefaultRowHeightPt(state.file, sheet),
        )
        measureWrapRowsFromCells(
          worksheet,
          stale.remeasure,
          {
            cells: screen.cells,
            styles: state.file.styles,
            merges: screen.merges,
            inheritedWrap: inheritedWrap,
            defaultRowHeightPx: defaultRowHeightPx(state, sheetId),
          },
          false,
        )
      } else {
        trackPreIndexMeasuredRows(sheetKey, qualifying)
      }
      if (ops.length === 0) {
        if (result.indexingComplete) {
          await applyConditionalRules(worksheet, state, sheetId, result.conditionalRules)
          applySheetFilter(
            runtime,
            worksheet,
            state,
            sheetId,
            result.autoFilter,
            result.autoFilterColumns,
          )
          applyDataValidations(runtime, state, sheetId, result.dataValidations)
          state.decorationsPendingSheets.delete(sheetId)
        } else {
          state.decorationsPendingSheets.add(sheetId)
        }
      } else {
        state.decorationsPendingSheets.delete(sheetId)
      }
      if (result.indexingComplete) captureSheetFileState(state, sheetId, result)
    }
    const finalOps = state.editJournal.structuralOps.get(sheet.id) ?? []
    state.loadedRanges.set(sheetId, {
      startRow: 0,
      endRow: sheet.rowCount - 1 + netAxisDelta(finalOps, 'row'),
      startColumn: 0,
      endColumn: sheet.columnCount - 1 + netAxisDelta(finalOps, 'column'),
    })
  }
  if (lazyWorkbookRef.current === state) {
    state.flags.preloadComplete = true
    if (state.formulaMode && !isManualCalculation(runtime)) requestFullRecalcAfterStream()
    setMessage(t('appFullyLoaded'))
  }
}

function recordHyperlinks(
  state: LazyWorkbookState,
  sheetId: string,
  hyperlinks: WorkbookRangeResult['hyperlinks'],
): void {
  if (hyperlinks.length === 0) return
  let targets = state.hyperlinkTargets.get(sheetId)
  if (!targets) {
    targets = new Map()
    state.hyperlinkTargets.set(sheetId, targets)
  }
  for (const link of hyperlinks) {
    targets.set(`${link.row}:${link.column}`, link.target)
  }
}

export async function ensureSheetFileState(
  state: LazyWorkbookState,
  sheetId: string,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
): Promise<boolean> {
  if (state.sheetProtections.has(sheetId) || state.editJournal.sheets.added.has(sheetId)) {
    return true
  }
  if (!lazySheetMeta(state, sheetId)) return true
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }
  for (let attempt = 0; attempt < 100; attempt += 1) {
    if (lazyWorkbookRef.current !== state) return false
    let result: WorkbookRangeResult
    try {
      result = await window.desktopApi.readWorkbookRange({
        sessionId: state.file.sessionId,
        sheetId,
        range,
      })
    } catch {
      return false
    }
    if (result.indexingComplete) {
      captureSheetFileState(state, sheetId, result)
      return true
    }
    await new Promise((resolve) => setTimeout(resolve, 100))
  }
  return false
}

function captureSheetFileState(
  state: LazyWorkbookState,
  sheetId: string,
  result: WorkbookRangeResult,
): void {
  if (!state.sheetProtections.has(sheetId)) {
    state.sheetProtections.set(sheetId, fileSheetProtection(result.sheetProtection))
  }
  if (!state.sheetPageBreaks.has(sheetId)) {
    state.sheetPageBreaks.set(sheetId, {
      rowBreaks: [...result.rowBreaks],
      colBreaks: [...result.colBreaks],
    })
  }
  if (!state.sheetFilePageSetups.has(sheetId) && result.pageSetup != null) {
    state.sheetFilePageSetups.set(sheetId, result.pageSetup)
  }
  if (!state.sheetProtectedRanges.has(sheetId)) {

    state.sheetProtectedRanges.set(
      sheetId,
      mapProtectedRanges(
        result.protectedRanges,
        state.editJournal.structuralOps.get(sheetId) ?? [],
      ),
    )
  }
}

function applySheetFilter(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheetId: string,
  autoFilter: WorkbookRangeResult['autoFilter'],
  autoFilterColumns: WorkbookRangeResult['autoFilterColumns'],
): void {
  if (state.appliedFilterSheets.has(sheetId)) return
  const sheet = state.file.sheets.find((candidate) => candidate.id === sheetId)

  const area = autoFilter ?? sheet?.tables[0]?.range
  if (!area) return
  state.appliedFilterSheets.add(sheetId)
  const range: IRange = {
    startRow: area.startRow,
    startColumn: area.startColumn,
    endRow: area.endRow,
    endColumn: area.endColumn,
  }
  state.filterOrigins.set(sheetId, {
    origin: autoFilter ? 'worksheet' : 'table',
    range,
  })

  journalSuppression.active = true
  try {
    worksheet
      .getRange(
        area.startRow,
        area.startColumn,
        area.endRow - area.startRow + 1,
        area.endColumn - area.startColumn + 1,
      )
      .createFilter()
    if (autoFilter && autoFilterColumns.length > 0) {
      restoreFilterCriteria(runtime, worksheet, state, sheetId, range, autoFilterColumns)
    }
  } catch {

  } finally {
    journalSuppression.active = false
  }
}

function restoreFilterCriteria(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheetId: string,
  range: IRange,
  autoFilterColumns: WorkbookRangeResult['autoFilterColumns'],
): void {
  const unitId = worksheet.getSheet().getUnitId()
  const subUnitId = worksheet.getSheetId()
  const filterModel = runtime.univer
    .__getInjector()
    .get(SheetsFilterService)
    .getFilterModel(unitId, subUnitId)
  if (!filterModel) return
  for (const column of autoFilterColumns) {

    const col = range.startColumn + column.colId
    if (col > range.endColumn) continue
    const filters: IFilterColumn['filters'] =
      column.values !== undefined || column.blank
        ? {
            ...(column.blank ? { blank: true as const } : {}),
            ...(column.values === undefined ? {} : { filters: [...column.values] }),
          }
        : undefined
    const toCustom = (custom: { val: string | number; operator?: string | undefined }) => ({
      val: custom.val,
      ...(custom.operator === undefined || custom.operator === 'equal'
        ? {}
        : { operator: custom.operator as CustomFilterOperator }),
    })
    let customFilters: IFilterColumn['customFilters']
    if (column.customs) {
      const [first, second] = column.customs.filters
      if (first !== undefined) {
        customFilters = {
          ...(column.customs.and && second !== undefined ? { and: BooleanNumber.TRUE } : {}),
          customFilters:
            second === undefined ? [toCustom(first)] : [toCustom(first), toCustom(second)],
        }
      }
    }
    if (!filters && !customFilters) continue
    const criteria: IFilterColumn = {
      colId: col,
      ...(filters === undefined ? {} : { filters }),
      ...(customFilters === undefined ? {} : { customFilters }),
    }
    filterModel.setCriteria(col, criteria, false)
  }
  const claimed = new Set<number>()
  const hidden = state.hiddenFileRows.get(sheetId)
  if (hidden) {
    for (const row of hidden) {
      if (row > range.startRow && row <= range.endRow) claimed.add(row)
    }
  }

  filterModel.filteredOutRows = claimed
  ;(filterModel as unknown as { _emitHasCriteria?: () => void })._emitHasCriteria?.()
  state.restoredFilterSpans.set(sheetId, { startRow: range.startRow + 1, endRow: range.endRow })
  if (claimed.size > 0) {
    runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-row-visible', {
      unitId,
      subUnitId,
      ranges: rowIndexRanges(worksheet, [...claimed]),
    })
  }
}

function rowIndexRanges(worksheet: UniverWorksheet, rows: number[]): IRange[] {
  const ranges: IRange[] = []
  forEachRowRun(rows, (start, count) => {
    ranges.push({
      startRow: start,
      endRow: start + count - 1,
      startColumn: 0,
      endColumn: worksheet.getSheet().getColumnCount() - 1,
      rangeType: RANGE_TYPE.ROW,
    })
  })
  return ranges
}

export function collectCfStates(
  runtime: UniverRuntime | null,
  state: LazyWorkbookState,
): WorkbookCfState[] {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return []
  const states: WorkbookCfState[] = []
  for (const sheetId of state.editJournal.cfDirty) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    const worksheet = workbook.getSheetBySheetId(sheetId)
    if (!worksheet) continue
    const rules = (
      worksheet as unknown as {
        getConditionalFormattingRules(): {
          ranges: IRange[]
          stopIfTrue?: boolean
          rule: Record<string, unknown>
        }[]
      }
    ).getConditionalFormattingRules()
    states.push({
      sheetId,
      rules: rules.map((rule) => ({
        ranges: rule.ranges.map((range) => ({
          startRow: range.startRow,
          endRow: range.endRow,
          startColumn: range.startColumn,
          endColumn: range.endColumn,
        })),
        stopIfTrue: rule.stopIfTrue === true,
        rule: rule.rule,
      })),
    })
  }
  return states
}

export function collectDvStates(
  runtime: UniverRuntime | null,
  state: LazyWorkbookState,
): WorkbookDvState[] {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return []
  const states: WorkbookDvState[] = []
  for (const sheetId of state.editJournal.dvDirty) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    const worksheet = workbook.getSheetBySheetId(sheetId)
    if (!worksheet) continue
    const rules = (
      worksheet as unknown as {
        getDataValidations(): { rule: Record<string, unknown> & { ranges?: IRange[] } }[]
      }
    ).getDataValidations()
    states.push({
      sheetId,
      rules: rules.map(({ rule }) => {
        const { ranges, ...rest } = rule
        return {
          ranges: (ranges ?? []).map((range) => ({
            startRow: range.startRow,
            endRow: range.endRow,
            startColumn: range.startColumn,
            endColumn: range.endColumn,
          })),
          rule: rest,
        }
      }),
    })
  }
  return states
}

interface UniverDefinedName {
  getName(): string
  getFormulaOrRefString(): string
  getLocalSheetId(): string | undefined
  setName(name: string): void
  setRef(ref: string): void
  setScopeToWorkbook(): void
  delete(): void
}

export function univerDefinedNames(runtime: UniverRuntime | null): UniverDefinedName[] {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return []
  return (
    workbook as unknown as {
      getDefinedNames(): UniverDefinedName[]
    }
  ).getDefinedNames()
}

export function collectDefinedNamesState(
  runtime: UniverRuntime | null,
  state: LazyWorkbookState,
): {
  names: { name: string; formula: string; sheetIndex?: number }[]
  preserveNames: string[]
} | null {
  if (!state.editJournal.definedNames.dirty) return null
  const names: { name: string; formula: string; sheetIndex?: number }[] = []
  for (const defined of univerDefinedNames(runtime)) {
    const localSheetId = defined.getLocalSheetId()

    const scoped = localSheetId !== undefined && localSheetId !== 'AllDefaultWorkbook'
    const sheetIndex = scoped
      ? state.file.sheets.findIndex((sheet) => sheet.id === localSheetId)
      : -1
    if (scoped && sheetIndex === -1) {
      throw new Error(
        `The defined name "${defined.getName()}" is scoped to a sheet the file does ` +
          'not contain — it cannot be saved.',
      )
    }
    names.push({
      name: defined.getName(),
      formula: defined.getFormulaOrRefString().replace(/^=/, ''),
      ...(scoped ? { sheetIndex } : {}),
    })
  }
  return { names, preserveNames: [...state.uninstalledDefinedNames] }
}

export function collectNoteStates(
  runtime: UniverRuntime | null,
  state: LazyWorkbookState,
): WorkbookNoteState[] {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return []
  const noteStates: WorkbookNoteState[] = []
  for (const sheetId of state.editJournal.noteDirty) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    const worksheet = workbook.getSheetBySheetId(sheetId)
    if (!worksheet) continue

    const fileSheet = state.file.sheets.find((sheet) => sheet.id === sheetId)
    const fromFile = new Map(
      (fileSheet?.comments ?? []).map((comment) => [`${comment.row}:${comment.column}`, comment]),
    )

    const pictures = notePicturesFor(state.editJournal, sheetId)
    const threads = threadStore.sheetThreads(sheetId)
    const threaded = new Set(threads.map((thread) => `${thread.row}:${thread.column}`))
    const notes: WorkbookNoteState['notes'] = worksheet
      .getNotes()
      .filter((note) => !threaded.has(`${note.row}:${note.col}`))
      .map((note) => {
        const cell = { row: note.row, column: note.col }
        const comment = fromFile.get(`${note.row}:${note.col}`)

        const convertedAuthor = threadStore.convertedAuthor(sheetId, note.row, note.col)
        const converted = comment?.thread || convertedAuthor !== null ? { thread: null } : {}
        if (convertedAuthor && note.note.startsWith(`${convertedAuthor}:\n`)) {
          return {
            ...cell,
            author: convertedAuthor,
            text: note.note.slice(convertedAuthor.length + 2),
            ...converted,
          }
        }
        if (comment && encodeNoteText(comment.author, comment.text) === note.note) {
          return { ...cell, author: comment.author, text: comment.text, ...converted }
        }

        if (comment && comment.author && note.note.startsWith(`${comment.author}:\n`)) {
          return {
            ...cell,
            author: comment.author,
            text: note.note.slice(comment.author.length + 2),
            ...converted,
          }
        }
        return { ...cell, author: '', text: note.note, ...converted }
      })

      .map((entry) => {
        const picture = pictures.get(`${entry.row}:${entry.column}`)
        if (picture === undefined) return entry
        if (picture === null) return { ...entry, picture: null }
        const base64 = picture.dataUrl.split(',')[1]

        if (!base64) return entry
        return {
          ...entry,
          picture: {
            mediaType: picture.mediaType,
            base64,
            widthPx: picture.widthPx,
            heightPx: picture.heightPx,
            name: picture.name,
          },
        }
      })
    for (const thread of threads) {
      const { row, column, text, ...rest } = thread
      notes.push({
        row,
        column,
        author: thread.author,
        text,
        thread: { ...rest, replies: [...rest.replies] },
      })
    }
    noteStates.push({ sheetId, notes })
  }
  return noteStates
}

export function applyFilterCriteria(
  worksheet: UniverWorksheet,
  column: string,
  criteria:
    | { readonly values: readonly string[] }
    | {
        readonly customs: {
          readonly and: boolean
          readonly filters: readonly AdvancedFilterCondition[]
        }
      }
    | null,
): void {
  const filter = worksheet.getFilter()
  if (!filter) throw new Error('This sheet has no auto-filter — set_filter first.')
  const filterColumn = columnIndex(column)
  const filterBounds = filter.getRange().getRange()
  if (filterColumn < filterBounds.startColumn || filterColumn > filterBounds.endColumn) {
    throw new Error(`Column ${column} is outside the auto-filter range.`)
  }
  if (criteria === null) {
    filter.removeColumnFilterCriteria(filterColumn)
    return
  }
  const colId = filterColumn - filterBounds.startColumn
  if ('values' in criteria) {
    filter.setColumnFilterCriteria(filterColumn, {
      colId,
      filters: { filters: [...criteria.values] },
    })
    return
  }
  filter.setColumnFilterCriteria(filterColumn, {
    colId,
    customFilters: buildCustomFilters(criteria.customs.and, criteria.customs.filters),
  })
}

export function advancedFilterColumnOptions(
  worksheet: UniverWorksheet,
  filter: NonNullable<ReturnType<UniverWorksheet['getFilter']>>,
): AdvancedFilterColumn[] {
  const bounds = filter.getRange().getRange()
  const width = Math.min(bounds.endColumn - bounds.startColumn + 1, 26)
  const headerRow =
    worksheet.getRange(bounds.startRow, bounds.startColumn, 1, width).getValues()[0] ?? []
  return Array.from({ length: width }, (unused, offset) => {
    const header = headerRow[offset]
    return {
      colId: offset,
      label:
        header === null || header === undefined || header === ''
          ? t('appColumnLabel', { col: columnLabel(bounds.startColumn + offset) })
          : String(header),
    }
  })
}

export function collectFilterStates(
  runtime: UniverRuntime | null,
  state: LazyWorkbookState,
): WorkbookFilterState[] {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return []
  const filterStates: WorkbookFilterState[] = []
  for (const sheetId of state.editJournal.filterDirty) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    const worksheet = workbook.getSheetBySheetId(sheetId)
    if (!worksheet) continue
    const origin = state.filterOrigins.get(sheetId)
    const filter = worksheet.getFilter()
    if (!filter) {

      if (!origin) continue
      filterStates.push({
        sheetId,
        filter: null,
        hiddenRows: [],
        visibilityRange: toCellArea(origin.range),
      })
      continue
    }
    const filterRange = filter.getRange()
    const range: IRange = {
      startRow: filterRange.getRow(),
      startColumn: filterRange.getColumn(),
      endRow: filterRange.getRow() + filterRange.getHeight() - 1,
      endColumn: filterRange.getColumn() + filterRange.getWidth() - 1,
    }
    const columns: NonNullable<WorkbookFilterState['filter']>['columns'] = []
    for (let column = range.startColumn; column <= range.endColumn; column += 1) {
      const criteria = filter.getColumnFilterCriteria(column)
      if (!criteria) continue
      if (criteria.colorFilters) {
        throw new Error(t('appColorFiltersUnsaveable'))
      }
      if (!criteria.filters && !criteria.customFilters) continue
      columns.push({
        colId: column - range.startColumn,
        ...(criteria.filters?.filters ? { values: [...criteria.filters.filters] } : {}),
        ...(criteria.filters?.blank ? { blank: true } : {}),
        ...(criteria.customFilters
          ? {
              customs: {
                ...(criteria.customFilters.and ? { and: true } : {}),
                filters: criteria.customFilters.customFilters.map((custom) => ({
                  val: custom.val,
                  ...(custom.operator ? { operator: custom.operator } : {}),
                })),
              },
            }
          : {}),
      })
    }
    const visibilityRange = origin
      ? {
          startRow: Math.min(range.startRow, origin.range.startRow),
          startColumn: Math.min(range.startColumn, origin.range.startColumn),
          endRow: Math.max(range.endRow, origin.range.endRow),
          endColumn: Math.max(range.endColumn, origin.range.endColumn),
        }
      : range
    filterStates.push({
      sheetId,
      filter: { range: toCellArea(range), columns },
      hiddenRows: filter.getFilteredOutRows(),
      visibilityRange: toCellArea(visibilityRange),
    })
  }
  return filterStates
}

function toCellArea(range: IRange): WorkbookFilterState['visibilityRange'] {
  return {
    startRow: range.startRow,
    startColumn: range.startColumn,
    endRow: range.endRow,
    endColumn: range.endColumn,
  }
}

export function matrixBounds(value: unknown): IRange | null {
  if (typeof value !== 'object' || value === null) return null
  let startRow = Number.POSITIVE_INFINITY
  let endRow = -1
  let startColumn = Number.POSITIVE_INFINITY
  let endColumn = -1
  for (const [rowKey, rowValue] of Object.entries(value)) {
    const row = Number(rowKey)
    if (!Number.isInteger(row) || typeof rowValue !== 'object' || rowValue === null) continue
    for (const columnKey of Object.keys(rowValue)) {
      const column = Number(columnKey)
      if (!Number.isInteger(column)) continue
      startRow = Math.min(startRow, row)
      endRow = Math.max(endRow, row)
      startColumn = Math.min(startColumn, column)
      endColumn = Math.max(endColumn, column)
    }
  }
  if (endRow < 0 || endColumn < 0) return null
  return { startRow, endRow, startColumn, endColumn }
}

export function journalRangeSnapshot(
  runtime: UniverRuntime,
  state: LazyWorkbookState,
  sheetId: string,
  range: IRange,
  order?: Readonly<Record<number, number>>,
): void {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getSheetBySheetId(sheetId)
  if (!workbook || !worksheet) return
  const rows = range.endRow - range.startRow + 1
  const columns = range.endColumn - range.startColumn + 1
  if (rows <= 0 || columns <= 0 || rows * columns > REORDER_JOURNAL_MAX_CELLS) return
  const cellDatas = worksheet
    .getRange(range.startRow, range.startColumn, rows, columns)
    .getCellDatas()
  const styles = workbook.getWorkbook().getStyles()

  const priorRowOf = new Map<number, number>()
  for (const [target, source] of Object.entries(order ?? {})) {
    priorRowOf.set(Number(source), Number(target))
  }
  const resets: Record<number, Record<number, { s: null }>> = {}
  const cellValue: Record<number, Record<number, unknown>> = {}
  for (let rowOffset = 0; rowOffset < rows; rowOffset += 1) {
    const row = range.startRow + rowOffset
    const rowValues: Record<number, unknown> = {}
    for (let columnOffset = 0; columnOffset < columns; columnOffset += 1) {
      const column = range.startColumn + columnOffset
      const cell = cellDatas[rowOffset]?.[columnOffset]

      const style = cell?.s ? (styles.getStyleByCell(cell) ?? undefined) : undefined
      const priorRow = order ? (priorRowOf.get(row) ?? row) : row
      const priorCell = cellDatas[priorRow - range.startRow]?.[columnOffset]

      const styleMoved = order === undefined || !sameStyleRef(cell?.s, priorCell?.s)
      const hasContent =
        cell !== null &&
        cell !== undefined &&
        ('v' in cell ||
          (typeof cell.f === 'string' && cell.f.length > 0) ||
          (typeof cell.si === 'string' && cell.si.length > 0) ||
          cell.p !== undefined ||
          style !== undefined)
      if (!hasContent) {
        rowValues[column] = null
        continue
      }

      if (styleMoved) (resets[row] ??= {})[column] = { s: null }
      const styleOut = styleMoved
        ? style
        : typeof cell.s === 'object' && cell.s !== null
          ? cell.s
          : undefined
      rowValues[column] = {
        ...('v' in cell ? { v: cell.v } : {}),
        ...(cell.t != null ? { t: cell.t } : {}),
        ...(typeof cell.f === 'string' && cell.f.length > 0 ? { f: cell.f } : {}),

        ...(typeof cell.si === 'string' && cell.si.length > 0 ? { si: cell.si } : {}),
        ...(cell.p !== undefined ? { p: cell.p } : {}),
        ...(styleOut !== undefined ? { s: styleOut } : {}),
      }
    }
    cellValue[row] = rowValues
  }
  recordSetRangeValues(state.editJournal, sheetId, resets)
  recordSetRangeValues(
    state.editJournal,
    sheetId,
    cellValue,
    sharedFormulaResolverFor(runtime, sheetId),
  )
}

function sameStyleRef(left: unknown, right: unknown): boolean {
  if (left === right) return true
  if (typeof left === 'object' && left !== null && typeof right === 'object' && right !== null) {
    return JSON.stringify(left) === JSON.stringify(right)
  }
  return !left && !right
}

const DV_ERROR_STYLES: Record<string, number> = { stop: 1, warning: 2, information: 0 }

function applyDataValidations(
  runtime: UniverRuntime,
  state: LazyWorkbookState,
  sheetId: string,
  rules: WorkbookRangeResult['dataValidations'],
): void {
  if (state.appliedDvSheets.has(sheetId)) return
  state.appliedDvSheets.add(sheetId)
  const unitId = `file-${state.file.sha256}`
  journalSuppression.active = true
  try {
    for (const [index, rule] of rules.entries()) {
      const mapped = toUniverDvRule(rule, `file-dv-${sheetId}-${index}`, state.file)
      if (!mapped) continue
      try {
        runtime.univerAPI.syncExecuteCommand('data-validation.mutation.addRule', {
          unitId,
          subUnitId: sheetId,
          rule: mapped,
        })
      } catch {

      }
    }
  } finally {
    journalSuppression.active = false
  }
}

export function toUniverDvRule(
  rule: WorkbookRangeResult['dataValidations'][number],
  uid: string,
  file?: DvListSourceContext,
): Record<string, unknown> | null {
  const type = rule.ruleType === 'none' ? 'any' : rule.ruleType
  if (!['any', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'].includes(type)) {
    return null
  }
  let formula1 = rule.formulas[0]
  const formula2 = rule.formulas[1]
  if (type === 'list' && formula1 !== undefined) {
    const literal = formula1.trim()

    if (literal === '"1,0"') {
      return {
        uid,
        type: 'checkbox',
        ranges: rule.ranges.map((area) => ({
          startRow: area.startRow,
          startColumn: area.startColumn,
          endRow: area.endRow,
          endColumn: area.endColumn,
        })),
        allowBlank: rule.allowBlank,
      }
    }
    formula1 =
      literal.startsWith('"') && literal.endsWith('"')
        ? trimListItems(literal.slice(1, -1))
        : `=${resolveDvListSource(literal.replace(/^=/, ''), file)}`
  } else if (type === 'custom' && formula1 !== undefined) {
    formula1 = `=${formula1.replace(/^=/, '')}`
  }
  const errorStyle = rule.errorStyle === undefined ? undefined : DV_ERROR_STYLES[rule.errorStyle]
  return {
    uid,
    type,
    ranges: rule.ranges.map((area) => ({
      startRow: area.startRow,
      startColumn: area.startColumn,
      endRow: area.endRow,
      endColumn: area.endColumn,
    })),
    allowBlank: rule.allowBlank,
    ...(rule.operator === undefined ? {} : { operator: rule.operator }),
    ...(formula1 === undefined ? {} : { formula1 }),

    ...(formula2 === undefined || type === 'list' ? {} : { formula2 }),
    ...(type === 'list'
      ? {
          showDropDown: !rule.suppressDropdown,

          renderMode: DataValidationRenderMode.TEXT,
        }
      : {}),
    ...(rule.showInputMessage ? { showInputMessage: true } : {}),
    ...(rule.showErrorMessage ? { showErrorMessage: true } : {}),
    ...(errorStyle === undefined ? {} : { errorStyle }),
    ...(rule.errorTitle === undefined ? {} : { errorTitle: rule.errorTitle }),
    ...(rule.error === undefined ? {} : { error: rule.error }),
    ...(rule.promptTitle === undefined ? {} : { promptTitle: rule.promptTitle }),
    ...(rule.prompt === undefined ? {} : { prompt: rule.prompt }),
  }
}

function trimListItems(items: string): string {
  return items
    .split(',')
    .map((item) => item.trim().replaceAll('""', '"'))
    .join(',')
}

type DvListSourceContext = Pick<WorkbookFile, 'definedNames' | 'sheets'>

export function resolveDvListSource(source: string, file?: DvListSourceContext): string {
  if (!file) return source
  let target = source.trim()
  if (/^[A-Za-z_\\][\w.\\]*$/.test(target)) {
    const defined = file.definedNames.find(
      (candidate) => candidate.name.toLowerCase() === target.toLowerCase(),
    )
    if (!defined) return source
    target = defined.formula.trim()
  }
  const match = /^([A-Za-z_][\w.]*)\[\[?([^\]]+?)\]?\]$/.exec(target)
  if (!match) return source
  const tableName = match[1] ?? ''
  const columnName = match[2] ?? ''
  for (const sheet of file.sheets) {
    for (const table of sheet.tables) {
      if (table.name?.toLowerCase() !== tableName.toLowerCase()) continue
      const column =
        table.columns?.findIndex((name) => name.toLowerCase() === columnName.toLowerCase()) ?? -1
      const firstRow = table.range.startRow + table.headerRowCount
      const lastRow = table.range.endRow - (table.totalsRowCount ?? 0)
      if (column < 0 || firstRow > lastRow) return source
      const letter = columnLetter(table.range.startColumn + column)
      const sheetName = sheet.name.replaceAll("'", "''")
      return `'${sheetName}'!$${letter}$${firstRow + 1}:$${letter}$${lastRow + 1}`
    }
  }
  return source
}

const PAINT_ONCE_TYPES = new Set(['colorScale', 'dataBar', 'iconSet'])

export function dropShadowedPaintOnceRules(
  rules: WorkbookRangeResult['conditionalRules'],
): WorkbookRangeResult['conditionalRules'] {
  const covers = (
    outer: (typeof rules)[number]['ranges'][number],
    inner: (typeof rules)[number]['ranges'][number],
  ): boolean =>
    outer.startRow <= inner.startRow &&
    outer.endRow >= inner.endRow &&
    outer.startColumn <= inner.startColumn &&
    outer.endColumn >= inner.endColumn
  return rules.filter(
    (rule) =>
      !PAINT_ONCE_TYPES.has(rule.ruleType) ||
      !rules.some(
        (other) =>
          other !== rule &&
          other.ruleType === rule.ruleType &&
          other.priority < rule.priority &&
          rule.ranges.every((range) => other.ranges.some((cover) => covers(cover, range))),
      ),
  )
}

async function applyConditionalRules(
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheetId: string,
  rules: WorkbookRangeResult['conditionalRules'],
): Promise<void> {
  if (rules.length === 0 || state.appliedCfSheets.has(sheetId)) return
  state.appliedCfSheets.add(sheetId)

  const ordered = [...dropShadowedPaintOnceRules(rules)].sort((a, b) => b.priority - a.priority)

  const prepared = []
  for (const rule of ordered) {
    try {
      prepared.push(
        await resolveDataBarLayout(state, sheetId, await resolveRuleCfvos(state, sheetId, rule)),
      )
    } catch {

      prepared.push(rule)
    }
  }
  journalSuppression.active = true
  try {
    for (const rule of prepared) {
      try {
        const built = buildConditionalRule(worksheet, state.file.dxfStyles, rule)
        if (built) worksheet.addConditionalFormattingRule(built)
      } catch {

      }
    }
  } finally {
    journalSuppression.active = false
  }
}

async function resolveDataBarLayout(
  state: LazyWorkbookState,
  sheetId: string,
  rule: WorkbookRangeResult['conditionalRules'][number],
): Promise<WorkbookRangeResult['conditionalRules'][number]> {
  if (rule.ruleType !== 'dataBar' || !dataBarNeedsLayout(rule)) return rule
  const values = dataBarNeedsValues(rule)
    ? await readCachedValues(state, sheetId, rule.ranges, CF_AUTO_BOUNDS_CELL_CAP)
    : null
  const cfvos = layoutDataBar(rule, values)
  return cfvos === null ? rule : { ...rule, cfvos }
}

async function resolveRuleCfvos(
  state: LazyWorkbookState,
  sheetId: string,
  rule: WorkbookRangeResult['conditionalRules'][number],
): Promise<WorkbookRangeResult['conditionalRules'][number]> {
  if (!['dataBar', 'colorScale', 'iconSet'].includes(rule.ruleType) || rule.cfvos.length === 0) {
    return rule
  }
  const needsWork = rule.cfvos.some(
    (cfvo) =>
      cfvo.kind === 'formula' ||
      (cfvo.value !== undefined &&
        !Number.isFinite(Number(cfvo.value)) &&
        ['num', 'percent', 'percentile'].includes(cfvo.kind)),
  )
  let cfvos = rule.cfvos
  if (needsWork) {
    const reader = thresholdReader(state, sheetId)
    const resolvedCfvos: typeof cfvos = []
    for (const [index, cfvo] of rule.cfvos.entries()) {
      if (cfvo.kind === 'formula') {
        const resolved =
          cfvo.value === undefined ? null : await evaluateThresholdFormula(cfvo.value, reader)
        if (resolved !== null) {
          resolvedCfvos.push({ ...cfvo, kind: 'num', value: String(resolved) })
        } else if (cfvo.value !== undefined && isSelfContainedFormula(cfvo.value)) {

          resolvedCfvos.push(cfvo)
        } else {
          resolvedCfvos.push({
            ...defaultThreshold(rule.ruleType, index, rule.cfvos.length),
            gte: cfvo.gte,
          })
        }
        continue
      }
      if (
        cfvo.value === undefined ||
        Number.isFinite(Number(cfvo.value)) ||
        !['num', 'percent', 'percentile'].includes(cfvo.kind)
      ) {
        resolvedCfvos.push(cfvo)
        continue
      }

      const resolved = await evaluateThresholdFormula(cfvo.value, reader)
      resolvedCfvos.push(
        resolved === null
          ? { ...defaultThreshold(rule.ruleType, index, rule.cfvos.length), gte: cfvo.gte }
          : { ...cfvo, value: String(resolved) },
      )
    }
    cfvos = resolvedCfvos
  }
  if (rule.ruleType === 'colorScale') cfvos = clampColorScaleStops(cfvos)
  return cfvos === rule.cfvos ? rule : { ...rule, cfvos }
}

function thresholdReader(state: LazyWorkbookState, sheetId: string): ThresholdReader {
  const sheetByName = (name: string | null) =>
    name === null
      ? state.file.sheets.find((entry) => entry.id === sheetId)
      : state.file.sheets.find((entry) => entry.name.toLowerCase() === name.toLowerCase())
  return {
    async readValues(sheetName, range) {
      const sheet = sheetByName(sheetName)
      if (!sheet) return null

      const clipped = {
        startRow: range.startRow,
        startColumn: range.startColumn,
        endRow: Math.min(range.endRow, sheet.rowCount - 1),
        endColumn: Math.min(range.endColumn, sheet.columnCount - 1),
      }
      if (clipped.endRow < clipped.startRow || clipped.endColumn < clipped.startColumn) return []
      return readCachedValues(state, sheet.id, [clipped], THRESHOLD_RANGE_CELL_CAP)
    },
    definedName(name) {
      const lower = name.toLowerCase()
      return (
        state.file.definedNames.find((entry) => entry.name.toLowerCase() === lower)?.formula ?? null
      )
    },
    tableColumn(tableName, columnName) {
      for (const sheet of state.file.sheets) {
        const table = sheet.tables.find((entry) => entry.name === tableName)
        if (!table) continue
        const columnIndex = table.columns?.indexOf(columnName) ?? -1
        if (columnIndex < 0) return null
        const column = table.range.startColumn + columnIndex
        const startRow = table.range.startRow + table.headerRowCount
        const endRow = table.range.endRow - (table.totalsRowCount ?? 0)
        if (endRow < startRow) return null
        return {
          sheetName: sheet.name,
          range: { startRow, endRow, startColumn: column, endColumn: column },
        }
      }
      return null
    },
  }
}

async function readCachedValues(
  state: LazyWorkbookState,
  sheetId: string,
  ranges: readonly { startRow: number; endRow: number; startColumn: number; endColumn: number }[],
  cap: number,
): Promise<number[] | null> {
  const totalCells = ranges.reduce(
    (sum, area) =>
      sum + (area.endRow - area.startRow + 1) * (area.endColumn - area.startColumn + 1),
    0,
  )
  if (totalCells > cap) return null
  const values: number[] = []
  for (const area of ranges) {

    const columns = area.endColumn - area.startColumn + 1
    const rowsPerChunk = Math.max(1, Math.floor(SIDECAR_RANGE_CELL_LIMIT / columns))
    for (let startRow = area.startRow; startRow <= area.endRow; startRow += rowsPerChunk) {
      const cells = await readCachedRange(state, sheetId, {
        startRow,
        endRow: Math.min(area.endRow, startRow + rowsPerChunk - 1),
        startColumn: area.startColumn,
        endColumn: area.endColumn,
      })
      if (cells === null) return null
      for (const value of cells) values.push(value)
    }
  }
  return values
}

async function readCachedRange(
  state: LazyWorkbookState,
  sheetId: string,
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number },
): Promise<number[] | null> {

  const deadline = Date.now() + 15_000
  try {
    for (;;) {
      const result = await window.desktopApi.readWorkbookRange({
        sessionId: state.file.sessionId,
        sheetId,
        range,
      })

      if (
        result.indexingComplete ||
        (result.indexedThroughRow !== null && result.indexedThroughRow >= range.endRow)
      ) {
        return result.cells.map((cell) => {
          const value = typeof cell.value === 'number' ? cell.value : Number(cell.value)
          return Number.isFinite(value) ? value : Number.NaN
        })
      }
      if (Date.now() > deadline) return null
      await new Promise((resolve) => setTimeout(resolve, 400))
    }
  } catch {
    return null
  }
}

type CfHighlightBuilder = ReturnType<
  ReturnType<UniverWorksheet['newConditionalFormattingRule']>['whenCellNotEmpty']
>

export function buildConditionalRule(
  worksheet: UniverWorksheet,
  dxfStyles: readonly WorkbookCellStyle[],
  rule: WorkbookRangeResult['conditionalRules'][number],
) {
  const ranges: IRange[] = rule.ranges.map((area) => ({
    startRow: area.startRow,
    startColumn: area.startColumn,
    endRow: area.endRow,
    endColumn: area.endColumn,
  }))
  const builder = worksheet.newConditionalFormattingRule()
  if (rule.ruleType === 'colorScale') {
    if (rule.colors.length < 2 || rule.cfvos.length !== rule.colors.length) return null
    return builder
      .setColorScale(
        rule.cfvos.map((cfvo, index) => ({
          index,
          color: rule.colors[index] ?? '#FFFFFF',
          value: toCfValue(cfvo),
        })),
      )
      .setRanges(ranges)
      .build()
  }
  if (rule.ruleType === 'dataBar') {
    const [min, max] = rule.cfvos
    if (!min || !max) return null
    const positive = rule.colors[0] ?? '#638EC6'
    return builder
      .setDataBar({
        min: toCfValue(min),
        max: toCfValue(max),
        positiveColor: positive,

        nativeColor: rule.negativeColor ?? (rule.negativeSameAsPositive ? positive : '#FF0000'),
        isShowValue: rule.showValue,
        isGradient: rule.gradient ?? true,
      })
      .setRanges(ranges)
      .build()
  }
  if (rule.ruleType === 'iconSet') {
    if (rule.cfvos.length < 3) return null
    const iconType = rule.iconSetName ?? '3TrafficLights1'
    const count = rule.cfvos.length

    const worstFirst = WORST_FIRST_ICON_SETS.has(iconType)
    const configs = []
    for (let index = count - 1; index >= 0; index -= 1) {
      const cfvo = rule.cfvos[index]
      if (!cfvo) return null

      const fileIcon = rule.iconReverse ? count - 1 - index : index
      const iconIndex = worstFirst ? fileIcon : count - 1 - fileIcon
      configs.push({
        iconType,
        iconId: String(iconIndex),
        operator: index > 0 && cfvo.gte === false ? 'greaterThan' : 'greaterThanOrEqual',
        value: index === 0 ? { type: CFValueType.min } : toCfValue(cfvo),
      })
    }
    return builder
      .setIconSet({
        iconConfigs: configs as Parameters<typeof builder.setIconSet>[0]['iconConfigs'],
        isShowValue: rule.showValue,
      })
      .setRanges(ranges)
      .build()
  }

  const first = [...ranges].sort(
    (a, b) => a.startRow - b.startRow || a.startColumn - b.startColumn,
  )[0]
  const anchor = first ? `${columnLetter(first.startColumn)}${first.startRow + 1}` : 'A1'
  const coveredCells = ranges.reduce(
    (sum, r) => sum + (r.endRow - r.startRow + 1) * (r.endColumn - r.startColumn + 1),
    0,
  )
  const highlight = buildHighlightCondition(builder, rule, anchor, coveredCells)
  if (!highlight) return null
  const built = applyDxfFormat(highlight, dxfStyles, rule.dxfIndex).setRanges(ranges).build()
  patchBuiltHighlightRule(
    built.rule as BuiltHighlightRule,
    rule.ruleType,
    rule.dxfIndex === undefined ? undefined : dxfStyles[rule.dxfIndex],
  )

  if (rule.stopIfTrue === true) {
    ;(built as { stopIfTrue?: boolean }).stopIfTrue = true
  }
  return built
}

export type BuiltHighlightRule = {
  operator?: string
  value?: string

  style?: {
    n?: { pattern: string }
    bd?: Partial<Record<'t' | 'b' | 'l' | 'r', ReturnType<typeof toUniverBorder>>>
    [key: string]: unknown
  }
}

export function patchBuiltHighlightRule(
  target: BuiltHighlightRule,
  ruleType: string,
  dxf: WorkbookCellStyle | undefined,
): void {
  if (ruleType === 'containsErrors' || ruleType === 'notContainsErrors') {
    target.operator = ruleType
    delete target.value
  }
  if (!dxf) return

  if (dxf.numberFormat) {
    target.style = { ...target.style, n: { pattern: dxf.numberFormat } }
  }
  const bd = {
    ...(dxf.borderTop ? { t: toUniverBorder(dxf.borderTop) } : {}),
    ...(dxf.borderBottom ? { b: toUniverBorder(dxf.borderBottom) } : {}),
    ...(dxf.borderLeft ? { l: toUniverBorder(dxf.borderLeft) } : {}),
    ...(dxf.borderRight ? { r: toUniverBorder(dxf.borderRight) } : {}),
  }
  if (Object.keys(bd).length > 0) target.style = { ...target.style, bd }
}

function toCfValue(cfvo: { kind: string; value?: string | undefined }): IValueConfig {
  switch (cfvo.kind) {
    case 'min':
    case 'autoMin':
      return { type: CFValueType.min }
    case 'max':
    case 'autoMax':
      return { type: CFValueType.max }
    case 'percent':
      return { type: CFValueType.percent, value: Number(cfvo.value ?? 0) }
    case 'percentile':
      return { type: CFValueType.percentile, value: Number(cfvo.value ?? 0) }
    case 'formula':
      return { type: CFValueType.formula, value: toCfFormula(cfvo.value ?? '0') }
    default: {

      const numeric = Number(cfvo.value ?? 0)
      return Number.isFinite(numeric)
        ? { type: CFValueType.num, value: numeric }
        : { type: CFValueType.formula, value: toCfFormula(cfvo.value ?? '0') }
    }
  }
}

function toCfFormula(body: string): string {
  return body.startsWith('=') ? body : `=${body}`
}

const CELLIS_FORMULA_CELL_LIMIT = 20_000

const CF_AUTO_BOUNDS_CELL_CAP = 512_000

export function cellIsBlankDiverges(operator: string, first: number, second: number): boolean {
  let excelBlank: boolean
  switch (operator) {
    case 'greaterThan':
      excelBlank = 0 > first
      break
    case 'greaterThanOrEqual':
      excelBlank = 0 >= first
      break
    case 'lessThan':
      excelBlank = 0 < first
      break
    case 'lessThanOrEqual':
      excelBlank = 0 <= first
      break
    case 'equal':
      excelBlank = first === 0
      break
    case 'notEqual':
      excelBlank = first !== 0
      break
    case 'between':
      excelBlank = Math.min(first, second) <= 0 && 0 <= Math.max(first, second)
      break
    case 'notBetween':
      excelBlank = !(Math.min(first, second) <= 0 && 0 <= Math.max(first, second))
      break
    default:
      return false
  }
  const univerBlank = operator === 'notEqual' || operator === 'notBetween'
  return excelBlank !== univerBlank
}

function buildCellIsFormula(
  builder: ReturnType<UniverWorksheet['newConditionalFormattingRule']>,
  operator: string,
  anchor: string,
  first: number,
  second: number,
): CfHighlightBuilder | null {
  switch (operator) {
    case 'equal':
      return builder.whenFormulaSatisfied(`=${anchor}=${first}`)
    case 'notEqual':
      return builder.whenFormulaSatisfied(`=${anchor}<>${first}`)
    case 'greaterThan':
      return builder.whenFormulaSatisfied(`=${anchor}>${first}`)
    case 'greaterThanOrEqual':
      return builder.whenFormulaSatisfied(`=${anchor}>=${first}`)
    case 'lessThan':
      return builder.whenFormulaSatisfied(`=${anchor}<${first}`)
    case 'lessThanOrEqual':
      return builder.whenFormulaSatisfied(`=${anchor}<=${first}`)
    case 'between':
      return builder.whenFormulaSatisfied(
        `=AND(${anchor}>=${Math.min(first, second)},${anchor}<=${Math.max(first, second)})`,
      )
    case 'notBetween':
      return builder.whenFormulaSatisfied(
        `=NOT(AND(${anchor}>=${Math.min(first, second)},${anchor}<=${Math.max(first, second)}))`,
      )
    default:
      return null
  }
}

function buildHighlightCondition(
  builder: ReturnType<UniverWorksheet['newConditionalFormattingRule']>,
  rule: WorkbookRangeResult['conditionalRules'][number],
  anchor: string,
  coveredCells = 0,
): CfHighlightBuilder | null {
  const firstNumber = Number(rule.formulas[0])
  const secondNumber = Number(rule.formulas[1])
  switch (rule.ruleType) {
    case 'cellIs':
      if (!Number.isFinite(firstNumber)) {
        return buildCellIsNonNumeric(builder, rule, anchor, coveredCells)
      }
      if (
        (rule.operator === 'between' || rule.operator === 'notBetween') &&
        !Number.isFinite(secondNumber)
      ) {
        return null
      }
      if (
        rule.operator !== undefined &&
        coveredCells > 0 &&
        coveredCells <= CELLIS_FORMULA_CELL_LIMIT &&
        cellIsBlankDiverges(rule.operator, firstNumber, secondNumber)
      ) {
        return buildCellIsFormula(builder, rule.operator, anchor, firstNumber, secondNumber)
      }
      switch (rule.operator) {
        case 'greaterThan':
          return builder.whenNumberGreaterThan(firstNumber)
        case 'greaterThanOrEqual':
          return builder.whenNumberGreaterThanOrEqualTo(firstNumber)
        case 'lessThan':
          return builder.whenNumberLessThan(firstNumber)
        case 'lessThanOrEqual':
          return builder.whenNumberLessThanOrEqualTo(firstNumber)
        case 'equal':
          return builder.whenNumberEqualTo(firstNumber)
        case 'notEqual':
          return builder.whenNumberNotEqualTo(firstNumber)
        case 'between':
          return Number.isFinite(secondNumber)
            ? builder.whenNumberBetween(firstNumber, secondNumber)
            : null
        case 'notBetween':
          return Number.isFinite(secondNumber)
            ? builder.whenNumberNotBetween(firstNumber, secondNumber)
            : null
        default:
          return null
      }
    case 'containsText':
    case 'notContainsText':
    case 'beginsWith':
    case 'endsWith':
      return buildTextCondition(builder, rule, anchor, coveredCells)
    case 'containsBlanks':
      return builder.whenCellEmpty()
    case 'notContainsBlanks':
      return builder.whenCellNotEmpty()
    case 'containsErrors':
    case 'notContainsErrors':

      return builder.whenTextContains('')
    case 'duplicateValues':
      return builder.setDuplicateValues()
    case 'uniqueValues':
      return builder.setUniqueValues()
    case 'top10':
      return rule.rank === undefined
        ? null
        : builder.setRank({
            isBottom: rule.bottom,
            isPercent: rule.percent,
            value: rule.rank,
          })
    case 'expression':
      return rule.formulas[0] ? builder.whenFormulaSatisfied(`=${rule.formulas[0]}`) : null
    default:
      return null
  }
}

function buildTextCondition(
  builder: ReturnType<UniverWorksheet['newConditionalFormattingRule']>,
  rule: WorkbookRangeResult['conditionalRules'][number],
  anchor: string,
  coveredCells: number,
): CfHighlightBuilder | null {
  const text = rule.text
  if (!text) return null
  if (coveredCells > 0 && coveredCells <= CELLIS_FORMULA_CELL_LIMIT) {

    const formula = synthesizeTextConditionFormula(rule.ruleType, text, anchor)
    if (formula) return builder.whenFormulaSatisfied(toCfFormula(formula))
  }
  switch (rule.ruleType) {
    case 'containsText':
      return builder.whenTextContains(text)
    case 'notContainsText':
      return builder.whenTextDoesNotContain(text)
    case 'beginsWith':
      return builder.whenTextStartsWith(text)
    case 'endsWith':
      return builder.whenTextEndsWith(text)
    default:
      return null
  }
}

function synthesizeTextConditionFormula(
  ruleType: string,
  text: string,
  anchor: string,
): string | null {
  const quoted = `"${text.replace(/"/g, '""')}"`
  switch (ruleType) {
    case 'containsText':
      return `NOT(ISERROR(SEARCH(${quoted},${anchor})))`
    case 'notContainsText':
      return `ISERROR(SEARCH(${quoted},${anchor}))`
    case 'beginsWith':
      return `LEFT(${anchor},LEN(${quoted}))=${quoted}`
    case 'endsWith':
      return `RIGHT(${anchor},LEN(${quoted}))=${quoted}`
    default:
      return null
  }
}

function buildCellIsNonNumeric(
  builder: ReturnType<UniverWorksheet['newConditionalFormattingRule']>,
  rule: WorkbookRangeResult['conditionalRules'][number],
  anchor: string,
  coveredCells = 0,
): CfHighlightBuilder | null {
  const first = rule.formulas[0]
  const second = rule.formulas[1]
  if (!first) return null
  const quoted = /^"([\s\S]*)"$/.exec(first)
  switch (rule.operator) {
    case 'equal':
      if (!quoted) return builder.whenFormulaSatisfied(`=${anchor}=(${first})`)
      return coveredCells > 0 && coveredCells <= CELLIS_FORMULA_CELL_LIMIT
        ? builder.whenFormulaSatisfied(`=${anchor}=${escapeCfWildcards(first)}`)
        : builder.whenTextEqualTo(quoted[1]!.replace(/""/g, '"'))
    case 'notEqual':
      return builder.whenFormulaSatisfied(`=${anchor}<>${wrapOperand(first)}`)
    case 'greaterThan':
      return builder.whenFormulaSatisfied(`=${anchor}>${wrapOperand(first)}`)
    case 'greaterThanOrEqual':
      return builder.whenFormulaSatisfied(`=${anchor}>=${wrapOperand(first)}`)
    case 'lessThan':
      return builder.whenFormulaSatisfied(`=${anchor}<${wrapOperand(first)}`)
    case 'lessThanOrEqual':
      return builder.whenFormulaSatisfied(`=${anchor}<=${wrapOperand(first)}`)
    case 'between':
      return second
        ? builder.whenFormulaSatisfied(
            `=AND(${anchor}>=${wrapOperand(first)},${anchor}<=${wrapOperand(second)})`,
          )
        : null
    case 'notBetween':
      return second
        ? builder.whenFormulaSatisfied(
            `=NOT(AND(${anchor}>=${wrapOperand(first)},${anchor}<=${wrapOperand(second)}))`,
          )
        : null
    default:
      return null
  }
}

function escapeCfWildcards(quotedOperand: string): string {
  return quotedOperand.replace(/[*?]/g, '~$&')
}

function wrapOperand(operand: string): string {
  return /^"[\s\S]*"$/.test(operand) ? operand : `(${operand})`
}

function applyDxfFormat(
  highlight: CfHighlightBuilder,
  dxfStyles: readonly WorkbookCellStyle[],
  dxfIndex: number | undefined,
): CfHighlightBuilder {
  const dxf = dxfIndex === undefined ? undefined : dxfStyles[dxfIndex]
  if (!dxf) return highlight
  let styled = highlight
  if (dxf.fillColor) styled = styled.setBackground(dxf.fillColor)
  if (dxf.fontColor) styled = styled.setFontColor(dxf.fontColor)
  if (dxf.bold) styled = styled.setBold(true)
  if (dxf.italic) styled = styled.setItalic(true)
  if (dxf.underline) styled = styled.setUnderline(true)
  if (dxf.strikethrough) styled = styled.setStrikethrough(true)
  return styled
}

function installCustom(
  shrink: boolean,
  style: WorkbookCellStyle | undefined,
): { custom?: Record<string, boolean> } {
  const custom = {
    ...(shrink ? { [SHRINK_TO_FIT_KEY]: true } : {}),
    ...protectionCustom(style).custom,
  }
  return Object.keys(custom).length > 0 ? { custom } : {}
}

export function protectionCustom(style: WorkbookCellStyle | undefined): {
  custom?: Record<string, boolean>
} {
  if (!style || (style.locked === undefined && style.hidden !== true)) return {}
  return {
    custom: {
      ...(style.locked === undefined ? {} : { [CELL_LOCKED_KEY]: style.locked }),
      ...(style.hidden === true ? { [CELL_HIDDEN_KEY]: true } : {}),
    },
  }
}

export function toUniverStyle(style: WorkbookCellStyle): IStyleData {
  const diagonal = style.borderDiagonal ? toUniverBorder(style.borderDiagonal) : undefined
  const borders = {
    ...(style.borderTop ? { t: toUniverBorder(style.borderTop) } : {}),
    ...(style.borderBottom ? { b: toUniverBorder(style.borderBottom) } : {}),
    ...(style.borderLeft ? { l: toUniverBorder(style.borderLeft) } : {}),
    ...(style.borderRight ? { r: toUniverBorder(style.borderRight) } : {}),
    ...(diagonal && style.diagonalDown ? { tl_br: diagonal } : {}),
    ...(diagonal && style.diagonalUp ? { bl_tr: diagonal } : {}),
  }
  return {
    ...(style.fontFamily ? { ff: escapeCssLeadingDigit(style.fontFamily) } : {}),
    ...(style.fontSize ? { fs: style.fontSize } : {}),
    bl: style.bold ? BooleanNumber.TRUE : BooleanNumber.FALSE,
    it: style.italic ? BooleanNumber.TRUE : BooleanNumber.FALSE,
    ...(style.underline ? { ul: { s: BooleanNumber.TRUE } } : {}),
    ...(style.strikethrough ? { st: { s: BooleanNumber.TRUE } } : {}),
    ...(style.vertAlign ? { va: baselineOffsetOf(style.vertAlign) } : {}),

    tb:
      style.wrapText && style.horizontalAlignment !== 'centerContinuous'
        ? WrapStrategy.WRAP
        : WrapStrategy.OVERFLOW,
    ...(style.fontColor ? { cl: { rgb: style.fontColor } } : {}),

    ...(style.fillColor ? { bg: { rgb: style.fillColor } } : { bg: { ...NO_FILL_STYLE } }),
    ...(style.numberFormat ? { n: { pattern: style.numberFormat } } : {}),
    ...(Object.keys(borders).length > 0 ? { bd: borders } : {}),
    ...(mapHorizontalAlignment(style.horizontalAlignment) === undefined
      ? {}
      : { ht: mapHorizontalAlignment(style.horizontalAlignment) }),
    ...(mapVerticalAlignment(style.verticalAlignment) === undefined
      ? {}
      : { vt: mapVerticalAlignment(style.verticalAlignment) }),
    ...(style.indent ? { pd: { l: style.indent * INDENT_STEP_PX } } : {}),
    ...(style.textRotation
      ? { tr: ooxmlTextRotationToUniver(style.textRotation) ?? undefined }
      : {}),
  }
}

function toUniverBorder(edge: NonNullable<WorkbookCellStyle['borderTop']>): {
  s: BorderStyleTypes
  cl: { rgb: string }
} {
  return {
    s: mapBorderStyle(edge.style),
    cl: { rgb: edge.color ?? '#000000' },
  }
}

export function mapBorderStyle(style: string): BorderStyleTypes {
  switch (style) {
    case 'hair':
      return BorderStyleTypes.HAIR
    case 'dotted':
      return BorderStyleTypes.DOTTED
    case 'dashed':
      return BorderStyleTypes.DASHED
    case 'dashDot':
      return BorderStyleTypes.DASH_DOT
    case 'dashDotDot':
      return BorderStyleTypes.DASH_DOT_DOT
    case 'double':
      return BorderStyleTypes.DOUBLE
    case 'medium':
      return BorderStyleTypes.MEDIUM
    case 'mediumDashed':
      return BorderStyleTypes.MEDIUM_DASHED
    case 'mediumDashDot':
      return BorderStyleTypes.MEDIUM_DASH_DOT
    case 'mediumDashDotDot':
      return BorderStyleTypes.MEDIUM_DASH_DOT_DOT
    case 'slantDashDot':
      return BorderStyleTypes.SLANT_DASH_DOT
    case 'thick':
      return BorderStyleTypes.THICK
    default:
      return BorderStyleTypes.THIN
  }
}

function mapHorizontalAlignment(value: string | undefined): HorizontalAlign | undefined {
  if (value === 'left') return HorizontalAlign.LEFT
  if (value === 'center') return HorizontalAlign.CENTER

  if (value === 'centerContinuous') return HorizontalAlign.CENTER
  if (value === 'right') return HorizontalAlign.RIGHT
  if (value === 'justify') return HorizontalAlign.JUSTIFIED
  if (value === 'distributed') return HorizontalAlign.DISTRIBUTED
  return undefined
}

function mapVerticalAlignment(value: string | undefined): VerticalAlign | undefined {
  if (value === 'top') return VerticalAlign.TOP
  if (value === 'center') return VerticalAlign.MIDDLE
  if (value === 'bottom') return VerticalAlign.BOTTOM

  // would otherwise fall through to its bottom default.
  if (value === 'justify' || value === 'distributed') return VerticalAlign.MIDDLE
  return undefined
}

export function disposeVisuals(disposables: { dispose(): void }[]): void {
  for (const disposable of disposables.splice(0)) disposable.dispose()
}

export function columnLetter(index: number): string {
  let label = ''
  for (let i = index; i >= 0; i = Math.floor(i / 26) - 1) {
    label = String.fromCharCode(65 + (i % 26)) + label
  }
  return label
}

export function sniffImageMime(base64: string): 'image/png' | 'image/jpeg' | 'image/gif' | null {
  let bytes: Uint8Array
  try {
    bytes = Uint8Array.from(atob(base64.slice(0, 16)), (char) => char.charCodeAt(0))
  } catch {
    return null
  }
  if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
    return 'image/png'
  }
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return 'image/jpeg'
  if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x38) {
    return 'image/gif'
  }
  return null
}

export function measureImage(dataUrl: string): Promise<{ width: number; height: number }> {
  return new Promise((resolve) => {
    const image = new Image()
    image.onload = () => resolve({ width: image.naturalWidth, height: image.naturalHeight })
    image.onerror = () => resolve({ width: 480, height: 320 })
    image.src = dataUrl
  })
}

export function absRangeRef(sheetName: string, range: string): string {
  const bounds = parseRange(range)
  const name = sheetName.replace(/'/g, "''")
  return (
    `'${name}'!$${columnLabel(bounds.startColumn)}$${bounds.startRow + 1}` +
    `:$${columnLabel(bounds.endColumn)}$${bounds.endRow + 1}`
  )
}

export function a1RangeRef(
  sheetName: string,
  column: number,
  fromRow: number,
  toRow: number,
): string {
  const col = columnLetter(column)
  const name = sheetName.replace(/'/g, "''")
  return `'${name}'!$${col}$${fromRow + 1}:$${col}$${toRow + 1}`
}

export function a1RowRangeRef(
  sheetName: string,
  row: number,
  fromColumn: number,
  toColumn: number,
): string {
  const name = sheetName.replace(/'/g, "''")
  return `'${name}'!$${columnLetter(fromColumn)}$${row + 1}:$${columnLetter(toColumn)}$${row + 1}`
}

export function resolveRenderedSheetId(runtime: UniverRuntime): string | undefined {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return undefined
  const renderSheetId = (() => {
    try {
      return runtime.univer
        .__getInjector()
        .get(IRenderManagerService)
        .getRenderById(workbook.getId())
        ?.with(SheetSkeletonManagerService)
        .getCurrentParam()?.sheetId
    } catch {

      return undefined
    }
  })()
  const sheetId = renderSheetId ?? workbook.getActiveSheet()?.getSheetId()
  if (!sheetId) return undefined
  if (workbook.getActiveSheet()?.getSheetId() !== sheetId) {
    const rendered = workbook.getSheetBySheetId(sheetId)
    if (rendered) workbook.setActiveSheet(rendered)
  }
  return sheetId
}

export function queueVisualInstall(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  visualDisposablesRef: { current: { dispose(): void }[] },
  visualInstallTimerRef: { current: ReturnType<typeof setTimeout> | null },
  chartEditRef?: { current: (chartPath: string, edit: ChartEditData) => void },
  chartVectorRef?: { current: (chartPath: string, range: string) => Promise<ChartVectorRead> },
  shapeEditRef?: { current: (visualId: string, changes: ShapeEditChanges) => void },
): void {
  const state = lazyWorkbookRef.current
  if (!state) return
  if (visualInstallTimerRef.current) clearTimeout(visualInstallTimerRef.current)
  visualInstallTimerRef.current = setTimeout(function install() {
    visualInstallTimerRef.current = null
    if (lazyWorkbookRef.current !== state) return
    const workbook = runtime.univerAPI.getActiveWorkbook()
    const workbookId = workbook?.getId()
    const render = workbookId
      ? runtime.univer.__getInjector().get(IRenderManagerService).getRenderById(workbookId)
      : null
    const renderMounted = (() => {
      try {
        return Boolean(render?.mainComponent && render.engine.getCanvasElement().isConnected)
      } catch {
        return false
      }
    })()
    if (!renderMounted) {
      visualInstallTimerRef.current = setTimeout(install, 100)
      return
    }
    const sheetId = resolveRenderedSheetId(runtime)
    if (!sheetId) return

    if (isVisualDragActive() || isChartEditorOpen()) {
      visualInstallTimerRef.current = setTimeout(install, 100)
      return
    }
    disposeVisuals(visualDisposablesRef.current)
    const addedVisuals = state.editJournal.visualAdds
    const visualEdits = state.editJournal.visualEdits

    const fileVisuals =
      visualEdits.size === 0
        ? state.file.visuals
        : projectVisualEdits(state.file.visuals, visualEdits)
    const file =
      addedVisuals.length > 0 || fileVisuals !== state.file.visuals
        ? { ...state.file, visuals: [...fileVisuals, ...addedVisuals] }
        : state.file
    visualDisposablesRef.current = installWorkbookVisuals(
      runtime,
      file,
      sheetId,
      chartEditRef
        ? {
            edits: state.editJournal.chartEdits,
            onEdit: (chartPath, edit) => chartEditRef.current(chartPath, edit),
            ...(chartVectorRef
              ? { readVector: (chartPath, range) => chartVectorRef.current(chartPath, range) }
              : {}),
          }
        : undefined,
      shapeEditRef
        ? { onEdit: (visualId, changes) => shapeEditRef.current(visualId, changes) }
        : undefined,
    )
  }, 100)
}

export function mergeCellImages(
  fileImages: readonly CellImageState[],
  sessionAdds: readonly CellImageAdd[],
  sheetId: string,
): CellImageState[] {
  const session = sessionAdds.filter((entry) => entry.sheetId === sheetId)
  const taken = new Set(session.map((entry) => `${entry.row}:${entry.column}`))
  return [
    ...fileImages.filter((image) => !taken.has(`${image.row}:${image.column}`)),
    ...session.map((entry) => ({
      id: `session-${entry.row}-${entry.column}`,
      row: entry.row,
      column: entry.column,
      dataUrl: entry.dataUrl,
    })),
  ]
}

export function queueSparklineInstall(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  sparklineDisposablesRef: { current: { dispose(): void }[] },
  sparklineTimerRef: { current: ReturnType<typeof setTimeout> | null },
): void {
  const state = lazyWorkbookRef.current
  if (!state) return
  if (sparklineTimerRef.current) clearTimeout(sparklineTimerRef.current)
  sparklineTimerRef.current = setTimeout(() => {
    sparklineTimerRef.current = null
    if (lazyWorkbookRef.current !== state) return

    const sheetId = resolveRenderedSheetId(runtime)
    if (!sheetId) return
    disposeVisuals(sparklineDisposablesRef.current)
    const sheetMeta = state.file.sheets.find((sheet) => sheet.id === sheetId)
    const sparklines: SparklineGroupState[] = [
      ...(sheetMeta?.sparklines ?? []),
      ...state.editJournal.sparklineAdds
        .filter((entry) => entry.sheetId === sheetId)
        .map((entry) => ({
          type: entry.type,
          ...(entry.color === undefined ? {} : { color: entry.color }),
          cells: entry.cells,
        })),
    ]

    const cellImages = mergeCellImages(
      sheetMeta?.cellImages ?? [],
      state.editJournal.cellImageAdds,
      sheetId,
    )
    sparklineDisposablesRef.current = [
      ...(sparklines.length === 0 ? [] : installSparklines(runtime, sparklines, sheetId)),
      ...(cellImages.length === 0
        ? []
        : installCellImages(runtime, state.file.sessionId, cellImages, sheetId)),
    ]
  }, 100)
}

export function clearLazyState(state: LazyWorkbookState | null): void {
  if (!state) return
  for (const timer of state.retryTimers.values()) clearTimeout(timer)
  state.retryTimers.clear()
  state.loadingKeys.clear()
  state.loadedRanges.clear()
}

export function modelCellValue(cell: {
  readonly value: CellScalar
  readonly rawValue?: CellScalar | undefined
}): CellScalar {
  const raw = cell.rawValue
  if (raw === undefined || raw === null) return cell.value
  if (typeof raw === 'string' && EXCEL_ERROR_LITERALS.has(raw)) {
    const display = cell.value

    if (
      display !== null &&
      display !== undefined &&
      !(typeof display === 'string' && EXCEL_ERROR_LITERALS.has(display))
    ) {
      return display
    }
  }
  return raw
}

export function lazyCellReader(worksheet: UniverWorksheet): (address: string) => CellState {
  return (address) => {
    const range = worksheet.getRange(address)
    const formula = range.getFormula()
    const value = range.getValue() ?? null

    const rawCell = range.getCellDatas()[0]?.[0]
    const richStream = rawCell?.p?.body?.dataStream

    const richText =
      typeof richStream === 'string' ? richStream.replace(/\r\n$/, '').replace(/\r/g, '\n') : null
    const rawValue = (plainCellValue(rawCell?.v, rawCell?.t) ?? richText) as CellState['rawValue']

    if (formula) return { value, formula, rawValue }
    return { value, rawValue }
  }
}

export function lazyWorkbookCellReader(
  workbook: ActiveWorkbook,
): (address: string, sheetId: string) => CellState {
  const readers = new Map<string, (address: string) => CellState>()
  return (address, sheetId) => {
    let reader = readers.get(sheetId)
    if (!reader) {
      const worksheet = workbook.getSheetBySheetId(sheetId)
      if (!worksheet) throw new Error(`Unknown sheet: ${sheetId}`)
      reader = lazyCellReader(worksheet)
      readers.set(sheetId, reader)
    }
    return reader(address)
  }
}

export function lazyRangeEditable(
  state: LazyWorkbookState,
  sheetId: string,
  bounds: { startRow: number; endRow: number; startColumn: number; endColumn: number },
): boolean {
  if (state.flags.preloadComplete) return true
  const extent = lazySheetScreenExtent(state, sheetId)
  if (!extent) return true
  const inExtentEndRow = Math.min(bounds.endRow, extent.rows - 1)
  const inExtentEndColumn = Math.min(bounds.endColumn, extent.columns - 1)

  if (inExtentEndRow < bounds.startRow || inExtentEndColumn < bounds.startColumn) return true

  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  const fileBackedSpan = (
    axis: 'row' | 'column',
    start: number,
    end: number,
  ): { start: number; end: number } | null => {
    if (ops.length === 0) return { start, end }
    let first = -1
    let last = -1
    for (let position = start; position <= end; position += 1) {
      if (screenToFile(ops, axis, position) === null) continue
      if (first === -1) first = position
      last = position
    }
    return first === -1 ? null : { start: first, end: last }
  }
  const rows = fileBackedSpan('row', bounds.startRow, inExtentEndRow)
  const columns = fileBackedSpan('column', bounds.startColumn, inExtentEndColumn)
  if (rows === null || columns === null) return true
  const loaded = state.loadedRanges.get(sheetId)
  return (
    loaded !== undefined &&
    rows.start >= loaded.startRow &&
    rows.end <= loaded.endRow &&
    columns.start >= loaded.startColumn &&
    columns.end <= loaded.endColumn
  )
}

export function lazyCellEditable(
  state: LazyWorkbookState,
  sheetId: string,
  row: number,
  column: number,
): boolean {
  if (state.flags.preloadComplete) return true
  const extent = lazySheetScreenExtent(state, sheetId)
  if (!extent) return true
  if (row >= extent.rows || column >= extent.columns) return true
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  const journalOwned =
    ops.length > 0 &&
    (screenToFile(ops, 'row', row) === null || screenToFile(ops, 'column', column) === null)
  if (journalOwned) return true
  const loaded = state.loadedRanges.get(sheetId)
  return (
    loaded !== undefined &&
    row >= loaded.startRow &&
    row <= loaded.endRow &&
    column >= loaded.startColumn &&
    column <= loaded.endColumn
  )
}

export function applyExternalLinkValues(
  state: LazyWorkbookState,
  runtime: UniverRuntime,
  report: { cells: readonly ExternalLinkCell[] },
): { applied: number; sheets: number } {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return { applied: 0, sheets: 0 }
  const idByName = new Map(
    workbook.getSheets().map((sheet) => [sheet.getSheetName().toLowerCase(), sheet.getSheetId()]),
  )
  const bySheet = new Map<string, Map<string, PinnedClosureCell>>()
  let applied = 0
  for (const cell of report.cells) {
    const overlayValue = externalLinkOverlayCell(cell)
    if (overlayValue === null) continue
    const sheetId = idByName.get(cell.sheet.toLowerCase())
    if (sheetId === undefined) continue
    const overlay = bySheet.get(sheetId) ?? new Map<string, PinnedClosureCell>()
    overlay.set(`${cell.row}:${cell.column}`, overlayValue)
    bySheet.set(sheetId, overlay)
    applied += 1
  }

  state.recalc.externalOverlay.clear()
  for (const [sheetId, overlay] of bySheet) {
    state.recalc.externalOverlay.set(sheetId, overlay)
    const loaded = state.loadedRanges.get(sheetId)
    const worksheet = workbook.getSheets().find((sheet) => sheet.getSheetId() === sheetId)
    if (worksheet && loaded && overlay.size > 0) {
      journalSuppression.active = true
      loadAutoHeightSuppression.active = true
      try {
        applyPinnedOverlay(worksheet, overlay, undefined, loaded)
      } finally {
        journalSuppression.active = false
        loadAutoHeightSuppression.active = false
      }
    }
  }
  return { applied, sheets: bySheet.size }
}

const SET_RANGE_VALUES_COMMAND = 'sheet.command.set-range-values'

export interface ExternalLinkLiteralJournal {

  readonly journaled: number

  readonly restore: () => Promise<void>
}

type CellMatrix = { [row: number]: { [column: number]: ICellData | null } }

export async function journalExternalLinkLiterals(
  runtime: UniverRuntime,
  cells: readonly {
    sheet: string
    row: number
    column: number
    value: { kind: string; value?: number | string | boolean }
  }[],
): Promise<ExternalLinkLiteralJournal> {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return { journaled: 0, restore: async () => {} }
  const unitId = workbook.getId()
  const commandService = runtime.univer.__getInjector().get(ICommandService)
  const sheetByName = new Map(
    workbook.getSheets().map((sheet) => [sheet.getSheetName().toLowerCase(), sheet]),
  )
  const patches = new Map<string, CellMatrix>()
  const previous = new Map<string, CellMatrix>()
  let journaled = 0
  for (const cell of cells) {
    const kind = cell.value.kind
    if (kind !== 'number' && kind !== 'text' && kind !== 'bool') continue
    const sheet = sheetByName.get(cell.sheet.toLowerCase())
    if (!sheet) continue
    const raw = cell.value.value
    const patch: ICellData =
      kind === 'number'
        ? { v: raw as number, t: CellValueType.NUMBER, f: null, si: null, p: null }
        : kind === 'bool'
          ? { v: raw as boolean, t: CellValueType.BOOLEAN, f: null, si: null, p: null }
          : { v: String(raw), t: CellValueType.STRING, f: null, si: null, p: null }
    const sheetId = sheet.getSheetId()

    const before = (sheet.getSheet().getCellMatrix().getMatrix() as unknown as CellMatrix)[
      cell.row
    ]?.[cell.column]
    const restoreMatrix = previous.get(sheetId) ?? {}
    restoreMatrix[cell.row] = {
      ...restoreMatrix[cell.row],
      [cell.column]: before === undefined || before === null ? null : { ...before },
    }
    previous.set(sheetId, restoreMatrix)
    const matrix = patches.get(sheetId) ?? {}
    matrix[cell.row] = { ...matrix[cell.row], [cell.column]: patch }
    patches.set(sheetId, matrix)
    journaled += 1
  }
  const apply = async (entries: ReadonlyMap<string, CellMatrix>): Promise<void> => {
    for (const [sheetId, matrix] of entries) {
      const rows = Object.keys(matrix).map(Number)
      const startRow = Math.min(...rows)
      const endRow = Math.max(...rows)
      const columns = rows.flatMap((row) => Object.keys(matrix[row]!).map(Number))
      await commandService.executeCommand(SET_RANGE_VALUES_COMMAND, {
        unitId,
        subUnitId: sheetId,
        range: {
          startRow,
          endRow,
          startColumn: Math.min(...columns),
          endColumn: Math.max(...columns),
        },
        value: matrix as Nullable<Record<number, Record<number, ICellData>>>,
      })
    }
  }
  await apply(patches)
  return { journaled, restore: () => apply(previous) }
}
