import {
  BaselineOffset,
  BooleanNumber,
  BorderStyleTypes,
  EDITOR_ACTIVATED,
  FOCUSING_EDITOR_INPUT_FORMULA,
  FOCUSING_EDITOR_STANDALONE,
  IContextService,
  IUndoRedoService,
  WrapStrategy,
  type ICellData,
  type IStyleData,
} from '@univerjs/core'
import {
  SetInlineFormatBoldCommand,
  SetInlineFormatFontFamilyCommand,
  SetInlineFormatFontSizeCommand,
  SetInlineFormatItalicCommand,
  SetInlineFormatStrikethroughCommand,
  SetInlineFormatSubscriptCommand,
  SetInlineFormatSuperscriptCommand,
  SetInlineFormatTextColorCommand,
  SetInlineFormatUnderlineCommand,
} from '@univerjs/docs-ui'
import { IRenderManagerService, SHEET_VIEWPORT_KEY } from '@univerjs/engine-render'
import { SheetSkeletonManagerService } from '@univerjs/preset-sheets-core'
import { SetRangeValuesCommand, splitRangeText } from '@univerjs/sheets'
import { columnLabel, formatAddress } from '@neuprose/xlsx-gateway/domain/cell-address'
import type { WorkbookOperation } from '@neuprose/xlsx-gateway/domain/workbook-dsl'
import type { ApplyOutcome } from '@neuprose/xlsx-gateway/domain/workbook.types'
import { SET_ROW_IS_AUTO_HEIGHT_COMMAND } from './autofit-multi-row'
import { CELL_HIDDEN_KEY, CELL_LOCKED_KEY, effectiveSheetProtection } from './sheet-protection'
import { fullColumnSpans, fullRowSpans } from './autofit-selection'
import { applyFormatPainterClick } from './format-painter'
import { nextSheetName } from './op-executor'
import { handleInsertNotePicture } from './note-picture-actions'
import {
  comboSeriesSetDefaults,
  transposeChartSeries,
  type ChartSeriesVisualState,
} from '@neuprose/xlsx-gateway/domain/chart-visual'
import {
  applyFlashFillTemplate,
  inferFlashFillTemplate,
} from '@neuprose/xlsx-gateway/domain/flash-fill'
import type {
  WorkbookChartEdit,
  WorkbookStyleEdit,
  WorkbookVisualObject,
} from '../shared/desktop-api'
import {
  CELL_STYLE_PRESETS,
  CHART_LABEL_COMMANDS,
  CHART_LEGEND_COMMANDS,
  CHART_PALETTES,
  CHART_TYPE_COMMANDS,
} from './app-constants'
import {
  handleApplyFormula,
  handleCreateNamesFromSelection,
  handleFormatAsTable,
  handleImportCsv,
  handleOutline,
  openAdvancedFilterDialog,
  type DataToolsContext,
} from './data-tools-actions'
import {
  handleTableDesignCommand,
  selectedTableEcho,
  type TableDesignContext,
} from './table-design-actions'
import { outlineSummarySettings, setOutlineSummary } from './outline-actions'
import { handleVisualCommand, type VisualArrangeContext } from './visual-arrange-actions'
import { dedupeRows } from './dedupe'
import { runStreamedErrorCheck } from './error-checking'
import {
  hyperlinkEditAt,
  isSheetRemoved,
  journalSize,
  NO_FILL_STYLE,
  recordNeutralStyleEdit,
  recordPageSetup,
  recordSparklineAdd,
  recordStructuralOp,
  removeStructuralOp,
  recordWorkbookProtection,
  removeSparklineAdd,
} from './edit-journal'
import { applyShowFormulasView, formulaViewSheets } from './formula-view'
import { t } from './i18n/locale'
import { requestCellsAction } from './insert-delete-cells'
import { applyRightToLeftView, sheetIsRightToLeft } from './sheet-rtl-view'
import type { CellsMode } from './insert-delete-cells'
import { mergeWorkbooksIntoCurrent } from './merge-workbooks'
import { openActiveDataValidationDropdown } from './data-validation-dropdown'
import {
  handleOpenSlicerPicker,
  handleOpenTimelinePicker,
  handleRefreshAllPivots,
  type PivotActionContext,
} from './pivot-actions'
import { INDENT_STEP_PX, indentStepsOf, normalizeHexColor } from './selection-format'
import { collectDependents, collectPrecedents, installTraceArrows } from './trace-arrows'
import { stepFontSize } from './font-size-ladder'
import { handleThreadedCommentCommand } from './threaded-comment-actions'
import { threadStore } from './threaded-comments'
import {
  absRangeRef,
  applyFormatPatchToRange,
  characterWidthToPixels,
  attachVisualUndoToLastStep,
  getScrollAnchor,
  normalizeLinkTarget,
  topUndoElement,
  pushVisualUndo,
  revealCellBelowFreeze,
  queueSparklineInstall,
  workbookStructureLocked,
} from './univer-sync'
import {
  BORDER_COMMAND_TYPES,
  type ActiveWorkbook,
  type LazyWorkbookState,
  type UniverRuntime,
} from './univer-state'
import { stepSelectionDecimals } from './decimal-step'
import {
  handleInsertChart,
  handleInsertPicture,
  handleInsertPivotChart,
  handleInsertShape,
  startShapeDraw,
  type VisualActionContext,
} from './visual-actions'
import type { ChartDialogKind, ChartEditData, ShapeEditChanges } from './WorkbookVisuals'
import { clampZoomPercent, clampZoomRatio, stepZoomPercent } from './zoom-range'

export interface RibbonCommandContext {
  univerRef: { readonly current: UniverRuntime | null }
  lazyWorkbookRef: { current: LazyWorkbookState | null }

  runOps: (
    ops: readonly WorkbookOperation[],
    successMessage?: string | null,
  ) => Promise<ApplyOutcome>
  traceArrowsRef: { current: { disposables: { dispose(): void }[]; nextId: number } }
  sparklineDisposablesRef: { current: { dispose(): void }[] }
  sparklineTimerRef: { current: ReturnType<typeof setTimeout> | null }
  chartEditRef: { readonly current: (chartPath: string, edit: ChartEditData) => void }
  shapeEditRef: { readonly current: (visualId: string, changes: ShapeEditChanges) => void }
  refreshSelectionFormatRef: { readonly current: () => void }
  selectedVisual: WorkbookVisualObject | null
  selectedChart: {
    readonly isPie: boolean
    readonly canLabel: boolean
    readonly seriesCount: number
    readonly categoryCount: number

    readonly currentType: string | null

    readonly series: readonly ChartSeriesVisualState[]
  } | null
  setMessage: (message: string) => void
  setChartDialog: (dialog: { kind: ChartDialogKind; editKey: string }) => void
  setSymbolDialogOpen: (open: boolean) => void
  openCellsDialog: (mode: CellsMode) => void
  setScreenshotDialogOpen: (open: boolean) => void
  setIconsDialogOpen: (open: boolean) => void
  setEquationDialogOpen: (open: boolean) => void
  openRecommendedCharts: () => void
  setPendingEdits: (count: number) => void
  visualContext: () => VisualActionContext
  dataToolsContext: () => DataToolsContext
  tableDesignContext: () => TableDesignContext
  visualArrangeContext: () => VisualArrangeContext
  pivotContext: () => PivotActionContext
  handlePageLayoutCommand: (rest: string) => void
  handleExportPdf: () => Promise<boolean>
}

function selectionStyle(
  range: NonNullable<ReturnType<ActiveWorkbook['getActiveRange']>>,
): IStyleData {
  return range.getCellStyleData() ?? {}
}

function cellEditorHoldsText(runtime: UniverRuntime): boolean {
  const context = runtime.univer.__getInjector().get(IContextService)
  return (
    context.getContextValue(EDITOR_ACTIVATED) &&
    !context.getContextValue(FOCUSING_EDITOR_INPUT_FORMULA) &&
    !context.getContextValue(FOCUSING_EDITOR_STANDALONE)
  )
}

const EXTRA_SEGMENT_COMMANDS = new Set(['cellprot', 'sort-custom', 'border'])

const DEFAULT_ROW_HEADER_WIDTH = 46
const DEFAULT_COLUMN_HEADER_HEIGHT = 20

const ERROR_VALUE_PATTERN = /^#(DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!)/

const COLUMN_LIMIT = 20_000

const BORDER_LINE_STYLE_TYPES: Record<string, BorderStyleTypes> = {
  thin: BorderStyleTypes.THIN,
  medium: BorderStyleTypes.MEDIUM,
  thick: BorderStyleTypes.THICK,
  double: BorderStyleTypes.DOUBLE,
  hair: BorderStyleTypes.HAIR,
  dashed: BorderStyleTypes.DASHED,
  dotted: BorderStyleTypes.DOTTED,
}

export function parseStyleCommand(command: string): {
  name: string
  argument: string
  extra: string
} {
  const nameEnd = command.indexOf(':')
  if (nameEnd === -1) return { name: command, argument: '', extra: '' }
  const name = command.slice(0, nameEnd)
  const rest = command.slice(nameEnd + 1)
  if (!EXTRA_SEGMENT_COMMANDS.has(name)) return { name, argument: rest, extra: '' }
  const argumentEnd = rest.indexOf(':')
  if (argumentEnd === -1) return { name, argument: rest, extra: '' }
  return { name, argument: rest.slice(0, argumentEnd), extra: rest.slice(argumentEnd + 1) }
}

export function handleRibbonCommand(ctx: RibbonCommandContext, command: string): void {
  if (command.startsWith('table-') && handleTableDesignCommand(ctx.tableDesignContext(), command)) {
    return
  }
  if (command.startsWith('visual:')) {
    handleVisualCommand(ctx.visualArrangeContext(), command)
    return
  }
  const runtime = ctx.univerRef.current
  if (!runtime) return
  if (command === 'undo' || command === 'redo') {
    void runtime.univerAPI[command]()
    return
  }
  if (command === 'redo-or-repeat') {

    const undoRedo = runtime.univer.__getInjector().get(IUndoRedoService)
    if (undoRedo.pitchTopRedoElement()) void runtime.univerAPI.redo()
    else void runtime.univerAPI.executeCommand('sheet.command.repeat-last-action')
    return
  }
  if (command.startsWith('error:')) {
    ctx.setMessage(command.slice('error:'.length))
    return
  }
  if (command === 'chart-select-data' || command === 'chart-format-pane') {
    const editKey = ctx.selectedVisual
      ? (ctx.selectedVisual.chartPath ?? ctx.selectedVisual.id)
      : undefined
    if (editKey) {
      ctx.setChartDialog({
        kind: command === 'chart-select-data' ? 'select-data' : 'format',
        editKey,
      })
    }
    return
  }

  if (command.startsWith('chart-') && command !== 'chart-delete') {
    const editKey = ctx.selectedVisual
      ? (ctx.selectedVisual.chartPath ?? ctx.selectedVisual.id)
      : undefined
    if (!editKey) return
    if (command.startsWith('chart-type-')) {
      const chartType = CHART_TYPE_COMMANDS.find((type) => command === `chart-type-${type}`)
      if (chartType) ctx.chartEditRef.current(editKey, { chartType })
    } else if (command.startsWith('chart-legend:')) {
      const legend = CHART_LEGEND_COMMANDS.find((pos) => command === `chart-legend:${pos}`)
      if (legend) ctx.chartEditRef.current(editKey, { legend })
    } else if (command.startsWith('chart-labels:')) {
      const labels = CHART_LABEL_COMMANDS.find((mode) => command === `chart-labels:${mode}`)

      if (labels && ctx.selectedChart?.canLabel) {
        ctx.chartEditRef.current(editKey, { dataLabels: labels })
      }
    } else if (command.startsWith('chart-grouping:')) {
      const grouping = (['clustered', 'stacked', 'percentStacked'] as const).find(
        (mode) => command === `chart-grouping:${mode}`,
      )
      if (grouping) ctx.chartEditRef.current(editKey, { grouping })
    } else if (command.startsWith('chart-colors:')) {
      const palette = CHART_PALETTES[command.slice('chart-colors:'.length)]
      if (!palette) return
      if (ctx.selectedChart?.isPie) {

        const count = Math.min(ctx.selectedChart.categoryCount, 64)
        if (count === 0) return
        ctx.chartEditRef.current(editKey, {
          pointColors: {
            '0': Object.fromEntries(
              Array.from({ length: count }, (_, index) => [
                String(index),
                palette[index % palette.length] ?? '#4472c4',
              ]),
            ),
          },
        })
        return
      }
      const count = Math.min(ctx.selectedChart?.seriesCount ?? 0, 24)
      if (count === 0) return
      ctx.chartEditRef.current(editKey, {
        seriesColors: Object.fromEntries(
          Array.from({ length: count }, (_, index) => [
            String(index),
            palette[index % palette.length] ?? '#4472c4',
          ]),
        ),
      })
    } else if (command.startsWith('chart-layout:')) {

      const labelsOn = ctx.selectedChart?.isPie ? ('category-percent' as const) : ('value' as const)
      const preset = {
        'chart-layout:1': { legend: 'right', dataLabels: labelsOn },
        'chart-layout:2': { legend: 'top', dataLabels: labelsOn },
        'chart-layout:3': { legend: 'bottom', dataLabels: 'none' },
        'chart-layout:4': { legend: 'none', dataLabels: labelsOn },
      }[command] as Pick<WorkbookChartEdit, 'legend' | 'dataLabels'> | undefined
      if (preset) {

        const applied = ctx.selectedChart?.canLabel
          ? preset
          : { ...(preset.legend === undefined ? {} : { legend: preset.legend }) }
        ctx.chartEditRef.current(editKey, applied)
      }
    } else if (command.startsWith('chart-title:')) {
      ctx.chartEditRef.current(editKey, {
        title: command.slice('chart-title:'.length).slice(0, 255),
      })
    } else if (command.startsWith('chart-axis-cat:')) {
      const text = command.slice('chart-axis-cat:'.length).slice(0, 255)
      ctx.chartEditRef.current(editKey, { axisTitles: { category: text || null } })
    } else if (command.startsWith('chart-axis-val:')) {
      const text = command.slice('chart-axis-val:'.length).slice(0, 255)
      ctx.chartEditRef.current(editKey, { axisTitles: { value: text || null } })
    } else if (command === 'chart-switch-row-col') {
      const seriesSet = transposeChartSeries(ctx.selectedChart?.series ?? [], (n) =>
        t('appSeriesN', { n }),
      )
      if (!seriesSet) {
        ctx.setMessage(t('appNoCategoriesToSwitch'))
      } else {

        ctx.chartEditRef.current(editKey, {
          seriesSet:
            ctx.selectedChart?.currentType === 'combo'
              ? comboSeriesSetDefaults(seriesSet)
              : seriesSet,
        })
      }
    }
    return
  }
  if (command === 'chart-delete' || command === 'shape-delete') {
    if (ctx.selectedVisual) ctx.shapeEditRef.current(ctx.selectedVisual.id, { remove: true })
    return
  }

  const paint = /^shape-(fill|outline):(#[0-9A-Fa-f]{6}|none)$/.exec(command)
  if (paint) {
    const [, target, color] = paint as unknown as [string, 'fill' | 'outline', string]
    if (ctx.selectedVisual) {
      ctx.shapeEditRef.current(
        ctx.selectedVisual.id,
        target === 'fill' ? { fillColor: color } : { lineColor: color },
      )
    }
    return
  }

  const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
  switch (command) {
    case 'find':
      void runtime.univerAPI.executeCommand('ui.operation.open-find-dialog')
      return
    case 'dv-dropdown-open':
      openActiveDataValidationDropdown(runtime)
      return
    case 'scroll-to-active': {
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveCell()
      if (worksheet && active) worksheet.scrollToCell(active.getRow(), active.getColumn())
      return
    }
    case 'copy':
    case 'cut':
    case 'paste':

      void runtime.univerAPI.executeCommand(`univer.command.${command}`)
      return
    case 'paste-special:value':

      void runtime.univerAPI.executeCommand('sheet.command.paste-value')
      return
    case 'paste-special:formula':
      void runtime.univerAPI.executeCommand('sheet.command.paste-formula')
      return
    case 'paste-special:format':
      void runtime.univerAPI.executeCommand('sheet.command.paste-format')
      return
    case 'paste-special:col-width':
      void runtime.univerAPI.executeCommand('sheet.command.paste-col-width')
      return
    case 'paste-special:besides-border':
      void runtime.univerAPI.executeCommand('sheet.command.paste-besides-border')
      return
    case 'insert-sheet': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      if (!workbook) return
      if (ctx.lazyWorkbookRef.current) {
        const taken = workbook.getSheets().map((sheet) => sheet.getSheetName())
        void ctx.runOps([{ op: 'add_sheet', name: nextSheetName(taken) }], t('appSheetAdded'))
        return
      }
      if (workbookStructureLocked(ctx.lazyWorkbookRef.current)) {
        ctx.setMessage(t('appWorkbookStructureLocked'))
        return
      }
      try {
        workbook.insertSheet()
        ctx.setMessage(t('appSheetAdded'))
      } catch (error: unknown) {
        ctx.setMessage(error instanceof Error ? error.message : t('appSheetAddFailed'))
      }
      return
    }
    case 'format-painter':
    case 'format-painter:dblclick': {

      const action = applyFormatPainterClick(runtime, command === 'format-painter' ? 1 : 2)
      if (action === 'once') ctx.setMessage(t('appFormatCopied'))
      else if (action === 'lock') ctx.setMessage(t('appFormatPainterLocked'))
      return
    }
    case 'cf-open':

      void runtime.univerAPI.executeCommand('sheet.operation.open.conditional.formatting.panel', {
        value: 2,
      })
      return
    case 'dv-open':

      void runtime.univerAPI.executeCommand('data-validation.operation.open-validation-panel', {})
      return

    case 'sheet-protect':
    case 'sheet-unprotect': {
      const state = ctx.lazyWorkbookRef.current
      if (!state) {
        ctx.setMessage(t('appProtectionNeedsFile'))
        return
      }
      const sheetId = worksheet?.getSheetId()
      if (!sheetId || isSheetRemoved(state.editJournal, sheetId)) return
      if (command === 'sheet-protect') {
        ctx.setMessage(t('appProtectionNeedsIndexed'))
        return
      }
      void ctx.runOps(
        [{ op: 'protect_sheet', sheetId, protected: false }],
        t('appProtectionWillRemove'),
      )
      return
    }
    case 'workbook-protect': {
      const state = ctx.lazyWorkbookRef.current
      if (!state) {
        ctx.setMessage(t('appProtectionNeedsFile'))
        return
      }
      const file = state.file.workbookProtection
      const original = file?.lockStructure ?? false
      const current = state.editJournal.workbookProtection.desired ?? original

      if (file?.hasPassword) {
        ctx.setMessage(t('appWorkbookProtectedWithPassword'))
        return
      }
      recordWorkbookProtection(state.editJournal, !current, original)
      ctx.setPendingEdits(journalSize(state.editJournal))
      ctx.setMessage(
        !current ? t('appWorkbookProtectionWillWrite') : t('appWorkbookProtectionWillRemove'),
      )
      return
    }
    case 'outline-group:rows':
    case 'outline-group:cols':
    case 'outline-group:auto':
    case 'outline-ungroup:rows':
    case 'outline-ungroup:cols':
    case 'outline-ungroup:auto':
    case 'outline-hide-detail:rows':
    case 'outline-hide-detail:cols':
    case 'outline-show-detail:rows':
    case 'outline-show-detail:cols':
    case 'outline-clear': {
      const [action, axis = 'auto'] = command.slice('outline-'.length).split(':')
      handleOutline(
        ctx.dataToolsContext(),
        action as 'group' | 'ungroup' | 'hide-detail' | 'show-detail' | 'clear',
        axis as 'rows' | 'cols' | 'auto',
      )
      return
    }
    case 'outline-summary-below':
    case 'outline-summary-right': {
      const sheetId = worksheet?.getSheetId()
      const current = outlineSummarySettings(ctx.lazyWorkbookRef.current, sheetId)
      const below = command === 'outline-summary-below'
      const next = below ? !current.below : !current.right
      setOutlineSummary(ctx.dataToolsContext(), below ? { below: next } : { right: next })

      ctx.setMessage(
        `${next ? '✓' : '✗'} ${t(below ? 'appOutlineSummaryBelow' : 'appOutlineSummaryRight')}`,
      )
      return
    }
    case 'fill-down':
    case 'fill-right':
      void runtime.univerAPI.executeCommand(
        command === 'fill-down' ? 'sheet.command.copy-down' : 'sheet.command.copy-right',
      )
      return
    case 'fill-up':
    case 'fill-left': {

      const workbook = runtime.univerAPI.getActiveWorkbook()
      const active = workbook?.getActiveRange()
      if (!workbook || !worksheet || !active) return
      const up = command === 'fill-up'
      const { startRow, startColumn } = active.getRange()
      let { endRow, endColumn } = active.getRange()
      if (up && startRow === endRow) {
        if (endRow + 1 >= worksheet.getMaxRows()) return
        endRow += 1
      } else if (!up && startColumn === endColumn) {
        if (endColumn + 1 >= worksheet.getMaxColumns()) return
        endColumn += 1
      }
      void runtime.univerAPI.executeCommand('sheet.command.auto-fill', {
        unitId: workbook.getId(),
        subUnitId: worksheet.getSheetId(),
        sourceRange: {
          startRow: up ? endRow : startRow,
          endRow,
          startColumn: up ? startColumn : endColumn,
          endColumn,
        },
        targetRange: { startRow, endRow, startColumn, endColumn },
        applyType: 'COPY',
      })
      return
    }
    case 'clear-comments': {
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!worksheet || !active) return
      const { startRow, endRow, startColumn, endColumn } = active.getRange()
      const notes = worksheet
        .getNotes()
        .filter(
          (note) =>
            note.row >= startRow &&
            note.row <= endRow &&
            note.col >= startColumn &&
            note.col <= endColumn,
        )
      if (notes.length === 0) return
      const sheetId = worksheet.getSheetId()
      if (ctx.lazyWorkbookRef.current) {
        void ctx.runOps(
          notes.map((note) => ({
            op: 'set_note' as const,
            sheetId,
            address: formatAddress(note.row, note.col),
            text: null,
          })),
          null,
        )
        return
      }
      for (const note of notes) worksheet.getRange(note.row, note.col, 1, 1).deleteNote()
      return
    }
    case 'clear-hyperlinks': {
      const state = ctx.lazyWorkbookRef.current
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!state || !worksheet || !active) {
        ctx.setMessage(t('appLinksNeedFile'))
        return
      }
      const sheetId = worksheet.getSheetId()
      const { startRow, endRow, startColumn, endColumn } = active.getRange()
      if ((endRow - startRow + 1) * (endColumn - startColumn + 1) > 10_000) {
        ctx.setMessage(t('appClearLinksTooLarge'))
        return
      }
      const fileLinks = state.hyperlinkTargets.get(sheetId)
      const ops: WorkbookOperation[] = []
      for (let row = startRow; row <= endRow; row += 1) {
        for (let column = startColumn; column <= endColumn; column += 1) {
          const journaled = hyperlinkEditAt(state.editJournal, sheetId, row, column)
          const target = journaled === undefined ? fileLinks?.get(`${row}:${column}`) : journaled
          if (target) {
            ops.push({
              op: 'set_hyperlink',
              sheetId,
              address: formatAddress(row, column),
              target: null,
            })
          }
        }
      }
      if (ops.length === 0) return
      void ctx.runOps(ops, t('appLinkRemoved')).then(() => ctx.refreshSelectionFormatRef.current())
      return
    }
    case 'clear-contents':
      void runtime.univerAPI.executeCommand('sheet.command.clear-selection-content')
      return
    case 'clear-formats':
      void runtime.univerAPI.executeCommand('sheet.command.clear-selection-format')
      return
    case 'clear-all':
      void runtime.univerAPI.executeCommand('sheet.command.clear-selection-all')
      return
    case 'decimal-inc':
    case 'decimal-dec':

      stepSelectionDecimals(runtime, command === 'decimal-inc' ? 1 : -1)
      return
    case 'filter-toggle': {

      const lazy = ctx.lazyWorkbookRef.current
      const stillLoading = lazy !== null && !lazy.flags.preloadComplete
      void runtime.univerAPI.executeCommand('sheet.command.smart-toggle-filter').then((ok) => {
        if (ok !== false || stillLoading) return

        const state = ctx.lazyWorkbookRef.current
        const sheetId = worksheet?.getSheetId()
        if (state && sheetId) {
          const protection = effectiveSheetProtection(state, sheetId)
          if (!protection || (protection.protected && !protection.allow.autoFilter)) return
        }
        ctx.setMessage(t('appFilterToggleFailed'))
      })
      return
    }
    case 'autofit-row-height':
    case 'autofit-col-width': {
      if (!worksheet) return
      const selections = (worksheet.getSelection()?.getActiveRangeList() ?? []).map((range) =>
        range.getRange(),
      )
      if (selections.length === 0) return
      const ranges =
        command === 'autofit-row-height'
          ? fullRowSpans(selections, worksheet.getMaxColumns())
          : fullColumnSpans(selections, worksheet.getMaxRows())
      void runtime.univerAPI.executeCommand(
        command === 'autofit-row-height'
          ? SET_ROW_IS_AUTO_HEIGHT_COMMAND
          : 'sheet.command.set-col-auto-width',
        { ranges },
      )
      return
    }
    case 'refresh-all': {
      const error = handleRefreshAllPivots(ctx.pivotContext())
      if (error) ctx.setMessage(error)
      return
    }
    case 'error-checking': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      if (!workbook || !worksheet) return
      const lazyState = ctx.lazyWorkbookRef.current
      if (lazyState && !lazyState.flags.preloadComplete) {

        void runStreamedErrorCheck({
          runtime,
          lazyWorkbookRef: ctx.lazyWorkbookRef,
          setMessage: ctx.setMessage,
          refreshSelectionEcho: () => ctx.refreshSelectionFormatRef.current(),
        })
        return
      }
      const errors: { row: number; column: number; value: string }[] = []
      worksheet
        .getSheet()
        .getCellMatrix()
        .forValue((row, column, cell) => {
          const value = cell?.v
          if (typeof value === 'string' && ERROR_VALUE_PATTERN.test(value)) {
            errors.push({ row, column, value })
          }
          return undefined
        })
      if (errors.length === 0) {
        ctx.setMessage(t('appNoErrorsFound'))
        return
      }

      const active = workbook.getActiveRange()
      const afterActive = active ? active.getRow() * COLUMN_LIMIT + active.getColumn() : -1
      const next =
        errors.find((error) => error.row * COLUMN_LIMIT + error.column > afterActive) ?? errors[0]
      if (!next) return
      worksheet.getRange(next.row, next.column, 1, 1).activate()

      ctx.refreshSelectionFormatRef.current()
      void runtime.univerAPI.executeCommand('sheet.command.scroll-to-cell', {
        range: {
          startRow: next.row,
          endRow: next.row,
          startColumn: next.column,
          endColumn: next.column,
        },
      })
      ctx.setMessage(
        t('appErrorsFound', {
          count: errors.length,
          cell: formatAddress(next.row, next.column),
          value: next.value,
        }),
      )
      return
    }
    case 'filter-reapply':
      void runtime.univerAPI.executeCommand('sheet.command.re-calc-filter')
      return
    case 'filter-clear':
      void runtime.univerAPI.executeCommand('sheet.command.clear-filter-criteria')
      return
    case 'filter-advanced':
      if (!worksheet) return
      if (!worksheet.getFilter()) {

        void runtime.univerAPI
          .executeCommand('sheet.command.smart-toggle-filter')
          .then(() => openAdvancedFilterDialog(ctx.dataToolsContext()))
        return
      }
      openAdvancedFilterDialog(ctx.dataToolsContext())
      return
    case 'insert-symbol':
      ctx.setSymbolDialogOpen(true)
      return
    case 'insert-screenshot':
      ctx.setScreenshotDialogOpen(true)
      return
    case 'recommended-charts-open':
      ctx.openRecommendedCharts()
      return
    case 'insert-icons':
      ctx.setIconsDialogOpen(true)
      return
    case 'insert-equation':
      ctx.setEquationDialogOpen(true)
      return
    case 'import-csv':
      handleImportCsv(ctx.dataToolsContext())
      return
    case 'insert-checkbox': {

      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!active) {
        ctx.setMessage(t('appSelectCellFirst'))
        return
      }
      active.setDataValidation(runtime.univerAPI.newDataValidation().requireCheckbox().build())
      return
    }
    case 'comment-new':
    case 'comment-reply':
    case 'comment-delete':
    case 'comment-resolve':
    case 'comment-prev':
    case 'comment-next':
    case 'comments-pane-toggle':
    case 'note-pictures-pane-toggle':
    case 'note-show-all':
    case 'notes-convert':
      handleThreadedCommentCommand(ctx, command, (fallback) => handleRibbonCommand(ctx, fallback))
      return
    case 'note-insert-picture': {
      handleInsertNotePicture(ctx, runtime)
      return
    }
    case 'note-open': {

      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (
        worksheet &&
        active &&
        threadStore.get(worksheet.getSheetId(), active.getRow(), active.getColumn())
      ) {
        ctx.setMessage(t('appNoteCellHasThread'))
        return
      }

      void runtime.univerAPI.executeCommand('sheet.operation.add-note-popup')
      return
    }
    case 'note-delete': {
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (ctx.lazyWorkbookRef.current && worksheet && active) {
        void ctx.runOps(
          [
            {
              op: 'set_note',
              sheetId: worksheet.getSheetId(),
              address: formatAddress(active.getRow(), active.getColumn()),
              text: null,
            },
          ],
          null,
        )
        return
      }
      void runtime.univerAPI.executeCommand('sheet.command.delete-note')
      return
    }
    case 'note-prev':
    case 'note-next': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      const sheet = workbook?.getActiveSheet()
      const active = workbook?.getActiveRange()
      if (!sheet || !active) return
      const notes = [...sheet.getNotes()].sort((a, b) => a.row - b.row || a.col - b.col)
      if (notes.length === 0) {
        ctx.setMessage(t('appNoNotesOnSheet'))
        return
      }
      const row = active.getRow()
      const column = active.getColumn()

      const target =
        command === 'note-next'
          ? (notes.find((note) => note.row > row || (note.row === row && note.col > column)) ??
            notes[0])
          : ([...notes]
              .reverse()
              .find((note) => note.row < row || (note.row === row && note.col < column)) ??
            notes[notes.length - 1])
      if (!target) return
      sheet.getRange(target.row, target.col, 1, 1).activate()
      void revealCellBelowFreeze(sheet, target.row, target.col)
      void runtime.univerAPI.executeCommand('sheet.operation.add-note-popup')
      return
    }
    case 'note-show-toggle':

      void runtime.univerAPI.executeCommand('sheet.command.toggle-note-popup')
      return
    case 'zoom-in':
    case 'zoom-out':
    case 'zoom-reset': {
      if (!worksheet) return
      const percent =
        command === 'zoom-reset'
          ? 100
          : stepZoomPercent(Math.round(worksheet.getZoom() * 100), command === 'zoom-in' ? 1 : -1)
      worksheet.zoom(percent / 100)
      ctx.setMessage(t('appZoom', { percent }))
      return
    }
    case 'zoom-to-selection': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      const selection = workbook?.getActiveRange()?.getRange()
      if (!workbook || !worksheet || !selection) {
        ctx.setMessage(t('appSelectCellFirst'))
        return
      }
      const render = runtime.univer
        .__getInjector()
        .get(IRenderManagerService)
        .getRenderById(workbook.getId())
      const skeleton = render?.with(SheetSkeletonManagerService).getCurrentSkeleton()
      if (!render || !skeleton) return
      const rows = skeleton.rowHeightAccumulation
      const columns = skeleton.columnWidthAccumulation

      const top = selection.startRow > 0 ? (rows[selection.startRow - 1] ?? 0) : 0
      const bottom = rows[Math.min(selection.endRow, rows.length - 1)] ?? 0
      const left = selection.startColumn > 0 ? (columns[selection.startColumn - 1] ?? 0) : 0
      const right = columns[Math.min(selection.endColumn, columns.length - 1)] ?? 0
      const viewWidth = render.engine.width - skeleton.rowHeaderWidthAndMarginLeft
      const viewHeight = render.engine.height - skeleton.columnHeaderHeightAndMarginTop
      if (right <= left || bottom <= top || viewWidth <= 0 || viewHeight <= 0) return
      const ratio = clampZoomRatio(
        Math.min(viewWidth / (right - left), viewHeight / (bottom - top)),
      )

      void runtime.univerAPI
        .executeCommand('sheet.command.set-zoom-ratio', {
          unitId: workbook.getId(),
          subUnitId: worksheet.getSheetId(),
          zoomRatio: Number(ratio.toFixed(2)),
        })
        .then(() =>
          runtime.univerAPI.executeCommand('sheet.command.scroll-to-cell', {
            range: selection,
            forceTop: true,
            forceLeft: true,
          }),
        )
      ctx.setMessage(t('appZoom', { percent: Math.round(ratio * 100) }))
      return
    }
    case 'toggle-headings': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      if (!workbook || !worksheet) return
      const sheetId = worksheet.getSheetId()
      const config = worksheet.getSheet().getConfig()
      const nextHidden = config.rowHeader.hidden !== BooleanNumber.TRUE

      config.rowHeader.hidden = nextHidden ? BooleanNumber.TRUE : BooleanNumber.FALSE
      config.columnHeader.hidden = nextHidden ? BooleanNumber.TRUE : BooleanNumber.FALSE
      const unitId = workbook.getId()

      const render = runtime.univer.__getInjector().get(IRenderManagerService).getRenderById(unitId)
      const scene = render?.scene
      const skeleton = render?.with(SheetSkeletonManagerService).getCurrentSkeleton()
      const viewMain = scene?.getViewport(SHEET_VIEWPORT_KEY.VIEW_MAIN)
      const viewColumnRight = scene?.getViewport(SHEET_VIEWPORT_KEY.VIEW_COLUMN_RIGHT)
      const nextWidth = nextHidden ? 0 : DEFAULT_ROW_HEADER_WIDTH
      const shift = skeleton ? nextWidth - skeleton.rowHeaderWidth : 0
      const mainLeft = (viewMain?.left ?? 0) + shift
      const columnRightLeft = (viewColumnRight?.left ?? 0) + shift
      void Promise.all([
        runtime.univerAPI.executeCommand('sheet.command.set-row-header-width', {
          unitId,
          subUnitId: sheetId,
          size: nextWidth,
        }),
        runtime.univerAPI.executeCommand('sheet.command.set-col-header-height', {
          unitId,
          subUnitId: sheetId,
          size: nextHidden ? 0 : DEFAULT_COLUMN_HEADER_HEIGHT,
        }),
      ]).then(() => {
        if (!viewMain || viewMain.left === mainLeft) return
        viewMain.left = mainLeft
        viewColumnRight?.setViewportSize({ left: columnRightLeft })
        scene?.makeDirty(true)
      })
      const state = ctx.lazyWorkbookRef.current
      if (state && !isSheetRemoved(state.editJournal, sheetId)) {
        recordPageSetup(state.editJournal, sheetId, { showHeadings: !nextHidden })
        ctx.setPendingEdits(journalSize(state.editJournal))
      }
      ctx.setMessage(t(nextHidden ? 'appHeadingsHidden' : 'appHeadingsShown'))
      return
    }
    case 'freeze-top-row':
      if (!worksheet) return
      if (ctx.lazyWorkbookRef.current) {
        void ctx.runOps(
          [{ op: 'set_freeze', sheetId: worksheet.getSheetId(), rows: 1, columns: 0 }],
          t('appTopRowFrozen'),
        )
        return
      }

      worksheet.setFreeze({ startRow: 1, startColumn: -1, xSplit: 0, ySplit: 1 })
      ctx.setMessage(t('appTopRowFrozen'))
      return
    case 'freeze-first-col':
      if (!worksheet) return
      if (ctx.lazyWorkbookRef.current) {
        void ctx.runOps(
          [{ op: 'set_freeze', sheetId: worksheet.getSheetId(), rows: 0, columns: 1 }],
          t('appFirstColFrozen'),
        )
        return
      }
      worksheet.setFreeze({ startRow: -1, startColumn: 1, xSplit: 1, ySplit: 0 })
      ctx.setMessage(t('appFirstColFrozen'))
      return
    case 'replace':

      if (ctx.lazyWorkbookRef.current && !ctx.lazyWorkbookRef.current.flags.preloadComplete) {
        ctx.setMessage(t('appReplaceNeedsFullLoad'))
        return
      }
      void runtime.univerAPI.executeCommand('ui.operation.open-replace-dialog')
      return
    case 'toggle-gridlines': {
      if (!worksheet) return
      const nextHidden = !worksheet.hasHiddenGridLines()
      worksheet.setHiddenGridlines(nextHidden)

      const state = ctx.lazyWorkbookRef.current
      const sheetId = worksheet.getSheetId()
      if (state && !isSheetRemoved(state.editJournal, sheetId)) {
        ctx.setMessage(nextHidden ? t('appGridlinesHiddenSave') : t('appGridlinesShownSave'))
      } else {
        ctx.setMessage(nextHidden ? t('appGridlinesHidden') : t('appGridlinesShown'))
      }
      return
    }
    case 'toggle-show-formulas': {

      const sheetId = worksheet?.getSheetId()
      if (!sheetId) return
      const state = ctx.lazyWorkbookRef.current
      const sheets = formulaViewSheets(state)
      const next = !sheets.has(sheetId)
      if (next) sheets.add(sheetId)
      else sheets.delete(sheetId)
      applyShowFormulasView(runtime, state, sheetId)
      if (state && !isSheetRemoved(state.editJournal, sheetId)) {
        recordPageSetup(state.editJournal, sheetId, { showFormulas: next })
        ctx.setPendingEdits(journalSize(state.editJournal))
      }
      ctx.setMessage(next ? t('appShowingFormulas') : t('appShowingValues'))
      return
    }
    case 'toggle-right-to-left': {

      if (!worksheet) return
      const next = !sheetIsRightToLeft(worksheet)
      void applyRightToLeftView(runtime, next).then(
        (ok) => {
          if (!ok) ctx.setMessage(t('appCommandFailed'))
        },
        () => ctx.setMessage(t('appCommandFailed')),
      )
      return
    }
    case 'trace-precedents':
    case 'trace-dependents': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      const active = workbook?.getActiveRange()
      if (!workbook || !worksheet || !active) {
        ctx.setMessage(t('appSelectCellFirst'))
        return
      }
      const row = active.getRow()
      const column = active.getColumn()
      const idPrefix = `trace-${ctx.traceArrowsRef.current.nextId}`
      ctx.traceArrowsRef.current.nextId += 1
      if (command === 'trace-precedents') {
        const formula = worksheet.getRange(row, column).getFormula()
        if (!formula) {
          ctx.setMessage(t('appTraceNoFormula'))
          return
        }
        const result = collectPrecedents(formula, worksheet.getSheetName(), {
          lastRow: worksheet.getLastRow(),
          lastColumn: worksheet.getLastColumn(),
          maxRows: worksheet.getMaxRows(),
          maxColumns: worksheet.getMaxColumns(),
        })
        if (result.areas.length === 0 && result.offSheet === 0) {
          ctx.setMessage(t('appTraceNoRefs'))
          return
        }
        ctx.traceArrowsRef.current.disposables.push(
          ...installTraceArrows(
            runtime,
            worksheet,
            result.areas.map((area) => ({
              from: { row: area.startRow, column: area.startColumn },
              to: { row, column },
            })),
            result.areas,
            idPrefix,
          ),
        )
        ctx.setMessage(
          t('appTracedPrecedents', { count: result.areas.length }) +
            (result.offSheet > 0
              ? ` ${t('appTraceOffSheetRefs', { count: result.offSheet })}`
              : ''),
        )
        return
      }
      const result = collectDependents(workbook.getSnapshot(), worksheet.getSheetName(), {
        row,
        column,
      })
      const loadedNote =
        ctx.lazyWorkbookRef.current && !ctx.lazyWorkbookRef.current.flags.preloadComplete
          ? t('appLoadedRegionOnly')
          : ''
      if (result.cells.length === 0 && result.offSheet === 0) {
        ctx.setMessage(t('appTraceNoDependents', { note: loadedNote }))
        return
      }
      ctx.traceArrowsRef.current.disposables.push(
        ...installTraceArrows(
          runtime,
          worksheet,
          result.cells.map((cell) => ({ from: { row, column }, to: cell })),
          [],
          idPrefix,
        ),
      )
      ctx.setMessage(
        t('appTracedDependents', { count: result.cells.length, note: loadedNote }) +
          (result.offSheet > 0 ? ` ${t('appTraceOffSheetDeps', { count: result.offSheet })}` : ''),
      )
      return
    }
    case 'remove-arrows': {
      const traced = ctx.traceArrowsRef.current.disposables
      ctx.traceArrowsRef.current.disposables = []
      for (const disposable of traced) {
        try {
          disposable.dispose()
        } catch {

        }
      }
      ctx.setMessage(traced.length > 0 ? t('appTraceArrowsRemoved') : t('appNoTraceArrows'))
      return
    }
    case 'workbook-statistics': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      if (!workbook) return
      const snapshot = workbook.getSnapshot()
      let cells = 0
      let formulas = 0
      for (const sheet of Object.values(snapshot.sheets)) {
        for (const row of Object.values(sheet.cellData ?? {})) {
          for (const cell of Object.values(row ?? {}) as (ICellData | null | undefined)[]) {
            if (!cell) continue
            if (cell.v !== undefined && cell.v !== null && cell.v !== '') cells += 1
            if (typeof cell.f === 'string' && cell.f.length > 0) formulas += 1
          }
        }
      }
      const sheetCount = Object.keys(snapshot.sheets).length
      const loadedNote =
        ctx.lazyWorkbookRef.current && !ctx.lazyWorkbookRef.current.flags.preloadComplete
          ? t('appLoadedRegionOnly')
          : ''
      ctx.setMessage(
        t('appWorkbookStats', {
          sheets: sheetCount,
          cells: cells.toLocaleString(),
          formulas: formulas.toLocaleString(),
          note: loadedNote,
        }),
      )
      return
    }
    case 'freeze-here': {
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (worksheet && active && ctx.lazyWorkbookRef.current) {
        void ctx.runOps(
          [
            {
              op: 'set_freeze',
              sheetId: worksheet.getSheetId(),
              rows: active.getRow(),
              columns: active.getColumn(),
            },
          ],
          t('appFrozenAtSelection'),
        )
        return
      }
      if (worksheet && active) {
        const rows = active.getRow()
        const columns = active.getColumn()
        worksheet.setFreeze({
          startRow: rows > 0 ? rows : -1,
          startColumn: columns > 0 ? columns : -1,
          xSplit: columns,
          ySplit: rows,
        })
        ctx.setMessage(t('appFrozenAtSelection'))
      }
      return
    }
    case 'unfreeze':
      if (!worksheet) return
      if (ctx.lazyWorkbookRef.current) {
        void ctx.runOps(
          [{ op: 'set_freeze', sheetId: worksheet.getSheetId(), rows: 0, columns: 0 }],
          null,
        )
        return
      }
      worksheet.cancelFreeze()
      return
    case 'insert-cells':
    case 'delete-cells': {
      if (!worksheet) {
        ctx.setMessage(t('appSelectCellFirst'))
        return
      }
      requestCellsAction(
        runtime,
        command === 'insert-cells' ? 'insert' : 'delete',
        ctx.openCellsDialog,
      )
      return
    }
    case 'insert-row-here':
    case 'delete-row-here':
    case 'insert-col-here':
    case 'delete-col-here': {
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!worksheet || !active) {
        ctx.setMessage(t('appSelectCellFirst'))
        return
      }
      if (ctx.lazyWorkbookRef.current) {
        const sheetId = worksheet.getSheetId()
        const row = active.getRow() + 1
        const column = columnLabel(active.getColumn())
        const op: WorkbookOperation =
          command === 'insert-row-here'
            ? { op: 'insert_rows', sheetId, row, count: 1 }
            : command === 'delete-row-here'
              ? { op: 'delete_rows', sheetId, row, count: 1 }
              : command === 'insert-col-here'
                ? { op: 'insert_cols', sheetId, column, count: 1 }
                : { op: 'delete_cols', sheetId, column, count: 1 }
        void ctx.runOps([op], null)
        return
      }
      try {

        if (command === 'insert-row-here') worksheet.insertRowsBefore(active.getRow(), 1)
        else if (command === 'delete-row-here') worksheet.deleteRows(active.getRow(), 1)
        else if (command === 'insert-col-here') worksheet.insertColumnsBefore(active.getColumn(), 1)
        else worksheet.deleteColumns(active.getColumn(), 1)
      } catch {

      }
      return
    }
    default:
      break
  }
  if (command.startsWith('format-as-table:')) {
    const style = command.slice('format-as-table:'.length)
    const tableContext = ctx.tableDesignContext()
    if (selectedTableEcho(tableContext)) {
      handleTableDesignCommand(tableContext, `table-style:${style}`)
    } else {
      handleFormatAsTable(ctx.dataToolsContext(), style)
    }
    return
  }
  if (command.startsWith('use-in-formula:')) {

    const workbook = runtime.univerAPI.getActiveWorkbook()
    const active = workbook?.getActiveRange()
    if (!workbook || !worksheet || !active) {
      ctx.setMessage(t('appSelectCellFirst'))
      return
    }
    const cell = worksheet.getRange(active.getRow(), active.getColumn(), 1, 1)
    const value = cell.getValue()
    if (cell.getFormula() || (value != null && value !== '')) {
      ctx.setMessage(t('appUseInFormulaNeedsEmptyCell'))
      return
    }

    const error = handleApplyFormula(
      ctx.dataToolsContext(),
      `=${command.slice('use-in-formula:'.length)}`,
    )
    if (error) ctx.setMessage(error)
    return
  }
  if (command === 'create-names:top' || command === 'create-names:left') {
    handleCreateNamesFromSelection(
      ctx.dataToolsContext(),
      command === 'create-names:top' ? 'top' : 'left',
    )
    return
  }
  if (command.startsWith('cell-style:')) {
    const presets = CELL_STYLE_PRESETS[command.slice('cell-style:'.length)]
    const range = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
    if (!presets || !range) {
      ctx.setMessage(t('appSelectCellsFirst'))
      return
    }
    for (const patch of presets) applyFormatPatchToRange(range, patch)
    ctx.setMessage(t('appCellStyleApplied'))
    return
  }
  if (command.startsWith('insert-chart:')) {
    void handleInsertChart(ctx.visualContext(), command.slice('insert-chart:'.length))
    return
  }
  if (command.startsWith('insert-pivot-chart:')) {
    void handleInsertPivotChart(ctx.visualContext(), command.slice('insert-pivot-chart:'.length))
    return
  }
  if (command === 'slicer-open') {
    handleOpenSlicerPicker(ctx.pivotContext())
    return
  }
  if (command === 'timeline-open') {
    handleOpenTimelinePicker(ctx.pivotContext())
    return
  }
  if (command.startsWith('insert-shape:')) {

    startShapeDraw(ctx.visualContext(), command.slice('insert-shape:'.length))
    return
  }
  if (command === 'insert-textbox') {
    handleInsertShape(ctx.visualContext(), 'rect', true)
    return
  }
  if (command === 'insert-picture') {
    handleInsertPicture(ctx.visualContext())
    return
  }
  if (command === 'format-as-table') {
    const existing = selectedTableEcho(ctx.tableDesignContext())
    if (existing) ctx.setMessage(t('appTableAlreadyInTable', { name: existing.name }))
    else handleFormatAsTable(ctx.dataToolsContext(), 'TableStyleMedium2')
    return
  }
  if (command.startsWith('page-layout:')) {
    ctx.handlePageLayoutCommand(command.slice('page-layout:'.length))
    return
  }
  if (command === 'export-pdf') {
    void ctx.handleExportPdf()
    return
  }
  if (command.startsWith('row-height:') || command.startsWith('col-width:')) {
    const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
    if (!worksheet || !active) {
      ctx.setMessage(t('appSelectCellFirst'))
      return
    }
    const isRow = command.startsWith('row-height:')
    const value = Number(command.slice(command.indexOf(':') + 1))

    if (!Number.isFinite(value) || value < 0 || value > (isRow ? 409.5 : 255)) return
    const area = active.getRange()
    if (isRow) {
      worksheet.setRowHeightsForced(
        area.startRow,
        area.endRow - area.startRow + 1,
        Math.round((value * 96) / 72),
      )
    } else {
      worksheet.setColumnWidths(
        area.startColumn,
        area.endColumn - area.startColumn + 1,
        Math.round(characterWidthToPixels(value)),
      )
    }
    return
  }
  if (command.startsWith('zoom:')) {
    const raw = Number(command.slice('zoom:'.length))
    if (worksheet && Number.isFinite(raw)) {
      const percent = clampZoomPercent(raw)
      worksheet.zoom(percent / 100)
      ctx.setMessage(t('appZoom', { percent }))
    }
    return
  }

  if (command.startsWith('page-row:') || command.startsWith('page-col:')) {
    const horizontal = command.startsWith('page-col:')
    const direction = command.endsWith(':-1') ? -1 : 1
    const workbook = runtime.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    const active = workbook?.getActiveRange()
    if (!workbook || !sheet || !active) return

    const editing = workbook as unknown as { isCellEditing?(): boolean }
    if (editing.isCellEditing?.()) return
    let visible: {
      startRow: number
      endRow: number
      startColumn: number
      endColumn: number
    } | null = null
    try {
      visible = sheet.getVisibleRange()
    } catch {

    }
    if (!visible) return
    const page = horizontal
      ? Math.max(1, visible.endColumn - visible.startColumn)
      : Math.max(1, visible.endRow - visible.startRow)
    const maxRow = sheet.getMaxRows() - 1
    const maxColumn = sheet.getMaxColumns() - 1
    const clamp = (value: number, max: number): number => Math.min(max, Math.max(0, value))
    const row = horizontal ? active.getRow() : clamp(active.getRow() + direction * page, maxRow)
    const column = horizontal
      ? clamp(active.getColumn() + direction * page, maxColumn)
      : active.getColumn()

    const rtl = sheet.getSheet().getConfig().rightToLeft === BooleanNumber.TRUE
    const anchor = getScrollAnchor(workbook, sheet) ?? {
      row: visible.startRow,
      column: rtl ? visible.endColumn : visible.startColumn,
    }

    const anchorColumn =
      rtl && horizontal ? Math.max(anchor.column, visible.endColumn) : anchor.column
    const viewRow = horizontal ? anchor.row : clamp(anchor.row + direction * page, maxRow)
    const viewColumn = horizontal
      ? clamp(anchorColumn + direction * page, maxColumn)
      : anchor.column
    workbook.setActiveRange(sheet.getRange(row, column))
    sheet.scrollToCell(viewRow, viewColumn)
    return
  }
  const range = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
  if (!range) {
    ctx.setMessage(t('appSelectRangeFirst'))
    return
  }
  const { name, argument, extra } = parseStyleCommand(command)

  const recordFullHeightColumnStyle = (delta: WorkbookStyleEdit, undoTopBefore: unknown): void => {
    const state = ctx.lazyWorkbookRef.current
    const sheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
    const sheetId = sheet?.getSheetId()
    if (!state || !sheet || !sheetId || isSheetRemoved(state.editJournal, sheetId)) return
    if (range.getRow() !== 0 || range.getHeight() < sheet.getMaxRows()) return
    const op = {
      kind: 'set-col-style' as const,
      start: range.getColumn(),
      end: range.getColumn() + range.getWidth() - 1,
      style: delta,
    }
    recordStructuralOp(state.editJournal, sheetId, op)
    ctx.setPendingEdits(journalSize(state.editJournal))

    attachVisualUndoToLastStep(
      runtime,
      {
        undo: () => {
          removeStructuralOp(state.editJournal, sheetId, op)
          ctx.setPendingEdits(journalSize(state.editJournal))
        },
        redo: () => {
          recordStructuralOp(state.editJournal, sheetId, op)
          ctx.setPendingEdits(journalSize(state.editJournal))
        },
      },
      undoTopBefore,
    )
  }
  try {
    const style = selectionStyle(range)
    switch (name) {
      case 'bold':

        if (!argument && cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(SetInlineFormatBoldCommand.id)
          break
        }
        range.setFontWeight(
          argument
            ? argument === 'on'
              ? 'bold'
              : null
            : style.bl === BooleanNumber.TRUE
              ? null
              : 'bold',
        )
        break
      case 'italic':
        if (!argument && cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(SetInlineFormatItalicCommand.id)
          break
        }
        range.setFontStyle(
          argument
            ? argument === 'on'
              ? 'italic'
              : null
            : style.it === BooleanNumber.TRUE
              ? null
              : 'italic',
        )
        break
      case 'underline': {
        if (!argument && cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(SetInlineFormatUnderlineCommand.id)
          break
        }
        if (argument === 'double') {

          const current = style.ul as { s?: number; t?: number } | undefined
          const isDouble = current?.s === BooleanNumber.TRUE && current.t === 10
          range.setValue({
            s: { ul: isDouble ? null : { s: BooleanNumber.TRUE, t: 10 } },
          } as unknown as ICellData)
          break
        }
        range.setFontLine(
          argument
            ? argument === 'on'
              ? 'underline'
              : null
            : style.ul?.s === BooleanNumber.TRUE
              ? null
              : 'underline',
        )
        break
      }
      case 'superscript':
      case 'subscript': {

        if (cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(
            name === 'superscript'
              ? SetInlineFormatSuperscriptCommand.id
              : SetInlineFormatSubscriptCommand.id,
          )
          break
        }

        const offset =
          name === 'superscript' ? BaselineOffset.SUPERSCRIPT : BaselineOffset.SUBSCRIPT
        range.setValue({
          s: { va: style.va === offset ? null : offset },
        } as unknown as ICellData)
        break
      }
      case 'strike':
        if (!argument && cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(SetInlineFormatStrikethroughCommand.id)
          break
        }
        range.setFontLine(
          argument
            ? argument === 'on'
              ? 'line-through'
              : null
            : style.st?.s === BooleanNumber.TRUE
              ? null
              : 'line-through',
        )
        break
      case 'align':

        if (argument === 'justify' || argument === 'distributed') {
          range.setValue({
            s: { ht: argument === 'justify' ? 4 : 6 },
          } as unknown as ICellData)
        } else {
          range.setHorizontalAlignment(
            argument === 'right' ? 'normal' : (argument as 'left' | 'center'),
          )
        }
        break
      case 'valign':
        range.setVerticalAlignment(argument as 'top' | 'middle' | 'bottom')
        break
      case 'wrap':

        range.setWrap(argument ? argument === 'on' : style.tb !== WrapStrategy.WRAP)
        break
      case 'indent': {

        const steps = Number(argument)
        if (!Number.isInteger(steps) || steps < 0 || steps > 250) return
        range.setValue({
          s: { pd: steps === 0 ? null : { l: steps * INDENT_STEP_PX } },
        } as unknown as ICellData)
        break
      }
      case 'indent-step': {

        const delta = Number(argument)
        if (!worksheet || (delta !== 1 && delta !== -1)) return
        const rows = range.getHeight()
        const columns = range.getWidth()
        if (rows * columns > 10_000) {
          ctx.setMessage(t('appClearLinksTooLarge'))
          return
        }
        const top = range.getRow()
        const left = range.getColumn()
        const matrix = Array.from({ length: rows }, (_, r) =>
          Array.from({ length: columns }, (_, c) => {
            const current = indentStepsOf(
              worksheet.getRange(top + r, left + c, 1, 1).getCellStyleData() ?? {},
            )
            const steps = Math.min(250, Math.max(0, current + delta))
            return { s: { pd: steps === 0 ? null : { l: steps * INDENT_STEP_PX } } }
          }),
        )
        range.setValues(matrix as unknown as ICellData[][])
        break
      }
      case 'cellprot': {

        const state = ctx.lazyWorkbookRef.current
        if (!state) {
          ctx.setMessage(t('appSettingNeedsFile'))
          return
        }
        const sheetId = worksheet?.getSheetId()
        if (!sheetId || isSheetRemoved(state.editJournal, sheetId)) return
        if (range.getHeight() * range.getWidth() > 10_000) {
          ctx.setMessage(t('appTooManyCellsForSetting'))
          return
        }
        const delta: WorkbookStyleEdit = {}
        if (argument === 'locked-on') delta.protectionLocked = true
        else if (argument === 'locked-off') delta.protectionLocked = false
        if (extra === 'hidden-on') delta.protectionHidden = true
        else if (extra === 'hidden-off') delta.protectionHidden = false
        if (Object.keys(delta).length === 0) return
        const protection = effectiveSheetProtection(state, sheetId)
        if (protection?.protected && !protection.allow.formatCells) {
          ctx.setMessage(t('appProtectedSheetCommandBlocked'))
          return
        }
        const sheet = worksheet?.getSheet()
        const flags = {
          ...(delta.protectionLocked === undefined
            ? {}
            : { [CELL_LOCKED_KEY]: delta.protectionLocked }),
          ...(delta.protectionHidden === undefined
            ? {}
            : { [CELL_HIDDEN_KEY]: delta.protectionHidden }),
        }
        const customs: ICellData[][] = []
        for (let row = range.getRow(); row < range.getRow() + range.getHeight(); row += 1) {
          const line: ICellData[] = []
          for (
            let column = range.getColumn();
            column < range.getColumn() + range.getWidth();
            column += 1
          ) {
            recordNeutralStyleEdit(state.editJournal, sheetId, row, column, delta)
            line.push({ custom: { ...sheet?.getCellRaw(row, column)?.custom, ...flags } })
          }
          customs.push(line)
        }

        range.setValues(customs)
        ctx.setPendingEdits(journalSize(state.editJournal))
        ctx.setMessage(t('appProtectionFlagsRecorded'))
        return
      }
      case 'merge': {
        const sheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()

        if (ctx.lazyWorkbookRef.current && sheet && argument !== 'across') {
          const sheetId = sheet.getSheetId()
          const top = range.getRow()
          const left = range.getColumn()
          const bottom = top + range.getHeight() - 1
          const right = left + range.getWidth() - 1
          const a1 = `${columnLabel(left)}${top + 1}:${columnLabel(right)}${bottom + 1}`
          const ops: WorkbookOperation[] =
            argument === 'unmerge'
              ? [{ op: 'unmerge_cells', sheetId, range: a1 }]
              : [{ op: 'merge_cells', sheetId, range: a1 }]
          if (argument === 'center') {

            ops.push({
              op: 'format_range',
              sheetId,
              range: `${columnLabel(left)}${top + 1}`,
              format: { horizontalAlign: 'center' },
            })
          }

          void ctx.runOps(ops, t('appAppliedToSelection'))
          return
        }
        if (argument === 'unmerge') {
          range.breakApart()
        } else if (argument === 'across') {
          range.mergeAcross()
        } else {
          range.merge()
          if (argument === 'center') range.setHorizontalAlignment('center')
        }
        break
      }
      case 'format':
        range.setNumberFormat(argument)
        break
      case 'font-family': {
        if (cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(SetInlineFormatFontFamilyCommand.id, {
            value: argument,
          })
          break
        }
        const undoTopBefore = topUndoElement(runtime)
        range.setFontFamily(argument)
        if (argument.length > 0 && argument.length <= 128) {
          recordFullHeightColumnStyle({ fontFamily: argument }, undoTopBefore)
        }
        break
      }
      case 'font-size':
      case 'font-size-step': {
        const sizePt =
          name === 'font-size-step'
            ? stepFontSize(range.getFontSize() ?? 11, argument === '-1' ? -1 : 1)
            : Number(argument)
        if (cellEditorHoldsText(runtime)) {
          if (Number.isFinite(sizePt) && sizePt > 0 && sizePt <= 409) {
            void runtime.univerAPI.executeCommand(SetInlineFormatFontSizeCommand.id, {
              value: sizePt,
            })
          }
          break
        }
        const undoTopBefore = topUndoElement(runtime)
        range.setFontSize(sizePt)
        if (Number.isFinite(sizePt) && sizePt > 0 && sizePt <= 409) {
          recordFullHeightColumnStyle({ fontSize: sizePt }, undoTopBefore)
        }
        break
      }
      case 'fill': {
        const undoTopBefore = topUndoElement(runtime)
        if (argument === 'none') {

          const workbook = runtime.univerAPI.getActiveWorkbook()
          if (!workbook || !worksheet) return
          runtime.univerAPI.syncExecuteCommand('sheet.command.set-style', {
            unitId: workbook.getId(),
            subUnitId: worksheet.getSheetId(),
            range: range.getRange(),
            style: { type: 'bg', value: { ...NO_FILL_STYLE } },
          })
          recordFullHeightColumnStyle({ fillColor: null }, undoTopBefore)
        } else {
          range.setBackground(argument)
          const fillColor = normalizeHexColor(argument)
          if (fillColor) recordFullHeightColumnStyle({ fillColor }, undoTopBefore)
        }
        break
      }
      case 'font-color':

        if (cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(SetInlineFormatTextColorCommand.id, {
            value: argument === 'auto' ? null : argument,
          })
          break
        }

        range.setFontColor((argument === 'auto' ? null : argument) as unknown as string)
        break
      case 'sort': {
        if (range.getHeight() < 2) {
          ctx.setMessage(t('appSortSelectRows'))
          return
        }

        ctx.setMessage(argument === 'asc' ? t('appSortedAsc') : t('appSortedDesc'))
        range.sort({ column: 0, ascending: argument === 'asc' })
        return
      }
      case 'autofn': {
        if (!worksheet) return
        if (range.getHeight() < 2) {
          ctx.setMessage(t('appAutofnSelectCells', { fn: argument }))
          return
        }
        const startRow = range.getRow()
        const startColumn = range.getColumn()
        const lastRow = startRow + range.getHeight() - 1

        const state = ctx.lazyWorkbookRef.current
        if (state && !state.flags.preloadComplete) {
          const sheetId = worksheet.getSheetId()
          const sheet = state.file.sheets.find((candidate) => candidate.id === sheetId)
          const loaded = state.loadedRanges.get(sheetId)
          const targetInData = sheet !== undefined && lastRow + 1 < sheet.rowCount
          const targetLoaded =
            loaded !== undefined && lastRow + 1 >= loaded.startRow && lastRow + 1 <= loaded.endRow
          if (targetInData && !targetLoaded) {
            ctx.setMessage(t('appRowBelowStreaming'))
            return
          }
        }
        for (let column = startColumn; column < startColumn + range.getWidth(); column += 1) {
          const letter = columnLabel(column)
          worksheet
            .getRange(lastRow + 1, column)
            .setFormula(`=${argument}(${letter}${startRow + 1}:${letter}${lastRow + 1})`)
        }
        ctx.setMessage(t('appAutofnInserted', { fn: argument }))
        return
      }
      case 'merge-workbooks': {
        const runtime = ctx.univerRef.current
        if (!runtime) return
        void mergeWorkbooksIntoCurrent({
          runtime,
          lazyWorkbookRef: ctx.lazyWorkbookRef,
          setMessage: ctx.setMessage,
        })
        return
      }
      case 'insert-now': {

        if (!worksheet) return
        const now = new Date()
        const localAsUtc = Date.UTC(
          now.getFullYear(),
          now.getMonth(),
          now.getDate(),
          now.getHours(),
          now.getMinutes(),
          now.getSeconds(),
        )
        const serial = (localAsUtc - Date.UTC(1899, 11, 30)) / 86400000
        const primary = ctx.univerRef.current?.univerAPI
          .getActiveWorkbook()
          ?.getActiveSheet()
          ?.getSelection()
          ?.getCurrentCell()
        const cell = worksheet.getRange(
          primary?.actualRow ?? range.getRow(),
          primary?.actualColumn ?? range.getColumn(),
        )
        if (argument === 'time') {
          cell.setValue(serial - Math.floor(serial))
          cell.setNumberFormat('h:mm')
        } else {

          const dayShift = ctx.lazyWorkbookRef.current?.file.date1904 === true ? 1462 : 0
          cell.setValue(Math.floor(serial) - dayShift)
          cell.setNumberFormat('yyyy/m/d')
        }
        return
      }
      case 'copy-above': {

        if (!worksheet) return
        const active = runtime.univerAPI.getActiveWorkbook()?.getActiveCell()
        const row = active?.getRow() ?? range.getRow()
        const column = active?.getColumn() ?? range.getColumn()
        if (row <= 0) return
        const above = worksheet.getRange(row - 1, column).getCellData()
        const target = worksheet.getRange(row, column)
        if (argument === 'formula') {
          const formula = above?.f
          if (typeof formula === 'string' && formula.length > 0) target.setValue({ f: formula })
          else if (above?.v !== undefined && above.v !== null) target.setValue(above.v)
        } else if (above?.v !== undefined && above.v !== null) {
          target.setValue(above.v)
        }
        return
      }
      case 'sort-custom': {

        if (!worksheet) return
        if (range.getHeight() < 2) {
          ctx.setMessage(t('appSortSelectRows'))
          return
        }
        const orderRules = extra.split(',').flatMap((token) => {
          const parsed = /^([0-9]+)([ad])$/.exec(token)
          if (!parsed?.[1]) return []
          return [{ type: parsed[2] === 'd' ? 'desc' : 'asc', colIndex: Number(parsed[1]) }]
        })
        if (orderRules.length === 0) return
        ctx.setMessage(t('appSortedCustom'))
        void runtime.univerAPI.executeCommand('sheet.command.sort-range', {
          unitId: runtime.univerAPI.getActiveWorkbook()?.getId(),
          subUnitId: worksheet.getSheetId(),
          range: {
            startRow: range.getRow(),
            endRow: range.getRow() + range.getHeight() - 1,
            startColumn: range.getColumn(),
            endColumn: range.getColumn() + range.getWidth() - 1,
          },
          orderRules,
          hasTitle: argument === '1',
        })
        return
      }
      case 'remove-duplicates': {
        if (!worksheet) return
        const state = ctx.lazyWorkbookRef.current
        const sheetId = worksheet.getSheetId()

        if (
          state &&
          !state.editJournal.sheets.added.has(sheetId) &&
          (!state.formulaMode || !state.flags.preloadComplete)
        ) {
          ctx.setMessage(t('appDedupeNeedsFullLoad'))
          return
        }
        if (range.getHeight() < 2) {
          ctx.setMessage(t('appDedupeSelectRows'))
          return
        }
        const values = range.getValues().map((row) => row.map((value) => value ?? null))
        const { rows, removed } = dedupeRows(values, argument === '1')
        if (removed === 0) {
          ctx.setMessage(t('appNoDuplicates'))
          return
        }
        while (rows.length < values.length) {
          rows.push(Array.from({ length: range.getWidth() }, () => null))
        }
        const startRow = range.getRow()
        const startColumn = range.getColumn()

        // Keep untouched rows out of the mutation, but undo the entire compaction at once.
        const value: Record<number, Record<number, ICellData>> = {}
        for (const [offset, row] of rows.entries()) {
          const current = values[offset]
          if (current && row.every((value, index) => value === current[index])) continue
          const line: Record<number, ICellData> = {}
          row.forEach((v, index) => {
            if (current?.[index] !== v) line[startColumn + index] = { v, f: null, si: null, p: null }
          })
          value[startRow + offset] = line
        }
        const applied = runtime.univerAPI.syncExecuteCommand(SetRangeValuesCommand.id, {
          unitId: worksheet.getSheet().getUnitId(),
          subUnitId: sheetId,
          range: range.getRange(),
          value,
        })
        ctx.setMessage(applied ? t('appDuplicatesRemoved', { count: removed }) : t('appCommandFailed'))
        return
      }
      case 'link-set':
      case 'link-remove': {
        const state = ctx.lazyWorkbookRef.current
        if (!state || !worksheet) {
          ctx.setMessage(t('appLinksNeedFile'))
          return
        }
        const sheetId = worksheet.getSheetId()
        const address = formatAddress(range.getRow(), range.getColumn())
        let target: string | null = null
        if (name === 'link-set') {
          target = normalizeLinkTarget(decodeURIComponent(argument))
          if (target === null) {
            ctx.setMessage(t('appLinkInvalid'))
            return
          }
        }
        void ctx
          .runOps(
            [{ op: 'set_hyperlink', sheetId, address, target }],
            target === null ? t('appLinkRemoved') : t('appLinkSaved'),
          )
          .then(() => ctx.refreshSelectionFormatRef.current())
        return
      }
      case 'rotate': {

        const value = argument === 'vertical' ? 'v' : Number(argument)
        if (value !== 'v' && !Number.isFinite(value)) return
        void runtime.univerAPI.executeCommand('sheet.command.set-text-rotation', { value })
        break
      }
      case 'flash-fill': {
        if (!worksheet) return
        const targetColumn = range.getColumn()
        if (targetColumn === 0) {
          ctx.setMessage(t('appFlashFillNeedsLeft'))
          return
        }
        const startRow = range.getRow()
        let endRow = startRow + range.getHeight() - 1
        if (range.getHeight() === 1) {

          const probeRows = Math.min(1000, worksheet.getMaxRows() - startRow)
          const probe = worksheet
            .getRange(startRow, targetColumn - 1, probeRows, 1)
            .getValues() as (string | number | boolean | null | undefined)[][]
          let last = startRow
          for (const [offset, rowValues] of probe.entries()) {
            const value = rowValues[0]
            if (value === null || value === undefined || String(value) === '') break
            last = startRow + offset
          }
          endRow = last
        }
        const rowCount = endRow - startRow + 1
        if (rowCount < 2) {
          ctx.setMessage(t('appFlashFillNeedsRows'))
          return
        }
        const firstSource = Math.max(0, targetColumn - 6)
        const grid = worksheet
          .getRange(startRow, firstSource, rowCount, targetColumn - firstSource + 1)
          .getValues() as (string | number | boolean | null | undefined)[][]
        const sourceOf = (
          row: readonly (string | number | boolean | null | undefined)[],
        ): string[] => row.slice(0, -1).map((value) => String(value ?? ''))
        const examples: { source: string[]; output: string }[] = []
        for (const row of grid) {
          const target = row[row.length - 1]
          if (target !== null && target !== undefined && String(target) !== '') {
            examples.push({ source: sourceOf(row), output: String(target) })
            if (examples.length >= 3) break
          }
        }
        if (examples.length === 0) {
          ctx.setMessage(t('appFlashFillNeedsExamples'))
          return
        }
        const template = inferFlashFillTemplate(examples)
        if (!template) {
          ctx.setMessage(t('appFlashFillNoPattern'))
          return
        }
        let filled = 0
        const matrix: (string | number | boolean)[][] = grid.map((row) => {
          const current = row[row.length - 1]
          if (current !== null && current !== undefined && String(current) !== '') {
            return [current]
          }
          const source = sourceOf(row)
          if (source.every((value) => value.trim() === '')) return ['']
          filled += 1
          return [applyFlashFillTemplate(template, source)]
        })
        if (filled === 0) {
          ctx.setMessage(t('appFlashFillNothingToFill'))
          return
        }
        worksheet.getRange(startRow, targetColumn, rowCount, 1).setValues(matrix)
        ctx.setMessage(t('appFlashFillDone', { count: filled }))
        return
      }
      case 'sparkline': {
        if (!worksheet) return
        const state = ctx.lazyWorkbookRef.current
        if (!state) {
          ctx.setMessage(t('appSparklineNeedsFile'))
          return
        }
        const type =
          argument === 'column'
            ? ('column' as const)
            : argument === 'stacked'
              ? ('stacked' as const)
              : ('line' as const)
        if (range.getWidth() < 2) {
          ctx.setMessage(t('appSparklineNeedsCols'))
          return
        }
        const sheetId = worksheet.getSheetId()
        const sheetName = worksheet.getSheetName()
        const startRow = range.getRow()
        const startColumn = range.getColumn()
        const endColumn = startColumn + range.getWidth() - 1
        const targetColumn = endColumn + 1
        if (targetColumn >= worksheet.getMaxColumns()) {
          ctx.setMessage(t('appSparklineNoSpace'))
          return
        }
        const rows = Math.min(range.getHeight(), 200)
        const cells = Array.from({ length: rows }, (_, offset) => ({
          cell: `${columnLabel(targetColumn)}${startRow + offset + 1}`,
          sourceRef: absRangeRef(
            sheetName,
            `${columnLabel(startColumn)}${startRow + offset + 1}` +
              `:${columnLabel(endColumn)}${startRow + offset + 1}`,
          ),
        }))
        const entry = {
          id: `sparkline-${Date.now().toString(36)}-${state.editJournal.sparklineAdds.length + 1}`,
          sheetId,
          type,
          cells,
        }
        recordSparklineAdd(state.editJournal, entry)
        const refreshSparklinesHere = (): void => {
          ctx.setPendingEdits(journalSize(state.editJournal))
          queueSparklineInstall(
            runtime,
            ctx.lazyWorkbookRef,
            ctx.sparklineDisposablesRef,
            ctx.sparklineTimerRef,
          )
        }
        pushVisualUndo(runtime, {
          undo: () => {
            removeSparklineAdd(state.editJournal, entry.id)
            refreshSparklinesHere()
          },
          redo: () => {
            recordSparklineAdd(state.editJournal, entry)
            refreshSparklinesHere()
          },
        })
        refreshSparklinesHere()
        ctx.setMessage(t('appSparklinesInserted', { count: cells.length }))
        return
      }
      case 'text-to-columns': {
        if (!worksheet) return
        if (range.getWidth() > 1) {
          ctx.setMessage(t('appTextToColsSelectOne'))
          return
        }
        const delimiter = Number(argument)
        if (!Number.isInteger(delimiter) || delimiter <= 0) return
        // Univer's splitter returns relative row offsets and a column count. Its bundled
        // command uses both as inclusive sheet coordinates, truncating non-top selections.
        const sheet = worksheet.getSheet()
        const { startRow, startColumn } = range.getRange()
        const { rs, maxLength, lastRow } = splitRangeText(sheet, range.getRange(), delimiter)
        if (maxLength < 2) return
        const endColumn = startColumn + maxLength - 1
        const target = { unitId: sheet.getUnitId(), subUnitId: worksheet.getSheetId() }
        if (endColumn >= 16384 || (endColumn >= worksheet.getMaxColumns() &&
          !runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-worksheet-column-count', {
            ...target, columnCount: endColumn + 1,
          }))) {
          ctx.setMessage(t('appCommandFailed'))
          return
        }
        const value: Record<number, Record<number, ICellData>> = {}
        rs.forEach((parts, offset) => {
          if (!parts || parts.length < 2) return
          const line: Record<number, ICellData> = {}
          parts.forEach((part, index) => {
            line[startColumn + index] = { v: part || null, p: null, f: null, si: null }
          })
          value[startRow + offset] = line
        })
        const applied = runtime.univerAPI.syncExecuteCommand(SetRangeValuesCommand.id, {
          ...target,
          range: { startRow, endRow: startRow + lastRow, startColumn, endColumn },
          value,
        })
        ctx.setMessage(applied ? t('appSplitIntoColumns') : t('appCommandFailed'))
        return
      }
      case 'border': {
        const type = BORDER_COMMAND_TYPES[argument]
        if (!type) return

        const [colorPart = '', stylePart = ''] = extra.split(':')
        const borderStyle =
          BORDER_LINE_STYLE_TYPES[stylePart] ??
          (argument === 'thick-outer' ? BorderStyleTypes.MEDIUM : BorderStyleTypes.THIN)
        range.setBorder(
          type,
          borderStyle,
          /^#[0-9a-fA-F]{6}$/.test(colorPart) ? colorPart : '#000000',
        )
        break
      }
      default:
        return
    }
    ctx.setMessage(t('appAppliedToSelection'))
  } catch (error: unknown) {
    ctx.setMessage(error instanceof Error ? error.message : t('appCommandFailed'))
  }
}
