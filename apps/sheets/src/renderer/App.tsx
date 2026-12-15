import { focusWorksheet } from './sheet-focus'
import {
  activateFormulaClosure,
  applyDefinedNames,
  applyFormatPatchToRange,
  applyWorkbookNotes,
  cellValueBounds,
  clearLazyState,
  columnLetter,
  disposeVisuals,
  ensureLazyRangeLoaded,
  journalRangeSnapshot,
  lazyWorkbookCellReader,
  loadSnapshotIntoUniver,
  loadVisibleRange,
  loadWorkbookSkeleton,
  matrixBounds,
  modelCellValue,
  navigateToAnchor,
  workbookStructureLocked,
  queueFormulaRecalc,
  queueSparklineInstall,
  resolveRenderedSheetId,
  recalcOverBudgetAtOpen,
  RECALC_MAX_FAILURES,
  queueVisualInstall,
  sheetOutline,
  syncUniver,
  univerDefinedNames,
  installFindRevealFix,
  installInjectorResolutionGuard,
  installWrapMeasureLifecycle,
  noteSidecarCrash,
} from './univer-sync'
import { installGridGrowth } from './grid-growth'
import { observeSelectionChanges } from './selection-events'
import {
  pollUntilReady,
  runHeadlessRendererExport,
} from '@neuprose/electron-utils/headless-export'
import {
  commitActiveCellEditor,
  installJournalSuppressionUndoFilter,
  installLoadAutoHeightGate,
  journalSuppression,
  lazySheetMeta,
  lazySheetScreenExtent,
  pendingEditsForClose,
  type ActiveCellEditor,
  type ActiveWorkbook,
  type LazyWorkbookState,
  type UniverRuntime,
  type UniverWorksheet,
} from './univer-state'
import {
  hashSheetPassword,
  type SheetPasswordHash,
} from '@neuprose/xlsx-gateway/gateway/xlsx-protection-hash'
import { applyChangePlan, planFromOps, type OpExecutorContext } from './op-executor'
import { installSheetsMcpBridge, type McpSheetHandlers } from './mcp-bridge'
import { renameChartRefsForSheet } from './workbook-ops'
import {
  proposeOperations as proposeOperationsImpl,
  structuralDeleteFormulaErrorSync,
  type PlanContext,
} from './plan-operations'
import {
  registerCellFontAliases,
  untilCellFontsLoaded,
  workbookFontFamilies,
} from './cell-font-fallback'
import { isNumericIdentifierText } from './cell-warning'
import { consumePendingUndoCarry } from './undo-carry'
import { createSaveGate, shouldRunSaveTick } from './save-scheduler'
import { useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { useAutoSavePref, ImageViewer } from '@neuprose/ui'

import {
  CellValueType,
  getNumfmtParseValueFilter,
  BooleanNumber,
  InterceptorEffectEnum,
  isRealNum,
  IUndoRedoService,
  IUniverInstanceService,
  LocaleType,
  mergeLocales,
  ThemeService,
  UniverInstanceType,
  type ICellData,
  type IRange,
  type IStyleData,
  type Workbook,
} from '@univerjs/core'
import { FormulaExecutedStateType } from '@univerjs/engine-formula'
import { FindReplaceController, IFindReplaceService } from '@univerjs/find-replace'
import { ILayoutService } from '@univerjs/ui'
import { UniverSheetsConditionalFormattingPreset } from '@univerjs/preset-sheets-conditional-formatting'
import UniverPresetSheetsConditionalFormattingEnUS from '@univerjs/preset-sheets-conditional-formatting/locales/en-US'
import '@univerjs/preset-sheets-conditional-formatting/lib/index.css'
import {
  INTERCEPTOR_POINT,
  SheetInterceptorService,
  UniverSheetsCorePreset,
} from '@univerjs/preset-sheets-core'
import UniverPresetSheetsCoreEnUS from '@univerjs/preset-sheets-core/locales/en-US'
import { UniverSheetsDataValidationPreset } from '@univerjs/preset-sheets-data-validation'
import UniverPresetSheetsDataValidationEnUS from '@univerjs/preset-sheets-data-validation/locales/en-US'
import '@univerjs/preset-sheets-data-validation/lib/index.css'
import { UniverSheetsDrawingPreset } from '@univerjs/preset-sheets-drawing'
import '@univerjs/preset-sheets-drawing/lib/index.css'
import { UniverSheetsFindReplacePreset } from '@univerjs/preset-sheets-find-replace'
import UniverPresetSheetsFindReplaceEnUS from '@univerjs/preset-sheets-find-replace/locales/en-US'
import '@univerjs/preset-sheets-find-replace/lib/index.css'
import { UniverSheetsFilterPreset } from '@univerjs/preset-sheets-filter'
import UniverPresetSheetsFilterEnUS from '@univerjs/preset-sheets-filter/locales/en-US'
import '@univerjs/preset-sheets-filter/lib/index.css'
import { UniverSheetsNotePreset } from '@univerjs/preset-sheets-note'
import UniverPresetSheetsNoteEnUS from '@univerjs/preset-sheets-note/locales/en-US'
import '@univerjs/preset-sheets-note/lib/index.css'
import { UniverSheetsSortPreset } from '@univerjs/preset-sheets-sort'
import UniverPresetSheetsSortEnUS from '@univerjs/preset-sheets-sort/locales/en-US'
import '@univerjs/preset-sheets-sort/lib/index.css'
import { UniverSheetsTablePreset, UniverSheetsTableUIPlugin } from '@univerjs/preset-sheets-table'
import UniverPresetSheetsTableEnUS from '@univerjs/preset-sheets-table/locales/en-US'
import '@univerjs/preset-sheets-table/lib/index.css'
import { greenTheme } from '@univerjs/themes'
import { createUniver } from './create-univer'
import { planFileTableRegistrations } from './file-tables'
import {
  createTableDefaultRange,
  selectedTableEcho,
  selectedTableEquals,
  type SelectedTableRibbon,
  type TableDesignContext,
} from './table-design-actions'
import { type WorkbookOperation } from '@neuprose/xlsx-gateway/domain/workbook-dsl'
import {
  columnLabel,
  parseAddress,
  rangeCellCount,
} from '@neuprose/xlsx-gateway/domain/cell-address'
import { aggregateWorkbookRange } from './ai/aggregate-range'
import { collectCellFormulaTexts, quadraticFormulaError } from './formula-cost'
import {
  applyChartStateEdit,
  chartSupportsDataLabels,
  chartSupportsSeriesReplace,
  withDefaultBarLabels,
  type CellBounds,
} from '@neuprose/xlsx-gateway/domain/chart-visual'
import { InMemoryWorkbookAdapter } from '@neuprose/xlsx-gateway/domain/in-memory-workbook'
import { cfRuleUnsaveableReason, iconSetSaveable } from '@neuprose/xlsx-gateway/gateway/xlsx-cf'
import type { SheetRedactionState } from '@neuprose/xlsx-gateway/gateway/xlsx-redaction'
import { statesOnScreen } from './redact-marks-shift'
import { installLazyFindBridge } from './lazy-find'
import { startFullLoad } from './full-load'
import { opensInFormulaMode, workbookCellCounts } from './load-budget'
import { installReplaceAutoSearch } from './replace-autosearch'
import { FindReplacePanel } from './FindReplacePanel'
import { SpellingDialog } from './SpellingDialog'
import { spellcheckEnabled, storeSpellcheckEnabled } from './spellcheck-pref'
import {
  installCrossHighlight,
  loadCrossHighlightPreference,
  storeCrossHighlightPreference,
  type CrossHighlightHandle,
} from './cross-highlight'
import { installOutlineGutter, type OutlineGutterHandle } from './outline-gutter'
import {
  loadRowOutlines,
  outlineSummarySettings,
  showOutlineLevel,
  toggleOutlineGroup,
} from './outline-actions'
import { moveOutlineEntries, shiftOutlineEntries } from './outline-model'
import type { ApplyOutcome, ChangePlan } from '@neuprose/xlsx-gateway/domain/workbook.types'
import {
  MAX_READ_RANGE_CELLS,
  type ActiveSheetInfo,
  type SheetsSkillDeps,
} from './ai/tools'
import { parseSheetNavHref } from './ai/sheet-nav'
import {
  boundsToA1,
  clampBoundsToExtent,
  columnScopeHeaders,
  type DataExtent,
} from './ai/selection-scope'
import { createAiDocument } from './ai/create-document'
import { createWorkbookSkill } from './ai/workbook-skill'
import { createNativeSheetsLiveAuthority } from './ai/live-native'
import { selectionPreviewSnapshot, type SelectionPreviewSnapshot } from './ai/selection-preview'
import { scopeLabel } from './ai/AiChatPanel'
import { placeholderSource } from '@neuprose/agent-core/redact-core'
import { registerAgentWorkspaceAuthority } from '@neuprose/electron-utils/agent-workspace-live'
import { findWorkbookCells, selectWorkbookRange } from './ai/workbook-search'
import { ImportProgressCard } from './ImportProgressCard'
import { useImportProgress } from './import-progress'
import {
  a1RangeToTarget,
  planTableRefresh,
} from '@neuprose/xlsx-gateway/gateway/xlsx-connection-refresh'
import { traceWorkbookDependents, traceWorkbookPrecedents } from './ai/formula-audit'
import type {
  WorkbookConnection as QueryConnection,
  ExternalLinkOps,
  ExternalLinkRow,
  MenuAction,
  RecoveryPromptPayload,
  WorkbookFile,
  WorkbookVisualObject,
} from '../shared/desktop-api'
import type { StructuralJournalOp } from './edit-journal'
import {
  AUTO_FILL_COMMAND,
  AXIS_ATTR_MUTATIONS,
  BLOCKED_COMMAND_PATTERN,
  CF_MUTATIONS,
  CF_RULE_COMMAND_PATTERN,
  COPY_SHEET_COMMAND,
  DEFINED_NAME_MUTATIONS,
  DV_EDIT_COMMAND_PATTERN,
  DV_MUTATIONS,
  EMPTY_CHART_EDITS,
  FILTER_COMMAND_PATTERN,
  FILTER_MUTATIONS,
  initialSnapshot,
  MERGE_MUTATIONS,
  MOVE_RANGE_COMMAND,
  RANGE_SHIFT_COMMAND_PATTERN,
  MOVE_ROWS_COMMAND,
  MOVE_ROWS_MUTATION,
  MOVE_RANGE_MUTATION,
  NOTE_MUTATIONS,
  pixelsToCharacterWidth,
  REMOVE_NUMFMT_MUTATION,
  REORDER_RANGE_MUTATION,
  ROW_COLUMN_MUTATIONS,
  SET_FROZEN_MUTATION,
  SET_NUMFMT_MUTATION,
  SET_RIGHT_TO_LEFT_MUTATION,
  TOGGLE_GRIDLINES_MUTATION,
  SET_ZOOM_OPERATION,
  SET_ZOOM_COMMAND,
  OPEN_FILTER_PANEL_OPERATION,
  SET_RANGE_VALUES_MUTATION,
  SET_RANGE_VALUES_COMMAND,
  SHEET_LIFECYCLE_MUTATIONS,
  SORT_COMMAND_PATTERN,
  STRUCTURAL_EDIT_COMMAND_PATTERN,
  STRUCTURE_LOCK_COMMANDS,
} from './app-constants'
import {
  fullLoadGate,
  largestRangeCells,
  rangeHasStreamedFormulas,
  reorderCommandRanges,
  reorderGate,
} from './reorder-gate'
import {
  getActiveSheetInfo as getActiveSheetInfoImpl,
  readCells as readCellsImpl,
  readFormats as readFormatsImpl,
  readSheetFeatures as readSheetFeaturesImpl,
  type WorkbookReadContext,
} from './ai/workbook-readers'
import { NO_REDACTIONS, sanitizeLabel, type RedactionIndex } from './ai/redact'
import { modelSaveAsName } from './file-naming'
import { redactionSessionFor, WITHHELD_UNKNOWN } from './ai/redact-load'
import { RedactDialog } from './components/RedactDialog'
import { installRedactMenu, type SelectionRequest } from './redact-menu'
import { buildMark, restoreCellFill } from './redact-tint'
import {
  addMark,
  clearMark,
  hasPendingRedactionChange,
  indexFor,
  redactIntentFor,
  type MarkKey,
  type RedactDialogState,
} from './redact-actions'
import {
  getSourceRange as getSourceRangeImpl,
  handleCreatePivot as handleCreatePivotImpl,
  handleCreateSlicer as handleCreateSlicerImpl,
  handleEditPivotApply as handleEditPivotApplyImpl,
  handleRefreshPivot as handleRefreshPivotImpl,
  handleCreateTimeline as handleCreateTimelineImpl,
  handleRemoveSlicer as handleRemoveSlicerImpl,
  handleRemoveTimeline as handleRemoveTimelineImpl,
  handleSlicerSelectAll as handleSlicerSelectAllImpl,
  handleSlicerToggle as handleSlicerToggleImpl,
  handleTimelineRange as handleTimelineRangeImpl,
  isSelectionInPivot as isSelectionInPivotImpl,
  pivotEditInitial as pivotEditInitialImpl,
  pivotFieldMembers as pivotFieldMembersImpl,
  pivotFieldOptions as pivotFieldOptionsImpl,
  pivotSelectionKey as pivotSelectionKeyImpl,
  restoreSlicerPanels,
  type PivotActionContext,
  type PivotEditContext,
  type SlicerPickerState,
  type TimelinePickerState,
} from './pivot-actions'
import type { ChartRecommendations } from '@neuprose/xlsx-gateway/domain/chart-recommend'
import {
  cellAtClientPoint,
  handleInsertChart as handleInsertChartImpl,
  handleInsertEquation as handleInsertEquationImpl,
  handleInsertIcon as handleInsertIconImpl,
  handleInsertPictureFile,
  handleInsertScreenshot,
  handleRecommendedCharts as handleRecommendedChartsImpl,
  type VisualActionContext,
} from './visual-actions'
import {
  activeCellLabel as activeCellLabelImpl,
  consolidateDefaultReference as consolidateDefaultReferenceImpl,
  goToReference as goToReferenceImpl,
  handleApplyAdvancedFilter as handleApplyAdvancedFilterImpl,
  handleCreateConsolidate as handleCreateConsolidateImpl,
  handleCreateSubtotal as handleCreateSubtotalImpl,
  handleInsertSymbol as handleInsertSymbolImpl,
  listDefinedNames as listDefinedNamesImpl,
  type DataToolsContext,
} from './data-tools-actions'
import { installTsvClipboardFix } from './clipboard-tsv'
import { installFilteredCopyHook } from './filtered-copy'
import { installSortFormulaRefs } from './sort-formula-refs'
import { installFilterRangeOutlineSuppression } from './filter-range-outline'
import { createSheetTabActions } from './sheet-tab-actions'
import { installVeryHiddenSheetGuard } from './very-hidden-sheets'
import { installFormulaBarAutosize } from './formula-bar-autosize'
import {
  createFunctionArgumentsHost,
  installFxButtonHook,
  installWorkbookPickRelay,
} from './function-arguments-runtime'
import {
  applyShowFormulasView,
  formulaViewSheets,
  installFormulaTextInterceptor,
  installFormulaViewInterceptor,
} from './formula-view'
import { installCachedValueFallbackInterceptor } from './formula-cached-fallback'
import { readLiveFunctionInfos } from './function-catalog'
import { installSupportedFunctionProbe } from './function-registry-probe'
import { installCellFilenameFunction } from './cell-function'
import { installRightToLeftCommand, refreshSheetRender, sheetIsRightToLeft } from './sheet-rtl-view'
import { installFormulaLexerFix } from './formula-lexer-fix'
import { installErrorValueAlignment } from './error-value-align'
import { installTableFillDisplay } from './table-fill-display'
import { installFormulaNewlineDisplay } from './formula-newline-display'
import { installCfDisplayKeyCompare } from './cf-duplicate-key'
import { installCfFormulaFold } from './cf-formula-fold'
import { installSheetRenameFix } from './sheet-rename-fix'
import { installArrowCollapse } from './arrow-collapse-fix'
import { effectiveSheetProtection, installSheetProtectionGuard } from './sheet-protection'
import type { SheetProtectionAllow } from '@neuprose/xlsx-gateway/gateway/xlsx-protection'
import { installCtrlDragFill } from './ctrl-drag-fill'
import { installContextSubmenuReopenFix } from './context-submenu-reopen-fix'
import { installMenuInputEnter } from './menu-input-enter'
import { installCellContextMenu } from './cell-context-menu'
import { installClipboardAnchorTile } from './clipboard-anchor-tile'
import { installSelectionWrapGuard } from './selection-wrap-fix'
import { sharedFormulaResolverFor } from './shared-formula-journal'
import { installCellClipAnchorFix } from './cell-clip-anchor-fix'
import { installBorderOverflowExclusionFix } from './border-overflow-exclusion'
import { installCfEmptySheetFastPath } from './cf-empty-fast-path'
import { installOtherFormulaAnchor } from './other-formula-anchor'
import { installMergeBorderFix } from './merge-border-fix'
import { installThickBorderFix } from './thick-border-fix'
import { installCenterContinuousRender } from './center-continuous'
import { installExcelFilterButton } from './filter-button-excel-style'
import {
  extendLargeFilterRange,
  installLargeFilterValues,
  isLargeFilterSheet,
  largeFilterAction,
} from './large-filter'
import { resetLargeFilter } from './large-filter-state'
import { installForceStringMarkGate, installLongTextRender } from './long-text-render'
import { installAutofitWrapBudget } from './autofit-wrap-budget'
import { installAutofitLinePitch } from './autofit-line-pitch'
import { installHeaderUnhideDebounce } from './load-perf-patches'
import { installCopyAnimationIdle } from './copy-animation-idle'
import { installNumberAsTextAlertSeverity } from './number-as-text-alert'
import { installFormulaStreamHold } from './formula-stream-hold'
import { installRichTextBidiFix } from './rich-text-bidi-fix'
import { installRtlTextDirectionFix } from './rtl-text-fix'
import { installRtlGridMirror } from './rtl-grid-mirror'
import { installVertAlignRender } from './vert-align-render'
import { installMultiRowAutofit } from './autofit-multi-row'
import { registerExcelJumpNav } from './excel-jump-nav'
import { registerEditorWordJump } from './editor-word-jump'
import { registerExcelShortcuts } from './excel-shortcuts'
import { InsertDeleteCellsDialog } from './InsertDeleteCellsDialog'
import { runCellsChoice } from './insert-delete-cells'
import type { CellsMode } from './insert-delete-cells'
import { installFormatPainter } from './format-painter'
import { installCopyMaterialize } from './copy-materialize'
import {
  applyPasteSpecial,
  readPasteSpecialSource,
  type PasteSpecialOptions,
  type PasteSpecialSource,
} from './paste-special'
import { installStatusBarFileStats } from './statusbar-file-stats'
import {
  installStatusBarStatsFilter,
  readStatusBarFuncs,
  toggleStatusBarFunc,
  writeStatusBarFuncs,
  type StatusBarFunc,
  type StatusBarStatsFilter,
} from './status-bar-stats'
import {
  applyUniverLocale,
  hideFromAiLocale,
  insertRowsBelowLocale,
  numberAsTextAlertLocale,
} from './univer-locales'
import { installRuleDetail } from './univer-rule-detail'
import { installActiveCellDataValidationChrome } from './data-validation-dropdown'
import { installInvalidDataMarkerSuppression } from './data-validation-marker'
import { installThreadedCommentAffordances, type ThreadHover } from './threaded-comment-marker'
import { threadPane, threadStore } from './threaded-comments'
import { ThreadHoverCard, ThreadedCommentsPane } from './ThreadedCommentsPane'
import { NotePictureHoverCard, NotePicturesPane } from './NotePicturesPane'
import { installNotePopupCard, type NotePopupCard } from './note-hover-card'
import { collectNotePictures, type NotePicture, type PendingNotePicture } from './note-pictures'
import { handleRemoveNotePicture } from './note-picture-actions'
import { installFormulaNullResultFix } from './formula-null-result'
import { installNumberFormatFix } from './numfmt-fix'
import { installIfsEmptySetFix } from './ifs-empty-set'
import { installCriteriaCompareCacheFix } from './criteria-compare-cache'
import { installRateFallback } from './rate-function'
import {
  handleRibbonCommand as handleRibbonCommandImpl,
  type RibbonCommandContext,
} from './ribbon-actions'
import {
  handleApplyHeaderFooter as handleApplyHeaderFooterImpl,
  handleExportPdf as handleExportPdfImpl,
  handlePageLayoutCommand as handlePageLayoutCommandImpl,
  openPrintPreviewHost,
  workbookPrintPayload,
  type PrintPreviewHost,
  type PageLayoutContext,
} from './page-layout-actions'
import { handleExportCsv as handleExportCsvImpl, type CsvExportContext } from './csv-export'
import { effectivePageBreaks, installPageBreakPreview } from './page-break-preview'
import { mapProtectedRanges } from './protected-ranges'
import {
  handleSave as handleSaveImpl,
  captureWorkbookSaveRequest,
  type SaveContext,
  type SaveOutcome,
} from './save-actions'
import {
  applyChartEdit as applyChartEditImpl,
  applyShapeEdit as applyShapeEditImpl,
  flushPendingChartDataSync,
  queueChartDataSync as queueChartDataSyncImpl,
  queueChartRefResync,
  readChartVector as readChartVectorImpl,
  type VisualSyncContext,
} from './visual-edit-sync'
import {
  frameChangeEdit,
  handleVisualCommand,
  liveVisual,
  visualFrameInfo,
  type VisualArrangeContext,
  type VisualDialogKind,
} from './visual-arrange-actions'
import { VisualDialog, type SizeDialogResult } from './VisualDialogs'

import {
  cellImageAddAt,
  createEditJournal,
  isSheetRemoved,
  hyperlinkEditAt,
  journalSize,
  recordCfChange,
  recordPageSetup,
  recordDefinedNamesChange,
  recordDvChange,
  recordNoteChange,
  recordProtectedRangesChange,
  recordFilterChange,
  recordRemoveNumfmt,
  recordSetNumfmt,
  recordSetRangeValues,
  recordSheetHidden,
  recordSheetTabColor,
  recordSheetDuplicate,
  recordSheetInsert,
  recordSheetOrderChange,
  recordSheetRemove,
  recordSheetRename,
  recordStructuralOp,
  shiftVisualForStructuralOp,
} from './edit-journal'
import { shiftPinnedCells } from './formula-closure'
import { getLang, t } from './i18n/locale'
import { planStillMatches } from './lazy-plan'
import { lastSurvivingScreenLine, netAxisDelta, screenToFile } from './view-transform'
import { selectionFormatEquals, toSelectionFormat, type SelectionFormat } from './selection-format'
import { ExcelShell, type SelectedShapeRibbon } from './ExcelShell'
import { RecoveryDialog } from './RecoveryDialog'
import { EncryptedWorkbookPasswordDialog } from './EncryptedWorkbookPasswordDialog'
import { ChangeWorkbookPasswordDialog } from './ChangeWorkbookPasswordDialog'
import { ToastHost } from './toast'
import { showToast } from './toast-bus'
import { AdvancedFilterDialog, type AdvancedFilterColumn } from './AdvancedFilterDialog'
import { EquationDialog } from './EquationDialog'
import { IconsDialog } from './IconsDialog'
import { RecommendedChartsDialog } from './RecommendedChartsDialog'
import { installPictureTransfer } from './picture-paste'
import { installCellImagePreview } from './cell-image-preview'
import { installWheelZoomSteps } from './wheel-zoom'
import { ScreenshotDialog } from './ScreenshotDialog'
import { SymbolDialog } from './SymbolDialog'
import {
  calculateNow,
  calculateSheet,
  resetCalculationMode,
  setManualCalculation,
} from './calc-options'
import { applyFillSeries, fillSeriesContext } from './fill-series-apply'
import { solveGoalSeek } from './goal-seek'
import { applyDataTable } from './data-table'
import {
  awaitFormulaValues,
  clearVerifiedFormulaValues,
  formulaTargetsFromOps,
  rememberFormulaValue,
} from './formula-values'
import { SlicerFieldPicker, SlicerPanels, type SlicerUiState } from './SlicerPanel'
import { WatchWindowPanel, watchKey, type WatchCell, type WatchRowValue } from './WatchWindowPanel'
import { ExternalLinksPanel } from './ExternalLinksPanel'
import { breakExternalLinkFlow, updateExternalLinksFlow } from './external-links-flow'
import { externalFileTarget } from './external-link-target'
import { applyExternalLinkValues, journalExternalLinkLiterals } from './univer-sync'
import { TimelineFieldPicker, TimelinePanels, type TimelineUiState } from './TimelinePanel'
import type { DefinedNameAction, DefinedNameRow } from './NameManagerDialog'
import { workbookMediaDataUrl } from './workbook-media'
import {
  clearVisualSelection,
  convertibleType,
  getChartElementSelection,
  installWorkbookVisuals,
  isVisualDragActive,
  setChartDialogListener,
  setVisualCommandListener,
  setVisualSelectionListener,
  subscribeChartElementSelection,
  type ChartDialogKind,
  type ChartEditData,
  type ChartVectorRead,
  type ShapeEditChanges,
  isEditableFileVisual,
  isEditableShape,
} from './WorkbookVisuals'
import { ChartFormatPane, SelectDataDialog } from './ChartPanels'
import { handleSheetsControl, type ControlRequest } from './control'

let pendingCopySource: string | undefined

const dateTextKinds = new Map<string, 'date-like' | 'text'>()
function dateTextKind(value: string): 'date-like' | 'text' {
  if (value.length > 64) return 'text'
  const cached = dateTextKinds.get(value)
  if (cached) return cached
  let kind: 'date-like' | 'text' = 'text'
  if (isNumericIdentifierText(value)) kind = 'date-like'
  else if (!isRealNum(value)) {
    const parsed = getNumfmtParseValueFilter(value)
    if (parsed?.z && /[ymdhs]/i.test(parsed.z)) kind = 'date-like'
  }
  if (dateTextKinds.size >= 50_000) dateTextKinds.clear()
  dateTextKinds.set(value, kind)
  return kind
}

const UUID_SNAPSHOT_NAME_RE =
  /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\.xlsx$/i

function friendlyWorkbookName(
  file: Pick<WorkbookFile, 'name' | 'path' | 'csvPath'>,
): string {
  if (!UUID_SNAPSHOT_NAME_RE.test(file.name)) return file.name
  const sourcePath = file.csvPath ?? file.path ?? ''
  const base = sourcePath.split(/[\\/]/).pop()?.trim()
  return base || file.name
}

export function App({
  queuedWorkbookAtBoot = false,
}: {
  queuedWorkbookAtBoot?: boolean
}): React.JSX.Element {
  const adapterRef = useRef(new InMemoryWorkbookAdapter(initialSnapshot))
  const univerRef = useRef<UniverRuntime | null>(null)
  const lazyWorkbookRef = useRef<LazyWorkbookState | null>(null)

  const redactionIndexRef = useRef<RedactionIndex | null>(null)

  const redactionStatesRef = useRef<readonly SheetRedactionState[]>([])

  const loadedRedactionStatesRef = useRef<readonly SheetRedactionState[] | null>(null)
  const checkpointDirtyRef = useRef(false)

  const [redactDialog, setRedactDialog] = useState<RedactDialogState | null>(null)

  function redactionsPendingSave(): boolean {
    const loaded = loadedRedactionStatesRef.current
    return (
      checkpointDirtyRef.current ||
      (loaded !== null && hasPendingRedactionChange(redactionStatesRef.current, loaded))
    )
  }

  const [univerHist, setUniverHist] = useState({ canUndo: false, canRedo: false })

  const [findReplaceService, setFindReplaceService] = useState<IFindReplaceService | null>(null)
  const [threadHover, setThreadHover] = useState<ThreadHover | null>(null)

  const [notePopupCard, setNotePopupCard] = useState<NotePopupCard | null>(null)
  const getRuntime = useCallback(() => univerRef.current, [])

  const editingCellRef = useRef(false)
  const visualDisposablesRef = useRef<{ dispose(): void }[]>([])
  const traceArrowsRef = useRef<{ disposables: { dispose(): void }[]; nextId: number }>({
    disposables: [],
    nextId: 0,
  })

  const [pageBreakPreviewSheets, setPageBreakPreviewSheets] = useState<ReadonlySet<string>>(
    new Set(),
  )
  const [printHost, setPrintHost] = useState<PrintPreviewHost | null>(null)
  const pageBreakLayersRef = useRef<Map<string, { dispose(): void }[]>>(new Map())
  const pageBreakIdRef = useRef(0)

  const [formulaBarVisible, setFormulaBarVisible] = useState(true)

  const [crossHighlightVisible, setCrossHighlightVisible] = useState(loadCrossHighlightPreference)

  const [spellcheckOn, setSpellcheckOn] = useState(spellcheckEnabled)
  const [spellDialogOpen, setSpellDialogOpen] = useState(false)
  const spellSessionIgnoredRef = useRef<Set<string>>(new Set())
  const crossHighlightRef = useRef<CrossHighlightHandle | null>(null)
  const outlineGutterRef = useRef<OutlineGutterHandle | null>(null)
  const visualInstallTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const sparklineDisposablesRef = useRef<{ dispose(): void }[]>([])
  const sparklineTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const visualViewportKeyRef = useRef('')
  const demoVisualDisposablesRef = useRef<{ dispose(): void }[]>([])
  const demoVisualInstallTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const [, setPreview] = useState<ChangePlan | null>(null)
  const [_revision, setRevision] = useState(0)
  const [workbookFile, setWorkbookFile] = useState<WorkbookFile | null>(null)

  const [queryConnections, setQueryConnections] = useState<QueryConnection[]>([])
  const [pendingEdits, setPendingEdits] = useState(0)

  const workbookFileRef = useRef<WorkbookFile | null>(null)
  useEffect(() => {
    workbookFileRef.current = workbookFile
  }, [workbookFile])

  useEffect(() => {
    setNotePopupCard((card) => {
      if (!card) return null
      const fresh = notePictureAt(card.sheetId, card.row, card.column)
      return fresh ? { ...card, picture: fresh } : null
    })
  }, [workbookFile, pendingEdits])

  const [sheetHasContent, setSheetHasContent] = useState(false)
  const [activeSheetId, setActiveSheetId] = useState<string | null>(null)
  const recomputeSheetContent = useCallback(() => {
    setSheetHasContent(() => {

      if (lazyWorkbookRef.current) return true
      const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
      if (!workbook) return false
      const snapshot = workbook.getSnapshot()
      for (const sheet of Object.values(snapshot.sheets ?? {})) {
        for (const row of Object.values(sheet.cellData ?? {})) {
          for (const cell of Object.values(row ?? {}) as (ICellData | null | undefined)[]) {
            if (!cell) continue
            if (cell.f || cell.p) return true
            if (cell.v !== undefined && cell.v !== null && String(cell.v) !== '') return true
          }
        }
      }
      return false
    })
  }, [])

  useEffect(() => {
    recomputeSheetContent()
  }, [workbookFile, recomputeSheetContent])

  useEffect(() => {
    window.desktopApi?.notifyPendingEdits?.(
      pendingEditsForClose(pendingEdits, editingCellRef.current),
    )
  }, [pendingEdits])
  const [autoSave, setAutoSave] = useAutoSavePref('ai-sheets-auto-save', window.desktopApi)

  const autoSaveRef = useRef(autoSave)
  autoSaveRef.current = autoSave
  const saveGateRef = useRef(createSaveGate())

  useEffect(() => {
    if (!autoSave) return
    const tick = () => {
      const state = lazyWorkbookRef.current

      if (
        !state ||
        nativeAuthorityRef.current?.hasUnsavedChanges() === false ||
        !shouldRunSaveTick({
          saveInFlight: saveGateRef.current.busy,
          hasWorkbook: true,
          journalEmpty: journalSize(state.editJournal) === 0,
          redactionsPendingSave: redactionsPendingSave(),
          editingCell: editingCellRef.current,
          needsSaveAsNotUnsavedNew: Boolean(state.file.needsSaveAs) && !state.file.unsavedNew,
          isCsv: state.file.csvPath !== undefined,
          kind: 'save',
          restoredFromRecovery: false,
          automaticRecoveryDisabled: false,
        })
      )
        return
      void handleSaveRef.current('save', true)
    }
    const id = window.setInterval(tick, 30_000)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      window.removeEventListener('blur', tick)
    }
  }, [autoSave])

  useEffect(() => {
    const tick = () => {
      const state = lazyWorkbookRef.current

      if (
        !state ||
        nativeAuthorityRef.current?.hasUnsavedChanges() === false ||
        !shouldRunSaveTick({
          saveInFlight: saveGateRef.current.busy,
          hasWorkbook: true,
          journalEmpty: journalSize(state.editJournal) === 0,
          redactionsPendingSave: redactionsPendingSave(),
          editingCell: editingCellRef.current,
          needsSaveAsNotUnsavedNew: Boolean(state.file.needsSaveAs) && !state.file.unsavedNew,
          isCsv: state.file.csvPath !== undefined,
          kind: 'recovery',
          restoredFromRecovery: state.file.restoredFromRecovery === true,
          automaticRecoveryDisabled: state.file.automaticRecoveryDisabled === true,
        })
      )
        return
      void handleSaveRef.current('recovery')
    }
    const id = window.setInterval(tick, 30_000)
    return () => window.clearInterval(id)
  }, [])
  const [recoveryPrompt, setRecoveryPrompt] = useState<RecoveryPromptPayload | null>(null)
  useEffect(
    () => window.desktopApi?.onRecoveryPrompt?.((prompt) => setRecoveryPrompt(prompt)) ?? undefined,
    [],
  )

  const [fullLoadPrompt, setFullLoadPrompt] = useState<'ask' | 'tooLarge' | null>(null)
  const [encryptedPasswordPrompt, setEncryptedPasswordPrompt] = useState<{
    readonly error: string | null
    readonly resolve: (password: string | null) => void
  } | null>(null)
  const requestEncryptedWorkbookPassword = (error: string | null): Promise<string | null> =>
    new Promise((resolve) => setEncryptedPasswordPrompt({ error, resolve }))
  const answerEncryptedWorkbookPassword = (password: string | null): void => {
    const prompt = encryptedPasswordPrompt
    setEncryptedPasswordPrompt(null)
    prompt?.resolve(password)
  }
  const [changeWorkbookPasswordOpen, setChangeWorkbookPasswordOpen] = useState(false)
  const [message, setMessage] = useState('')
  const [agentEdit, setAgentEdit] = useState<{ location: string } | null>(null)
  useEffect(() => {
    if (!agentEdit) return
    const timer = window.setTimeout(() => setAgentEdit(null), 3600)
    return () => window.clearTimeout(timer)
  }, [agentEdit])
  const sheetTabActions = useMemo(
    () => createSheetTabActions({ univerRef, lazyWorkbookRef, notify: setMessage }),
    [],
  )

  const importProgress = useImportProgress()
  const [openingWorkbook, setOpeningWorkbook] = useState(
    () =>
      queuedWorkbookAtBoot ||
      new URLSearchParams(window.location.search).get('openingWorkbook') === '1',
  )
  const [emptyCsvNotice, setEmptyCsvNotice] = useState(false)

  const [zoomPercent, setZoomPercent] = useState(100)
  const [statusBarFuncs, setStatusBarFuncs] = useState<readonly StatusBarFunc[]>(() =>
    readStatusBarFuncs(localStorage),
  )
  const statusBarFuncsRef = useRef(statusBarFuncs)
  const statusBarStatsFilterRef = useRef<StatusBarStatsFilter | null>(null)
  const toggleStatusBarStat = (func: StatusBarFunc): void => {
    const next = toggleStatusBarFunc(statusBarFuncsRef.current, func)
    statusBarFuncsRef.current = next
    setStatusBarFuncs(next)
    writeStatusBarFuncs(localStorage, next)
    statusBarStatsFilterRef.current?.refresh()
  }
  const [selectionFormat, setSelectionFormat] = useState<SelectionFormat | null>(null)
  const [formatPainterActive, setFormatPainterActive] = useState(false)

  const [activeCellA1, setActiveCellA1] = useState('')

  const [aiQuote, setAiQuote] = useState<{
    focusToken: string
    label: string
    preview: SelectionPreviewSnapshot
  } | null>(null)
  const quoteEpoch = useRef(0)
  const clearAiScope = useCallback(() => {
    quoteEpoch.current++
    setAiQuote(null)
  }, [])
  useEffect(() => {
    if (!aiQuote) return
    const timer = setTimeout(clearAiScope, 15 * 60_000)
    return () => clearTimeout(timer)
  }, [aiQuote, clearAiScope])

  const [advancedFilterColumns, setAdvancedFilterColumns] = useState<
    readonly AdvancedFilterColumn[] | null
  >(null)

  const [symbolDialogOpen, setSymbolDialogOpen] = useState(false)
  const [cellsDialog, setCellsDialog] = useState<CellsMode | null>(null)
  const [screenshotDialogOpen, setScreenshotDialogOpen] = useState(false)
  const [iconsDialogOpen, setIconsDialogOpen] = useState(false)
  const [equationDialogOpen, setEquationDialogOpen] = useState(false)
  const [recommendedCharts, setRecommendedCharts] = useState<ChartRecommendations | null>(null)

  const [selectedVisual, setSelectedVisual] = useState<WorkbookVisualObject | null>(null)
  const [visualDialog, setVisualDialog] = useState<{
    kind: VisualDialogKind
    visualId: string
  } | null>(null)

  const [viewImage, setViewImage] = useState<string | null>(null)
  const visualCommandRef = useRef<(command: string, visualId: string) => void>(() => undefined)
  const [selectedTable, setSelectedTable] = useState<SelectedTableRibbon | null>(null)
  const [tableCreatedSeq, setTableCreatedSeq] = useState(0)

  const [chartDialog, setChartDialog] = useState<{ kind: ChartDialogKind; editKey: string } | null>(
    null,
  )
  const chartElement = useSyncExternalStore(
    subscribeChartElementSelection,
    getChartElementSelection,
  )

  const [, setVisualEditTick] = useState(0)

  const [slicers, setSlicers] = useState<readonly SlicerUiState[]>([])
  const [watchOpen, setWatchOpen] = useState(false)
  const [linksOpen, setLinksOpen] = useState(false)
  const [linkStatuses, setLinkStatuses] = useState<ExternalLinkRow[]>([])
  const [linksBusy, setLinksBusy] = useState(false)
  const [linksNotice, setLinksNotice] = useState<'unsaved' | null>(null)

  useEffect(() => {
    if (!linksOpen) return
    const file = lazyWorkbookRef.current?.file
    if (file === undefined || file.needsSaveAs) {

      setLinkStatuses([])
      setLinksNotice('unsaved')
      return
    }
    setLinksNotice(null)
    let cancelled = false
    void (async () => {
      try {
        const result = await window.desktopApi.listExternalLinks({ sessionId: file.sessionId })
        if (!cancelled) setLinkStatuses(result.links)
      } catch {

        if (!cancelled) setLinkStatuses([])
      }
    })()
    return () => {
      cancelled = true
    }
  }, [linksOpen])

  function refreshLinkStatuses(): void {
    const sessionId = lazyWorkbookRef.current?.file.sessionId
    if (sessionId === undefined) {
      setLinkStatuses([])
      return
    }
    void window.desktopApi
      .listExternalLinks({ sessionId })
      .then((fresh) => {
        setLinksNotice(null)
        setLinkStatuses(fresh.links)
      })
      .catch(() => setLinkStatuses([]))
  }

  const pendingExternalLinkOpsRef = useRef<ExternalLinkOps | null>(null)
  const [watchCells, setWatchCells] = useState<readonly WatchCell[]>([])
  const [calcManual, setCalcManual] = useState(false)

  const [slicerPicker, setSlicerPicker] = useState<SlicerPickerState | null>(null)

  const [timelines, setTimelines] = useState<readonly TimelineUiState[]>([])

  const [timelinePicker, setTimelinePicker] = useState<TimelinePickerState | null>(null)

  const slicersDirtyRef = useRef(false)

  const removedSlicerPartsRef = useRef<{ partPath: string; cachePath: string }[]>([])
  const menuActionRef = useRef<(action: MenuAction) => void>(() => {})

  const viewRestoreRef = useRef<{
    sheetId: string
    row: number
    column: number
    viewRow: number
    viewColumn: number
  } | null>(null)

  const handleSaveRef = useRef<
    (
      mode: 'save' | 'save-as' | 'recovery',
      quiet?: boolean,
      explicitTarget?: { path: string; overwrite: boolean },
    ) => Promise<SaveOutcome>
  >(() => Promise.resolve({ ok: false }))

  const mcpSheetHandlersRef = useRef<McpSheetHandlers | null>(null)
  const closeSaveRef = useRef<() => Promise<void>>(() => Promise.resolve())
  const commitActiveEditor = useCallback(async (): Promise<boolean> => {
    const editor = univerRef.current?.univerAPI.getActiveWorkbook() as
      ActiveCellEditor | null | undefined
    return commitActiveCellEditor(editor).catch(() => false)
  }, [])
  const refreshSelectionFormatRef = useRef<() => void>(() => {})
  const chartEditRef = useRef<(chartPath: string, edit: ChartEditData) => void>(() => {})
  const chartVectorRef = useRef<(chartPath: string, range: string) => Promise<ChartVectorRead>>(
    () => Promise.reject(new Error('Workbook not ready.')),
  )
  const shapeEditRef = useRef<(visualId: string, changes: ShapeEditChanges) => void>(() => {})

  const pivotEditContextRef = useRef<PivotEditContext | null>(null)
  const [pivotSelectionKey, setPivotSelectionKey] = useState<string | null>(null)
  const lazyPreviewRef = useRef<{
    sessionId: string
    sheetId: string
    plan: ChangePlan
  } | null>(null)

  function planContext(): PlanContext {
    return { adapterRef, univerRef, lazyWorkbookRef, lazyPreviewRef, setPreview, autoApplySafePlan }
  }

  function pivotContext(): PivotActionContext {
    return {
      univerRef,
      lazyWorkbookRef,
      pivotEditContextRef,
      slicers,
      slicerPicker,
      setSlicers,
      setSlicerPicker,
      timelines,
      timelinePicker,
      setTimelines,
      setTimelinePicker,
      markSlicersChanged: () => {
        slicersDirtyRef.current = true
      },
      recordSlicerRemoval: (control) => {
        if (control.partPath === undefined || control.cachePath === undefined) return
        removedSlicerPartsRef.current.push({
          partPath: control.partPath,
          cachePath: control.cachePath,
        })
      },
      setMessage,
      setPendingEdits,
    }
  }

  function visualContext(): VisualActionContext {
    return {
      adapterRef,
      univerRef,
      lazyWorkbookRef,
      visualDisposablesRef,
      visualInstallTimerRef,
      chartEditRef,
      chartVectorRef,
      shapeEditRef,
      setMessage,
      setRevision,
      setPreview,
      setPendingEdits,
      pivotContext,
      queueDemoVisualInstall,
      refreshLazyVisuals,
    }
  }

  function dataToolsContext(): DataToolsContext {
    return { univerRef, lazyWorkbookRef, setMessage, setPendingEdits, setAdvancedFilterColumns }
  }

  function tableDesignContext(): TableDesignContext {
    return {
      univerRef,
      lazyWorkbookRef,
      setMessage,
      setPendingEdits,
      refreshSelection: () => refreshSelectionFormatRef.current(),
      onTableCreated: () => setTableCreatedSeq((seq) => seq + 1),
    }
  }

  function pageLayoutContext(): PageLayoutContext {
    return {
      univerRef,
      lazyWorkbookRef,
      setMessage,
      setPendingEdits,
      refreshPageBreakPreview,
      requestVisualInstall: () => {
        const runtime = univerRef.current
        if (!runtime) return
        queueVisualInstall(
          runtime,
          lazyWorkbookRef,
          visualDisposablesRef,
          visualInstallTimerRef,
          chartEditRef,
          chartVectorRef,
          shapeEditRef,
        )
      },
      runOps: runUiOps,
    }
  }

  const headlessExportStartedRef = useRef(false)
  useEffect(() => {
    if (headlessExportStartedRef.current) return
    headlessExportStartedRef.current = true
    void (async () => {
      const outPath = (await window.desktopApi?.consumeHeadlessExport?.()) ?? null
      if (!outPath) return
      const report = await runHeadlessRendererExport(
        outPath,
        async () => {
          await pollUntilReady(() => lazyWorkbookRef.current !== null, 'no workbook opened', {
            timeoutMs: 300_000,
          })

          await pollUntilReady(
            () => {
              const state = lazyWorkbookRef.current
              if (!state) return false
              if (state.flags.preloadComplete) return true
              const runtime = univerRef.current
              if (runtime && !state.flags.preloadRunning) {
                void startFullLoad(runtime, lazyWorkbookRef, setMessage)
              }
              return false
            },
            'workbook never finished loading',
            { timeoutMs: 540_000, pollMs: 500 },
          )
        },
        (target) => handleExportPdfImpl(pageLayoutContext(), target),
      )
      window.desktopApi?.headlessExportDone?.(report)
    })()
    // eslint-disable-next-line react-hooks/exhaustive-deps -- runs once per renderer; reads the latest state through refs
  }, [])

  function csvExportContext(): CsvExportContext {
    return {
      univerRef,
      lazyWorkbookRef,
      setMessage,
      requestSaveAs: () => void handleSaveRef.current('save-as'),
    }
  }

  function saveContext(): SaveContext {
    return {
      univerRef,
      lazyWorkbookRef,
      setMessage,
      openLazyWorkbook,
      setPendingEdits,
      forceWriteBack: () => checkpointDirtyRef.current,
      readCells: (addresses, sheetId) => readCellsImpl(readContext(), addresses, sheetId),

      redactionStates: () =>
        loadedRedactionStatesRef.current === null ? null : redactionStatesRef.current,
      slicerState: () => {

        if (!slicersDirtyRef.current) return null
        const nativeSlicers = nativeCheckpointUiRef.current.slicers
        if (nativeSlicers.length === 0 && removedSlicerPartsRef.current.length === 0) {
          return null
        }
        return {
          slicers: nativeSlicers.map((slicer) => ({
            sheetId: slicer.sheetId,
            pivotPath: slicer.pivotPath,
            sourceName: slicer.fieldName,
            caption: slicer.caption ?? slicer.fieldName,
            ...(slicer.name === undefined ? {} : { name: slicer.name }),
            ...(slicer.partPath === undefined ? {} : { partPath: slicer.partPath }),
            ...(slicer.cachePath === undefined ? {} : { cachePath: slicer.cachePath }),
            ...(slicer.cacheName === undefined ? {} : { cacheName: slicer.cacheName }),
            items: slicer.members.map((member) => ({
              x: member.x,
              selected: slicer.selected.includes(member.member),
            })),
          })),
          removals: removedSlicerPartsRef.current.map((removal) => ({ ...removal })),
        }
      },
      externalLinkOps: () => pendingExternalLinkOpsRef.current,
      stashViewRestore: (view) => {
        viewRestoreRef.current = view
      },
    }
  }

  function visualSyncContext(): VisualSyncContext {
    return {
      adapterRef,
      univerRef,
      lazyWorkbookRef,
      chartSyncRef,
      setMessage,
      refreshLazyVisuals,
      refreshDemoVisuals,
    }
  }

  function visualArrangeContext(): VisualArrangeContext {
    return {
      univerRef,
      lazyWorkbookRef,
      shapeEditRef,
      setMessage,
      refreshLazyVisuals,
      setPendingEdits,
      openDialog: (kind, visualId) => setVisualDialog({ kind, visualId }),
      resyncChart: (state, editKey) => queueChartRefResync(visualSyncContext(), state, editKey),
      refreshCellImages: () => {
        const runtime = univerRef.current
        if (runtime) {
          queueSparklineInstall(
            runtime,
            lazyWorkbookRef,
            sparklineDisposablesRef,
            sparklineTimerRef,
          )
        }
      },
    }
  }
  visualCommandRef.current = (command, visualId) =>
    handleVisualCommand(visualArrangeContext(), command, visualId)

  function proposeOperations(
    operations: readonly WorkbookOperation[],
    summary: string,
  ): { ok: true; plan: ChangePlan } | { ok: false; error: string } {
    return proposeOperationsImpl(planContext(), operations, summary)
  }

  const workbookOpeningRef = useRef(false)
  const importCancelledRef = useRef(false)

  useEffect(
    () =>
      window.desktopApi?.onWorkbookRenamed?.((newName) => {
        setWorkbookFile((prev) => (prev ? { ...prev, name: newName } : prev))
      }) ?? (() => undefined),
    [],
  )

  useEffect(
    () =>
      window.desktopApi?.onSidecarCrashed?.(() => {
        noteSidecarCrash()
      }) ?? (() => undefined),
    [],
  )

  useEffect(() => {
    setVisualSelectionListener({
      select: (visual) =>
        setSelectedVisual((current) => (current?.id === visual.id ? current : visual)),
      deselect: () => setSelectedVisual(null),
    })
    setChartDialogListener((editKey, dialog) => setChartDialog({ kind: dialog, editKey }))
    setVisualCommandListener((command, visualId) => visualCommandRef.current(command, visualId))
    return () => {
      setVisualSelectionListener(null)
      setChartDialogListener(null)
      setVisualCommandListener(null)
    }
  }, [])

  useEffect(() => {
    if (!selectedVisual) setChartDialog(null)
  }, [selectedVisual])

  function handleAiCitation(href: string): void {
    const ref = parseSheetNavHref(href)
    if (ref === null) return
    const error = goToReferenceImpl(dataToolsContext(), ref)
    if (error !== null) setMessage(error)
  }

  function readContext(): WorkbookReadContext {
    return { univerRef, lazyWorkbookRef, adapterRef, redactionIndexRef }
  }
  const nativeCheckpointUiRef = useRef({ slicers, timelines, calcManual, watchCells })
  nativeCheckpointUiRef.current = { slicers, timelines, calcManual, watchCells }
  const nativeSaveContextRef = useRef(saveContext)
  nativeSaveContextRef.current = saveContext
  const nativeAuthorityRef = useRef<ReturnType<typeof createNativeSheetsLiveAuthority> | null>(null)
  const nativeCheckpointCallbacksRef = useRef({
    capture: () => ({}) as Record<string, unknown>,
    restore: (_side: Record<string, unknown>) => {},
    beforeRestore: () => {},
    restoredDirty: () => {},
  })
  nativeCheckpointCallbacksRef.current = {
    capture: () => ({
      redactions: redactionStatesRef.current,
      loadedRedactions: loadedRedactionStatesRef.current,
      ...nativeCheckpointUiRef.current,
      slicersDirty: slicersDirtyRef.current,
      removedSlicers: removedSlicerPartsRef.current,
      externalLinks: pendingExternalLinkOpsRef.current,
      threads: threadStore.nativeSnapshot(),
    }),
    restore: (side) => {
      const copy = structuredClone(side)
      redactionStatesRef.current = copy.redactions as readonly SheetRedactionState[]
      loadedRedactionStatesRef.current = copy.loadedRedactions as
        readonly SheetRedactionState[] | null
      const ui = {
        slicers: copy.slicers as readonly SlicerUiState[],
        timelines: copy.timelines as readonly TimelineUiState[],
        calcManual: copy.calcManual as boolean,
        watchCells: copy.watchCells as readonly WatchCell[],
      }
      nativeCheckpointUiRef.current = ui
      setSlicers(ui.slicers)
      setTimelines(ui.timelines)
      setCalcManual(ui.calcManual)
      setWatchCells(ui.watchCells)
      slicersDirtyRef.current = copy.slicersDirty as boolean
      removedSlicerPartsRef.current = copy.removedSlicers as {
        partPath: string
        cachePath: string
      }[]
      pendingExternalLinkOpsRef.current = copy.externalLinks as ExternalLinkOps | null
      threadStore.restoreNativeSnapshot(
        copy.threads as ReturnType<typeof threadStore.nativeSnapshot>,
      )
      if (loadedRedactionStatesRef.current === null) {
        redactionIndexRef.current = redactionSessionFor(
          { status: 'unreadable', error: 'Checkpoint source has no complete redaction index' },
          [],
          t,
        ).index
      } else rebuildRedactionIndex()
    },
    beforeRestore: () => {
      if (visualInstallTimerRef.current) clearTimeout(visualInstallTimerRef.current)
      if (demoVisualInstallTimerRef.current) clearTimeout(demoVisualInstallTimerRef.current)
      disposeVisuals(visualDisposablesRef.current)
      disposeVisuals(demoVisualDisposablesRef.current)
      for (const id of pageBreakLayersRef.current.keys()) disposePageBreakLayers(id)
      setSelectedVisual(null)
      setChartDialog(null)
    },
    restoredDirty: () => {
      checkpointDirtyRef.current = true
      const state = lazyWorkbookRef.current
      if (state) refreshLazyVisuals(state)
      else refreshDemoVisuals()
      setPendingEdits(Math.max(1, state ? journalSize(state.editJournal) : 1))
      recomputeSheetContent()
    },
  }

  useEffect(() => {
    if (!window.agentWorkspace) return
    const authority = createNativeSheetsLiveAuthority({
      context: readContext,
      skillDeps: sheetsSkillDeps,
      renderPdf: async () => {
        const payload = await workbookPrintPayload(pageLayoutContext(), { preparing: t('appPdfRendering'), failed: t('appPdfExportFailed'), notLoaded: t('appPdfNeedsFullLoad') }, true)
        if (!payload) throw new Error('Workbook print data is unavailable')
        return window.desktopApi.renderAgentPdf(payload)
      },
      isEditing: () => editingCellRef.current,
      changed: setPendingEdits,
      cellsCommitted: (location) => setAgentEdit({ location }),
      captureSavePayload: () => captureWorkbookSaveRequest(nativeSaveContextRef.current()).request,
      saveGate: saveGateRef.current,
      forceDirty: () => checkpointDirtyRef.current,
      nativeSaved: () => { checkpointDirtyRef.current = false },
      checkpointSide: {
        capture: () => nativeCheckpointCallbacksRef.current.capture(),
        restore: (side) => nativeCheckpointCallbacksRef.current.restore(side),
        beforeRestore: () => nativeCheckpointCallbacksRef.current.beforeRestore(),
        restoredDirty: () => nativeCheckpointCallbacksRef.current.restoredDirty(),
      },
    })
    nativeAuthorityRef.current = authority
    clearAiScope()
    const unsubscribe = registerAgentWorkspaceAuthority(
      window.agentWorkspace,
      authority,
      () => authority.dispose(),
    )
    return () => {
      unsubscribe()
      authority.dispose()
      if (nativeAuthorityRef.current === authority) nativeAuthorityRef.current = null
    }
  }, [])

  function rebuildRedactionIndex(): void {
    const journal = lazyWorkbookRef.current?.editJournal
    if (!journal) return
    const sheets = getActiveSheetInfo().sheets
    const idByName = new Map(sheets.map((sheet) => [sheet.name, sheet.id]))
    const onScreen = statesOnScreen(redactionStatesRef.current, (name) => {
      const id = idByName.get(name)
      return id === undefined ? [] : (journal.structuralOps.get(id) ?? [])
    })
    redactionIndexRef.current = indexFor(onScreen, sheets)
    clearAiScope()
    refreshSelectionFormatRef.current()
  }

  function getActiveSheetInfo(): ActiveSheetInfo {
    return getActiveSheetInfoImpl(readContext())
  }

  const watchStructuralEditsForMarks = (): void => {
    const api = univerRef.current?.univerAPI
    if (!api) return
    api.onCommandExecuted((command: { id?: string }) => {
      if (!command?.id || !STRUCTURAL_EDIT_COMMAND_PATTERN.test(command.id)) return
      rebuildRedactionIndex()
    })
  }

  function onRedactSelection(request: SelectionRequest) {
    const state = lazyWorkbookRef.current
    if (!state) return
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
    const sheetName = workbook?.getSheetBySheetId(request.sheetId)?.getSheetName()
    const intent = redactIntentFor(request, redactionIndexRef.current ?? NO_REDACTIONS, (id) =>
      workbook?.getSheetBySheetId(id)?.getSheetName(),
    )
    if (intent.kind === 'ignore') return
    if (intent.kind === 'clear') {

      const clearOps = lazyWorkbookRef.current?.editJournal.structuralOps.get(request.sheetId) ?? []
      const clearRow = screenToFile(clearOps, 'row', intent.mark.startRow)
      const clearEndRow = screenToFile(clearOps, 'row', intent.mark.endRow)
      const clearCol = screenToFile(clearOps, 'column', intent.mark.startColumn)
      const clearEndCol = screenToFile(clearOps, 'column', intent.mark.endColumn)

      const marked =
        clearRow === null || clearEndRow === null || clearCol === null || clearEndCol === null
          ? undefined
          : redactionStatesRef.current
              .find((entry) => entry.sheetName === intent.sheetName)
              ?.marks.find(
                (mark) =>
                  mark.startRow === clearRow &&
                  mark.endRow === clearEndRow &&
                  mark.startColumn === clearCol &&
                  mark.endColumn === clearEndCol,
              )
      const next =
        clearRow === null || clearEndRow === null || clearCol === null || clearEndCol === null
          ? redactionStatesRef.current
          : clearMark(redactionStatesRef.current, intent.sheetName, {
              ...intent.mark,
              startRow: clearRow,
              endRow: clearEndRow,
              startColumn: clearCol,
              endColumn: clearEndCol,
            })
      redactionStatesRef.current = next
      rebuildRedactionIndex()

      if (marked && workbook) {
        try {
          restoreCellFill(
            univerRef.current!,
            request.sheetId,
            workbook.getSheetBySheetId(request.sheetId)!.getRange(a1Of(intent.mark)) as never,
            marked.previousFill,
            workbook.getId(),
          )
        } catch {

        }
      }
      return
    }

    let seed = ''
    if (request.isSingleCell) {
      try {
        seed =
          (
            workbook
              ?.getSheetBySheetId(request.sheetId)
              ?.getRange(`${columnLabel(request.startColumn)}${request.startRow + 1}`)
              .getValue() as string | undefined
          )?.slice(0, 24) ?? ''
      } catch {

      }
    }
    setRedactDialog({ ...intent.dialog, seed })
    if (sheetName === undefined) setRedactDialog(null)
  }

  function onRedactConfirm(label: string) {
    const pending = redactDialog
    setRedactDialog(null)
    if (!pending) return
    const clean = sanitizeLabel(label)
    if (!clean) return
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getSheetBySheetId(pending.sheetId)

    const ops = lazyWorkbookRef.current?.editJournal.structuralOps.get(pending.sheetId) ?? []
    const startRow = screenToFile(ops, 'row', pending.startRow)
    const endRow = screenToFile(ops, 'row', pending.endRow)
    const startColumn = screenToFile(ops, 'column', pending.startColumn)
    const endColumn = screenToFile(ops, 'column', pending.endColumn)
    if (startRow === null || endRow === null || startColumn === null || endColumn === null) {
      showToast(t('redactNeedsSavedRow'), 'error')
      return
    }
    const inFile = { startRow, endRow, startColumn, endColumn }

    let mark: MarkKey & { label: string; previousFill: string | null } = {
      ...inFile,
      label: clean,
      previousFill: null,
    }
    try {
      if (worksheet) {
        mark = buildMark(worksheet, a1Of(pending), clean, {
          startRow: pending.startRow,
          endRow: pending.endRow,
          startColumn: pending.startColumn,
          endColumn: pending.endColumn,
        })

        mark = { ...mark, ...inFile }
      }
    } catch {

    }
    const next = addMark(redactionStatesRef.current, pending.sheetName, mark)
    redactionStatesRef.current = next

    rebuildRedactionIndex()
  }

  function a1Of(area: {
    startRow: number
    endRow: number
    startColumn: number
    endColumn: number
  }): string {
    return (
      `${columnLabel(area.startColumn)}${area.startRow + 1}:` +
      `${columnLabel(area.endColumn)}${area.endRow + 1}`
    )
  }

  function sheetsSkillDeps(): SheetsSkillDeps {
    return {
      getActiveSheetInfo,
      aggregateRange: (sheetId, bounds) => aggregateWorkbookRange(readContext(), sheetId, bounds),
      ensureRangeLoaded: async (range, sheetId) => {
        const state = lazyWorkbookRef.current
        if (!state) return true

        if (state.flags.preloadComplete) return true
        const runtime = univerRef.current
        const workbook = runtime?.univerAPI.getActiveWorkbook()
        const worksheet =
          sheetId === undefined ? workbook?.getActiveSheet() : workbook?.getSheetBySheetId(sheetId)
        if (!runtime || !worksheet) return false

        if (!state.file.sheets.some((sheet) => sheet.id === worksheet.getSheetId())) return true

        if (rangeCellCount(range) > MAX_READ_RANGE_CELLS) return false
        return ensureLazyRangeLoaded(runtime, lazyWorkbookRef, worksheet, range, setMessage)
      },
      readCells: (addresses, sheetId) => readCellsImpl(readContext(), addresses, sheetId),
      readFormats: (addresses, sheetId) => readFormatsImpl(readContext(), addresses, sheetId),
      readSheetFeatures: (sheetId) => readSheetFeaturesImpl(readContext(), sheetId),
      findCells: (options) => findWorkbookCells(readContext(), options),
      selectRange: (sheetId, bounds) =>
        selectWorkbookRange(readContext(), sheetId, bounds, setMessage),
      tracePrecedents: (sheetId, address) =>
        traceWorkbookPrecedents(readContext(), sheetId, address),
      traceDependents: (sheetId, address) =>
        traceWorkbookDependents(readContext(), sheetId, address),
      redactions: () => redactionIndexRef.current ?? NO_REDACTIONS,
      proposeOperations,
      createDocument: (request) => createAiDocument({ univerRef, lazyWorkbookRef }, request),
    }
  }

  useEffect(() => {

    const prefersDark = window.matchMedia('(prefers-color-scheme: dark)')
    const isDarkTheme = () => {
      const docAttr = document.documentElement.getAttribute('data-doc-theme')
      if (docAttr === 'dark') return true
      if (docAttr === 'light') return false
      return (
        document.documentElement.getAttribute('data-theme') === 'dark' ||
        (!document.documentElement.hasAttribute('data-theme') && prefersDark.matches)
      )
    }
    const runtime = createUniver({

      theme: greenTheme,
      darkMode: isDarkTheme(),
      locale: LocaleType.EN_US,
      locales: {
        [LocaleType.EN_US]: mergeLocales(
          UniverPresetSheetsCoreEnUS,
          UniverPresetSheetsConditionalFormattingEnUS,
          UniverPresetSheetsFilterEnUS,
          UniverPresetSheetsDataValidationEnUS,
          UniverPresetSheetsNoteEnUS,
          UniverPresetSheetsFindReplaceEnUS,
          UniverPresetSheetsSortEnUS,
          UniverPresetSheetsTableEnUS,
          numberAsTextAlertLocale(UniverPresetSheetsCoreEnUS),

          hideFromAiLocale(
            insertRowsBelowLocale(numberAsTextAlertLocale(UniverPresetSheetsCoreEnUS)),
            'en',
          ),
        ),
      },
      presets: [
        UniverSheetsCorePreset({
          container: 'univer-container',

          header: true,
          toolbar: false,
          contextMenu: true,
          formulaBar: true,
          footer: {
            sheetBar: true,
            statisticBar: true,
            menus: true,

            zoomSlider: false,
          },
          statusBarStatistic: true,

          sheets: { isRowStylePrecedeColumnStyle: true },
        }),
        UniverSheetsDrawingPreset(),
        UniverSheetsConditionalFormattingPreset(),
        UniverSheetsFilterPreset(),
        UniverSheetsDataValidationPreset(),
        UniverSheetsNotePreset(),
        UniverSheetsFindReplacePreset(),
        UniverSheetsSortPreset(),
        UniverSheetsTablePreset(),

        { plugins: [[UniverSheetsTableUIPlugin, { hideAnchor: true }]] },
      ],
    })

    installFilterRangeOutlineSuppression(runtime)
    installVeryHiddenSheetGuard(runtime, lazyWorkbookRef)
    loadSnapshotIntoUniver(runtime, initialSnapshot, 'new-workbook', 'Untitled')
    univerRef.current = runtime

    if ((window as unknown as Record<string, unknown>).__neuproseDebugHooks === true) {
      ;(window as unknown as Record<string, unknown>).__neuproseSpareViewReady = () =>
        runtime.univerAPI.getCurrentLifecycleStage() ===
        runtime.univerAPI.Enum.LifecycleStages.Steady
    }

    installInjectorResolutionGuard(runtime)

    const findRevealDispose = installFindRevealFix(runtime)

    const gridGrowthDispose = installGridGrowth(runtime)

    const wrapMeasureDisposable = installWrapMeasureLifecycle(runtime)

    const themeService = runtime.univer.__getInjector().get(ThemeService)
    const applyUniverDark = () => {
      themeService.setDarkMode(isDarkTheme())
      crossHighlightRef.current?.refresh()
    }
    const offThemeChanged = window.desktopApi?.onThemeChanged?.(applyUniverDark)
    const offDocThemeChanged = window.desktopApi?.onDocumentThemeChanged?.(applyUniverDark)
    prefersDark.addEventListener('change', applyUniverDark)

    const undoRedoService = runtime.univer.__getInjector().get(IUndoRedoService)
    const undoRedoSub = undoRedoService.undoRedoStatus$.subscribe(
      ({ undos, redos }: { undos: number; redos: number }) =>
        setUniverHist({ canUndo: undos > 0, canRedo: redos > 0 }),
    )

    installJournalSuppressionUndoFilter()

    installLoadAutoHeightGate()
    installBorderOverflowExclusionFix()
    installCfEmptySheetFastPath()
    installOtherFormulaAnchor()
    installCellClipAnchorFix()

    installMergeBorderFix()

    installThickBorderFix()

    installRtlTextDirectionFix()

    installRtlGridMirror()

    installRightToLeftCommand(runtime)
    installRichTextBidiFix()

    installCenterContinuousRender()
    installExcelFilterButton()

    installLongTextRender()

    installVertAlignRender()
    installAutofitWrapBudget()

    installAutofitLinePitch()
    installHeaderUnhideDebounce()

    installCopyAnimationIdle()
    installNumberAsTextAlertSeverity()
    installForceStringMarkGate(runtime.univer.__getInjector().get(SheetInterceptorService))

    installFormulaStreamHold(runtime)

    void window.desktopApi?.consumeNewBlankWorkbook?.()

    void window.desktopApi?.hasQueuedWorkbook?.().then((queued) => {
      if (queued) void handleInspectWorkbook()
    })

    const dateTextDisposable = runtime.univer
      .__getInjector()
      .get(SheetInterceptorService)
      .intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
        priority: 11,
        effect: InterceptorEffectEnum.Style,
        handler: (cell, _position, next) => {
          if (cell?.t === CellValueType.STRING && typeof cell.v === 'string') {
            if (dateTextKind(cell.v) === 'date-like') return next({ ...cell, t: undefined })
          }
          return next(cell)
        },
      })

    const filteredCopyDisposable = installFilteredCopyHook(runtime)

    const sortFormulaRefsDisposable = installSortFormulaRefs(runtime)

    const tsvClipboardDisposable = installTsvClipboardFix(runtime)

    const formulaViewDisposable = installFormulaViewInterceptor(runtime, lazyWorkbookRef)

    const formulaTextDisposable = installFormulaTextInterceptor(runtime, lazyWorkbookRef)

    const formulaBarAutosizeDisposable = installFormulaBarAutosize(runtime)
    const fxButtonDisposable = installFxButtonHook(runtime)

    const pickRelayDisposable = installWorkbookPickRelay(runtime)

    const cachedValueDisposable = installCachedValueFallbackInterceptor(runtime, lazyWorkbookRef)

    const formulaNewlineDisposable = installFormulaNewlineDisplay(runtime)

    const functionProbeDisposable = installSupportedFunctionProbe(runtime)

    const numberFormatFixDisposable = installNumberFormatFix(
      runtime,
      () => lazyWorkbookRef.current?.file.date1904 === true,
    )
    const errorAlignDisposable = installErrorValueAlignment(runtime)
    const tableFillDisposable = installTableFillDisplay(runtime)

    const cellFilenameDisposable = installCellFilenameFunction(runtime, () => {
      const file = lazyWorkbookRef.current?.file

      return file && !file.needsSaveAs ? (file.csvPath ?? file.path ?? null) : null
    })

    const rateFallbackDisposable = installRateFallback(runtime)

    const ifsEmptySetDisposable = installIfsEmptySetFix(runtime)

    const criteriaCompareCacheDisposable = installCriteriaCompareCacheFix()

    const formulaLexerFixDisposable = installFormulaLexerFix(runtime)

    const sheetRenameFixDisposable = installSheetRenameFix()

    const selectionWrapGuardDisposable = installSelectionWrapGuard(runtime)

    const arrowCollapseDisposable = installArrowCollapse(runtime)
    const sheetProtectionDisposable = installSheetProtectionGuard(runtime, {
      getState: () => lazyWorkbookRef.current,
      notify: (message) => {
        setMessage(message)
        showToast(message, 'error')
      },
    })
    const ctrlDragFillDisposable = installCtrlDragFill(runtime)

    const redactMenuDisposable = installRedactMenu(runtime, onRedactSelection)

    const contextSubmenuReopenDisposable = installContextSubmenuReopenFix()

    installMenuInputEnter(runtime)
    const cellContextMenuDisposable = installCellContextMenu(runtime)

    installClipboardAnchorTile(runtime)

    const multiRowAutofitDisposable = installMultiRowAutofit(runtime)
    const formatPainterDisposable = installFormatPainter(runtime, (active, turnedOff) => {
      setFormatPainterActive(active)
      if (turnedOff) setMessage('')
    })

    registerExcelJumpNav(runtime)

    registerEditorWordJump(runtime)

    registerExcelShortcuts(
      runtime,
      (subUnitId) => {
        const state = lazyWorkbookRef.current
        if (!state) return null
        const sheet = state.file.sheets.find((candidate) => candidate.id === subUnitId)
        if (!sheet || sheet.rowCount <= 0 || sheet.columnCount <= 0) return null

        const ops = state.editJournal.structuralOps.get(subUnitId) ?? []
        const row = lastSurvivingScreenLine(ops, 'row', sheet.rowCount - 1)
        const column = lastSurvivingScreenLine(ops, 'column', sheet.columnCount - 1)
        return row !== null && column !== null ? { row, column } : null
      },
      setCellsDialog,
    )

    const cfFormulaFoldDisposable = installCfFormulaFold(runtime)

    const cfDisplayKeyDisposable = installCfDisplayKeyCompare(runtime)

    const nullResultDisposable = installFormulaNullResultFix(runtime)

    const copyMaterializeDisposable = installCopyMaterialize(runtime, lazyWorkbookRef, setMessage)
    statusBarStatsFilterRef.current = installStatusBarStatsFilter(
      runtime,
      () => statusBarFuncsRef.current,
    )

    const statusBarFileStatsDisposable = installStatusBarFileStats({
      runtime,
      lazyWorkbookRef,
      aggregate: (sheetId, bounds) =>
        aggregateWorkbookRange(readContext(), sheetId, bounds, { skipFileHiddenRows: true }),
    })

    const dataValidationChromeDisposable = installActiveCellDataValidationChrome(runtime)

    const dataValidationMarkerDisposable = installInvalidDataMarkerSuppression(runtime)
    const threadedCommentDisposable = installThreadedCommentAffordances(runtime, {
      theme: () => (isDarkTheme() ? 'dark' : 'light'),
      onHover: setThreadHover,
    })

    const notePopupCardDisposable = installNotePopupCard(runtime, {
      picturesAt: notePictureAt,
      onCard: setNotePopupCard,
    })
    threadStore.onChange = (sheetId) => {
      const state = lazyWorkbookRef.current
      if (!state) return
      recordNoteChange(state.editJournal, sheetId)
      setPendingEdits(journalSize(state.editJournal))
    }
    void window.desktopApi.getUserDisplayName?.().then((name) => threadStore.setAuthor(name))
    const offAuthorChanged = window.desktopApi.onUserDisplayNameChanged?.((name) =>
      threadStore.setAuthor(name),
    )

    void applyUniverLocale(runtime, getLang())

    const ruleDetailDisposable = installRuleDetail(runtime)

    const lazyFindDisposable = installLazyFindBridge({ runtime, lazyWorkbookRef, setMessage })

    const replaceAutoSearchDisposable = installReplaceAutoSearch(
      runtime.univer.__getInjector().get(IFindReplaceService),
    )

    setFindReplaceService(runtime.univer.__getInjector().get(IFindReplaceService))

    crossHighlightRef.current = installCrossHighlight(runtime, {
      theme: () => (isDarkTheme() ? 'dark' : 'light'),
    })
    const gutterHost = document.querySelector<HTMLElement>('.workbook-area')
    outlineGutterRef.current = gutterHost
      ? installOutlineGutter({
          runtime,
          host: gutterHost,
          state: () => lazyWorkbookRef.current,
          onToggleGroup: (axis, group, collapsed) =>
            toggleOutlineGroup(dataToolsContext(), axis, group, collapsed),
          onLevel: (axis, level) => showOutlineLevel(dataToolsContext(), axis, level),
        })
      : null
    const scrollDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.Scroll,
      (params) => {
        const { worksheet } = params

        const eventStart = params as { sheetViewStartRow?: number; sheetViewStartColumn?: number }
        void loadVisibleRange(
          runtime,
          lazyWorkbookRef,
          worksheet,
          setMessage,
          typeof eventStart.sheetViewStartRow === 'number' &&
            typeof eventStart.sheetViewStartColumn === 'number'
            ? { row: eventStart.sheetViewStartRow, column: eventStart.sheetViewStartColumn }
            : undefined,
        )
        let visible: ReturnType<typeof worksheet.getVisibleRange>
        try {
          visible = worksheet.getVisibleRange()
        } catch {

          return
        }
        const viewportKey = visible
          ? `${worksheet.getSheetId()}:${visible.startRow}:${visible.endRow}:${visible.startColumn}:${visible.endColumn}`
          : worksheet.getSheetId()
        if (visualViewportKeyRef.current === viewportKey) return
        visualViewportKeyRef.current = viewportKey
        queueVisualInstall(
          runtime,
          lazyWorkbookRef,
          visualDisposablesRef,
          visualInstallTimerRef,
          chartEditRef,
          chartVectorRef,
          shapeEditRef,
        )
        queueSparklineInstall(runtime, lazyWorkbookRef, sparklineDisposablesRef, sparklineTimerRef)
      },
    )
    const zoomDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.SheetZoomChanged,
      ({ worksheet }) => {
        setZoomPercent(Math.round(worksheet.getZoom() * 100))
      },
    )

    const syncCellEditorPending = (): void => {
      const state = lazyWorkbookRef.current
      window.desktopApi?.notifyPendingEdits?.(
        pendingEditsForClose(state ? journalSize(state.editJournal) : 0, editingCellRef.current),
      )
    }
    const editStartDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.SheetEditStarted,
      () => {
        editingCellRef.current = true
        document.getElementById('univer-container')?.classList.add('sheet-cell-editing')
        syncCellEditorPending()
      },
    )
    const editEndDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.SheetEditEnded,
      () => {
        editingCellRef.current = false
        document.getElementById('univer-container')?.classList.remove('sheet-cell-editing')
        syncCellEditorPending()
      },
    )
    const sheetDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.ActiveSheetChanged,
      ({ activeSheet }) => {
        setActiveSheetId(activeSheet.getSheetId())
        void loadVisibleRange(runtime, lazyWorkbookRef, activeSheet, setMessage)

        applyShowFormulasView(runtime, lazyWorkbookRef.current, activeSheet.getSheetId())

        setZoomPercent(Math.round(activeSheet.getZoom() * 100))
        refreshSelectionFormatRef.current()
        visualViewportKeyRef.current = ''
        if (!lazyWorkbookRef.current) {
          queueDemoVisualInstall(runtime)
        }
        queueVisualInstall(
          runtime,
          lazyWorkbookRef,
          visualDisposablesRef,
          visualInstallTimerRef,
          chartEditRef,
          chartVectorRef,
          shapeEditRef,
        )
        queueSparklineInstall(runtime, lazyWorkbookRef, sparklineDisposablesRef, sparklineTimerRef)
      },
    )
    const editDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.BeforeSheetEditStart,
      (event) => {
        const state = lazyWorkbookRef.current
        if (!state) return
        const sheetId = event.worksheet.getSheetId()
        const sheet = state.file.sheets.find((candidate) => candidate.id === sheetId)
        if (!sheet) return

        if (
          sheet.pivotRanges.some(
            (range) =>
              event.row >= range.startRow &&
              event.row <= range.endRow &&
              event.column >= range.startColumn &&
              event.column <= range.endColumn,
          )
        ) {
          event.cancel = true
          setMessage(t('appPivotCellNoEdit'))
          return
        }

        if (state.flags.preloadComplete) return

        const ops = state.editJournal.structuralOps.get(sheetId) ?? []
        const beyondData =
          event.row >= sheet.rowCount + netAxisDelta(ops, 'row') ||
          event.column >= sheet.columnCount + netAxisDelta(ops, 'column')
        const journalOwned =
          ops.length > 0 &&
          (screenToFile(ops, 'row', event.row) === null ||
            screenToFile(ops, 'column', event.column) === null)
        const loaded = state.loadedRanges.get(sheetId)
        const inLoaded =
          loaded !== undefined &&
          event.row >= loaded.startRow &&
          event.row <= loaded.endRow &&
          event.column >= loaded.startColumn &&
          event.column <= loaded.endColumn
        const inFrozen =
          loaded !== undefined &&
          (event.row < (sheet.freeze?.frozenRows ?? 0) ||
            event.column < (sheet.freeze?.frozenColumns ?? 0))
        if (!beyondData && !journalOwned && !inLoaded && !inFrozen) {
          event.cancel = true
          setMessage(t('appAreaStreaming'))
        }
      },
    )
    const calcEndDisposable = runtime.univerAPI.getFormula().calculationEnd((executed) => {
      if (executed === FormulaExecutedStateType.SUCCESS) {
        flushPendingChartDataSync(visualSyncContext())
      }
    })
    const journalDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.CommandExecuted,
      (event) => {
        if (journalSuppression.active) return

        const options = event.options as { fromFormula?: boolean } | undefined
        if (options?.fromFormula) return

        if (event.id === COPY_SHEET_COMMAND) {
          pendingCopySource = undefined
          return
        }
        const rowColumn = ROW_COLUMN_MUTATIONS[event.id]
        const merge = MERGE_MUTATIONS[event.id]
        const axisAttr = AXIS_ATTR_MUTATIONS[event.id]
        if (
          event.id !== SET_RANGE_VALUES_MUTATION &&
          event.id !== SET_NUMFMT_MUTATION &&
          event.id !== REMOVE_NUMFMT_MUTATION &&
          !rowColumn &&
          !merge &&
          !axisAttr &&
          !SHEET_LIFECYCLE_MUTATIONS.has(event.id) &&
          event.id !== REORDER_RANGE_MUTATION &&
          !FILTER_MUTATIONS.has(event.id) &&
          !CF_MUTATIONS.has(event.id) &&
          !DV_MUTATIONS.has(event.id) &&
          !DEFINED_NAME_MUTATIONS.has(event.id) &&
          !NOTE_MUTATIONS.has(event.id) &&
          event.id !== MOVE_RANGE_MUTATION &&
          event.id !== MOVE_ROWS_MUTATION &&
          event.id !== SET_FROZEN_MUTATION &&
          event.id !== TOGGLE_GRIDLINES_MUTATION &&
          event.id !== SET_RIGHT_TO_LEFT_MUTATION &&
          event.id !== SET_ZOOM_OPERATION &&
          event.id !== SET_ZOOM_COMMAND
        ) {
          return
        }
        // Background hydration and viewport changes do not edit the quoted cells.
        // Invalidate frozen quotes on the same persisted edits that the journal records.
        clearAiScope()
        const state = lazyWorkbookRef.current
        if (event.id === SET_RIGHT_TO_LEFT_MUTATION) {
          const rtl = event.params as
            | { unitId?: string; subUnitId?: string; rightToLeft?: number }
            | undefined
          const workbook = runtime.univerAPI.getActiveWorkbook()
          if (!workbook || rtl?.unitId !== workbook.getId() || !rtl?.subUnitId ||
              rtl.rightToLeft === undefined) return
          const rightToLeft = rtl.rightToLeft === 1
          if (state && rtl.unitId === `file-${state.file.sha256}` &&
              !isSheetRemoved(state.editJournal, rtl.subUnitId)) {
            recordPageSetup(state.editJournal, rtl.subUnitId, { rightToLeft })
            setPendingEdits(journalSize(state.editJournal))
          }
          if (workbook.getActiveSheet()?.getSheetId() === rtl.subUnitId) {
            refreshSheetRender(runtime, rtl.subUnitId)
            setMessage(t(rightToLeft ? 'appRightToLeftOn' : 'appRightToLeftOff'))
          }
          return
        }
        if (!state) {

          if (event.id === SET_RANGE_VALUES_MUTATION) {
            const demoParams = event.params as
              { subUnitId?: string; cellValue?: unknown } | undefined
            const bounds = cellValueBounds(demoParams?.cellValue)
            if (demoParams?.subUnitId && bounds) queueChartDataSync(demoParams.subUnitId, bounds)
          }
          return
        }
        const params = event.params as
          | {
              unitId?: string
              subUnitId?: string
              cellValue?: unknown
              range?: IRange
              ranges?: IRange[]
              order?: Record<number, number>
              name?: string
              sheet?: { id?: string; name?: string }
            }
          | undefined
        if (params?.unitId !== `file-${state.file.sha256}`) return
        if (SHEET_LIFECYCLE_MUTATIONS.has(event.id)) {
          if (event.id === 'sheet.mutation.insert-sheet') {
            const { id, name } = params.sheet ?? {}
            if (typeof id === 'string' && typeof name === 'string') {
              if (pendingCopySource !== undefined) {
                recordSheetDuplicate(state.editJournal, id, name, pendingCopySource)
                threadStore.copySheet(pendingCopySource, id)
                if (
                  lazySheetMeta(state, pendingCopySource) &&
                  !(state.formulaMode && state.flags.preloadComplete)
                ) {
                  state.streamAliases.set(id, pendingCopySource)
                  const resident = state.loadedRanges.get(pendingCopySource)
                  if (resident) state.loadedRanges.set(id, resident)

                  setTimeout(() => {
                    if (lazyWorkbookRef.current !== state) return
                    const copy = runtime.univerAPI.getActiveWorkbook()?.getSheetBySheetId(id)
                    if (copy) void loadVisibleRange(runtime, lazyWorkbookRef, copy, setMessage)
                  }, 0)
                }
                pendingCopySource = undefined
              } else {
                recordSheetInsert(state.editJournal, id, name)
              }
            }
          } else if (event.id === 'sheet.mutation.remove-sheet') {
            if (typeof params.subUnitId === 'string') {
              recordSheetRemove(state.editJournal, params.subUnitId)
              threadStore.removeSheet(params.subUnitId)
            }
          } else if (event.id === 'sheet.mutation.set-worksheet-order') {
            recordSheetOrderChange(state.editJournal)
          } else if (event.id === 'sheet.mutation.set-worksheet-hidden') {
            const hidden = (params as { hidden?: number | boolean }).hidden
            if (typeof params.subUnitId === 'string' && hidden !== undefined) {
              const originallyHidden =
                state.file.sheets.find((sheet) => sheet.id === params.subUnitId)?.hidden ?? false
              recordSheetHidden(
                state.editJournal,
                params.subUnitId,
                hidden === true || hidden === 1,
                originallyHidden,
              )
            }
          } else if (event.id === 'sheet.mutation.set-tab-color') {
            if (typeof params.subUnitId === 'string') {
              recordSheetTabColor(
                state.editJournal,
                params.subUnitId,
                (params as { color?: unknown }).color,
                state.file.sheets.find((sheet) => sheet.id === params.subUnitId)?.tabColor,
              )
            }
          } else if (typeof params.subUnitId === 'string' && typeof params.name === 'string') {
            const originalName = state.file.sheets.find(
              (sheet) => sheet.id === params.subUnitId,
            )?.name

            const previousName =
              state.editJournal.sheets.renamed.get(params.subUnitId) ??
              state.editJournal.sheets.added.get(params.subUnitId)?.name ??
              originalName
            recordSheetRename(state.editJournal, params.subUnitId, params.name, originalName)
            if (previousName !== undefined && previousName !== params.name) {
              renameChartRefsForSheet(state, previousName, params.name)
            }
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }

        if (event.id === MOVE_RANGE_MUTATION) {
          const move = event.params as
            | {
                from?: { subUnitId?: string; value?: unknown }
                to?: { subUnitId?: string; value?: unknown }
                fromRange?: IRange
                toRange?: IRange
              }
            | undefined
          const fromSheet = move?.from?.subUnitId ?? params.subUnitId
          const toSheet = move?.to?.subUnitId ?? params.subUnitId
          const fromRange = move?.fromRange ?? matrixBounds(move?.from?.value)
          const toRange = move?.toRange ?? matrixBounds(move?.to?.value)
          if (fromSheet && fromRange) journalRangeSnapshot(runtime, state, fromSheet, fromRange)
          if (toSheet && toRange) journalRangeSnapshot(runtime, state, toSheet, toRange)
          if (fromSheet && fromRange && toSheet && toRange) {
            threadStore.moveRange(fromSheet, fromRange, toSheet, toRange)
          }

          if (fromSheet && fromRange) queueChartDataSync(fromSheet, fromRange)
          if (toSheet && toRange) queueChartDataSync(toSheet, toRange)
          setPendingEdits(journalSize(state.editJournal))
          return
        }

        if (DEFINED_NAME_MUTATIONS.has(event.id)) {
          recordDefinedNamesChange(state.editJournal)
          setPendingEdits(journalSize(state.editJournal))
          return
        }

        if (NOTE_MUTATIONS.has(event.id)) {
          const noteSheetId = (params as { sheetId?: string }).sheetId ?? params.subUnitId
          if (noteSheetId) {
            recordNoteChange(state.editJournal, noteSheetId)
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (!params.subUnitId) return
        if (axisAttr) {
          const attrParams = event.params as {
            ranges?: IRange[]
            rowHeight?: number | Record<number, number>
            colWidth?: number | Record<number, number>
            autoHeightInfo?: number | Record<number, number>
          }
          const uniform = axisAttr.axis === 'row' ? attrParams.rowHeight : attrParams.colWidth
          const toFileSize = (pixels: number): number =>
            axisAttr.axis === 'row'
              ? Math.round(pixels * 0.75 * 100) / 100
              : pixelsToCharacterWidth(pixels)
          for (const range of attrParams.ranges ?? []) {
            const start = axisAttr.axis === 'row' ? range.startRow : range.startColumn
            const end = axisAttr.axis === 'row' ? range.endRow : range.endColumn
            if (!Number.isInteger(start) || !Number.isInteger(end) || end < start) continue
            if (end - start >= 100_000) continue
            const sizeKind = axisAttr.axis === 'row' ? 'set-row-size' : 'set-col-size'
            if (axisAttr.kind === 'hidden') {
              recordStructuralOp(state.editJournal, params.subUnitId, {
                kind: axisAttr.axis === 'row' ? 'set-rows-hidden' : 'set-cols-hidden',
                start,
                end,
                hidden: axisAttr.hidden === true,
              })
            } else if (axisAttr.kind === 'auto-size') {

              const info = attrParams.autoHeightInfo
              if (typeof info === 'number') {
                if (info === 1) {
                  recordStructuralOp(state.editJournal, params.subUnitId, {
                    kind: sizeKind,
                    start,
                    end,
                    size: null,
                  })
                }
              } else if (info && typeof info === 'object') {
                for (let line = start; line <= end; line += 1) {
                  if (info[line] !== 1) continue
                  recordStructuralOp(state.editJournal, params.subUnitId, {
                    kind: sizeKind,
                    start: line,
                    end: line,
                    size: null,
                  })
                }
              }
            } else if (typeof uniform === 'number') {
              recordStructuralOp(state.editJournal, params.subUnitId, {
                kind: sizeKind,
                start,
                end,
                size: toFileSize(uniform),
              })
            } else if (uniform && typeof uniform === 'object') {

              for (let line = start; line <= end; line += 1) {
                const pixels = uniform[line]
                if (typeof pixels !== 'number') continue
                recordStructuralOp(state.editJournal, params.subUnitId, {
                  kind: sizeKind,
                  start: line,
                  end: line,
                  size: toFileSize(pixels),
                })
              }
            }
          }

          if (pageBreakLayersRef.current.has(params.subUnitId)) {
            installPageBreakLayers(params.subUnitId)
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (FILTER_MUTATIONS.has(event.id)) {
          recordFilterChange(state.editJournal, params.subUnitId)
          if (
            event.id === 'sheet.mutation.set-filter-range' &&
            isLargeFilterSheet(state, params.subUnitId)
          ) {
            const worksheet = runtime.univerAPI
              .getActiveWorkbook()
              ?.getSheetBySheetId(params.subUnitId)
            if (worksheet) extendLargeFilterRange(runtime, state, worksheet)
          }
          if (event.id === 'sheet.mutation.remove-filter') {
            resetLargeFilter(state, params.subUnitId)
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (CF_MUTATIONS.has(event.id)) {
          recordCfChange(state.editJournal, params.subUnitId)
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (DV_MUTATIONS.has(event.id)) {
          if (params.subUnitId) {
            recordDvChange(state.editJournal, params.subUnitId)
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (event.id === SET_FROZEN_MUTATION) {

          const freeze = event.params as
            { subUnitId?: string; ySplit?: number; xSplit?: number } | undefined
          if (freeze?.subUnitId && !isSheetRemoved(state.editJournal, freeze.subUnitId)) {
            const frozenRows = Math.max(0, freeze.ySplit ?? 0)
            const frozenColumns = Math.max(0, freeze.xSplit ?? 0)
            recordPageSetup(state.editJournal, freeze.subUnitId, {
              frozenRows,
              frozenColumns,
            })
            setPendingEdits(journalSize(state.editJournal))

            const sheetMeta = state.file.sheets.find(
              (candidate) => candidate.id === freeze.subUnitId,
            )
            if (sheetMeta) {
              sheetMeta.freeze =
                frozenRows === 0 && frozenColumns === 0 ? null : { frozenRows, frozenColumns }
              state.frozenStripKeys.delete(freeze.subUnitId)
              state.frozenRowStripKeys.delete(freeze.subUnitId)
              const frozenSheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
              if (frozenSheet?.getSheetId() === freeze.subUnitId) {
                void loadVisibleRange(runtime, lazyWorkbookRef, frozenSheet, setMessage)
              }
            }
          }
          return
        }
        if (event.id === TOGGLE_GRIDLINES_MUTATION) {
          const gridlines = event.params as
            { subUnitId?: string; showGridlines?: number } | undefined
          if (
            gridlines?.subUnitId &&
            gridlines.showGridlines !== undefined &&
            !isSheetRemoved(state.editJournal, gridlines.subUnitId)
          ) {
            recordPageSetup(state.editJournal, gridlines.subUnitId, {
              showGridlines: gridlines.showGridlines === 1,
            })
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (event.id === SET_ZOOM_OPERATION || event.id === SET_ZOOM_COMMAND) {

          const zoom = event.params as { subUnitId?: string; zoomRatio?: number } | undefined
          if (
            zoom?.subUnitId &&
            typeof zoom.zoomRatio === 'number' &&
            Number.isFinite(zoom.zoomRatio) &&
            !isSheetRemoved(state.editJournal, zoom.subUnitId)
          ) {
            recordPageSetup(state.editJournal, zoom.subUnitId, {
              zoomScale: Math.min(400, Math.max(10, Math.round(zoom.zoomRatio * 100))),
            })
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (event.id === REORDER_RANGE_MUTATION) {
          if (params.range) {
            journalRangeSnapshot(runtime, state, params.subUnitId, params.range, params.order)

            queueChartDataSync(params.subUnitId, params.range)
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (rowColumn || event.id === MOVE_ROWS_MUTATION) {
          let structuralOp: StructuralJournalOp
          if (rowColumn) {
            const range = params.range
            if (!range) return
            const index = rowColumn.axis === 'row' ? range.startRow : range.startColumn
            const count =
              rowColumn.axis === 'row'
                ? range.endRow - range.startRow + 1
                : range.endColumn - range.startColumn + 1
            if (count <= 0) return
            structuralOp = { kind: rowColumn.kind, index, count }
          } else {
            const move = event.params as { sourceRange?: IRange; targetRange?: IRange } | undefined
            if (!move?.sourceRange || !move.targetRange) return
            const index = move.sourceRange.startRow
            const count = move.sourceRange.endRow - move.sourceRange.startRow + 1
            const before = move.targetRange.startRow
            if (count <= 0 || (before >= index && before <= index + count)) return
            structuralOp = { kind: 'move-rows', index, count, before }
          }
          const structuralSheetId = params.subUnitId

          const structuralSheetName =
            runtime.univerAPI
              .getActiveWorkbook()
              ?.getSheetBySheetId(structuralSheetId)
              ?.getSheetName() ??
            state.file.sheets.find((sheet) => sheet.id === structuralSheetId)?.name

          if (rowColumn && rowColumn.kind.startsWith('remove')) {
            const ops = state.editJournal.structuralOps.get(structuralSheetId)
            const fill = ops?.[ops.length - 1]
            const insert = ops?.[ops.length - 2]
            const rows = rowColumn.axis === 'row'
            if (
              fill &&
              insert &&
              'level' in fill &&
              fill.kind === (rows ? 'set-rows-outline' : 'set-cols-outline') &&
              'index' in insert &&
              insert.kind === (rows ? 'insert-rows' : 'insert-cols') &&
              insert.index === structuralOp.index &&
              insert.count === structuralOp.count &&
              fill.start === structuralOp.index &&
              fill.end === structuralOp.index + structuralOp.count - 1
            ) {
              ops.pop()
            }
          }
          recordStructuralOp(
            state.editJournal,
            structuralSheetId,
            structuralOp,
            structuralSheetName,
          )
          if (structuralOp.kind === 'move-rows') {
            const outline = sheetOutline(state, structuralSheetId)
            moveOutlineEntries(
              outline.rows,
              structuralOp.index,
              structuralOp.count,
              structuralOp.before,
            )
            outline.version += 1
          }
          if (rowColumn) {
            const outline = sheetOutline(state, structuralSheetId)
            const filled = shiftOutlineEntries(
              rowColumn.axis === 'row' ? outline.rows : outline.cols,
              structuralOp.index,
              rowColumn.kind.startsWith('insert') ? structuralOp.count : -structuralOp.count,
            )
            if (filled > 0) {
              recordStructuralOp(state.editJournal, structuralSheetId, {
                kind: rowColumn.axis === 'row' ? 'set-rows-outline' : 'set-cols-outline',
                start: structuralOp.index,
                end: structuralOp.index + structuralOp.count - 1,
                level: filled,
              })
            }
            outline.version += 1
          }
          threadStore.applyStructuralOp(structuralSheetId, structuralOp)

          state.file.visuals.forEach((visual, at) => {
            state.file.visuals[at] = shiftVisualForStructuralOp(
              visual,
              structuralSheetId,
              structuralSheetName,
              structuralOp,
            )
          })
          refreshLazyVisuals(state)

          const protectedRanges = state.sheetProtectedRanges.get(structuralSheetId)
          if (protectedRanges && protectedRanges.length > 0) {
            state.sheetProtectedRanges.set(
              structuralSheetId,
              mapProtectedRanges(protectedRanges, [structuralOp]),
            )
          }
          if (pageBreakLayersRef.current.has(structuralSheetId)) {
            installPageBreakLayers(structuralSheetId)
          }

          if (structuralOp.kind !== 'move-rows') {
            state.loadedRanges.delete(params.subUnitId)
            state.frozenStripKeys.delete(params.subUnitId)
            state.frozenRowStripKeys.delete(params.subUnitId)
          }

          const pinnedClosure = state.closure.pinned.get(params.subUnitId)
          if (pinnedClosure && 'index' in structuralOp) {
            const shifted = shiftPinnedCells(pinnedClosure, structuralOp)
            for (const [key, cell] of [...shifted]) {
              if (cell.f !== undefined) shifted.delete(key)
            }
            state.closure.pinned.set(params.subUnitId, shifted)
          }

          state.recalc.overlay.clear()
          state.recalc.externalOverlay.clear()
          state.recalc.formulaCells.clear()
          const activeSheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
          if (activeSheet?.getSheetId() === params.subUnitId) {
            void loadVisibleRange(runtime, lazyWorkbookRef, activeSheet, setMessage)
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (merge) {
          for (const range of params.ranges ?? []) {
            if (range.endRow < range.startRow || range.endColumn < range.startColumn) continue
            recordStructuralOp(state.editJournal, params.subUnitId, {
              kind: merge,
              range: {
                startRow: range.startRow,
                endRow: range.endRow,
                startColumn: range.startColumn,
                endColumn: range.endColumn,
              },
            })
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }

        const chunkOptions = event.options as { onlyLocal?: boolean } | undefined
        if (
          (event.params as { __splitChunk__?: boolean } | undefined)?.__splitChunk__ &&
          chunkOptions?.onlyLocal
        ) {
          return
        }
        const recorded =
          event.id === SET_NUMFMT_MUTATION
            ? recordSetNumfmt(state.editJournal, params.subUnitId, params)
            : event.id === REMOVE_NUMFMT_MUTATION
              ? recordRemoveNumfmt(state.editJournal, params.subUnitId, params)
              : recordSetRangeValues(
                  state.editJournal,
                  params.subUnitId,
                  params.cellValue,
                  sharedFormulaResolverFor(runtime, params.subUnitId),
                )
        if (recorded.length === 0) return
        setPendingEdits(journalSize(state.editJournal))
        const contentEdited = recorded.some(
          (entry) => entry.hasValue || entry.formula !== undefined,
        )
        if (contentEdited) {
          const valueEntries = recorded.filter(
            (entry) => entry.hasValue || entry.formula !== undefined,
          )
          queueChartDataSync(params.subUnitId, {
            startRow: Math.min(...valueEntries.map((entry) => entry.row)),
            endRow: Math.max(...valueEntries.map((entry) => entry.row)),
            startColumn: Math.min(...valueEntries.map((entry) => entry.column)),
            endColumn: Math.max(...valueEntries.map((entry) => entry.column)),
          })

          if (
            state.editJournal.sparklineAdds.length > 0 ||
            state.file.sheets.some((sheet) => sheet.sparklines.length > 0)
          ) {
            queueSparklineInstall(
              runtime,
              lazyWorkbookRef,
              sparklineDisposablesRef,
              sparklineTimerRef,
            )
          }
        }
        if (
          !state.formulaMode &&
          contentEdited &&
          state.closure.status === 'unavailable' &&
          state.recalc.failures < RECALC_MAX_FAILURES
        ) {
          queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
        } else if (
          !state.formulaMode &&
          state.closure.status !== 'active' &&
          recorded.some((entry) => entry.formula)
        ) {
          setMessage(t('appFormulaRecordedPartial'))
        }
      },
    )
    const structuralDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.BeforeCommandExecute,
      (event) => {
        const state = lazyWorkbookRef.current
        if (journalSuppression.active || !state) return
        if (event.id === SET_RANGE_VALUES_COMMAND || event.id === SET_RANGE_VALUES_MUTATION) {

          const options = event.options as { fromFormula?: boolean } | undefined
          if (options?.fromFormula) return
          const params = event.params as
            { subUnitId?: string; value?: unknown; cellValue?: unknown } | undefined
          const formulas = collectCellFormulaTexts(params?.value ?? params?.cellValue)
          if (formulas.length > 0) {
            const subUnitId =
              params?.subUnitId ??
              runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
            const hostName =
              state.file.sheets.find((candidate) => candidate.id === subUnitId)?.name ?? ''
            const costSheets = state.file.sheets.map((candidate) => ({
              name: candidate.name,
              rows: candidate.rowCount,
              columns: candidate.columnCount,
            }))
            if (
              formulas.some(
                (formula) => quadraticFormulaError(formula, hostName, costSheets) !== null,
              )
            ) {
              event.cancel = true
              setMessage(t('appFormulaTooExpensive'))
            }
          }
          return
        }
        if (CF_RULE_COMMAND_PATTERN.test(event.id)) {

          const rule = (
            event.params as
              | {
                  rule?: { rule?: Record<string, unknown> & { type?: string; config?: unknown } }
                }
              | undefined
          )?.rule?.rule
          if (rule?.type === 'iconSet' && !iconSetSaveable(rule.config)) {
            event.cancel = true
            setMessage(t('appIconSetUnsupported'))
            return
          }
          if (rule && cfRuleUnsaveableReason(rule) !== null) {
            event.cancel = true
            setMessage(t('appCfRuleUnsaveable'))
          }
          return
        }
        if (STRUCTURAL_EDIT_COMMAND_PATTERN.test(event.id)) {

          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const sheet = state.file.sheets.find((candidate) => candidate.id === subUnitId)
          if (sheet && sheet.pivotRanges.length > 0) {
            event.cancel = true
            setMessage(t('appPivotSheetNoStructural'))
            return
          }

          if (sheet && /^sheet\.command\.remove-(row|col)/.test(event.id)) {
            const uiWorkbook = runtime.univerAPI.getActiveWorkbook()
            const range =
              (event.params as { range?: IRange } | undefined)?.range ??
              uiWorkbook?.getActiveRange()?.getRange()
            if (range && uiWorkbook) {
              const removeOp = event.id.includes('remove-row')
                ? {
                    op: 'delete_rows' as const,
                    sheetId: sheet.id,
                    row: range.startRow + 1,
                    count: range.endRow - range.startRow + 1,
                  }
                : {
                    op: 'delete_cols' as const,
                    sheetId: sheet.id,
                    column: columnLabel(range.startColumn),
                    count: range.endColumn - range.startColumn + 1,
                  }
              if (structuralDeleteFormulaErrorSync(state, uiWorkbook, removeOp)) {
                event.cancel = true
                setMessage(t('appDeleteSpanFormulas'))
                return
              }
            }
          }
          return
        }
        if (
          SORT_COMMAND_PATTERN.test(event.id) ||
          FILTER_COMMAND_PATTERN.test(event.id) ||
          event.id === OPEN_FILTER_PANEL_OPERATION ||
          event.id === MOVE_RANGE_COMMAND ||
          event.id === MOVE_ROWS_COMMAND ||
          RANGE_SHIFT_COMMAND_PATTERN.test(event.id)
        ) {
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const isAddedSheet =
            subUnitId !== undefined && state.editJournal.sheets.added.has(subUnitId)
          const isFilter =
            FILTER_COMMAND_PATTERN.test(event.id) || event.id === OPEN_FILTER_PANEL_OPERATION

          if (isFilter && !isAddedSheet && !state.flags.preloadComplete) {
            event.cancel = true

            const verdict = fullLoadGate({
              formulaMode: state.formulaMode,
              preloadRunning: state.flags.preloadRunning,
              cellCounts: workbookCellCounts(state.file.sheets),
            })
            if (verdict === 'workbookTooLarge' && subUnitId !== undefined) {

              installLargeFilterValues(runtime, lazyWorkbookRef, isLargeFilterSheet, (loading) =>
                setMessage(loading ? t('appLargeFilterLoading') : ''),
              )
              const worksheet = runtime.univerAPI.getActiveWorkbook()?.getSheetBySheetId(subUnitId)
              const action = worksheet ? largeFilterAction(event.id, event.params, worksheet) : null
              if (!action) {
                event.cancel = false
                return
              }
              event.cancel = true
              setMessage(t('appLargeFilterApplying'))
              void action(runtime, state)
                .then(() => {
                  setPendingEdits(journalSize(state.editJournal))
                  setMessage('')
                })
                .catch((error: unknown) => setMessage(String(error)))
              return
            }
            if (verdict === 'loading') setMessage(t('appFullLoadRunning'))
            else setFullLoadPrompt(verdict === 'offerFullLoad' ? 'ask' : 'tooLarge')
            return
          }
          if (!isFilter) {

            const ranges =
              event.id === MOVE_ROWS_COMMAND
                ? []
                : reorderCommandRanges(
                    event.id,
                    event.params,
                    runtime.univerAPI.getActiveWorkbook()?.getActiveRange()?.getRange(),
                    subUnitId === undefined ? null : lazySheetScreenExtent(state, subUnitId),
                  )
            const verdict = reorderGate({
              formulaMode: state.formulaMode,
              preloadComplete: state.flags.preloadComplete,
              preloadRunning: state.flags.preloadRunning,
              isAddedSheet,
              cellCounts: workbookCellCounts(state.file.sheets),
              rangeCells: largestRangeCells(ranges),
              rangeHasStreamedFormulas: () =>
                subUnitId !== undefined && rangeHasStreamedFormulas(state, subUnitId, ranges),
            })
            if (verdict !== 'allow') {
              event.cancel = true
              if (verdict === 'loading') setMessage(t('appFullLoadRunning'))
              else if (verdict === 'offerFullLoad') setFullLoadPrompt('ask')
              else if (verdict === 'workbookTooLarge') setFullLoadPrompt('tooLarge')
              else if (verdict === 'valueModeFormulas') setMessage(t('appSortValueModeFormulas'))
              else setMessage(t('appSortRangeTooLarge'))
              return
            }
          }
          if (
            (event.id === MOVE_RANGE_COMMAND ||
              event.id === MOVE_ROWS_COMMAND ||
              RANGE_SHIFT_COMMAND_PATTERN.test(event.id)) &&
            state.file.sheets.find((candidate) => candidate.id === subUnitId)?.pivotRanges.length
          ) {
            event.cancel = true
            setMessage(t('appPivotSheetNoMove'))
            return
          }
          return
        }
        if (event.id === AUTO_FILL_COMMAND && !state.flags.preloadComplete) {
          const target = (event.params as { targetRange?: IRange } | undefined)?.targetRange
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const sheet = state.file.sheets.find((candidate) => candidate.id === subUnitId)
          const loaded = subUnitId === undefined ? undefined : state.loadedRanges.get(subUnitId)
          const ops =
            subUnitId === undefined ? [] : (state.editJournal.structuralOps.get(subUnitId) ?? [])
          const beyondRow = sheet === undefined ? 0 : sheet.rowCount + netAxisDelta(ops, 'row')
          const beyondColumn =
            sheet === undefined ? 0 : sheet.columnCount + netAxisDelta(ops, 'column')
          const covered =
            target !== undefined &&
            (target.startRow >= beyondRow ||
              target.startColumn >= beyondColumn ||
              (loaded !== undefined &&
                target.startRow >= loaded.startRow &&
                target.endRow <= loaded.endRow &&
                target.startColumn >= loaded.startColumn &&
                target.endColumn <= loaded.endColumn))
          if (!covered) {
            event.cancel = true
            setMessage(t('appAutofillStreaming'))
          }
          return
        }
        if (DV_EDIT_COMMAND_PATTERN.test(event.id)) {
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const isAddedSheet =
            subUnitId !== undefined && state.editJournal.sheets.added.has(subUnitId)

          if (!isAddedSheet && (subUnitId === undefined || !state.appliedDvSheets.has(subUnitId))) {
            event.cancel = true
            setMessage(t('appDvNeedsIndexed'))
          }
          return
        }
        if (STRUCTURE_LOCK_COMMANDS.has(event.id) && workbookStructureLocked(state)) {
          event.cancel = true
          setMessage(t('appWorkbookStructureLocked'))
          return
        }
        if (event.id === COPY_SHEET_COMMAND) {
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const isAddedSheet =
            subUnitId !== undefined && state.editJournal.sheets.added.has(subUnitId)

          const sheet = subUnitId === undefined ? undefined : lazySheetMeta(state, subUnitId)
          if (sheet && sheet.pivotRanges.length > 0) {
            event.cancel = true
            setMessage(t('appPivotSheetNoDuplicate'))
            return
          }

          const sourceIndex = state.file.sheets.findIndex((candidate) => candidate.id === sheet?.id)
          const scopedNames =
            sheet?.hasScopedDefinedNames ??
            (sourceIndex >= 0 &&
              (state.file.definedNames ?? []).some((name) => name.sheetIndex === sourceIndex))
          if (!isAddedSheet && scopedNames) {
            event.cancel = true
            setMessage(t('appDuplicateScopedNames'))
            return
          }
          if (subUnitId !== undefined) pendingCopySource = subUnitId
          return
        }
        if (BLOCKED_COMMAND_PATTERN.test(event.id)) {
          event.cancel = true
          setMessage(t('appMoveRowsColsUnsaved'))
        }
      },
    )

    const unsubscribeMenu =
      window.desktopApi?.onMenuAction((action) => menuActionRef.current(action)) ??
      (() => undefined)

    const unsubscribeCloseSave =
      window.desktopApi?.onCloseSaveRequest?.(() => void closeSaveRef.current()) ??
      (() => undefined)
    const gridHost = document.getElementById('univer-container')
    const disposePictureTransfer = gridHost
      ? installPictureTransfer(gridHost, {
          isCellEditing: () => editingCellRef.current,
          cellAtPoint: (x, y) => cellAtClientPoint(runtime, x, y),
          insert: (file, anchor) => handleInsertPictureFile(visualContext(), file, anchor),
        })
      : () => undefined

    const openCellImagePreview = (row: number, column: number): boolean => {
      const state = lazyWorkbookRef.current
      const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
      if (!state || !worksheet) return false
      const sheetId = worksheet.getSheetId()
      const session = cellImageAddAt(state.editJournal, sheetId, row, column)
      if (session) {
        setViewImage(session.dataUrl)
        return true
      }
      const fileImage = state.file.sheets
        .find((sheet) => sheet.id === sheetId)
        ?.cellImages?.find((image) => image.row === row && image.column === column)
      if (!fileImage) return false
      void window.desktopApi
        .readWorkbookMedia({ sessionId: state.file.sessionId, visualId: fileImage.id })
        .then(async (media) => {
          const next = await workbookMediaDataUrl(media)
          if (next) setViewImage(next)
        })
        .catch((reason: unknown) => {
          console.warn(`cell picture preview unavailable (${fileImage.id})`, reason)
        })
      return true
    }
    const disposeCellImagePreview = gridHost
      ? installCellImagePreview(gridHost, {
          isCellEditing: () => editingCellRef.current,
          cellAtPoint: (x, y) => cellAtClientPoint(runtime, x, y),
          openPreview: openCellImagePreview,
        })
      : () => undefined
    const disposeWheelZoom = gridHost
      ? installWheelZoomSteps(gridHost, {
          isCellEditing: () => editingCellRef.current,
          getZoom: () => runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getZoom(),
          setZoom: (zoom) => {
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.zoom(zoom)
          },
        })
      : () => undefined
    const selectionDisposable = observeSelectionChanges(runtime, () => {
      refreshSelectionFormatRef.current()

      clearVisualSelection()
    })

    const formatEchoDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.CommandExecuted,
      ({ id }) => {
        if (
          id === SET_RANGE_VALUES_MUTATION ||
          id === SET_NUMFMT_MUTATION ||
          id === REMOVE_NUMFMT_MUTATION
        ) {
          refreshSelectionFormatRef.current()
        }
      },
    )
    const clickDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.CellClicked,
      ({ worksheet, row, column }) => {
        const state = lazyWorkbookRef.current
        if (!state) return

        const journaled = hyperlinkEditAt(state.editJournal, worksheet.getSheetId(), row, column)
        const target =
          journaled !== undefined
            ? journaled
            : state.hyperlinkTargets.get(worksheet.getSheetId())?.get(`${row}:${column}`)
        if (target?.startsWith('http')) {
          void window.desktopApi.openExternal(target)
        } else if (target?.startsWith('#')) {
          navigateToAnchor(runtime, target.slice(1), setMessage)
        }
      },
    )

    let contentTimer: ReturnType<typeof setTimeout> | null = null
    const contentDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.CommandExecuted,
      (event) => {
        if (!event.id.includes('mutation')) return
        if (contentTimer) clearTimeout(contentTimer)
        contentTimer = setTimeout(recomputeSheetContent, 200)
      },
    )
    return () => {
      unsubscribeMenu()
      unsubscribeCloseSave()
      offThemeChanged?.()
      offDocThemeChanged?.()
      offAuthorChanged?.()
      undoRedoSub.unsubscribe()
      findRevealDispose()
      gridGrowthDispose()
      wrapMeasureDisposable.dispose()
      prefersDark.removeEventListener('change', applyUniverDark)
      dateTextDisposable.dispose()
      filteredCopyDisposable.dispose()
      sortFormulaRefsDisposable.dispose()
      tsvClipboardDisposable.dispose()
      formulaViewDisposable.dispose()
      formulaTextDisposable.dispose()
      formulaBarAutosizeDisposable.dispose()
      fxButtonDisposable.dispose()
      pickRelayDisposable.dispose()
      cachedValueDisposable.dispose()
      formulaNewlineDisposable.dispose()
      functionProbeDisposable.dispose()
      numberFormatFixDisposable.dispose()
      errorAlignDisposable.dispose()
      tableFillDisposable.dispose()
      cellFilenameDisposable.dispose()
      rateFallbackDisposable.dispose()
      ifsEmptySetDisposable.dispose()
      criteriaCompareCacheDisposable.dispose()
      formulaLexerFixDisposable.dispose()
      sheetRenameFixDisposable.dispose()
      selectionWrapGuardDisposable.dispose()
      arrowCollapseDisposable.dispose()
      sheetProtectionDisposable.dispose()
      ctrlDragFillDisposable.dispose()
      redactMenuDisposable.dispose()
      contextSubmenuReopenDisposable.dispose()
      multiRowAutofitDisposable.dispose()
      cellContextMenuDisposable.dispose()
      formatPainterDisposable.dispose()
      cfFormulaFoldDisposable.dispose()
      cfDisplayKeyDisposable.dispose()
      nullResultDisposable.dispose()
      copyMaterializeDisposable.dispose()
      statusBarFileStatsDisposable.dispose()
      statusBarStatsFilterRef.current?.dispose()
      statusBarStatsFilterRef.current = null
      dataValidationChromeDisposable.dispose()
      dataValidationMarkerDisposable.dispose()
      threadedCommentDisposable.dispose()
      notePopupCardDisposable.dispose()
      threadStore.onChange = null
      ruleDetailDisposable()
      lazyFindDisposable.dispose()
      replaceAutoSearchDisposable.dispose()
      setFindReplaceService(null)
      crossHighlightRef.current?.dispose()
      crossHighlightRef.current = null
      outlineGutterRef.current?.dispose()
      outlineGutterRef.current = null
      scrollDisposable.dispose()
      zoomDisposable.dispose()
      editStartDisposable.dispose()
      editEndDisposable.dispose()
      editingCellRef.current = false
      gridHost?.classList.remove('sheet-cell-editing')
      sheetDisposable.dispose()
      editDisposable.dispose()
      calcEndDisposable.dispose()
      journalDisposable.dispose()
      structuralDisposable.dispose()
      selectionDisposable.dispose()
      formatEchoDisposable.dispose()
      clickDisposable.dispose()
      if (contentTimer) clearTimeout(contentTimer)
      contentDisposable.dispose()
      disposePictureTransfer()
      disposeCellImagePreview()
      disposeWheelZoom()
      if (visualInstallTimerRef.current) clearTimeout(visualInstallTimerRef.current)
      disposeVisuals(visualDisposablesRef.current)
      visualViewportKeyRef.current = ''
      const lazyState = lazyWorkbookRef.current
      lazyWorkbookRef.current = null
      clearLazyState(lazyState)
      if (lazyState) {
        void window.desktopApi.closeWorkbook(lazyState.file.sessionId)
      }
      runtime.univer.dispose()
      univerRef.current = null
    }
  }, [])

  useEffect(() => {
    crossHighlightRef.current?.setVisible(crossHighlightVisible)
  }, [crossHighlightVisible])

  function pruneEmptyDefaultSheet(plan: ChangePlan): number | null {
    const addedSheet = plan.structuralChanges.some((change) => change.op.op === 'add_sheet')
    if (!addedSheet) return null
    const snapshot = adapterRef.current.getSnapshot()
    if (snapshot.sheets.length < 2) return null
    const defaultSheet = snapshot.sheets.find((sheet) => sheet.id === 'sheet-1')
    if (!defaultSheet || defaultSheet.name !== 'Sheet1') return null
    if (Object.keys(defaultSheet.cells).length > 0) return null
    if ((defaultSheet.visuals?.length ?? 0) > 0) return null
    const touched =
      plan.cellChanges.some((change) => change.sheetId === 'sheet-1') ||
      plan.formatChanges.some((change) => change.sheetId === 'sheet-1') ||
      plan.sheetRenames.some((rename) => rename.sheetId === 'sheet-1') ||
      plan.structuralChanges.some(
        (change) => 'sheetId' in change.op && change.op.sheetId === 'sheet-1',
      )
    if (touched) return null
    try {
      const prunePlan = adapterRef.current.plan({
        dslVersion: 1,
        transactionId: `prune-default-sheet-${crypto.randomUUID()}`,
        baseRevision: snapshot.revision,
        summary: 'Remove the empty default sheet',
        operations: [{ op: 'delete_sheet', sheetId: 'sheet-1' }],
      })
      return adapterRef.current.apply(prunePlan).revision
    } catch {

      return null
    }
  }

  function queueDemoVisualInstall(runtime: UniverRuntime): void {
    if (demoVisualInstallTimerRef.current) clearTimeout(demoVisualInstallTimerRef.current)
    demoVisualInstallTimerRef.current = setTimeout(function install() {
      demoVisualInstallTimerRef.current = null
      if (lazyWorkbookRef.current) return

      const sheetId = resolveRenderedSheetId(runtime)
      if (!sheetId) return
      if (isVisualDragActive()) {
        demoVisualInstallTimerRef.current = setTimeout(install, 100)
        return
      }
      disposeVisuals(demoVisualDisposablesRef.current)
      const visuals = adapterRef.current
        .getSnapshot()
        .sheets.flatMap((sheet) => sheet.visuals ?? [])
      demoVisualDisposablesRef.current =
        visuals.length === 0
          ? []
          : installWorkbookVisuals(
              runtime,
              { sessionId: 'demo-workbook', visuals },
              sheetId,
              {
                edits: EMPTY_CHART_EDITS,
                onEdit: (editKey, edit) => chartEditRef.current(editKey, edit),
                readVector: (editKey, range) => chartVectorRef.current(editKey, range),
              },
              { onEdit: (visualId, changes) => shapeEditRef.current(visualId, changes) },
            )
    }, 100)
  }

  function queueDemoVisualInstallForActiveSheet(): void {
    const runtime = univerRef.current
    if (runtime) queueDemoVisualInstall(runtime)
  }

  async function autoApplySafePlan(plan: ChangePlan): Promise<ApplyOutcome> {
    if (!(await commitActiveEditor())) {
      return { ok: false, reason: t('appApplyTxFailed') }
    }
    const state = lazyWorkbookRef.current
    if (state) {

      const apply = handleLazyApply(state).then((outcome) => {
        if (!outcome.ok) {

          lazyPreviewRef.current = null
          setPreview(null)
        }
        return outcome
      })
      return apply
    }

    try {
      const receipt = adapterRef.current.apply(plan)
      const prunedRevision = pruneEmptyDefaultSheet(plan)

      if (plan.structuralChanges.length > 0 || prunedRevision !== null) {
        loadSnapshotIntoUniver(
          univerRef.current,
          adapterRef.current.getSnapshot(),
          'new-workbook',
          'Untitled',
        )
        queueDemoVisualInstallForActiveSheet()
      } else {

        journalSuppression.active = true
        try {
          syncUniver(univerRef.current, adapterRef.current.getSnapshot())
          const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
          for (const formatChange of plan.formatChanges) {
            const worksheet = workbook?.getSheetBySheetId(formatChange.sheetId)
            if (worksheet)
              applyFormatPatchToRange(worksheet.getRange(formatChange.range), formatChange.format)
          }
        } finally {
          journalSuppression.active = false
        }

        const chartSyncBounds = new Map<string, CellBounds>()
        for (const change of plan.cellChanges) {
          const cell = parseAddress(change.address)
          const bounds = chartSyncBounds.get(change.sheetId)
          if (bounds) {
            bounds.startRow = Math.min(bounds.startRow, cell.row)
            bounds.endRow = Math.max(bounds.endRow, cell.row)
            bounds.startColumn = Math.min(bounds.startColumn, cell.column)
            bounds.endColumn = Math.max(bounds.endColumn, cell.column)
          } else {
            chartSyncBounds.set(change.sheetId, {
              startRow: cell.row,
              endRow: cell.row,
              startColumn: cell.column,
              endColumn: cell.column,
            })
          }
        }
        for (const [sheetId, bounds] of chartSyncBounds) queueChartDataSync(sheetId, bounds)
      }
      const revision = prunedRevision ?? receipt.revision
      setRevision(revision)
      setPreview(null)
      setMessage(t('appAppliedRevision', { revision }))
      return Promise.resolve({ ok: true })
    } catch (error: unknown) {

      const reason = error instanceof Error ? error.message : t('appApplyTxFailed')
      setMessage(reason)
      return Promise.resolve({ ok: false, reason })
    }
  }

  async function handleLazyApply(state: LazyWorkbookState): Promise<ApplyOutcome> {
    const stored = lazyPreviewRef.current
    const runtime = univerRef.current
    if (!stored || !runtime) return { ok: false, reason: t('appApplyTxFailed') }
    if (stored.sessionId !== state.file.sessionId) {
      lazyPreviewRef.current = null
      setPreview(null)
      setMessage(t('appPreviewOtherWorkbook'))
      return { ok: false, reason: t('appPreviewOtherWorkbook') }
    }
    const workbook = runtime.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getSheetBySheetId(stored.sheetId)
    if (!workbook || !worksheet) {
      lazyPreviewRef.current = null
      setPreview(null)
      setMessage(t('appPreviewSheetGone'))
      return { ok: false, reason: t('appPreviewSheetGone') }
    }
    let verified: ApplyOutcome | null = null
    const outcome = await applyChangePlan(
      stored.plan,
      opExecutorContext(runtime, workbook, state),
      {
        verifyBeforeApply: () => {
          if (lazyPreviewRef.current !== stored || lazyWorkbookRef.current !== state) {
            verified = { ok: false, reason: t('appApplyTxFailed') }
            return verified
          }

          let stillMatches: boolean
          try {
            stillMatches = planStillMatches(stored.plan, lazyWorkbookCellReader(workbook))
          } catch {
            stillMatches = false
          }
          if (stillMatches) return null
          const reason = t('appWorkbookChangedSincePreview')
          setMessage(reason)
          verified = { ok: false, reason }
          return verified
        },
      },
    )
    if (outcome.ok) {
      lazyPreviewRef.current = null
      setPreview(null)
    }
    return outcome
  }

  function runUiOps(
    ops: readonly WorkbookOperation[],
    successMessage?: string | null,
  ): Promise<ApplyOutcome> {
    const runtime = univerRef.current
    const state = lazyWorkbookRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    if (!runtime || !state || !workbook) {
      return Promise.resolve({ ok: false, reason: t('appNoWorkbookOpen') })
    }
    let plan: ChangePlan
    try {
      plan = planFromOps(ops, workbook, 'ribbon')
    } catch (error: unknown) {
      const reason = error instanceof Error ? error.message : t('appApplyTxFailed')
      setMessage(reason)
      return Promise.resolve({ ok: false, reason })
    }
    return applyChangePlan(plan, opExecutorContext(runtime, workbook, state), {
      userFacing: true,
      ...(successMessage === undefined ? {} : { successMessage }),

      verifyBeforeApply: () =>
        lazyWorkbookRef.current !== state ||
        univerRef.current !== runtime ||
        runtime.univerAPI.getActiveWorkbook()?.getId() !== workbook.getId()
          ? { ok: false, reason: t('appApplyTxFailed') }
          : null,
    })
  }

  function opExecutorContext(
    runtime: UniverRuntime,
    workbook: ActiveWorkbook,
    state: LazyWorkbookState,
  ): OpExecutorContext {
    return {
      runtime,
      workbook,
      state,
      lazyWorkbookRef,
      sparklineDisposablesRef,
      sparklineTimerRef,
      shapeEditRef,
      chartEditRef,
      setMessage,
      setPendingEdits,
      visualContext,
      pivotContext,
      queueChartDataSync,
    }
  }

  function handleUndo(steps?: number): void {
    const count =
      typeof steps === 'number' && Number.isFinite(steps) ? Math.max(1, Math.floor(steps)) : 1

    if (lazyWorkbookRef.current || univerHist.canUndo) {
      const api = univerRef.current?.univerAPI
      if (!api) return
      void (async () => {
        for (let step = 0; step < count; step += 1) await api.undo()
      })()
      return
    }
    try {
      let receipt = adapterRef.current.undo()
      for (let step = 1; step < count; step += 1) receipt = adapterRef.current.undo()

      loadSnapshotIntoUniver(
        univerRef.current,
        adapterRef.current.getSnapshot(),
        'new-workbook',
        'Untitled',
      )
      queueDemoVisualInstallForActiveSheet()
      setRevision(receipt.revision)
      setPreview(null)
      setMessage(t('appUndoCommitted', { revision: receipt.revision }))
    } catch (error: unknown) {
      setMessage(error instanceof Error ? error.message : t('appUndoFailed'))
    }
  }

  function handleRedo(): void {
    void univerRef.current?.univerAPI.redo()
  }

  function disposePageBreakLayers(sheetId: string): void {
    const layers = pageBreakLayersRef.current.get(sheetId) ?? []
    pageBreakLayersRef.current.delete(sheetId)
    for (const layer of layers) {
      try {
        layer.dispose()
      } catch {

      }
    }
  }

  function installPageBreakLayers(sheetId: string): void {
    const runtime = univerRef.current
    const state = lazyWorkbookRef.current
    const worksheet = runtime?.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sheetId)
    if (!runtime || !state || !worksheet) return
    const breaks = effectivePageBreaks(state, sheetId)
    if (breaks === null) return
    disposePageBreakLayers(sheetId)
    pageBreakIdRef.current += 1
    const fileSheet = state.file.sheets.find((sheet) => sheet.id === sheetId)
    const ops = state.editJournal.structuralOps.get(sheetId) ?? []
    pageBreakLayersRef.current.set(
      sheetId,
      installPageBreakPreview(
        runtime,
        worksheet,
        state.editJournal.pageSetup.get(sheetId) ?? {},
        breaks,
        {
          rows: (fileSheet?.rowCount ?? 0) + netAxisDelta(ops, 'row'),
          columns: (fileSheet?.columnCount ?? 0) + netAxisDelta(ops, 'column'),
        },
        `page-break-${pageBreakIdRef.current}`,
      ),
    )
  }

  function refreshPageBreakPreview(): void {
    for (const sheetId of pageBreakPreviewSheets) installPageBreakLayers(sheetId)
  }

  function togglePageBreakPreview(): void {
    const state = lazyWorkbookRef.current
    const worksheet = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
    const sheetId = worksheet?.getSheetId()
    if (!state || !sheetId) {
      setMessage(t('appPageSetupNeedsFile'))
      return
    }
    if (pageBreakPreviewSheets.has(sheetId)) {
      disposePageBreakLayers(sheetId)
      setPageBreakPreviewSheets((sheets) => {
        const next = new Set(sheets)
        next.delete(sheetId)
        return next
      })
      setMessage(t('appPageBreakPreviewOff'))
      return
    }
    if (effectivePageBreaks(state, sheetId) === null) {
      setMessage(t('appBreaksNeedIndexed'))
      return
    }
    installPageBreakLayers(sheetId)
    setPageBreakPreviewSheets((sheets) => new Set(sheets).add(sheetId))
    setMessage(t('appPageBreakPreviewOn'))
  }

  function pendingNotePictures(): PendingNotePicture[] {
    const journal = lazyWorkbookRef.current?.editJournal
    if (!journal) return []
    return journal.notePictures.map((entry) => ({
      sheetId: entry.sheetId,
      row: entry.row,
      column: entry.column,
      dataUrl: entry.picture?.dataUrl ?? null,
    }))
  }

  function notePictureAt(sheetId: string, row: number, column: number): NotePicture | undefined {
    return collectNotePictures(workbookFileRef.current, pendingNotePictures()).find(
      (entry) => entry.sheetId === sheetId && entry.row === row && entry.column === column,
    )
  }

  function ribbonContext(): RibbonCommandContext {
    return {
      univerRef,
      lazyWorkbookRef,
      runOps: runUiOps,
      traceArrowsRef,
      sparklineDisposablesRef,
      sparklineTimerRef,
      chartEditRef,
      shapeEditRef,
      refreshSelectionFormatRef,
      selectedVisual,
      selectedChart,
      setMessage,
      setChartDialog,
      setSymbolDialogOpen,
      openCellsDialog: setCellsDialog,
      setScreenshotDialogOpen,
      setIconsDialogOpen,
      setEquationDialogOpen,
      openRecommendedCharts: () => {
        void handleRecommendedChartsImpl(visualContext()).then((result) => {
          if (result) setRecommendedCharts(result)
        })
      },
      setPendingEdits,
      visualContext,
      dataToolsContext,
      tableDesignContext,
      visualArrangeContext,
      pivotContext,
      handlePageLayoutCommand: (rest) => handlePageLayoutCommandImpl(pageLayoutContext(), rest),
      handleExportPdf: () => handleExportPdfImpl(pageLayoutContext()),
    }
  }

  const functionArgumentsHost = useMemo(
    () =>
      createFunctionArgumentsHost(
        () => univerRef.current,
        () => t('appWorkbookNotReady'),
        () => {
          const file = lazyWorkbookRef.current?.file
          return file && !file.needsSaveAs && file.csvPath === undefined ? file.sessionId : null
        },
      ),
    [],
  )
  const isCellEditing = useCallback((): boolean => {
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook() as
      { isCellEditing?(): boolean } | null | undefined
    return workbook?.isCellEditing?.() === true
  }, [])

  async function readPasteSpecialSourceFromRuntime(): Promise<PasteSpecialSource> {
    const runtime = univerRef.current
    return runtime ? readPasteSpecialSource(runtime) : { kind: 'none' }
  }

  async function handlePasteSpecial(
    source: PasteSpecialSource,
    options: PasteSpecialOptions,
  ): Promise<string | null> {
    const runtime = univerRef.current
    if (!runtime) return t('dlgPasteSpecialNothing')
    const result = await applyPasteSpecial(runtime, source, options)
    if (result.ok) return null
    return t(
      result.reason === 'out-of-bounds'
        ? 'dlgPasteSpecialOutOfBounds'
        : result.reason === 'no-selection'
          ? 'dlgPasteSpecialNoSelection'
          : 'dlgPasteSpecialNothing',
    )
  }

  function handleRibbonCommandFromRibbon(command: string): void {
    const source = document.activeElement
    handleRibbonCommand(command)
    if (!(source instanceof HTMLElement) || !source.closest('[data-ribbon-body]')) return
    if (source.matches('input, select, textarea, [contenteditable="true"]')) return
    requestAnimationFrame(() =>
      requestAnimationFrame(() => {
        const active = document.activeElement

        const dropped = !source.isConnected && (active === null || active === document.body)
        if (active !== source && !dropped) return
        source.blur()
        focusSheetGrid()
      }),
    )
  }

  useEffect(() => {
    const sessionId = workbookFile?.sessionId
    if (!sessionId) {
      setQueryConnections([])
      return
    }
    let cancelled = false
    void window.desktopApi
      .listWorkbookConnections({ sessionId })
      .then((result) => {
        if (!cancelled) setQueryConnections(result.connections)
      })
      .catch(() => {
        if (!cancelled) setQueryConnections([])
      })
    return () => {
      cancelled = true
    }
  }, [workbookFile?.sessionId])

  async function refreshQueryConnection(connectionId: string): Promise<void> {
    const connection = queryConnections.find((c) => c.id === connectionId)
    const sessionId = workbookFile?.sessionId
    const runtime = univerRef.current
    if (!connection || !sessionId || !runtime) return
    setMessage(t('appQueryRefreshing', { name: connection.name }))
    try {
      const table = await window.desktopApi.refreshWorkbookConnection({
        sessionId,
        connectionId: connection.id,
      })
      const target = a1RangeToTarget(connection.range, connection.sheetName)
      const worksheet = target
        ? runtime.univerAPI.getActiveWorkbook()?.getSheetByName(connection.sheetName)
        : undefined
      if (!target || !worksheet) throw new Error('The query has no target range.')
      if (table.headers.length === 0 && table.rows.length === 0) {
        throw new Error('The query returned no rows.')
      }
      const plan = planTableRefresh(target, table, {
        headerRows: connection.headerRows,
        totalsRows: connection.totalsRows,
        hasTable: connection.hasTable,
      })

      if (plan.values.length > 0) {
        const matrix: ICellData[][] = plan.values.map((row) =>
          row.map((value) => ({ v: value, f: null, si: null, p: null })),
        )
        worksheet
          .getRange(plan.startRow, target.startColumn, plan.values.length, target.width)
          .setValues(matrix)
      }

      if (plan.droppedRows > 0) {
        setMessage(
          t('appQueryRefreshedClipped', {
            name: connection.name,
            rows: table.rows.length,
            dropped: plan.droppedRows,
          }),
        )
      } else {
        setMessage(t('appQueryRefreshed', { name: connection.name, rows: table.rows.length }))
      }
    } catch {
      setMessage(t('appQueryRefreshFailed', { name: connection.name }))
    }
  }

  function handleRibbonCommand(command: string): void {
    if (command.startsWith('query-refresh:')) {
      void refreshQueryConnection(command.slice('query-refresh:'.length))
      return
    }
    if (command === 'workbook-change-password') {
      if (lazyWorkbookRef.current?.file.passwordProtected) {
        setChangeWorkbookPasswordOpen(true)
      }
      return
    }
    if (command === 'watch-window') {
      setWatchOpen((open) => !open)
      return
    }
    if (command === 'external-links-panel') {
      setLinksOpen((open) => !open)
      return
    }
    if (command === 'toggle-page-break-preview') {
      togglePageBreakPreview()
      return
    }
    if (command === 'toggle-cross-highlight') {
      const next = !crossHighlightVisible
      setCrossHighlightVisible(next)
      storeCrossHighlightPreference(next)
      setMessage(t(next ? 'appCrossHighlightOn' : 'appCrossHighlightOff'))
      return
    }
    if (command === 'toggle-formula-bar') {
      const next = !formulaBarVisible
      document.getElementById('univer-container')?.classList.toggle('formula-bar-hidden', !next)
      setFormulaBarVisible(next)
      setMessage(t(next ? 'appFormulaBarShown' : 'appFormulaBarHidden'))
      return
    }
    if (command === 'spell-check') {

      if (!spellcheckOn) {
        setMessage(t('appSpellOff'))
        return
      }
      setSpellDialogOpen(true)
      return
    }
    if (command === 'spellcheck-toggle') {
      const next = !spellcheckOn
      setSpellcheckOn(next)
      storeSpellcheckEnabled(next)
      setMessage(t(next ? 'appSpellOn' : 'appSpellOff'))
      return
    }
    const runtime = univerRef.current
    if (command === 'calc-mode:auto' || command === 'calc-mode:manual') {
      if (!runtime) return
      const manual = command === 'calc-mode:manual'
      setManualCalculation(runtime, manual)
      setCalcManual(manual)

      if (!manual) calculateNow(runtime)
      setMessage(t(manual ? 'appCalcManualOn' : 'appCalcAutoOn'))
      return
    }
    if (command === 'calculate-now' || command === 'calculate-sheet') {
      if (!runtime) return
      if (command === 'calculate-now') calculateNow(runtime)
      else calculateSheet(runtime)
      setMessage(t('appRecalculated'))
      return
    }
    handleRibbonCommandImpl(ribbonContext(), command)
  }

  function addWatchSelection(): void {
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getActiveSheet()
    const selection = workbook?.getActiveRange()?.getRange()
    if (!workbook || !worksheet || !selection) return
    const sheetId = worksheet.getSheetId()
    const seen = new Set(watchCells.map(watchKey))
    const added: WatchCell[] = []
    const CAP = 20
    outer: for (let row = selection.startRow; row <= selection.endRow; row += 1) {
      for (let column = selection.startColumn; column <= selection.endColumn; column += 1) {
        if (added.length >= CAP) break outer
        const cell = { sheetId, row, column }
        if (!seen.has(watchKey(cell))) added.push(cell)
      }
    }
    if (added.length > 0) setWatchCells([...watchCells, ...added])
  }

  function resolveWatch(cell: WatchCell): WatchRowValue | null {
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getSheetBySheetId(cell.sheetId)
    if (!worksheet) return null
    const range = worksheet.getRange(cell.row, cell.column, 1, 1)
    return {
      sheetName: worksheet.getSheetName(),
      value: range.getDisplayValue() ?? '',
      formula: range.getFormula() ?? '',
    }
  }

  function selectionStyle(
    range: NonNullable<ReturnType<ActiveWorkbook['getActiveRange']>>,
  ): IStyleData {

    return range.getCellStyleData() ?? {}
  }

  function anchorCellValue(): number | string | null {
    try {
      const value = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveRange()?.getValue()
      return typeof value === 'number' || typeof value === 'string' ? value : null
    } catch {
      return null
    }
  }

  function sheetDataExtent(worksheet: UniverWorksheet): DataExtent {
    const state = lazyWorkbookRef.current
    const fileExtent = state ? lazySheetScreenExtent(state, worksheet.getSheetId()) : null
    return {
      lastRow: Math.max(worksheet.getLastRow(), (fileExtent?.rows ?? 0) - 1),
      lastColumn: Math.max(worksheet.getLastColumn(), (fileExtent?.columns ?? 0) - 1),
    }
  }

  async function insertSelectionIntoChat(): Promise<boolean> {
    clearAiScope()
    const epoch = quoteEpoch.current
    const authority = nativeAuthorityRef.current
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getActiveSheet()
    const range = workbook?.getActiveRange()
    if (!authority || !worksheet || !range || editingCellRef.current) return false
    try {
      const bounds = range.getRange()
      const sheetId = worksheet.getSheetId()
      const multiCell = bounds.endRow > bounds.startRow || bounds.endColumn > bounds.startColumn
      const extent = sheetDataExtent(worksheet)
      const clamped = clampBoundsToExtent(bounds, extent, {
        rowCount: worksheet.getMaxRows(),
        columnCount: worksheet.getMaxColumns(),
      })

      const columns = multiCell ? columnScopeHeaders(clamped, extent, (column) =>
        redactionIndexRef.current?.labelAt(sheetId, 0, column) != null
          ? placeholderSource(redactionIndexRef.current.labelAt(sheetId, 0, column)!)
          : String(worksheet.getRange(0, column, 1, 1).getDisplayValue() ?? ''),
      ) : null
      const label = scopeLabel(boundsToA1(clamped), columns ?? null, t)
      const area = { sheetId, rowStart: clamped.startRow, rowEnd: clamped.endRow + 1,
        columnStart: clamped.startColumn, columnEnd: clamped.endColumn + 1 }
      const revision = authority.selectionRevision()
      const focusToken = authority.captureFocus({ selection: area, selectionLabel: label, selectionExcerpt: '' })
      if (!focusToken) return false
      const preview = await selectionPreviewSnapshot(area, authority.readSelectionPreview)
      if (epoch !== quoteEpoch.current || nativeAuthorityRef.current !== authority || revision !== authority.selectionRevision()) return false
      setAiQuote({ focusToken, label, preview })
      return true
    } catch {
      return false
    }
  }

  refreshSelectionFormatRef.current = () => {
    let range: ReturnType<ActiveWorkbook['getActiveRange']> | undefined
    try {
      range = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveRange()
    } catch {

      return
    }
    if (!range) {
      setSelectionFormat(null)
      setSelectedTable(null)
      setActiveCellA1('')
      setPivotSelectionKey(null)
      return
    }
    setActiveCellA1(`${columnLetter(range.getColumn())}${range.getRow() + 1}`)
    setPivotSelectionKey(pivotSelectionKeyImpl(pivotContext()))
    const tableEcho = selectedTableEcho(tableDesignContext())
    setSelectedTable((previous) =>
      selectedTableEquals(previous, tableEcho) ? previous : tableEcho,
    )
    let pattern: string
    try {
      pattern = range.getNumberFormat()
    } catch {

      return
    }
    const next = toSelectionFormat(selectionStyle(range), pattern, selectionLinkTarget(range))
    setSelectionFormat((previous) => (selectionFormatEquals(previous, next) ? previous : next))
  }

  function selectionLinkTarget(
    range: NonNullable<ReturnType<ActiveWorkbook['getActiveRange']>>,
  ): string | null {
    const state = lazyWorkbookRef.current
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!state || !sheetId) return null
    const row = range.getRow()
    const column = range.getColumn()
    const journaled = hyperlinkEditAt(state.editJournal, sheetId, row, column)
    if (journaled !== undefined) return journaled
    return state.hyperlinkTargets.get(sheetId)?.get(`${row}:${column}`) ?? null
  }

  async function openLazyWorkbook(
    opened: WorkbookFile,
    opts?: { onInitialRangeLoaded?: () => void; canReplace?: () => boolean },
  ): Promise<boolean> {
    if (!(await commitActiveEditor())) return false
    await untilCellFontsLoaded(registerCellFontAliases(workbookFontFamilies(opened)))
    if (opts?.canReplace && !opts.canReplace()) return false
    const selected: WorkbookFile = {
      ...opened,
      name: friendlyWorkbookName(opened),
      visuals: opened.visuals.map((visual) =>
        visual.kind === 'chart' && visual.chart !== undefined
          ? { ...visual, chart: withDefaultBarLabels(visual.chart) }
          : visual,
      ),
    }
    const cellCounts = workbookCellCounts(selected.sheets)
    setAgentEdit(null)
    setWorkbookFile(selected)

    resetCalculationMode(univerRef.current)
    setCalcManual(false)

    clearVerifiedFormulaValues()
    const previous = lazyWorkbookRef.current
    if (previous) {
      clearLazyState(previous)
      void window.desktopApi.closeWorkbook(previous.file.sessionId).catch(() => undefined)
    }
    if (demoVisualInstallTimerRef.current) {
      clearTimeout(demoVisualInstallTimerRef.current)
      demoVisualInstallTimerRef.current = null
    }
    disposeVisuals(demoVisualDisposablesRef.current)
    demoVisualDisposablesRef.current = []

    for (const sheetId of [...pageBreakLayersRef.current.keys()]) disposePageBreakLayers(sheetId)
    setPageBreakPreviewSheets(new Set())
    const state: LazyWorkbookState = {
      file: selected,
      generation: Date.now(),
      loadedRanges: new Map(),
      streamAliases: new Map(),
      loadingKeys: new Map(),
      retryTimers: new Map(),
      appliedMerges: new Map(),
      appliedRowKeys: new Map(),
      measuredWrapRows: new Map(),
      rowColStyleKeys: new Map(),
      sheetProtections: new Map(),
      sheetPageBreaks: new Map(),
      sheetFilePageSetups: new Map(),
      sheetProtectedRanges: new Map(),
      uninstalledDefinedNames: new Set(),
      appliedCfSheets: new Set(),
      appliedFilterSheets: new Set(),
      appliedDvSheets: new Set(),
      decorationsPendingSheets: new Set(),
      hyperlinkTargets: new Map(),
      frozenStripKeys: new Map(),
      frozenRowStripKeys: new Map(),
      filterOrigins: new Map(),
      restoredFilterSpans: new Map(),
      showFormulaSheets: new Set(
        selected.sheets.filter((sheet) => sheet.showFormulas).map((sheet) => sheet.id),
      ),
      formulaMode: opensInFormulaMode(cellCounts),
      editJournal: createEditJournal(),
      flags: { preloadComplete: false, preloadRunning: false },
      closure: { status: 'idle', pinned: new Map() },
      formulaText: new Map(),
      formulaTextTruncated: new Set(),
      sharedFormulaGroups: new Map(),
      cachedFormulaValues: new Map(),
      pivotDefinitions: new Map(),
      hiddenFileRows: new Map(),
      hiddenRowsCoveredThrough: new Map(),
      outline: new Map(),
      recalc: {
        timer: null,
        generation: 0,
        failures: 0,
        engineOverBudget: recalcOverBudgetAtOpen(selected.fileBytes, cellCounts.gridCells),
        formulaCells: new Map(),
        overlay: new Map(),
        externalOverlay: new Map(),
        incompleteRuns: new Set(),
        follow: new Map(),
        running: false,
        lastRunAt: 0,
      },
    }

    for (const sheet of selected.sheets) {
      for (const columnWidth of sheet.columnWidths) {
        if (columnWidth.outlineLevel === undefined && !columnWidth.collapsed) continue
        const cols = sheetOutline(state, sheet.id).cols
        const endColumn = Math.min(columnWidth.endColumn, sheet.columnCount - 1)
        for (let column = columnWidth.startColumn; column <= endColumn; column += 1) {
          cols.set(column, {
            level: columnWidth.outlineLevel ?? 0,
            collapsed: columnWidth.collapsed ?? false,
          })
        }
      }
    }
    lazyWorkbookRef.current = state
    void loadRowOutlines(state, lazyWorkbookRef)

    redactionIndexRef.current = WITHHELD_UNKNOWN
    clearAiScope()
    redactionStatesRef.current = []
    loadedRedactionStatesRef.current = null
    void window.desktopApi
      .readWorkbookRedactions({ sessionId: selected.sessionId })
      .then((result) => {

        if (lazyWorkbookRef.current !== state) return
        const session = redactionSessionFor(result, getActiveSheetInfo().sheets, t)
        redactionIndexRef.current = session.index
        redactionStatesRef.current = result.status === 'ok' ? result.states : []
        watchStructuralEditsForMarks()

        loadedRedactionStatesRef.current =
          result.status === 'unreadable' ? null : redactionStatesRef.current
        clearAiScope()
        refreshSelectionFormatRef.current()
        const redactionMessage = session.error ?? session.notice
        if (redactionMessage !== null) setMessage(redactionMessage)
      })
      .catch((error: unknown) => {
        if (lazyWorkbookRef.current !== state) return

        const reason = error instanceof Error ? error.message : String(error)
        redactionIndexRef.current = redactionSessionFor(
          { status: 'unreadable', error: reason },
          [],
          t,
        ).index
        setMessage(reason)
      })

    const pivotDefinitionLoads: Promise<void>[] = []
    for (const sheet of selected.sheets) {
      for (const pivot of sheet.pivotTables) {
        if (pivot.cachePath === null) continue
        pivotDefinitionLoads.push(
          window.desktopApi
            .readPivotDefinition({
              sessionId: selected.sessionId,
              path: pivot.path,
              cachePath: pivot.cachePath,
            })
            .then((definition) => {
              if (lazyWorkbookRef.current === state) {
                state.pivotDefinitions.set(pivot.path, definition)
              }
            })
            .catch(() => undefined),
        )
      }
    }
    void Promise.all(pivotDefinitionLoads)
      .then(() => window.desktopApi.readSlicerState({ sessionId: selected.sessionId }))
      .then((entries) => {
        if (lazyWorkbookRef.current !== state || entries.length === 0) return
        const restored = restoreSlicerPanels(state, entries)
        setSlicers(restored)
      })
      .catch(() => undefined)

    if (import.meta.env.DEV) {
      ;(window as unknown as Record<string, unknown>).__journal = state.editJournal
      ;(window as unknown as Record<string, unknown>).__lazyState = state
      ;(window as unknown as Record<string, unknown>).__univerRuntime = univerRef.current
      ;(window as unknown as Record<string, unknown>).__univerAPI = univerRef.current?.univerAPI

      ;(window as unknown as Record<string, unknown>).__workbookSkill =
        createWorkbookSkill(sheetsSkillDeps())

      ;(window as unknown as Record<string, unknown>).__ribbonCommand = handleRibbonCommand
    }

    if ((window as unknown as Record<string, unknown>).__neuproseDebugHooks === true) {
      ;(window as unknown as Record<string, unknown>).__neuproseDebug = {
        univerAPI: univerRef.current?.univerAPI,
        findReplaceService: univerRef.current?.univer.__getInjector().get(IFindReplaceService),

        focusContext: () => {
          const injector = univerRef.current?.univer.__getInjector()
          const active = document.activeElement as HTMLElement | null
          return {
            focusedUnitId:
              injector?.get(IUniverInstanceService).getFocusedUnit()?.getUnitId() ?? null,
            activeWorkbookId: univerRef.current?.univerAPI.getActiveWorkbook()?.getId() ?? null,
            activeUComp: active?.dataset?.uComp ?? null,
            docHasFocus: document.hasFocus(),
          }
        },
      }
    }
    setRevision(0)
    setPreview(null)
    lazyPreviewRef.current = null
    setPendingEdits(0)

    setSlicers([])
    setSlicerPicker(null)
    setTimelines([])
    setTimelinePicker(null)
    slicersDirtyRef.current = false
    removedSlicerPartsRef.current = []
    disposeVisuals(visualDisposablesRef.current)
    loadWorkbookSkeleton(univerRef.current, selected)
    applyWorkbookNotes(univerRef.current, selected)
    threadStore.load(selected)
    threadPane.close()
    applyDefinedNames(univerRef.current, selected, state)
    const runtime = univerRef.current
    if (runtime) {
      requestAnimationFrame(() => {
        const workbook = runtime.univerAPI.getActiveWorkbook()
        if (!workbook) {
          opts?.onInitialRangeLoaded?.()
          return
        }

        const tableInstalls: Promise<unknown>[] = []
        const sessionNames = state.editJournal.tableAdds.map((table) => table.name)
        for (const entry of planFileTableRegistrations(selected.sheets, sessionNames)) {
          const ws = workbook.getSheetBySheetId(entry.sheetId)
          if (!ws) continue
          const { tableId, tableName } = entry
          try {

            const columnOptions = entry.columns
              ? {
                  columns: entry.columns.map((name, columnIndex) => ({
                    id: `${tableId}-col-${columnIndex}`,
                    displayName: name,
                  })),
                }
              : undefined
            const added = ws.addTable(
              tableName,
              entry.range,
              tableId,
              columnOptions as never,
            ) as unknown

            tableInstalls.push(
              Promise.resolve(added)
                .then(() =>
                  (
                    ws as unknown as {
                      addTableTheme(id: string, theme: { name: string }): unknown
                    }
                  ).addTableTheme(tableId, { name: `plain-${tableId}` }),
                )

                .catch(() => undefined),
            )
          } catch {

          }
        }

        void Promise.allSettled(tableInstalls).then(() => {
          if (lazyWorkbookRef.current !== state) return
          consumePendingUndoCarry(runtime, workbook.getId())
        })
        const worksheet = workbook.getActiveSheet()
        if (!worksheet) {
          opts?.onInitialRangeLoaded?.()
          return
        }

        applyShowFormulasView(runtime, state, worksheet.getSheetId())
        setActiveSheetId(worksheet.getSheetId())
        queueVisualInstall(
          runtime,
          lazyWorkbookRef,
          visualDisposablesRef,
          visualInstallTimerRef,
          chartEditRef,
          chartVectorRef,
          shapeEditRef,
        )

        const restore = viewRestoreRef.current
        viewRestoreRef.current = null
        const restoredSheet = restore ? workbook.getSheetBySheetId(restore.sheetId) : null
        try {
          if (restore && restoredSheet) {
            workbook.setActiveSheet(restoredSheet)
            restoredSheet.getRange(restore.row, restore.column, 1, 1).activate()

            restoredSheet.scrollToCell(restore.viewRow, restore.viewColumn)
          } else {
            worksheet.scrollToCell(0, 0)
          }
        } catch {

        }

        void loadVisibleRange(
          runtime,
          lazyWorkbookRef,
          restoredSheet ?? worksheet,
          setMessage,
          restore && restoredSheet
            ? { row: restore.viewRow, column: restore.viewColumn }
            : undefined,
        ).then(
          () => opts?.onInitialRangeLoaded?.(),
          (error: unknown) => {
            setMessage(error instanceof Error ? error.message : t('appLoadRangeFailed'))
            opts?.onInitialRangeLoaded?.()
          },
        )
        if (state.formulaMode) {
          void startFullLoad(runtime, lazyWorkbookRef, setMessage)
        } else {

          setTimeout(() => {
            void activateFormulaClosure(runtime, lazyWorkbookRef, setMessage)
          }, 1500)
        }
      })
    } else {
      opts?.onInitialRangeLoaded?.()
    }
    return true
  }

  function focusSheetGrid(framesLeft = 10): void {
    const runtime = univerRef.current
    if (!runtime) return
    if (!document.hasFocus()) {
      window.addEventListener('focus', () => focusSheetGrid(), { once: true })
      return
    }
    const active = document.activeElement
    const chromeHoldsFocus =
      active !== null &&
      active !== document.body &&
      active.isConnected &&
      !active.closest('#univer-container')
    if (chromeHoldsFocus) return
    const editor = document.querySelector<HTMLElement>('#univer-container [contenteditable="true"]')
    if (editor?.closest('[inert]') && framesLeft > 0) {
      requestAnimationFrame(() => focusSheetGrid(framesLeft - 1))
      return
    }
    runtime.univer.__getInjector().get(ILayoutService).focus()
    if (editor && document.activeElement !== editor) editor.focus()
  }

  async function handleInspectWorkbook(): Promise<void> {
    if (workbookOpeningRef.current) return
    workbookOpeningRef.current = true
    setOpeningWorkbook(true)

    importCancelledRef.current = false
    const finishOpening = (): void => {
      workbookOpeningRef.current = false
      setOpeningWorkbook(false)
      focusSheetGrid()
    }
    try {
      if (!window.desktopApi) {
        throw new Error(t('appBridgeUnavailable'))
      }
      let selected = await window.desktopApi.selectWorkbook()
      if (!selected) {

        setMessage(importCancelledRef.current ? t('appImportCanceled') : t('appOpenCanceled'))
        finishOpening()
        return
      }
      if ('passwordRequired' in selected) {
        const encryptedPath = selected.path
        let passwordError: string | null = null
        let decryptedWorkbook: WorkbookFile | null = null
        while (decryptedWorkbook === null) {
          const password = await requestEncryptedWorkbookPassword(passwordError)
          if (password === null) break
          try {
            decryptedWorkbook = await window.desktopApi.openEncryptedWorkbook(
              encryptedPath,
              password,
            )
          } catch (error: unknown) {
            passwordError = error instanceof Error ? error.message : t('appOpenFailed')
          }
        }
        selected = decryptedWorkbook
        if (!selected) {
          setMessage(importCancelledRef.current ? t('appImportCanceled') : t('appOpenCanceled'))
          finishOpening()
          return
        }
      }
      if (!(await openLazyWorkbook(selected, { onInitialRangeLoaded: finishOpening }))) {
        finishOpening()
        setMessage(t('appOpenFailed'))
        return
      }
      setEmptyCsvNotice(selected.emptyCsv === true)

      setMessage('')
    } catch (error: unknown) {
      setMessage(error instanceof Error ? error.message : t('appOpenFailed'))
      finishOpening()
    }
  }

  async function handleSave(
    mode: 'save' | 'save-as' | 'recovery',
    quiet = false,
    explicitTarget?: { path: string; overwrite: boolean },
    defaultName?: string,
  ): Promise<SaveOutcome> {

    const gate = saveGateRef.current
    if (mode === 'recovery' && gate.busy) return { ok: false }
    return gate.run(async () => {
      if (!(await commitActiveEditor())) return { ok: false }
      const outcome = await handleSaveImpl(saveContext(), mode, quiet, explicitTarget, defaultName)
      if (outcome.ok && mode !== 'recovery') checkpointDirtyRef.current = false
      return outcome
    })
  }
  async function updateWorkbookPassword(newPassword: string): Promise<string | null> {
    try {
      return await saveGateRef.current.run(async () => {
        if (!(await commitActiveEditor())) return t('appSaveFailed')
        const beforeSave = lazyWorkbookRef.current
        if (!beforeSave?.file.passwordProtected) {
          return t('appWorkbookNotPasswordProtected')
        }

        const saved = await handleSaveImpl(saveContext(), 'save', true)
        const current = lazyWorkbookRef.current
        if (!current) return t('appWorkbookNotReady')
        if (!saved.ok && journalSize(current.editJournal) > 0) {
          return saved.error ?? t('appSaveFailed')
        }
        if (!current.file.passwordProtected) {
          return t('appWorkbookNotPasswordProtected')
        }

        const result = await window.desktopApi.updateWorkbookPassword(
          current.file.sessionId,
          newPassword,
        )
        const file: WorkbookFile = { ...current.file, ...result }
        lazyWorkbookRef.current = { ...current, file }
        setWorkbookFile(file)
        setMessage(t('appWorkbookPasswordChanged'))
        return null
      })
    } catch (error: unknown) {
      return error instanceof Error ? error.message : t('appSaveFailed')
    }
  }

  async function nameWithAi(): Promise<void> {
    const stem = await modelSaveAsName(readContext())
    if (!stem) return
    await handleSave('save-as', false, undefined, stem)
  }
  closeSaveRef.current = async () => {
    if (!(await commitActiveEditor())) {
      window.desktopApi?.reportCloseSaveResult?.(false)
      return
    }
    const state = lazyWorkbookRef.current
    if (!state || journalSize(state.editJournal) === 0) {
      window.desktopApi?.reportCloseSaveResult?.(true)
      return
    }
    const outcome = await handleSave('save')

    const after = lazyWorkbookRef.current
    window.desktopApi?.reportCloseSaveResult?.(
      outcome.ok && (after === null || journalSize(after.editJournal) === 0),
    )
  }
  function sortColumnOptions(): { label: string; colIndex: number }[] {
    const range = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveRange()
    if (!range) return []
    const start = range.getColumn()
    const width = Math.min(range.getWidth(), 26)
    return Array.from({ length: width }, (_, offset) => ({
      label: t('appColumnLabel', { col: columnLabel(start + offset) }),
      colIndex: start + offset,
    }))
  }

  menuActionRef.current = (action) => {
    if (action !== 'open' && (openingWorkbook || workbookOpeningRef.current)) return
    if (action === 'open') {
      void handleInspectWorkbook()
    } else if (action === 'print') {
      void openPrintPreviewHost(pageLayoutContext()).then(setPrintHost)
    } else if (action === 'export-pdf') {
      void handleExportPdfImpl(pageLayoutContext())
    } else if (action === 'export-csv') {
      void handleExportCsvImpl(csvExportContext())
    } else if (action === 'undo' || action === 'redo') {

      const active = document.activeElement
      if (active instanceof HTMLTextAreaElement || active instanceof HTMLInputElement) {
        document.execCommand(action)
      } else if (action === 'undo') {
        void univerRef.current?.univerAPI.undo()
      } else {
        void univerRef.current?.univerAPI.redo()
      }
    } else {
      void handleSave(action)
    }
  }
  handleSaveRef.current = handleSave

  mcpSheetHandlersRef.current = {
    hasWorkbook: () =>
      univerRef.current?.univerAPI.getActiveWorkbook() != null && lazyWorkbookRef.current != null,
    context: () => getActiveSheetInfo(),

    readCells: (addresses, sheetId) => {
      const cells = readCellsImpl(readContext(), addresses, sheetId)
      return Object.fromEntries(
        Object.entries(cells).map(([address, cell]) => {
          const value = modelCellValue(cell)
          return [
            address,
            {
              value,
              ...(cell.value !== value ? { display: cell.value } : {}),
              ...(cell.formula === undefined ? {} : { formula: cell.formula }),
            },
          ]
        }),
      )
    },
    sheets: () => getActiveSheetInfo().sheets.map((sheet) => ({ id: sheet.id, name: sheet.name })),

    focusSheet: (sheetId, address) => {
      const runtime = univerRef.current
      if (!runtime) return
      const workbook = runtime.univerAPI.getActiveWorkbook()
      const worksheet = workbook?.getSheetBySheetId(sheetId)
      if (!workbook || !worksheet) return
      focusWorksheet(worksheet, () => {
        if (worksheet.getSheetId() !== workbook.getActiveSheet()?.getSheetId()) {
          workbook.setActiveSheet(worksheet)
        }
      })
      if (address === undefined) return
      try {
        const { row, column } = parseAddress(address)
        void ensureLazyRangeLoaded(
          runtime,
          lazyWorkbookRef,
          worksheet,
          { startRow: row, endRow: row, startColumn: column, endColumn: column },
          setMessage,
        )
        worksheet.getRange(row, column, 1, 1).activate()
      } catch {

      }
    },
    applyOps: async (ops, dryRun) => {
      const runtime = univerRef.current
      const state = lazyWorkbookRef.current
      const workbook = runtime?.univerAPI.getActiveWorkbook()
      if (!runtime || !state || !workbook) {
        return { ok: false, reason: t('appNoWorkbookOpen') }
      }
      if (dryRun) {
        try {
          const plan = planFromOps(ops, workbook, 'mcp')
          return {
            ok: true,
            dryRun: true,
            structuralChanges: plan.structuralChanges.map((change) => change.label),
            formatChanges: plan.formatChanges.map((change) => change.label),
            cellChanges: plan.cellChanges
              .slice(0, 100)
              .map((change) => ({ address: change.address, after: change.after.value })),
            cellChangeCount: plan.cellChanges.length,
            sheetRenames: plan.sheetRenames.map((rename) => `${rename.before} -> ${rename.after}`),
          }
        } catch (error: unknown) {
          return { ok: false, reason: error instanceof Error ? error.message : String(error) }
        }
      }
      const outcome = await runUiOps(ops)
      if (!outcome.ok) return outcome

      const targets = formulaTargetsFromOps(ops)
      if (targets.length === 0) return outcome
      const values = await awaitFormulaValues(targets, (addresses, sheetId) =>
        readCellsImpl(readContext(), [...addresses], sheetId),
      )

      for (const cell of values) {
        rememberFormulaValue(cell.sheetId, cell.address, { formula: cell.formula ?? '' })
      }
      return { ...outcome, formulaValues: values }
    },
    saveTo: async (path, overwrite) => handleSave('save-as', true, { path, overwrite }),
  }
  useEffect(() => {
    const handlers = mcpSheetHandlersRef
    return installSheetsMcpBridge({
      hasWorkbook: () => handlers.current?.hasWorkbook() ?? false,
      context: () => handlers.current?.context(),
      readCells: (addresses, sheetId) => handlers.current?.readCells(addresses, sheetId) ?? {},
      sheets: () => handlers.current?.sheets() ?? [],
      focusSheet: (sheetId, address) => handlers.current?.focusSheet(sheetId, address),
      applyOps: async (ops, dryRun) =>
        (await handlers.current?.applyOps(ops, dryRun)) ?? { ok: false, reason: 'not ready' },
      saveTo: async (path, overwrite) =>
        (await handlers.current?.saveTo(path, overwrite)) ?? {
          ok: false,
          error: 'the spreadsheet is not ready',
        },
    })
  }, [])

  function refreshLazyVisuals(state: LazyWorkbookState): void {
    const runtime = univerRef.current
    if (!runtime || lazyWorkbookRef.current !== state) return
    setPendingEdits(journalSize(state.editJournal))
    setVisualEditTick((tick) => tick + 1)
    queueVisualInstall(
      runtime,
      lazyWorkbookRef,
      visualDisposablesRef,
      visualInstallTimerRef,
      chartEditRef,
      chartVectorRef,
      shapeEditRef,
    )
  }

  function refreshDemoVisuals(): void {
    if (lazyWorkbookRef.current) return
    setVisualEditTick((tick) => tick + 1)
    queueDemoVisualInstallForActiveSheet()
  }

  const chartSyncRef = useRef<{
    timer: ReturnType<typeof setTimeout> | null
    dirty: Map<string, CellBounds>
    pending: Map<string, CellBounds>
  }>({ timer: null, dirty: new Map(), pending: new Map() })

  function queueChartDataSync(sheetId: string, bounds: CellBounds): void {
    queueChartDataSyncImpl(visualSyncContext(), sheetId, bounds)
  }

  chartEditRef.current = (editKey, edit) => applyChartEditImpl(visualSyncContext(), editKey, edit)
  chartVectorRef.current = (editKey, rangeText) =>
    readChartVectorImpl(visualSyncContext(), editKey, rangeText)
  shapeEditRef.current = (visualId, changes) =>
    applyShapeEditImpl(visualSyncContext(), visualId, changes)

  const selectedChart = (() => {
    if (!selectedVisual || selectedVisual.kind !== 'chart') return null
    const state = lazyWorkbookRef.current
    const live: WorkbookVisualObject | undefined = state
      ? [...state.file.visuals, ...state.editJournal.visualAdds].find(
          (candidate) => candidate.id === selectedVisual.id,
        )
      : (adapterRef.current.findVisual(selectedVisual.id) ?? undefined)
    if (!live?.chart || (state && state.editJournal.visualEdits.get(live.id)?.remove)) return null
    const pending =
      state && live.chartPath ? state.editJournal.chartEdits.get(live.chartPath) : undefined
    const currentChart = pending ? applyChartStateEdit(live.chart, pending) : live.chart
    const convertible = convertibleType(live.chart)
    const currentType = pending?.chartType ?? convertible
    const isPie =
      currentType !== null
        ? currentType === 'pie' || currentType === 'doughnut'
        : live.chart.chartTypes.some((type) => type.includes('pie') || type.includes('doughnut'))
    return {
      title: pending?.title ?? live.chart.title,
      convertible,
      currentType,
      canEdit: !state || live.chartPath !== undefined || live.id.startsWith('added-'),
      isPie,
      hasAxes: currentType !== null && !isPie,

      canLabel: pending?.chartType !== undefined || chartSupportsDataLabels(live.chart.chartTypes),
      seriesCount: currentChart.series.length,
      categoryCount: currentChart.series[0]?.categories.length ?? 0,
      series: currentChart.series,
      legend: pending?.legend ?? live.chart.legend,
      axisTitles: { ...live.chart.axisTitles, ...pending?.axisTitles },
      dataLabels: pending?.dataLabels ?? live.chart.dataLabels,
      grouping: pending?.grouping ?? live.chart.grouping,
    }
  })()

  const selectedShape = ((): SelectedShapeRibbon | null => {
    if (!selectedVisual || selectedVisual.kind !== 'shape') return null
    const state = lazyWorkbookRef.current
    if (!state) return null
    const live = [...state.file.visuals, ...state.editJournal.visualAdds].find(
      (candidate) => candidate.id === selectedVisual.id,
    )
    if (!live || !(isEditableShape(live) || isEditableFileVisual(live))) return null
    const edit = state.editJournal.visualEdits.get(live.id)
    if (edit?.remove) return null
    return {
      fillColor: edit?.fillColor ?? live.fillColor,
      lineColor: edit?.lineColor ?? live.lineColor,
    }
  })()

  const activePageLayout = (() => {
    const worksheet = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
    const journalState = worksheet
      ? (lazyWorkbookRef.current?.editJournal.pageSetup.get(worksheet.getSheetId()) ?? {})
      : {}
    return {
      ...journalState,
      showGridlines:
        journalState.showGridlines ?? (worksheet ? !worksheet.hasHiddenGridLines() : true),
      showHeadings:
        journalState.showHeadings ??
        (worksheet
          ? worksheet.getSheet().getConfig().rowHeader.hidden !== BooleanNumber.TRUE
          : true),
      rightToLeft: journalState.rightToLeft ?? (worksheet ? sheetIsRightToLeft(worksheet) : false),
      pageBreakPreview: worksheet ? pageBreakPreviewSheets.has(worksheet.getSheetId()) : false,
    }
  })()

  const activeShowFormulas = (() => {
    const state = lazyWorkbookRef.current
    const sheetId =
      activeSheetId ??
      univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!sheetId || !state) return false
    return formulaViewSheets(state).has(sheetId)
  })()

  const visualDialogTarget = (() => {
    if (!visualDialog) return null
    const state = lazyWorkbookRef.current
    return state
      ? liveVisual(state, visualDialog.visualId)
      : ((adapterRef.current.findVisual(visualDialog.visualId) as WorkbookVisualObject | null) ??
          null)
  })()
  const chartDialogTarget = (() => {
    if (!chartDialog) return null
    const state = lazyWorkbookRef.current
    const live: WorkbookVisualObject | undefined = state
      ? [...state.file.visuals, ...state.editJournal.visualAdds].find(
          (candidate) =>
            candidate.chartPath === chartDialog.editKey || candidate.id === chartDialog.editKey,
        )
      : (adapterRef.current.findVisual(chartDialog.editKey) ?? undefined)

    if (!live?.chart || (state && state.editJournal.visualEdits.get(live.id)?.remove)) return null
    const pending =
      state && live.chartPath ? state.editJournal.chartEdits.get(live.chartPath) : undefined
    return {
      visualId: live.id,
      chart: applyChartStateEdit(live.chart, pending),
      supported: chartSupportsSeriesReplace(live.chart.chartTypes),
    }
  })()

  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__neuproseControl = (req: ControlRequest) =>
      handleSheetsControl(
        req,
        univerRef.current?.univerAPI.getActiveWorkbook(),
        lazyWorkbookRef.current !== null,
      )
  })


  return (
    <>
      <ToastHost />
      {recoveryPrompt && (
        <RecoveryDialog
          prompt={recoveryPrompt}
          onChoose={(restore) => {
            setRecoveryPrompt(null)
            window.desktopApi?.replyRecoveryPrompt?.(restore)
          }}
        />
      )}
      {fullLoadPrompt && (
        <div className="dialog-backdrop">
          <div
            className="format-cells-dialog recovery-dialog"
            role="dialog"
            aria-label={t('appFullLoadFilterTitle')}
          >
            <section className="dialog-body">
              <div className="recovery-heading">
                <h2>{t('appFullLoadFilterTitle')}</h2>
              </div>
              <p className="recovery-body">
                {t(fullLoadPrompt === 'ask' ? 'appFullLoadFilterBody' : 'appFullLoadTooLarge')}
              </p>
            </section>
            <div className="dialog-actions">
              <button className="secondary" onClick={() => setFullLoadPrompt(null)}>
                {t('appDialogCancel')}
              </button>
              {fullLoadPrompt === 'ask' && (
                <button
                  className="primary-action"
                  autoFocus
                  onClick={() => {
                    setFullLoadPrompt(null)
                    const runtime = univerRef.current
                    if (!runtime) return
                    setMessage(t('appFullLoadRunning'))

                    void startFullLoad(runtime, lazyWorkbookRef, setMessage)
                  }}
                >
                  {t('appFullLoadStart')}
                </button>
              )}
            </div>
          </div>
        </div>
      )}
      {visualDialog && visualDialogTarget && (
        <VisualDialog
          kind={visualDialog.kind}
          visual={visualDialogTarget}
          frame={
            lazyWorkbookRef.current
              ? visualFrameInfo(lazyWorkbookRef.current, visualDialogTarget.id)
              : null
          }
          onApply={(changes) => {
            const state = lazyWorkbookRef.current
            const runtime = univerRef.current
            if (visualDialog.kind === 'size') {
              const { size, editAs } = changes as SizeDialogResult
              const edit =
                size && state && runtime
                  ? frameChangeEdit(state, runtime, visualDialogTarget, size)
                  : null
              if (!edit && !editAs) return
              shapeEditRef.current(visualDialogTarget.id, {
                ...edit,
                ...(editAs ? { editAs } : {}),
              })
              return
            }
            shapeEditRef.current(visualDialogTarget.id, changes as ShapeEditChanges)
          }}
          onClose={() => setVisualDialog(null)}
        />
      )}
      {viewImage && (
        <ImageViewer
          src={viewImage}
          lang={getLang()}
          labels={{
            zoomIn: t('appZoomIn'),
            zoomOut: t('appZoomOut'),
            actualSize: t('appImgActualSize'),
            fitToWindow: t('appImgFitWindow'),
            save: t('appImgSaveAs'),
            close: t('appImgClose'),
          }}
          onClose={() => setViewImage(null)}
        />
      )}
      {chartDialog && chartDialogTarget && chartDialog.kind === 'format' && (
        <ChartFormatPane
          chart={chartDialogTarget.chart}
          element={
            chartElement?.visualId === chartDialogTarget.visualId ? chartElement.element : null
          }
          onEdit={(edit) => chartEditRef.current(chartDialog.editKey, edit)}
          onClose={() => setChartDialog(null)}
        />
      )}
      {chartDialog && chartDialogTarget && chartDialog.kind === 'select-data' && (
        <SelectDataDialog
          chart={chartDialogTarget.chart}
          supported={chartDialogTarget.supported}
          readVector={(range) => chartVectorRef.current(chartDialog.editKey, range)}
          onApply={(edit) => chartEditRef.current(chartDialog.editKey, edit)}
          onClose={() => setChartDialog(null)}
        />
      )}
      <ExcelShell
        openingWorkbook={openingWorkbook}
        onInsertSelectionIntoChat={insertSelectionIntoChat}
        sheetHasContent={sheetHasContent}
        pageLayout={activePageLayout}
        printHost={printHost}
        onClosePrint={() => setPrintHost(null)}
        calcManual={calcManual}
        queryConnections={queryConnections}
        showFormulas={activeShowFormulas}
        onGoalSeek={(setCell, toValue, byCell) => {
          const runtime = univerRef.current
          if (!runtime) return Promise.reject(new Error(t('appWorkbookNotReady')))
          return solveGoalSeek(runtime, { setCell, toValue, byCell })
        }}
        onDataTable={(input) => {
          const runtime = univerRef.current
          if (!runtime) return Promise.reject(new Error(t('appWorkbookNotReady')))
          return applyDataTable(runtime, input)
        }}
        onGetDataTableRange={() => {

          const range = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveRange()
          return range && range.getHeight() > 1 && range.getWidth() > 1 ? range.getA1Notation() : ''
        }}
        onFillSeries={(options) => {
          const runtime = univerRef.current
          return runtime ? applyFillSeries(runtime, options, t) : t('appWorkbookNotReady')
        }}
        onGetFillSeriesContext={() =>
          fillSeriesContext(univerRef.current, lazyWorkbookRef.current?.file.date1904 === true)
        }
        selectionFormat={selectionFormat}
        formatPainterActive={formatPainterActive}
        statusMessage={openingWorkbook ? t('appOpeningWorkbook') : message}
        agentEditMessage={
          !openingWorkbook && agentEdit
            ? t('appAgentCellsUpdated', { range: agentEdit.location })
            : ''
        }
        emptyCsvNotice={emptyCsvNotice}
        onOpenWorkbook={() => void handleInspectWorkbook()}
        onDismissEmptyCsvNotice={() => setEmptyCsvNotice(false)}
        onUndo={handleUndo}
        aiQuote={aiQuote}
        onAiScopeDismiss={clearAiScope}
        onAiCitation={handleAiCitation}
        canUndo={univerHist.canUndo || (!lazyWorkbookRef.current && adapterRef.current.canUndo)}
        canRedo={univerHist.canRedo}
        onCommand={handleRibbonCommandFromRibbon}
        onIsCellEditing={isCellEditing}
        zoomPercent={zoomPercent}
        statusBarFuncs={statusBarFuncs}
        onToggleStatusBarFunc={toggleStatusBarStat}
        canSave={pendingEdits > 0 || workbookFile?.unsavedNew === true}
        onSave={() => void handleSave('save')}
        canSaveAs={workbookFile !== null}
        onSaveAs={() => void handleSave('save-as')}
        onNameWithAi={() => void nameWithAi()}
        onRedo={handleRedo}
        autoSave={autoSave}
        onAutoSaveChange={setAutoSave}
        selectedChart={selectedChart}
        selectedShape={selectedShape}
        selectedVisualKind={
          selectedVisual?.kind === 'image' || selectedVisual?.kind === 'shape'
            ? selectedVisual.kind
            : null
        }
        selectedTable={selectedTable}
        outlineSummary={outlineSummarySettings(
          lazyWorkbookRef.current,
          univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId(),
        )}
        tableCreatedSeq={tableCreatedSeq}
        onGetCreateTableRange={() => createTableDefaultRange(tableDesignContext())}
        onGetSortColumns={sortColumnOptions}
        onGetSheetProtection={sheetProtectionEcho}
        onProtectSheet={protectActiveSheet}
        onUnprotectSheet={unprotectActiveSheet}
        sheetTabActions={sheetTabActions}
        onGetWorkbookProtection={workbookProtectionEcho}
        passwordProtected={workbookFile?.passwordProtected === true}
        spellcheckOn={spellcheckOn}
        formulaBarVisible={formulaBarVisible}
        crossHighlightVisible={crossHighlightVisible}
        onGetProtectedRanges={protectedRangesSnapshot}
        onApplyProtectedRanges={applyProtectedRanges}
        onGetDefinedNames={definedNameRows}
        onDefinedNameAction={handleDefinedNameAction}
        onGetPivotFields={(sourceRange) => pivotFieldOptionsImpl(pivotContext(), sourceRange)}
        onGetSourceRange={() => getSourceRangeImpl(pivotContext())}
        onCreatePivot={(request) => handleCreatePivotImpl(pivotContext(), request)}
        onGetPivotEditSeed={() => pivotEditInitialImpl(pivotContext())}
        onEditPivot={(config) => handleEditPivotApplyImpl(pivotContext(), config)}
        onGetPivotFieldMembers={(fieldIndex) => pivotFieldMembersImpl(pivotContext(), fieldIndex)}
        pivotSelectionKey={pivotSelectionKey}
        onRefreshPivot={() => handleRefreshPivotImpl(pivotContext())}
        onIsSelectionInPivot={() => isSelectionInPivotImpl(pivotContext())}
        onGetActiveCell={() => activeCellLabelImpl(dataToolsContext())}
        onGetAnchorValue={anchorCellValue}
        activeCellA1={activeCellA1}
        onGoToReference={(ref) => goToReferenceImpl(dataToolsContext(), ref)}
        onListDefinedNames={() => listDefinedNamesImpl(dataToolsContext())}
        onReadWorkbookQueries={() =>
          workbookFile
            ? window.desktopApi.readWorkbookQueries({ sessionId: workbookFile.sessionId })
            : Promise.resolve([])
        }
        onReadPasteSpecialSource={readPasteSpecialSourceFromRuntime}
        onPasteSpecial={handlePasteSpecial}
        functionArguments={functionArgumentsHost}
        onListFunctions={() => {
          const runtime = univerRef.current
          return runtime ? readLiveFunctionInfos(runtime) : []
        }}
        onCreateSubtotal={(config) => handleCreateSubtotalImpl(dataToolsContext(), config)}
        onCreateConsolidate={(config) => handleCreateConsolidateImpl(dataToolsContext(), config)}
        onGetConsolidateDefault={() => consolidateDefaultReferenceImpl(dataToolsContext())}
        onApplyHeaderFooter={(result) => handleApplyHeaderFooterImpl(pageLayoutContext(), result)}
      />
      {openingWorkbook && (
        <div className="workbook-opening-screen" role="status" aria-live="polite">
          <ImportProgressCard
            progress={importProgress}
            label={t('appOpeningWorkbook')}
            cancelLabel={t('appDialogCancel')}
            onCancel={() => {

              importCancelledRef.current = true
              void window.desktopApi?.cancelImport?.()
            }}
          />
        </div>
      )}
      {encryptedPasswordPrompt && (
        <EncryptedWorkbookPasswordDialog
          error={encryptedPasswordPrompt.error}
          onSubmit={(password) => answerEncryptedWorkbookPassword(password)}
          onClose={() => answerEncryptedWorkbookPassword(null)}
        />
      )}
      {changeWorkbookPasswordOpen && (
        <ChangeWorkbookPasswordDialog
          onSubmit={updateWorkbookPassword}
          onClose={() => setChangeWorkbookPasswordOpen(false)}
        />
      )}
      <ThreadedCommentsPane getRuntime={getRuntime} />
      <NotePicturesPane
        file={workbookFile}
        pending={pendingNotePictures()}
        onRemove={(sheetId, row, column) =>
          handleRemoveNotePicture(ribbonContext(), sheetId, row, column)
        }
        getRuntime={getRuntime}
      />
      <ThreadHoverCard hover={threadHover} />
      <NotePictureHoverCard
        card={notePopupCard}
        sessionId={workbookFile?.sessionId}
        onRemove={(sheetId, row, column) => {
          handleRemoveNotePicture(ribbonContext(), sheetId, row, column)
          setNotePopupCard(null)
        }}
      />
      {redactDialog && (
        <RedactDialog
          seed={redactDialog.seed}
          rangeLabel={redactDialog.rangeLabel}
          onSubmit={onRedactConfirm}
          onCancel={() => setRedactDialog(null)}
        />
      )}
      {findReplaceService && (
        <FindReplacePanel
          service={findReplaceService}
          getWorkbook={() =>
            univerRef.current?.univer
              .__getInjector()
              .get(IUniverInstanceService)
              .getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET) ?? null
          }
          onJumpTo={(sheetId, bounds) =>
            void selectWorkbookRange(readContext(), sheetId, bounds, setMessage)
          }
          onClose={() =>
            univerRef.current?.univer.__getInjector().get(FindReplaceController).closePanel()
          }
          registerContainer={(element) => {
            const disposable = univerRef.current?.univer
              .__getInjector()
              .get(ILayoutService)
              .registerContainerElement(element)
            return () => disposable?.dispose()
          }}
        />
      )}
      {spellDialogOpen && (
        <SpellingDialog
          onClose={() => setSpellDialogOpen(false)}
          getWorkbook={() => univerRef.current?.univerAPI.getActiveWorkbook() ?? null}
          isWithheld={(sheetId, row, column) =>
            (redactionIndexRef.current ?? NO_REDACTIONS).labelAt(sheetId, row, column) !== null
          }
          onJumpTo={(sheetId, row, column) => {
            void selectWorkbookRange(
              readContext(),
              sheetId,
              { startRow: row, endRow: row, startColumn: column, endColumn: column },
              setMessage,
            )
          }}
          lazyNote={
            lazyWorkbookRef.current && !lazyWorkbookRef.current.flags.preloadComplete
              ? t('appLoadedRegionOnly')
              : ''
          }
          sessionIgnoredRef={spellSessionIgnoredRef}
          setMessage={setMessage}
        />
      )}
      {cellsDialog !== null && univerRef.current && (
        <InsertDeleteCellsDialog
          mode={cellsDialog}
          onApply={(choice) => {
            const runtime = univerRef.current
            if (runtime) runCellsChoice(runtime, cellsDialog, choice)
          }}
          onClose={() => setCellsDialog(null)}
        />
      )}
      {advancedFilterColumns !== null && (
        <AdvancedFilterDialog
          columns={advancedFilterColumns}
          onApply={(criteria) => handleApplyAdvancedFilterImpl(dataToolsContext(), criteria)}
          onClose={() => setAdvancedFilterColumns(null)}
        />
      )}
      {symbolDialogOpen && (
        <SymbolDialog
          onInsert={(char) => handleInsertSymbolImpl(dataToolsContext(), char)}
          onClose={() => setSymbolDialogOpen(false)}
        />
      )}
      {screenshotDialogOpen && (
        <ScreenshotDialog
          onInsert={(dataUrl, width, height) =>
            handleInsertScreenshot(visualContext(), dataUrl, width, height)
          }
          onClose={() => setScreenshotDialogOpen(false)}
        />
      )}
      {iconsDialogOpen && (
        <IconsDialog
          onInsert={(dataUrl, size, name) =>
            handleInsertIconImpl(visualContext(), dataUrl, size, name)
          }
          onClose={() => setIconsDialogOpen(false)}
        />
      )}
      {equationDialogOpen && (
        <EquationDialog
          onInsert={(dataUrl, width, height) =>
            handleInsertEquationImpl(visualContext(), dataUrl, width, height)
          }
          onClose={() => setEquationDialogOpen(false)}
        />
      )}
      {recommendedCharts !== null && (
        <RecommendedChartsDialog
          recommendations={recommendedCharts}
          onPick={(kind) => void handleInsertChartImpl(visualContext(), kind)}
          onClose={() => setRecommendedCharts(null)}
        />
      )}
      {slicerPicker !== null && (
        <SlicerFieldPicker
          fields={slicerPicker.fields}
          onPick={(field) => handleCreateSlicerImpl(pivotContext(), field)}
          onClose={() => setSlicerPicker(null)}
        />
      )}
      <SlicerPanels
        slicers={slicers}
        onToggle={(slicerId, member) => handleSlicerToggleImpl(pivotContext(), slicerId, member)}
        onSelectAll={(slicerId) => handleSlicerSelectAllImpl(pivotContext(), slicerId)}
        onRemove={(slicerId) => handleRemoveSlicerImpl(pivotContext(), slicerId)}
      />
      {timelinePicker !== null && (
        <TimelineFieldPicker
          fields={timelinePicker.fields}
          onPick={(field) => handleCreateTimelineImpl(pivotContext(), field)}
          onClose={() => setTimelinePicker(null)}
        />
      )}
      <TimelinePanels
        timelines={timelines}
        onRange={(timelineId, start, end) =>
          handleTimelineRangeImpl(pivotContext(), timelineId, { start, end })
        }
        onClear={(timelineId) => handleTimelineRangeImpl(pivotContext(), timelineId, null)}
        onRemove={(timelineId) => handleRemoveTimelineImpl(pivotContext(), timelineId)}
      />
      {watchOpen && (
        <WatchWindowPanel
          watches={watchCells}
          onResolve={resolveWatch}
          onAddSelection={addWatchSelection}
          onRemove={(key) => setWatchCells(watchCells.filter((cell) => watchKey(cell) !== key))}
          onClose={() => setWatchOpen(false)}
        />
      )}
      {linksOpen && (
        <ExternalLinksPanel
          links={linkStatuses}
          busy={linksBusy}
          notice={linksNotice}
          onUpdate={() => {
            void (async () => {
              const file = lazyWorkbookRef.current?.file
              if (!file || file.needsSaveAs || linksBusy) return
              setLinksBusy(true)
              try {
                await updateExternalLinksFlow({

                  save: () => handleSave('save', true),
                  update: () => {

                    const current = lazyWorkbookRef.current?.file
                    if (!current) return Promise.reject(new Error('Workbook is not open.'))
                    return window.desktopApi.updateExternalLinks({
                      sessionId: current.sessionId,
                    })
                  },
                  apply: (report) => {
                    const linkRuntime = univerRef.current
                    const linkState = lazyWorkbookRef.current
                    if (linkRuntime && linkState) {
                      applyExternalLinkValues(linkState, linkRuntime, report)
                    }
                  },
                  onStatuses: (report) => {
                    setLinksNotice(null)
                    setLinkStatuses(report.links)
                  },
                })
              } finally {
                setLinksBusy(false)
              }
            })()
          }}
          onBreak={(index) => {
            void (async () => {
              const file = lazyWorkbookRef.current?.file
              const sessionId = file && !file.needsSaveAs ? file.sessionId : null
              if (sessionId === null || linksBusy) return
              setLinksBusy(true)
              try {
                await breakExternalLinkFlow({
                  index,
                  readUsage: () => window.desktopApi.readExternalLinkUsage({ sessionId }),
                  journal: async (cells) => {
                    const runtime = univerRef.current
                    if (!runtime) return async () => {}
                    const restore = (await journalExternalLinkLiterals(runtime, cells)).restore
                    const stateAtJournal = lazyWorkbookRef.current
                    return async () => {

                      if (lazyWorkbookRef.current !== stateAtJournal) return
                      await restore()
                    }
                  },
                  queue: (ops) => {
                    pendingExternalLinkOpsRef.current = ops
                  },
                  clear: () => {
                    pendingExternalLinkOpsRef.current = null
                  },
                  save: () => handleSave('save'),
                })
              } finally {
                setLinksBusy(false)
                refreshLinkStatuses()
              }
            })()
          }}
          onChangeSource={(index) => {
            void (async () => {
              const file = lazyWorkbookRef.current?.file
              const sessionId = file && !file.needsSaveAs ? file.sessionId : null
              if (sessionId === null || linksBusy) return

              if (linkStatuses.find((link) => link.index === index)?.source === null) return
              const picked = await window.desktopApi.selectExternalLinkSource()
              if (!picked) return
              setLinksBusy(true)
              try {
                pendingExternalLinkOpsRef.current = {
                  broken: [],
                  retargets: [{ index, target: externalFileTarget(picked) }],
                }
                await handleSave('save')
              } finally {
                pendingExternalLinkOpsRef.current = null
                setLinksBusy(false)
                refreshLinkStatuses()
              }
            })()
          }}
          onReveal={(index) => {
            const file = lazyWorkbookRef.current?.file
            if (file) window.desktopApi.revealLinkSource({ sessionId: file.sessionId, index })
          }}
          onClose={() => setLinksOpen(false)}
        />
      )}
    </>
  )

  function definedNameRows(): {
    names: DefinedNameRow[]
    sheets: { id: string; name: string }[]
    activeSheetId: string | null
  } {
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
    const activeSheetId = workbook?.getActiveSheet()?.getSheetId() ?? null
    const sheets =
      workbook?.getSheets().map((sheet) => ({
        id: sheet.getSheetId(),
        name: sheet.getSheetName(),
      })) ?? []
    const sheetNames = new Map(sheets.map((sheet) => [sheet.id, sheet.name]))
    const names = univerDefinedNames(univerRef.current).map((defined) => {
      const localSheetId = defined.getLocalSheetId()
      const scoped = localSheetId !== undefined && localSheetId !== 'AllDefaultWorkbook'
      return {
        name: defined.getName(),
        ref: defined.getFormulaOrRefString(),
        scopeSheetId: scoped ? localSheetId : null,
        scopeLabel: scoped ? (sheetNames.get(localSheetId) ?? localSheetId) : t('appScopeWorkbook'),
      }
    })
    return { names, sheets, activeSheetId }
  }

  function handleDefinedNameAction(action: DefinedNameAction): string | null {
    const runtime = univerRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    if (!workbook || !lazyWorkbookRef.current) {
      return t('appNamesNeedFile')
    }
    try {
      if (action.kind === 'add') {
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
              name: action.name,
              formulaOrRefString: action.ref.replace(/^=/, ''),
              localSheetId: action.sheetId ?? 'AllDefaultWorkbook',
            })
            .build(),
        )
      } else {
        const target = univerDefinedNames(runtime).find((defined) => {
          const localSheetId = defined.getLocalSheetId()
          const scoped = localSheetId !== undefined && localSheetId !== 'AllDefaultWorkbook'
          const scopeSheetId = scoped ? localSheetId : null
          const originalName = action.kind === 'update' ? action.originalName : action.name
          return defined.getName() === originalName && scopeSheetId === action.scopeSheetId
        })
        if (!target) return t('appNameGone')
        if (action.kind === 'remove') {
          target.delete()
        } else {
          if (action.name !== action.originalName) target.setName(action.name)
          target.setRef(action.ref.replace(/^=/, ''))
        }
      }
    } catch (error: unknown) {
      return error instanceof Error ? error.message : t('appNameApplyFailed')
    }
    setMessage(t('appNamesUpdated'))
    return null
  }

  function sheetProtectionEcho(): { protected: boolean; hasPassword: boolean } | null {
    const state = lazyWorkbookRef.current
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!state || !sheetId) return null
    const info = effectiveSheetProtection(state, sheetId)
    return info ? { protected: info.protected, hasPassword: info.hasPassword } : null
  }

  async function protectActiveSheet(request: {
    password: string | null
    allow: SheetProtectionAllow
  }): Promise<string | null> {
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!sheetId) return t('appProtectionNeedsFile')
    const outcome = await runUiOps(
      [
        {
          op: 'protect_sheet',
          sheetId,
          protected: true,
          allow: request.allow,
          ...(request.password ? { password: request.password } : {}),
        },
      ],
      t('appProtectionWillWrite'),
    )
    return outcome.ok ? null : (outcome.reason ?? t('appApplyTxFailed'))
  }

  async function unprotectActiveSheet(password: string): Promise<string | null> {
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!sheetId) return t('appProtectionNeedsFile')
    const outcome = await runUiOps(
      [{ op: 'protect_sheet', sheetId, protected: false, password }],
      t('appProtectionWillRemove'),
    )
    return outcome.ok ? null : (outcome.reason ?? t('appApplyTxFailed'))
  }

  function workbookProtectionEcho(): boolean | null {
    const state = lazyWorkbookRef.current
    if (!state) return null
    return workbookStructureLocked(state)
  }

  function protectedRangesSnapshot(): {
    ranges: readonly {
      name: string
      sqref: string
      hasPassword: boolean

      password?: SheetPasswordHash
    }[]
    error: string | null
  } {
    const state = lazyWorkbookRef.current
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!state || !sheetId) return { ranges: [], error: t('appProtectionNeedsFile') }
    const file = state.sheetProtectedRanges.get(sheetId)
    if (!file && !state.editJournal.sheets.added.has(sheetId)) {
      return { ranges: [], error: t('appProtectionNeedsIndexed') }
    }
    return { ranges: file ?? [], error: null }
  }

  async function applyProtectedRanges(
    ranges: readonly { name: string; sqref: string; password?: string }[],
  ): Promise<string | null> {
    const state = lazyWorkbookRef.current
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!state || !sheetId) return t('appProtectionNeedsFile')
    const snapshot = protectedRangesSnapshot()
    if (snapshot.error !== null) return snapshot.error

    if (snapshot.ranges.some((range) => range.hasPassword && range.password === undefined)) {
      return t('appRangesPasswordBlocked')
    }
    const kept = new Map(snapshot.ranges.map((range) => [range.name, range]))
    const hashed = await Promise.all(
      ranges.map(async (range) => {
        if (range.password) {
          return {
            name: range.name,
            sqref: range.sqref,
            hasPassword: true,
            password: await hashSheetPassword(range.password),
          }
        }
        const prior = kept.get(range.name)
        if (prior?.password !== undefined) {
          return {
            name: range.name,
            sqref: range.sqref,
            hasPassword: true,
            password: prior.password,
          }
        }
        return { name: range.name, sqref: range.sqref, hasPassword: false }
      }),
    )
    state.sheetProtectedRanges.set(sheetId, hashed)
    recordProtectedRangesChange(state.editJournal, sheetId)
    setPendingEdits(journalSize(state.editJournal))
    setMessage(t('appRangesRecorded', { count: ranges.length }))
    return null
  }
}
