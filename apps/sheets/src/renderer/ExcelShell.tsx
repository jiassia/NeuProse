import type { IFunctionInfo } from '@univerjs/engine-formula'
import {
  Children,
  createContext,
  useContext,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from 'react'
import {
  ChevronDown as LucideChevronDown,
  ChevronUp as LucideChevronUp,
  Ellipsis as LucideEllipsis,
  PanelTopClose as LucidePanelTopClose,
  PanelTopOpen as LucidePanelTopOpen,
  Sparkles as LucideSparkles,
} from 'lucide-react'
import { platformShortcuts } from '@neuprose/i18n'
import {
  ContextMenu,
  Dropdown,
  RibbonCheckbox,
  SHAPE_GALLERY_GROUPS,
  ShapePreview,
  observeRibbonLayout,
  syncRibbonSelection,
  useDismissablePopover,
  useEscapeToClose,
  useRibbonCollapse,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  useAiSidebarEnabled,
  V2Icon,
  type V2IconName,
} from '@neuprose/ui'

import {
  BorderAllIcon,
  BorderBottomIcon,
  BorderLeftIcon,
  BorderNoneIcon,
  BorderOuterIcon,
  BorderRightIcon,
  BorderThickOuterIcon,
  BorderTopIcon,
  CaretIcon,
  RIBBON_GLYPH_ICONS,
  RedoIcon,
  SaveAsIcon,
  SaveIcon,
  UndoIcon,
} from './ribbon-icons'
import { sheetContextMenuAction } from './sheet-context-menu'

import { ColorDropdown } from './ColorDropdown'
import { FormatCellsDialog } from './FormatCellsDialog'
import type { SheetPasswordHash } from '@neuprose/xlsx-gateway/gateway/xlsx-protection-hash'

import { AllowEditRangesDialog } from './AllowEditRangesDialog'
import { ProtectSheetDialog } from './ProtectSheetDialog'
import type { SheetProtectionAllow } from '@neuprose/xlsx-gateway/gateway/xlsx-protection'
import { GoToDialog } from './GoToDialog'
import { QueriesDialog } from './QueriesDialog'
import { SheetTabContextMenu } from './SheetTabContextMenu'
import type { SheetTabActions } from './sheet-tab-actions'
import { PasteSpecialDialog } from './PasteSpecialDialog'
import {
  PASTE_SPECIAL_OPEN_SHELL_COMMAND,
  type PasteSpecialOptions,
  type PasteSpecialSource,
} from './paste-special'
import { COLOR_SCHEMES, FONT_SCHEMES, THEME_PRESETS } from './themes'
import { useI18n, type StringKey } from './i18n/locale'
import { useSyncExternalStore } from 'react'
import { pendingSheetsChangeCount, subscribeSheetsStreamOps } from './ai/SheetsStreamOverlay'
import { NameManagerDialog, type DefinedNameAction, type DefinedNameRow } from './NameManagerDialog'
import {
  NUMBER_FORMAT_LABEL,
  categoryOptionForPattern,
  numberFormatCategories,
} from './number-format'
import { setContextMenuCommandSink, registerPasteSpecialOpener } from './cell-context-menu'
import { numberFormatLabel, type SelectionFormat } from './selection-format'
import { fontFamilyGroups, useSystemFontFamilies } from './system-fonts'
import {
  isFormulaBarKeyTarget,
  isGridKeyTarget,
  shouldInterceptClearSelection,
  shouldInterceptRedoRepeat,
} from './clear-selection-keyboard'
import {
  accountingStyle,
  COMMA_STYLE,
  PERCENT_STYLE,
  RIBBON_CURRENCY_SYMBOL,
} from './excel-format-shortcuts'
import { isModalOpen, resolveGlobalShortcut } from './global-shortcuts'
import { stepFontSize } from './font-size-ladder'

import type { ChartSeriesVisualState } from '@neuprose/xlsx-gateway/domain/chart-visual'
import type {
  WorkbookConnection as QueryConnection,
  WorkbookQueriesResult,
} from '../shared/desktop-api'
import { AiChatPanel } from './ai/AiChatPanel'
import { SelectionGridPreview } from './ai/SelectionGridPreview'
import type { SelectionPreviewSnapshot } from './ai/selection-preview'
import {
  PivotDialog,
  type PivotCreateRequest,
  type PivotField,
  type OoXmlPivotConfig,
} from './PivotDialog'
import { PivotFieldPane } from './PivotFieldPane'
import type { PivotEditSeed } from './pivot-actions'
import {
  modelToConfig,
  validatePivotModel,
  type PivotLayoutModel,
  type PivotModelError,
} from './pivot-field-model'
import type { GoalSeekResult } from './goal-seek'
import { GoalSeekDialog } from './GoalSeekDialog'
import type { DataTableInput, DataTableOutcome } from './data-table'
import { DataTableDialog } from './DataTableDialog'
import type { FillSeriesOptions, FillSeriesType } from './fill-series'
import type { FillSeriesContext } from './fill-series-apply'
import { FillSeriesDialog } from './FillSeriesDialog'
import {
  registerFxButtonOpener,
  type FunctionArgumentsHost,
  type FunctionTarget,
} from './function-arguments-runtime'
import { InsertFunctionFlow } from './InsertFunctionFlow'
import { SubtotalDialog, type SubtotalConfig } from './SubtotalDialog'
import { ConsolidateDialog } from './ConsolidateDialog'
import type { ConsolidateConfig } from './consolidate'
import { HeaderFooterDialog, type HeaderFooterResult } from './HeaderFooterDialog'
import type { PrintPreviewHost } from './page-layout-actions'
import { PrintDialog } from './PrintDialog'
import type { HeaderFooterParts } from './edit-journal'
import { useModalDialog } from './modal-dialog'
import type { SelectedTableRibbon } from './table-design-actions'
import type { TableOptionKey } from './table-design'
import { builtinTablePalette, tableStyleNames, type TableStyleFamily } from './table-styles'
import { STATUS_BAR_FUNCS, type StatusBarFunc } from './status-bar-stats'
import { SHEET_ZOOM_MAX, SHEET_ZOOM_MIN, clampZoomPercent } from './zoom-range'
import { ZoomDialog } from './ZoomDialog'

const ribbonTabs = ['Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Review', 'View'] as const

type RibbonTab =
  (typeof ribbonTabs)[number] | 'Chart Design' | 'Table Design' | 'Shape Format' | 'Picture Format'
const CONTEXTUAL_TABS: readonly RibbonTab[] = [
  'Chart Design',
  'Table Design',
  'Shape Format',
  'Picture Format',
]

const TAB_LABEL: Record<RibbonTab, StringKey> = {
  Home: 'appTabHome',
  Insert: 'appTabInsert',
  'Page Layout': 'appTabPageLayout',
  Formulas: 'appTabFormulas',
  Data: 'appTabData',
  Review: 'appTabReview',
  View: 'appTabView',
  'Chart Design': 'appTabChartDesign',
  'Shape Format': 'appTabShapeFormat',
  'Table Design': 'appTabTableDesign',
  'Picture Format': 'appTabPictureFormat',
}

export interface SelectedShapeRibbon {
  readonly fillColor: string | undefined
  readonly lineColor: string | undefined
}

export interface SelectedChartRibbon {
  readonly title: string

  readonly convertible: string | null
  readonly currentType: string | null
  readonly canEdit: boolean
  readonly isPie: boolean
  readonly hasAxes: boolean

  readonly canLabel: boolean
  readonly seriesCount: number
  readonly categoryCount: number

  readonly series: readonly ChartSeriesVisualState[]
  readonly legend?: string | undefined
  readonly axisTitles?:
    | {
        category?: string | null | undefined
        value?: string | null | undefined
      }
    | undefined
  readonly dataLabels?: string | undefined
  readonly grouping?: string | undefined
}

type ChartTextTarget = 'title' | 'axis-category' | 'axis-value'

const CHART_TEXT_LABELS: Record<ChartTextTarget, { heading: StringKey; command: string }> = {
  title: { heading: 'appChartTitleEl', command: 'chart-title' },
  'axis-category': { heading: 'appCategoryAxisTitle', command: 'chart-axis-cat' },
  'axis-value': { heading: 'appValueAxisTitle', command: 'chart-axis-val' },
}

const IN_TAB = new URLSearchParams(window.location.search).get('mode') === 'tab'
const IS_MAC = navigator.platform.toLowerCase().includes('mac')

function toggleFormulaBarExpand(): void {
  document
    .querySelector<HTMLElement>('[data-u-comp="formula-bar"] .univer-w-5.univer-cursor-pointer')
    ?.click()
}

const TRANSLATE_LANGUAGES = [
  'English',
  '简体中文',
  '繁體中文',
  '日本語',
  '한국어',
  'Español',
  'Français',
  'Deutsch',
  'Português',
  'Русский',
  'العربية',
] as const

function ToolSymbol({ symbol }: { readonly symbol: string }): React.JSX.Element {
  return (
    <span className="tool-symbol" aria-hidden="true">
      {RIBBON_GLYPH_ICONS[symbol] ?? symbol}
    </span>
  )
}

function AgentChangeStatus({ receipt }: { receipt: string }) {
  const { t } = useI18n()
  const count = useSyncExternalStore(subscribeSheetsStreamOps, pendingSheetsChangeCount)
  const label = count ? t('appAgentPendingOps', { count }) : receipt
  return label ? <span title={label}>{label}</span> : null
}

interface ExcelShellProps {
  readonly openingWorkbook: boolean
  readonly onInsertSelectionIntoChat: () => Promise<boolean>
  readonly selectionFormat: SelectionFormat | null
  readonly formatPainterActive: boolean

  readonly sheetHasContent: boolean
  readonly onUndo: (steps?: number) => void

  readonly aiQuote: { focusToken: string; label: string; preview: SelectionPreviewSnapshot } | null
  readonly onAiScopeDismiss: () => void

  readonly onAiCitation: (href: string) => void
  readonly onCommand: (command: string) => void

  readonly onIsCellEditing: () => boolean

  readonly statusMessage: string
  readonly agentEditMessage: string
  readonly emptyCsvNotice: boolean
  readonly onOpenWorkbook: () => void
  readonly onDismissEmptyCsvNotice: () => void

  readonly zoomPercent: number

  readonly statusBarFuncs: readonly StatusBarFunc[]
  readonly onToggleStatusBarFunc: (func: StatusBarFunc) => void

  readonly canSave: boolean
  readonly onSave: () => void

  readonly canSaveAs: boolean
  readonly onSaveAs: () => void

  readonly onNameWithAi: () => void

  readonly onRedo: () => void

  readonly canUndo: boolean
  readonly canRedo: boolean

  readonly autoSave: boolean
  readonly onAutoSaveChange: (on: boolean) => void

  readonly selectedChart: SelectedChartRibbon | null

  readonly selectedShape: SelectedShapeRibbon | null

  readonly selectedVisualKind: 'image' | 'shape' | null

  readonly selectedTable: SelectedTableRibbon | null

  readonly outlineSummary: { below: boolean; right: boolean }

  readonly tableCreatedSeq: number

  readonly onGetCreateTableRange: () => string

  readonly onGetSortColumns: () => { label: string; colIndex: number }[]

  readonly onGetSheetProtection: () => { protected: boolean; hasPassword: boolean } | null

  readonly onProtectSheet: (request: {
    password: string | null
    allow: SheetProtectionAllow
  }) => Promise<string | null>
  readonly onUnprotectSheet: (password: string) => Promise<string | null>
  readonly sheetTabActions: SheetTabActions | null

  readonly onGetWorkbookProtection: () => boolean | null

  readonly passwordProtected: boolean

  readonly spellcheckOn: boolean
  readonly formulaBarVisible: boolean

  readonly crossHighlightVisible: boolean

  readonly onGetProtectedRanges: () => {
    ranges: readonly {
      name: string
      sqref: string
      hasPassword: boolean
      password?: SheetPasswordHash
    }[]
    error: string | null
  }
  readonly onApplyProtectedRanges: (
    ranges: readonly { name: string; sqref: string; password?: string }[],
  ) => Promise<string | null> | string | null

  readonly onGetDefinedNames: () => {
    names: DefinedNameRow[]
    sheets: { id: string; name: string }[]
    activeSheetId: string | null
  }
  readonly onDefinedNameAction: (action: DefinedNameAction) => string | null

  readonly onGetPivotFields: (sourceRange?: string) => PivotField[]
  readonly onGetSourceRange: () => string
  readonly onCreatePivot: (request: PivotCreateRequest) => string | null

  readonly onGetPivotEditSeed: () => PivotEditSeed | null
  readonly onEditPivot: (config: OoXmlPivotConfig) => string | null
  readonly onGetPivotFieldMembers: (fieldIndex: number) => string[]

  readonly pivotSelectionKey: string | null
  readonly onRefreshPivot: () => string | null
  readonly onIsSelectionInPivot: () => boolean
  readonly onGetActiveCell: () => string

  readonly onGetAnchorValue: () => number | string | null

  readonly activeCellA1: string

  readonly onGoToReference: (ref: string) => string | null
  readonly onListDefinedNames: () => readonly { name: string; ref: string }[]

  readonly onReadWorkbookQueries: () => Promise<WorkbookQueriesResult>
  readonly onReadPasteSpecialSource: () => Promise<PasteSpecialSource>

  readonly onPasteSpecial: (
    source: PasteSpecialSource,
    options: PasteSpecialOptions,
  ) => Promise<string | null>

  readonly onListFunctions: () => readonly IFunctionInfo[]
  readonly functionArguments: FunctionArgumentsHost
  readonly onCreateSubtotal: (config: SubtotalConfig) => string | null
  readonly onCreateConsolidate: (config: ConsolidateConfig) => string | null

  readonly onGetConsolidateDefault: () => string

  readonly onApplyHeaderFooter: (result: HeaderFooterResult) => string | null

  readonly printHost: PrintPreviewHost | null
  readonly onClosePrint: () => void

  readonly pageLayout: PageLayoutEcho

  readonly calcManual: boolean

  readonly queryConnections: readonly QueryConnection[]

  readonly showFormulas: boolean

  readonly onGoalSeek: (setCell: string, toValue: number, byCell: string) => Promise<GoalSeekResult>

  readonly onDataTable: (input: DataTableInput) => Promise<DataTableOutcome>

  readonly onGetDataTableRange: () => string

  readonly onFillSeries: (options: FillSeriesOptions) => string | null

  readonly onGetFillSeriesContext: () => FillSeriesContext
}

export interface PageLayoutEcho {
  readonly orientation?: 'portrait' | 'landscape' | undefined
  readonly paperSize?: number | undefined
  readonly scale?: number | undefined
  readonly fitToWidth?: number | undefined
  readonly fitToHeight?: number | undefined
  readonly margins?: 'normal' | 'wide' | 'narrow' | undefined
  readonly printGridlines?: boolean | undefined
  readonly printHeadings?: boolean | undefined
  readonly showGridlines: boolean
  readonly showHeadings: boolean

  readonly rightToLeft: boolean
  readonly printArea?: string | null | undefined
  readonly printTitles?: string | null | undefined
  readonly header?: HeaderFooterParts | null | undefined
  readonly footer?: HeaderFooterParts | null | undefined

  readonly pageBreakPreview?: boolean | undefined
}

interface PivotPaneState {
  readonly seed: PivotEditSeed
  readonly model: PivotLayoutModel
  readonly deferred: boolean
  readonly dirty: boolean
  readonly error: string | null
}

const PIVOT_MODEL_ERRORS: Record<PivotModelError, StringKey> = {
  needRow: 'appNeedRowField',
  needValue: 'dlgPivotErrNeedValue',
  colNeedsSingleValue: 'dlgPivotErrColNeedsSingleValue',
  calcIncomplete: 'dlgPivotErrCalcFieldIncomplete',
  rangeStep: 'dlgPivotErrRangeStep',
  labelFilterText: 'dlgPivotErrLabelFilterText',
  oneValueFilter: 'dlgPivotErrOneValueFilter',
  filterConflict: 'dlgPivotErrFilterConflict',
  dupValueName: 'dlgPivotErrDupValueName',
}

export function ExcelShell({
  onInsertSelectionIntoChat,
  aiQuote,
  selectionFormat,
  formatPainterActive,
  sheetHasContent,
  onGetSortColumns,
  onGetSheetProtection,
  onProtectSheet,
  onUnprotectSheet,
  sheetTabActions,
  onGetWorkbookProtection,
  passwordProtected,
  spellcheckOn,
  formulaBarVisible,
  crossHighlightVisible,
  onGetProtectedRanges,
  onApplyProtectedRanges,
  onGetDefinedNames,
  onDefinedNameAction,
  onGetPivotFields,
  onGetSourceRange,
  onCreatePivot,
  onGetPivotEditSeed,
  onEditPivot,
  onGetPivotFieldMembers,
  pivotSelectionKey,
  onRefreshPivot,
  onIsSelectionInPivot,
  onGetActiveCell,
  onGetAnchorValue,
  activeCellA1,
  onGoToReference,
  onListDefinedNames,
  onReadWorkbookQueries,
  onReadPasteSpecialSource,
  onPasteSpecial,
  functionArguments,
  onListFunctions,
  onCreateSubtotal,
  onCreateConsolidate,
  onGetConsolidateDefault,
  onApplyHeaderFooter,
  printHost,
  onClosePrint,
  onUndo,
  onAiScopeDismiss,
  onAiCitation,
  onCommand,
  onIsCellEditing,
  openingWorkbook,
  statusMessage,
  agentEditMessage,
  emptyCsvNotice,
  onOpenWorkbook,
  onDismissEmptyCsvNotice,
  zoomPercent,
  statusBarFuncs,
  onToggleStatusBarFunc,
  canSave,
  onSave,
  canSaveAs,
  onSaveAs,
  onRedo,
  canUndo,
  canRedo,
  autoSave,
  onAutoSaveChange,
  selectedChart,
  selectedShape,
  selectedTable,
  outlineSummary,
  selectedVisualKind,
  tableCreatedSeq,
  onGetCreateTableRange,
  pageLayout,
  calcManual,
  queryConnections,
  showFormulas,
  onGoalSeek,
  onDataTable,
  onGetDataTableRange,
  onFillSeries,
  onGetFillSeriesContext,
}: ExcelShellProps): React.JSX.Element {
  const { t, lang } = useI18n()
  const [activeTab, setActiveTab] = useState<RibbonTab>('Home')
  const collapse = useRibbonCollapse('ai-sheets-ribbon-collapsed', {
    collapse: t('appRibbonCollapse'),
    expand: t('appRibbonExpand'),

    compact: t('appRibbonCompact'),
    expandFull: t('appRibbonExpand'),
  })
  const [quickAccessOpen, setQuickAccessOpen] = useState(false)
  const quickAccessRef = useRef<HTMLDivElement>(null)
  const ribbonTabsRef = useRef<HTMLElement>(null)
  const [tabsCompact, setTabsCompact] = useState(false)
  const tabsCompactRef = useRef(tabsCompact)
  tabsCompactRef.current = tabsCompact
  const [quickCompact, setQuickCompact] = useState(false)
  const quickCompactRef = useRef(quickCompact)
  quickCompactRef.current = quickCompact
  const [tabsWrapped, setTabsWrapped] = useState(false)
  const tabsWrappedRef = useRef(tabsWrapped)
  tabsWrappedRef.current = tabsWrapped
  useDismissablePopover(quickAccessOpen, () => setQuickAccessOpen(false), {
    inside: () => [quickAccessRef.current],
    escape: true,
  })

  const [isCopilotOpen, setIsCopilotOpen] = useState(
    () =>
      aiPanelInitiallyOpen('ai-sheets-show-ai') &&
      localStorage.getItem('ai-sheets-show-ai') === '1',
  )
  const [aiPreset, setAiPreset] = useState<{ id: string; text: string } | undefined>(undefined)
  const runAiPreset = (text: string): void => {
    setIsCopilotOpen(true)
    setAiPreset({ id: crypto.randomUUID(), text })
  }

  const aiSidebarEnabled = useAiSidebarEnabled(setIsCopilotOpen)
  useEffect(() => {
    rememberAiPanelOpen('ai-sheets-show-ai', isCopilotOpen)
  }, [isCopilotOpen])

  const [showFormatCells, setShowFormatCells] = useState(false)
  const [axisSizeTarget, setAxisSizeTarget] = useState<'row' | 'col' | null>(null)
  const [showLinkDialog, setShowLinkDialog] = useState(false)
  const [showSortDialog, setShowSortDialog] = useState(false)
  const [showDedupeDialog, setShowDedupeDialog] = useState(false)
  const [showCreateTable, setShowCreateTable] = useState(false)
  const [showResizeTable, setShowResizeTable] = useState(false)
  const [showNameManager, setShowNameManager] = useState(false)
  const [showPivotDialog, setShowPivotDialog] = useState(false)
  const [pivotPane, setPivotPane] = useState<PivotPaneState | null>(null)

  const dismissedPivotRef = useRef<string | null>(null)
  const openPivotPane = (): void => {
    const seed = onGetPivotEditSeed()
    if (!seed) return
    dismissedPivotRef.current = null
    setPivotPane({ seed, model: seed.model, deferred: false, dirty: false, error: null })
  }
  const applyPivotModel = (pane: PivotPaneState, model: PivotLayoutModel): PivotPaneState => {
    const invalid = validatePivotModel(model)
    if (invalid !== null)
      return { ...pane, model, dirty: false, error: t(PIVOT_MODEL_ERRORS[invalid]) }
    const failure = onEditPivot(modelToConfig(model, pane.seed.sourceRange, pane.seed.targetCell))
    return { ...pane, model, dirty: false, error: failure }
  }
  useEffect(() => {
    if (pivotSelectionKey === null) {

      dismissedPivotRef.current = null
      setPivotPane((current) => (current && !(current.deferred && current.dirty) ? null : current))
      return
    }
    if (pivotPane?.seed.key === pivotSelectionKey) return

    setPivotPane(null)
    if (dismissedPivotRef.current !== pivotSelectionKey) openPivotPane()

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [pivotSelectionKey])

  const [insertFunction, setInsertFunction] = useState<{
    category: string
    target: FunctionTarget
  } | null>(null)
  const insertFunctionOpen = insertFunction !== null
  const liveFunctions = useMemo(
    () => (insertFunctionOpen ? onListFunctions() : []),
    [insertFunctionOpen],
  )
  const insertFunctionOpenRef = useRef(insertFunctionOpen)
  insertFunctionOpenRef.current = insertFunctionOpen
  const openInsertFunction = (category: string): void => {

    if (insertFunctionOpenRef.current) return
    void functionArguments.readTarget().then((target) => {
      if (target && !insertFunctionOpenRef.current) setInsertFunction({ category, target })
    })
  }
  const [showSubtotalDialog, setShowSubtotalDialog] = useState(false)
  const [showGoalSeek, setShowGoalSeek] = useState(false)
  const [showDataTable, setShowDataTable] = useState(false)
  const [showFillSeries, setShowFillSeries] = useState(false)
  const [showConsolidateDialog, setShowConsolidateDialog] = useState(false)
  const [showGoTo, setShowGoTo] = useState(false)
  const [showQueries, setShowQueries] = useState(false)
  const [pasteSpecialSource, setPasteSpecialSource] = useState<PasteSpecialSource | null>(null)
  const [showZoomDialog, setShowZoomDialog] = useState(false)
  const [statsMenuAt, setStatsMenuAt] = useState<{ x: number; y: number } | null>(null)
  const openStatsMenu = (event: { clientX: number; clientY: number; preventDefault(): void }) => {
    event.preventDefault()
    setStatsMenuAt({ x: event.clientX, y: event.clientY })
  }
  useEffect(() => {

    const onContextMenu = (event: MouseEvent): void => {
      const action = sheetContextMenuAction(event.target)
      if (action.statsMenu) openStatsMenu(event)
      else if (action.suppressNativeMenu) event.preventDefault()
    }
    document.addEventListener('contextmenu', onContextMenu)
    return () => document.removeEventListener('contextmenu', onContextMenu)
  }, [])
  const [showHeaderFooter, setShowHeaderFooter] = useState(false)
  const [printRevision, setPrintRevision] = useState(0)
  const [showAllowEditRanges, setShowAllowEditRanges] = useState(false)
  const [protectSheetMode, setProtectSheetMode] = useState<'protect' | 'unprotect' | null>(null)

  const [chartTextTarget, setChartTextTarget] = useState<ChartTextTarget | null>(null)
  const onCommandRef = useRef(onCommand)
  const onIsCellEditingRef = useRef(onIsCellEditing)
  const openingWorkbookRef = useRef(openingWorkbook)
  onCommandRef.current = onCommand
  onIsCellEditingRef.current = onIsCellEditing
  openingWorkbookRef.current = openingWorkbook
  const dispatchCommand = (command: string): void => {
    if (command === 'format-cells') setShowFormatCells(true)
    else if (command === 'row-height-open') setAxisSizeTarget('row')
    else if (command === 'col-width-open') setAxisSizeTarget('col')
    else if (command === 'link-open') setShowLinkDialog(true)
    else if (command === 'sort-custom-open') setShowSortDialog(true)
    else if (command === 'remove-duplicates-open') setShowDedupeDialog(true)
    else if (command === 'table-create-open') setShowCreateTable(true)
    else if (command === 'table-resize-open') setShowResizeTable(true)
    else if (command === 'name-manager-open') setShowNameManager(true)
    else if (command === 'pivot-open') setShowPivotDialog(true)
    else if (command === 'pivot-edit') openPivotPane()
    else if (command === 'insert-function-open') openInsertFunction('All')
    else if (command.startsWith('insert-function-open:'))
      openInsertFunction(command.slice('insert-function-open:'.length))
    else if (command === 'goal-seek-open') setShowGoalSeek(true)
    else if (command === 'data-table-open') setShowDataTable(true)
    else if (command === 'fill-series-open') setShowFillSeries(true)
    else if (command === 'subtotal-open') setShowSubtotalDialog(true)
    else if (command === 'consolidate-open') setShowConsolidateDialog(true)
    else if (command === 'goto-open') setShowGoTo(true)
    else if (command === 'queries-open') setShowQueries(true)
    else if (command === PASTE_SPECIAL_OPEN_SHELL_COMMAND) {
      void onReadPasteSpecialSource().then((source) => setPasteSpecialSource(source))
    } else if (command === 'header-footer-open') setShowHeaderFooter(true)
    else if (command === 'allow-edit-ranges-open') setShowAllowEditRanges(true)
    else if (command === 'sheet-protect') {
      const protection = onGetSheetProtection()
      if (!protection) onCommand('sheet-protect')
      else if (!protection.protected) setProtectSheetMode('protect')
      else if (protection.hasPassword) setProtectSheetMode('unprotect')
      else onCommand('sheet-unprotect')
    } else if (command === 'ai-insert-selection') {
      if (aiSidebarEnabled) void onInsertSelectionIntoChat().then((inserted) => {
        if (!inserted) return
        setIsCopilotOpen(true)
        requestAnimationFrame(() => document.querySelector<HTMLTextAreaElement>('.sheet-body .ai-v3-textarea')?.focus())
      })
    } else if (command === 'ai-open-panel') setIsCopilotOpen(true)
    else if (command === 'ai-toggle-panel') setIsCopilotOpen((v) => !v)
    else if (command === 'chart-element-title') setChartTextTarget('title')
    else if (command === 'chart-element-axis-cat') setChartTextTarget('axis-category')
    else if (command === 'chart-element-axis-val') setChartTextTarget('axis-value')
    else if (command === 'formula-bar-toggle') toggleFormulaBarExpand()
    else onCommand(command)
  }
  const dispatchCommandRef = useRef(dispatchCommand)
  dispatchCommandRef.current = dispatchCommand
  useEffect(() => {
    setContextMenuCommandSink((command) => dispatchCommandRef.current(command))
    const unregisterFx = registerFxButtonOpener(() =>
      dispatchCommandRef.current('insert-function-open'),
    )
    const unregisterPasteSpecial = registerPasteSpecialOpener(() =>
      dispatchCommandRef.current(PASTE_SPECIAL_OPEN_SHELL_COMMAND),
    )
    return () => {
      setContextMenuCommandSink(null)
      unregisterPasteSpecial()
      unregisterFx()
    }
  }, [])
  useEffect(() => {

    const onKeyDown = (event: KeyboardEvent): void => {
      if (openingWorkbookRef.current || event.isComposing || event.keyCode === 229) return
      const action = resolveGlobalShortcut(event, {
        isMac: IS_MAC,
        modalOpen: isModalOpen(),
        cellEditing: onIsCellEditingRef.current(),
        gridTarget: isGridKeyTarget(event.target),
        formulaBarTarget: isFormulaBarKeyTarget(event.target),
      })
      if (!action) return
      event.preventDefault()
      if (action.kind === 'dialog') {
        if (action.dialog === 'formatCells') setShowFormatCells(true)
        else setShowGoTo(true)
        return
      }
      dispatchCommandRef.current(action.command)
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [])

  useEffect(() => {
    const onKeyDownCapture = (event: KeyboardEvent): void => {
      if (openingWorkbookRef.current || event.isComposing || event.keyCode === 229) return
      if (shouldInterceptRedoRepeat(event, onIsCellEditingRef.current(), isModalOpen())) {
        event.preventDefault()
        event.stopImmediatePropagation()
        dispatchCommandRef.current('redo-or-repeat')
        return
      }
      if (!shouldInterceptClearSelection(event, onIsCellEditingRef.current())) return
      event.preventDefault()
      event.stopImmediatePropagation()
      onCommandRef.current('clear-contents')
    }
    window.addEventListener('keydown', onKeyDownCapture, true)
    return () => window.removeEventListener('keydown', onKeyDownCapture, true)
  }, [])

  useEffect(() => {
    if (!selectedChart && activeTab === 'Chart Design') setActiveTab('Home')
  }, [selectedChart, activeTab])

  useEffect(() => {
    if (!selectedTable && activeTab === 'Table Design') setActiveTab('Home')
  }, [selectedTable, activeTab])
  useEffect(() => {
    if (
      (activeTab === 'Shape Format' && selectedVisualKind !== 'shape') ||
      (activeTab === 'Picture Format' && selectedVisualKind !== 'image')
    ) {
      setActiveTab('Home')
    }
  }, [selectedVisualKind, activeTab])

  const seenTableCreatedSeq = useRef(tableCreatedSeq)
  useEffect(() => {
    if (tableCreatedSeq === seenTableCreatedSeq.current || !selectedTable) return
    seenTableCreatedSeq.current = tableCreatedSeq
    setActiveTab('Table Design')
  }, [tableCreatedSeq, selectedTable])

  const gotoTip = t('appGoToButtonTitle')
  const gotoTipRef = useRef(gotoTip)
  gotoTipRef.current = gotoTip
  useEffect(() => {
    const button = document.querySelector<HTMLButtonElement>('.goto-in-bar')
    if (button) button.dataset['tip'] = gotoTip
  }, [gotoTip])
  useEffect(() => {
    const ensure = (): void => {

      const wrapper = document.querySelector('[data-u-comp="defined-name"]')?.parentElement
      const bar = wrapper?.parentElement
      if (!wrapper || !bar) return
      let button = bar.querySelector<HTMLButtonElement>('.goto-in-bar')
      if (!button) {
        button = document.createElement('button')
        button.type = 'button'
        button.className = 'goto-in-bar'
        button.innerHTML =
          '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="M6 9l6 6 6-6" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>'
        button.setAttribute('aria-label', 'Go To')
        button.addEventListener('click', () => setShowGoTo(true))
        wrapper.after(button)
      }
      if (button.dataset['tip'] !== gotoTipRef.current) button.dataset['tip'] = gotoTipRef.current
    }
    ensure()
    const container = document.getElementById('univer-container')
    if (!container) return undefined
    const observer = new MutationObserver(ensure)
    observer.observe(container, { childList: true, subtree: true })
    return () => {
      observer.disconnect()
      document.querySelector('.goto-in-bar')?.remove()
    }
  }, [])
  const visibleTabs: readonly RibbonTab[] = [
    ...ribbonTabs,
    ...(selectedChart ? (['Chart Design'] as const) : []),
    ...(selectedTable ? (['Table Design'] as const) : []),
    ...(selectedVisualKind === 'shape' ? (['Shape Format'] as const) : []),
    ...(selectedVisualKind === 'image' ? (['Picture Format'] as const) : []),
  ]
  useLayoutEffect(() => {
    const nav = ribbonTabsRef.current
    if (!nav) return
    const measure = (width: number): void => {
      nav.classList.remove('sheet-tabs-adaptive', 'sheet-quick-compact', 'sheet-tabs-wrapped')
      const needsPicker = nav.scrollWidth > width + 1
      nav.classList.toggle('sheet-tabs-adaptive', needsPicker)
      const needsQuickMenu = needsPicker && nav.scrollWidth > width + 1
      nav.classList.toggle('sheet-quick-compact', needsQuickMenu)
      const needsWrap = needsQuickMenu && nav.scrollWidth > width + 1
      nav.classList.toggle('sheet-tabs-wrapped', needsWrap)
      if (needsPicker !== tabsCompactRef.current) {
        tabsCompactRef.current = needsPicker
        setTabsCompact(needsPicker)
      }
      if (needsQuickMenu !== quickCompactRef.current) {
        quickCompactRef.current = needsQuickMenu
        setQuickCompact(needsQuickMenu)
      }
      if (needsWrap !== tabsWrappedRef.current) {
        tabsWrappedRef.current = needsWrap
        setTabsWrapped(needsWrap)
      }
      syncRibbonSelection(nav)
    }
    return observeRibbonLayout(nav, nav, measure)
  }, [activeTab, collapse.collapsed, lang, visibleTabs.length])
  const saveAsTitle = `${t('appSaveAs')} (${platformShortcuts('⇧⌘S')})`

  return (
    <main
      className={`app-shell ${isCopilotOpen ? '' : 'copilot-collapsed copilot-off'}`}
      inert={openingWorkbook}
      aria-busy={openingWorkbook}
    >
      <header className={`excel-header ${collapse.rootClass}`} ref={collapse.rootRef}>
        <nav
          ref={ribbonTabsRef}
          className={`ribbon-tabs ${IN_TAB ? '' : IS_MAC ? 'ribbon-tabs-mac' : 'ribbon-tabs-win'}${tabsCompact ? ' sheet-tabs-adaptive' : ''}${quickCompact ? ' sheet-quick-compact' : ''}${tabsWrapped ? ' sheet-tabs-wrapped' : ''}`}
          aria-label={t('appScopeWorkbook')}
          onDoubleClick={collapse.onTabsDoubleClick}
        >
          <div
            className={`sheet-quick-access${quickAccessOpen ? ' is-open' : ''}`}
            ref={quickAccessRef}
          >
            <button
              type="button"
              className="qa-btn sheet-quick-toggle"
              data-testid="sheet-quick-access-toggle"
              data-tip={t('appGroupTableTools')}
              aria-label={t('appGroupTableTools')}
              aria-haspopup="dialog"
              aria-expanded={quickAccessOpen}
              onClick={() => setQuickAccessOpen((open) => !open)}
            >
              <LucideEllipsis size={16} strokeWidth={1.75} aria-hidden />
            </button>
            <div className="sheet-quick-actions">
              <button
                type="button"
                className="qa-btn"
                data-tip={t('appSaveTitle')}
                aria-label={t('appSaveTitle')}
                disabled={!canSave}
                onClick={onSave}
              >
                <SaveIcon />
              </button>
              <button
                type="button"
                className="qa-btn"
                data-tip={saveAsTitle}
                aria-label={saveAsTitle}
                disabled={!canSaveAs}
                onClick={onSaveAs}
              >
                <SaveAsIcon />
              </button>
              <button
                type="button"
                className="qa-btn"
                data-tip={t('appUndo')}
                aria-label={t('appUndo')}
                disabled={!canUndo}
                onClick={() => onUndo()}
              >
                <UndoIcon />
              </button>
              <button
                type="button"
                className="qa-btn"
                data-tip={t('appRedo')}
                aria-label={t('appRedo')}
                disabled={!canRedo}
                onClick={onRedo}
              >
                <RedoIcon />
              </button>
              <label
                className={`autosave-toggle ${autoSave ? 'on' : ''}`}
                data-tip={t('appAutoSaveTip')}
              >
                <span className="autosave-knob" />
                <span className="autosave-text">{t('appAutoSave')}</span>
                <input
                  type="checkbox"
                  checked={autoSave}
                  onChange={(e) => onAutoSaveChange(e.target.checked)}
                />
              </label>
            </div>
          </div>
          <span className="qa-sep" aria-hidden="true" />
          <div className="ribbon-tab-track" role="tablist">
            {visibleTabs
              .filter((tab) => !CONTEXTUAL_TABS.includes(tab))
              .map((tab) => (
                <button
                  role="tab"
                  aria-selected={tab === activeTab}
                  className={`ribbon-tab ${collapse.tabClass(tab === activeTab)}`}
                  data-tip={collapse.tabTip(tab === activeTab)}
                  key={tab}
                  onClick={() => {
                    collapse.onTabPress(tab === activeTab)
                    setActiveTab(tab)
                  }}
                >
                  {t(TAB_LABEL[tab])}
                </button>
              ))}
          </div>
          {visibleTabs.some((tab) => CONTEXTUAL_TABS.includes(tab)) && (
            <div className="ribbon-tab-track ribbon-tab-track-ctx" role="tablist">
              {visibleTabs
                .filter((tab) => CONTEXTUAL_TABS.includes(tab))
                .map((tab) => (
                  <button
                    role="tab"
                    aria-selected={tab === activeTab}
                    className={`ribbon-tab ${collapse.tabClass(tab === activeTab)} contextual`}
                    data-contextual="true"
                    data-tip={collapse.tabTip(tab === activeTab)}
                    key={tab}
                    onClick={() => {
                      collapse.onTabPress(tab === activeTab)
                      setActiveTab(tab)
                    }}
                  >
                    {t(TAB_LABEL[tab])}
                  </button>
                ))}
            </div>
          )}
          <span className="sheet-ribbon-tab-picker" data-testid="sheet-ribbon-tab-picker">
            <Dropdown<RibbonTab>
              ariaLabel={t('appScopeWorkbook')}
              value={activeTab}
              options={visibleTabs.map((tab) => ({ value: tab, label: t(TAB_LABEL[tab]) }))}
              onPick={(tab) => {
                collapse.onTabPress(false)
                setActiveTab(tab)
              }}
            />
          </span>
          <span className="ribbon-tabs-spacer" />
          {statusMessage ? (
            <span className="workbook-status" role="status" aria-live="polite">
              {statusMessage}
            </span>
          ) : null}
          {/* Compact density, ribbon collapse, and Agent capsule toggle */}
          <div className="ribbon-mode-cluster">
            <button
              type="button"
              className={`ribbon-agent-btn${isCopilotOpen ? ' active' : ''}`}
              data-testid="agent-toggle"
              data-tip={t('aiOpenAssistant')}
              aria-label={t('aiOpenAssistant')}
              aria-pressed={isCopilotOpen}
              onClick={() => setIsCopilotOpen((open) => !open)}
            >
              <LucideSparkles size={15} strokeWidth={1.75} aria-hidden />
              <span>Agent</span>
            </button>
            <button
              type="button"
              className={`qa-btn ribbon-density-btn ${collapse.density === 'compact' ? 'active' : ''}`}
              data-tip={
                collapse.density === 'compact' ? t('appRibbonExpand') : t('appRibbonCompact')
              }
              aria-label={
                collapse.density === 'compact' ? t('appRibbonExpand') : t('appRibbonCompact')
              }
              onClick={collapse.toggleCompact}
            >
              {collapse.density === 'compact' ? (
                <LucidePanelTopOpen size={16} strokeWidth={1.75} aria-hidden />
              ) : (
                <LucidePanelTopClose size={16} strokeWidth={1.75} aria-hidden />
              )}
            </button>
            <button
              type="button"
              className={`qa-btn ribbon-density-btn ${collapse.collapsed ? 'active' : ''}`}
              data-tip={collapse.collapsed ? t('appRibbonExpand') : t('appRibbonCollapse')}
              aria-label={collapse.collapsed ? t('appRibbonExpand') : t('appRibbonCollapse')}
              onClick={collapse.toggle}
            >
              {collapse.collapsed ? (
                <LucideChevronDown size={16} strokeWidth={1.75} aria-hidden />
              ) : (
                <LucideChevronUp size={16} strokeWidth={1.75} aria-hidden />
              )}
            </button>
          </div>
        </nav>

        <Ribbon
          activeTab={activeTab}
          selectionFormat={selectionFormat}
          formatPainterActive={formatPainterActive}
          sheetHasContent={sheetHasContent}
          sheetProtected={onGetSheetProtection()?.protected ?? null}
          workbookProtected={onGetWorkbookProtection()}
          passwordProtected={passwordProtected}
          spellcheckOn={spellcheckOn}
          formulaBarVisible={formulaBarVisible}
          crossHighlightVisible={crossHighlightVisible}
          pageLayout={pageLayout}
          selectedChart={selectedChart}
          selectedShape={selectedShape}
          selectedTable={selectedTable}
          outlineSummary={outlineSummary}
          onListNames={() => {

            const data = onGetDefinedNames()
            return data.names
              .filter(
                (entry) => entry.scopeSheetId === null || entry.scopeSheetId === data.activeSheetId,
              )
              .map((entry) => entry.name)
          }}
          calcManual={calcManual}
          queryConnections={queryConnections}
          showFormulas={showFormulas}
          onRefreshPivot={onRefreshPivot}
          onIsSelectionInPivot={onIsSelectionInPivot}
          onCommand={dispatchCommand}
          onAiRun={runAiPreset}
        />
      </header>

      {/* AI panel docks on the left, full height under the ribbon (unified with docs) */}
      <div className="sheet-body">
        <AiChatPanel
          isOpen={isCopilotOpen}
          hideRail={true}
          {...(aiPreset
            ? { presetPrompt: aiPreset.text, presetKey: aiPreset.id, autoRun: true }
            : {})}
          {...(aiQuote ? { scopeQuote: {
            label: aiQuote.label,
            excerpt: aiQuote.preview.excerpt,
            preview: <SelectionGridPreview snapshot={aiQuote.preview} />,
            focusToken: aiQuote.focusToken,
            selectionKey: aiQuote.focusToken,
            onDismiss: onAiScopeDismiss,
          } } : {})}
          onCitation={onAiCitation}
          onExpand={() => setIsCopilotOpen(true)}
          onCollapse={() => setIsCopilotOpen(false)}
        />
        <div className="sheet-main">
          <section className="workbook-area">
            <div id="univer-container" className="spreadsheet" />
            <div className="as-matrix-ripple" aria-hidden="true" />
            {emptyCsvNotice && (
              <div className="csv-empty-notice" role="status">
                <span>{t('appCsvEmpty')}</span>
                <button type="button" onClick={onOpenWorkbook}>
                  {t('appOpenWorkbookTitle')}
                </button>
                <button
                  type="button"
                  className="csv-empty-notice-close"
                  aria-label={t('appClose')}
                  onClick={onDismissEmptyCsvNotice}
                >
                  <V2Icon name="close" size={14} />
                </button>
              </div>
            )}
          </section>
          {/* Status bar spans the sheet column only — the AI dock keeps the full window height (unified with docs/slides). */}
          <footer className="status-bar" onContextMenu={openStatsMenu}>
            <div className="status-left">
              {/* Formula view is per sheet and survives a save, so a sheet can
                  open showing formulas instead of values. Say so in the status
                  bar: the one-off toast that announced the switch is gone by
                  the time anyone notices, and the sheet looks broken. */}
              {showFormulas && (
                <span className="status-flag" role="status" title={t('appShowingFormulas')}>
                  {t('appShowingFormulasActive')}
                </span>
              )}
              <span className="status-msg">{statusMessage}</span>
              <span className="sheet-agent-edit-location" role="status">
                <AgentChangeStatus receipt={agentEditMessage} />
              </span>
            </div>
            <div className="status-right">
              {/* One-of-N view switcher, so it is a radiogroup rather than a
                  second set of buttons named like the View tab's. */}
              <div
                className="view-switch"
                role="radiogroup"
                aria-label={t('appGroupWorkbookViews')}
              >
                <button
                  className="view-btn"
                  role="radio"
                  data-tip={t('appNormalViewTip')}
                  aria-label={t('appNormalViewTip')}
                  aria-checked={pageLayout.pageBreakPreview !== true}
                  onClick={() => {
                    if (pageLayout.pageBreakPreview === true) onCommand('toggle-page-break-preview')
                  }}
                >
                  <V2Icon name="grid" size={14} />
                </button>
                <button
                  className="view-btn"
                  role="radio"
                  data-tip={t('appPageBreakPreviewTip')}
                  aria-label={t('appPageBreakPreviewTip')}
                  aria-checked={pageLayout.pageBreakPreview === true}
                  onClick={() => {
                    if (pageLayout.pageBreakPreview !== true) onCommand('toggle-page-break-preview')
                  }}
                >
                  <V2Icon name="page-break" size={14} />
                </button>
              </div>
              <button
                className="zoom-btn"
                data-tip={t('appZoomOut')}
                aria-label={t('appZoomOut')}
                onClick={() => onCommand('zoom-out')}
              >
                −
              </button>
              <input
                className="zoom-slider"
                type="range"
                min={SHEET_ZOOM_MIN}
                max={SHEET_ZOOM_MAX}
                value={clampZoomPercent(zoomPercent)}
                onChange={(event) => onCommand(`zoom:${event.target.value}`)}
              />
              <button
                className="zoom-btn"
                data-tip={t('appZoomIn')}
                aria-label={t('appZoomIn')}
                onClick={() => onCommand('zoom-in')}
              >
                +
              </button>
              <button
                className="zoom-value"
                data-tip={t('appZoomLevel')}
                aria-label={t('appZoomLevel')}
                onClick={() => setShowZoomDialog(true)}
              >
                {zoomPercent}%
              </button>
            </div>
          </footer>
          {statsMenuAt && (
            <StatusBarStatsMenu
              at={statsMenuAt}
              enabled={statusBarFuncs}
              onToggle={onToggleStatusBarFunc}
              onClose={() => setStatsMenuAt(null)}
            />
          )}
        </div>
      </div>
      {showFormatCells && (
        <FormatCellsDialog
          selectionFormat={selectionFormat}
          anchorValue={onGetAnchorValue()}
          onCommand={onCommand}
          onClose={() => setShowFormatCells(false)}
        />
      )}
      {axisSizeTarget && (
        <AxisSizeDialog
          axis={axisSizeTarget}
          onCommand={onCommand}
          onClose={() => setAxisSizeTarget(null)}
        />
      )}
      {showLinkDialog && (
        <LinkDialog
          currentTarget={selectionFormat?.link ?? null}
          onCommand={onCommand}
          onClose={() => setShowLinkDialog(false)}
        />
      )}
      {chartTextTarget && selectedChart && (
        <ChartTextDialog
          target={chartTextTarget}
          initial={
            chartTextTarget === 'title'
              ? selectedChart.title
              : ((chartTextTarget === 'axis-category'
                  ? selectedChart.axisTitles?.category
                  : selectedChart.axisTitles?.value) ?? '')
          }
          onCommand={onCommand}
          onClose={() => setChartTextTarget(null)}
        />
      )}
      {showSortDialog && (
        <SortDialog
          columns={onGetSortColumns()}
          onCommand={onCommand}
          onClose={() => setShowSortDialog(false)}
        />
      )}
      {showDedupeDialog && (
        <RemoveDuplicatesDialog onCommand={onCommand} onClose={() => setShowDedupeDialog(false)} />
      )}
      {showCreateTable && (
        <TableRangeDialog
          title={t('appCreateTable')}
          note={t('appCreateTableWhere')}
          initialRange={onGetCreateTableRange()}
          headersOption
          onSubmit={(range, headers) => dispatchCommand(`table-create:${range}:${headers ? 1 : 0}`)}
          onClose={() => setShowCreateTable(false)}
        />
      )}
      {showResizeTable && selectedTable && (
        <TableRangeDialog
          title={t('appResizeTable')}
          note={t('appResizeTableNote')}
          initialRange={selectedTable.rangeA1}
          onSubmit={(range) => onCommand(`table-resize:${range}`)}
          onClose={() => setShowResizeTable(false)}
        />
      )}
      {showNameManager &&
        (() => {
          const data = onGetDefinedNames()
          return (
            <NameManagerDialog
              names={data.names}
              sheets={data.sheets}
              onAction={onDefinedNameAction}
              onClose={() => setShowNameManager(false)}
            />
          )
        })()}
      {showPivotDialog &&
        (() => {
          const sourceRange = onGetSourceRange()
          return (
            <PivotDialog
              hasFields={onGetPivotFields(sourceRange).length > 0}
              sourceRange={sourceRange}
              onCreate={(request) => {
                const failure = onCreatePivot(request)
                if (failure === null) openPivotPane()
                return failure
              }}
              onClose={() => setShowPivotDialog(false)}
            />
          )
        })()}
      {pivotPane && (
        <PivotFieldPane
          fields={pivotPane.seed.fields}
          model={pivotPane.model}
          deferred={pivotPane.deferred}
          dirty={pivotPane.dirty}
          error={pivotPane.error}
          onModelChange={(model) =>
            setPivotPane(
              pivotPane.deferred
                ? { ...pivotPane, model, dirty: true, error: null }
                : applyPivotModel(pivotPane, model),
            )
          }
          onDeferredChange={(deferred) =>
            setPivotPane(
              !deferred && pivotPane.dirty
                ? { ...applyPivotModel(pivotPane, pivotPane.model), deferred }
                : { ...pivotPane, deferred },
            )
          }
          onUpdate={() => setPivotPane(applyPivotModel(pivotPane, pivotPane.model))}
          onGetFieldMembers={onGetPivotFieldMembers}
          onClose={() => {
            dismissedPivotRef.current = pivotPane.seed.key
            setPivotPane(null)
          }}
        />
      )}
      {showFillSeries && (
        <FillSeriesDialog
          context={onGetFillSeriesContext()}
          defaultType={fillSeriesDefaultType(selectionFormat?.numberFormat)}
          onApply={onFillSeries}
          onClose={() => setShowFillSeries(false)}
        />
      )}
      {showGoalSeek && (
        <GoalSeekDialog
          initialSetCell={onGetActiveCell()}
          onSolve={onGoalSeek}
          onClose={() => setShowGoalSeek(false)}
        />
      )}
      {showDataTable && (
        <DataTableDialog
          initialRange={onGetDataTableRange()}
          onApply={onDataTable}
          onClose={() => setShowDataTable(false)}
        />
      )}
      {insertFunction !== null && (
        <InsertFunctionFlow
          functions={liveFunctions}
          target={insertFunction.target}
          initialCategory={insertFunction.category}
          host={functionArguments}
          onClose={() => setInsertFunction(null)}
        />
      )}
      {showSubtotalDialog && (
        <SubtotalDialog
          fields={onGetPivotFields()}
          onCreate={onCreateSubtotal}
          onClose={() => setShowSubtotalDialog(false)}
        />
      )}
      {showConsolidateDialog && (
        <ConsolidateDialog
          defaultReference={onGetConsolidateDefault()}
          targetLabel={onGetActiveCell()}
          onCreate={onCreateConsolidate}
          onClose={() => setShowConsolidateDialog(false)}
        />
      )}
      {showZoomDialog && (
        <ZoomDialog
          zoomPercent={zoomPercent}
          onCommand={onCommand}
          onClose={() => setShowZoomDialog(false)}
        />
      )}
      {pasteSpecialSource && (
        <PasteSpecialDialog
          source={pasteSpecialSource}
          onApply={(options) => onPasteSpecial(pasteSpecialSource, options)}
          onClose={() => setPasteSpecialSource(null)}
        />
      )}
      {showQueries && (
        <QueriesDialog
          load={onReadWorkbookQueries}
          onGo={onGoToReference}
          onClose={() => setShowQueries(false)}
        />
      )}
      {showGoTo && (
        <GoToDialog
          names={onListDefinedNames()}
          onGo={onGoToReference}
          onClose={() => setShowGoTo(false)}
        />
      )}
      {protectSheetMode && (
        <ProtectSheetDialog
          mode={protectSheetMode}
          onProtect={onProtectSheet}
          onUnprotect={onUnprotectSheet}
          onClose={() => setProtectSheetMode(null)}
        />
      )}
      {showAllowEditRanges &&
        (() => {
          const snapshot = onGetProtectedRanges()
          return (
            <AllowEditRangesDialog
              ranges={
                snapshot.error === null
                  ? snapshot.ranges.map((range) => ({
                      name: range.name,
                      sqref: range.sqref,
                      hasPassword: range.hasPassword,
                      locked: range.hasPassword && range.password === undefined,
                    }))
                  : []
              }
              defaultRef={activeCellA1}
              onApply={(ranges) => {
                const failed = snapshot.error ?? onApplyProtectedRanges(ranges)
                return failed instanceof Promise ? failed : Promise.resolve(failed)
              }}
              onClose={() => setShowAllowEditRanges(false)}
            />
          )
        })()}
      {printHost && (
        <PrintDialog
          host={printHost}
          onClose={onClosePrint}
          onPageSetup={() => setShowHeaderFooter(true)}
          revision={printRevision}
        />
      )}
      {showHeaderFooter && (
        <HeaderFooterDialog
          initialHeader={pageLayout.header ?? null}
          initialFooter={pageLayout.footer ?? null}
          onApply={onApplyHeaderFooter}
          onClose={() => {
            setShowHeaderFooter(false)
            setPrintRevision((value) => value + 1)
          }}
        />
      )}
      <SheetTabContextMenu
        actions={sheetTabActions}
        getSheetProtected={() => onGetSheetProtection()?.protected ?? null}
        getWorkbookLocked={onGetWorkbookProtection}
        onProtectSheet={() => dispatchCommand('sheet-protect')}
      />
    </main>
  )
}

const NO_SORT_LEVEL = -1

function SortDialog({
  columns,
  onCommand,
  onClose,
}: {
  readonly columns: { label: string; colIndex: number }[]
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [hasHeader, setHasHeader] = useState(true)
  const first = columns[0]?.colIndex ?? NO_SORT_LEVEL
  const [levels, setLevels] = useState<{ colIndex: number; order: 'a' | 'd' }[]>([
    { colIndex: first, order: 'a' },
    { colIndex: NO_SORT_LEVEL, order: 'a' },
    { colIndex: NO_SORT_LEVEL, order: 'a' },
  ])
  const apply = (): void => {
    const rules = levels
      .filter((level) => level.colIndex !== NO_SORT_LEVEL)
      .map((level) => `${level.colIndex}${level.order}`)
    if (rules.length > 0) onCommand(`sort-custom:${hasHeader ? 1 : 0}:${rules.join(',')}`)
    onClose()
  }
  const setLevel = (
    index: number,
    patch: Partial<{ colIndex: number; order: 'a' | 'd' }>,
  ): void => {
    setLevels((previous) =>
      previous.map((level, at) => (at === index ? { ...level, ...patch } : level)),
    )
  }
  const modal = useModalDialog(onClose)
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog sort-dialog"
        role="dialog"
        {...modal}
        aria-label={t('appCustomSort')}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t('appSort')}</header>
        <div className="dialog-body">
          <label className="sort-header-check">
            <input
              type="checkbox"
              checked={hasHeader}
              onChange={(event) => setHasHeader(event.target.checked)}
            />
            {t('appMyDataHasHeaders')}
          </label>
          {levels.map((level, index) => (
            <div className="sort-level" key={index}>
              <span>{t(index === 0 ? 'appSortBy' : 'appThenBy')}</span>
              <Dropdown
                ariaLabel={t(index === 0 ? 'appSortBy' : 'appThenBy')}
                value={String(level.colIndex)}
                options={[
                  ...(index > 0 ? [{ value: String(NO_SORT_LEVEL), label: t('appSortNone') }] : []),
                  ...columns.map((column) => ({
                    value: String(column.colIndex),
                    label: column.label,
                  })),
                ]}
                onPick={(v) => setLevel(index, { colIndex: Number(v) })}
              />
              <Dropdown
                value={level.order}
                options={[
                  { value: 'a', label: t('appSortAsc') },
                  { value: 'd', label: t('appSortDesc') },
                ]}
                onPick={(v) => setLevel(index, { order: v })}
              />
            </div>
          ))}
        </div>
        <footer className="dialog-actions">
          <button onClick={onClose}>{t('appCancel')}</button>
          <button
            className="primary"
            disabled={levels.every((level) => level.colIndex === NO_SORT_LEVEL)}
            onClick={apply}
          >
            {t('appOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}

function RemoveDuplicatesDialog({
  onCommand,
  onClose,
}: {
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [hasHeader, setHasHeader] = useState(true)
  const modal = useModalDialog(onClose)
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog sort-dialog"
        role="dialog"
        {...modal}
        aria-label={t('appRemoveDuplicates')}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t('appRemoveDuplicates')}</header>
        <div className="dialog-body">
          <p className="dialog-note">{t('appRemoveDuplicatesNote')}</p>
          <label className="sort-header-check">
            <input
              type="checkbox"
              checked={hasHeader}
              onChange={(event) => setHasHeader(event.target.checked)}
            />
            {t('appMyDataHasHeaders')}
          </label>
        </div>
        <footer className="dialog-actions">
          <button onClick={onClose}>{t('appCancel')}</button>
          <button
            className="primary"
            onClick={() => {
              onCommand(`remove-duplicates:${hasHeader ? 1 : 0}`)
              onClose()
            }}
          >
            {t('appOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}

function TableNameInput({
  name,
  onCommit,
}: {
  readonly name: string
  readonly onCommit: (name: string) => void
}): React.JSX.Element {
  const [value, setValue] = useState(name)

  const cancelledRef = useRef(false)
  const commit = (): void => {
    if (cancelledRef.current) {
      cancelledRef.current = false
      setValue(name)
      return
    }
    const next = value.trim()
    if (next.length > 0 && next !== name) onCommit(next)
    else setValue(name)
  }
  return (
    <input
      className="table-name-input"
      value={value}
      spellCheck={false}
      onChange={(event) => setValue(event.target.value)}
      onBlur={commit}
      onKeyDown={(event) => {
        if (event.nativeEvent.isComposing || event.keyCode === 229) return
        if (event.key === 'Enter') {
          event.preventDefault()
          event.currentTarget.blur()
        } else if (event.key === 'Escape') {
          cancelledRef.current = true
          setValue(name)
          event.currentTarget.blur()
        }
        event.stopPropagation()
      }}
    />
  )
}

function TableStyleGallery({
  current,
  onPick,
}: {
  readonly current: string | null
  readonly onPick: (style: string) => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const wrapRef = useRef<HTMLDivElement>(null)
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))
  const families: { family: TableStyleFamily; label: string }[] = [
    { family: 'Light', label: t('appTableStyleFamilyLight') },
    { family: 'Medium', label: t('appTableStyleFamilyMedium') },
    { family: 'Dark', label: t('appTableStyleFamilyDark') },
  ]
  const swatch = (style: string, label: string): React.JSX.Element => {
    const palette = builtinTablePalette(style, undefined)
    const rowFill = (index: number): string | undefined =>
      index % 2 === 0 ? palette.stripeFill : (palette.secondRowStripeFill ?? palette.wholeTableFill)
    return (
      <button
        key={style}
        className={`table-style-swatch ${current === style ? 'active' : ''}`}
        data-tip={label}
        onClick={() => {
          onPick(style)
          setOpen(false)
        }}
      >
        <span
          className="swatch-row header"
          style={{
            background: palette.headerFill,
            borderColor: palette.borderColor ?? palette.wholeTableBorderColor ?? palette.headerFill,
          }}
        >
          {[0, 1, 2].map((cell) => (
            <i key={cell} style={{ background: palette.headerFontColor }} />
          ))}
        </span>
        {[0, 1, 2, 3].map((row) => (
          <span
            key={row}
            className="swatch-row"
            style={{ background: rowFill(row), borderColor: palette.innerHorizontalBorderColor }}
          >
            {[0, 1, 2].map((cell) => (
              <i key={cell} style={{ background: palette.bodyFontColor }} />
            ))}
          </span>
        ))}
      </button>
    )
  }
  const currentLabel = (() => {
    const match = current ? /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(current) : null
    if (!match) return t('appGroupTableStyles')
    const family = families.find((entry) => entry.family === match[1])
    return `${family?.label ?? match[1]} ${match[2]}`
  })()
  return (
    <div className="table-style-gallery" ref={wrapRef}>
      <button
        className="styles-row as-button"
        data-tip={t('appTableStylesGalleryTip')}
        aria-haspopup="dialog"
        aria-expanded={open}
        onClick={() => setOpen((value) => !value)}
      >
        <ToolSymbol symbol="▦" />
        {currentLabel}
        <CaretIcon />
      </button>
      {open && (
        <div className="table-style-panel" role="dialog" aria-label={t('appGroupTableStyles')}>
          {families.map(({ family, label }) => (
            <section key={family}>
              <header>{label}</header>
              <div className="table-style-grid">
                {tableStyleNames(family).map((style, index) =>
                  swatch(style, `${label} ${index + 1}`),
                )}
              </div>
            </section>
          ))}
        </div>
      )}
    </div>
  )
}

function TableRangeDialog({
  title,
  note,
  initialRange,
  headersOption = false,
  onSubmit,
  onClose,
}: {
  readonly title: string
  readonly note: string
  readonly initialRange: string
  readonly headersOption?: boolean
  readonly onSubmit: (range: string, headers: boolean) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [range, setRange] = useState(initialRange)
  const [headers, setHeaders] = useState(true)
  const modal = useModalDialog(onClose)
  const submit = (): void => {
    if (range.trim().length === 0) return
    onSubmit(range.trim().toUpperCase(), headers)
    onClose()
  }
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog sort-dialog"
        role="dialog"
        {...modal}
        aria-label={title}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{title}</header>
        <div className="dialog-body">
          <p className="dialog-note">{note}</p>
          <input
            className="table-range-input"
            autoFocus
            value={range}
            spellCheck={false}
            onChange={(event) => setRange(event.target.value)}
            onKeyDown={(event) => {
              if (event.nativeEvent.isComposing || event.keyCode === 229) return
              if (event.key === 'Enter') submit()
            }}
          />
          {headersOption && (
            <label className="sort-header-check">
              <input
                type="checkbox"
                checked={headers}
                onChange={(event) => setHeaders(event.target.checked)}
              />
              {t('appMyTableHasHeaders')}
            </label>
          )}
        </div>
        <footer className="dialog-actions">
          <button onClick={onClose}>{t('appCancel')}</button>
          <button className="primary" onClick={submit}>
            {t('appOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}

function ChartTextDialog({
  target,
  initial,
  onCommand,
  onClose,
}: {
  readonly target: ChartTextTarget
  readonly initial: string
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [value, setValue] = useState(initial)
  const { heading, command } = CHART_TEXT_LABELS[target]
  const apply = (): void => {
    onCommand(`${command}:${value.trim()}`)
    onClose()
  }
  const modal = useModalDialog(onClose)
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog link-dialog"
        role="dialog"
        {...modal}
        aria-label={t(heading)}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t(heading)}</header>
        <div className="dialog-body">
          <label>
            {t(target === 'title' ? 'appTitleText' : 'appAxisTitleText')}
            <input
              autoFocus
              type="text"
              value={value}
              maxLength={255}
              onChange={(event) => setValue(event.target.value)}
              onKeyDown={(event) => {
                if (event.nativeEvent.isComposing || event.keyCode === 229) return
                if (event.key === 'Enter') apply()
              }}
            />
          </label>
        </div>
        <footer className="dialog-actions">
          <button onClick={onClose}>{t('appCancel')}</button>
          <button className="primary" onClick={apply}>
            {t('appOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}

function AxisSizeDialog({
  axis,
  onCommand,
  onClose,
}: {
  readonly axis: 'row' | 'col'
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [value, setValue] = useState('')
  const max = axis === 'row' ? 409.5 : 255
  const parsed = Number(value.trim().replace(',', '.'))
  const valid = value.trim() !== '' && Number.isFinite(parsed) && parsed >= 0 && parsed <= max
  const apply = (): void => {
    if (!valid) return
    onCommand(`${axis === 'row' ? 'row-height' : 'col-width'}:${parsed}`)
    onClose()
  }
  const modal = useModalDialog(onClose)
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog link-dialog"
        role="dialog"
        {...modal}
        aria-label={t(axis === 'row' ? 'appRowHeight' : 'appColWidth')}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t(axis === 'row' ? 'appRowHeight' : 'appColWidth')}</header>
        <div className="dialog-body">
          <label>
            {t(axis === 'row' ? 'appRowHeightLabel' : 'appColWidthLabel')}
            <input
              autoFocus
              type="text"
              inputMode="decimal"
              value={value}
              onChange={(event) => setValue(event.target.value)}
              onKeyDown={(event) => {
                if (event.nativeEvent.isComposing || event.keyCode === 229) return
                if (event.key === 'Enter') apply()
              }}
            />
          </label>
        </div>
        <footer className="dialog-actions">
          <button onClick={onClose}>{t('appCancel')}</button>
          <button className="primary" disabled={!valid} onClick={apply}>
            {t('appOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}

function LinkDialog({
  currentTarget,
  onCommand,
  onClose,
}: {
  readonly currentTarget: string | null
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [value, setValue] = useState(currentTarget ?? '')
  const apply = (): void => {
    if (value.trim()) onCommand(`link-set:${encodeURIComponent(value)}`)
    onClose()
  }
  const modal = useModalDialog(onClose)
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog link-dialog"
        role="dialog"
        {...modal}
        aria-label={t(currentTarget ? 'appEditLinkTitle' : 'appInsertLinkTitle')}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t(currentTarget ? 'appEditLinkTitle' : 'appInsertLinkTitle')}</header>
        <div className="dialog-body">
          <label>
            {t('appLinkAddressLabel')}
            <input
              autoFocus
              type="text"
              value={value}
              placeholder={t('appLinkPlaceholder')}
              onChange={(event) => setValue(event.target.value)}
              onKeyDown={(event) => {
                if (event.nativeEvent.isComposing || event.keyCode === 229) return
                if (event.key === 'Enter') apply()
              }}
            />
          </label>
        </div>
        <footer className="dialog-actions">
          {currentTarget && (
            <button
              onClick={() => {
                onCommand('link-remove')
                onClose()
              }}
            >
              {t('appRemoveLink')}
            </button>
          )}
          <button onClick={onClose}>{t('appCancel')}</button>
          <button className="primary" disabled={!value.trim()} onClick={apply}>
            {t('appOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}

function Ribbon({
  activeTab,
  selectionFormat,
  formatPainterActive,

  sheetProtected,
  workbookProtected,
  passwordProtected,
  spellcheckOn,
  formulaBarVisible,
  crossHighlightVisible,
  pageLayout,
  selectedChart,
  selectedShape,
  selectedTable,
  outlineSummary,
  onCommand,
  onAiRun,
  onListNames,
  calcManual,
  queryConnections,
  showFormulas,
  onRefreshPivot,
  onIsSelectionInPivot,
}: {
  readonly activeTab: RibbonTab
  readonly selectionFormat: SelectionFormat | null
  readonly formatPainterActive: boolean
  readonly sheetHasContent: boolean
  readonly sheetProtected: boolean | null
  readonly workbookProtected: boolean | null
  readonly passwordProtected: boolean

  readonly spellcheckOn: boolean

  readonly formulaBarVisible: boolean
  readonly crossHighlightVisible: boolean
  readonly pageLayout: PageLayoutEcho
  readonly selectedChart: SelectedChartRibbon | null
  readonly selectedShape: SelectedShapeRibbon | null
  readonly selectedTable: SelectedTableRibbon | null
  readonly outlineSummary: { below: boolean; right: boolean }
  readonly onCommand: (command: string) => void

  readonly showFormulas: boolean

  readonly onListNames: () => readonly string[]

  readonly calcManual: boolean

  readonly queryConnections: readonly QueryConnection[]

  readonly onAiRun: (prompt: string) => void
  readonly onRefreshPivot: () => string | null
  readonly onIsSelectionInPivot: () => boolean
}): React.JSX.Element {
  const { t } = useI18n()
  const [fontColor, setFontColor] = useState('#C00000')
  const [fillColor, setFillColor] = useState('#FFF2CC')
  const [borderColor, setBorderColor] = useState('#000000')
  const { families: systemFontFamilies, load: loadSystemFonts } = useSystemFontFamilies()

  const largeMenu = (
    label: string,
    symbol: string,
    title: string,
    options: readonly { value: string; label: string; checked?: boolean }[],
  ): React.JSX.Element => (
    <div className="ribbon-tool large" data-tip={title}>
      <span className="tool-icon-row">
        <ToolSymbol symbol={symbol} />
        <CaretIcon />
      </span>
      <span>
        <strong>{label}</strong>
      </span>
      <MenuSelect cover label={label} options={options} onPick={onCommand} />
    </div>
  )
  if (activeTab === 'Chart Design') {
    const canConvert = Boolean(selectedChart?.convertible && selectedChart.canEdit)
    const canEditChart = Boolean(selectedChart?.canEdit)
    const labelValue = selectedChart?.isPie ? 'percent' : 'value'

    const activeLabels = selectedChart?.dataLabels ?? 'none'
    const activeLegend = selectedChart?.legend ?? 'none'

    const elementOptions = [
      { value: 'chart-element-title', label: t('appChartElTitle') },
      ...(selectedChart?.hasAxes
        ? [
            {
              value: 'chart-element-axis-cat',
              label: t('appChartElAxisCat'),
              checked: Boolean(selectedChart.axisTitles?.category),
            },
            {
              value: 'chart-element-axis-val',
              label: t('appChartElAxisVal'),
              checked: Boolean(selectedChart.axisTitles?.value),
            },
          ]
        : []),
      ...(selectedChart?.canLabel
        ? [
            ...(selectedChart.isPie
              ? [
                  {
                    value: 'chart-labels:category-percent',
                    label: t('appChartElLabelsNamePct'),
                    checked: activeLabels === 'category-percent',
                  },
                ]
              : []),
            {
              value: `chart-labels:${labelValue}`,
              label: t(selectedChart.isPie ? 'appChartElLabelsPct' : 'appChartElLabelsValues'),
              checked: activeLabels === labelValue,
            },
            {
              value: 'chart-labels:none',
              label: t('appChartElLabelsNone'),
              checked: activeLabels === 'none',
            },
          ]
        : []),
      {
        value: 'chart-legend:right',
        label: t('appChartElLegendRight'),
        checked: activeLegend === 'right',
      },
      {
        value: 'chart-legend:top',
        label: t('appChartElLegendTop'),
        checked: activeLegend === 'top',
      },
      {
        value: 'chart-legend:bottom',
        label: t('appChartElLegendBottom'),
        checked: activeLegend === 'bottom',
      },
      {
        value: 'chart-legend:left',
        label: t('appChartElLegendLeft'),
        checked: activeLegend === 'left',
      },
      {
        value: 'chart-legend:none',
        label: t('appChartElLegendNone'),
        checked: activeLegend === 'none',
      },
    ]
    const layoutLabels = t(selectedChart?.isPie ? 'appLayoutLabelsNamePct' : 'appLayoutLabelsValue')
    const layoutOptions = [
      { value: 'chart-layout:1', label: t('appLayout1', { labels: layoutLabels }) },
      { value: 'chart-layout:2', label: t('appLayout2', { labels: layoutLabels }) },
      { value: 'chart-layout:3', label: t('appLayout3') },
      { value: 'chart-layout:4', label: t('appLayout4', { labels: layoutLabels }) },
    ]
    const colorOptions = [
      { value: 'chart-colors:office', label: t('appColorsOffice') },
      { value: 'chart-colors:blue', label: t('appColorsBlue') },
      { value: 'chart-colors:green', label: t('appColorsGreen') },
      { value: 'chart-colors:warm', label: t('appColorsWarm') },
      { value: 'chart-colors:gray', label: t('appColorsGray') },
    ]
    const canRecolor =
      canEditChart &&
      ((selectedChart?.isPie ? selectedChart.categoryCount : selectedChart?.seriesCount) ?? 0) > 0
    const stackable =
      canEditChart && ['column', 'bar', 'line', 'area'].includes(selectedChart?.currentType ?? '')

    const activeGrouping =
      selectedChart?.grouping === 'stacked' || selectedChart?.grouping === 'percentStacked'
        ? selectedChart.grouping
        : 'clustered'
    const groupingOptions = [
      {
        value: 'chart-grouping:clustered',
        label: t('appGroupingClustered'),
        checked: activeGrouping === 'clustered',
      },
      {
        value: 'chart-grouping:stacked',
        label: t('appGroupingStacked'),
        checked: activeGrouping === 'stacked',
      },
      {
        value: 'chart-grouping:percentStacked',
        label: t('appGroupingPercent'),
        checked: activeGrouping === 'percentStacked',
      },
    ]
    return (
      <RibbonDeck key={activeTab}>
        <RibbonGroup label={t('appGroupChartLayouts')} icon="chart-bar">
          {canEditChart ? (
            largeMenu(
              t('appAddChartElement'),
              'chart-bar',
              t('appAddChartElementTitle'),
              elementOptions,
            )
          ) : (
            <RibbonButton
              large
              menu
              label={t('appAddChartElement')}
              detail={t('appSelectEditableChart')}
              symbol="chart-bar"
              disabled
              onClick={() => {}}
            />
          )}
          {canEditChart ? (
            largeMenu(t('appQuickLayout'), '▦', t('appQuickLayoutTitle'), layoutOptions)
          ) : (
            <RibbonButton
              large
              menu
              label={t('appQuickLayout')}
              detail={t('appSelectEditableChart')}
              symbol="▦"
              disabled
              onClick={() => {}}
            />
          )}
          {canRecolor ? (
            largeMenu(
              t('appChangeColors'),
              'palette',
              t(selectedChart?.isPie ? 'appRecolorSlices' : 'appRecolorSeries'),
              colorOptions,
            )
          ) : (
            <RibbonButton
              large
              label={t('appChangeColors')}
              detail={t('appSelectEditableChart')}
              symbol="palette"
              disabled
              onClick={() => {}}
            />
          )}
        </RibbonGroup>
        <RibbonGroup label={t('appChangeChartType')} icon="chart-type">
          {(
            [
              ['column', 'appChartColumn'],
              ['bar', 'appChartBar'],
              ['line', 'appChartLine'],
              ['area', 'appChartTypeArea'],
              ['pie', 'appChartPie'],
              ['doughnut', 'appChartDoughnut'],
            ] as const
          ).map(([type, labelKey]) => (
            <RibbonButton
              key={type}
              large
              label={t(labelKey)}
              detail={
                selectedChart?.currentType === type
                  ? t('appCurrentType')
                  : canConvert
                    ? t('appChangeChartType')
                    : t('appScatterKeepType')
              }
              symbol={type === 'line' || type === 'area' ? 'chart-trend' : 'chart-bar'}
              active={selectedChart?.currentType === type}
              disabled={!canConvert}
              onClick={() => onCommand(`chart-type-${type}`)}
            />
          ))}
          {stackable
            ? largeMenu(t('appGroupingBtn'), '▤', t('appGroupingTitle'), groupingOptions)
            : null}
        </RibbonGroup>
        <RibbonGroup label={t('appGroupData')} icon="chart-data">
          <RibbonButton
            large
            label={t('appSelectDataBtn')}
            detail={t('appSeriesNamesRanges')}
            symbol="chart-bar"
            disabled={!canEditChart}
            onClick={() => onCommand('chart-select-data')}
          />
          <RibbonButton
            large
            label={t('appSwitchRowColumn')}
            detail={t('appSwitchRowColumnDetail')}
            symbol="⇄"
            disabled={!canEditChart || (selectedChart?.categoryCount ?? 0) === 0}
            onClick={() => onCommand('chart-switch-row-col')}
          />
          <RibbonButton
            large
            label={t('appFormatPane')}
            detail={t('appFormatPaneDetail')}
            symbol="palette"
            disabled={!canEditChart}
            onClick={() => onCommand('chart-format-pane')}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupChartActions')} icon="position">
          <RibbonButton
            large
            label={t('appDeleteChart')}
            detail={selectedChart?.title ?? t('appRemoveFromSheet')}
            symbol="trash"
            onClick={() => onCommand('chart-delete')}
          />
        </RibbonGroup>
      </RibbonDeck>
    )
  }

  if (activeTab === 'Shape Format' || activeTab === 'Picture Format') {
    const paintSwatch = (color: string | undefined): string =>
      color === undefined || color === 'none' ? 'transparent' : color

    const hasPaint = (color: string | undefined): color is string =>
      color !== undefined && color !== 'none'
    const zOrder = (prefix: 'front' | 'back') => [
      {
        value: `visual:z:${prefix}`,
        label: t(prefix === 'front' ? 'appVisualBringToFront' : 'appVisualSendToBack'),
      },
      {
        value: `visual:z:${prefix === 'front' ? 'forward' : 'backward'}`,
        label: t(prefix === 'front' ? 'appVisualBringForward' : 'appVisualSendBackward'),
      },
    ]
    const alignOptions = [
      { value: 'visual:align:left', label: t('appVisualAlignLeft') },
      { value: 'visual:align:center', label: t('appVisualAlignCenter') },
      { value: 'visual:align:right', label: t('appVisualAlignRight') },
      { value: 'visual:align:top', label: t('appVisualAlignTop') },
      { value: 'visual:align:middle', label: t('appVisualAlignMiddle') },
      { value: 'visual:align:bottom', label: t('appVisualAlignBottom') },
      { value: 'visual:distribute:horizontal', label: t('appVisualDistributeH') },
      { value: 'visual:distribute:vertical', label: t('appVisualDistributeV') },
    ]
    const rotateOptions = [
      { value: 'visual:rotate:cw', label: t('appVisualRotateCw') },
      { value: 'visual:rotate:ccw', label: t('appVisualRotateCcw') },
      { value: 'visual:flip:v', label: t('appVisualFlipV') },
      { value: 'visual:flip:h', label: t('appVisualFlipH') },
    ]
    return (
      <RibbonDeck key={activeTab}>
        {selectedShape && (
          <RibbonGroup label={t('appGroupShapeStyles')} icon="shape-style">
            <ColorDropdown
              label={t('appShapeFill')}
              data-tip={t('appShapeFill')}
              split={hasPaint(selectedShape.fillColor)}
              display={
                <span className="swatch-letter">
                  <ToolSymbol symbol="◧" />
                  <i style={{ background: paintSwatch(selectedShape.fillColor) }} />
                </span>
              }
              value={hasPaint(selectedShape.fillColor) ? selectedShape.fillColor : '#FFFFFF'}
              auto={t('dlgFcNoFill')}
              onPick={(hex) => onCommand(`shape-fill:${hex ?? 'none'}`)}
            />
            <ColorDropdown
              label={t('appShapeOutline')}
              data-tip={t('appShapeOutline')}
              split={hasPaint(selectedShape.lineColor)}
              display={
                <span className="swatch-letter">
                  <ToolSymbol symbol="shape" />
                  <i style={{ background: paintSwatch(selectedShape.lineColor) }} />
                </span>
              }
              value={hasPaint(selectedShape.lineColor) ? selectedShape.lineColor : '#FFFFFF'}
              auto={t('appShapeNoOutline')}
              onPick={(hex) => onCommand(`shape-outline:${hex ?? 'none'}`)}
            />
            <RibbonButton
              large
              label={t('appDeleteShape')}
              detail={t('appRemoveFromSheet')}
              symbol="trash"
              onClick={() => onCommand('shape-delete')}
            />
          </RibbonGroup>
        )}
        <RibbonGroup label={t('appGroupArrange')} icon="layers">
          {largeMenu(
            t('appVisualBringToFront'),
            'bring-front',
            t('appVisualBringToFront'),
            zOrder('front'),
          )}
          {largeMenu(
            t('appVisualSendToBack'),
            'send-back',
            t('appVisualSendToBack'),
            zOrder('back'),
          )}
          {largeMenu(t('appVisualAlign'), '⫴', t('appVisualAlignTitle'), alignOptions)}
          {largeMenu(t('appVisualRotate'), '⟳', t('appVisualRotateTitle'), rotateOptions)}
        </RibbonGroup>
        <RibbonGroup label={t('appGroupSize')} icon="measure">
          <RibbonButton
            large
            label={t('appVisualSizeProperties').replace(/…$/, '')}
            detail=""
            symbol="⤢"
            onClick={() => onCommand('visual:size')}
          />
          <RibbonButton
            large
            label={t('appVisualEditAltText').replace(/…$/, '')}
            detail=""
            symbol="Alt"
            onClick={() => onCommand('visual:alt-text')}
          />
        </RibbonGroup>
      </RibbonDeck>
    )
  }
  if (activeTab === 'Table Design') {
    const table = selectedTable
    const option = (key: TableOptionKey, label: string): React.JSX.Element => (
      <RibbonCheckbox
        checked={Boolean(table?.[key])}
        tip={label}
        label={label}
        disabled={!table}
        keepFocus
        className="check-item"
        onChange={() => onCommand(`table-option:${key}:${table?.[key] ? 0 : 1}`)}
      />
    )
    return (
      <RibbonDeck key={activeTab}>
        <RibbonGroup label={t('appGroupTableProperties')} icon="table-properties">
          <div className="row-stack table-name-field">
            <label className="table-name-label">{t('appTableNameLabel')}</label>
            <TableNameInput
              key={table?.key ?? ''}
              name={table?.name ?? ''}
              onCommit={(name) => onCommand(`table-rename:${name}`)}
            />
          </div>
          <RibbonButton
            large
            label={t('appResizeTable')}
            detail={table?.rangeA1 ?? ''}
            symbol="⤢"
            disabled={!table}
            onClick={() => onCommand('table-resize-open')}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupTableTools')} icon="table">
          <RibbonButton
            large
            label={t('appRemoveDuplicates')}
            detail={t('appInSelection')}
            symbol="⧉"
            onClick={() => onCommand('remove-duplicates-open')}
          />
          <RibbonButton
            large
            label={t('appConvertToRange')}
            detail={table?.name ?? ''}
            symbol="▦"
            disabled={!table}
            onClick={() => onCommand('table-convert-range')}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupTableStyleOptions')} icon="checkbox-checked">
          <div className="row-stack table-options">
            {option('headerRow', t('appTableOptHeaderRow'))}
            {option('totalsRow', t('appTableOptTotalRow'))}
            {option('bandedRows', t('appTableOptBandedRows'))}
          </div>
          <div className="row-stack table-options">
            {option('firstColumn', t('appTableOptFirstColumn'))}
            {option('lastColumn', t('appTableOptLastColumn'))}
            {option('bandedColumns', t('appTableOptBandedColumns'))}
          </div>
          <div className="row-stack table-options">
            {option('filterButton', t('appTableOptFilterButton'))}
          </div>
        </RibbonGroup>
        <RibbonGroup label={t('appGroupTableStyles')} icon="styles">
          <TableStyleGallery
            current={table?.style ?? null}
            onPick={(style) => onCommand(`table-style:${style}`)}
          />
        </RibbonGroup>
      </RibbonDeck>
    )
  }

  if (activeTab === 'Insert') {
    return (
      <RibbonDeck key={activeTab}>
        <RibbonGroup label={t('appGroupTables')} icon="table">
          <RibbonButton
            large
            label={t('appPivotTable')}
            detail={t('appFromSelection')}
            symbol="⊞"
            onClick={() => onCommand('pivot-open')}
          />
          <RibbonButton
            large
            label={t('appEditPivotTable')}
            detail={t('appChangeFields')}
            symbol="⊞"
            onClick={() => onCommand('pivot-edit')}
          />
          <RibbonButton
            large
            label={t('appTableBtn')}
            detail={t('appRealExcelTable')}
            symbol="▦"
            onClick={() => onCommand('format-as-table')}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupIllustrations')} icon="image">
          <RibbonButton
            large
            label={t('appPictures')}
            detail={t('appPictureTypes')}
            symbol="picture"
            onClick={() => onCommand('insert-picture')}
          />
          <div className="row-stack">
            <span className="styles-row" data-tip={t('appInsertShapeTitle')}>
              <ToolSymbol symbol="◇" />
              {t('appShapes')}
              <CaretIcon />
              <ShapeGallerySelect
                label={t('appShapes')}
                onPick={(prst) => onCommand(`insert-shape:${prst}`)}
              />
            </span>
            <button
              className="styles-row as-button"
              data-tip={t('appIcons')}
              onClick={() => onCommand('insert-icons')}
            >
              <ToolSymbol symbol="✧" />
              {t('appIcons')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appScreenshot')}
              onClick={() => onCommand('insert-screenshot')}
            >
              <ToolSymbol symbol="⧉" />
              {t('appScreenshot')}
            </button>
          </div>
        </RibbonGroup>
        <RibbonGroup label={t('appGroupCheckbox')} icon="checkbox">
          <RibbonButton
            large
            label={t('appGroupCheckbox')}
            detail={t('appAtSelection')}
            symbol="checkbox"
            onClick={() => onCommand('insert-checkbox')}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupCharts')} icon="chart-bar">
          <RibbonButton
            large
            label={t('appRecommendedCharts')}
            detail={t('appFromSelection')}
            symbol="chart-bar"
            onClick={() => onCommand('recommended-charts-open')}
          />
          <div className="chart-grid">
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartColumn') })}
              aria-label={t('appChartGridTitle', { type: t('appChartColumn') })}
              onClick={() => onCommand('insert-chart:column')}
            >
              <ToolSymbol symbol="▮▬" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartBar') })}
              aria-label={t('appChartGridTitle', { type: t('appChartBar') })}
              onClick={() => onCommand('insert-chart:bar')}
            >
              <ToolSymbol symbol="chart-hbar" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartLine') })}
              aria-label={t('appChartGridTitle', { type: t('appChartLine') })}
              onClick={() => onCommand('insert-chart:line')}
            >
              <ToolSymbol symbol="chart-line" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartTypeArea') })}
              aria-label={t('appChartGridTitle', { type: t('appChartTypeArea') })}
              onClick={() => onCommand('insert-chart:area')}
            >
              <ToolSymbol symbol="◪" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartPie') })}
              aria-label={t('appChartGridTitle', { type: t('appChartPie') })}
              onClick={() => onCommand('insert-chart:pie')}
            >
              <ToolSymbol symbol="◔" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartScatter') })}
              aria-label={t('appChartGridTitle', { type: t('appChartScatter') })}
              onClick={() => onCommand('insert-chart:scatter')}
            >
              <ToolSymbol symbol="∴" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartRadar') })}
              aria-label={t('appChartGridTitle', { type: t('appChartRadar') })}
              onClick={() => onCommand('insert-chart:radar')}
            >
              <ToolSymbol symbol="asterisk" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartDoughnut') })}
              aria-label={t('appChartGridTitle', { type: t('appChartDoughnut') })}
              onClick={() => onCommand('insert-chart:doughnut')}
            >
              <ToolSymbol symbol="◍" />
            </button>
            <button
              data-tip={t('appChartGridTitle', { type: t('appChartCombo') })}
              aria-label={t('appChartGridTitle', { type: t('appChartCombo') })}
              onClick={() => onCommand('insert-chart:combo')}
            >
              <ToolSymbol symbol="𝄜" />
            </button>
          </div>
          {largeMenu(
            t('appPivotChart'),
            'chart-trend',
            onIsSelectionInPivot() ? t('appPivotChartHintIn') : t('appPivotChartHintOut'),
            [
              { value: 'insert-pivot-chart:column', label: t('appChartColumn') },
              { value: 'insert-pivot-chart:bar', label: t('appChartBar') },
              { value: 'insert-pivot-chart:line', label: t('appChartLine') },
              { value: 'insert-pivot-chart:pie', label: t('appChartPie') },
              { value: 'insert-pivot-chart:doughnut', label: t('appChartDoughnut') },
              { value: 'insert-pivot-chart:radar', label: t('appChartRadar') },
            ],
          )}
        </RibbonGroup>
        <RibbonGroup label={t('appGroupSparklines')} icon="sparkline">
          {largeMenu(t('appGroupSparklines'), '〜', t('appSparklinesTitle'), [
            { value: 'sparkline:line', label: t('appSparkLine') },
            { value: 'sparkline:column', label: t('appSparkColumn') },
            { value: 'sparkline:stacked', label: t('appSparkWinLoss') },
          ])}
        </RibbonGroup>
        <RibbonGroup label={t('appGroupFilters')} icon="filter">
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={onIsSelectionInPivot() ? t('appSlicerHintIn') : t('appSlicerHintOut')}
              onClick={() => onCommand('slicer-open')}
            >
              <ToolSymbol symbol="▥" />
              {t('appSlicer')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={onIsSelectionInPivot() ? t('appTimelineHintIn') : t('appTimelineHintOut')}
              onClick={() => onCommand('timeline-open')}
            >
              <ToolSymbol symbol="clock-3" />
              {t('appTimeline')}
            </button>
          </div>
        </RibbonGroup>
        <RibbonGroup label={t('appGroupLinks')} icon="link">
          <RibbonButton
            large
            label={t('appLink')}
            detail={t('appAtSelection')}
            symbol="link"
            onClick={() => onCommand('link-open')}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupComments')} icon="comment">
          <RibbonButton
            large
            label={t('appNewComment')}
            detail={t('appAtSelection')}
            symbol="comment"
            onClick={() => onCommand('note-open')}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupText')} icon="text-box">
          <RibbonButton
            large
            label={t('appTextBox')}
            detail={t('appAtSelection')}
            symbol="text-box"
            onClick={() => onCommand('insert-textbox')}
          />
          <RibbonButton
            large
            label={t('appHeaderFooter')}
            detail={t('appPrintedPages')}
            symbol="page"
            onClick={() => onCommand('header-footer-open')}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupSymbols')} icon="symbol">
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appEquation')}
              onClick={() => onCommand('insert-equation')}
            >
              <ToolSymbol symbol="π" />
              {t('appEquation')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appSymbol')}
              onClick={() => onCommand('insert-symbol')}
            >
              <ToolSymbol symbol="Ω" />
              {t('appSymbol')}
            </button>
          </div>
        </RibbonGroup>
      </RibbonDeck>
    )
  }

  if (activeTab === 'Page Layout') {
    const fitOptions = (axis: 'width' | 'height') => {
      const current = String(
        (axis === 'width' ? pageLayout.fitToWidth : pageLayout.fitToHeight) ?? 0,
      )
      const options = [
        { value: '0', label: t('appFitAutomaticOption') },
        ...[1, 2, 3, 4, 5].map((pages) => ({
          value: String(pages),
          label: t(pages === 1 ? 'appFitPage1' : 'appFitPagesN', { count: pages }),
        })),
      ]
      return (
        <MenuSelect
          className="select-like compact"
          label={`Fit to ${axis}`}
          data-tip={axis === 'width' ? t('appWidth') : t('appHeight')}
          value={current}
          display={options.find((option) => option.value === current)?.label ?? current}
          options={options}
          onPick={(value) => onCommand(`page-layout:fit-${axis}:${value}`)}
        />
      )
    }
    const marginLabels = {
      normal: t('appMarginNormal'),
      wide: t('appMarginWide'),
      narrow: t('appMarginNarrow'),
    } as const
    return (
      <RibbonDeck key={activeTab}>
        <RibbonGroup label={t('appGroupThemes')} icon="theme">
          {largeMenu(
            t('appGroupThemes'),
            'palette',
            t('appThemesTitle'),
            THEME_PRESETS.map((preset) => ({
              value: `page-layout:theme:${preset.id}`,
              label: preset.name,
            })),
          )}
          <div className="row-stack">
            <span className="styles-row" data-tip={t('appThemeColorsTitle')}>
              <ToolSymbol symbol="▤" />
              {t('appColors')}
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appColors')}
                options={COLOR_SCHEMES.map((scheme) => ({
                  value: `page-layout:theme-colors:${scheme.id}`,
                  label: scheme.name,
                }))}
                onPick={onCommand}
              />
            </span>
            <span className="styles-row" data-tip={t('appThemeFontsTitle')}>
              <ToolSymbol symbol="A" />
              {t('appFonts')}
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appFonts')}
                options={FONT_SCHEMES.map((scheme) => ({
                  value: `page-layout:theme-fonts:${scheme.id}`,
                  label: scheme.name,
                }))}
                onPick={onCommand}
              />
            </span>
          </div>
        </RibbonGroup>
        <RibbonGroup label={t('appGroupPageSetup')} icon="page-size">
          {largeMenu(
            t('appMargins'),
            '⿴',
            t('appMarginsTitle', {
              value: pageLayout.margins ? marginLabels[pageLayout.margins] : t('appAsSavedInFile'),
            }),
            [
              { value: 'page-layout:margins:normal', label: t('appMarginNormal') },
              { value: 'page-layout:margins:wide', label: t('appMarginWide') },
              { value: 'page-layout:margins:narrow', label: t('appMarginNarrow') },
            ],
          )}
          {largeMenu(
            t('appOrientationLabel'),
            '⤢',
            t('appOrientationTitle', {
              value: pageLayout.orientation
                ? t(pageLayout.orientation === 'portrait' ? 'appPortrait' : 'appLandscape')
                : t('appAsSavedInFile'),
            }),
            [
              { value: 'page-layout:orientation:portrait', label: t('appPortrait') },
              { value: 'page-layout:orientation:landscape', label: t('appLandscape') },
            ],
          )}
          {largeMenu(t('appSizeLabel'), '▭', t('appPaperSizeTitle'), [
            { value: 'page-layout:paper:1', label: 'Letter' },
            { value: 'page-layout:paper:5', label: 'Legal' },
            { value: 'page-layout:paper:3', label: 'Tabloid' },
            { value: 'page-layout:paper:7', label: 'Executive' },
            { value: 'page-layout:paper:8', label: 'A3' },
            { value: 'page-layout:paper:9', label: 'A4' },
            { value: 'page-layout:paper:11', label: 'A5' },
          ])}
          {largeMenu(
            t('appPrintArea'),
            '⬚',
            pageLayout.printArea
              ? t('appPrintAreaTitle', { area: pageLayout.printArea })
              : t('appPrintAreaFromSelection'),
            [
              { value: 'page-layout:print-area:set', label: t('appSetPrintArea') },
              { value: 'page-layout:print-area:clear', label: t('appClearPrintArea') },
            ],
          )}
          {largeMenu(t('appBreaks'), '┆', t('appBreaksTitle'), [
            { value: 'page-layout:breaks:insert', label: t('appInsertPageBreak') },
            { value: 'page-layout:breaks:remove', label: t('appRemovePageBreak') },
            { value: 'page-layout:breaks:reset', label: t('appResetAllPageBreaks') },
          ])}
          {largeMenu(
            t('appPrintTitlesLabel'),
            '▤',
            pageLayout.printTitles
              ? t('appPrintTitlesTitle', { rows: pageLayout.printTitles })
              : t('appPrintTitlesHint'),
            [
              { value: 'page-layout:print-titles:first-row', label: t('appRepeatRow1') },
              { value: 'page-layout:print-titles:selection', label: t('appRepeatSelectedRows') },
              { value: 'page-layout:print-titles:clear', label: t('appClearPrintTitles') },
            ],
          )}
        </RibbonGroup>
        <RibbonGroup label={t('appGroupScaleToFit')} icon="auto-fit">
          <div className="row-stack">
            <label className="styles-row" data-tip={t('appWidth')}>
              <ToolSymbol symbol="width" />
              {t('appWidth')}:{fitOptions('width')}
            </label>
            <label className="styles-row" data-tip={t('appHeight')}>
              <ToolSymbol symbol="height" />
              {t('appHeight')}:{fitOptions('height')}
            </label>
          </div>
        </RibbonGroup>
        <RibbonGroup label={t('appGroupSheetOptions')} icon="grid">
          <div className="check-column">
            <span className="check-head">{t('appGridlines')}</span>
            <RibbonCheckbox
              checked={Boolean(pageLayout.showGridlines)}
              tip={t('appGridlines')}
              label={t('appViewCheck')}
              keepFocus
              className="check-item"
              onChange={() => onCommand('toggle-gridlines')}
            />
            <RibbonCheckbox
              checked={Boolean(pageLayout.printGridlines)}
              tip={t('appPrintGridlinesTitle')}
              label={t('appPrintCheck')}
              keepFocus
              className="check-item"
              onChange={() =>
                onCommand(`page-layout:print-gridlines:${pageLayout.printGridlines ? '0' : '1'}`)
              }
            />
          </div>
          <div className="check-column">
            <span className="check-head">{t('appHeadings')}</span>
            <RibbonCheckbox
              checked={Boolean(pageLayout.showHeadings)}
              tip={t('appHeadings')}
              label={t('appViewCheck')}
              keepFocus
              className="check-item"
              onChange={() => onCommand('toggle-headings')}
            />
            <RibbonCheckbox
              checked={Boolean(pageLayout.printHeadings)}
              tip={t('appPrintHeadingsTitle')}
              label={t('appPrintCheck')}
              keepFocus
              className="check-item"
              onChange={() =>
                onCommand(`page-layout:print-headings:${pageLayout.printHeadings ? '0' : '1'}`)
              }
            />
          </div>
        </RibbonGroup>
      </RibbonDeck>
    )
  }

  if (activeTab === 'Formulas') {
    const definedNames = onListNames()

    const functionCategory = (label: string, symbol: string, category: string) => (
      <RibbonButton
        large
        menu
        label={label}
        detail={category === 'All' ? t('appBrowseCatalog') : t('appBrowseCatalogFiltered')}
        symbol={symbol}
        onClick={() => onCommand(`insert-function-open:${category}`)}
      />
    )
    return (
      <RibbonDeck key={activeTab}>
        <RibbonGroup label={t('appGroupFunctionLibrary')} icon="formula">
          <RibbonButton
            large
            label={t('appInsertFunction')}
            detail={t('appBrowseCatalog')}
            symbol="ƒx"
            onClick={() => onCommand('insert-function-open')}
          />
          <div className="ribbon-tool large" data-tip={t('appAutoSumTitle')}>
            <span className="tool-icon-row">
              <ToolSymbol symbol="Σ" />
              <CaretIcon />
            </span>
            <span>
              <strong>{t('appAutoSum')}</strong>
            </span>
            <MenuSelect
              cover
              label={t('appAutoSum')}
              options={autoSumOptions(t)}
              onPick={(value) => onCommand(`autofn:${value}`)}
            />
          </div>
          {functionCategory(t('appFnCatRecentlyUsed'), 'clock-9', 'All')}
          {functionCategory(t('appFnCatFinancial'), '$', 'Financial')}
          {functionCategory(t('appFnCatLogical'), '?', 'Logical')}
          {functionCategory(t('appFnCatText'), 'A', 'Text')}
          {functionCategory(t('appFnCatDateTime'), 'clock-1', 'Date & Time')}
          {functionCategory(t('appFnCatLookup'), 'search', 'Lookup')}
          {functionCategory(t('appFnCatMathTrig'), 'θ', 'Math')}
          {functionCategory(t('appFnCatMore'), '⋯', 'All')}
        </RibbonGroup>
        <RibbonGroup label={t('appGroupDefinedNames')} icon="name-range">
          <RibbonButton
            large
            label={t('appNameManager')}
            detail={t('appNameManagerDetail')}
            symbol="tag"
            onClick={() => onCommand('name-manager-open')}
          />
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appDefineName')}
              onClick={() => onCommand('name-manager-open')}
            >
              <ToolSymbol symbol="tag" />
              {t('appDefineName')}
              <CaretIcon />
            </button>
            <span className="styles-row" data-tip={t('appUseInFormulaTitle')}>
              <ToolSymbol symbol="ƒ" />
              {t('appUseInFormula')}
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appUseInFormula')}
                options={
                  definedNames.length > 0
                    ? definedNames.map((name) => ({ value: `use-in-formula:${name}`, label: name }))
                    : [{ value: 'name-manager-open', label: t('appNoNamesYet') }]
                }
                onPick={onCommand}
              />
            </span>
            <span className="styles-row" data-tip={t('appCreateFromSelectionTitle')}>
              <ToolSymbol symbol="⊞" />
              {t('appCreateFromSelection')}
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appCreateFromSelection')}
                options={[
                  { value: 'create-names:top', label: t('appCreateNamesTopRow') },
                  { value: 'create-names:left', label: t('appCreateNamesLeftCol') },
                ]}
                onPick={onCommand}
              />
            </span>
          </div>
        </RibbonGroup>
        <RibbonGroup label={t('appGroupFormulaAuditing')} icon="formula-trace">
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appTracePrecedentsTitle')}
              onClick={() => onCommand('trace-precedents')}
            >
              <ToolSymbol symbol="⇢" />
              {t('appTracePrecedents')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appTraceDependentsTitle')}
              onClick={() => onCommand('trace-dependents')}
            >
              <ToolSymbol symbol="⇠" />
              {t('appTraceDependents')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appRemoveArrowsTitle')}
              onClick={() => onCommand('remove-arrows')}
            >
              <ToolSymbol symbol="⌫" />
              {t('appRemoveArrows')}
            </button>
          </div>
          <RibbonButton
            large
            active={showFormulas}
            label={t('appShowFormulas')}
            detail={t('appShowFormulasDetail')}
            symbol="ƒ"
            onClick={() => onCommand('toggle-show-formulas')}
          />
          <RibbonButton
            large
            label={t('appErrorChecking')}
            detail={t('appErrorCheckingDetail')}
            symbol="warning"
            onClick={() => onCommand('error-checking')}
          />
          <RibbonButton
            large
            label={t('appWatchWindow')}
            detail={t('appWatchWindowDetail')}
            symbol="glasses"
            onClick={() => onCommand('watch-window')}
          />
          <RibbonButton
            large
            label={t('appLinksPanel')}
            detail={t('appLinksPanelDetail')}
            symbol="link"
            onClick={() => onCommand('external-links-panel')}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupCalculation')} icon="sum">
          {largeMenu(t('appCalculationOptions'), 'abacus', t('appCalculationOptionsTitle'), [
            { value: 'calc-mode:auto', label: t('appCalcAuto'), checked: !calcManual },
            { value: 'calc-mode:manual', label: t('appCalcManual'), checked: calcManual },
          ])}
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appCalculateNowTitle')}
              onClick={() => onCommand('calculate-now')}
            >
              <ToolSymbol symbol="⟳" />
              {t('appCalculateNow')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appCalculateSheetTitle')}
              onClick={() => onCommand('calculate-sheet')}
            >
              <ToolSymbol symbol="▦" />
              {t('appCalculateSheet')}
            </button>
          </div>
        </RibbonGroup>
      </RibbonDeck>
    )
  }

  if (activeTab === 'Data') {
    return (
      <RibbonDeck key={activeTab}>
        <RibbonGroup label={t('appPivotTable')} icon="pivot">
          <RibbonButton
            large
            label={t('appPivotTable')}
            detail={t('appOoxmlPivot')}
            symbol="⊞"
            onClick={() => onCommand('pivot-open')}
          />
          <RibbonButton
            large
            label={t('appRefresh')}
            detail={onIsSelectionInPivot() ? t('appRefreshHintIn') : t('appRefreshHintOut')}
            symbol="⟳"
            onClick={() => {
              const err = onRefreshPivot()
              if (err) onCommand(`error:${err}`)
            }}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupGetData')} icon="database">
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appFromTextCsvTitle')}
              onClick={() => onCommand('import-csv')}
            >
              <ToolSymbol symbol="page" />
              {t('appFromTextCsv')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appMergeWorkbooksTip')}
              onClick={() => onCommand('merge-workbooks')}
            >
              <ToolSymbol symbol="⧉" />
              {t('appMergeWorkbooks')}
            </button>
          </div>
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appRefreshAllTitle')}
              onClick={() => onCommand('refresh-all')}
            >
              <ToolSymbol symbol="⟳" />
              {t('appRefreshAll')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appQueriesConnectionsTitle')}
              onClick={() => onCommand('queries-open')}
            >
              <ToolSymbol symbol="⇄" />
              {t('appQueriesConnections')}
            </button>
            {queryConnections.length > 0 ? (
              <span className="styles-row" data-tip={t('appQueryConnectionsTitle')}>
                <ToolSymbol symbol="⟳" />
                {t('appRefreshQuery')}
                <CaretIcon />
                <MenuSelect
                  cover
                  label={t('appRefreshQuery')}
                  options={queryConnections.map((c) => ({
                    value: `query-refresh:${c.id}`,
                    label: `${c.name} — ${queryConnectionHost(c.source)}`,
                  }))}
                  onPick={onCommand}
                />
              </span>
            ) : null}
          </div>
        </RibbonGroup>
        <RibbonGroup label={t('appGroupSortFilter')} icon="sort">
          {largeMenu(t('appSort'), '⇅', t('appSortSelectionTitle'), [
            { value: 'sort:asc', label: t('appSortAToZ') },
            { value: 'sort:desc', label: t('appSortZToA') },
            { value: 'sort-custom-open', label: t('appCustomSort') },
          ])}
          <RibbonButton
            large
            label={t('appFilter')}
            detail={platformShortcuts(t('appFilterToggleDetail'))}
            symbol="▽"
            onClick={() => onCommand('filter-toggle')}
          />
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appClearFilterTitle')}
              onClick={() => onCommand('filter-clear')}
            >
              <ToolSymbol symbol="⊘" />
              {t('appClear')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appReapplyTitle')}
              onClick={() => onCommand('filter-reapply')}
            >
              <ToolSymbol symbol="↻" />
              {t('appReapply')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appAdvancedFilterTitle')}
              onClick={() => onCommand('filter-advanced')}
            >
              <ToolSymbol symbol="▽" />
              {t('appAdvanced')}
            </button>
          </div>
        </RibbonGroup>
        <RibbonGroup label={t('appGroupDataTools')} icon="validation">
          {largeMenu(t('appTextToColumns'), '⇶', t('appTextToColumnsTitle'), [
            { value: 'text-to-columns:2', label: t('appSplitByComma') },
            { value: 'text-to-columns:4', label: t('appSplitBySemicolon') },
            { value: 'text-to-columns:8', label: t('appSplitBySpace') },
            { value: 'text-to-columns:1', label: t('appSplitByTab') },
          ])}
          <RibbonButton
            large
            label={t('appFlashFill')}
            detail={t('appFlashFillDetail')}
            symbol="flash"
            onClick={() => onCommand('flash-fill')}
          />
          <RibbonButton
            large
            label={t('appRemoveDuplicates')}
            detail={t('appInSelection')}
            symbol="⧉"
            onClick={() => onCommand('remove-duplicates-open')}
          />
          <RibbonButton
            large
            menu
            label={t('appDataValidation')}
            detail={t('appRulesPanel')}
            symbol="check"
            onClick={() => onCommand('dv-open')}
          />
          <RibbonButton
            large
            label={t('appConsolidate')}
            detail={t('appCombineRanges')}
            symbol="⊕"
            onClick={() => onCommand('consolidate-open')}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupForecast')} icon="goal-seek">
          {largeMenu(t('appWhatIfAnalysis'), 'question', t('appWhatIfTitle'), [
            { value: 'goal-seek-open', label: t('appGoalSeek') },
            { value: 'data-table-open', label: t('appDataTable') },
          ])}
        </RibbonGroup>
        <RibbonGroup label={t('appGroupOutline')} icon="group">
          {largeMenu(t('appOutlineGroup'), '⊟', t('appOutlineGroupTitle'), [
            { value: 'outline-group:rows', label: t('appGroupRows') },
            { value: 'outline-group:cols', label: t('appGroupCols') },
            { value: 'outline-hide-detail:rows', label: t('appHideDetailRows') },
            { value: 'outline-hide-detail:cols', label: t('appHideDetailCols') },
            {
              value: 'outline-summary-below',
              label: t('appOutlineSummaryBelow'),
              checked: outlineSummary.below,
            },
            {
              value: 'outline-summary-right',
              label: t('appOutlineSummaryRight'),
              checked: outlineSummary.right,
            },
          ])}
          {largeMenu(t('appOutlineUngroup'), '⊞', t('appOutlineUngroupTitle'), [
            { value: 'outline-ungroup:rows', label: t('appUngroupRows') },
            { value: 'outline-ungroup:cols', label: t('appUngroupCols') },
            { value: 'outline-show-detail:rows', label: t('appShowDetailRows') },
            { value: 'outline-show-detail:cols', label: t('appShowDetailCols') },
            { value: 'outline-clear', label: t('appClearOutline') },
          ])}
          <RibbonButton
            large
            label={t('appSubtotal')}
            detail={t('appSubtotalDetail')}
            symbol="∑"
            onClick={() => onCommand('subtotal-open')}
          />
        </RibbonGroup>
      </RibbonDeck>
    )
  }

  if (activeTab === 'View') {
    return (
      <RibbonDeck key={activeTab}>
        <RibbonGroup label={t('appGroupWorkbookViews')} icon="window">
          <RibbonButton
            large
            label={t('appNormalView')}
            detail={t('appCurrentViewTitle')}
            symbol="▦"
            active={pageLayout.pageBreakPreview !== true}
            onClick={() => {
              if (pageLayout.pageBreakPreview === true) onCommand('toggle-page-break-preview')
            }}
          />
          <RibbonButton
            large
            label={t('appPageBreakPreview')}
            detail={t('appPageBreakPreviewTitle')}
            symbol="┆"
            active={pageLayout.pageBreakPreview === true}
            onClick={() => {
              if (pageLayout.pageBreakPreview !== true) onCommand('toggle-page-break-preview')
            }}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupShow')} icon="grid">
          <div className="check-column check-column-view">
            <RibbonCheckbox
              checked={Boolean(pageLayout.showGridlines)}
              tip={t('appGridlines')}
              label={t('appGridlines')}
              keepFocus
              className="check-item"
              onChange={() => onCommand('toggle-gridlines')}
            />
            <RibbonCheckbox
              checked={formulaBarVisible}
              tip={t('appFormulaBar')}
              label={t('appFormulaBar')}
              keepFocus
              className="check-item"
              onChange={() => onCommand('toggle-formula-bar')}
            />
            <RibbonCheckbox
              checked={Boolean(pageLayout.showHeadings)}
              tip={t('appHeadings')}
              label={t('appHeadings')}
              keepFocus
              className="check-item"
              onChange={() => onCommand('toggle-headings')}
            />
            <RibbonCheckbox
              checked={Boolean(pageLayout.rightToLeft)}
              tip={t('appRightToLeft')}
              label={t('appRightToLeft')}
              keepFocus
              className="check-item"
              onChange={() => onCommand('toggle-right-to-left')}
            />
            <RibbonCheckbox
              checked={crossHighlightVisible}
              tip={t('appCrossHighlight')}
              label={t('appCrossHighlight')}
              keepFocus
              className="check-item"
              onChange={() => onCommand('toggle-cross-highlight')}
            />
          </div>
        </RibbonGroup>
        <RibbonGroup label={t('appZoomLabel')} icon="zoom-in">
          {largeMenu(t('appZoomLabel'), 'search', t('appZoomSheetTitle'), [
            { value: 'zoom:50', label: '50%' },
            { value: 'zoom:75', label: '75%' },
            { value: 'zoom:100', label: '100%' },
            { value: 'zoom:125', label: '125%' },
            { value: 'zoom:150', label: '150%' },
            { value: 'zoom:200', label: '200%' },
          ])}
          <RibbonButton
            large
            label="100%"
            detail={t('appResetZoom')}
            symbol="⊙"
            onClick={() => onCommand('zoom-reset')}
          />
          <RibbonButton
            large
            label={t('appZoomToSelection')}
            detail={t('appZoomToSelectionDetail')}
            symbol="⌖"
            onClick={() => onCommand('zoom-to-selection')}
          />
        </RibbonGroup>
        <RibbonGroup label={t('appGroupWindow')} icon="freeze">
          {largeMenu(t('appFreezePanes'), 'freeze', t('appFreezeTitle'), [
            { value: 'freeze-here', label: t('appFreezeAtSelection') },
            { value: 'freeze-top-row', label: t('appFreezeTopRow') },
            { value: 'freeze-first-col', label: t('appFreezeFirstCol') },
            { value: 'unfreeze', label: t('appUnfreeze') },
          ])}
        </RibbonGroup>
      </RibbonDeck>
    )
  }

  if (activeTab === 'Review') {
    return (
      <RibbonDeck key={activeTab}>
        <RibbonGroup label={t('appGroupProofing')} icon="spellcheck">
          <RibbonButton
            large
            label={t('appSpellTitle')}
            detail={t('appSpellBtnDetail')}
            symbol="check"
            onClick={() => onCommand('spell-check')}
          />
          <RibbonButton
            large
            label={t('appWorkbookStatsLabel')}
            detail={t('appSheetsCellsFormulas')}
            symbol="abacus"
            onClick={() => onCommand('workbook-statistics')}
          />
          <div className="check-column">
            <RibbonCheckbox
              checked={spellcheckOn}
              tip={t('appSpellToggleTip')}
              label={t('appSpellToggle')}
              keepFocus
              className="check-item"
              onChange={() => onCommand('spellcheck-toggle')}
            />
          </div>
        </RibbonGroup>
        <RibbonGroup label={t('appGroupLanguage')} icon="translate">
          <div className="ribbon-tool large" data-tip={t('appTranslateTitle')}>
            <span className="tool-icon-row">
              <ToolSymbol symbol="文" />
              <CaretIcon />
            </span>
            <span>
              <strong>{t('appTranslate')}</strong>
            </span>
            <MenuSelect
              cover
              label={t('appTranslate')}
              options={TRANSLATE_LANGUAGES.map((language) => ({
                value: language,
                label: language,
              }))}
              onPick={(language) => onAiRun(t('appTranslatePrompt', { language }))}
            />
          </div>
        </RibbonGroup>
        <RibbonGroup label={t('appGroupComments')} icon="comment">
          <RibbonButton
            large
            label={t('appNewComment')}
            detail={t('appNewCommentDetail')}
            symbol="comment"
            onClick={() => onCommand('comment-new')}
          />
          <RibbonButton
            large
            label={t('appDeleteLabel')}
            detail={t('appCommentAtSelection')}
            symbol="trash"
            onClick={() => onCommand('comment-delete')}
          />
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appNotePrevTitle')}
              onClick={() => onCommand('comment-prev')}
            >
              <ToolSymbol symbol="←" />
              {t('appPrevious')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appNoteNextTitle')}
              onClick={() => onCommand('comment-next')}
            >
              <ToolSymbol symbol="→" />
              {t('appNext')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appShowCommentsPaneTitle')}
              onClick={() => onCommand('comments-pane-toggle')}
            >
              <ToolSymbol symbol="comment" />
              {t('appShowComments')}
            </button>
          </div>
        </RibbonGroup>
        <RibbonGroup label={t('appGroupNotes')} icon="notes">
          {largeMenu(t('appGroupNotes'), 'note', t('appNotesDetail'), [
            { value: 'note-open', label: t('appNewNote') },
            { value: 'note-insert-picture', label: t('appNoteInsertPicture') },
            { value: 'note-show-toggle', label: t('appShowHideNote') },
            { value: 'note-show-all', label: t('appShowAllNotes') },
            { value: 'notes-convert', label: t('appConvertToNotes') },
            { value: 'note-pictures-pane-toggle', label: t('appNotePicturesToggle') },
          ])}
        </RibbonGroup>
        <RibbonGroup label={t('appGroupProtection')} icon="protect">
          <RibbonButton
            large
            label={t(sheetProtected ? 'appUnprotectSheet' : 'appProtectSheet')}
            detail={t(sheetProtected === null ? 'appOpenFileFirst' : 'appProtectSheetDetail')}
            symbol={sheetProtected ? 'unlock' : 'lock'}
            onClick={() => onCommand('sheet-protect')}
          />
          <RibbonButton
            large
            label={t(workbookProtected ? 'appUnprotectWorkbook' : 'appProtectWorkbook')}
            detail={t(workbookProtected === null ? 'appOpenFileFirst' : 'appProtectWorkbookTitle')}
            symbol={workbookProtected ? 'unlock' : 'lock-key'}
            onClick={() => onCommand('workbook-protect')}
          />
          {passwordProtected && (
            <RibbonButton
              large
              label={t('appChangePassword')}
              detail={t('appChangePassword')}
              symbol="key"
              onClick={() => onCommand('workbook-change-password')}
            />
          )}
          <RibbonButton
            large
            label={t('appAllowEditRanges')}
            detail={t('appAllowEditRangesTitle')}
            symbol="⬚"
            onClick={() => onCommand('allow-edit-ranges-open')}
          />
        </RibbonGroup>
      </RibbonDeck>
    )
  }

  const fontSizes = [9, 10, 11, 12, 14, 16, 18, 22, 26]
  const echoFamily = selectionFormat?.fontFamily ?? 'Aptos'
  const echoSize = selectionFormat?.fontSize ?? 11
  const fontGroups = fontFamilyGroups(systemFontFamilies, echoFamily)
  const familyOptions = [
    ...fontGroups.common.map((family) => ({ value: family, label: family })),
    ...fontGroups.system.map((family, index) => ({
      value: family,
      label: family,
      sep: index === 0,
    })),
  ]
  const sizeOptions = fontSizes.includes(echoSize)
    ? fontSizes
    : [...fontSizes, echoSize].sort((a, b) => a - b)
  return (
    <RibbonDeck key={activeTab} home>
      <RibbonGroup label={t('appGroupClipboard')} icon="paste" className="ribbon-group-clipboard">
        <button
          className="ribbon-tool as-button large"
          data-tip={t('appPasteTitle')}
          onClick={() => onCommand('paste')}
        >
          <span className="tool-icon-row">
            <ToolSymbol symbol="clipboard" />
          </span>
          <span>
            <strong>{t('appPaste')}</strong>
          </span>
        </button>
        {largeMenu(t('appPasteSpecial'), 'paste-special', t('appPasteSpecialTitle'), [
          { value: 'paste-special:value', label: t('appPasteValuesOnly') },
          { value: 'paste-special:formula', label: t('appPasteFormulasOnly') },
          { value: 'paste-special:format', label: t('appPasteFormattingOnly') },
          { value: 'paste-special:col-width', label: t('appPasteColWidths') },
          { value: 'paste-special:besides-border', label: t('appPasteExceptBorders') },
          { value: PASTE_SPECIAL_OPEN_SHELL_COMMAND, label: t('appPasteSpecialDialog') },
        ])}
        <div className="tool-stack clipboard-stack">
          <button
            data-tip={t('appCutTitle')}
            data-tip-kbd={platformShortcuts('⌘X')}
            aria-label={t('appCutTitle')}
            onClick={() => onCommand('cut')}
          >
            <ToolSymbol symbol="cut" />
            <span>{t('appCutTitle')}</span>
          </button>
          <button
            data-tip={t('appCopyTitle')}
            data-tip-kbd={platformShortcuts('⌘C')}
            aria-label={t('appCopyTitle')}
            onClick={() => onCommand('copy')}
          >
            <ToolSymbol symbol="⧉" />
            <span>{t('appCopyTitle')}</span>
          </button>
          <button
            data-tip={t('appFormatPainterTip')}
            aria-label={t('appFormatPainter')}
            aria-pressed={formatPainterActive}
            className={formatPainterActive ? 'is-active' : ''}
            onClick={(event) =>
              onCommand(event.detail >= 2 ? 'format-painter:dblclick' : 'format-painter')
            }
          >
            <ToolSymbol symbol="brush" />
            <span>{t('appFormatPainter')}</span>
          </button>
        </div>
      </RibbonGroup>
      <RibbonGroup label={t('appGroupFont')} icon="font" className="ribbon-group-font">
        <div className="ribbon-rows">
          <div className="inline-tools">
            <EditableMenuSelect
              className="select-like font-name"
              label={t('appFontFamilyTip')}
              data-tip={t('appFontFamilyTip')}
              value={echoFamily}
              options={familyOptions}
              onOpen={loadSystemFonts}
              onPick={(value) => onCommand(`font-family:${value}`)}
              commit={(text) => onCommand(`font-family:${text}`)}
            />
            <EditableMenuSelect
              className="select-like font-size"
              label={t('appFontSizeTip')}
              data-tip={t('appFontSizeTip')}
              value={String(echoSize)}
              options={sizeOptions.map((size) => ({ value: String(size), label: String(size) }))}
              onPick={(value) => onCommand(`font-size:${value}`)}
              commit={(text) => {
                const size = Number(text.replace(',', '.'))

                if (Number.isFinite(size) && size >= 1 && size <= 409)
                  onCommand(`font-size:${size}`)
              }}
            />
            <button
              data-tip={t('appIncreaseFontSize')}
              aria-label={t('appIncreaseFontSize')}
              onClick={() => onCommand(`font-size:${stepFontSize(echoSize, 1)}`)}
            >
              <ToolSymbol symbol="A↑" />
            </button>
            <button
              data-tip={t('appDecreaseFontSize')}
              aria-label={t('appDecreaseFontSize')}
              onClick={() => onCommand(`font-size:${stepFontSize(echoSize, -1)}`)}
            >
              <ToolSymbol symbol="A↓" />
            </button>
          </div>
          <div className="inline-tools">
            <button
              data-tip={t('appBold')}
              aria-label={t('appBold')}
              aria-pressed={Boolean(selectionFormat?.bold)}
              className={selectionFormat?.bold ? 'is-active' : ''}
              onClick={() => onCommand('bold')}
            >
              <b>B</b>
            </button>
            <button
              data-tip={t('appItalic')}
              aria-label={t('appItalic')}
              aria-pressed={Boolean(selectionFormat?.italic)}
              className={selectionFormat?.italic ? 'is-active' : ''}
              onClick={() => onCommand('italic')}
            >
              <em>I</em>
            </button>
            <button
              data-tip={t('appUnderline')}
              aria-label={t('appUnderline')}
              aria-pressed={Boolean(selectionFormat?.underline)}
              className={selectionFormat?.underline ? 'is-active' : ''}
              onClick={() => onCommand('underline')}
            >
              <u>U</u>
            </button>
            <button
              data-tip={t('appDoubleUnderline')}
              aria-label={t('appDoubleUnderline')}
              onClick={() => onCommand('underline:double')}
            >
              <u style={{ textDecorationStyle: 'double' }}>D</u>
            </button>
            <button
              data-tip={t('appStrikethrough')}
              aria-label={t('appStrikethrough')}
              aria-pressed={Boolean(selectionFormat?.strike)}
              className={selectionFormat?.strike ? 'is-active' : ''}
              onClick={() => onCommand('strike')}
            >
              <s>S</s>
            </button>
            <button
              data-tip={t('appSuperscript')}
              aria-label={t('appSuperscript')}
              aria-pressed={selectionFormat?.vertAlign === 'superscript'}
              className={selectionFormat?.vertAlign === 'superscript' ? 'is-active' : ''}
              onClick={() => onCommand('superscript')}
            >
              <ToolSymbol symbol="x²" />
            </button>
            <button
              data-tip={t('appSubscript')}
              aria-label={t('appSubscript')}
              aria-pressed={selectionFormat?.vertAlign === 'subscript'}
              className={selectionFormat?.vertAlign === 'subscript' ? 'is-active' : ''}
              onClick={() => onCommand('subscript')}
            >
              <ToolSymbol symbol="x₂" />
            </button>
          </div>
          <div className="inline-tools font-color-tools">
            <ColorDropdown
              label={t('appFontColor')}
              data-tip={t('appFontColor')}
              split
              display={
                <span className="swatch-letter">
                  A<i style={{ background: fontColor }} />
                </span>
              }
              value={fontColor}
              auto={t('appAutomaticColor')}
              onPick={(hex) => {
                setFontColor(hex ?? '#000000')
                onCommand(hex ? `font-color:${hex}` : 'font-color:auto')
              }}
            />
            <ColorDropdown
              label={t('appFillColor')}
              data-tip={t('appFillColor')}
              split
              display={
                <span className="swatch-letter">
                  <ToolSymbol symbol="◧" />
                  <i style={{ background: fillColor }} />
                </span>
              }
              value={fillColor}
              auto={t('dlgFcNoFill')}
              onPick={(hex) => {
                if (hex) setFillColor(hex)
                onCommand(hex ? `fill:${hex}` : 'fill:none')
              }}
            />
            <MenuSelect
              className="select-like compact"
              label={t('appBorders')}
              data-tip={t('appBorders')}
              display={
                <>
                  <span className="tool-symbol" aria-hidden="true">
                    <BorderAllIcon />
                  </span>
                  <span className="ribbon-optional-label">{t('appBorders')}</span>
                </>
              }
              options={[
                { value: 'all', label: t('appBorderAll'), icon: <BorderAllIcon /> },
                { value: 'outer', label: t('appBorderOuter'), icon: <BorderOuterIcon /> },
                {
                  value: 'thick-outer',
                  label: t('appBorderThickOuter'),
                  icon: <BorderThickOuterIcon />,
                },
                { value: 'top', label: t('appBorderTop'), icon: <BorderTopIcon /> },
                { value: 'bottom', label: t('appBorderBottom'), icon: <BorderBottomIcon /> },
                { value: 'left', label: t('appBorderLeft'), icon: <BorderLeftIcon /> },
                { value: 'right', label: t('appBorderRight'), icon: <BorderRightIcon /> },
                { value: 'none', label: t('appBorderNone'), icon: <BorderNoneIcon /> },
              ]}
              onPick={(value) => onCommand(`border:${value}:${borderColor}`)}
            />
            <ColorDropdown
              label={t('appBorderColor')}
              data-tip={t('appBorderColor')}
              display={
                <span className="swatch-letter">
                  <ToolSymbol symbol="border-color" />
                  <i style={{ background: borderColor }} />
                </span>
              }
              value={borderColor}
              onPick={(hex) => {
                if (hex) setBorderColor(hex)
              }}
            />
          </div>
        </div>
      </RibbonGroup>
      <RibbonGroup
        label={t('appGroupAlignment')}
        icon="align-center"
        className="ribbon-group-alignment"
      >
        <div className="ribbon-rows">
          <div className="inline-tools alignment-tools">
            <button
              data-tip={t('appTopAlign')}
              aria-label={t('appTopAlign')}
              aria-pressed={selectionFormat?.verticalAlignment === 'top'}
              className={selectionFormat?.verticalAlignment === 'top' ? 'is-active' : ''}
              onClick={() => onCommand('valign:top')}
            >
              <ToolSymbol symbol="⤒" />
            </button>
            <button
              data-tip={t('appMiddleAlign')}
              aria-label={t('appMiddleAlign')}
              aria-pressed={selectionFormat?.verticalAlignment === 'center'}
              className={selectionFormat?.verticalAlignment === 'center' ? 'is-active' : ''}
              onClick={() => onCommand('valign:middle')}
            >
              <ToolSymbol symbol="height" />
            </button>
            <button
              data-tip={t('appBottomAlign')}
              aria-label={t('appBottomAlign')}
              aria-pressed={selectionFormat?.verticalAlignment === 'bottom'}
              className={selectionFormat?.verticalAlignment === 'bottom' ? 'is-active' : ''}
              onClick={() => onCommand('valign:bottom')}
            >
              <ToolSymbol symbol="⤓" />
            </button>
            <button
              data-tip={t('dlgFcWrapText')}
              aria-label={t('dlgFcWrapText')}
              aria-pressed={Boolean(selectionFormat?.wrap)}
              className={selectionFormat?.wrap ? 'is-active' : ''}
              onClick={() => onCommand('wrap')}
            >
              <ToolSymbol symbol="wrap" />
            </button>
            <MenuSelect
              className="select-like compact"
              label={t('dlgFcOrientation')}
              data-tip={t('dlgFcOrientation')}
              display={<ToolSymbol symbol="text-direction" />}
              options={[
                { value: '45', label: t('appAngleCcw') },
                { value: '-45', label: t('appAngleCw') },
                { value: 'vertical', label: t('appVerticalText') },
                { value: '90', label: t('appRotateUp') },
                { value: '-90', label: t('appRotateDown') },
                { value: '0', label: t('appClearRotation') },
              ]}
              onPick={(value) => onCommand(`rotate:${value}`)}
            />
          </div>
          <div className="inline-tools alignment-tools">
            <button
              data-tip={t('appAlignLeft')}
              aria-label={t('appAlignLeft')}
              aria-pressed={selectionFormat?.horizontalAlignment === 'left'}
              className={selectionFormat?.horizontalAlignment === 'left' ? 'is-active' : ''}
              onClick={() => onCommand('align:left')}
            >
              <ToolSymbol symbol="≡" />
            </button>
            <button
              data-tip={t('appAlignCenter')}
              aria-label={t('appAlignCenter')}
              aria-pressed={selectionFormat?.horizontalAlignment === 'center'}
              className={selectionFormat?.horizontalAlignment === 'center' ? 'is-active' : ''}
              onClick={() => onCommand('align:center')}
            >
              <ToolSymbol symbol="≣" />
            </button>
            <button
              data-tip={t('appAlignRight')}
              aria-label={t('appAlignRight')}
              aria-pressed={selectionFormat?.horizontalAlignment === 'right'}
              className={selectionFormat?.horizontalAlignment === 'right' ? 'is-active' : ''}
              onClick={() => onCommand('align:right')}
            >
              <ToolSymbol symbol="lines-right" />
            </button>
            <button
              data-tip={t('appDecreaseIndent')}
              aria-label={t('appDecreaseIndent')}
              disabled={!selectionFormat?.indent}
              onClick={() => onCommand('indent-step:-1')}
            >
              <ToolSymbol symbol="⇤" />
            </button>
            <button
              data-tip={t('appIncreaseIndent')}
              aria-label={t('appIncreaseIndent')}
              disabled={(selectionFormat?.indent ?? 0) >= 250}
              onClick={() => onCommand('indent-step:1')}
            >
              <ToolSymbol symbol="⇥" />
            </button>
            <MenuSelect
              className="select-like compact"
              label={t('appMergeCells')}
              data-tip={t('appMergeCells')}
              display={
                <>
                  <ToolSymbol symbol="⇔" />
                  <span className="ribbon-optional-label">{t('appMerge')}</span>
                </>
              }
              options={[
                { value: 'center', label: t('appMergeCenter') },
                { value: 'across', label: t('appMergeAcross') },
                { value: 'cells', label: t('appMergeCells') },
                { value: 'unmerge', label: t('appUnmergeCells') },
              ]}
              onPick={(value) => onCommand(`merge:${value}`)}
            />
          </div>
        </div>
      </RibbonGroup>
      <RibbonGroup label={t('appGroupNumber')} icon="number-format" className="ribbon-group-number">
        <div className="ribbon-rows">
          <NumberFormatSelect pattern={selectionFormat?.numberFormat ?? ''} onCommand={onCommand} />
          <div className="inline-tools">
            <button
              data-tip={t('appCurrency')}
              aria-label={t('appCurrency')}
              onClick={() => onCommand(`format:${accountingStyle(RIBBON_CURRENCY_SYMBOL)}`)}
            >
              $
            </button>
            <button
              data-tip={t('appPercentTitle')}
              aria-label={t('appPercentTitle')}
              onClick={() => onCommand(`format:${PERCENT_STYLE}`)}
            >
              %
            </button>
            <button
              data-tip={t('appThousands')}
              aria-label={t('appThousands')}
              onClick={() => onCommand(`format:${COMMA_STYLE}`)}
            >
              ,
            </button>
            <button
              data-tip={t('appIncreaseDecimal')}
              aria-label={t('appIncreaseDecimal')}
              onClick={() => onCommand('decimal-inc')}
            >
              .0+
            </button>
            <button
              data-tip={t('appDecreaseDecimal')}
              aria-label={t('appDecreaseDecimal')}
              onClick={() => onCommand('decimal-dec')}
            >
              .0−
            </button>
          </div>
        </div>
      </RibbonGroup>
      <RibbonGroup
        label={t('appGroupStyles')}
        icon="conditional-format"
        className="ribbon-group-styles"
      >
        <div className="styles-stack">
          <button
            className="styles-row as-button"
            data-tip={t('appConditionalFormatting')}
            onClick={() => onCommand('cf-open')}
          >
            <ToolSymbol symbol="▤" />
            {t('appConditionalFormatting')}
            <CaretIcon />
          </button>
          <div className="styles-row as-button" data-tip={t('appFormatAsTableTitle')}>
            <ToolSymbol symbol="▦" />
            {t('appFormatAsTable')}
            <CaretIcon />
            <MenuSelect
              cover
              label={t('appFormatAsTable')}
              options={[
                { value: 'TableStyleLight1', label: t('appTableStyleLight1') },
                { value: 'TableStyleLight9', label: t('appTableStyleLight9') },
                { value: 'TableStyleMedium2', label: t('appTableStyleMedium2') },
                { value: 'TableStyleMedium4', label: t('appTableStyleMedium4') },
                { value: 'TableStyleMedium7', label: t('appTableStyleMedium7') },
                { value: 'TableStyleDark2', label: t('appTableStyleDark2') },
              ]}
              onPick={(value) => onCommand(`format-as-table:${value}`)}
            />
          </div>
          <div className="styles-row as-button" data-tip={t('appCellStylesTitle')}>
            <ToolSymbol symbol="palette" />
            {t('appCellStyles')}
            <CaretIcon />
            <MenuSelect
              cover
              label={t('appCellStyles')}
              options={[
                { value: 'good', label: t('appStyleGood') },
                { value: 'bad', label: t('appStyleBad') },
                { value: 'neutral', label: t('appStyleNeutral') },
                { value: 'input', label: t('appStyleInput') },
                { value: 'output', label: t('appStyleOutput') },
                { value: 'calculation', label: t('appStyleCalculation') },
                { value: 'warning-text', label: t('appStyleWarningText') },
                { value: 'title', label: t('appTitle') },
                { value: 'heading-1', label: t('appStyleHeading1') },
                { value: 'heading-2', label: t('appStyleHeading2') },
                { value: 'total', label: t('appStyleTotal') },
                { value: 'accent1-20', label: t('appStyleAccent120') },
                { value: 'accent1-40', label: t('appStyleAccent140') },
                { value: 'accent1', label: t('appStyleAccent1') },
              ]}
              onPick={(value) => onCommand(`cell-style:${value}`)}
            />
          </div>
        </div>
      </RibbonGroup>
      <RibbonGroup label={t('appGroupCells')} icon="merge-cells" className="ribbon-group-cells">
        <div className="ribbon-rows">
          <button
            className="styles-row as-button"
            data-tip={t('appFormatCells')}
            data-tip-kbd={platformShortcuts('⌘1')}
            onClick={() => onCommand('format-cells')}
          >
            <ToolSymbol symbol="palette" />
            {t('appFormatCells')}
            <CaretIcon />
          </button>
          <div className="inline-tools cell-tools">
            <button
              data-tip={t('appInsertRow')}
              aria-label={t('appInsertRow')}
              onClick={() => onCommand('insert-row-here')}
            >
              <ToolSymbol symbol="⤒" />
            </button>
            <button
              data-tip={t('appDeleteRow')}
              aria-label={t('appDeleteRow')}
              onClick={() => onCommand('delete-row-here')}
            >
              <ToolSymbol symbol="⤓" />
            </button>
            <button
              data-tip={t('appInsertCol')}
              aria-label={t('appInsertCol')}
              onClick={() => onCommand('insert-col-here')}
            >
              <ToolSymbol symbol="⇤" />
            </button>
            <button
              data-tip={t('appDeleteCol')}
              aria-label={t('appDeleteCol')}
              onClick={() => onCommand('delete-col-here')}
            >
              <ToolSymbol symbol="⇥" />
            </button>
            <button
              data-tip={t('appInsertCells')}
              data-tip-kbd={platformShortcuts('⇧⌘=')}
              aria-label={t('appInsertCells')}
              onClick={() => onCommand('insert-cells')}
            >
              <ToolSymbol symbol="⊞" />
            </button>
            <button
              data-tip={t('appDeleteCells')}
              data-tip-kbd={platformShortcuts('⌘-')}
              aria-label={t('appDeleteCells')}
              onClick={() => onCommand('delete-cells')}
            >
              <ToolSymbol symbol="⊟" />
            </button>
            <MenuSelect
              className="select-like compact"
              label={t('appFormatMenu')}
              data-tip={t('appFormatMenu')}
              display={
                <>
                  <ToolSymbol symbol="⇳" /> {t('appFormatMenu')}
                </>
              }
              options={[
                { value: 'row-height-open', label: `${t('appRowHeight')}…` },
                { value: 'autofit-row-height', label: t('appAutoFitRowHeight') },
                { value: 'col-width-open', label: `${t('appColWidth')}…` },
                { value: 'autofit-col-width', label: t('appAutoFitColWidth') },
              ]}
              onPick={(value) => onCommand(value)}
            />
          </div>
        </div>
      </RibbonGroup>
      <RibbonGroup label={t('appGroupEditing')} icon="search" className="ribbon-group-editing">
        <div className="ribbon-rows">
          <div className="inline-tools">
            <MenuSelect
              className="select-like compact"
              label={t('appAutoSum')}
              data-tip={t('appAutoSumTitle')}
              display={
                <>
                  <ToolSymbol symbol="Σ" /> {t('appAutoSum')}
                </>
              }
              options={autoSumOptions(t)}
              onPick={(value) => onCommand(`autofn:${value}`)}
            />
            <MenuSelect
              className="select-like compact"
              label={t('appGroupSortFilter')}
              data-tip={t('appGroupSortFilter')}
              display={
                <>
                  <ToolSymbol symbol="⇅" /> {t('appGroupSortFilter')}
                </>
              }
              options={[
                { value: 'sort:asc', label: t('appSortAToZ') },
                { value: 'sort:desc', label: t('appSortZToA') },
                { value: 'sort-custom-open', label: t('appCustomSort') },
                { value: 'filter-toggle', label: t('appFilter') },
                { value: 'filter-clear', label: t('appClearFilterTitle') },
                { value: 'filter-reapply', label: t('appReapplyTitle') },
              ]}
              onPick={(value) => onCommand(value)}
            />
            <MenuSelect
              className="select-like compact"
              label={t('appFillMenu')}
              data-tip={t('appFillMenu')}
              display={
                <>
                  <ToolSymbol symbol="↓" /> {t('appFillMenu')}
                </>
              }
              options={[
                { value: 'fill-down', label: t('appFillDown') },
                { value: 'fill-right', label: t('appFillRight') },
                { value: 'fill-up', label: t('appFillUp') },
                { value: 'fill-left', label: t('appFillLeft') },
                { value: 'fill-series-open', label: t('appFillSeries') },
                { value: 'flash-fill', label: t('appFlashFill') },
              ]}
              onPick={(value) => onCommand(value)}
            />
          </div>
          <div className="inline-tools">
            <MenuSelect
              className="select-like compact"
              label={t('appClear')}
              data-tip={t('appClear')}
              display={
                <>
                  <ToolSymbol symbol="⌫" /> {t('appClear')}
                </>
              }
              options={[
                { value: 'all', label: t('appClearAll') },
                { value: 'formats', label: t('appClearFormats') },
                { value: 'contents', label: t('appClearContents') },
                { value: 'comments', label: t('appClearComments') },
                { value: 'hyperlinks', label: t('appClearHyperlinks') },
              ]}
              onPick={(value) => onCommand(`clear-${value}`)}
            />
            <button
              className="labeled"
              data-tip={t('appFindTitle')}
              onClick={() => onCommand('find')}
            >
              <ToolSymbol symbol="search" /> {t('appFind')}
            </button>
            <button
              className="labeled"
              data-tip={t('appReplace')}
              onClick={() => onCommand('replace')}
            >
              <ToolSymbol symbol="⇄" /> {t('appReplace')}
            </button>
            <button
              className="labeled"
              data-tip={`${t('appGoTo')} ${platformShortcuts('⌘G')}`}
              onClick={() => onCommand('goto-open')}
            >
              <ToolSymbol symbol="⌖" /> {t('appGoTo')}
            </button>
          </div>
        </div>
      </RibbonGroup>
    </RibbonDeck>
  )
}

function autoSumOptions(t: (key: StringKey) => string): { value: string; label: string }[] {
  return [
    { value: 'SUM', label: t('appFnSum') },
    { value: 'AVERAGE', label: t('appFnAverage') },
    { value: 'COUNT', label: t('appFnCountNumbers') },
    { value: 'MAX', label: t('appFnMax') },
    { value: 'MIN', label: t('appFnMin') },
  ]
}

const STAT_LABEL: Record<StatusBarFunc, StringKey> = {
  AVERAGE: 'appStatAverage',
  COUNTA: 'appStatCount',
  COUNT: 'appStatNumericalCount',
  MIN: 'appStatMin',
  MAX: 'appStatMax',
  SUM: 'appStatSum',
}

function StatusBarStatsMenu({
  at,
  enabled,
  onToggle,
  onClose,
}: {
  readonly at: { x: number; y: number }
  readonly enabled: readonly StatusBarFunc[]
  readonly onToggle: (func: StatusBarFunc) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  return (
    <ContextMenu
      x={at.x}
      y={at.y}
      keepFocus
      className="status-stats-menu"
      onClose={onClose}
      items={STATUS_BAR_FUNCS.map((func) => ({
        id: func,
        label: t(STAT_LABEL[func]),
        checked: enabled.includes(func),
        keepOpenOnSelect: true,
        onSelect: () => onToggle(func),
      }))}
    />
  )
}

function useEscapeClose(open: boolean, close: () => void): void {
  const closeRef = useRef(close)
  closeRef.current = close
  useEffect(() => {
    if (!open) return
    const onKey = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') closeRef.current()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [open])
}

function useRibbonList(open: boolean, setOpen: (next: boolean) => void, onOpen?: () => void) {
  const wrapRef = useRef<HTMLDivElement>(null)
  const initialKey = useRef('')
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))

  function move(key: string) {
    const options = Array.from(wrapRef.current?.querySelectorAll<HTMLButtonElement>('[role="option"]:enabled') ?? [])
    if (!options.length) return
    const current = options.findIndex(el => el === document.activeElement)
    const selected = options.findIndex(el => el.getAttribute('aria-selected') === 'true')
    const last = options.length - 1
    const delta = key === 'ArrowUp' ? -1 : 1
    const index = key === 'Home' ? 0 : key === 'End' ? last
      : current >= 0 ? (current + delta + options.length) % options.length
      : selected >= 0 ? selected : delta < 0 ? last : 0
    options[index]?.focus()
  }

  useLayoutEffect(() => {
    if (open && initialKey.current) move(initialKey.current)
    initialKey.current = ''
  }, [open])

  function onKeyDown(event: React.KeyboardEvent<HTMLDivElement>) {
    if (event.defaultPrevented || event.nativeEvent.isComposing || event.keyCode === 229) return
    const { key } = event
    const input = event.target instanceof HTMLInputElement
    if (key === 'Escape' && open && !input) {
      event.preventDefault()
      event.stopPropagation()
      setOpen(false)
      wrapRef.current?.querySelector<HTMLButtonElement>('[aria-haspopup="listbox"]')?.focus()
      return
    }
    if (key !== 'ArrowDown' && key !== 'ArrowUp' && !(open && !input && (key === 'Home' || key === 'End'))) return
    event.preventDefault()
    event.stopPropagation()
    if (open) move(key)
    else {
      initialKey.current = key
      onOpen?.()
      setOpen(true)
    }
  }

  return { ref: wrapRef, onKeyDown }
}

function MenuSelect({
  label,
  'data-tip': tip,
  className,
  cover = false,
  display,
  value = '',
  options,
  onPick,
}: {

  readonly label: string
  readonly 'data-tip'?: string

  readonly className?: string

  readonly cover?: boolean

  readonly display?: React.ReactNode

  readonly value?: string
  readonly options: readonly {
    value: string
    label: string
    icon?: React.ReactNode

    checked?: boolean
  }[]
  readonly onPick: (value: string) => void
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const menu = useRibbonList(open, setOpen)
  return (
    <div {...menu} className={`menu-select${cover ? ' menu-select-cover' : ''}`}>
      <button
        type="button"
        className={cover ? 'cover-select' : className}
        data-tip={tip}
        aria-label={label}
        aria-haspopup="listbox"
        aria-expanded={open}
        onClick={() => setOpen((v) => !v)}
      >
        {!cover && (
          <>
            <span className="menu-select-value">{display}</span>
            <CaretIcon />
          </>
        )}
      </button>
      {open && (
        <div className="menu-select-drop as-v2-menu" role="listbox" aria-label={label}>
          {options.map((option) => {
            const isSelected = (value !== '' && option.value === value) || option.checked === true
            return (
              <button
                type="button"
                key={option.value}
                role="option"
                aria-selected={isSelected}
                className={`as-v2-menu-item${value !== '' && option.value === value ? ' on' : ''}`}
                onClick={() => {
                  setOpen(false)
                  onPick(option.value)
                }}
              >
                <span className="as-v2-menu-item-main">
                  {option.icon && <span className="menu-option-icon">{option.icon}</span>}
                  <span className="as-v2-menu-item-label">{option.label}</span>
                </span>
                {(option.checked !== undefined || value !== '') && (
                  <span className="menu-option-check" aria-hidden="true">
                    {isSelected ? <V2Icon name="check" size={14} /> : null}
                  </span>
                )}
              </button>
            )
          })}
        </div>
      )}
    </div>
  )
}

const SHEET_SHAPE_GROUPS = SHAPE_GALLERY_GROUPS.filter(
  (g) => g.groupKey !== 'ribbonShapeGroupLines',
)

function ShapeGallerySelect({
  label,
  onPick,
}: {
  readonly label: string
  readonly onPick: (prst: string) => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const menu = useRibbonList(open, setOpen)
  return (
    <div {...menu} className="menu-select menu-select-cover">
      <button
        type="button"
        className="cover-select"
        aria-label={label}
        aria-haspopup="listbox"
        aria-expanded={open}
        onClick={() => setOpen((v) => !v)}
      />
      {open && (
        <div className="menu-select-drop rb-shape-gallery as-v2-menu" role="listbox" aria-label={label}>
          {SHEET_SHAPE_GROUPS.map((group) => (
            <div key={group.groupKey}>
              <div className="rb-drop-title">{t(group.groupKey as StringKey)}</div>
              <div className="rb-shape-grid">
                {group.shapes.map((s) => (
                  <button
                    type="button"
                    key={s.prst}
                    className="rb-shape-cell"
                    role="option"
                    aria-selected={false}
                    data-tip={t(s.labelKey as StringKey)}
                    aria-label={t(s.labelKey as StringKey)}
                    onClick={() => {
                      setOpen(false)
                      onPick(s.prst)
                    }}
                  >
                    <ShapePreview prst={s.prst} size={18} />
                  </button>
                ))}
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  )
}

function EditableMenuSelect({
  label,
  'data-tip': tip,
  className,
  value,
  options,
  onOpen,
  onPick,
  commit,
}: {
  readonly label: string
  readonly 'data-tip'?: string
  readonly className?: string
  readonly value: string
  readonly options: readonly { value: string; label: string; sep?: boolean }[]

  readonly onOpen?: () => void
  readonly onPick: (value: string) => void

  readonly commit: (text: string) => void
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const [draft, setDraftState] = useState<string | null>(null)

  const draftRef = useRef<string | null>(null)
  const setDraft = (next: string | null): void => {
    draftRef.current = next
    setDraftState(next)
  }
  const menu = useRibbonList(open, setOpen, onOpen)
  const commitDraft = (): void => {
    const text = draftRef.current?.trim()
    if (text && text !== value) commit(text)
    setDraft(null)
  }
  return (
    <div {...menu} className="menu-select">
      <span className={`${className ?? ''} menu-select-edit`} data-tip={tip}>
        <input
          value={draft ?? value}
          aria-label={label}
          onFocus={(event) => event.currentTarget.select()}
          onChange={(event) => setDraft(event.currentTarget.value)}
          onKeyDown={(event) => {
            if (event.nativeEvent.isComposing || event.keyCode === 229) return
            if (event.key === 'Enter') {
              event.currentTarget.blur()
            } else if (event.key === 'Escape') {
              setDraft(null)
              event.currentTarget.blur()
            }
          }}
          onBlur={(event) => {

            if (menu.ref.current?.contains(event.relatedTarget as Node)) return
            commitDraft()
          }}
        />
        <button
          type="button"
          className="menu-select-caret"
          data-tip={label}
          aria-label={label}
          aria-haspopup="listbox"
          aria-expanded={open}
          onClick={() => {
            if (!open) onOpen?.()
            setOpen(!open)
          }}
        >
          <CaretIcon />
        </button>
      </span>
      {open && (
        <div className="menu-select-drop as-v2-menu" role="listbox" aria-label={label}>
          {options.map((option) => {
            const isSelected = option.value === value
            return (
              <button
                type="button"
                key={option.value}
                role="option"
                aria-selected={isSelected}
                className={`as-v2-menu-item${isSelected ? ' on' : ''}${option.sep ? ' sep-above' : ''}`}
                onClick={() => {
                  setOpen(false)
                  setDraft(null)
                  onPick(option.value)
                }}
              >
                <span className="as-v2-menu-item-main">
                  <span className="as-v2-menu-item-label">{option.label}</span>
                </span>
                <span className="menu-option-check" aria-hidden="true">
                  {isSelected ? <V2Icon name="check" size={14} /> : null}
                </span>
              </button>
            )
          })}
        </div>
      )}
    </div>
  )
}

function NumberFormatSelect({
  pattern,
  onCommand,
}: {
  readonly pattern: string
  readonly onCommand: (command: string) => void
}): React.JSX.Element {
  const { t } = useI18n()
  const current = categoryOptionForPattern(pattern)
  const localized = (label: string): string => {
    const labelKey = NUMBER_FORMAT_LABEL[label]
    return labelKey ? t(labelKey) : label
  }
  return (
    <MenuSelect
      className="select-like"
      label={t('appCtxNumberFormat')}
      data-tip={pattern || t('dlgFcNumGeneral')}
      value={current}
      display={localized(current)}
      options={numberFormatCategories().map((category) => ({
        value: category.label,
        label: localized(category.label),
      }))}
      onPick={(value) => {
        const category = numberFormatCategories().find((candidate) => candidate.label === value)
        if (category) onCommand(`format:${category.pattern}`)
      }}
    />
  )
}

interface RibbonResponsiveGroup {
  readonly collapsed: boolean
  readonly available: boolean
  readonly onAction: () => void
}

const RibbonResponsiveContext = createContext<RibbonResponsiveGroup>({
  collapsed: false,
  available: true,
  onAction: () => {},
})

export function RibbonDeck({
  children,
  home = false,
}: {
  readonly children: React.ReactNode
  readonly home?: boolean
}): React.JSX.Element {
  const { t } = useI18n()
  const deckRef = useRef<HTMLDivElement>(null)
  const groupsRef = useRef<HTMLDivElement>(null)
  const [layout, setLayout] = useState<{ collapsed: number[]; all: boolean }>({
    collapsed: [],
    all: false,
  })
  const layoutRef = useRef(layout)
  layoutRef.current = layout
  const [allOpen, setAllOpen] = useState(false)
  useDismissablePopover(allOpen, () => setAllOpen(false), {
    inside: () => [deckRef.current],
    escape: true,
  })

  useLayoutEffect(() => {
    const deck = deckRef.current
    const host = groupsRef.current
    if (!deck || !host) return
    const measure = (width: number): void => {
      const sections = Array.from(host.children) as HTMLElement[]
      if (!sections.length) return

      // Only global overflow takes the groups out of normal flow.
      if (layoutRef.current.all) deck.classList.add('ribbon-deck-measuring')
      sections.forEach((section) => section.classList.remove('ribbon-group-collapsed'))
      const outerWidth = deck.offsetWidth
      const scale = outerWidth ? deck.getBoundingClientRect().width / outerWidth : 1
      const measuredWidth = (section: HTMLElement): number =>
        section.getBoundingClientRect().width / (scale || 1)
      const expandedWidths = sections.map(measuredWidth)
      const deckStyle = getComputedStyle(deck)
      const groupStyle = getComputedStyle(host)
      const available =
        width -
        parseFloat(deckStyle.paddingLeft) -
        parseFloat(deckStyle.paddingRight) -
        Math.max(2, sections.length / 2)
      const gap = parseFloat(groupStyle.columnGap) || 0
      let required =
        expandedWidths.reduce((sum, width) => sum + width, 0) + gap * (sections.length - 1)
      const collapsed: number[] = []
      if (required > available) {
        sections.forEach((section) => section.classList.add('ribbon-group-collapsed'))
        for (let index = sections.length - 1; index >= 0 && required > available; index -= 1) {
          const saved = expandedWidths[index]! - measuredWidth(sections[index]!)
          if (saved <= 0) continue
          required -= saved
          collapsed.push(index)
        }
        sections.forEach((section, index) =>
          section.classList.toggle('ribbon-group-collapsed', required > available || collapsed.includes(index)),
        )
      }
      deck.classList.remove('ribbon-deck-measuring')
      const all = required > available
      const next = {
        collapsed: all ? sections.map((_, index) => index) : collapsed.sort((a, b) => a - b),
        all,
      }
      const current = layoutRef.current
      if (current.all !== next.all || current.collapsed.join(',') !== next.collapsed.join(',')) {
        layoutRef.current = next
        setLayout(next)
      }
      if (current.all && !all) setAllOpen(false)
    }
    return observeRibbonLayout(deck, host, measure)
  }, [home])

  const groupStates = useMemo(() => {
    const common = { available: !layout.all || allOpen, onAction: () => setAllOpen(false) }
    return { folded: { ...common, collapsed: true }, expanded: { ...common, collapsed: false } }
  }, [layout.all, allOpen])

  const toolsLabel = t('appGroupTableTools')
  return (
    <div
      ref={deckRef}
      className={`ribbon${home ? ' ribbon-home' : ''}${layout.all ? ' ribbon-deck-global' : ''}${allOpen ? ' ribbon-deck-global-open' : ''}`}
      data-ribbon-body=""
    >
      <button
        type="button"
        className="ribbon-all-tools"
        data-testid="sheet-ribbon-all-tools"
        data-tip={toolsLabel}
        aria-label={toolsLabel}
        aria-haspopup="dialog"
        aria-expanded={allOpen}
        onClick={() => setAllOpen((open) => !open)}
      >
        <V2Icon name="grid" size={17} />
        <span>{toolsLabel}</span>
        <CaretIcon />
      </button>
      <div
        className="ribbon-groups"
        ref={groupsRef}
        role={layout.all && allOpen ? 'dialog' : undefined}
        aria-label={layout.all && allOpen ? toolsLabel : undefined}
      >
        {Children.toArray(children).map((child, index) => (
          <RibbonResponsiveContext.Provider
            key={index}
            value={layout.collapsed.includes(index) ? groupStates.folded : groupStates.expanded}
          >
            {child}
          </RibbonResponsiveContext.Provider>
        ))}
      </div>
    </div>
  )
}

export function RibbonGroup({
  label,
  className,
  icon = 'grid',
  children,
}: {
  readonly label: string
  readonly className?: string
  readonly icon?: V2IconName
  readonly children: React.ReactNode
}): React.JSX.Element {
  const { collapsed, available, onAction } = useContext(RibbonResponsiveContext)
  const [open, setOpen] = useState(false)
  const groupRef = useRef<HTMLElement>(null)
  const expanded = open && collapsed && available
  useDismissablePopover(expanded, () => setOpen(false), {
    inside: () => [groupRef.current],
  })
  useEscapeToClose(expanded, () => {
    setOpen(false)
    groupRef.current?.querySelector<HTMLButtonElement>('.ribbon-group-disclosure')?.focus({ preventScroll: true })
  })
  useEffect(() => {
    if (!collapsed || !available) setOpen(false)
  }, [collapsed, available])
  return (
    <section
      ref={groupRef}
      className={`ribbon-group${className ? ` ${className}` : ''}${collapsed ? ' ribbon-group-collapsed' : ''}${open && collapsed ? ' ribbon-group-is-open' : ''}`}
      aria-label={label}
    >
      <button
        type="button"
        className="ribbon-group-disclosure"
        data-tip={label}
        aria-label={label}
        aria-haspopup="dialog"
        aria-expanded={collapsed && open}
        onClick={() => setOpen((value) => !value)}
      >
        <V2Icon
          name={icon}
          size={24}
          className="ribbon-group-disclosure-icon"
          data-group-icon={icon}
        />
        <span className="ribbon-group-disclosure-label">
          <span>{label}</span>
          <CaretIcon />
        </span>
      </button>
      <div
        className="ribbon-group-content"
        role={collapsed && open ? 'dialog' : undefined}
        aria-label={collapsed && open ? label : undefined}
        onClick={(event) => {
          if (!collapsed) return
          const target = event.target as Element
          const button = target.closest('button')
          if (
            !button ||
            button.hasAttribute('aria-haspopup') ||
            target.closest('.sheets-color-pop')
          )
            return
          setOpen(false)
          onAction()
        }}
      >
        {children}
      </div>
      <span className="ribbon-group-label" aria-hidden="true">
        {label}
      </span>
    </section>
  )
}

function RibbonButton({
  label,
  detail,
  symbol,
  accent = false,
  menu = false,
  compact = false,
  large = false,
  active = false,
  disabled = false,
  onClick,
}: {
  readonly label: string
  readonly detail: string
  readonly symbol: string
  readonly accent?: boolean
  readonly menu?: boolean

  readonly compact?: boolean

  readonly large?: boolean

  readonly active?: boolean
  readonly disabled?: boolean
  readonly onClick: () => void
}): React.JSX.Element {
  return (
    <button
      className={`ribbon-tool as-button ${accent ? 'accent' : ''} ${compact ? 'compact-icon' : ''} ${large ? 'large' : ''} ${active ? 'active' : ''}`}
      onClick={onClick}
      disabled={disabled}
      data-tip={label}
      data-tip-detail={detail}
    >
      {large ? (

        <span className="tool-icon-row">
          <ToolSymbol symbol={symbol} />
          {menu && <CaretIcon />}
        </span>
      ) : (
        <ToolSymbol symbol={symbol} />
      )}
      <span>
        <strong>
          {label}
          {!large && menu && <CaretIcon />}
        </strong>
        <small>{detail}</small>
      </span>
    </button>
  )
}

function fillSeriesDefaultType(numberFormat: string | undefined): FillSeriesType {
  return numberFormat && numberFormatLabel(numberFormat) === 'Date' ? 'date' : 'linear'
}

function queryConnectionHost(source: string): string {
  try {
    return new URL(source).host
  } catch {
    return source
  }
}
