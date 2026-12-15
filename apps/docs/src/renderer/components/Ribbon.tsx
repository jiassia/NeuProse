import { memo, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import type { Lang } from '@neuprose/i18n'
import {
  ChevronDown as LucideChevronDown,
  ChevronUp as LucideChevronUp,
  PanelTopClose as LucidePanelTopClose,
  PanelTopOpen as LucidePanelTopOpen,
  Search as LucideSearch,
  Sparkles as LucideSparkles,
} from 'lucide-react'
import { DocsCommandPalette, type CommandPaletteItem } from './DocsCommandPalette'

export type ConvertFormat = 'pdf' | 'html' | 'md' | 'images'
import type {
  ChangeEvent,
  KeyboardEvent as ReactKeyboardEvent,
  MouseEvent as ReactMouseEvent,
  ReactNode,
} from 'react'
import type { ChainedCommands, Editor } from '@tiptap/core'
import { NodeSelection, type Command } from '@tiptap/pm/state'
import { closeHistory } from '@tiptap/pm/history'
import type { Mark, Node as PMNode, ResolvedPos } from '@tiptap/pm/model'
import {
  addColumnAfter,
  addColumnBefore,
  addRowAfter,
  addRowBefore,
  deleteRow,
  deleteTable,
  mergeCells,
  selectedRect,
  setCellAttr,
} from '@tiptap/pm/tables'
import type {
  Block,
  CustomNumberingLevel,
  DocDefaults,
  HeaderFooter,
  HfImage,
  Run,
  SectionSettings,
  SourceInfo,
  StyleInfo,
  TableAutoFitMode,
  TableLook,
  TextboxDisplay,
  TextboxParaDisplay,
  ThemeColors,
  ThemeFonts,
  PictureWatermarkSpec,
  Watermark,
  WatermarkSpec,
} from '@neuprose/docx-engine'
import {
  Dropdown,
  isSymbolFontFamily,
  useDismissablePopover,
  useEscapeToClose,
  AdaptiveRibbonBody,
  RibbonTabsOverflow,
  useAdaptiveRibbonTabs,
  useRibbonCollapse,
  useScrollWindow,
  V2Icon,
} from '@neuprose/ui'
import { HIGHLIGHT_CSS } from '../editor/extensions'
import { applyCase, type CaseMode } from '../editor/case-transform'
import { isRtlUiLang, setParagraphDirection, setSelectionAlign } from '../editor/direction'
import {
  bringForward,
  bringToFront,
  sendBackward,
  sendToBack,
  setFloatingWrap,
} from '../editor/floating-z-order'
import { selectedBoxIndex } from '../editor/selected-box'
import { setInactiveSelectionShown } from '../editor/inactive-selection'
import { stepParagraphIndent } from '../editor/indent'
import { pasteFromClipboard } from '../editor/paste-actions'
import type { PasteMode } from '../editor/paste-options'
import { formatNumber } from '../editor/numbering'
import { getActiveSubEditor } from '../editor/active-editor'
import { wordUnitAt } from '../editor/word-range'
import {
  BULLET_LIBRARY,
  MULTILEVEL_LIBRARY,
  NUMBER_LIBRARY,
  bulletPresetLevels,
  numberPresetLevels,
  previewLevelText,
  rememberListPreset,
  type ListPresetKind,
} from '../list-presets'
import type { ListDialogKind } from './ListDialogs'
import type { InkTool } from '../editor/ink'
import type { InkPreset } from '../editor/ink-presets'
import type { RibbonFormatState } from './ribbon-format-state'
import { distributeSelectedColumns, setSelectedColumnWidth } from '../editor/table-sizing'
import {
  deleteTableColumn,
  distributeRowsEvenly,
  enterSelectedTable,
  inTableOrSelected,
  selectTablePart,
  tableCellsSelection,
  setCellAlignment,
  setCellTextDirection,
  splitTableAtSelection,
  type CellHAlign,
  type CellTextDirection,
  type CellVAlign,
  type TableSelectKind,
} from '../editor/table-ops'
import { TABLE_AUTO_FIT_OPTIONS, type TablePropertiesTab } from './TablePropertiesDialog'
import type { TableDialogKind } from './TableDialogs'
import {
  IconCellAlign,
  IconCellMargins,
  IconDeleteCells,
  IconDistributeColumns,
  IconDistributeRows,
  IconGridlines,
  IconInsertCells,
  IconSelectCells,
  IconSplitTable,
  IconTextDirection,
} from './table-icons'
import {
  TABLE_BORDER_MENU,
  setSelectionBorders,
  type TableBorderMode,
} from '../editor/table-borders'
import {
  applyTablePreset,
  repeatHeaderState,
  setTableAutoFit,
  setTableLookOption,
  toggleRepeatHeaderRows,
} from '../editor/table-properties'
import { useI18n, type StringKey, type TFunc } from '../i18n/locale'
import type { MergeDataSource } from '../../shared/ipc'
import type { MailMergeRequest, MailMergeResponse } from '../mail-merge/output'
import { pxToTwips, twipsToPx } from '../units'
import { LengthInput } from './LengthInput'
import {
  FALLBACK_STYLES,
  activeStyleKey as activeStyleKeyOf,
  collectUsedStyleIds,
  quickStyleEntries,
  styleKeyOf,
  styleLabel,
  stylePreviewCss,
} from '../style-gallery'
import { RibbonColorPalette } from './ribbon-color-palette'
import { HeaderFooterTab, type HfAction, type HfEditingInfo } from './ribbon-hf-tab'
import { PasteSpecialDialog } from './PasteSpecialDialog'
import { fontFamiliesFor, isEastAsianFontName, systemFamiliesBesidesCandidates } from '../font-list'
import {
  fontSizeLabel,
  fontSizeOptions,
  parseFontSize,
  stepFontSize as stepSizeInList,
} from '../font-sizes'
import { useSystemFontFamilies } from '../system-fonts'
import { cssFontFamily } from '../line-metrics'
import type { RevisionFilter, RevisionScope } from '../editor/revision-filters'
import {
  DesignTab,
  DrawTab,
  imageSizeOf,
  InsertTab,
  LayoutTab,
  MailingsTab,
  ReferencesTab,
  ReviewTab,
  ViewTab,
  type BalloonMode,
  type RevisionDisplayMode,
  type ViewMode,
  applyGalleryStyle,
  clearAllFormatting,
  setParaAttrs,
  toggleParaSpace as toggleParaSpaceImpl,
} from './ribbon-tabs'
import type { CommentsMode } from './comments-mode'
import { WRAP_OPTIONS } from './ContextMenu'
import { CropDialog, CutoutDialog } from './PictureDialogs'
import {
  IconAlignCenter,
  IconAlignJustify,
  IconAlignLeft,
  IconAlignRight,
  IconAutoFit,
  IconBorderAll,
  IconBorderBottom,
  IconBorderDiagonalDown,
  IconBorderDiagonalUp,
  IconBorderInner,
  IconBorderInsideH,
  IconBorderInsideV,
  IconBorderLeft,
  IconBorderNone,
  IconBorderOuter,
  IconBorderRight,
  IconBorderTop,
  IconBullets,
  IconCaret,
  IconConvert,
  IconColDelete,
  IconColInsertLeft,
  IconColInsertRight,
  IconMultilevel,
  IconClearFormat,
  IconCopy,
  IconCut,
  IconFormatPainter,
  IconGrowFont,
  IconHighlight,
  IconIndentDec,
  IconIndentInc,
  IconCrop,
  IconDirLtr,
  IconDirRtl,
  IconLineSpacing,
  IconMergeCells,
  IconNumbered,
  IconPaste,
  IconPasteMerge,
  IconPasteSource,
  IconPasteText,
  IconPilcrow,
  IconFlipH,
  IconFlipV,
  IconRemoveBg,
  IconReplacePicture,
  IconRotateLeft,
  IconRotateRight,
  IconRowDelete,
  IconRowInsertAbove,
  IconRowInsertBelow,
  IconShading,
  IconChangeCase,
  IconFontColorA,
  IconShrinkFont,
  IconSplitCells,
  IconSubscript,
  IconSuperscript,
  IconTableDelete,
  IconRepeatHeader,
  IconTableProperties,
  IconReplace,
  IconSearch,
  IconStyles,
  IconStylesPane,
  IconSelectAll,
  IconBringForward,
  IconBringToFront,
  IconSendBackward,
  IconSendToBack,
  IconComments,
} from './icons'
interface RibbonProps {
  wordTemplateSlotRef?: React.Ref<HTMLDivElement>

  actionsRef?: React.MutableRefObject<{
    stepFontSize?: (dir: 1 | -1) => void
    nudgeFontSize?: (dir: 1 | -1) => void
  }>

  quickActions?: React.ReactNode

  trailingActions?: React.ReactNode
  editor: Editor

  formatState: RibbonFormatState
  hasDoc: boolean
  blocks: Block[]

  allocateNumId?: (kind: 'bullet' | 'ordered') => string | null

  createListDef?: (levels: CustomNumberingLevel[]) => string | null

  onListDialog?: (kind: ListDialogKind) => void

  documentListPresets?: Record<ListPresetKind, CustomNumberingLevel[][]>

  recentListPresets?: Record<ListPresetKind, CustomNumberingLevel[][]>

  styles?: Map<string, StyleInfo>

  docDefaults?: DocDefaults

  onParagraphDialog?: () => void

  onPasteDefaults?: () => void

  onTableDialog?: (kind: TableDialogKind, tab?: TablePropertiesTab) => void

  tableGridlines?: boolean
  onToggleTableGridlines?: () => void

  onFind?: () => void
  onReplace?: () => void
  onOpen: () => void
  onSave: () => void
  onSaveAs: () => void
  onConvert: (format: ConvertFormat) => void

  onNameWithAi: () => void
  showAi: boolean
  onToggleAi: () => void
  section: SectionSettings | null
  onSection: (next: SectionSettings) => void

  activeSection: number | null
  onInsertSectionBreak: (type: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage') => void

  onPageBorderAll: (props: SectionSettings['pageBorderProps'] | null) => void

  onPaperSizeAll: (
    portraitW: number,
    portraitH: number,
    orientation: SectionSettings['orientation'],
  ) => void
  mirrorMargins: boolean
  onMirrorMargins: (on: boolean) => void
  pageColor: string | null
  onPageColor: (hex: string | null) => void

  watermark: string | null
  watermarkStyle: Omit<WatermarkSpec, 'text'> | null
  watermarkPicture: PictureWatermarkSpec | null
  watermarkDocImage: HfImage | null
  onWatermark: (spec: Watermark | null) => void
  themeFonts: ThemeFonts | null
  onThemeFonts: (fonts: ThemeFonts) => void
  themeColors: ThemeColors | null
  onThemeColors: (colors: ThemeColors) => void

  inkTool: InkTool
  onInkTool: (tool: InkTool) => void
  inkPresets: InkPreset[]
  inkActiveId: string
  onInkPresets: (presets: InkPreset[]) => void
  onInkActivate: (id: string) => void
  inkCount: number
  onInkClearAll: () => void

  onInsertNote: (kind: 'footnote' | 'endnote') => void
  sources: SourceInfo[]

  zoteroNoteFields?: boolean
  onAddSource: (source: SourceInfo) => void

  headingPages?: () => number[] | null
  zoom: number
  onZoom: (zoom: number) => void

  onZoomFit: (mode: 'width' | 'page' | 'multi') => void
  onZoomDialog: () => void
  darkPage: boolean
  onDarkPage: (v: boolean) => void
  onAiPreset: (instruction: string) => void

  tabRequest?: { tab: string; nonce: number } | null
  header: HeaderFooter | null
  onHeader: (next: HeaderFooter) => void
  onPageNumFormat: () => void
  onInsertField: (instr: string) => void
  footer: HeaderFooter | null
  onFooter: (next: HeaderFooter) => void

  hfEditing: HfEditingInfo | null
  onHfAction: (action: HfAction) => void

  onHfEdit: (kind: 'header' | 'footer') => void
  showMarks: boolean
  onShowMarks: (v: boolean) => void
  showRuler: boolean
  onShowRuler: (v: boolean) => void
  showNav: boolean
  onShowNav: (v: boolean) => void

  showStylesPane?: boolean
  onShowStylesPane?: (v: boolean) => void
  commentCount: number

  openCommentCount: number
  resolvedCommentCount: number
  onShowComments: () => void

  showComments: boolean
  onToggleComments: () => void
  commentsMode: CommentsMode
  onCommentsMode: (mode: CommentsMode) => void

  canComment: boolean
  onNewComment: () => void
  commentAtCaret: boolean
  onDeleteComment: () => void
  onDeleteAllComments: (resolvedOnly: boolean) => void
  onGotoComment: (dir: 1 | -1) => void
  trackChanges: boolean
  onTrackChanges: (on: boolean) => void

  spellcheck: boolean
  onSpellcheck: (on: boolean) => void
  revisionDisplay: RevisionDisplayMode
  onRevisionDisplay: (mode: RevisionDisplayMode) => void
  balloonMode: BalloonMode
  onBalloonMode: (mode: BalloonMode) => void
  onTrackChangesOptions: () => void
  revisionCount: number
  onAcceptRevision: (scope: RevisionScope) => void
  onRejectRevision: (scope: RevisionScope) => void
  onGotoRevision: (dir: 1 | -1) => void
  revisionFilter: RevisionFilter
  onRevisionFilter: (filter: RevisionFilter) => void
  revisionAuthors: string[]
  showReviewPane: boolean
  onToggleReviewPane: () => void
  isProtected: boolean

  commentsAllowed: boolean

  trackChangesForced: boolean

  protectActive: boolean
  onProtectDoc: () => void
  onCompare: () => void

  mergeSource: MergeDataSource | null

  onPickMergeDataSource: () => void

  onMergeMailings: (request: MailMergeRequest) => Promise<MailMergeResponse>

  filePath: string | null
  viewMode: ViewMode
  onViewMode: (mode: ViewMode) => void
  readMode: boolean
  onReadMode: (v: boolean) => void
  showGrid: boolean
  onShowGrid: (v: boolean) => void
  splitView: boolean
  onSplitView: (v: boolean) => void
  onPagePreview: () => void
}

export interface PainterFormat {
  marks: Array<{ type: string; attrs: Record<string, unknown> }>

  block: { type: string; attrs: Record<string, unknown> } | null
}

interface PainterState extends PainterFormat {

  locked: boolean
}

const PAINTER_MARK_TYPES = ['bold', 'italic', 'underline', 'strike', 'docTextStyle']

const PAINTER_PARA_KEYS = [
  'styleId',
  'align',
  'lineSpacing',
  'lineRule',
  'lineRawTwips',
  'snapToGrid',
  'indentLeft',
  'indentRight',
  'indentFirstLine',
  'spaceBefore',
  'spaceAfter',
  'pageBreakBefore',
  'bidi',
  'autoSpace',
  'shadingFill',
  'emptyRunSize',
  'borders',
  'borderLines',
  'tabStops',
]

const PAINTER_BLOCK_EXTRA: Record<string, string[]> = {
  docParagraph: [],
  docHeading: ['level'],
  docListItem: ['kind', 'numId', 'ilvl'],
}

function painterWordRangeAt($pos: ResolvedPos): { from: number; to: number } | null {
  const para = $pos.parent
  if (!para.isTextblock) return null
  const text = para.textBetween(0, para.content.size, '\0', '\0')
  const base = $pos.start()
  const span = wordUnitAt(text, $pos.parentOffset)

  if (!span) return { from: base + $pos.parentOffset, to: base + $pos.parentOffset }
  return { from: base + span.start, to: base + span.end }
}

export function applyPainterFormat(
  editor: Editor,
  fmt: PainterFormat,
  from: number,
  to: number,
  caretAfter: number | null,
): void {

  let c = editor
    .chain()
    .focus()
    .command(({ tr }) => {
      closeHistory(tr)
      return true
    })
    .setTextSelection({ from, to })
  if (to > from) {

    for (const t of PAINTER_MARK_TYPES) c = c.unsetMark(t)
    for (const m of fmt.marks) c = c.setMark(m.type, m.attrs)
  }
  c = c.command(({ tr }) => {
    const block = fmt.block
    if (!block) return true
    const type = editor.schema.nodes[block.type]
    if (!type) return true
    const sel = tr.selection
    const jobs: Array<{ pos: number; attrs: Record<string, unknown> }> = []
    tr.doc.nodesBetween(sel.from, sel.to, (node, pos) => {
      if (!(node.type.name in PAINTER_BLOCK_EXTRA)) return true

      jobs.push({ pos, attrs: { ...node.attrs, ...block.attrs } })
      return false
    })
    for (const job of jobs) tr.setNodeMarkup(job.pos, type, job.attrs)
    return true
  })
  if (caretAfter != null) c = c.setTextSelection(caretAfter)
  c.run()
}

const IS_MAC = navigator.platform.toLowerCase().includes('mac')

const WIDTH_CASE_LANGS = new Set<Lang>(['zh', 'zh-TW'])

const IN_TAB = new URLSearchParams(window.location.search).get('mode') === 'tab'

const TABS = (
  IS_MAC
    ? ['home', 'insert', 'page', 'scholar', 'review', 'view']
    : ['file', 'home', 'insert', 'page', 'scholar', 'review', 'view']
) as readonly string[]

const AGY_TAB_META: Record<string, { zh: string; en: string }> = {
  home: { zh: '写作', en: 'Compose' },
  insert: { zh: '插入', en: 'Insert' },
  page: { zh: '版面', en: 'Page' },
  scholar: { zh: '文献', en: 'Scholar' },
  review: { zh: '审校', en: 'Review' },
  view: { zh: '视窗', en: 'View' },
}

const LEGACY_TAB_MAP: Record<string, (typeof TABS)[number]> = {
  home: 'home',
  insert: 'insert',
  design: 'page',
  layout: 'page',
  page: 'page',
  references: 'scholar',
  mailings: 'scholar',
  scholar: 'scholar',
  draw: 'review',
  review: 'review',
  view: 'view',
}
const TABLE_TABS = ['tableDesign', 'tableLayout'] as const

const BORDER_STYLE_OPTIONS = [
  { value: 'single', label: '\u2500\u2500\u2500\u2500\u2500' },
  { value: 'thick', label: '\u2501\u2501\u2501\u2501\u2501' },
  { value: 'double', label: '\u2550\u2550\u2550\u2550\u2550' },
  { value: 'triple', label: '\u2261\u2261\u2261\u2261\u2261' },
  { value: 'dotted', label: '\u2504\u2504\u2504\u2504\u2504' },
  { value: 'dashed', label: '\u254c\u254c\u254c\u254c\u254c' },
  { value: 'dotDash', label: '\u2500\u00b7\u2500\u00b7\u2500' },
  { value: 'dotDotDash', label: '\u2500\u00b7\u00b7\u2500\u00b7\u00b7' },
] as const

const TABLE_BORDER_ITEMS: Record<
  TableBorderMode,
  { label: StringKey; Icon: (props: { size?: number }) => ReactNode }
> = {
  bottom: { label: 'ribbonBorderBottom', Icon: IconBorderBottom },
  top: { label: 'ribbonBorderTop', Icon: IconBorderTop },
  left: { label: 'ribbonBorderLeft', Icon: IconBorderLeft },
  right: { label: 'ribbonBorderRight', Icon: IconBorderRight },
  none: { label: 'ribbonNoBorders', Icon: IconBorderNone },
  all: { label: 'ribbonAllBorders', Icon: IconBorderAll },
  outer: { label: 'ribbonOuterBorders', Icon: IconBorderOuter },
  inner: { label: 'ribbonInnerBorders', Icon: IconBorderInner },
  insideH: { label: 'ribbonTableInsideHBorders', Icon: IconBorderInsideH },
  insideV: { label: 'ribbonTableInsideVBorders', Icon: IconBorderInsideV },
  tl2br: { label: 'ribbonTableDiagonalDownBorders', Icon: IconBorderDiagonalDown },
  tr2bl: { label: 'ribbonTableDiagonalUpBorders', Icon: IconBorderDiagonalUp },
}

const TABLE_SELECT_ITEMS: Array<[TableSelectKind, StringKey]> = [
  ['cell', 'ribbonSelectCell'],
  ['column', 'ribbonSelectColumn'],
  ['row', 'ribbonSelectRow'],
  ['table', 'ribbonSelectTable'],
]

const CELL_ALIGN_GRID: Array<[CellVAlign, CellHAlign, StringKey]> = [
  ['top', 'left', 'ribbonAlignTopLeft'],
  ['top', 'center', 'ribbonAlignTopCenter'],
  ['top', 'right', 'ribbonAlignTopRight'],
  ['center', 'left', 'ribbonAlignMiddleLeft'],
  ['center', 'center', 'ribbonAlignMiddleCenter'],
  ['center', 'right', 'ribbonAlignMiddleRight'],
  ['bottom', 'left', 'ribbonAlignBottomLeft'],
  ['bottom', 'center', 'ribbonAlignBottomCenter'],
  ['bottom', 'right', 'ribbonAlignBottomRight'],
]

const CELL_TEXT_DIRECTIONS: Array<[CellTextDirection, StringKey]> = [
  ['lrTb', 'ribbonTextDirectionHorizontal'],
  ['tbRl', 'ribbonTextDirectionRotate90'],
  ['btLr', 'ribbonTextDirectionRotate270'],
]
const IMAGE_TABS = ['pictureFormat'] as const
const SHAPE_TABS = ['shapeFormat'] as const

const ARRANGE_ORDER_ITEMS: Array<
  [StringKey, (props: { size?: number }) => ReactNode, (editor: Editor) => void]
> = [
  ['appBringToFront', IconBringToFront, bringToFront],
  ['appBringForward', IconBringForward, bringForward],
  ['appSendBackward', IconSendBackward, sendBackward],
  ['appSendToBack', IconSendToBack, sendToBack],
]

const SHAPE_OUTLINE_WEIGHTS_PT = [
  '0.25',
  '0.5',
  '0.75',
  '1',
  '1.5',
  '2.25',
  '3',
  '4.5',
  '6',
] as const
const PX_PER_PT = 4 / 3

const outlineWidthPxOf = (pt: number): number => Math.round(pt * PX_PER_PT * 100) / 100

const outlineWidthPtOf = (px: number): number => Math.round((px / PX_PER_PT) * 100) / 100

const outlineWeightOptionOf = (px: number | null): string | null => {
  if (px == null) return null
  const pt = outlineWidthPtOf(px)
  return SHAPE_OUTLINE_WEIGHTS_PT.find((weight) => Number(weight) === pt) ?? null
}

function outlineWeightValueOf(px: number | null, tr: TFunc): string {
  if (px == null) return tr('ribbonShapeOutlineWeight')
  return outlineWeightOptionOf(px) ?? tr('ribbonPtValue', { n: String(outlineWidthPtOf(px)) })
}
const HF_TABS = ['headerFooter'] as const
type RibbonTab =
  | (typeof TABS)[number]
  | (typeof TABLE_TABS)[number]
  | (typeof IMAGE_TABS)[number]
  | (typeof SHAPE_TABS)[number]
  | (typeof HF_TABS)[number]

const TABLE_PRESETS = [
  {
    label: 'ribbonTablePresetGrid',
    headerFill: null,
    band1Fill: null,
    band2Fill: null,
    borderColor: '808080',
  },
  {
    label: 'ribbonTablePresetBlueHeader',
    headerFill: 'D9EAF7',
    band1Fill: null,
    band2Fill: null,
    borderColor: '5B9BD5',
  },
  {
    label: 'ribbonTablePresetBlueBanded',
    headerFill: 'BDD7EE',
    band1Fill: 'DDEBF7',
    band2Fill: 'FFFFFF',
    borderColor: '9DC3E6',
  },
  {
    label: 'ribbonTablePresetGrayBanded',
    headerFill: 'D9E1F2',
    band1Fill: 'E7E6E6',
    band2Fill: 'FFFFFF',
    borderColor: 'A5A5A5',
  },
  {
    label: 'ribbonTablePresetGreenHeader',
    headerFill: 'E2F0D9',
    band1Fill: null,
    band2Fill: null,
    borderColor: '70AD47',
  },
] as const satisfies ReadonlyArray<{
  label: StringKey
  headerFill: string | null
  band1Fill: string | null
  band2Fill: string | null
  borderColor: string
}>

const TAB_LABEL_KEYS: Record<string, StringKey> = {
  file: 'ribbonTabFile',
  home: 'ribbonTabHome',
  insert: 'ribbonTabInsert',
  draw: 'ribbonTabDraw',
  design: 'ribbonTabDesign',
  layout: 'ribbonTabLayout',
  references: 'ribbonTabReferences',
  mailings: 'ribbonTabMailings',
  review: 'ribbonTabReview',
  view: 'ribbonTabView',
  tableDesign: 'ribbonTabTableDesign',
  tableLayout: 'ribbonTabTableLayout',
  pictureFormat: 'ribbonTabPictureFormat',
  shapeFormat: 'ribbonTabShapeFormat',
  headerFooter: 'ribbonTabHeaderFooter',
}

export const PICTURE_TWIPS_MIN = 14
export const PICTURE_TWIPS_MAX = 31680
export const clampPictureTwips = (twips: number) =>
  Math.min(PICTURE_TWIPS_MAX, Math.max(PICTURE_TWIPS_MIN, twips))

export type DocMode = 'editing' | 'reviewing' | 'viewing'
export const docModeOf = (readMode: boolean, trackChanges: boolean): DocMode =>
  readMode ? 'viewing' : trackChanges ? 'reviewing' : 'editing'

const DOC_MODE_KEYS = {
  editing: 'ribbonModeEditing',
  reviewing: 'ribbonModeReviewing',
  viewing: 'ribbonModeViewing',
} as const

const NOOP_CHAIN = new Proxy(
  {},
  { get: (_t, prop) => (prop === 'run' ? () => false : () => NOOP_CHAIN) },
) as ChainedCommands

const FONT_STEP_COALESCE_MS = 300

const HIGHLIGHTS = [
  'yellow',
  'green',
  'cyan',
  'magenta',
  'blue',
  'red',
  'darkBlue',
  'darkCyan',
  'darkGreen',
  'darkMagenta',
  'darkRed',
  'darkYellow',
  'darkGray',
  'lightGray',
  'black',
]

const LINE_SPACINGS = [1, 1.15, 1.5, 2, 2.5, 3]

export { numberPresetLevels } from '../list-presets'

function findNumIdOfKind(blocks: Block[], kind: 'bullet' | 'ordered'): string | null {
  for (const b of blocks) {
    if (b.type === 'listItem' && b.list?.kind === kind) return b.list.numId
  }
  return null
}

function keepDocumentFocus(e: ReactMouseEvent<HTMLDivElement>) {
  const target = e.target as HTMLElement
  if (target.closest('input, select, textarea, [contenteditable="true"], .gs-dd, .np-rg-trigger')) return
  if (target.closest('button')) e.preventDefault()
}

function RibbonInner({
  wordTemplateSlotRef,
  actionsRef,
  quickActions,
  trailingActions,
  editor,
  formatState: fs,
  hasDoc,
  blocks,
  allocateNumId,
  createListDef,
  onListDialog,
  documentListPresets,
  recentListPresets,
  onParagraphDialog,
  onPasteDefaults,
  onTableDialog,
  tableGridlines,
  onToggleTableGridlines,
  onFind,
  onReplace,
  styles,
  docDefaults,
  onOpen,
  onSave,
  onSaveAs,
  onConvert,
  onNameWithAi,
  showAi,
  onToggleAi,
  section,
  onSection,
  activeSection,
  onInsertSectionBreak,
  onPageBorderAll,
  onPaperSizeAll,
  mirrorMargins,
  onMirrorMargins,
  pageColor,
  onPageColor,
  watermark,
  watermarkStyle,
  watermarkPicture,
  watermarkDocImage,
  onWatermark,
  themeFonts,
  onThemeFonts,
  onThemeColors,
  inkTool,
  onInkTool,
  inkPresets,
  inkActiveId,
  onInkPresets,
  onInkActivate,
  inkCount,
  onInkClearAll,
  onInsertNote,
  sources,
  zoteroNoteFields,
  onAddSource,
  headingPages,
  zoom,
  onZoom,
  onZoomFit,
  onZoomDialog,
  darkPage,
  onDarkPage,
  onAiPreset,
  tabRequest,
  header,
  onHeader,
  onPageNumFormat,
  onInsertField,
  mergeSource,
  onPickMergeDataSource,
  onMergeMailings,
  footer,
  onFooter,
  hfEditing,
  onHfAction,
  onHfEdit,
  showMarks,
  onShowMarks,
  showRuler,
  onShowRuler,
  showNav,
  onShowNav,
  showStylesPane,
  onShowStylesPane,
  commentCount,
  openCommentCount,
  resolvedCommentCount,
  onShowComments,
  showComments,
  onToggleComments,
  commentsMode,
  onCommentsMode,
  canComment,
  onNewComment,
  commentAtCaret,
  onDeleteComment,
  onDeleteAllComments,
  onGotoComment,
  trackChanges,
  onTrackChanges,
  spellcheck,
  onSpellcheck,
  revisionDisplay,
  onRevisionDisplay,
  balloonMode,
  onBalloonMode,
  onTrackChangesOptions,
  revisionCount,
  onAcceptRevision,
  onRejectRevision,
  onGotoRevision,
  revisionFilter,
  onRevisionFilter,
  revisionAuthors,
  showReviewPane,
  onToggleReviewPane,
  isProtected,
  commentsAllowed,
  trackChangesForced,
  protectActive,
  onProtectDoc,
  onCompare,
  filePath,
  viewMode,
  onViewMode,
  readMode,
  onReadMode,
  showGrid,
  onShowGrid,
  splitView,
  onSplitView,
  onPagePreview,
}: RibbonProps) {
  const { t, lang } = useI18n()
  const isZh = lang === 'zh' || lang === 'zh-TW'
  const commandSearchTip = isZh ? '快速命令面板 (Ctrl+Shift+P)' : 'Command Palette (Ctrl+Shift+P)'
  const commandSearchLabel = isZh ? '命令' : 'Commands'
  const collapse = useRibbonCollapse('aidocs.ribbonCollapsed', {
    collapse: t('ribbonCollapse'),
    expand: t('ribbonExpand'),
    compact: t('ribbonCompact'),
    expandFull: t('ribbonExpand'),
  })
  const [cmdOpen, setCmdOpen] = useState(false)
  const [tab, setTab] = useState<RibbonTab>('home')
  const barRef = useRef<HTMLDivElement>(null)
  const hiddenTabs = useAdaptiveRibbonTabs(barRef, tab)
  const moreLabel = isZh ? '更多' : 'More'
  const [dropdown, setDropdown] = useState<string | null>(null)
  const fileButtonRef = useRef<HTMLButtonElement>(null)
  const fileMenuRef = useRef<HTMLDivElement>(null)

  const [penColor, setPenColor] = useState<string | null>('FF0000')
  const [penHighlight, setPenHighlight] = useState('yellow')
  const [painter, setPainter] = useState<PainterState | null>(null)

  const formatClipRef = useRef<PainterFormat | null>(null)

  const painterPressRef = useRef<boolean[]>([])
  const fontStepRef = useRef<{
    pending: number | null
    applied: number | null
    timer: number | null

    anchor: number
    head: number
    doc: PMNode | null
  }>({ pending: null, applied: null, timer: null, anchor: -1, head: -1, doc: null })

  const [fontDraft, setFontDraft] = useState<string | null>(null)
  const [fontHighlight, setFontHighlight] = useState<string | null>(null)
  const [sizeDraft, setSizeDraft] = useState<string | null>(null)
  const fontInputRef = useRef<HTMLInputElement>(null)
  const fontCompletionRef = useRef<[number, number] | null>(null)

  const comboPressRef = useRef(false)
  const lastRegularTab = useRef<(typeof TABS)[number]>('home')
  const wasInTable = useRef(false)
  const wasInImage = useRef(false)
  const wasInHf = useRef(false)

  const [pictureDialog, setPictureDialog] = useState<'cutout' | 'crop' | null>(null)

  const [lockAspect, setLockAspect] = useState(true)
  useEffect(() => setLockAspect(true), [fs.imageKey])

  useEffect(() => {
    if (!tabRequest) return
    const mapped = LEGACY_TAB_MAP[tabRequest.tab]
    if (mapped && (TABS as readonly string[]).includes(mapped)) {
      lastRegularTab.current = mapped
      setTab(mapped)
      collapse.onTabPress(false)
      setDropdown(null)
    } else if (tabRequest.tab === 'tableDesign') {
      setTab('tableDesign')
      collapse.onTabPress(false)
      setDropdown(null)
    }
  }, [tabRequest, collapse])

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.shiftKey && e.key.toLowerCase() === 'p') {
        e.preventDefault()
        setCmdOpen((v) => !v)
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  // trigger counts as "inside" and falls through to the trigger's onClick

  useDismissablePopover(dropdown != null, () => setDropdown(null), {
    escape: true,
    inside: () =>
      Array.from(document.querySelectorAll('[data-rb-panel]')).flatMap((panel) => [
        panel,
        panel.parentElement,
      ]),
  })
  useEscapeToClose(dropdown === 'file', () => {
    if (fileMenuRef.current?.contains(document.activeElement)) fileButtonRef.current?.focus()
    setDropdown(null)
  })

  useEffect(() => {
    if (tab !== 'review' && inkTool !== 'select') onInkTool('select')
  }, [tab, inkTool, onInkTool])

  const sub = fs.sub
  const ed = sub ?? editor

  const canEdit = hasDoc && fs.editable
  const docMode = docModeOf(readMode, trackChanges)
  const applyDocMode = (m: DocMode) => {
    if (m === 'viewing') {
      onReadMode(true)
      return
    }
    if (readMode) onReadMode(false)
    if (m === 'reviewing') {
      if (!trackChanges) onTrackChanges(true)
    } else if (trackChanges && !trackChangesForced) {
      onTrackChanges(false)
    }
  }
  const chain = () => (canEdit ? ed.chain().focus() : NOOP_CHAIN)
  const inTable = fs.inTable

  useEffect(() => {
    if (inTable && !wasInTable.current) {
      wasInTable.current = true
    } else if (!inTable && wasInTable.current) {
      wasInTable.current = false
      setDropdown(null)
      setTab((current) =>
        TABLE_TABS.includes(current as (typeof TABLE_TABS)[number])
          ? lastRegularTab.current
          : current,
      )
    }
  }, [inTable])

  const inHf = hfEditing !== null
  useEffect(() => {
    if (inHf && !wasInHf.current) {
      wasInHf.current = true
      setDropdown(null)
      setTab('headerFooter')
    } else if (!inHf && wasInHf.current) {
      wasInHf.current = false
      setDropdown(null)
      setTab((current) => (current === 'headerFooter' ? lastRegularTab.current : current))
    }
  }, [inHf])

  const inImage = fs.imageSelected && (!sub || fs.inlinePicture)
  const imageDataUrl = inImage ? fs.imageDataUrl : null

  useEffect(() => {
    if (inImage && !wasInImage.current) {
      wasInImage.current = true
      setDropdown(null)
      setTab('pictureFormat')
    } else if (!inImage && wasInImage.current) {
      wasInImage.current = false
      setDropdown(null)
      setPictureDialog(null)

      setTab((current) =>
        current === 'pictureFormat' ? (inHf ? 'headerFooter' : lastRegularTab.current) : current,
      )
    }
  }, [inImage, inHf])

  const inShape = fs.textboxSelected
  const shapeIsLine = !!fs.shapePrst?.startsWith('line')
  const wasInShape = useRef(false)

  useEffect(() => {
    if (inShape && !wasInShape.current) {
      wasInShape.current = true
      setDropdown(null)
      setTab('shapeFormat')
    } else if (!inShape && wasInShape.current) {
      wasInShape.current = false
      setDropdown(null)
      setTab((current) => (current === 'shapeFormat' ? lastRegularTab.current : current))
    }
  }, [inShape])

  const floatArrangeGroup = (rotation: boolean) => (
    <div className="table-tool-group">
      <div className="table-tool-row">
        <Dropdown
          className="rb-wrap-dd"
          disabled={!canEdit}
          tip={t('ribbonWrapText')}
          value={fs.imageWrap ?? ''}
          options={WRAP_OPTIONS.map((opt) => ({
            value: opt.value ?? '',
            label: t(opt.labelKey),
          }))}
          onPick={(v) => {
            if (!canEdit) return
            setFloatingWrap(editor, v || null)
          }}
        />
      </div>
      <div className="table-tool-row">
        {ARRANGE_ORDER_ITEMS.map(([label, Icon, action]) => (
          <button
            key={label}
            className="table-tool-button"
            disabled={!canEdit}
            data-tip={t(label)}
            aria-label={t(label)}
            onClick={() => {
              if (!canEdit) return
              action(editor)
            }}
          >
            <Icon size={16} />
          </button>
        ))}
        {rotation && (
          <>
            <button
              className="table-tool-button"
              disabled={!canEdit}
              data-tip={t('ribbonRotateRight')}
              aria-label={t('ribbonRotateRight')}
              onClick={() => {
                if (!canEdit) return
                setShapeRotation(90)
              }}
            >
              <IconRotateRight size={16} />
            </button>
            <button
              className="table-tool-button"
              disabled={!canEdit}
              data-tip={t('ribbonRotateLeft')}
              aria-label={t('ribbonRotateLeft')}
              onClick={() => {
                if (!canEdit) return
                setShapeRotation(-90)
              }}
            >
              <IconRotateLeft size={16} />
            </button>
          </>
        )}
      </div>
      <div className="ribbon-group-label">{t('ribbonGroupArrange')}</div>
    </div>
  )

  const selectedBoxes = (): { boxes: TextboxDisplay[]; index: number } | null => {
    const boxes = editor.getAttributes('docProtected')?.textboxes as TextboxDisplay[] | null
    if (!Array.isArray(boxes) || boxes.length === 0) return null
    return { boxes, index: selectedBoxIndex(editor.state) }
  }
  const writeSelectedBox = (boxes: TextboxDisplay[], index: number, box: TextboxDisplay) =>
    editor
      .chain()
      .focus()
      .updateAttributes('docProtected', { textboxes: boxes.map((b, i) => (i === index ? box : b)) })
      .run()

  const setShapeStyle = (patch: {
    fill?: string | null
    borderColor?: string | null
    rotDeg?: number | null
    borderWidthPx?: number | null
  }) => {
    if (!canEdit) return
    const sel = selectedBoxes()
    if (!sel) return
    const box = { ...sel.boxes[sel.index] }
    if ('fill' in patch) {
      if (patch.fill) box.fill = patch.fill
      else delete box.fill
    }
    if ('borderColor' in patch) {
      if (patch.borderColor) box.borderColor = patch.borderColor
      else delete box.borderColor
    }
    if ('rotDeg' in patch) {
      if (patch.rotDeg) box.rotDeg = patch.rotDeg
      else delete box.rotDeg
    }
    if ('borderWidthPx' in patch) {
      if (patch.borderWidthPx) box.borderWidthPx = patch.borderWidthPx
      else delete box.borderWidthPx
    }
    writeSelectedBox(sel.boxes, sel.index, box)
  }

  const setShapeRotation = (delta: number) => {
    if (!canEdit) return
    const sel = selectedBoxes()
    if (!sel) return
    const rotDeg = ((Math.round((sel.boxes[sel.index].rotDeg ?? 0) + delta) % 360) + 360) % 360
    setShapeStyle({ rotDeg: rotDeg || null })
  }

  const setShapeOutlineWidth = (pt: number) => {
    setShapeStyle({ borderWidthPx: outlineWidthPxOf(pt) })
  }

  const setShapeText = (
    editRun?: (run: Run) => Run,
    editPara?: (para: TextboxParaDisplay) => TextboxParaDisplay,
  ) => {
    if (!canEdit) return
    const sel = selectedBoxes()
    if (!sel) return
    const current = sel.boxes[sel.index]
    if (current.readOnly) return
    const box = {
      ...current,
      paras: current.paras.map((para) => {
        const withRuns = editRun ? { ...para, runs: para.runs.map(editRun) } : para
        return editPara ? editPara(withRuns) : withRuns
      }),
    }
    writeSelectedBox(sel.boxes, sel.index, box)
  }

  const withRunFlag = (run: Run, key: 'bold' | 'italic' | 'underline', on: boolean): Run => {
    const next = { ...run }
    if (on) next[key] = true
    else delete next[key]
    return next
  }

  const shapeTextCommand = {
    toggleMark: (name: 'bold' | 'italic' | 'underline', active: boolean) => {
      if (sub) chain().toggleMark(name).run()
      else setShapeText((run) => withRunFlag(run, name, !active))
    },
    setColor: (hex: string | null) => {
      if (sub) setTextStyle({ color: hex })
      else
        setShapeText((run) => {
          const next = { ...run }
          if (hex) next.color = hex
          else delete next.color
          return next
        })
    },
    setAlign: (align: 'left' | 'center' | 'right' | 'justify') => {
      if (sub) setSelectionAlign(ed, align)
      else setShapeText(undefined, (para) => ({ ...para, align }))
    },
  }

  const shapeTextActive = {
    bold: sub ? fs.bold : fs.shapeTextBold,
    italic: sub ? fs.italic : fs.shapeTextItalic,
    underline: sub ? fs.underline : fs.shapeTextUnderline,
    color: sub ? fs.textColor : fs.shapeTextColor,
    align: sub ? fs.align : fs.shapeTextAlign,
  }

  const applyPictureBytes = async (dataUrl: string) => {
    if (!canEdit) return
    const m = /^data:(image\/(?:png|jpeg|gif));base64,(.*)$/s.exec(dataUrl)
    if (!m) return
    const attrs = editor.getAttributes('docProtected')
    if (attrs?.blockType !== 'image') return
    try {
      const natural = await imageSizeOf(dataUrl)
      const currentW = Number(attrs.imageWidthPx) || Math.min(natural.width, 620)
      const w = Math.max(1, Math.round(currentW))
      const h = Math.max(1, Math.round((currentW * natural.height) / natural.width))
      const isOriginal = attrs.docxIndex !== null && attrs.docxIndex !== undefined
      editor
        .chain()
        .focus()
        .updateAttributes('docProtected', {
          imageDataUrl: dataUrl,
          imageWidthPx: w,
          imageHeightPx: h,

          imageCrop: null,
          imageFillRect: null,
          ...(isOriginal
            ? { imageReplace: { base64: m[2], mime: m[1] } }
            : { genImage: { base64: m[2], mime: m[1], widthPx: w, heightPx: h } }),
        })
        .run()
    } catch {

    }
  }

  const replacePicture = async () => {
    const picked = await window.desktop.pickImage()
    if (!picked) return
    await applyPictureBytes(`data:${picked.mime};base64,${picked.base64}`)
  }

  const rotatePicture = (deltaDeg: number) => {
    if (!canEdit) return
    const attrs = editor.getAttributes('docProtected')
    if (attrs?.blockType !== 'image') return
    const next = ((((Number(attrs.imageRotDeg) || 0) + deltaDeg) % 360) + 360) % 360
    editor
      .chain()
      .focus()
      .updateAttributes('docProtected', { imageRotDeg: next || null })
      .run()
  }

  const flipPicture = (axis: 'h' | 'v') => {
    if (!canEdit) return
    const attrs = editor.getAttributes('docProtected')
    if (attrs?.blockType !== 'image') return
    const key = axis === 'h' ? 'imageFlipH' : 'imageFlipV'
    editor
      .chain()
      .focus()
      .updateAttributes('docProtected', { [key]: !attrs[key] })
      .run()
  }

  const setPictureSize = (dim: 'w' | 'h', twips: number) => {
    if (!canEdit || !(twips > 0)) return
    const w = fs.imageWidthPx ?? 0
    const h = fs.imageHeightPx ?? 0
    if (!w || !h) return
    const px = twipsToPx(clampPictureTwips(twips))
    const side = Math.max(1, Math.round(px))
    const next =
      dim === 'w'
        ? { w: side, h: lockAspect ? Math.max(1, Math.round((px * h) / w)) : h }
        : { w: lockAspect ? Math.max(1, Math.round((px * w) / h)) : w, h: side }
    setPicturePx(next.w, next.h)
  }

  const inlinePictureHostWidthPx = (): number => {
    if (!fs.inlinePicture) return sectionContentWidthPx
    const sel = ed.state.selection
    const dom =
      sel instanceof NodeSelection ? (ed.view.nodeDOM(sel.from) as HTMLElement | null) : null
    const cell = dom?.closest<HTMLElement>('.page-hf-cell, td, th')
    if (!cell) return sectionContentWidthPx
    const cs = getComputedStyle(cell)
    const inner = cell.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight)
    return inner > 0 ? inner : sectionContentWidthPx
  }

  const setPicturePx = (widthPx: number, heightPx: number) => {
    if (fs.inlinePicture) {
      const { state, view } = ed
      const sel = state.selection
      if (!(sel instanceof NodeSelection)) return

      const tr = state.tr.setNodeMarkup(sel.from, undefined, {
        ...sel.node.attrs,
        widthPx,
        heightPx,
      })
      view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, sel.from)))
      view.focus()
      return
    }
    editor
      .chain()
      .focus()
      .updateAttributes('docProtected', { imageWidthPx: widthPx, imageHeightPx: heightPx })
      .run()
  }

  const resetPictureSize = async () => {
    if (!canEdit) return
    const url = fs.imageDataUrl
    if (!inImage || !url) return
    try {
      const natural = await imageSizeOf(url)
      const scale = Math.min(1, inlinePictureHostWidthPx() / natural.width)
      setPicturePx(
        Math.max(1, Math.round(natural.width * scale)),
        Math.max(1, Math.round(natural.height * scale)),
      )
    } catch {

    }
  }

  const runTableCommand = (command: Command) => {
    if (!canEdit) return
    editor.view.focus()
    enterSelectedTable(editor.state, editor.view.dispatch)
    command(editor.state, editor.view.dispatch)
  }

  const [borderColor, setBorderColor] = useState('000000')
  const [borderSz, setBorderSz] = useState(4)
  const [borderStyle, setBorderStyle] = useState('single')
  const sectionContentWidthPx = section
    ? Math.max(1, (section.pageWidth - section.marginLeft - section.marginRight) / 15)
    : 624
  const maxRowHeightTwips = section
    ? Math.max(1, section.pageHeight - section.marginTop - section.marginBottom)
    : 13200

  const [lastBorderMode, setLastBorderMode] = useState<TableBorderMode>('bottom')
  const LastBorderIcon = TABLE_BORDER_ITEMS[lastBorderMode].Icon
  const applyCellBorders = (mode: TableBorderMode) => {
    setLastBorderMode(mode)
    runTableCommand(
      setSelectionBorders(mode, { style: borderStyle, szEighths: borderSz, color: borderColor }),
    )
  }

  const HOME_BORDER_CELL_MODE: Record<string, TableBorderMode> = {
    b: 'bottom',
    t: 'top',
    l: 'left',
    r: 'right',
    tblr: 'all',
    none: 'none',
  }
  const applyHomeBorders = (borders: string | null) => {
    if (!sub && inTableOrSelected(editor.state)) {
      applyCellBorders(HOME_BORDER_CELL_MODE[borders ?? 'none'])
      setDropdown(null)
      return
    }
    setParaAttr({ borders })
  }

  const applyRowHeight = (height: number | null) => {
    if (!canEdit) return
    editor.view.focus()
    if (!enterSelectedTable(editor.state, editor.view.dispatch)) return
    const { state, view } = editor
    const rect = selectedRect(state)
    const twips = height && height > 0 ? Math.min(height, maxRowHeightTwips) : null
    let tr = state.tr
    rect.table.forEach((rowNode, offset, idx) => {
      if (idx < rect.top || idx >= rect.bottom) return
      tr = tr.setNodeMarkup(rect.tableStart + offset, undefined, {
        ...rowNode.attrs,
        heightTwips: twips,
      })
    })
    view.dispatch(tr)
  }

  const applyColumnWidth = (twips: number | null) => {
    if (!canEdit || !twips || twips <= 0) return
    editor.view.focus()
    if (!enterSelectedTable(editor.state, editor.view.dispatch)) return
    const px = Math.max(1, Math.round(twipsToPx(twips)))
    setSelectedColumnWidth(px, sectionContentWidthPx)(editor.state, editor.view.dispatch)
  }

  const activeCellInfo =
    fs.cellKey === null
      ? null
      : {
          key: fs.cellKey,
          heightTwips: fs.cellHeightTwips,
          widthTwips: fs.cellWidthPx === null ? null : pxToTwips(fs.cellWidthPx),
          vAlign: fs.cellVAlign,
        }

  const tableAttrs = inTable ? editor.getAttributes('docTable') : {}
  const tableHeader = (() => {
    if (!inTable) return { enabled: false, active: false }
    const cells = tableCellsSelection(editor.state)
    return repeatHeaderState(
      cells ? editor.state.apply(editor.state.tr.setSelection(cells)) : editor.state,
    )
  })()
  const tableLook = (tableAttrs.tblLook as TableLook | null) ?? {
    firstRow: true,
    lastRow: false,
    firstColumn: true,
    lastColumn: false,
    bandedRows: true,
    bandedColumns: false,
  }
  const tableAutoFitMode: TableAutoFitMode =
    tableAttrs.tblAutoFit === 'contents' || tableAttrs.tblAutoFit === 'window'
      ? tableAttrs.tblAutoFit
      : 'fixed'
  const tableAutoFitLabel =
    TABLE_AUTO_FIT_OPTIONS.find(([mode]) => mode === tableAutoFitMode)?.[1] ??
    'ribbonFixedColumnWidth'

  const activeCharStyleId = fs.charStyleId
  const galleryStyles = styles ?? FALLBACK_STYLES

  const usedKey = useMemo(
    () => [...collectUsedStyleIds(fs.doc, galleryStyles)].sort().join('\u0001'),
    [fs.doc, galleryStyles],
  )
  const galleryEntries = useMemo(
    () => quickStyleEntries(galleryStyles, new Set(usedKey ? usedKey.split('\u0001') : [])),
    [galleryStyles, usedKey],
  )
  const activeStyleKey = activeStyleKeyOf(fs, styles)

  const currentSize = fs.fontSizePt

  const fontFamilies = fontFamiliesFor(lang)
  const { families: allSystemFontFamilies, load: loadSystemFonts } = useSystemFontFamilies()

  const systemFontFamilies = systemFamiliesBesidesCandidates(fontFamilies, allSystemFontFamilies)

  const activeAlign = fs.align ?? (fs.bidi ? 'right' : 'left')

  const showDirection = isRtlUiLang(lang) || fs.selectionBidi
  const activeSpacing = fs.lineSpacing

  const setTextStyle = (patch: Record<string, unknown>) => {
    chain().setMark('docTextStyle', patch).run()
    setDropdown(null)
  }

  const currentFont = fs.fontFamily

  const setFont = (name: string) => {
    setTextStyle(
      isEastAsianFontName(name)
        ? { font: name, fontAscii: name, eastAsiaFont: name, eaSlotEmpty: false }
        : { fontAscii: name },
    )
  }
  const fontMenuItems: Array<{ key: string; name: string; section: 'b' | 's' }> = [
    ...fontFamilies.map((name) => ({ key: `b:${name}`, name, section: 'b' as const })),
    ...systemFontFamilies.map((name) => ({ key: `s:${name}`, name, section: 's' as const })),
  ]
  const fontMenuWindow = useScrollWindow(dropdown === 'fontFamily')
  const openFontMenu = () => {
    if (dropdown === 'fontFamily') return
    loadSystemFonts()
    setDropdown('fontFamily')
  }
  const resetFontBox = () => {
    setFontDraft(null)
    setFontHighlight(null)
  }
  const onFontTyped = (e: ChangeEvent<HTMLInputElement>) => {
    const input = e.currentTarget
    const typed = input.value
    const native = e.nativeEvent as InputEvent
    const q = typed.trim().toLowerCase()
    const match = q ? fontMenuItems.find((it) => it.name.toLowerCase().startsWith(q)) : undefined

    if (
      match &&
      native.inputType === 'insertText' &&
      !native.isComposing &&
      match.name.length > typed.length &&
      input.selectionStart === typed.length
    ) {
      input.value = match.name
      input.setSelectionRange(typed.length, match.name.length)
      fontCompletionRef.current = [typed.length, match.name.length]
      setFontDraft(match.name)
    } else setFontDraft(typed)
    setFontHighlight(match?.key ?? null)
    openFontMenu()
  }
  const onFontKeyDown = (e: ReactKeyboardEvent<HTMLInputElement>) => {
    if (e.nativeEvent.isComposing) return
    if (e.key === 'Enter') {
      e.preventDefault()
      const picked =
        dropdown === 'fontFamily' && fontHighlight
          ? fontMenuItems.find((it) => it.key === fontHighlight)?.name
          : undefined
      const name = (picked ?? e.currentTarget.value).trim()
      resetFontBox()

      if (name && name !== currentFont) setFont(name)
      else {
        setDropdown(null)
        chain().run()
      }
    } else if (e.key === 'Escape') {
      e.preventDefault()
      e.stopPropagation()
      resetFontBox()
      setDropdown(null)
      chain().run()
    } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault()
      if (fontMenuItems.length === 0) return
      openFontMenu()
      const at = fontMenuItems.findIndex((it) => it.key === fontHighlight)
      const base = at === -1 ? fontMenuItems.findIndex((it) => it.name === currentFont) : at
      const next =
        e.key === 'ArrowDown' ? Math.min(base + 1, fontMenuItems.length - 1) : Math.max(base - 1, 0)
      setFontHighlight(fontMenuItems[next].key)
      setFontDraft(fontMenuItems[next].name)
    }
  }
  useLayoutEffect(() => {
    const range = fontCompletionRef.current
    if (range && fontInputRef.current) fontInputRef.current.setSelectionRange(range[0], range[1])
    fontCompletionRef.current = null
  })
  useEffect(() => {
    if (!fontHighlight || dropdown !== 'fontFamily') return
    for (const el of document.querySelectorAll<HTMLElement>('[data-font-key]'))
      if (el.dataset.fontKey === fontHighlight) {
        el.scrollIntoView?.({ block: 'nearest' })
        break
      }
  }, [fontHighlight, dropdown])
  const markComboPress = () => {
    comboPressRef.current = true
    window.setTimeout(() => (comboPressRef.current = false), 0)
  }

  const onComboBlur = (reset: () => void, menu: string) => {
    setInactiveSelectionShown(ed, false)
    reset()
    if (!comboPressRef.current) setDropdown((v) => (v === menu ? null : v))
  }
  const commitSize = (text: string) => {
    const pt = parseFontSize(text, lang)
    setSizeDraft(null)

    if (pt !== null) setTextStyle({ sizeHalfPoints: Math.round(pt * 2) })
    else {
      setDropdown(null)
      chain().run()
    }
  }

  const setParaAttr = (attrs: Record<string, unknown>) => {
    if (canEdit) setParaAttrs(ed, attrs)
    setDropdown(null)
  }

  const applyStyle = (info: StyleInfo) => {
    if (!canEdit) return
    applyGalleryStyle(editor, sub, info, styles, activeCharStyleId)
  }

  const renderStyleCards = (inMenu: boolean) => {
    const apply = (info: StyleInfo) => {
      applyStyle(info)
      if (inMenu) setDropdown(null)
    }
    return (
      <>
        {galleryEntries.map((info) => {
          const isChar = info.type === 'character'
          const key = styleKeyOf(info)
          const label = styleLabel(info, t)
          return (
            <button
              key={key}
              className={`style-card${isChar ? ' style-card-char' : ''}${activeStyleKey === key ? ' active' : ''}`}
              disabled={!canEdit || (!isChar && !!sub)}
              data-tip={label}
              data-style-id={info.styleId}
              onClick={() => apply(info)}
            >
              <span
                className="style-card-preview"
                data-doc-content=""
                style={stylePreviewCss(info, docDefaults)}
              >
                {isChar ? 'Aa' : t('ribbonStylePreview')}
              </span>
              <span className="style-card-label">{label}</span>
            </button>
          )
        })}
      </>
    )
  }

  const toggleList = (kind: 'bullet' | 'ordered') => {

    if (sub) {
      if (!canEdit) return
      const marker = sub.getAttributes('docParagraph').listMarker as { kind?: string } | undefined
      if (marker?.kind === kind) {
        chain().updateAttributes('docParagraph', { listMarker: null }).run()
        return
      }
      const numId =
        kind === 'ordered'
          ? (allocateNumId?.(kind) ?? null)
          : (findNumIdOfKind(blocks, kind) ?? allocateNumId?.(kind) ?? null)
      if (!numId) return
      const text = kind === 'bullet' ? '•' : '1.'
      chain()
        .updateAttributes('docParagraph', {
          listMarker: { text, kind, numId, ilvl: 0 },
        })
        .run()
      return
    }
    if (editor.isActive('docListItem', { kind })) {
      chain().setNode('docParagraph').run()
      return
    }

    const numId = findNumIdOfKind(blocks, kind) ?? allocateNumId?.(kind) ?? null
    chain().setNode('docListItem', { kind, numId, ilvl: 0 }).run()
  }

  const clearList = () => {
    if (sub) return
    if (editor.isActive('docListItem')) chain().setNode('docParagraph').run()
  }

  const applyListPreset = (levels: CustomNumberingLevel[], recentKind?: ListPresetKind) => {
    if (sub) return
    const numId = createListDef?.(levels) ?? null
    if (!numId) return
    if (recentKind) rememberListPreset(recentKind, levels)
    const kind = levels[0]?.numFmt === 'bullet' ? 'bullet' : 'ordered'
    const ilvl = editor.isActive('docListItem')
      ? Number(editor.getAttributes('docListItem').ilvl) || 0
      : 0
    chain().setNode('docListItem', { kind, numId, ilvl }).run()
  }

  const changeListLevel = (ilvl: number) => {
    if (sub || !editor.isActive('docListItem')) return
    chain().updateAttributes('docListItem', { ilvl }).run()
    setDropdown(null)
  }

  const toggleParaSpace = (side: 'spaceBefore' | 'spaceAfter') => {
    if (canEdit)
      toggleParaSpaceImpl(ed, side, side === 'spaceBefore' ? fs.spaceBefore : fs.spaceAfter)
    setDropdown(null)
  }

  const listLevelRow = (
    <div className="list-gallery-levels">
      <span className="list-gallery-title">{t('ribbonChangeListLevel')}</span>
      {Array.from({ length: 9 }, (_, i) => (
        <button
          key={i}
          className={`list-gallery-level${fs.listBullet || fs.listOrdered ? '' : ' disabled'}${
            editor.isActive('docListItem') &&
            (Number(editor.getAttributes('docListItem').ilvl) || 0) === i
              ? ' selected'
              : ''
          }`}
          disabled={!(fs.listBullet || fs.listOrdered)}
          aria-label={t('appParaOutlineLevelN', { n: String(i + 1) })}
          onClick={() => changeListLevel(i)}
        >
          {i + 1}
        </button>
      ))}
    </div>
  )

  const presetSection = (
    titleKey: StringKey,
    presets: CustomNumberingLevel[][] | undefined,
    kind: ListPresetKind,
    render: (levels: CustomNumberingLevel[]) => ReactNode,
  ) =>
    presets && presets.length > 0 ? (
      <>
        <div className="list-gallery-title">{t(titleKey)}</div>
        {presets.map((levels, i) => (
          <button
            key={`${kind}-${i}`}
            className={`list-gallery-card ${kind === 'multi' ? 'list-gallery-card-multi' : kind === 'bullets' ? 'list-gallery-glyph' : 'list-gallery-preview'}`}
            onClick={() => {
              applyListPreset(levels, kind)
              setDropdown(null)
            }}
          >
            {render(levels)}
          </button>
        ))}
      </>
    ) : null

  const numberPreview = (levels: CustomNumberingLevel[]) =>
    [0, 1, 2].map((k) => (
      <span key={k} className="list-gallery-preview-row">
        <span className="list-gallery-preview-prefix">
          {levels[0].lvlText.replace(
            /%1/g,
            formatNumber((levels[0].start ?? 1) + k, levels[0].numFmt),
          )}
        </span>
        <span className="list-gallery-preview-line" />
      </span>
    ))

  const bulletPreview = (levels: CustomNumberingLevel[]) => (
    <span
      style={{
        fontFamily: levels[0].font,
        color: levels[0].color ? `#${levels[0].color}` : undefined,
      }}
    >
      {levels[0].lvlText}
    </span>
  )

  const multiPreview = (levels: CustomNumberingLevel[]) =>
    [0, 1, 2].map((lvl) => (
      <span key={lvl} style={{ paddingLeft: lvl * 10 }}>
        {previewLevelText(levels, lvl)} ———
      </span>
    ))

  const changeIndent = (delta: 1 | -1) => {
    if (!canEdit) return

    if (sub) {
      const cur = Number(sub.getAttributes('docParagraph').indentLeft ?? 0)
      const next = Math.max(0, cur + delta * 720)
      chain().updateAttributes('docParagraph', { indentLeft: next }).run()
      return
    }
    stepParagraphIndent(editor, delta)
  }

  const applyFontStep = (step: (base: number) => number) => {

    const st = fontStepRef.current
    const next = step(st.pending ?? currentSize)
    st.pending = next
    if (st.timer === null) {
      st.applied = next
      setTextStyle({ sizeHalfPoints: Math.round(next * 2) })
    } else {
      window.clearTimeout(st.timer)
    }

    const target = ed
    st.anchor = target.state.selection.anchor
    st.head = target.state.selection.head
    st.doc = target.state.doc
    st.timer = window.setTimeout(() => {
      st.timer = null
      const pending = st.pending
      st.pending = null
      if (pending === null || pending === st.applied || !canEdit) return
      if (
        target.state.selection.anchor !== st.anchor ||
        target.state.selection.head !== st.head ||
        target.state.doc !== st.doc
      )
        return
      st.applied = pending

      target
        .chain()
        .setMark('docTextStyle', { sizeHalfPoints: Math.round(pending * 2) })
        .run()
    }, FONT_STEP_COALESCE_MS)
  }

  const stepFontSize = (dir: 1 | -1) => applyFontStep((base) => stepSizeInList(base, dir, lang))

  const nudgeFontSize = (dir: 1 | -1) =>
    applyFontStep((base) => Math.min(Math.max(Math.round(base) + dir, 1), 1638))

  useEffect(() => {
    if (!actionsRef) return
    actionsRef.current.stepFontSize = stepFontSize
    actionsRef.current.nudgeFontSize = nudgeFontSize
  })

  const toggleVertAlign = (kind: 'superscript' | 'subscript') => {
    setTextStyle({ vertAlign: fs.vertAlign === kind ? null : kind })
  }

  const pickUpFormat = (): PainterFormat | null => {
    if (!canEdit) return null
    const { state } = editor
    const { $from, $head, from, to, empty } = state.selection

    const picked: Mark[] = []
    if (empty) {
      picked.push(...$head.marks())
    } else {
      let found = false
      state.doc.nodesBetween(from, to, (node) => {
        if (found) return false
        if (node.isText) {
          found = true
          picked.push(...node.marks)
          return false
        }
        return true
      })
    }

    const { $to } = state.selection
    const coversWholeParagraph =
      !empty &&
      $from.parent.isTextblock &&
      $from.sameParent($to) &&
      $from.parentOffset === 0 &&
      $to.parentOffset === $to.parent.content.size
    const includesParaMark = empty || !$from.sameParent($to) || coversWholeParagraph
    const marks = picked
      .filter((m) => PAINTER_MARK_TYPES.includes(m.type.name) && m.type.name !== 'docTextStyle')
      .map((m) => ({ type: m.type.name, attrs: { ...m.attrs } as Record<string, unknown> }))
    const tsMark = picked.find((m) => m.type.name === 'docTextStyle')
    const ts: Record<string, unknown> = { ...(tsMark?.attrs ?? {}) }

    delete ts.rawRPr
    if (!includesParaMark) {

      const styleDisplayOf = (id: unknown) =>
        typeof id === 'string' && id ? styles?.get(id)?.display : undefined
      const charStyle = styleDisplayOf(tsMark?.attrs.styleId)
      const paraStyle = styleDisplayOf($from.parent.attrs.styleId)
      for (const t of ['bold', 'italic', 'underline', 'strike'] as const) {
        const styleFlag =
          charStyle?.[t] ??
          paraStyle?.[t] ??
          (t === 'bold' ? docDefaults?.bold : t === 'italic' ? docDefaults?.italic : undefined)
        if (styleFlag && !picked.some((m) => m.type.name === t)) marks.push({ type: t, attrs: {} })
      }
      ts.sizeHalfPoints ??=
        charStyle?.sizeHalfPoints ??
        paraStyle?.sizeHalfPoints ??
        docDefaults?.sizeHalfPoints ??
        null
      ts.color ??= charStyle?.color ?? paraStyle?.color ?? docDefaults?.color ?? null
      ts.fontAscii ??=
        charStyle?.fontAscii ?? paraStyle?.fontAscii ?? docDefaults?.asciiFont ?? null
      if (ts.font == null) {

        if (charStyle?.font && !charStyle.eaSlotEmpty) ts.font = charStyle.font
        else if (paraStyle?.font && !paraStyle.eaSlotEmpty) ts.font = paraStyle.font
        else if (docDefaults?.eastAsiaFont && !docDefaults.eaSlotEmpty)
          ts.font = docDefaults.eastAsiaFont
      }
      ts.csFont ??= charStyle?.csFont ?? paraStyle?.csFont ?? null
      ts.charSpacingTwips ??= charStyle?.charSpacingTwips ?? paraStyle?.charSpacingTwips ?? null
    }
    if (Object.values(ts).some((v) => v != null)) marks.push({ type: 'docTextStyle', attrs: ts })
    const para = $from.parent
    let block: PainterFormat['block'] = null
    const extra = PAINTER_BLOCK_EXTRA[para.type.name]
    if (includesParaMark && extra) {
      const attrs: Record<string, unknown> = {}
      for (const k of [...PAINTER_PARA_KEYS, ...extra]) attrs[k] = para.attrs[k]
      block = { type: para.type.name, attrs }
    }
    return { marks, block }
  }
  const pickUpRef = useRef(pickUpFormat)
  pickUpRef.current = pickUpFormat

  const armPainter = (locked: boolean) => {
    const fmt = pickUpFormat()
    if (!fmt) return
    formatClipRef.current = fmt
    setPainter({ ...fmt, locked })
  }
  const onPainterClick = () => {
    painterPressRef.current = [...painterPressRef.current.slice(-1), !!painter]
    if (painter) setPainter(null)
    else armPainter(false)
  }
  const onPainterDoubleClick = () => {
    const wasOn = painterPressRef.current[0] ?? !!painter
    painterPressRef.current = []
    if (wasOn) setPainter(null)
    else armPainter(true)
  }

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!(e.metaKey || e.ctrlKey) || !e.shiftKey) return
      const copy = e.code === 'KeyC' && !e.altKey
      const paste = e.code === 'KeyV' && e.altKey === !IS_MAC
      if (!copy && !paste) return
      const el = document.activeElement
      if (el && el !== document.body && !el.closest('.ProseMirror')) return
      if (!editor.isEditable || getActiveSubEditor()) return
      e.preventDefault()
      if (copy) {
        formatClipRef.current = pickUpRef.current()
        return
      }
      const fmt = formatClipRef.current
      if (!fmt) return
      const { from, to, empty, $from } = editor.state.selection
      if (!empty) {
        applyPainterFormat(editor, fmt, from, to, null)
        return
      }
      const word = painterWordRangeAt($from)
      if (word) applyPainterFormat(editor, fmt, word.from, word.to, from)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [editor])

  useEffect(() => {
    if (!painter) return
    let selectingWithMouse = false
    let downAt: { x: number; y: number } | null = null
    let done = false
    let keyboardTimer: ReturnType<typeof setTimeout> | null = null

    let idle = { from: editor.state.selection.from, to: editor.state.selection.to }

    const applyRange = (from: number, to: number, caretAfter: number | null) => {
      if (done || !editor.isEditable) return
      done = true
      if (keyboardTimer) clearTimeout(keyboardTimer)
      if (!painter.locked) setPainter(null)
      applyPainterFormat(editor, painter, from, to, caretAfter)
      if (painter.locked) {
        idle = { from: editor.state.selection.from, to: editor.state.selection.to }
        done = false
      }
    }

    const onMouseDown = (event: MouseEvent) => {
      if (!editor.view.dom.contains(event.target as globalThis.Node)) return
      selectingWithMouse = true
      downAt = { x: event.clientX, y: event.clientY }
      if (keyboardTimer) clearTimeout(keyboardTimer)
    }
    const onMouseUp = (event: MouseEvent) => {
      if (!selectingWithMouse || !downAt) return
      selectingWithMouse = false
      const press = downAt
      downAt = null
      const dist = Math.abs(event.clientX - press.x) + Math.abs(event.clientY - press.y)
      requestAnimationFrame(() => {
        if (done || !editor.isEditable) return
        const { from, to } = editor.state.selection
        const moved = from !== idle.from || to !== idle.to
        if (from !== to && moved) {
          applyRange(from, to, null)
          return
        }
        if (dist >= 5) return

        const hit = editor.view.posAtCoords({ left: press.x, top: press.y })
        if (!hit) return
        const word = painterWordRangeAt(editor.state.doc.resolve(hit.pos))
        if (word) applyRange(word.from, word.to, hit.pos)
      })
    }
    const onSelectionUpdate = () => {
      if (selectingWithMouse || done) return
      if (keyboardTimer) clearTimeout(keyboardTimer)
      keyboardTimer = setTimeout(() => {
        const { from, to } = editor.state.selection
        if (from === idle.from && to === idle.to) return
        if (from !== to) applyRange(from, to, null)
      }, 180)
    }
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setPainter(null)
    }

    editor.view.dom.classList.add('doc-painter-cursor')
    editor.view.dom.addEventListener('mousedown', onMouseDown)
    window.addEventListener('mouseup', onMouseUp)
    window.addEventListener('keydown', onKeyDown, true)
    editor.on('selectionUpdate', onSelectionUpdate)
    return () => {
      if (keyboardTimer) clearTimeout(keyboardTimer)
      editor.view.dom.classList.remove('doc-painter-cursor')
      editor.view.dom.removeEventListener('mousedown', onMouseDown)
      window.removeEventListener('mouseup', onMouseUp)
      window.removeEventListener('keydown', onKeyDown, true)
      editor.off('selectionUpdate', onSelectionUpdate)
    }
  }, [painter, editor])

  const changeCase = (mode: CaseMode) => {
    if (!canEdit) return
    applyCase(ed, mode)
    setDropdown(null)
  }

  const [pasteSpecial, setPasteSpecial] = useState(false)
  const pasteAs = (mode?: PasteMode) => {
    setDropdown(null)
    if (canEdit) void pasteFromClipboard(ed, mode)
  }

  const clipboard = (action: 'cut' | 'copy') => {
    if (action === 'cut' && !canEdit) return
    document.execCommand(action)
    ed.commands.focus()
  }

  const markBtn = (name: string, active: boolean, title: string, label: ReactNode) => (
    <button
      className={`rb-icon ${active ? 'active' : ''}`}
      disabled={!canEdit}
      data-tip={title}
      aria-label={title}
      onClick={() => chain().toggleMark(name).run()}
    >
      {label}
    </button>
  )

  const shapeMarkBtn = (
    name: 'bold' | 'italic' | 'underline',
    active: boolean,
    title: string,
    label: ReactNode,
  ) => (
    <button
      className={`rb-icon ${active ? 'active' : ''}`}
      disabled={!canEdit}
      data-tip={title}
      aria-label={title}
      onClick={() => shapeTextCommand.toggleMark(name, active)}
    >
      {label}
    </button>
  )

  const shapeAlignBtn = (
    align: 'left' | 'center' | 'right' | 'justify',
    title: string,
    icon: ReactNode,
  ) => (
    <button
      className={`rb-icon ${shapeTextActive.align === align ? 'active' : ''}`}
      disabled={!canEdit}
      data-tip={title}
      aria-label={title}
      onClick={() => shapeTextCommand.setAlign(align)}
    >
      {icon}
    </button>
  )

  const convertItems = (
    [
      ['pdf', 'ribbonConvertPdf'],
      ['html', 'ribbonConvertHtml'],
      ['md', 'ribbonConvertMarkdown'],
      ['images', 'ribbonConvertImages'],
    ] as const
  ).map(([format, key]) => (
    <button
      key={format}
      disabled={!hasDoc}
      onClick={() => {
        setDropdown(null)
        onConvert(format)
      }}
    >
      {t(key)}
    </button>
  ))

  const commandPaletteItems = useMemo<CommandPaletteItem[]>(() => {
    const tabCat = (key: keyof typeof TAB_LABEL_KEYS) => {
      const meta = AGY_TAB_META[key]
      return meta ? (isZh ? meta.zh : meta.en) : t(TAB_LABEL_KEYS[key])
    }
    const items: CommandPaletteItem[] = [
      {
        id: 'cmd-open',
        label: t('ribbonOpen'),
        category: t('ribbonTabFile'),
        shortcut: 'Ctrl+O',
        run: onOpen,
      },
      {
        id: 'cmd-save',
        label: t('ribbonSave'),
        category: t('ribbonTabFile'),
        shortcut: 'Ctrl+S',
        disabled: !hasDoc,
        run: onSave,
      },
      {
        id: 'cmd-save-as',
        label: t('ribbonSaveAs'),
        category: t('ribbonTabFile'),
        shortcut: 'Ctrl+Shift+S',
        disabled: !hasDoc,
        run: onSaveAs,
      },
      {
        id: 'cmd-name-ai',
        label: t('ribbonNameWithAi'),
        category: t('ribbonTabFile'),
        disabled: !hasDoc,
        run: onNameWithAi,
      },
      {
        id: 'cmd-print-preview',
        label: t('ribbonPagePreview'),
        category: tabCat('view'),
        disabled: !hasDoc,
        run: onPagePreview,
      },
      {
        id: 'cmd-bold',
        label: t('ribbonBoldTip'),
        category: tabCat('home'),
        shortcut: 'Ctrl+B',
        disabled: !canEdit,
        run: () => chain().toggleMark('bold').run(),
      },
      {
        id: 'cmd-italic',
        label: t('ribbonItalicTip'),
        category: tabCat('home'),
        shortcut: 'Ctrl+I',
        disabled: !canEdit,
        run: () => chain().toggleMark('italic').run(),
      },
      {
        id: 'cmd-underline',
        label: t('ribbonUnderlineTip'),
        category: tabCat('home'),
        shortcut: 'Ctrl+U',
        disabled: !canEdit,
        run: () => chain().toggleMark('underline').run(),
      },
      {
        id: 'cmd-strike',
        label: t('ribbonStrikethrough'),
        category: tabCat('home'),
        disabled: !canEdit,
        run: () => chain().toggleMark('strike').run(),
      },
      {
        id: 'cmd-para-dlg',
        label: t('ribbonGroupParagraph'),
        category: tabCat('home'),
        disabled: !canEdit || !onParagraphDialog,
        run: () => onParagraphDialog?.(),
      },
      {
        id: 'cmd-styles-pane',
        label: t('ribbonStylesPane'),
        category: tabCat('home'),
        disabled: !hasDoc || !onShowStylesPane,
        run: () => onShowStylesPane?.(!showStylesPane),
      },
      {
        id: 'cmd-find',
        label: t('ribbonFind'),
        category: tabCat('home'),
        shortcut: 'Ctrl+F',
        disabled: !hasDoc || !onFind,
        run: () => onFind?.(),
      },
      {
        id: 'cmd-replace',
        label: t('ribbonReplace'),
        category: tabCat('home'),
        shortcut: 'Ctrl+H',
        disabled: !canEdit || !onReplace,
        run: () => onReplace?.(),
      },
      {
        id: 'cmd-new-comment',
        label: t('ribbonNewComment'),
        category: tabCat('review'),
        disabled: !canComment,
        run: onNewComment,
      },
      {
        id: 'cmd-toggle-comments',
        label: t('ribbonShowComments'),
        category: tabCat('review'),
        disabled: !hasDoc,
        run: onToggleComments,
      },
      {
        id: 'cmd-track-changes',
        label: t('ribbonTrackChanges'),
        category: tabCat('review'),
        disabled: !canEdit,
        run: () => onTrackChanges(!trackChanges),
      },
      {
        id: 'cmd-review-pane',
        label: t('ribbonReviewingPane'),
        category: tabCat('review'),
        disabled: !hasDoc,
        run: onToggleReviewPane,
      },
      {
        id: 'cmd-spellcheck',
        label: t('ribbonSpellcheckBtn'),
        category: tabCat('review'),
        disabled: !hasDoc,
        run: () => onSpellcheck(!spellcheck),
      },
      {
        id: 'cmd-protect',
        label: t('ribbonProtectDoc'),
        category: tabCat('review'),
        disabled: !hasDoc,
        run: onProtectDoc,
      },
      {
        id: 'cmd-compare',
        label: t('ribbonCompare'),
        category: tabCat('review'),
        disabled: !hasDoc,
        run: onCompare,
      },
      {
        id: 'cmd-dark-page',
        label: t('ribbonDarkMode'),
        category: tabCat('view'),
        disabled: !hasDoc,
        run: () => onDarkPage(!darkPage),
      },
      {
        id: 'cmd-ruler',
        label: t('ribbonRuler'),
        category: tabCat('view'),
        disabled: !hasDoc,
        run: () => onShowRuler(!showRuler),
      },
      {
        id: 'cmd-nav-pane',
        label: t('ribbonNavPane'),
        category: tabCat('view'),
        disabled: !hasDoc,
        run: () => onShowNav(!showNav),
      },
      {
        id: 'cmd-show-marks',
        label: t('ribbonShowMarks'),
        category: tabCat('home'),
        disabled: !hasDoc,
        run: () => onShowMarks(!showMarks),
      },
      {
        id: 'cmd-gridlines',
        label: t('ribbonGridlines'),
        category: tabCat('view'),
        disabled: !hasDoc,
        run: () => onShowGrid(!showGrid),
      },
      {
        id: 'cmd-split-view',
        label: t('ribbonSplit'),
        category: tabCat('view'),
        disabled: !hasDoc,
        run: () => onSplitView(!splitView),
      },
      {
        id: 'cmd-zoom',
        label: t('ribbonZoomDialog'),
        category: tabCat('view'),
        disabled: !hasDoc,
        run: onZoomDialog,
      },
      {
        id: 'cmd-agent',
        label: t('aiOpenAssistant'),
        category: 'Agent',
        run: onToggleAi,
      },
    ]
    for (const tabName of TABS) {
      if (tabName === 'file') continue
      const meta = AGY_TAB_META[tabName]
      items.push({
        id: `cmd-tab-${tabName}`,
        label: meta ? (isZh ? meta.zh : meta.en) : t(TAB_LABEL_KEYS[tabName]),
        category: tabCat('view'),
        run: () => {
          lastRegularTab.current = tabName
          setTab(tabName)
          collapse.onTabPress(false)
          setDropdown(null)
        },
      })
    }
    return items
  }, [
    canComment,
    canEdit,
    chain,
    collapse,
    darkPage,
    hasDoc,
    isZh,
    onCompare,
    onDarkPage,
    onFind,
    onNameWithAi,
    onNewComment,
    onOpen,
    onPagePreview,
    onParagraphDialog,
    onProtectDoc,
    onReplace,
    onSave,
    onSaveAs,
    onShowGrid,
    onShowMarks,
    onShowNav,
    onShowRuler,
    onShowStylesPane,
    onSpellcheck,
    onSplitView,
    onToggleAi,
    onToggleComments,
    onToggleReviewPane,
    onTrackChanges,
    onZoomDialog,
    showGrid,
    showMarks,
    showNav,
    showRuler,
    showStylesPane,
    t,
    trackChanges,
  ])

  return (
    <div
      className={`ribbon ${collapse.rootClass}`}
      ref={collapse.rootRef}
      onMouseDown={keepDocumentFocus}
    >
      <div
        className={`ribbon-tabs ${IN_TAB ? '' : IS_MAC ? 'ribbon-tabs-mac' : 'ribbon-tabs-win'}`}
        ref={barRef}
        onDoubleClick={collapse.onTabsDoubleClick}
      >
        {!IS_MAC && (
          <div className="file-tab-wrap">
            <button
              ref={fileButtonRef}
              aria-expanded={dropdown === 'file'}
              onMouseDown={e => e.stopPropagation()}
              className={`ribbon-tab ribbon-tab-file ${dropdown === 'file' ? 'open' : ''}`}
              onClick={() => setDropdown((v) => (v === 'file' ? null : 'file'))}
            >
              {t('ribbonTabFile')}
            </button>
            {dropdown === 'file' && (
              <div ref={fileMenuRef} data-rb-panel="" className="file-menu as-v2-menu">
                <button
                  onClick={() => {
                    setDropdown(null)
                    onOpen()
                  }}
                >
                  {t('ribbonOpen')} <span className="file-menu-key">Ctrl+O</span>
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setDropdown(null)
                    onSave()
                  }}
                >
                  {t('ribbonSave')} <span className="file-menu-key">Ctrl+S</span>
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setDropdown(null)
                    onSaveAs()
                  }}
                >
                  {t('ribbonSaveAs')} <span className="file-menu-key">Ctrl+Shift+S</span>
                </button>
                <button
                  className="qa-name-with-ai"
                  disabled={!hasDoc}
                  onClick={() => {
                    setDropdown(null)
                    onNameWithAi()
                  }}
                >
                  {t('ribbonNameWithAi')}
                </button>
                <div className="file-menu-sep" />
                {convertItems}
              </div>
            )}
          </div>
        )}
        {quickActions}
        <div className="ribbon-tab-track" role="tablist">
          {TABS.filter((tabName) => tabName !== 'file').map((tabName) => {
            const meta = AGY_TAB_META[tabName]
            const labelText = meta ? (isZh ? meta.zh : meta.en) : t(TAB_LABEL_KEYS[tabName])
            return (
              <button
                key={tabName}
                role="tab"
                aria-selected={tab === tabName}
                data-tab={tabName}
                className={`ribbon-tab ${collapse.tabClass(tab === tabName)}`}
                data-tip={collapse.tabTip(tab === tabName)}
                onClick={() => {
                  collapse.onTabPress(tab === tabName)
                  lastRegularTab.current = tabName
                  setTab(tabName)
                  setDropdown(null)
                }}
              >
                <span>{labelText}</span>
              </button>
            )
          })}
        </div>
        <RibbonTabsOverflow hiddenTabs={hiddenTabs} moreLabel={moreLabel} />
        {/* Contextual tabs live in a matching tinted segmented track */}
        {(inTable || inImage || inShape || inHf) && (
          <div className="ribbon-tab-track ribbon-tab-track-ctx" role="tablist">
            {inTable &&
              TABLE_TABS.map((tableTab) => (
                <button
                  key={tableTab}
                  role="tab"
                  aria-selected={tab === tableTab}
                  data-tab={tableTab}
                  data-contextual="true"
                  className={`ribbon-tab ${collapse.tabClass(tab === tableTab)}`}
                  data-tip={collapse.tabTip(tab === tableTab)}
                  onClick={() => {
                    collapse.onTabPress(tab === tableTab)
                    setTab(tableTab)
                    setDropdown(null)
                  }}
                >
                  {t(TAB_LABEL_KEYS[tableTab])}
                </button>
              ))}
            {inImage &&
              IMAGE_TABS.map((imageTab) => (
                <button
                  key={imageTab}
                  role="tab"
                  aria-selected={tab === imageTab}
                  data-tab={imageTab}
                  data-contextual="true"
                  className={`ribbon-tab ${collapse.tabClass(tab === imageTab)}`}
                  data-tip={collapse.tabTip(tab === imageTab)}
                  onClick={() => {
                    collapse.onTabPress(tab === imageTab)
                    setTab(imageTab)
                    setDropdown(null)
                  }}
                >
                  {t(TAB_LABEL_KEYS[imageTab])}
                </button>
              ))}
            {inShape &&
              SHAPE_TABS.map((shapeTab) => (
                <button
                  key={shapeTab}
                  role="tab"
                  aria-selected={tab === shapeTab}
                  data-tab={shapeTab}
                  data-contextual="true"
                  className={`ribbon-tab ${collapse.tabClass(tab === shapeTab)}`}
                  data-tip={collapse.tabTip(tab === shapeTab)}
                  onClick={() => {
                    collapse.onTabPress(tab === shapeTab)
                    setTab(shapeTab)
                    setDropdown(null)
                  }}
                >
                  {t(TAB_LABEL_KEYS[shapeTab])}
                </button>
              ))}
            {inHf &&
              HF_TABS.map((hfTab) => (
                <button
                  key={hfTab}
                  role="tab"
                  aria-selected={tab === hfTab}
                  data-tab={hfTab}
                  data-contextual="true"
                  className={`ribbon-tab ${collapse.tabClass(tab === hfTab)}`}
                  data-tip={collapse.tabTip(tab === hfTab)}
                  onClick={() => {
                    collapse.onTabPress(tab === hfTab)
                    setTab(hfTab)
                    setDropdown(null)
                  }}
                >
                  {t(TAB_LABEL_KEYS[hfTab])}
                </button>
              ))}
          </div>
        )}
        <span className="ribbon-tabs-spacer" />
        <div className="ribbon-mode-cluster">
          <div className={`ribbon-mode-split${showComments ? ' on' : ''}`}>
            <button
              type="button"
              className={`ribbon-mode-btn ${showComments ? 'on' : ''}`}
              disabled={!hasDoc}
              aria-pressed={showComments}
              aria-label={t('ribbonShowComments')}
              data-tip={t('ribbonShowCommentsTip', { count: commentCount })}
              onClick={onToggleComments}
            >
              <IconComments size={15} />
              <span className="ribbon-mode-text">{t('ribbonShowComments')}</span>
            </button>
            <div className="mode-menu-wrap">
              <button
                type="button"
                className={`ribbon-mode-btn ribbon-mode-split-caret ${dropdown === 'commentsMode' ? 'open' : ''}`}
                disabled={!hasDoc}
                data-tip={t('ribbonShowComments')}
                aria-label={t('ribbonShowComments')}
                aria-haspopup="menu"
                aria-expanded={dropdown === 'commentsMode'}
                onClick={() => setDropdown((v) => (v === 'commentsMode' ? null : 'commentsMode'))}
              >
                <IconCaret size={11} />
              </button>
              {dropdown === 'commentsMode' && (
                <div data-rb-panel="" className="file-menu mode-menu as-v2-menu" role="menu">
                  {(['contextual', 'list'] as const).map((m) => (
                    <button
                      key={m}
                      role="menuitemradio"
                      aria-checked={commentsMode === m}
                      onClick={() => {
                        setDropdown(null)
                        onCommentsMode(m)
                      }}
                    >
                      <span className="mode-menu-check">
                        {commentsMode === m ? <V2Icon name="check" size={14} /> : null}
                      </span>
                      {t(m === 'list' ? 'ribbonShowCommentsList' : 'ribbonShowCommentsContextual')}
                    </button>
                  ))}
                </div>
              )}
            </div>
          </div>
          <div className="mode-menu-wrap">
            <button
              type="button"
              className={`ribbon-mode-btn ${dropdown === 'docMode' ? 'open' : ''}`}
              disabled={!hasDoc}
              aria-label={t(DOC_MODE_KEYS[docMode])}
              aria-haspopup="menu"
              aria-expanded={dropdown === 'docMode'}
              onClick={() => setDropdown((v) => (v === 'docMode' ? null : 'docMode'))}
            >
              <span className="ribbon-mode-text">{t(DOC_MODE_KEYS[docMode])}</span>
              <IconCaret size={11} />
            </button>
            {dropdown === 'docMode' && (
              <div data-rb-panel="" className="file-menu mode-menu as-v2-menu" role="menu">
                {(['editing', 'reviewing', 'viewing'] as const).map((m) => (
                  <button
                    key={m}
                    disabled={
                      m === 'editing'
                        ? !fs.editable || trackChangesForced
                        : m === 'reviewing'
                          ? !fs.editable
                          : false
                    }
                    onClick={() => {
                      setDropdown(null)
                      applyDocMode(m)
                    }}
                  >
                    <span className="mode-menu-check">
                      {docMode === m ? <V2Icon name="check" size={14} /> : null}
                    </span>
                    {t(DOC_MODE_KEYS[m])}
                  </button>
                ))}
              </div>
            )}
          </div>
          <button
            type="button"
            className="ribbon-mode-btn ribbon-search-btn"
            data-tip={commandSearchTip}
            aria-label={commandSearchLabel}
            onClick={() => setCmdOpen(true)}
          >
            <LucideSearch size={16} strokeWidth={1.75} aria-hidden />
          </button>
          <button
            type="button"
            className={`ribbon-agent-btn${showAi ? ' active' : ''}`}
            data-testid="agent-toggle"
            data-tip={t('aiOpenAssistant')}
            aria-label={t('aiOpenAssistant')}
            aria-pressed={showAi}
            onClick={onToggleAi}
          >
            <LucideSparkles size={15} strokeWidth={1.75} aria-hidden />
            <span>Agent</span>
          </button>
          <button
            type="button"
            className={`qa-btn ribbon-density-btn ${collapse.density === 'compact' ? 'active' : ''}`}
            data-tip={collapse.density === 'compact' ? t('ribbonExpand') : t('ribbonCompact')}
            aria-label={collapse.density === 'compact' ? t('ribbonExpand') : t('ribbonCompact')}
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
            data-tip={collapse.collapsed ? t('ribbonExpand') : t('ribbonCollapse')}
            aria-label={collapse.collapsed ? t('ribbonExpand') : t('ribbonCollapse')}
            onClick={collapse.toggle}
          >
            {collapse.collapsed ? (
              <LucideChevronDown size={16} strokeWidth={1.75} aria-hidden />
            ) : (
              <LucideChevronUp size={16} strokeWidth={1.75} aria-hidden />
            )}
          </button>
        </div>
        {trailingActions}
      </div>

      <AdaptiveRibbonBody tabKey={tab} moreLabel={moreLabel}>
        {tab === 'headerFooter' && hfEditing ? (
          <HeaderFooterTab
            info={hfEditing}
            dropdown={dropdown}
            setDropdown={setDropdown}
            onAction={onHfAction}
          />
        ) : tab === 'shapeFormat' && inShape ? (
          <div className="table-ribbon-body">
            <div className="ribbon-group">
              <div className="ribbon-group-items">
                {!shapeIsLine && (
                  <div className="rb-split-wrap">
                    <button
                      className="rb-big"
                      disabled={!canEdit}
                      data-tip={t('ribbonShapeFillTip')}
                      onClick={() => setDropdown((v) => (v === 'shapeFill' ? null : 'shapeFill'))}
                    >
                      <span className="rb-big-icon">
                        <IconShading />
                        <span
                          className="rb-color-bar"
                          style={{ background: fs.shapeFill ? `#${fs.shapeFill}` : 'transparent' }}
                        />
                      </span>
                      <span>{t('ribbonShapeFill')}</span>
                    </button>
                    {dropdown === 'shapeFill' && (
                      <RibbonColorPalette
                        current={fs.shapeFill}
                        noneLabel={t('ribbonNoFill')}
                        onPick={(hex) => {
                          setShapeStyle({ fill: hex })
                          setDropdown(null)
                        }}
                      />
                    )}
                  </div>
                )}
                <div className="rb-split-wrap">
                  <button
                    className="rb-big"
                    disabled={!canEdit}
                    data-tip={t('ribbonShapeOutlineTip')}
                    onClick={() =>
                      setDropdown((v) => (v === 'shapeOutline' ? null : 'shapeOutline'))
                    }
                  >
                    <span className="rb-big-icon">
                      <IconBorderAll />
                      <span
                        className="rb-color-bar"
                        style={{
                          background: fs.shapeBorderColor
                            ? `#${fs.shapeBorderColor}`
                            : 'transparent',
                        }}
                      />
                    </span>
                    <span>{t('ribbonShapeOutline')}</span>
                  </button>
                  {dropdown === 'shapeOutline' && (
                    <RibbonColorPalette
                      current={fs.shapeBorderColor}
                      noneLabel={t('ribbonNoOutline')}
                      onPick={(hex) => {
                        setShapeStyle({ borderColor: hex })
                        setDropdown(null)
                      }}
                    />
                  )}
                </div>
                <Dropdown
                  className="rb-wrap-dd"
                  disabled={!canEdit}
                  tip={t('ribbonShapeOutlineWeight')}
                  value={outlineWeightValueOf(fs.shapeBorderWidthPx, t)}
                  options={SHAPE_OUTLINE_WEIGHTS_PT.map((pt) => ({
                    value: pt,
                    label: t('ribbonPtValue', { n: pt }),
                  }))}
                  onPick={(v) => {
                    if (!canEdit) return
                    setShapeOutlineWidth(Number(v))
                  }}
                />
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupShapeStyles')}</div>
            </div>
            {fs.shapeHasText && (
              <div className="ribbon-group">
                <div className="ribbon-group-items">
                  <div className="rb-col">
                    <div className="rb-row">
                      {shapeMarkBtn('bold', shapeTextActive.bold, t('ribbonBoldTip'), <b>B</b>)}
                      {shapeMarkBtn(
                        'italic',
                        shapeTextActive.italic,
                        t('ribbonItalicTip'),
                        <i>I</i>,
                      )}
                      {shapeMarkBtn(
                        'underline',
                        shapeTextActive.underline,
                        t('ribbonUnderlineTip'),
                        <u>U</u>,
                      )}
                      <div className="rb-split-wrap">
                        <button
                          className="rb-icon rb-color-btn"
                          disabled={!canEdit}
                          data-tip={t('ribbonFontColor')}
                          aria-label={t('ribbonFontColor')}
                          onClick={() =>
                            setDropdown((v) => (v === 'shapeTextColor' ? null : 'shapeTextColor'))
                          }
                        >
                          <span className="rb-color-glyph rb-color-glyph-svg">
                            <IconFontColorA />
                            <span
                              className="rb-color-bar"
                              style={{
                                background: shapeTextActive.color
                                  ? `#${shapeTextActive.color}`
                                  : 'transparent',
                              }}
                            />
                          </span>
                        </button>
                        {dropdown === 'shapeTextColor' && (
                          <RibbonColorPalette
                            current={shapeTextActive.color}
                            noneLabel={t('ribbonAutomatic')}
                            onPick={(hex) => {
                              shapeTextCommand.setColor(hex)
                              setDropdown(null)
                            }}
                          />
                        )}
                      </div>
                    </div>
                    <div className="rb-row">
                      {shapeAlignBtn('left', t('ribbonAlignLeftTip'), <IconAlignLeft />)}
                      {shapeAlignBtn('center', t('ribbonAlignCenterTip'), <IconAlignCenter />)}
                      {shapeAlignBtn('right', t('ribbonAlignRightTip'), <IconAlignRight />)}
                      {shapeAlignBtn('justify', t('ribbonJustifyTip'), <IconAlignJustify />)}
                    </div>
                  </div>
                </div>
                <div className="ribbon-group-label">{t('ribbonGroupText')}</div>
              </div>
            )}
            <div className="ribbon-sep" />
            {/* ---- Arrange: wrap text / stacking order, mirroring the Picture Format group ---- */}
            {floatArrangeGroup(true)}
          </div>
        ) : tab === 'pictureFormat' && inImage && fs.pictureBox ? (
          <div className="table-ribbon-body">{floatArrangeGroup(false)}</div>
        ) : tab === 'pictureFormat' && inImage ? (
          <div className="table-ribbon-body">
            {!fs.inlinePicture && (
              <>
                {/* ---- Adjust: remove background / crop / replace picture ---- */}
                <div className="ribbon-group">
                  <div className="ribbon-group-items">
                    <button
                      className="rb-big"
                      disabled={!canEdit}
                      data-tip={t('ribbonRemoveBgTip')}
                      onClick={() => setPictureDialog('cutout')}
                    >
                      <span className="rb-big-icon">
                        <IconRemoveBg size={24} />
                      </span>
                      <span>{t('ribbonRemoveBg')}</span>
                    </button>
                    <button
                      className="rb-big"
                      disabled={!canEdit}
                      data-tip={t('ribbonCropTip')}
                      onClick={() => setPictureDialog('crop')}
                    >
                      <span className="rb-big-icon">
                        <IconCrop size={24} />
                      </span>
                      <span>{t('ribbonCrop')}</span>
                    </button>
                    <button
                      className="rb-big"
                      disabled={!canEdit}
                      data-tip={t('ribbonReplacePictureTip')}
                      onClick={() => void replacePicture()}
                    >
                      <span className="rb-big-icon">
                        <IconReplacePicture size={24} />
                      </span>
                      <span>{t('ribbonReplacePicture')}</span>
                    </button>
                    <div className="rb-col">
                      <button
                        className="rb-small"
                        disabled={!canEdit}
                        onClick={() => rotatePicture(90)}
                      >
                        <IconRotateRight size={16} />
                        <span>{t('ribbonRotateRight')}</span>
                      </button>
                      <button
                        className="rb-small"
                        disabled={!canEdit}
                        onClick={() => rotatePicture(-90)}
                      >
                        <IconRotateLeft size={16} />
                        <span>{t('ribbonRotateLeft')}</span>
                      </button>
                    </div>
                    <div className="rb-col">
                      <button
                        className={fs.imageFlipH ? 'rb-small active' : 'rb-small'}
                        disabled={!canEdit}
                        onClick={() => flipPicture('h')}
                      >
                        <IconFlipH size={16} />
                        <span>{t('ribbonFlipH')}</span>
                      </button>
                      <button
                        className={fs.imageFlipV ? 'rb-small active' : 'rb-small'}
                        disabled={!canEdit}
                        onClick={() => flipPicture('v')}
                      >
                        <IconFlipV size={16} />
                        <span>{t('ribbonFlipV')}</span>
                      </button>
                    </div>
                  </div>
                  <div className="ribbon-group-label">{t('ribbonGroupAdjust')}</div>
                </div>
                <div className="ribbon-sep" />
                {/* ---- Arrange: wrap text / align ---- */}
                <div className="table-tool-group">
                  <div className="table-tool-row">
                    <Dropdown
                      className="rb-wrap-dd"
                      disabled={!canEdit}
                      tip={t('ribbonWrapText')}
                      value={fs.imageWrap ?? ''}
                      options={WRAP_OPTIONS.map((opt) => ({
                        value: opt.value ?? '',
                        label: t(opt.labelKey),
                      }))}
                      onPick={(v) => {
                        if (!canEdit) return
                        editor
                          .chain()
                          .focus()
                          .updateAttributes('docProtected', { imageWrap: v || null })
                          .run()
                      }}
                    />
                  </div>
                  <div className="table-tool-row">
                    {(
                      [
                        ['left', <IconAlignLeft key="l" />, t('ribbonAlignLeftTip')],
                        ['center', <IconAlignCenter key="c" />, t('ribbonAlignCenterTip')],
                        ['right', <IconAlignRight key="r" />, t('ribbonAlignRightTip')],
                      ] as const
                    ).map(([value, icon, label]) => (
                      <button
                        key={value}
                        className={
                          (fs.imageAlign ?? 'left') === value
                            ? 'table-tool-button active'
                            : 'table-tool-button'
                        }
                        disabled={!canEdit}
                        data-tip={label}
                        aria-label={label}
                        onClick={() => {
                          if (!canEdit) return
                          editor
                            .chain()
                            .focus()
                            .updateAttributes('docProtected', {
                              imageAlign: value === 'left' ? null : value,
                            })
                            .run()
                        }}
                      >
                        {icon}
                      </button>
                    ))}
                  </div>
                  <div className="ribbon-group-label">{t('ribbonGroupArrange')}</div>
                </div>
                <div className="ribbon-sep" />
              </>
            )}
            {fs.inlinePicture && (
              <>
                {/* ---- Arrange: wrap text of a run picture (its own node) ---- */}
                <div className="table-tool-group">
                  <div className="table-tool-row">
                    <Dropdown
                      className="rb-wrap-dd"
                      disabled={!canEdit}
                      tip={t('ribbonWrapText')}
                      value={fs.imageWrap ?? ''}
                      options={WRAP_OPTIONS.map((opt) => ({
                        value: opt.value ?? '',
                        label: t(opt.labelKey),
                      }))}
                      onPick={(v) => canEdit && setFloatingWrap(ed, v || null)}
                    />
                  </div>
                  <div className="ribbon-group-label">{t('ribbonGroupArrange')}</div>
                </div>
                <div className="ribbon-sep" />
              </>
            )}
            {/* ---- Size: height/width in the measurement unit, aspect lock, reset ---- */}
            <div className="table-tool-group">
              <div className="table-tool-row table-size-inputs" key={fs.imageKey ?? 'nosel'}>
                <label>
                  {t('ribbonPicHeight')}
                  <LengthInput
                    value={fs.imageHeightPx !== null ? pxToTwips(fs.imageHeightPx) : null}
                    min={PICTURE_TWIPS_MIN}
                    max={PICTURE_TWIPS_MAX}
                    ariaLabel={t('ribbonPicHeight')}
                    onCommit={(twips) => twips && setPictureSize('h', twips)}
                  />
                </label>
                <label>
                  {t('ribbonPicWidth')}
                  <LengthInput
                    value={fs.imageWidthPx !== null ? pxToTwips(fs.imageWidthPx) : null}
                    min={PICTURE_TWIPS_MIN}
                    max={PICTURE_TWIPS_MAX}
                    ariaLabel={t('ribbonPicWidth')}
                    onCommit={(twips) => twips && setPictureSize('w', twips)}
                  />
                </label>
              </div>
              <div className="table-tool-row">
                <label className="table-tool-check">
                  <input
                    type="checkbox"
                    checked={lockAspect}
                    onChange={(e) => setLockAspect(e.target.checked)}
                  />
                  {t('ribbonLockAspectRatio')}
                </label>
                <button data-tip={t('ribbonResetSizeTip')} onClick={() => void resetPictureSize()}>
                  {t('ribbonResetSize')}
                </button>
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupSize')}</div>
            </div>
          </div>
        ) : tab === 'tableDesign' ? (
          <div className="table-ribbon-body">
            <div className="table-tool-group">
              <div className="table-style-gallery">
                <button
                  className="table-style-card"
                  data-tip={t('ribbonRemoveTableStyleTip')}
                  onClick={() => chain().updateAttributes('docTable', { tblStyleId: null }).run()}
                >
                  <span className="table-style-card-grid plain" />
                  <span>{t('ribbonNoStyle')}</span>
                </button>
                {TABLE_PRESETS.map((preset) => (
                  <button
                    key={preset.label}
                    className="table-style-card"
                    data-tip={t(preset.label)}
                    onClick={() => runTableCommand(applyTablePreset(preset))}
                  >
                    <span
                      className="table-style-card-grid"
                      style={{
                        borderColor: `#${preset.borderColor}`,
                        borderTopColor: `#${preset.headerFill ?? 'FFFFFF'}`,
                        background: `repeating-linear-gradient(to bottom,#${preset.band1Fill ?? 'FFFFFF'} 0 50%,#${preset.band2Fill ?? preset.band1Fill ?? 'FFFFFF'} 50% 100%)`,
                      }}
                    />
                    <span>{t(preset.label)}</span>
                  </button>
                ))}
                {[...(styles?.values() ?? [])]
                  .filter((info) => info.type === 'table' && info.styleId !== 'TableNormal')
                  .map((info) => (
                    <button
                      key={info.styleId}
                      className={
                        tableAttrs.tblStyleId === info.styleId
                          ? 'table-style-card active'
                          : 'table-style-card'
                      }
                      data-tip={t('ribbonApplyTableStyleTip', { name: info.name })}
                      onClick={() =>
                        chain().updateAttributes('docTable', { tblStyleId: info.styleId }).run()
                      }
                    >
                      <span
                        className="table-style-card-grid"
                        style={{
                          background: info.tableDisplay?.fill
                            ? `#${info.tableDisplay.fill}`
                            : undefined,
                          borderTopColor: info.tableDisplay?.firstRow?.fill
                            ? `#${info.tableDisplay.firstRow.fill}`
                            : undefined,
                        }}
                      />
                      <span>{info.name}</span>
                    </button>
                  ))}
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupTableStyles')}</div>
            </div>
            <div className="ribbon-sep" />
            <div className="table-tool-group">
              <div className="table-style-options">
                {(
                  [
                    ['firstRow', 'ribbonTableFirstRow'],
                    ['lastRow', 'ribbonTableLastRow'],
                    ['bandedRows', 'ribbonTableBandedRows'],
                    ['firstColumn', 'ribbonTableFirstColumn'],
                    ['lastColumn', 'ribbonTableLastColumn'],
                    ['bandedColumns', 'ribbonTableBandedColumns'],
                  ] as Array<[keyof TableLook, StringKey]>
                ).map(([key, label]) => (
                  <button
                    key={key}
                    className={
                      tableLook[key]
                        ? 'table-option-toggle table-tool-button active'
                        : 'table-option-toggle table-tool-button'
                    }
                    aria-pressed={tableLook[key]}
                    onClick={() => runTableCommand(setTableLookOption(key, !tableLook[key]))}
                  >
                    <span className="table-option-check" aria-hidden="true" />
                    <span>{t(label)}</span>
                  </button>
                ))}
              </div>
              <div className="ribbon-group-label">{t('ribbonTableStyleOptions')}</div>
            </div>
            <div className="ribbon-sep" />
            <div className="table-tool-group">
              <div className="table-tool-row">
                <div className="rb-split-wrap">
                  <button
                    className={`table-command-button${dropdown === 'tableShading' ? ' active' : ''}`}
                    data-tip={t('ribbonGroupShading')}
                    aria-expanded={dropdown === 'tableShading'}
                    onClick={() =>
                      setDropdown((current) => (current === 'tableShading' ? null : 'tableShading'))
                    }
                  >
                    <IconShading />
                    <span className="table-command-copy">
                      <span>{t('ribbonGroupShading')}</span>
                    </span>
                    <IconCaret size={12} />
                  </button>
                  {dropdown === 'tableShading' && (
                    <RibbonColorPalette
                      current={(editor.getAttributes('docTableCell').fill as string | null) ?? null}
                      noneLabel={t('ribbonNoColor')}
                      onPick={(hex) => {
                        runTableCommand(setCellAttr('fill', hex))
                        setDropdown(null)
                      }}
                    />
                  )}
                </div>
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupShading')}</div>
            </div>
            <div className="ribbon-sep" />
            <div className="table-tool-group table-tool-borders">
              <div className="table-tool-row">
                <div className="rb-split-wrap table-split">
                  <button
                    className="table-split-main"
                    data-tip={t(TABLE_BORDER_ITEMS[lastBorderMode].label)}
                    onClick={() => applyCellBorders(lastBorderMode)}
                  >
                    <LastBorderIcon />
                    <span>{t('ribbonGroupBorders')}</span>
                  </button>
                  <button
                    className={`table-split-caret${dropdown === 'tableBorders' ? ' active' : ''}`}
                    aria-label={t('ribbonGroupBorders')}
                    aria-expanded={dropdown === 'tableBorders'}
                    onClick={() =>
                      setDropdown((current) => (current === 'tableBorders' ? null : 'tableBorders'))
                    }
                  >
                    <IconCaret size={12} />
                  </button>
                  {dropdown === 'tableBorders' && (
                    <div data-rb-panel="" className="layout-menu table-autofit-menu">
                      {TABLE_BORDER_MENU.map((mode) => {
                        const { label, Icon } = TABLE_BORDER_ITEMS[mode]
                        return (
                          <button
                            key={mode}
                            className={mode === lastBorderMode ? 'active' : ''}
                            onClick={() => {
                              applyCellBorders(mode)
                              setDropdown(null)
                            }}
                          >
                            <Icon size={17} />
                            <span>{t(label)}</span>
                          </button>
                        )
                      })}
                    </div>
                  )}
                </div>
                <div className="table-border-opts">
                  <Dropdown
                    tip={t('ribbonBorderStyle')}
                    ariaLabel={t('ribbonBorderStyle')}
                    className="table-border-style"
                    value={borderStyle}
                    options={BORDER_STYLE_OPTIONS}
                    onPick={setBorderStyle}
                  />
                  <Dropdown
                    tip={t('ribbonBorderWidth')}
                    ariaLabel={t('ribbonBorderWidth')}
                    value={String(borderSz)}
                    options={[4, 8, 12, 18, 24].map((sz) => ({
                      value: String(sz),
                      label: t('ribbonPtValue', { n: sz / 8 }),
                    }))}
                    onPick={(v) => setBorderSz(Number(v))}
                  />
                  <div className="rb-split-wrap">
                    <button
                      className={`table-pen-color${dropdown === 'tableBorderColor' ? ' active' : ''}`}
                      data-tip={t('ribbonBorderColor')}
                      aria-label={t('ribbonBorderColor')}
                      aria-expanded={dropdown === 'tableBorderColor'}
                      onClick={() =>
                        setDropdown((current) =>
                          current === 'tableBorderColor' ? null : 'tableBorderColor',
                        )
                      }
                    >
                      <span className="table-pen-swatch" style={{ background: `#${borderColor}` }} />
                      <IconCaret size={12} />
                    </button>
                    {dropdown === 'tableBorderColor' && (
                      <RibbonColorPalette
                        current={borderColor}
                        noneLabel={t('ribbonAutomatic')}
                        onPick={(hex) => {
                          setBorderColor(hex ?? '000000')
                          setDropdown(null)
                        }}
                      />
                    )}
                  </div>
                </div>
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupBorders')}</div>
            </div>
          </div>
        ) : tab === 'tableLayout' ? (
          <div className="table-ribbon-body">
            <div className="table-tool-group table-tool-advanced">
              <div className="table-tool-stack table-tool-stack-three">
                <div className="rb-split-wrap">
                  <button
                    className={`table-command-row table-command-row-caret${dropdown === 'tableSelect' ? ' active' : ''}`}
                    aria-expanded={dropdown === 'tableSelect'}
                    onClick={() =>
                      setDropdown((current) => (current === 'tableSelect' ? null : 'tableSelect'))
                    }
                  >
                    <IconSelectCells size={17} />
                    <span>{t('ribbonSelect')}</span>
                    <IconCaret size={12} />
                  </button>
                  {dropdown === 'tableSelect' && (
                    <div data-rb-panel="" className="layout-menu table-autofit-menu">
                      {TABLE_SELECT_ITEMS.map(([kind, label]) => (
                        <button
                          key={kind}
                          onClick={() => {
                            editor.view.focus()
                            enterSelectedTable(editor.state, editor.view.dispatch)
                            selectTablePart(kind)(editor.state, editor.view.dispatch)
                            setDropdown(null)
                          }}
                        >
                          <IconSelectCells size={17} />
                          <span>{t(label)}</span>
                        </button>
                      ))}
                    </div>
                  )}
                </div>
                <button
                  className={
                    tableGridlines
                      ? 'table-command-row table-tool-button active'
                      : 'table-command-row table-tool-button'
                  }
                  aria-pressed={!!tableGridlines}
                  data-tip={t('ribbonViewGridlinesTip')}
                  onClick={onToggleTableGridlines}
                >
                  <IconGridlines size={17} />
                  <span>{t('ribbonViewGridlines')}</span>
                </button>
                <button
                  className="table-command-row"
                  onClick={() => {
                    setDropdown(null)
                    onTableDialog?.('properties')
                  }}
                >
                  <IconTableProperties size={17} />
                  <span>{t('ribbonTableProperties')}</span>
                </button>
              </div>
              <div className="ribbon-group-label">{t('ribbonTableData')}</div>
            </div>
            <div className="ribbon-sep" />
            <div className="table-tool-group">
              <div className="table-tool-row">
                <div className="rb-split-wrap">
                  <button
                    className={`table-command-button${dropdown === 'tableDelete' ? ' active' : ''}`}
                    aria-expanded={dropdown === 'tableDelete'}
                    onClick={() =>
                      setDropdown((current) => (current === 'tableDelete' ? null : 'tableDelete'))
                    }
                  >
                    <IconTableDelete />
                    <span className="table-command-copy">
                      <span>{t('ribbonTableDeleteMenu')}</span>
                    </span>
                    <IconCaret size={12} />
                  </button>
                  {dropdown === 'tableDelete' && (
                    <div data-rb-panel="" className="layout-menu table-autofit-menu">
                      <button
                        onClick={() => {
                          setDropdown(null)
                          if (canEdit) onTableDialog?.('deleteCells')
                        }}
                      >
                        <IconDeleteCells size={17} />
                        <span>{t('ribbonDeleteCells')}</span>
                      </button>
                      {(
                        [
                          ['ribbonDeleteColumn', IconColDelete, deleteTableColumn],
                          ['ribbonDeleteRow', IconRowDelete, deleteRow],
                          ['ribbonDeleteTable', IconTableDelete, deleteTable],
                        ] as Array<[StringKey, (props: { size?: number }) => ReactNode, Command]>
                      ).map(([label, Icon, command]) => (
                        <button
                          key={label}
                          onClick={() => {
                            setDropdown(null)
                            runTableCommand(command)
                          }}
                        >
                          <Icon size={17} />
                          <span>{t(label)}</span>
                        </button>
                      ))}
                    </div>
                  )}
                </div>
                <div className="table-tool-col table-tool-col-three">
                  <div className="table-tool-grid table-tool-grid-four">
                    <button onClick={() => runTableCommand(addRowBefore)}>
                      <IconRowInsertAbove />
                      {t('ribbonInsertAbove')}
                    </button>
                    <button onClick={() => runTableCommand(addRowAfter)}>
                      <IconRowInsertBelow />
                      {t('ribbonInsertBelow')}
                    </button>
                    <button onClick={() => runTableCommand(addColumnBefore)}>
                      <IconColInsertLeft />
                      {t('ribbonInsertLeft')}
                    </button>
                    <button onClick={() => runTableCommand(addColumnAfter)}>
                      <IconColInsertRight />
                      {t('ribbonInsertRight')}
                    </button>
                  </div>
                  <button
                    className="table-command-row"
                    onClick={() => canEdit && onTableDialog?.('insertCells')}
                  >
                    <IconInsertCells size={17} />
                    <span>{t('ribbonInsertCells')}</span>
                  </button>
                </div>
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupRowsCols')}</div>
            </div>
            <div className="ribbon-sep" />
            <div className="table-tool-group">
              <div className="table-tool-stack-three">
                <button className="table-command-row" disabled={!fs.canMergeCells} onClick={() => runTableCommand(mergeCells)}>
                  <IconMergeCells size={16} />
                  <span>{t('ribbonMergeCells')}</span>
                </button>
                <button className="table-command-row" onClick={() => canEdit && onTableDialog?.('splitCells')}>
                  <IconSplitCells size={16} />
                  <span>{t('ribbonSplitCells')}</span>
                </button>
                <button
                  className="table-command-row"
                  data-tip={t('ribbonSplitTableTip')}
                  disabled={!fs.canSplitTable}
                  onClick={() => runTableCommand(splitTableAtSelection())}
                >
                  <IconSplitTable size={16} />
                  <span>{t('ribbonSplitTable')}</span>
                </button>
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupMerge')}</div>
            </div>
            <div className="ribbon-sep" />
            <div className="table-tool-group">
              <div className="table-tool-row">
                <div className="table-size-inputs" key={activeCellInfo?.key ?? 'nosel'}>
                  <label>
                    {t('ribbonRowHeight')}
                    <LengthInput
                      value={activeCellInfo?.heightTwips ?? null}
                      min={0}
                      max={maxRowHeightTwips}
                      allowEmpty
                      placeholder={t('ribbonAuto')}
                      ariaLabel={t('ribbonRowHeight')}
                      onCommit={(twips) => applyRowHeight(twips)}
                    />
                  </label>
                  <label>
                    {t('ribbonColumnWidth')}
                    <LengthInput
                      value={activeCellInfo?.widthTwips ?? null}
                      min={0}
                      max={pxToTwips(sectionContentWidthPx)}
                      placeholder={t('ribbonAuto')}
                      ariaLabel={t('ribbonColumnWidth')}
                      onCommit={(twips) => applyColumnWidth(twips)}
                    />
                  </label>
                </div>
                <div className="rb-split-wrap">
                  <button
                    className={`table-command-button table-autofit-button${dropdown === 'tableAutoFit' ? ' active' : ''}`}
                    data-tip={t('ribbonAutoFit')}
                    aria-expanded={dropdown === 'tableAutoFit'}
                    onClick={() =>
                      setDropdown((current) => (current === 'tableAutoFit' ? null : 'tableAutoFit'))
                    }
                  >
                    <IconAutoFit size={18} />
                    <span className="table-command-copy">
                      <span>{t('ribbonAutoFit')}</span>
                      <small>{t(tableAutoFitLabel)}</small>
                    </span>
                    <IconCaret size={12} />
                  </button>
                  {dropdown === 'tableAutoFit' && (
                    <div data-rb-panel="" className="layout-menu table-autofit-menu">
                      {TABLE_AUTO_FIT_OPTIONS.map(([mode, label]) => (
                        <button
                          key={mode}
                          className={tableAutoFitMode === mode ? 'active' : ''}
                          onClick={() => {
                            runTableCommand(setTableAutoFit(mode, sectionContentWidthPx))
                            setDropdown(null)
                          }}
                        >
                          <IconAutoFit size={17} />
                          <span>{t(label)}</span>
                          <span className="table-menu-state" aria-hidden="true" />
                        </button>
                      ))}
                    </div>
                  )}
                </div>
                <div className="table-tool-col">
                  <button
                    className="table-command-row"
                    onClick={() => {
                      if (!canEdit) return
                      enterSelectedTable(editor.state, editor.view.dispatch)
                      distributeRowsEvenly(editor.view)
                    }}
                  >
                    <IconDistributeRows size={17} />
                    <span>{t('ribbonDistributeRows')}</span>
                  </button>
                  <button
                    className="table-command-row"
                    onClick={() =>
                      runTableCommand(distributeSelectedColumns(sectionContentWidthPx))
                    }
                  >
                    <IconDistributeColumns size={17} />
                    <span>{t('ribbonDistributeColumns')}</span>
                  </button>
                </div>
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupCellSize')}</div>
            </div>
            <div className="ribbon-sep" />
            <div className="table-tool-group">
              <div className="table-tool-row">
                <div className="cell-align-grid" role="group" aria-label={t('ribbonCellAlignment')}>
                  {CELL_ALIGN_GRID.map(([v, h, labelKey]) => (
                    <button
                      key={`${v}-${h}`}
                      className={
                        (activeCellInfo?.vAlign ?? 'top') === v && (fs.align ?? 'left') === h
                          ? 'active'
                          : ''
                      }
                      data-tip={t(labelKey)}
                      aria-label={t(labelKey)}
                      onClick={() => runTableCommand(setCellAlignment(v, h))}
                    >
                      <IconCellAlign v={v} h={h} size={16} />
                    </button>
                  ))}
                </div>
                <div className="table-tool-col">
                  <div className="rb-split-wrap">
                    <button
                      className={`table-command-row table-command-row-caret${dropdown === 'cellTextDirection' ? ' active' : ''}`}
                      data-tip={t('ribbonTextDirection')}
                      aria-expanded={dropdown === 'cellTextDirection'}
                      onClick={() =>
                        setDropdown((current) =>
                          current === 'cellTextDirection' ? null : 'cellTextDirection',
                        )
                      }
                    >
                      <IconTextDirection size={17} />
                      <span>{t('ribbonTextDirection')}</span>
                      <IconCaret size={12} />
                    </button>
                    {dropdown === 'cellTextDirection' && (
                      <div data-rb-panel="" className="layout-menu table-autofit-menu">
                        {CELL_TEXT_DIRECTIONS.map(([dir, labelKey]) => (
                          <button
                            key={dir}
                            className={(fs.cellTextDirection ?? 'lrTb') === dir ? 'active' : ''}
                            onClick={() => {
                              runTableCommand(setCellTextDirection(dir))
                              setDropdown(null)
                            }}
                          >
                            <IconTextDirection size={17} />
                            <span>{t(labelKey)}</span>
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                  <button
                    className="table-command-row"
                    onClick={() => {
                      setDropdown(null)
                      if (canEdit) onTableDialog?.('cellMargins')
                    }}
                  >
                    <IconCellMargins size={17} />
                    <span>{t('ribbonCellMarginsCmd')}</span>
                  </button>
                </div>
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupAlignment')}</div>
            </div>
            <div className="ribbon-sep" />
            <div className="table-tool-group">
              <div className="table-tool-row">
                <button
                  className={tableHeader.active ? 'table-tool-button active' : 'table-tool-button'}
                  disabled={!tableHeader.enabled}
                  aria-pressed={tableHeader.active}
                  onClick={() => runTableCommand(toggleRepeatHeaderRows())}
                >
                  <IconRepeatHeader size={17} />
                  {t('ribbonRepeatHeaderRows')}
                </button>
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupData')}</div>
            </div>
          </div>
        ) : tab === 'home' ? (
          <>
            {/* ---- Clipboard ---- */}
            <div className="ribbon-group">
              <div className="ribbon-group-items">
                <div className="rb-split-wrap rb-big-split">
                  <button
                    className="rb-big"
                    disabled={!canEdit}
                    aria-label={t('ribbonPaste')}
                    onClick={() => pasteAs()}
                  >
                    <span className="rb-big-icon">
                      <IconPaste size={24} />
                    </span>
                    <span>{t('ribbonPaste')}</span>
                  </button>
                  <button
                    className={`rb-big-split-caret ${dropdown === 'paste' ? 'active' : ''}`}
                    data-tip={t('ribbonPaste')}
                    disabled={!canEdit}
                    aria-label={t('ribbonPaste')}
                    aria-haspopup="menu"
                    aria-expanded={dropdown === 'paste'}
                    data-testid="ribbon-paste-menu"
                    onClick={() => setDropdown((v) => (v === 'paste' ? null : 'paste'))}
                  >
                    <IconCaret />
                  </button>
                  {dropdown === 'paste' && (
                    <div data-rb-panel="" className="paste-menu as-v2-menu" role="menu">
                      <button
                        className="as-v2-menu-item"
                        role="menuitem"
                        onClick={() => pasteAs('source')}
                      >
                        <span className="as-v2-menu-icon" aria-hidden="true">
                          <IconPasteSource size={16} />
                        </span>
                        <span className="as-v2-menu-label">{t('appPasteKeepSource')}</span>
                      </button>
                      <button
                        className="as-v2-menu-item"
                        role="menuitem"
                        onClick={() => pasteAs('merge')}
                      >
                        <span className="as-v2-menu-icon" aria-hidden="true">
                          <IconPasteMerge size={16} />
                        </span>
                        <span className="as-v2-menu-label">{t('appPasteMergeFormat')}</span>
                      </button>
                      <button
                        className="as-v2-menu-item"
                        role="menuitem"
                        onClick={() => pasteAs('text')}
                      >
                        <span className="as-v2-menu-icon" aria-hidden="true">
                          <IconPasteText size={16} />
                        </span>
                        <span className="as-v2-menu-label">{t('appPasteTextOnly')}</span>
                      </button>
                      <div className="as-v2-menu-sep" role="separator" />
                      <button
                        className="as-v2-menu-item"
                        role="menuitem"
                        onClick={() => {
                          setDropdown(null)
                          setPasteSpecial(true)
                        }}
                      >
                        <span className="as-v2-menu-icon" aria-hidden="true" />
                        <span className="as-v2-menu-label">{t('ribbonPasteSpecial')}</span>
                      </button>
                      {onPasteDefaults && (
                        <button
                          className="as-v2-menu-item"
                          role="menuitem"
                          onClick={() => {
                            setDropdown(null)
                            onPasteDefaults()
                          }}
                        >
                          <span className="as-v2-menu-icon" aria-hidden="true" />
                          <span className="as-v2-menu-label">{t('ribbonSetDefaultPaste')}</span>
                        </button>
                      )}
                    </div>
                  )}
                  {pasteSpecial &&
                    createPortal(
                      <PasteSpecialDialog editor={ed} onClose={() => setPasteSpecial(false)} />,
                      document.body,
                    )}
                </div>
                <div className="rb-col">
                  <button
                    className="rb-small"
                    disabled={!canEdit}
                    data-tip={t('ribbonCutTip')}
                    aria-label={t('ribbonCutTip')}
                    onClick={() => clipboard('cut')}
                  >
                    <IconCut />
                  </button>
                  <button
                    className="rb-small"
                    disabled={!hasDoc}
                    data-tip={t('ribbonCopyTip')}
                    aria-label={t('ribbonCopyTip')}
                    onClick={() => clipboard('copy')}
                  >
                    <IconCopy />
                  </button>
                  <button
                    className={`rb-small ${painter ? 'active' : ''}`}
                    disabled={!canEdit || !!sub}
                    aria-pressed={!!painter}
                    data-tip={painter ? t('ribbonPainterActiveTip') : t('ribbonPainterTip')}
                    aria-label={painter ? t('ribbonPainterActiveTip') : t('ribbonPainterTip')}
                    onClick={onPainterClick}
                    onDoubleClick={onPainterDoubleClick}
                  >
                    <IconFormatPainter />
                  </button>
                </div>
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupClipboard')}</div>
            </div>

            <div className="ribbon-sep" />

            {/* ---- Font ---- */}
            <div className="ribbon-group">
              <div className="ribbon-group-items rb-font-group">
                <div className="rb-row">
                  {/* Editable combobox (free-typed input + full preset dropdown): real
                      documents use fonts and sizes outside any fixed list (GB/T 9704
                      fonts, half sizes like 13.5pt) */}
                  <div className="rb-split-wrap" onPointerDown={markComboPress}>
                    <input
                      ref={fontInputRef}
                      className="rb-select rb-font-family"
                      disabled={!canEdit}
                      value={fontDraft ?? currentFont}
                      aria-label={t('ribbonFontFamilyTip')}
                      data-tip={t('ribbonFontFamilyTip')}
                      aria-autocomplete="both"
                      onChange={onFontTyped}
                      onKeyDown={onFontKeyDown}

                      onFocus={(e) => {
                        e.currentTarget.select()
                        setInactiveSelectionShown(ed, true)
                      }}
                      onBlur={() => onComboBlur(resetFontBox, 'fontFamily')}
                    />
                    <button
                      className="rb-caret rb-combo-caret"
                      disabled={!canEdit}
                      data-tip={t('ribbonFontFamilyTip')}
                      aria-label={t('ribbonFontFamilyTip')}
                      onClick={() => {
                        if (dropdown !== 'fontFamily') loadSystemFonts()
                        setDropdown((v) => (v === 'fontFamily' ? null : 'fontFamily'))
                      }}
                    >
                      <IconCaret />
                    </button>
                    {dropdown === 'fontFamily' && (
                      <div
                        data-rb-panel=""
                        className="spacing-menu rb-font-family-menu as-v2-menu"
                        ref={fontMenuWindow.ref}
                        onScroll={fontMenuWindow.onScroll}
                      >
                        {(['b', 's'] as const).map((section) => {
                          const items = fontMenuItems.filter((it) => it.section === section)
                          if (items.length === 0) return null
                          const offset = section === 'b' ? 0 : fontFamilies.length
                          return (
                            <div key={section}>
                              <div className="rb-menu-group-label">
                                {t(section === 'b' ? 'ribbonFontsCommon' : 'ribbonFontsSystem')}
                              </div>
                              {items.map((it, i) => (
                                <button
                                  key={it.key}
                                  data-font-key={it.key}
                                  className={`${it.name === currentFont ? 'active' : ''}${
                                    it.key === fontHighlight ? ' kbd-focus' : ''
                                  }`}

                                  style={{
                                    fontFamily:
                                      isSymbolFontFamily(it.name) ||
                                      !fontMenuWindow.inWindow(offset + i)
                                        ? undefined
                                        : cssFontFamily(it.name),
                                  }}
                                  onClick={() => setFont(it.name)}
                                >
                                  {it.name}
                                </button>
                              ))}
                            </div>
                          )
                        })}
                      </div>
                    )}
                  </div>
                  <div className="rb-split-wrap" onPointerDown={markComboPress}>
                    <input
                      className="rb-select rb-font-size"
                      type="text"
                      inputMode="decimal"
                      disabled={!canEdit}
                      value={
                        sizeDraft ?? (fs.fontSizeMixed ? '' : fontSizeLabel(currentSize, lang))
                      }
                      aria-label={t('ribbonFontSizeTip')}
                      data-tip={t('ribbonFontSizeTip')}
                      onChange={(e) => setSizeDraft(e.currentTarget.value)}
                      onKeyDown={(e) => {
                        if (e.nativeEvent.isComposing) return
                        if (e.key === 'Enter') {
                          e.preventDefault()
                          commitSize(e.currentTarget.value)
                        } else if (e.key === 'Escape') {
                          e.preventDefault()
                          e.stopPropagation()
                          setSizeDraft(null)
                          setDropdown(null)
                          chain().run()
                        }
                      }}
                      onFocus={(e) => {
                        e.currentTarget.select()
                        setInactiveSelectionShown(ed, true)
                      }}
                      onBlur={() => onComboBlur(() => setSizeDraft(null), 'fontSize')}
                    />
                    <button
                      className="rb-caret rb-combo-caret"
                      disabled={!canEdit}
                      data-tip={t('ribbonFontSizeTip')}
                      aria-label={t('ribbonFontSizeTip')}
                      onClick={() => setDropdown((v) => (v === 'fontSize' ? null : 'fontSize'))}
                    >
                      <IconCaret />
                    </button>
                    {dropdown === 'fontSize' && (
                      <div data-rb-panel="" className="spacing-menu rb-font-size-menu as-v2-menu">
                        {fontSizeOptions(lang).map((o) => (
                          <button
                            key={o.name}
                            className={
                              !fs.fontSizeMixed &&
                              Math.round(o.pt * 2) === Math.round(currentSize * 2)
                                ? 'active'
                                : ''
                            }
                            onClick={() => setTextStyle({ sizeHalfPoints: Math.round(o.pt * 2) })}
                          >
                            {o.name}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                  <button
                    className="rb-icon"
                    disabled={!canEdit}
                    data-tip={t('ribbonGrowFont')}
                    aria-label={t('ribbonGrowFont')}
                    onClick={() => stepFontSize(1)}
                  >
                    <IconGrowFont />
                  </button>
                  <button
                    className="rb-icon"
                    disabled={!canEdit}
                    data-tip={t('ribbonShrinkFont')}
                    aria-label={t('ribbonShrinkFont')}
                    onClick={() => stepFontSize(-1)}
                  >
                    <IconShrinkFont />
                  </button>
                  <span className="rb-mini-sep" />
                  <div className="rb-split-wrap">
                    <button
                      className="rb-icon"
                      disabled={!canEdit}
                      data-tip={t('ribbonChangeCase')}
                      aria-label={t('ribbonChangeCase')}
                      onClick={() => setDropdown((v) => (v === 'case' ? null : 'case'))}
                    >
                      <IconChangeCase />
                      <span className="rb-caret-inline">
                        <IconCaret />
                      </span>
                    </button>
                    {dropdown === 'case' && (
                      <div data-rb-panel="" className="spacing-menu case-menu as-v2-menu">
                        <button onClick={() => changeCase('sentence')}>
                          {t('ribbonCaseSentence')}
                        </button>
                        <button onClick={() => changeCase('lower')}>{t('ribbonCaseLower')}</button>
                        <button onClick={() => changeCase('upper')}>{t('ribbonCaseUpper')}</button>
                        <button onClick={() => changeCase('title')}>{t('ribbonCaseTitle')}</button>
                        <button onClick={() => changeCase('toggle')}>
                          {t('ribbonCaseToggle')}
                        </button>
                        {WIDTH_CASE_LANGS.has(lang) && (
                          <>
                            <button onClick={() => changeCase('halfWidth')}>
                              {t('ribbonCaseHalfWidth')}
                            </button>
                            <button onClick={() => changeCase('fullWidth')}>
                              {t('ribbonCaseFullWidth')}
                            </button>
                          </>
                        )}
                      </div>
                    )}
                  </div>
                  <button
                    className="rb-icon"
                    disabled={!canEdit}
                    data-tip={t('ribbonClearFormatting')}
                    aria-label={t('ribbonClearFormatting')}
                    onClick={() => clearAllFormatting(editor, sub, styles)}
                  >
                    <IconClearFormat />
                  </button>
                </div>
                <div className="rb-row">
                  {markBtn('bold', fs.bold, t('ribbonBoldTip'), <b>B</b>)}
                  {markBtn('italic', fs.italic, t('ribbonItalicTip'), <i>I</i>)}
                  {markBtn('underline', fs.underline, t('ribbonUnderlineTip'), <u>U</u>)}
                  {markBtn('strike', fs.strike, t('ribbonStrikethrough'), <s>ab</s>)}
                  <button
                    className={`rb-icon ${fs.vertAlign === 'subscript' ? 'active' : ''}`}
                    disabled={!canEdit}
                    data-tip={t('ribbonSubscript')}
                    aria-label={t('ribbonSubscript')}
                    onClick={() => toggleVertAlign('subscript')}
                  >
                    <IconSubscript />
                  </button>
                  <button
                    className={`rb-icon ${fs.vertAlign === 'superscript' ? 'active' : ''}`}
                    disabled={!canEdit}
                    data-tip={t('ribbonSuperscript')}
                    aria-label={t('ribbonSuperscript')}
                    onClick={() => toggleVertAlign('superscript')}
                  >
                    <IconSuperscript />
                  </button>
                  <span className="rb-mini-sep" />
                  {/* highlight: main button applies pen color, caret opens palette */}
                  <div className="rb-split-wrap">
                    <button
                      className={`rb-icon rb-color-btn ${fs.highlight ? 'active' : ''}`}
                      disabled={!canEdit}
                      data-tip={t('ribbonTextHighlightColor')}
                      aria-label={t('ribbonTextHighlightColor')}
                      onClick={() =>
                        setTextStyle({
                          highlight: fs.highlight === penHighlight ? null : penHighlight,
                        })
                      }
                    >
                      <span className="rb-color-glyph rb-color-glyph-svg">
                        <IconHighlight />
                        <span
                          className="rb-color-bar"
                          style={{ background: HIGHLIGHT_CSS[penHighlight] }}
                        />
                      </span>
                    </button>
                    <button
                      className={`rb-caret rb-color-caret${dropdown === 'highlight' ? ' active' : ''}`}
                      disabled={!canEdit}
                      data-tip={t('ribbonTextHighlightColor')}
                      aria-label={t('ribbonTextHighlightColor')}
                      aria-haspopup="menu"
                      onClick={() => setDropdown((v) => (v === 'highlight' ? null : 'highlight'))}
                    >
                      <IconCaret />
                    </button>
                    {dropdown === 'highlight' && (
                      <div
                        data-rb-panel=""
                        className="color-palette color-palette-highlight color-palette-highlight-word"
                      >
                        <div className="color-section-title color-highlight-title">
                          {t('ribbonHighlightColors')}
                        </div>
                        <div className="color-highlight-grid">
                          {HIGHLIGHTS.map((h) => (
                            <button
                              key={h}
                              className={`color-swatch color-highlight-swatch ${fs.highlight === h ? 'selected' : ''}`}
                              data-tip={h}
                              aria-label={h}
                              style={{ background: HIGHLIGHT_CSS[h] }}
                              onClick={() => {
                                setPenHighlight(h)
                                setTextStyle({ highlight: h })
                              }}
                            />
                          ))}
                        </div>
                        <button
                          className={`color-none color-highlight-none ${!fs.highlight ? 'selected' : ''}`}
                          onClick={() => setTextStyle({ highlight: null })}
                        >
                          {t('ribbonNoColor')}
                        </button>
                      </div>
                    )}
                  </div>
                  {/* font color: main button applies pen color, caret opens palette */}
                  <div className="rb-split-wrap">
                    <button
                      className="rb-icon rb-color-btn"
                      disabled={!canEdit}
                      data-tip={t('ribbonFontColor')}
                      aria-label={t('ribbonFontColor')}
                      onClick={() => setTextStyle({ color: penColor })}
                    >
                      <span className="rb-color-glyph rb-color-glyph-svg">
                        <IconFontColorA />
                        <span
                          className="rb-color-bar"
                          style={{ background: `#${penColor ?? '000000'}` }}
                        />
                      </span>
                    </button>
                    <button
                      className={`rb-caret rb-color-caret${dropdown === 'color' ? ' active' : ''}`}
                      disabled={!canEdit}
                      data-tip={t('ribbonFontColor')}
                      aria-label={t('ribbonFontColor')}
                      aria-haspopup="menu"
                      onClick={() => setDropdown((v) => (v === 'color' ? null : 'color'))}
                    >
                      <IconCaret />
                    </button>
                    {dropdown === 'color' && (
                      <RibbonColorPalette
                        current={fs.textColor}
                        noneLabel={t('ribbonAutomatic')}
                        onPick={(hex) => {
                          if (!hex) {
                            setPenColor(null)
                            setTextStyle({ color: null })
                          } else {
                            setPenColor(hex)
                            setTextStyle({ color: hex })
                          }
                        }}
                      />
                    )}
                  </div>
                </div>
              </div>
              <div className="ribbon-group-label">{t('ribbonFontFamilyTip')}</div>
            </div>

            <div className="ribbon-sep" />

            {/* ---- Paragraph ---- */}
            <div className="ribbon-group">
              <div className="ribbon-group-items rb-font-group">
                <div className="rb-row">
                  <div className="rb-split-wrap">
                    <button
                      className={`rb-icon ${fs.listBullet ? 'active' : ''}`}
                      disabled={!canEdit}
                      data-tip={t('ribbonBullets')}
                      aria-label={t('ribbonBullets')}
                      onClick={() => toggleList('bullet')}
                    >
                      <IconBullets />
                    </button>
                    <button
                      className={`rb-caret${dropdown === 'bulletLib' ? ' active' : ''}`}
                      disabled={!canEdit || !!sub}
                      data-tip={t('ribbonBullets')}
                      aria-label={t('ribbonBullets')}
                      onClick={() => setDropdown((v) => (v === 'bulletLib' ? null : 'bulletLib'))}
                    >
                      <IconCaret />
                    </button>
                    {dropdown === 'bulletLib' && (
                      <div data-rb-panel="" className="layout-menu list-gallery list-gallery-word">
                        {presetSection(
                          'ribbonRecentBullets',
                          recentListPresets?.bullets,
                          'bullets',
                          bulletPreview,
                        )}
                        <div className="list-gallery-title">{t('ribbonBulletLibTitle')}</div>
                        <button
                          className={`list-gallery-card list-gallery-none${!fs.listBullet && !fs.listOrdered ? ' selected' : ''}`}
                          onClick={() => {
                            clearList()
                            setDropdown(null)
                          }}
                        >
                          {t('ribbonListNone')}
                        </button>
                        {BULLET_LIBRARY.map((glyph) => (
                          <button
                            key={glyph}
                            className="list-gallery-card list-gallery-glyph"
                            onClick={() => {
                              applyListPreset(bulletPresetLevels(glyph), 'bullets')
                              setDropdown(null)
                            }}
                          >
                            {glyph}
                          </button>
                        ))}
                        {presetSection(
                          'ribbonDocumentBullets',
                          documentListPresets?.bullets,
                          'bullets',
                          bulletPreview,
                        )}
                        {listLevelRow}
                        <button
                          className="list-gallery-define"
                          onClick={() => {
                            onListDialog?.('bullet')
                            setDropdown(null)
                          }}
                        >
                          {t('ribbonDefineNewBullet')}…
                        </button>
                      </div>
                    )}
                  </div>
                  <div className="rb-split-wrap">
                    <button
                      className={`rb-icon ${fs.listOrdered ? 'active' : ''}`}
                      disabled={!canEdit}
                      data-tip={t('ribbonNumbering')}
                      aria-label={t('ribbonNumbering')}
                      onClick={() => toggleList('ordered')}
                    >
                      <IconNumbered />
                    </button>
                    <button
                      className={`rb-caret${dropdown === 'numberLib' ? ' active' : ''}`}
                      disabled={!canEdit || !!sub}
                      data-tip={t('ribbonNumbering')}
                      aria-label={t('ribbonNumbering')}
                      onClick={() => setDropdown((v) => (v === 'numberLib' ? null : 'numberLib'))}
                    >
                      <IconCaret />
                    </button>
                    {dropdown === 'numberLib' && (
                      <div data-rb-panel="" className="layout-menu list-gallery list-gallery-word">
                        {presetSection(
                          'ribbonRecentNumbers',
                          recentListPresets?.numbers,
                          'numbers',
                          numberPreview,
                        )}
                        <div className="list-gallery-title">{t('ribbonNumberLibTitle')}</div>
                        <button
                          className={`list-gallery-card list-gallery-none${!fs.listBullet && !fs.listOrdered ? ' selected' : ''}`}
                          onClick={() => {
                            clearList()
                            setDropdown(null)
                          }}
                        >
                          {t('ribbonListNone')}
                        </button>
                        {NUMBER_LIBRARY.map((n, i) => {
                          const levels = numberPresetLevels(n.numFmt, n.pattern)
                          return (
                            <button
                              key={i}
                              className="list-gallery-card list-gallery-preview"
                              onClick={() => {
                                applyListPreset(levels, 'numbers')
                                setDropdown(null)
                              }}
                            >
                              {numberPreview(levels)}
                            </button>
                          )
                        })}
                        {presetSection(
                          'ribbonDocumentNumbers',
                          documentListPresets?.numbers,
                          'numbers',
                          numberPreview,
                        )}
                        {listLevelRow}
                        <button
                          className="list-gallery-define"
                          onClick={() => {
                            onListDialog?.('number')
                            setDropdown(null)
                          }}
                        >
                          {t('ribbonDefineNewNumber')}…
                        </button>
                        <button
                          className="list-gallery-define"
                          disabled={!fs.listOrdered}
                          onClick={() => {
                            onListDialog?.('value')
                            setDropdown(null)
                          }}
                        >
                          {t('ribbonSetNumberingValue')}…
                        </button>
                      </div>
                    )}
                  </div>
                  <div className="rb-split-wrap">
                    <button
                      className="rb-icon"
                      disabled={!canEdit || !!sub}
                      data-tip={t('ribbonMultilevelTip')}
                      aria-label={t('ribbonMultilevelTip')}
                      onClick={() => setDropdown((v) => (v === 'multiLib' ? null : 'multiLib'))}
                    >
                      <IconMultilevel />
                    </button>
                    {dropdown === 'multiLib' && (
                      <div data-rb-panel="" className="layout-menu list-gallery list-gallery-multi">
                        {presetSection(
                          'ribbonRecentLists',
                          recentListPresets?.multi,
                          'multi',
                          multiPreview,
                        )}
                        <div className="list-gallery-title">{t('ribbonListLibraryTitle')}</div>
                        {MULTILEVEL_LIBRARY.map((levels, i) => (
                          <button
                            key={i}
                            className="list-gallery-card list-gallery-card-multi"
                            onClick={() => {
                              applyListPreset(levels, 'multi')
                              setDropdown(null)
                            }}
                          >
                            {multiPreview(levels)}
                          </button>
                        ))}
                        {presetSection(
                          'ribbonDocumentLists',
                          documentListPresets?.multi,
                          'multi',
                          multiPreview,
                        )}
                        {listLevelRow}
                        <button
                          className="list-gallery-define"
                          onClick={() => {
                            onListDialog?.('multi')
                            setDropdown(null)
                          }}
                        >
                          {t('ribbonDefineNewList')}…
                        </button>
                      </div>
                    )}
                  </div>
                  <span className="rb-mini-sep" />
                  <button
                    className="rb-icon"
                    disabled={!canEdit}
                    data-tip={t('ribbonDecreaseIndent')}
                    aria-label={t('ribbonDecreaseIndent')}
                    onClick={() => changeIndent(-1)}
                  >
                    <IconIndentDec />
                  </button>
                  <button
                    className="rb-icon"
                    disabled={!canEdit}
                    data-tip={t('ribbonIncreaseIndent')}
                    aria-label={t('ribbonIncreaseIndent')}
                    onClick={() => changeIndent(1)}
                  >
                    <IconIndentInc />
                  </button>
                  <span className="rb-mini-sep" />
                  <button
                    className={`rb-icon ${showMarks ? 'active' : ''}`}
                    disabled={!hasDoc}
                    data-tip={t('ribbonShowMarks')}
                    aria-label={t('ribbonShowMarks')}
                    onClick={() => onShowMarks(!showMarks)}
                  >
                    <IconPilcrow />
                  </button>
                </div>
                <div className="rb-row">
                  <button
                    className={`rb-icon ${activeAlign === 'left' ? 'active' : ''}`}
                    disabled={!canEdit}
                    data-tip={t('ribbonAlignLeftTip')}
                    aria-label={t('ribbonAlignLeftTip')}
                    onClick={() => setSelectionAlign(ed, 'left')}
                  >
                    <IconAlignLeft />
                  </button>
                  <button
                    className={`rb-icon ${activeAlign === 'center' ? 'active' : ''}`}
                    disabled={!canEdit}
                    data-tip={t('ribbonAlignCenterTip')}
                    aria-label={t('ribbonAlignCenterTip')}
                    onClick={() => setSelectionAlign(ed, 'center')}
                  >
                    <IconAlignCenter />
                  </button>
                  <button
                    className={`rb-icon ${activeAlign === 'right' ? 'active' : ''}`}
                    disabled={!canEdit}
                    data-tip={t('ribbonAlignRightTip')}
                    aria-label={t('ribbonAlignRightTip')}
                    onClick={() => setSelectionAlign(ed, 'right')}
                  >
                    <IconAlignRight />
                  </button>
                  <button
                    className={`rb-icon ${activeAlign === 'justify' ? 'active' : ''}`}
                    disabled={!canEdit}
                    data-tip={t('ribbonJustifyTip')}
                    aria-label={t('ribbonJustifyTip')}
                    onClick={() => setSelectionAlign(ed, 'justify')}
                  >
                    <IconAlignJustify />
                  </button>
                  {showDirection && (
                    <>
                      <span className="rb-mini-sep" />
                      <button
                        className={`rb-icon ${!fs.bidi ? 'active' : ''}`}
                        disabled={!canEdit || !!sub}
                        data-tip={t('ribbonDirLtrTip')}
                        aria-label={t('ribbonDirLtrTip')}
                        onClick={() => setParagraphDirection(editor, 'ltr')}
                      >
                        <IconDirLtr />
                      </button>
                      <button
                        className={`rb-icon ${fs.bidi ? 'active' : ''}`}
                        disabled={!canEdit || !!sub}
                        data-tip={t('ribbonDirRtlTip')}
                        aria-label={t('ribbonDirRtlTip')}
                        onClick={() => setParagraphDirection(editor, 'rtl')}
                      >
                        <IconDirRtl />
                      </button>
                    </>
                  )}
                  <span className="rb-mini-sep" />
                  <div className="rb-split-wrap">
                    <button
                      className={`rb-icon ${activeSpacing ? 'active' : ''}`}
                      disabled={!canEdit}
                      data-tip={t('ribbonLineSpacing')}
                      aria-label={t('ribbonLineSpacing')}
                      onClick={() => setDropdown((v) => (v === 'spacing' ? null : 'spacing'))}
                    >
                      <IconLineSpacing />
                      <span className="rb-caret-inline">
                        <IconCaret />
                      </span>
                    </button>
                    {dropdown === 'spacing' && (
                      <div data-rb-panel="" className="spacing-menu as-v2-menu">
                        {LINE_SPACINGS.map((s) => (
                          <button
                            key={s}
                            className={activeSpacing === s ? 'active' : ''}

                            onClick={() =>
                              setParaAttr({ lineSpacing: s, lineRule: null, lineRawTwips: null })
                            }
                          >
                            {s.toFixed(2).replace(/0+$/, '').replace(/\.$/, '.0')}
                          </button>
                        ))}
                        <div className="spacing-menu-sep" />
                        <button onClick={() => toggleParaSpace('spaceBefore')}>
                          {t(
                            fs.spaceBefore > 0 ? 'ribbonRemoveSpaceBefore' : 'ribbonAddSpaceBefore',
                          )}
                        </button>
                        <button onClick={() => toggleParaSpace('spaceAfter')}>
                          {t(fs.spaceAfter > 0 ? 'ribbonRemoveSpaceAfter' : 'ribbonAddSpaceAfter')}
                        </button>
                        {onParagraphDialog && (
                          <button
                            onClick={() => {
                              setDropdown(null)
                              onParagraphDialog()
                            }}
                          >
                            {t('ribbonLineSpacingOptions')}
                          </button>
                        )}
                      </div>
                    )}
                  </div>
                  <div className="rb-split-wrap">
                    <button
                      className={`rb-icon ${fs.shadingFill ? 'active' : ''}`}
                      disabled={!canEdit}
                      data-tip={t('ribbonParagraphShading')}
                      aria-label={t('ribbonParagraphShading')}
                      onClick={() => setDropdown((v) => (v === 'shading' ? null : 'shading'))}
                    >
                      <IconShading />
                      <span className="rb-caret-inline">
                        <IconCaret />
                      </span>
                    </button>
                    {dropdown === 'shading' && (
                      <RibbonColorPalette
                        current={fs.shadingFill}
                        noneLabel={t('ribbonNoColor')}
                        onPick={(hex) => {
                          setParaAttr({ shadingFill: hex })
                          setDropdown(null)
                        }}
                      />
                    )}
                  </div>
                  <div className="rb-split-wrap">
                    <button
                      className={`rb-icon ${fs.paraBorders ? 'active' : ''}`}
                      disabled={!canEdit}
                      data-tip={t('ribbonParagraphBorders')}
                      aria-label={t('ribbonParagraphBorders')}
                      onClick={() => setDropdown((v) => (v === 'borders' ? null : 'borders'))}
                    >
                      <IconBorderAll />
                      <span className="rb-caret-inline">
                        <IconCaret />
                      </span>
                    </button>
                    {dropdown === 'borders' && (
                      <div data-rb-panel="" className="spacing-menu borders-menu as-v2-menu">
                        <button onClick={() => applyHomeBorders('b')}>
                          {t('ribbonBorderBottom')}
                        </button>
                        <button onClick={() => applyHomeBorders('t')}>
                          {t('ribbonBorderTop')}
                        </button>
                        <button onClick={() => applyHomeBorders('l')}>
                          {t('ribbonBorderLeft')}
                        </button>
                        <button onClick={() => applyHomeBorders('r')}>
                          {t('ribbonBorderRight')}
                        </button>
                        <button onClick={() => applyHomeBorders('tblr')}>
                          {t('ribbonBorderBox')}
                        </button>
                        <button onClick={() => applyHomeBorders(null)}>
                          {t('ribbonNoBorders')}
                        </button>
                      </div>
                    )}
                  </div>
                </div>
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupParagraph')}</div>
            </div>

            <div className="ribbon-sep" />

            {/* ---- Styles ---- */}
            <div className="ribbon-group ribbon-group-styles">
              <div className="ribbon-group-items rb-split-wrap style-gallery-wrap">
                <button
                  className={`rb-big rb-styles-gallery${dropdown === 'styleGallery' ? ' active' : ''}`}
                  disabled={!canEdit}
                  aria-haspopup="menu"
                  aria-expanded={dropdown === 'styleGallery'}
                  data-tip={t('ribbonStylesTip')}
                  onClick={() => setDropdown((v) => (v === 'styleGallery' ? null : 'styleGallery'))}
                >
                  <span className="rb-big-icon rb-styles-gallery-icon">
                    <IconStyles size={24} />
                    <span className="rb-caret-inline">
                      <IconCaret />
                    </span>
                  </span>
                  <span>{t('ribbonGroupStyles')}</span>
                </button>
                {dropdown === 'styleGallery' && (
                  <div data-rb-panel="" className="style-gallery-menu">
                    <div className="style-gallery-grid">{renderStyleCards(true)}</div>
                    <button
                      className="style-gallery-clear"
                      onClick={() => {
                        clearAllFormatting(editor, sub, styles)
                        setDropdown(null)
                      }}
                    >
                      <IconClearFormat />
                      {t('ribbonClearFormatting')}
                    </button>
                  </div>
                )}
                <button
                  className={`rb-big rb-styles-pane${showStylesPane ? ' active' : ''}`}
                  disabled={!hasDoc}
                  aria-pressed={!!showStylesPane}
                  data-tip={t('ribbonStylesPaneTip')}
                  onClick={() => onShowStylesPane?.(!showStylesPane)}
                >
                  <span className="rb-big-icon">
                    <IconStylesPane />
                  </span>
                  <span>{t('ribbonStylesPane')}</span>
                </button>
              </div>
              <div className="ribbon-group-label">{t('ribbonGroupStyles')}</div>
            </div>

            {/* Editing group is Word for Windows only; Word for Mac keeps Find in the search field */}
            {!IS_MAC && (
              <>
                <div className="ribbon-sep" />
                <div className="ribbon-group">
                  <div className="ribbon-group-items rb-col rb-editing">
                    <button
                      className="rb-small"
                      disabled={!hasDoc}
                      data-tip={t('ribbonFindTip')}
                      onClick={() => onFind?.()}
                    >
                      <IconSearch />
                      {t('ribbonFind')}
                    </button>
                    <button
                      className="rb-small"
                      disabled={!canEdit}
                      data-tip={t('ribbonReplaceTip')}
                      onClick={() => onReplace?.()}
                    >
                      <IconReplace />
                      {t('ribbonReplace')}
                    </button>
                    <button
                      className="rb-small"
                      disabled={!hasDoc}
                      data-tip={t('ribbonSelectAllTip')}
                      onClick={() => ed.chain().focus().selectAll().run()}
                    >
                      <IconSelectAll />
                      {t('ribbonSelectAll')}
                    </button>
                  </div>
                  <div className="ribbon-group-label">{t('ribbonGroupEditing')}</div>
                </div>
              </>
            )}
          </>
        ) : tab === 'insert' ? (
          <InsertTab
            editor={editor}
            hasDoc={canEdit}
            dropdown={dropdown}
            setDropdown={setDropdown}
            header={header}
            onHeader={onHeader}
            onPageNumFormat={onPageNumFormat}
            onInsertField={onInsertField}
            footer={footer}
            onFooter={onFooter}
            onHfEdit={onHfEdit}
            canComment={canComment}
            onNewComment={onNewComment}
            isProtected={isProtected}
            commentsAllowed={commentsAllowed}
            onTableInserted={() => setTab('tableDesign')}
          />
        ) : tab === 'page' ? (
          <>
            <div ref={wordTemplateSlotRef} className="word-template-slot" />
            <LayoutTab
              editor={editor}
              hasDoc={canEdit}
              dropdown={dropdown}
              setDropdown={setDropdown}
              section={section}
              onSection={onSection}
              activeSection={activeSection}
              onInsertSectionBreak={onInsertSectionBreak}
              onPaperSizeAll={onPaperSizeAll}
              mirrorMargins={mirrorMargins}
              onMirrorMargins={onMirrorMargins}
            />
            <div className="ribbon-sep" />
            <DesignTab
              editor={editor}
              hasDoc={canEdit}
              dropdown={dropdown}
              setDropdown={setDropdown}
              pageColor={pageColor}
              onPageColor={onPageColor}
              section={section}
              onSection={onSection}
              onPageBorderAll={onPageBorderAll}
              watermark={watermark}
              watermarkStyle={watermarkStyle}
              watermarkPicture={watermarkPicture}
              watermarkDocImage={watermarkDocImage}
              onWatermark={onWatermark}
              themeFonts={themeFonts}
              onThemeFonts={onThemeFonts}
              onThemeColors={onThemeColors}
            />
          </>
        ) : tab === 'scholar' ? (
          <>
            <ReferencesTab
              editor={editor}
              hasDoc={canEdit}
              blocks={blocks}
              dropdown={dropdown}
              setDropdown={setDropdown}
              onInsertNote={onInsertNote}
              sources={sources}
              zoteroNoteFields={zoteroNoteFields}
              onAddSource={onAddSource}
              headingPages={headingPages}
            />
            <div className="ribbon-sep" />
            <MailingsTab
              editor={editor}
              hasDoc={canEdit}
              dropdown={dropdown}
              setDropdown={setDropdown}
              source={mergeSource}
              onPickSource={onPickMergeDataSource}
              onInsertField={onInsertField}
              onMerge={onMergeMailings}
            />
          </>
        ) : tab === 'review' ? (
          <>
            <ReviewTab
              editor={editor}
              hasDoc={hasDoc}
              dropdown={dropdown}
              setDropdown={setDropdown}
              onAiPreset={onAiPreset}
              commentCount={commentCount}
              openCommentCount={openCommentCount}
              resolvedCommentCount={resolvedCommentCount}
              onShowComments={onShowComments}
              canComment={canComment}
              onNewComment={onNewComment}
              commentAtCaret={commentAtCaret}
              onDeleteComment={onDeleteComment}
              onDeleteAllComments={onDeleteAllComments}
              onGotoComment={onGotoComment}
              trackChanges={trackChanges}
              onTrackChanges={onTrackChanges}
              spellcheck={spellcheck}
              onSpellcheck={onSpellcheck}
              revisionDisplay={revisionDisplay}
              onRevisionDisplay={onRevisionDisplay}
              balloonMode={balloonMode}
              onBalloonMode={onBalloonMode}
              onTrackChangesOptions={onTrackChangesOptions}
              revisionCount={revisionCount}
              onAcceptRevision={onAcceptRevision}
              onRejectRevision={onRejectRevision}
              onGotoRevision={onGotoRevision}
              revisionFilter={revisionFilter}
              onRevisionFilter={onRevisionFilter}
              revisionAuthors={revisionAuthors}
              showReviewPane={showReviewPane}
              onToggleReviewPane={onToggleReviewPane}
              isProtected={isProtected}
              commentsAllowed={commentsAllowed}
              trackChangesForced={trackChangesForced}
              protectActive={protectActive}
              onProtectDoc={onProtectDoc}
              onCompare={onCompare}
            />
            <div className="ribbon-sep" />
            <DrawTab
              hasDoc={hasDoc}
              dropdown={dropdown}
              setDropdown={setDropdown}
              tool={inkTool}
              onTool={onInkTool}
              presets={inkPresets}
              activeId={inkActiveId}
              onPresets={onInkPresets}
              onActivate={onInkActivate}
              annotationCount={inkCount}
              onClearAll={onInkClearAll}
            />
          </>
        ) : (
          <>
            <ViewTab
              hasDoc={hasDoc}
              filePath={filePath}
              zoom={zoom}
              onZoom={onZoom}
              onZoomFit={onZoomFit}
              onZoomDialog={onZoomDialog}
              darkPage={darkPage}
              onDarkPage={onDarkPage}
              showRuler={showRuler}
              onShowRuler={onShowRuler}
              showNav={showNav}
              onShowNav={onShowNav}
              viewMode={viewMode}
              onViewMode={onViewMode}
              readMode={readMode}
              onReadMode={onReadMode}
              showGrid={showGrid}
              onShowGrid={onShowGrid}
              splitView={splitView}
              onSplitView={onSplitView}
              onPagePreview={onPagePreview}
            />
            <div className="ribbon-sep" />
            <div className="ribbon-group">
              <div className="ribbon-group-items">
                <div className="rb-split-wrap">
                  <button
                    className={`rb-big${dropdown === 'convert' ? ' active' : ''}`}
                    disabled={!hasDoc}
                    data-tip={t('ribbonConvertTip')}
                    aria-expanded={dropdown === 'convert'}
                    onClick={() => setDropdown((v) => (v === 'convert' ? null : 'convert'))}
                  >
                    <span className="rb-big-icon">
                      <IconConvert size={24} />
                      <IconCaret />
                    </span>
                    <span>{t('ribbonConvert')}</span>
                  </button>
                  {dropdown === 'convert' && (
                    <div data-rb-panel="" className="spacing-menu as-v2-menu" role="menu">
                      {convertItems}
                    </div>
                  )}
                </div>
              </div>
              <div className="ribbon-group-label">{t('ribbonConvert')}</div>
            </div>
          </>
        )}
      </AdaptiveRibbonBody>

      <DocsCommandPalette
        open={cmdOpen}
        items={commandPaletteItems}
        onClose={() => setCmdOpen(false)}
      />

      {pictureDialog === 'cutout' && imageDataUrl && (
        <CutoutDialog
          dataUrl={imageDataUrl}
          onApply={(png) => {
            setPictureDialog(null)
            void applyPictureBytes(png)
          }}
          onCancel={() => setPictureDialog(null)}
        />
      )}
      {pictureDialog === 'crop' && imageDataUrl && (
        <CropDialog
          dataUrl={imageDataUrl}
          onApply={(cropped) => {
            setPictureDialog(null)
            void applyPictureBytes(cropped)
          }}
          onCancel={() => setPictureDialog(null)}
        />
      )}
    </div>
  )
}

export const Ribbon = memo(RibbonInner)
