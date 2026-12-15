import { Fragment, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import {
  ChevronDown as LucideChevronDown,
  ChevronUp as LucideChevronUp,
  PanelTopClose as LucidePanelTopClose,
  PanelTopOpen as LucidePanelTopOpen,
  Sparkles as LucideSparkles,
} from 'lucide-react'
import { flushSync } from 'react-dom'
import { handlePdfControl, type ControlRequest } from './control'
import type { CSSProperties, MouseEvent as ReactMouseEvent } from 'react'

import { GlobalWorkerOptions, getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import workerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url'
import { AiPanel } from './ai/AiPanel'
import { PdfStreamOverlay } from './ai/PdfStreamOverlay'
import { createPdfLiveAuthority } from './ai/live-authority'
import { renderPdfLivePages } from './ai/live-render'
import { pdfSelectionQuote, selectionTextHasPageGeometry } from './ai/selection-quote'
import { capturePdfSelectionPreview, isPdfPageCanvasPreviewSafe, preparePdfPreviewExcerpt } from './ai/selection-preview'
import { PdfSelectionPreview } from './ai/selection-preview-view'
import { createPdfNativeSave, pdfBytesSha256, type PdfNativeSaveSnapshot } from './ai/native-save'
import { stagePdfNativeView, type PdfStagedNativeView } from './ai/native-save-view'
import { createPdfNativeCheckpoint } from './ai/native-checkpoint'
import { PDF_FOCUS_TTL_MS, type PdfFocusSelection, type PdfFocusState } from './ai/live-focus'
import { canonicalNativeFingerprint } from '../../../../packages/electron-utils/src/agent-workspace-checkpoint-wire'
import type { AgentWorkspaceApi } from '../../../../packages/electron-utils/src/agent-workspace-wire'
import { registerAgentWorkspaceAuthority } from '../../../../packages/electron-utils/src/agent-workspace-live'
import {
  createSavedAnnotCountsLoader,
  loadSavedAnnots,
  type SavedAnnotCounts,
} from './annotation-catalog'
import {
  AUTO_OCR_PAGE_CAP,
  OcrTextLayer,
  renderPageForOcr,
  runAutoOcr,
  type AutoOcrResult,
  type AutoOcrStop,
  type OcrPageData,
} from './ocr-layer'
import type { CropRect, FileOpCanceled, FileOpResult, PdfAppDeps, RotateDelta } from './ai/tools'
import {
  MARKUP_COLORS,
  geomDispSize,
  pdfRectToCss,
  pdfToView,
  quadSetsMatch,
  quadToRect,
  selectionQuadsByPage,
  viewToPdf,
} from './annotations'
import type { LocalMarkup, PageGeom } from './annotations'
import { groupLineSpans } from './text-line'
import { DRAW_COLORS, DrawLayer, cssRgb, notePinBox } from './DrawLayer'
import { ColorPickerPopover } from './ColorPicker'
import type { DrawTool, LocalDrawing, SavedNotePin } from './DrawLayer'
import { NoteMarginColumn } from './NoteMargin'
import { createPdfSaveEditFence } from './save-edit-fence'
import { canStartHighlight, dismissEmptyNoteDraft, noteDraftBlocksSave, placeNoteDraft, type PdfNoteDraft } from './annotation-interaction'
import type { NoteMarginDraft, NoteMarginThread } from './NoteMargin'
import { flattenThread, pendingNoteKey, threadSubtree, visibleNoteThreads } from './note-threads'
import type { NoteInput, NoteThreadItem, SavedNoteAnnot } from './note-threads'
import { FormLayer } from './FormLayer'
import { checkboxWidgetAt, markRectForBox, printedBoxAt } from './form-mark-target'

const PRINT_SYSTEM_DIALOG = '\u0000system-dialog'

const IS_MAC = navigator.platform.toLowerCase().includes('mac')
const IN_TAB = new URLSearchParams(window.location.search).get('mode') === 'tab'
const PRINT_DUPLEX_MODES: PrintDuplex[] = ['simplex', 'longEdge', 'shortEdge']
import {
  buildFormCatalog,
  documentFormFeatures,
  hasXfaMarker,
  visibleFormWidgets,
  type FormCatalog,
  type FormField,
  type FormWidget,
} from './form-catalog'
import { ImageEditLayer, imageRectKey } from './ImageEditLayer'
import { RedactionLayer } from './RedactionLayer'
import type { LocalRedaction } from './RedactionLayer'
import type { LocalImageEdit } from './ImageEditLayer'
import { CropDialog, CutoutDialog, cropImagePng } from './ImageDialogs'
import { cropRect, flipPixels, multiplyAlpha } from './image-bake'
import type { CropFractions, ImageBakeOp } from './image-bake'
import { removeBackground, type PixelImage } from './cutout'
import { navAction, shouldHandleDocumentUndo } from './keyNav'
import { rowOfVisIdx, spreadRows, stepPage } from './spread'
import {
  captureViewState,
  captureZoomAnchor,
  loadViewState,
  saveViewState,
  zoomAnchorY,
} from './view-state'
import type { PdfViewState, ZoomAnchor } from './view-state'
import { LinkLayer } from './LinkLayer'
import { OutlinePanel } from './OutlinePanel'
import { CommentsPanel, type CommentEntry } from './CommentsPanel'
import { PdfReadingReview } from './PdfReadingReview'
import { ExtractionMark, ExtractionSelection, PdfExtraction } from './PdfExtraction'
import type { Region } from './extraction'
import { reviewedPageEntry, withReviewedRegions } from './search'
import type { PdfOcrReview, PdfReviewedRegion } from '../shared/ipc'
import { ComparePanel } from './ComparePanel'
import { compareDocuments, type CompareResult, type PageDiff, type PageText } from './compare-text'
import { AttachmentsPanel, type AttachmentRow } from './AttachmentsPanel'
import { noAttachmentChanges, rebaseAttachments, type AttachmentChanges } from './attachment-save'
import type { OutlineNode } from './OutlinePanel'
import {
  buildHeadingOutline,
  destTop,
  remapOutlinePages,
  remapOutlineTree,
} from './heading-outline'
import { filterPageParity, maySpoolOriginal, printPdf, type PageParity } from './print'
import { readFileBytes } from './file-bytes'
import type {
  PdfEncryptionInput,
  PdfPermissions,
  PrintDuplex,
  PrinterInfo,
  PrinterOption,
} from '../shared/ipc'
import { mayChangeProtection } from './protection-gate'
import { PasswordDialog } from './PasswordDialog'
import { PropertiesDialog } from './PropertiesDialog'
import { LinkDialog, type LinkDraft } from './LinkDialog'
import { ProtectionDialog } from './ProtectionDialog'
import { MeasureScaleDialog } from './MeasureScaleDialog'
import { formatLength, type MeasureScale } from './measure'
import { SignatureDialog, fileToCanvas } from './SignatureDialog'
import type { SignatureData } from './SignatureDialog'
import { signatureDrawingForField } from './signature-field'
import {
  collectPageBoxShapes,
  renderStaticFormMark,
  renderStaticFormText,
  type StaticFormFillKind,
} from './static-form-fill'
import { StampDialog } from './StampDialog'
import { buildStamps } from './stamps'
import type { HeaderFooterConfig, WatermarkConfig } from './stamps'
import { createSearchIndexCache, searchInIndex } from './search'
import type { SearchIndex, SearchMatch } from './search'
import { mapDocFont, type DocFontStyle } from './doc-font'
import { groupPageBlocks, reflowOverflows, type TextBlock } from './text-block'
import {
  joinBlockLines,
  mapLineRangeToBlock,
  measurePt,
  spliceBlockText,
  unifyRadicals,
  wrapText,
} from './text-wrap'
import {
  colorRunsEqual,
  colorSegments,
  colorsToRuns,
  decodeStyle,
  encodeStyle,
  mapCharColors,
  patchStyle,
  runsToColors,
  spliceCharColors,
} from './color-runs'
import type { CharStyle } from './color-runs'
import { platformShortcuts } from '@neuprose/i18n'
import {
  AdaptiveRibbonBody,
  ContextMenu,
  Dropdown,
  RibbonTabsOverflow,
  useAdaptiveRibbonTabs,
  MenuPopover,
  RibbonCheckbox,
  V2Icon,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  useDismissablePopover,
  useRibbonCollapse,
  useAiSidebarEnabled,
} from '@neuprose/ui'
import { usePdfCanvasColors } from './canvas-colors'
import { PdfModal } from './PdfModal'
import { useI18n } from './i18n/locale'
import { canRunPdfAutosave, useAutosave } from './useAutosave'
import type {
  AnnotDeleteInput,
  DrawingInput,
  FormValueInput,
  ImageEditInput,
  ImageLayer,
  MarkupType,
  MetadataInput,
  NoteEditInput,
  OutlineEntryInput,
  PageImageRef,
  PdfConvertFormat,
  StaticFormFillRecord,
  StampInput,
  TextEditInput,
  TextInsertInput,
} from '../shared/ipc'
import {
  ZOOM_STEPS,
  MIN_SCALE,
  MAX_SCALE,
  PAGE_GAP,
  SCROLL_PAD,
  SIDEBAR_W_KEY,
  SIDEBAR_CHROME,
  clampSidebarW,
  loadSidebarW,
  DOC_OPTS,
  PAPER_SIZES,
  STROKE_WIDTH,
  NOTE_MARGIN_W,
  parsePageRanges,
} from './view-config'
import type { PageSize, FitMode } from './view-config'
import { useVisibleSet, PdfPage, MarkupOverlay } from './PdfPage'
import { probePageGeometry } from './page-probe'
import { loadPdfForView } from './open-document'
import { PdfThumb, ThumbPendingOverlay } from './PdfThumb'
import type { ThumbMenu } from './PdfThumb'
import { SignDropOverlay, signPlaceK, imagePlaceK, staticFormFillPlaceK } from './SignDropOverlay'
import {
  EDIT_FONT_BY_ID,
  measureTextWidth,
  rgbToHex,
  hexToRgb,
  hexTo255,
  rgb255ToHex,
  styleRunsToKeyRuns,
  styleSegCss,
  boldCss,
  boldToken,
  keyRunsToStyleRuns,
  blockRectKey,
  blockMoveInput,
  editCarriesBlock,
  isBlockEditOf,
  patchPendingEdits,
  resolveTextEdit,
  shiftPendingEdit,
  shiftRect,
  unionCover,
  inflateCss,
  textInsertPreviewStyle,
  textEditPreviewParts,
  textEditPreviewContent,
  seedDraftColors,
  draftOwnedEditIds,
  previewsTextEdit,
  paperCss,
  textEraseKey,
  textEraseProbe,
} from './text-edit-preview'
import { samplePaperColor } from './paper-sample'
import type { LocalTextEdit, LocalTextInsert, TextDraft } from './text-edit-preview'
import { buildOcrBakeInserts } from './ocr-bake'
import { planEditOps, reduceBucket } from './edit-ops'
import type { Bucket, Op, OpContext, PlanResult } from './edit-ops'
import { rectsNear } from './edit-state'
import type {
  StampConfig,
  SavedMarkupAnnot,
  LocalAnnotDelete,
  LocalBlankPage,
  LocalNoteEdit,
  EditSnapshot,
  SavedSnapshot,
  AnnotSelection,
} from './edit-state'
import {
  IconThumbs,
  IconHighlight,
  IconUnderline,
  IconSquiggly,
  IconStrike,
  IconEditText,
  IconInk,
  IconRect,
  IconEllipse,
  IconArrow,
  IconNote,
  IconCaret,
  IconPolygon,
  IconSign,
  IconProtect,
  IconMeasure,
  IconPreviousField,
  IconNextField,
  IconCompleteForm,
  IconFormText,
  IconFormCheck,
  IconFormCross,
  IconConvertPdf,
  IconInsertImage,
  IconEditImage,
  IconLink,
  IconNight,
  IconSpread,
  IconSinglePage,
  IconWatermark,
  IconProps,
  IconRotateL,
  IconRotateR,
  IconDeletePage,
  IconExtract,
  IconInsertPdf,
  IconInsertBlank,
  IconRotateAll,
  IconReverse,
  IconSplitPdf,
  IconMergePdf,
  IconMergePages,
  IconReplacePages,
  IconSplitPages,
  IconCropPages,
  IconPageSize,
  IconFitWidth,
  IconFitPage,
  IconOutline,
  IconComments,
  IconDrawColor,
  RbCaret,
  IconSearch,
  IconPrint,
  IconUndo,
  IconRedo,
  IconSave,
  IconLayerUp,
  IconLayerDown,
  IconTrash,
  IconRotateCw,
  IconRotateCcw,
  IconSwapImage,
  IconFlipH,
  IconFlipV,
  IconCrop,
  IconCutout,
  IconOpacity,
} from './icons'

GlobalWorkerOptions.workerSrc = workerUrl

const NOTE_DRAFT_NOTICE = Symbol('noteDraftFinish')

const DRAW_TOOLS = [
  { tool: 'ink' as const, icon: IconInk, key: 'drawInk' as const },
  { tool: 'measure' as const, icon: IconMeasure, key: 'drawMeasure' as const },
  { tool: 'rect' as const, icon: IconRect, key: 'drawRect' as const },
  { tool: 'ellipse' as const, icon: IconEllipse, key: 'drawEllipse' as const },
  { tool: 'arrow' as const, icon: IconArrow, key: 'drawArrow' as const },
  { tool: 'polygon' as const, icon: IconPolygon, key: 'drawPolygon' as const },
  { tool: 'caret' as const, icon: IconCaret, key: 'drawCaret' as const },
  { tool: 'note' as const, icon: IconNote, key: 'drawNote' as const },
]

const RIBBON_TABS = [
  { id: 'home', labelKey: 'ribbonTabHome' },
  { id: 'annotate', labelKey: 'ribbonTabAnnotate' },
  { id: 'edit', labelKey: 'ribbonTabEdit' },
  { id: 'page', labelKey: 'ribbonTabPage' },
  { id: 'view', labelKey: 'ribbonTabView' },
] as const
type RibbonTab = (typeof RIBBON_TABS)[number]['id'] | 'fillForm'

interface WrittenStep {
  before: ArrayBuffer
  after: ArrayBuffer
}
interface WrittenSteps {
  undo: WrittenStep[]
  redo: WrittenStep[]
}

const MAX_WRITTEN_STEPS = 10

export default function App() {
  const { lang, t } = useI18n()
  const collapse = useRibbonCollapse('neuprose-pdf-ribbon-collapsed', {
    collapse: t('ribbonCollapse'),
    expand: t('ribbonExpand'),

    compact: t('ribbonCompact'),
    expandFull: t('ribbonExpand'),
  })
  const [doc, setDoc] = useState<PDFDocumentProxy | null>(null)
  const [filePath, setFilePath] = useState('')
  const [status, setStatus] = useState<'loading' | 'error' | 'empty' | 'password' | 'ready'>(
    'loading',
  )
  const [sizes, setSizes] = useState<PageSize[]>([])

  const [failedPages, setFailedPages] = useState<Set<number>>(new Set())

  const [openError, setOpenError] = useState<string | null>(null)

  const [blankPages, setBlankPages] = useState<LocalBlankPage[]>([])
  const blankPagesRef = useRef(blankPages)
  blankPagesRef.current = blankPages
  const commitBlankPages = (next: LocalBlankPage[]) => {
    blankPagesRef.current = next
    setBlankPages(next)
  }
  const allSizes = useMemo(() => {
    if (blankPages.length === 0) return sizes
    const table = [...sizes]
    for (const b of blankPages)
      table[b.input.pageIndex] = { width: b.input.width, height: b.input.height }
    return table
  }, [sizes, blankPages])
  const isBlankPage = (origIdx: number) => origIdx >= sizes.length

  const blankSizeNow = (origIdx: number): PageSize | undefined => {
    const b = blankPagesRef.current.find((x) => x.input.pageIndex === origIdx)
    return b ? { width: b.input.width, height: b.input.height } : undefined
  }
  const pageCountNow = () => sizes.length + blankPagesRef.current.length
  const [pageOrigins, setPageOrigins] = useState<[number, number][]>([])
  const [pageUserUnits, setPageUserUnits] = useState<number[]>([])
  const [baseRots, setBaseRots] = useState<number[]>([])
  const [scale, setScale] = useState(1)
  const [currentPage, setCurrentPage] = useState(1)
  const [pageInput, setPageInput] = useState('1')
  const [sidebar, setSidebar] = useState<
    'thumbs' | 'outline' | 'comments' | 'compare' | 'reading' | 'extraction' | 'attachments' | null
  >('thumbs')
  const [extractionPicker, setExtractionPicker] = useState<{ doc: PDFDocumentProxy; pick: (region: Region) => void } | null>(null)
  const [extractionMark, setExtractionMark] = useState<{ doc: PDFDocumentProxy; region: Region } | null>(null)
  const [compareResult, setCompareResult] = useState<CompareResult | null>(null)
  const [compareName, setCompareName] = useState<string | null>(null)
  const [reviewBinding, setReviewBinding] = useState<{ path: string; sha: string; data: PdfOcrReview } | null>(null)
  const [originalReading, setOriginalReading] = useState('')
  const [originalReadingReady, setOriginalReadingReady] = useState(false)
  const [reviewReload, setReviewReload] = useState(0)
  const compareGeneration = useRef(0)
  const [reviewedPages, setReviewedPages] = useState<Set<string>>(() => new Set())
  const [compareBusy, setCompareBusy] = useState(false)
  const [compareSwapped, setCompareSwapped] = useState(false)
  const compareSidesRef = useRef<{ mine: PageText[]; theirs: PageText[] } | null>(null)
  const [sidebarW, setSidebarW] = useState(loadSidebarW)

  const [thumbRasterW, setThumbRasterW] = useState(() => loadSidebarW() - SIDEBAR_CHROME)

  useEffect(() => {
    const onResize = () => setSidebarW((w) => clampSidebarW(w))
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])

  const startSidebarResize = (e: React.PointerEvent<HTMLDivElement>) => {
    e.preventDefault()
    const startX = e.clientX
    const startW = sidebarW
    document.body.style.cursor = 'col-resize'
    document.body.style.userSelect = 'none'
    let w = startW
    let raf = 0
    const onMove = (ev: PointerEvent) => {
      w = clampSidebarW(startW + ev.clientX - startX)
      if (!raf)
        raf = requestAnimationFrame(() => {
          raf = 0
          setSidebarW(w)
        })
    }
    const onUp = () => {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', onUp)
      if (raf) cancelAnimationFrame(raf)
      document.body.style.cursor = ''
      document.body.style.userSelect = ''
      setSidebarW(w)
      setThumbRasterW(w - SIDEBAR_CHROME)
      localStorage.setItem(SIDEBAR_W_KEY, String(Math.round(w)))
    }
    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', onUp)
  }

  const [aiCollapsed, setAiCollapsed] = useState(
    () =>
      !(
        aiPanelInitiallyOpen('neuprose-pdf-show-ai') &&
        localStorage.getItem('neuprose-pdf-show-ai') === '1'
      ),
  )

  const setAiOpen = useCallback((open: boolean) => setAiCollapsed(!open), [])

  const aiSidebarEnabled = useAiSidebarEnabled(setAiOpen)
  useEffect(() => {
    rememberAiPanelOpen('neuprose-pdf-show-ai', !aiCollapsed)
  }, [aiCollapsed])

  const aiDockRef = useRef<HTMLDivElement>(null)
  const [ribbonTab, setRibbonTab] = useState<RibbonTab>('home')
  const ribbonBarRef = useRef<HTMLDivElement>(null)
  const hiddenTabs = useAdaptiveRibbonTabs(ribbonBarRef, ribbonTab)
  const moreLabel = lang.startsWith('zh') ? '更多' : 'More'
  const [spread, setSpread] = useState<1 | 2>(1)
  const [nightMode, setNightMode] = useState(false)
  const [outline, setOutline] = useState<OutlineNode[] | null>(null)
  const [outlineGenerated, setOutlineGenerated] = useState(false)

  const [pendingOutline, setPendingOutline] = useState<{
    tree: OutlineEntryInput[] | null
    unresolvable: boolean

    edited: boolean

    editing: boolean
  } | null>(null)
  const outlineDocRef = useRef<PDFDocumentProxy | null>(null)
  const [markups, setMarkups] = useState<LocalMarkup[]>([])
  const markupsRef = useRef(markups)
  markupsRef.current = markups

  const [annotDeletes, setAnnotDeletes] = useState<LocalAnnotDelete[]>([])
  const annotDeletesRef = useRef(annotDeletes)
  annotDeletesRef.current = annotDeletes

  const [noteEdits, setNoteEdits] = useState<LocalNoteEdit[]>([])

  const noteEditsRef = useRef(noteEdits)
  noteEditsRef.current = noteEdits

  const [savedMarkups, setSavedMarkups] = useState<Map<number, SavedMarkupAnnot[]>>(new Map())

  const [savedNotes, setSavedNotes] = useState<Map<number, SavedNoteAnnot[]>>(new Map())

  const [activeNote, setActiveNote] = useState<{ origIdx: number; rootKey: string } | null>(null)

  const [noteAuthor, setNoteAuthor] = useState('')
  useEffect(() => {
    window.pdfApi.getUsername().then(setNoteAuthor, () => {})
    return window.pdfApi.onUsernameChanged(setNoteAuthor)
  }, [])
  const canvasColors = usePdfCanvasColors()
  const [highlightColor, setHighlightColor] = useState<[number, number, number]>(
    MARKUP_COLORS.highlight,
  )
  const [highlightColorOpen, setHighlightColorOpen] = useState(false)
  const [fileMenuOpen, setFileMenuOpen] = useState(false)
  const [convertOpen, setConvertOpen] = useState(false)
  const [convertBusy, setConvertBusy] = useState(false)
  const [drawings, setDrawings] = useState<LocalDrawing[]>([])
  const drawingsRef = useRef(drawings)
  drawingsRef.current = drawings
  const [closeSaveFence] = useState(createPdfSaveEditFence)
  const [drawTool, setDrawTool] = useState<DrawTool | null>(null)
  const [highlightArmed, setHighlightArmed] = useState(false)
  const highlightDrag = useRef(false)

  const measureScaleRef = useRef<MeasureScale | null>(null)
  const [measureScaleDlg, setMeasureScaleDlg] = useState(false)

  const pendingMeasureRef = useRef<
    (Extract<DrawingInput, { kind: 'measure' }> & { pageIndex: number }) | null
  >(null)

  const [measureDrawnPts, setMeasureDrawnPts] = useState(0)

  const measureRecalibrateRef = useRef(false)

  const keepMeasureRecalibrateRef = useRef(false)

  useEffect(() => {
    if (keepMeasureRecalibrateRef.current) {
      keepMeasureRecalibrateRef.current = false
      return
    }
    if (drawTool !== 'measure') measureRecalibrateRef.current = false
  }, [drawTool])
  const [redactions, setRedactions] = useState<LocalRedaction[]>([])
  const redactionApplyConfirmedRef = useRef(false)
  const redactionRequestInFlightRef = useRef(false)
  const [redactionCopyInFlight, setRedactionCopyInFlight] = useState(false)
  const [textEdits, setTextEdits] = useState<LocalTextEdit[]>([])
  const [textInserts, setTextInserts] = useState<LocalTextInsert[]>([])

  const textInsertsRef = useRef(textInserts)
  textInsertsRef.current = textInserts
  const commitTextInserts = (next: LocalTextInsert[]) => {
    textInsertsRef.current = next
    setTextInserts(next)
  }
  const [pendingTextInsert, setPendingTextInsert] = useState<Omit<
    TextInsertInput,
    'pageIndex' | 'origin'
  > | null>(null)
  const [textInsertPointer, setTextInsertPointer] = useState<{
    pageIndex: number
    x: number
    y: number
  } | null>(null)
  useEffect(() => {
    if (!pendingTextInsert) setTextInsertPointer(null)
  }, [pendingTextInsert])
  const [editTextMode, setEditTextMode] = useState(false)
  const [textDraft, setTextDraft] = useState<TextDraft | null>(null)

  const textDraftRef = useRef<TextDraft | null>(null)
  textDraftRef.current = textDraft

  interface LineHover {
    origIdx: number
    box: { left: number; top: number; width: number; height: number }
  }
  const [lineHover, setLineHover] = useState<LineHover | null>(null)
  const lineHoverAnchor = useRef<HTMLElement | null>(null)

  const lineHoverRef = useRef<LineHover | null>(null)
  const clearLineHover = () => {
    lineHoverAnchor.current = null
    lineHoverRef.current = null
    setLineHover(null)
  }

  const [pageBlocks, setPageBlocks] = useState<Map<number, TextBlock[]>>(new Map())
  const [blockHover, setBlockHover] = useState<{ origIdx: number; idx: number } | null>(null)

  const [blockDrag, setBlockDrag] = useState<{
    origIdx: number
    idx: number
    from: [number, number]
    to: [number, number]
  } | null>(null)

  const blockDragReleaseAt = useRef(0)

  const [insertDrag, setInsertDrag] = useState<{
    id: string
    from: [number, number]
    to: [number, number]
  } | null>(null)
  const blockHoverRef = useRef<{ origIdx: number; idx: number } | null>(null)
  const clearBlockHover = () => {
    if (blockHoverRef.current) {
      blockHoverRef.current = null
      setBlockHover(null)
    }
  }

  const pendingEditFor = (
    origIdx: number,
    block: TextBlock,
    edits: LocalTextEdit[] = textEdits,
  ): LocalTextEdit | undefined => {
    const pageEdits = edits.filter((te) => te.input.pageIndex === origIdx)
    if (pageEdits.length === 0) return undefined
    const key = blockRectKey(block.rect)
    const exact = pageEdits.find((te) => blockRectKey(te.input.rect) === key)
    if (exact) return exact
    const blockText = joinBlockLines(block.lines.map((l) => l.text)).replace(/\s+/g, '')
    if (!blockText) return undefined
    return pageEdits.find((te) => {
      const r = te.input.rect
      const cx = (r[0] + r[2]) / 2
      const cy = (r[1] + r[3]) / 2
      return (
        cx >= block.rect[0] &&
        cx <= block.rect[2] &&
        cy >= block.rect[1] &&
        cy <= block.rect[3] &&
        te.input.oldText.replace(/\s+/g, '') === blockText
      )
    })
  }

  const overlapOfSmaller = (a: readonly number[], b: readonly number[]): number => {
    const ox = Math.min(a[2]!, b[2]!) - Math.max(a[0]!, b[0]!)
    const oy = Math.min(a[3]!, b[3]!) - Math.max(a[1]!, b[1]!)
    if (ox <= 0 || oy <= 0) return 0
    const aArea = (a[2]! - a[0]!) * (a[3]! - a[1]!)
    const bArea = (b[2]! - b[0]!) * (b[3]! - b[1]!)
    return (ox * oy) / Math.min(aArea, bArea)
  }

  const blockClaimEdits = (
    origIdx: number,
    block: TextBlock,
    edits: LocalTextEdit[] = textEdits,
  ): LocalTextEdit[] =>
    edits.filter(
      (te) => te.input.pageIndex === origIdx && overlapOfSmaller(te.input.rect, block.rect) >= 0.5,
    )

  const blockOverlapEdit = (
    origIdx: number,
    block: TextBlock,
    edits: LocalTextEdit[] = textEdits,
  ): LocalTextEdit | undefined => blockClaimEdits(origIdx, block, edits)[0]

  const blockOwnerEdit = (origIdx: number, b: TextBlock): LocalTextEdit | undefined =>
    pendingEditFor(origIdx, b) ?? (b.lines.length === 1 ? blockOverlapEdit(origIdx, b) : undefined)

  const blockDrawRect = (origIdx: number, b: TextBlock): [number, number, number, number] => {
    const mv = blockOwnerEdit(origIdx, b)?.moveBy
    return mv ? shiftRect(b.rect, mv) : b.rect
  }

  /** Track the paragraph under the pointer. Runs on every page mousemove (the boxes
      are pointer-events: none so clicks fall through to the text layer), commits
      state only when the hovered block changes */
  const updateBlockHover = (origIdx: number, e: ReactMouseEvent<HTMLDivElement>) => {
    const cur = blockHoverRef.current
    const blocks = pageBlocks.get(origIdx)
    let next: { origIdx: number; idx: number } | null = null
    if (blocks && blocks.length > 0) {
      const pageBox = e.currentTarget.getBoundingClientRect()
      const [px, py] = viewToPdf(
        pageGeom(origIdx),
        (e.clientX - pageBox.left) / scale,
        (e.clientY - pageBox.top) / scale,
      )

      const pad = 8 / scale
      const hit = (b: TextBlock, p: number): boolean => {
        const r = blockDrawRect(origIdx, b)
        return px >= r[0] - p && px <= r[2] + p && py >= r[1] - p && py <= r[3] + p
      }

      const held = cur?.origIdx === origIdx ? blocks[cur.idx] : undefined
      if (held && hit(held, pad)) return

      for (let i = 0; i < blocks.length && !next; i++) {
        if (hit(blocks[i]!, 0)) next = { origIdx, idx: i }
      }
      for (let i = 0; i < blocks.length && !next; i++) {
        if (hit(blocks[i]!, pad)) next = { origIdx, idx: i }
      }
    }
    if (cur?.origIdx === next?.origIdx && cur?.idx === next?.idx) return
    blockHoverRef.current = next
    setBlockHover(next)
  }
  const updateLineHover = (origIdx: number, e: ReactMouseEvent<HTMLDivElement>) => {
    updateBlockHover(origIdx, e)
    const span = (e.target as HTMLElement).closest('.textLayer span')
    if (!(span instanceof HTMLElement) || !(span.textContent ?? '').trim()) {

      const cur = lineHoverRef.current
      if (cur?.origIdx === origIdx) {
        const pageBox = e.currentTarget.getBoundingClientRect()
        const x = e.clientX - pageBox.left
        const y = e.clientY - pageBox.top
        const b = cur.box
        if (x >= b.left && x <= b.left + b.width && y >= b.top && y <= b.top + b.height) return
      }
      clearLineHover()
      return
    }
    if (lineHoverAnchor.current === span) return
    lineHoverAnchor.current = span
    const pageBox = e.currentTarget.getBoundingClientRect()
    const r = groupLineSpans(span).rect
    const next: LineHover = {
      origIdx,
      box: {
        left: r.left - pageBox.left,
        top: r.top - pageBox.top,
        width: r.right - r.left,
        height: r.bottom - r.top,
      },
    }
    lineHoverRef.current = next
    setLineHover(next)
  }
  const [imageEdits, setImageEdits] = useState<LocalImageEdit[]>([])

  const imageEditsRef = useRef(imageEdits)
  imageEditsRef.current = imageEdits

  const updateImageEdits = (fn: (prev: LocalImageEdit[]) => LocalImageEdit[]) => {
    imageEditsRef.current = fn(imageEditsRef.current)
    setImageEdits(fn)
  }
  const [editImageMode, setEditImageMode] = useState(false)

  const [pageImages, setPageImages] = useState<PageImageRef[]>([])

  const [savedStaticFormFills, setSavedStaticFormFills] = useState<StaticFormFillRecord[]>([])

  const [imagePick, setImagePick] = useState<Extract<SignatureData, { kind: 'image' }> | null>(null)
  const [pendingStaticFill, setPendingStaticFill] = useState<StaticFormFillKind | null>(null)
  const [staticTextDialog, setStaticTextDialog] = useState(false)
  const [staticTextPurpose, setStaticTextPurpose] = useState<'form' | 'insert'>('form')
  const [textInsertEditId, setTextInsertEditId] = useState<string | null>(null)
  const [staticText, setStaticText] = useState('')
  const [staticTextSize, setStaticTextSize] = useState(14)
  const [staticTextColor, setStaticTextColor] = useState('#111111')
  const [staticTextColorOpen, setStaticTextColorOpen] = useState(false)
  const [staticTextAlign, setStaticTextAlign] = useState<'left' | 'center' | 'right'>('left')
  useEffect(() => {
    if (!staticTextDialog) setStaticTextColorOpen(false)
  }, [staticTextDialog])
  const [staticTextEditTarget, setStaticTextEditTarget] = useState<
    | { kind: 'saved'; ref: PageImageRef; record: StaticFormFillRecord }
    | { kind: 'pending'; editId: string; record: StaticFormFillRecord }
    | null
  >(null)
  const imageFileRef = useRef<HTMLInputElement>(null)
  useEffect(() => {
    if (!imagePick) setPendingStaticFill(null)
  }, [imagePick])

  const [editFonts, setEditFonts] = useState<string[]>([])
  useEffect(() => {
    window.pdfApi
      .listEditFonts()
      .then(setEditFonts)
      .catch(() => {

      })
  }, [])

  const draftSelectedRef = useRef(false)

  const draftPreselectRef = useRef<[number, number] | null>(null)

  const draftTaRef = useRef<HTMLTextAreaElement | null>(null)

  const [draftColorOpen, setDraftColorOpen] = useState(false)

  const draftGhostRef = useRef<HTMLDivElement | null>(null)
  const [drawColor, setDrawColor] = useState<[number, number, number]>(DRAW_COLORS[0]!.rgb)
  const [colorOpen, setColorOpen] = useState(false)

  const [noteDraft, updateNoteDraft] = useState<PdfNoteDraft | null>(null)
  const noteDraftRef = useRef<PdfNoteDraft | null>(null)
  const setNoteDraft = (update: PdfNoteDraft | null | ((previous: PdfNoteDraft | null) => PdfNoteDraft | null)) => {
    const next = typeof update === 'function' ? update(noteDraftRef.current) : update
    if (noteDraftBlocksSave(noteDraftRef.current) && !noteDraftBlocksSave(next)) {
      setNotice((current) => current === NOTE_DRAFT_NOTICE ? null : current)
    }
    noteDraftRef.current = next
    updateNoteDraft(next)
  }

  const [noteEditDraft, setNoteEditDraft] = useState<{
    origIdx: number
    rootKey: string
    itemKey: string
    text: string
  } | null>(null)

  useEffect(() => {
    if (noteEditDraft && activeNote?.rootKey !== noteEditDraft.rootKey) setNoteEditDraft(null)
  }, [activeNote, noteEditDraft])
  const [stampCfg, setStampCfg] = useState<StampConfig | null>(null)

  const stampRef = useRef(stampCfg)
  stampRef.current = stampCfg

  const textEditsRef = useRef(textEdits)
  textEditsRef.current = textEdits

  const applyTextEdits = (fn: (prev: LocalTextEdit[]) => LocalTextEdit[]) => {
    textEditsRef.current = fn(textEditsRef.current)
    setTextEdits(fn)
  }

  const [order, setOrder] = useState<number[] | null>(null)
  const [metadata, setMetadata] = useState<MetadataInput | null>(null)
  const metadataRef = useRef(metadata)
  metadataRef.current = metadata

  const [docInfo, setDocInfo] = useState<MetadataInput>({})
  const [stampDlg, setStampDlg] = useState(false)
  const [propsDlg, setPropsDlg] = useState(false)
  const [fileSize, setFileSize] = useState(0)
  const [dragFrom, setDragFrom] = useState<number | null>(null)
  const [dragOver, setDragOver] = useState<number | null>(null)
  const [signDlg, setSignDlg] = useState(false)

  const [pendingSign, setPendingSign] = useState<SignatureData | null>(null)

  const [signatureTarget, setSignatureTarget] = useState<FormWidget | null>(null)
  const [exporting, setExporting] = useState<'png' | 'jpg' | null>(null)
  const [formCatalog, setFormCatalog] = useState<FormCatalog | null>(null)
  const [formHasXfa, setFormHasXfa] = useState(false)
  const [documentEncrypted, setDocumentEncrypted] = useState(false)

  const [sessionUnlocked, setSessionUnlocked] = useState(false)

  const [encryption, setEncryption] = useState<PdfEncryptionInput | null>(null)

  const diskPasswordRef = useRef<string | null>(null)

  const pendingDiskPasswordRef = useRef<string | null | undefined>(undefined)
  const [protectionDlg, setProtectionDlg] = useState(false)

  const [protectionDirty, setProtectionDirty] = useState(false)

  const [diskLock, setDiskLock] = useState<{ unlockedAsOwner: boolean; modifying: boolean } | null>(
    null,
  )

  const [savedAttachments, setSavedAttachments] = useState<Map<string, number> | null>(null)
  const [attachmentChanges, setAttachmentChanges] = useState<AttachmentChanges>(noAttachmentChanges)
  const attachmentEditsRef = useRef(attachmentChanges)
  const { add: pendingAttachmentAdds, remove: pendingAttachmentRemoves } = attachmentChanges
  const commitAttachmentChanges = (next: AttachmentChanges) => {
    attachmentEditsRef.current = next
    setAttachmentChanges(next)
  }
  const attachmentReadGeneration = useRef(0)
  const attachmentDocumentEpoch = useRef(0)
  const savedAttachmentBytesRef = useRef<Map<string, string>>(new Map())
  const [activeFormWidgetId, setActiveFormWidgetId] = useState<string | null>(null)
  const formControlRefs = useRef<Map<string, HTMLElement>>(new Map())
  const [formEdits, setFormEdits] = useState<Map<string, FormValueInput>>(new Map())
  const formEditsRef = useRef(formEdits)
  formEditsRef.current = formEdits
  const [rotations, setRotations] = useState<Map<number, number>>(new Map())

  const rotationsRef = useRef(rotations)
  rotationsRef.current = rotations
  const [deleted, setDeleted] = useState<Set<number>>(new Set())

  const [selPopup, setSelPopup] = useState<{
    x: number
    y: number
    quads: Map<number, number[][]>
  } | null>(null)

  const [bodyMenu, setBodyMenu] = useState<{
    x: number; y: number; range: Range; doc: PDFDocumentProxy; focusGeometryDigest: string
  } | null>(null)
  const [insertedQuote, setInsertedQuote] = useState<{
    doc: PDFDocumentProxy; revision: string; focusGeometryDigest: string; expiresAt: number
    quote: NonNullable<ReturnType<typeof pdfSelectionQuote>>; focusToken: string
    pages: number[]; image?: string | undefined
  } | null>(null)
  const clearAiSelection = () => setInsertedQuote(null)
  const [pdfFocusDocumentIds] = useState(() => new WeakMap<PDFDocumentProxy, string>())
  const pdfFocusDocumentId = (document: PDFDocumentProxy) => {
    let id = pdfFocusDocumentIds.get(document)
    if (!id) {
      id = crypto.randomUUID()
      pdfFocusDocumentIds.set(document, id)
    }
    return id
  }
  const nativePdfAuthorityRef = useRef<ReturnType<typeof createPdfLiveAuthority> | null>(null)


  const [aiAnnotCounts, setAiAnnotCounts] = useState<SavedAnnotCounts | null>(null)
  const aiAnnotCountsLoaderRef = useRef<{
    doc: PDFDocumentProxy
    controller: AbortController
    load: () => Promise<SavedAnnotCounts>
  } | null>(null)
  useEffect(() => {
    setAiAnnotCounts(null)
    aiAnnotCountsLoaderRef.current?.controller.abort()
    aiAnnotCountsLoaderRef.current = null
    return () => {
      aiAnnotCountsLoaderRef.current?.controller.abort()
      aiAnnotCountsLoaderRef.current = null
    }
  }, [doc])
  const startAiAnnotCountScan = useCallback(() => {
    if (!doc || aiAnnotCountsLoaderRef.current?.doc === doc) return
    const controller = new AbortController()
    const entry = {
      doc,
      controller,
      load: createSavedAnnotCountsLoader(doc, loadSavedAnnots, controller.signal),
    }
    aiAnnotCountsLoaderRef.current = entry
    void entry.load().then((counts) => {
      if (aiAnnotCountsLoaderRef.current === entry) setAiAnnotCounts(counts)
    })
  }, [doc])

  useEffect(() => {
    if (!aiCollapsed) startAiAnnotCountScan()
  }, [aiCollapsed, startAiAnnotCountScan])
  const [selected, setSelected] = useState<AnnotSelection | null>(null)

  const [opacityMenu, setOpacityMenu] = useState(false)
  useEffect(() => setOpacityMenu(false), [selected])
  const [deleteToast, setDeleteToast] = useState(false)
  const [deletedInsertedText, setDeletedInsertedText] = useState(false)
  const toastTimerRef = useRef<number | null>(null)
  const [thumbMenu, setThumbMenu] = useState<ThumbMenu | null>(null)
  const [saveState, setSaveState] = useState<'idle' | 'saving' | 'saved' | 'error'>('idle')
  const agentNativeSaveHeldRef = useRef(false)
  const agentRunActiveRef = useRef(false)
  const nativeSaveAsBusyRef = useRef(false)
  const [checkpointRestoreDirty, setCheckpointRestoreDirty] = useState(false)
  const checkpointRestoreEpochRef = useRef(0)
  const [saveError, setSaveError] = useState('')

  const [notice, setNotice] = useState<string | typeof NOTE_DRAFT_NOTICE | null>(null)
  const noticeTimerRef = useRef<number | null>(null)

  const savedOnceRef = useRef(false)
  const [searchOpen, setSearchOpen] = useState(false)
  const [searchQuery, setSearchQuery] = useState('')
  const [searchMatchCase, setSearchMatchCase] = useState(false)
  const [searchWholeWord, setSearchWholeWord] = useState(false)
  const [searchMatches, setSearchMatches] = useState<SearchMatch[]>([])
  const [searchCur, setSearchCur] = useState(0)
  const [printing, setPrinting] = useState(false)
  const [undoStack, setUndoStack] = useState<EditSnapshot[]>([])
  const [redoStack, setRedoStack] = useState<EditSnapshot[]>([])

  const writtenRef = useRef<WrittenSteps>({ undo: [], redo: [] })

  const [written, setWrittenCounts] = useState({ undo: 0, redo: 0 })
  const setWritten = (steps: WrittenSteps) => {
    writtenRef.current = steps
    setWrittenCounts({ undo: steps.undo.length, redo: steps.redo.length })
  }
  const writtenStepBusyRef = useRef(false)
  const [pwInput, setPwInput] = useState('')
  const [pwWrong, setPwWrong] = useState(false)
  const [extractDlg, setExtractDlg] = useState(false)
  const [extractInput, setExtractInput] = useState('')
  const [extractInvalid, setExtractInvalid] = useState(false)
  const [splitDlg, setSplitDlg] = useState(false)
  const [splitInput, setSplitInput] = useState('1')
  const [splitInvalid, setSplitInvalid] = useState(false)
  const [mergePagesDlg, setMergePagesDlg] = useState(false)
  const [mergeCount, setMergeCount] = useState('2')
  const [mergeCountInvalid, setMergeCountInvalid] = useState(false)
  const [mergeDirection, setMergeDirection] = useState<'horizontal' | 'vertical'>('vertical')
  const [mergeSeparator, setMergeSeparator] = useState(false)
  const [replaceDlg, setReplaceDlg] = useState(false)
  const [replaceInput, setReplaceInput] = useState('')
  const [replaceInvalid, setReplaceInvalid] = useState(false)
  const [pageSizeDlg, setPageSizeDlg] = useState(false)
  const [splitPagesDlg, setSplitPagesDlg] = useState(false)
  const [printDlg, setPrintDlg] = useState(false)
  const [printMode, setPrintMode] = useState<'all' | 'current' | 'custom'>('all')
  const [printInput, setPrintInput] = useState('')
  const [printInvalid, setPrintInvalid] = useState(false)
  const [printParity, setPrintParity] = useState<PageParity>('all')
  const [printers, setPrinters] = useState<PrinterInfo[]>([])
  const [printDevice, setPrintDevice] = useState(IS_MAC ? PRINT_SYSTEM_DIALOG : '')
  const [printCopies, setPrintCopies] = useState(1)
  const [printCollate, setPrintCollate] = useState(true)
  const [printDuplex, setPrintDuplex] = useState<PrintDuplex>('simplex')

  const [driverOptions, setDriverOptions] = useState<PrinterOption[]>([])

  const driverOptionsRequest = useRef(0)
  const [driverChoices, setDriverChoices] = useState<Record<string, string>>({})

  const [pageCropDlg, setPageCropDlg] = useState<{ png: string; origIdx: number } | null>(null)
  const [cropAllPages, setCropAllPages] = useState(false)
  const coalesceKeyRef = useRef<string | null>(null)
  const passwordRef = useRef<string | undefined>(undefined)

  const nativeSourceShaRef = useRef<string | undefined>(undefined)
  const nativeSourceBytesRef = useRef<Uint8Array | undefined>(undefined)
  const fitModeRef = useRef<FitMode>('width')

  const pendingViewRestoreRef = useRef<PdfViewState | null>(null)
  const scrollRef = useRef<HTMLDivElement>(null)
  const thumbsRef = useRef<HTMLDivElement>(null)
  const searchInputRef = useRef<HTMLInputElement>(null)

  const [docFonts, setDocFonts] = useState<Map<string, DocFontStyle>>(new Map())
  const docFontsRef = useRef(docFonts)
  docFontsRef.current = docFonts

  const [ocrPages, setOcrPages] = useState<Map<number, OcrPageData>>(new Map())

  const [searchIndexCache] = useState(createSearchIndexCache)

  const ocrAbortRef = useRef<AbortController | null>(null)

  const [ocrRun, setOcrRun] = useState<{
    done: number
    total: number
    stop: Extract<AutoOcrStop, 'cap' | 'cancelled'> | null

    pending?: number[] | null
  } | null>(null)
  const warnedXfaPathRef = useRef('')
  const searchJumpRef = useRef<{ matches: SearchMatch[]; cur: number } | null>(null)

  const visList = useMemo(() => {
    const base = order ?? allSizes.map((_, i) => i)
    return base.filter((i) => !deleted.has(i))
  }, [allSizes, deleted, order])
  const pageCount = visList.length

  const orderRef = useRef(order)
  orderRef.current = order
  const deletedRef = useRef(deleted)
  deletedRef.current = deleted
  const visListOf = (ord: number[] | null) =>
    (ord ?? allSizes.map((_, i) => i)).filter((i) => !deletedRef.current.has(i))

  const rows = useMemo(() => spreadRows(visList, spread), [visList, spread])

  const rowOfVis = useCallback((visIdx: number) => rowOfVisIdx(visIdx, spread), [spread])
  const fileName = filePath.split(/[\\/]/).pop() ?? filePath

  const rotDelta = useCallback(
    (origIdx: number) => rotationsRef.current.get(origIdx) ?? 0,

    // eslint-disable-next-line react-hooks/exhaustive-deps
    [rotations],
  )

  const pageGeom = useCallback(
    (origIdx: number): PageGeom => {
      const s = allSizes[origIdx] ?? blankSizeNow(origIdx)!
      const [x0, y0] = pageOrigins[origIdx] ?? [0, 0]
      return {
        pw: s.width,
        ph: s.height,
        rot: (baseRots[origIdx] ?? 0) + rotDelta(origIdx),
        x0,
        y0,
        userUnit: pageUserUnits[origIdx] ?? 1,
      }
    },
    [allSizes, baseRots, pageOrigins, pageUserUnits, rotDelta],
  )

  const pageGeomRef = useRef(pageGeom)
  pageGeomRef.current = pageGeom

  const ocrBakeInserts = useMemo(() => {
    const out: LocalTextInsert[] = []
    for (const [origIdx, data] of ocrPages) {
      const geom = pageGeomRef.current(origIdx)
      if (!geom) continue
      for (const input of buildOcrBakeInserts(origIdx, data.words, geom)) {
        out.push({ id: `ocr-bake-${origIdx}-${out.length}`, input })
      }
    }
    return out
  }, [ocrPages])

  const currentOrigIdxRef = useRef(0)
  currentOrigIdxRef.current = visList[currentPage - 1] ?? 0

  const dispSize = useCallback(
    (origIdx: number): PageSize => geomDispSize(pageGeom(origIdx)),
    [pageGeom],
  )

  const { visible: visibleRows, setItemRef: setRowRef } = useVisibleSet(
    scrollRef,
    rows.length,
    '800px 0px',
    status === 'ready',
  )
  const { visible: visibleThumbs, setItemRef: setThumbRef } = useVisibleSet(
    thumbsRef,
    pageCount,
    '400px 0px',
    status === 'ready' && sidebar === 'thumbs',
  )

  useEffect(() => {
    if (sidebar !== 'thumbs') return
    const thumbEl = thumbsRef.current?.querySelector<HTMLElement>(`[data-idx="${currentPage - 1}"]`)
    thumbEl?.scrollIntoView({ block: 'nearest' })
  }, [currentPage, sidebar])

  const postSaveRenderWaitRef = useRef<{
    doc: PDFDocumentProxy
    pending: Set<number>
    finishScheduled: boolean
    finish: () => void
  } | null>(null)
  const pageRenderState = useCallback(
    (renderedDoc: PDFDocumentProxy, pageNo: number, pending: boolean) => {
      const wait = postSaveRenderWaitRef.current
      if (!wait || wait.doc !== renderedDoc) return
      if (pending) {
        wait.pending.add(pageNo)
        return
      }
      wait.pending.delete(pageNo)

      if (wait.pending.size === 0 && !wait.finishScheduled) {
        wait.finishScheduled = true
        queueMicrotask(() => {
          wait.finishScheduled = false
          if (postSaveRenderWaitRef.current === wait && wait.pending.size === 0) wait.finish()
        })
      }
    },
    [],
  )

  const loadDoc = useCallback(
    async (
      path: string,
      previous: PDFDocumentProxy | null,
      saved?: SavedSnapshot,
      waitForPageNos: number[] = [],
    ) => {
      const bytes = await readFileBytes(window.pdfApi, path, undefined, true)
      const nativeSourceSha256 = await pdfBytesSha256(bytes)
      setFormHasXfa(hasXfaMarker(bytes))
      if (!saved) {
        attachmentDocumentEpoch.current++
        attachmentReadGeneration.current++
        setFormCatalog(null)
        setSavedAttachments(null)
        savedAttachmentBytesRef.current = new Map()
        commitAttachmentChanges(noAttachmentChanges())
        setSavedStaticFormFills([])
        setActiveFormWidgetId(null)
        formControlRefs.current.clear()
        commitBlankPages([])
      }
      const task = loadPdfForView(bytes, passwordRef.current)
      let loaded: PDFDocumentProxy
      try {
        loaded = await task.promise
      } catch (err) {

        void task.destroy()
        throw err
      }
      const all: PageSize[] = []
      const rots: number[] = []
      const origins: [number, number][] = []
      const userUnits: number[] = []
      try {
        const metadata = await loaded.getMetadata()
        const documentInfo = metadata.info as {
          EncryptFilterName?: string | null
          IsXFAPresent?: boolean
          Title?: string
          Author?: string
          Subject?: string
          Keywords?: string
        }
        setDocInfo({
          title: documentInfo.Title ?? '',
          author: documentInfo.Author ?? '',
          subject: documentInfo.Subject ?? '',
          keywords: documentInfo.Keywords ?? '',
        })
        const formFeatures = documentFormFeatures(documentInfo, bytes)
        setFormHasXfa(formFeatures.hasXfa)
        setDocumentEncrypted(formFeatures.encrypted)
        if (formFeatures.encrypted) {

          const password = passwordRef.current ?? ''
          const outcome = await window.pdfApi.decryptPdf(bytes, password)
          if (outcome.ok) {
            setEncryption({
              userPassword: password,
              ownerPassword: password,
              permissions: outcome.permissions,
            })
            setSessionUnlocked(true)
            setDiskLock({
              unlockedAsOwner: outcome.unlockedAs === 'owner',
              modifying: outcome.permissions.modifying,
            })
          } else {
            setEncryption(null)
            setSessionUnlocked(false)
            setDiskLock(null)
          }
          diskPasswordRef.current = password
        } else {
          setEncryption(null)
          setSessionUnlocked(false)
          setDiskLock(null)
          diskPasswordRef.current = null
        }
        setProtectionDirty(false)
        const probe = await probePageGeometry(loaded)
        for (const geo of probe.pages) {
          all.push({ width: geo.width, height: geo.height })
          rots.push(geo.rotate)
          origins.push(geo.origin)
          userUnits.push(geo.userUnit)
        }

        if (probe.failures.length > 0) {
          setFailedPages(new Set(probe.failures.map((f) => f.page)))
          showNotice(
            t('pdfPagesFailed', {
              count: probe.failures.length,
              detail: probe.failures
                .slice(0, 3)
                .map((f) => `#${f.page} ${f.message}`)
                .join(', '),
            }),
          )
        } else setFailedPages(new Set())
      } catch (err) {

        void loaded.loadingTask.destroy()
        throw err
      }
      const attachmentRead = ++attachmentReadGeneration.current
      const refreshedAttachments = loaded
        .getAttachments()
        .then(async (all) => {
          const map = new Map<string, number>()
          const bytes = new Map<string, string>()
          for (const [name, file] of all ?? new Map()) {

            const content = file.content ?? (await loaded.getAttachmentContent(name))
            map.set(name, content?.byteLength ?? 0)

            if (content) {
              let text = ''
              for (let i = 0; i < content.length; i += 0x8000) {
                text += String.fromCharCode(...content.subarray(i, i + 0x8000))
              }
              bytes.set(name, window.btoa(text))
            }
          }
          if (attachmentRead !== attachmentReadGeneration.current) return
          savedAttachmentBytesRef.current = bytes
          setSavedAttachments(map)
        })
        .catch(() => {
          if (attachmentRead !== attachmentReadGeneration.current) return
          savedAttachmentBytesRef.current = new Map()
          setSavedAttachments(new Map())
        })
      try {
        setFormCatalog(await buildFormCatalog(loaded))
      } catch {
        setFormCatalog({
          widgets: [],
          fields: new Map(),
          byPage: new Map(),
        })
      }
      try {
        setSavedStaticFormFills(await window.pdfApi.listStaticFormFills(path, nativeSourceSha256))
      } catch {
        setSavedStaticFormFills([])
      }
      setSizes(all)
      setPageOrigins(origins)
      setPageUserUnits(userUnits)
      setBaseRots(rots)
      let renderedPages: Promise<void> | null = null
      if (saved && waitForPageNos.length > 0) {
        postSaveRenderWaitRef.current?.finish()
        renderedPages = new Promise<void>((resolve) => {
          const wait = {
            doc: loaded,
            pending: new Set(waitForPageNos.filter((pageNo) => pageNo <= loaded.numPages)),
            finishScheduled: false,
            finish: () => {},
          }
          const timer = window.setTimeout(() => wait.finish(), 2000)
          wait.finish = () => {
            window.clearTimeout(timer)
            if (postSaveRenderWaitRef.current === wait) postSaveRenderWaitRef.current = null
            resolve()
          }
          postSaveRenderWaitRef.current = wait
          if (wait.pending.size === 0) wait.finish()
        })
      }
      nativeSourceShaRef.current = nativeSourceSha256
      nativeSourceBytesRef.current = Uint8Array.from(bytes)
      if (!saved || saved.restoreEpoch === checkpointRestoreEpochRef.current)
        setCheckpointRestoreDirty(false)
      setDoc(loaded)
      if (renderedPages) await renderedPages
      if (saved) await refreshedAttachments
      if (!saved) {
        setHighlightArmed(false)
        setNoteDraft(null)
        clearAiSelection()
        setBodyMenu(null)
        setMarkups([])
        setRedactions([])
        redactionApplyConfirmedRef.current = false
        setAnnotDeletes([])
        setNoteEdits([])
        setDrawings([])
        applyTextEdits(() => [])
        commitTextInserts([])
        setPendingTextInsert(null)
        updateImageEdits(() => [])
        setTextDraft(null)
        setStampCfg(null)
        setFormEdits(new Map())
        setSignatureTarget(null)
        rotationsRef.current = new Map()
        setRotations(rotationsRef.current)
        setDeleted(new Set())
        setOrder(null)
        setMetadata(null)
      } else {

        commitAttachmentChanges(rebaseAttachments(saved.attachmentBaseline, saved.attachments, attachmentEditsRef.current))
        const remap = new Map(saved.pageMap)

        const inFlightBlanks = blankPagesRef.current
          .filter((b) => !saved.blankPageIds.has(b.id))
          .sort((a, b) => a.input.pageIndex - b.input.pageIndex)
          .map((b, k) => {
            const pageIndex = loaded.numPages + k
            remap.set(b.input.pageIndex, pageIndex)
            return { ...b, input: { ...b.input, pageIndex } }
          })
        setOutline((prev) => (prev ? remapOutlinePages(prev, remap) : prev))

        setRedactions((prev) =>
          prev.flatMap((mark) => {
            const ni = remap.get(mark.pageIndex)
            return ni === undefined
              ? []
              : [ni === mark.pageIndex ? mark : { ...mark, pageIndex: ni }]
          }),
        )
        setMarkups((prev) =>
          prev.flatMap((mk) => {
            if (saved.markupIds.has(mk.id)) return []
            const ni = remap.get(mk.pageIndex)
            return ni === undefined ? [] : [ni === mk.pageIndex ? mk : { ...mk, pageIndex: ni }]
          }),
        )
        setAnnotDeletes((prev) =>
          prev.flatMap((d) => {
            if (saved.annotDeleteIds.has(d.id)) return []
            const ni = remap.get(d.annot.pageIndex)
            if (ni === undefined) return []

            return [ni === d.annot.pageIndex ? d : { ...d, annot: { ...d.annot, pageIndex: ni } }]
          }),
        )
        setNoteEdits((prev) =>
          prev.flatMap((e) => {
            if (saved.noteEditIds.has(e.id)) return []
            const ni = remap.get(e.annot.pageIndex)
            if (ni === undefined) return []

            const written = saved.noteEditWritten.get(e.annot.objNum)
            if (written !== undefined && e.contents === written) return []
            const contents = written ?? e.annot.contents
            if (ni === e.annot.pageIndex && contents === e.annot.contents) return [e]
            return [{ ...e, annot: { ...e.annot, pageIndex: ni, contents } }]
          }),
        )
        setDrawings((prev) =>
          prev.flatMap((dr) => {
            if (saved.drawingIds.has(dr.id)) return []
            const ni = remap.get(dr.input.pageIndex)
            if (ni === undefined) return []
            return [
              ni === dr.input.pageIndex ? dr : { ...dr, input: { ...dr.input, pageIndex: ni } },
            ]
          }),
        )
        applyTextEdits((prev) =>
          prev.flatMap((te) => {
            if (saved.textEditIds.has(te.id)) return []
            const ni = remap.get(te.input.pageIndex)
            if (ni === undefined) return []
            return [
              ni === te.input.pageIndex ? te : { ...te, input: { ...te.input, pageIndex: ni } },
            ]
          }),
        )
        commitTextInserts(
          textInsertsRef.current.flatMap((insert) => {
            if (saved.textInsertIds.has(insert.id)) return []
            const ni = remap.get(insert.input.pageIndex)
            if (ni === undefined) return []
            return [
              ni === insert.input.pageIndex
                ? insert
                : { ...insert, input: { ...insert.input, pageIndex: ni } },
            ]
          }),
        )
        commitBlankPages(inFlightBlanks)
        updateImageEdits((prev) =>
          prev.flatMap((ie) => {
            if (saved.imageEditIds.has(ie.id)) return []
            const ni = remap.get(ie.input.pageIndex)
            if (ni === undefined) return []
            return [
              ni === ie.input.pageIndex ? ie : { ...ie, input: { ...ie.input, pageIndex: ni } },
            ]
          }),
        )
        setTextDraft((prev) => {
          if (!prev) return null
          const ni = remap.get(prev.origIdx)
          if (ni === undefined) return null

          const editId =
            prev.editId !== undefined && saved.textEditIds.has(prev.editId)
              ? undefined
              : prev.editId
          return ni === prev.origIdx && editId === prev.editId
            ? prev
            : { ...prev, origIdx: ni, editId }
        })

        setStampCfg((prev) => (prev === saved.stampCfg ? null : prev))
        setMetadata((prev) => (prev === saved.metadata ? null : prev))

        setPendingOutline((prev) =>
          prev && saved.outline !== null && prev.tree === saved.outline
            ? prev.editing
              ? { ...prev, edited: false, tree: remapOutlineTree(prev.tree ?? [], remap) }
              : null
            : prev,
        )
        setFormEdits((prev) => {
          const next = new Map<string, FormValueInput>()
          for (const [k, v] of prev) if (saved.formEdits.get(k) !== v) next.set(k, v)
          return next
        })
        const nextRotations = new Map<number, number>()
        for (const [oldIdx, delta] of rotationsRef.current) {
          const residual = (((delta - (saved.rotations.get(oldIdx) ?? 0)) % 360) + 360) % 360
          const ni = remap.get(oldIdx)
          if (residual !== 0 && ni !== undefined) nextRotations.set(ni, residual)
        }
        rotationsRef.current = nextRotations
        setRotations(nextRotations)
        setDeleted((prev) => {
          const next = new Set<number>()

          for (const oldIdx of prev) {
            const ni = remap.get(oldIdx)
            if (ni !== undefined) next.add(ni)
          }
          return next
        })
        setOrder((prev) => {
          if (!prev) return null
          const mapped = prev.flatMap((o) => {
            const ni = remap.get(o)
            return ni === undefined ? [] : [ni]
          })
          return mapped.every((n, i) => n === i) ? null : mapped
        })
      }
      setFileSize(bytes.byteLength)
      setSelected(null)
      setDeleteToast(false)
      setUndoStack([])
      setRedoStack([])
      setWritten({ undo: [], redo: [] })
      outlineDocRef.current = loaded

      if (!saved) {
        setOutline(null)
        setOutlineGenerated(false)
        setPendingOutline(null)
      }
      void loaded
        .getOutline()
        .then(
          (o) => (o && o.length > 0 ? (o as OutlineNode[]) : null),
          () => null,
        )
        .then(async (embedded) => {
          const stale = () => outlineDocRef.current !== loaded
          const generated = embedded
            ? null
            : await buildHeadingOutline(loaded, stale).catch(() => null)
          if (stale()) return
          setOutline(embedded ?? generated)
          setOutlineGenerated(!embedded && generated !== null)
        })

      if (previous) void previous.loadingTask.destroy()
      return loaded.numPages
    },
    [],
  )

  const openPath = useCallback(
    async (path: string) => {
      try {
        setFilePath(path)
        setOpenError(null)

        savedOnceRef.current = false
        await loadDoc(path, null)
        committedReloadErrorRef.current = null

        const savedView = loadViewState(path)
        if (savedView) {
          pendingViewRestoreRef.current = savedView
          fitModeRef.current = savedView.fitMode
          if (savedView.fitMode === null)
            setScale(Math.min(MAX_SCALE, Math.max(MIN_SCALE, savedView.scale)))
        }
        setStatus('ready')
      } catch (err) {
        if ((err as Error | null)?.name === 'PasswordException') {

          try {
            const raw = await readFileBytes(window.pdfApi, path)
            const probe = await window.pdfApi.decryptPdf(raw, '')
            if (!probe.ok && probe.reason === 'certificate-encryption') {
              showNotice(t('pwCertEncrypted'))
              setStatus('error')
              return
            }
          } catch {

          }

          setPwWrong(passwordRef.current !== undefined)
          setPwInput('')
          setStatus('password')
          return
        }
        console.error('[pdf] open failed:', err)
        setOpenError(err instanceof Error ? err.message : String(err))
        setStatus('error')
      }
    },
    [loadDoc],
  )

  useEffect(() => {
    void (async () => {
      const path = await window.pdfApi.consumePending()
      if (!path) {
        setStatus('empty')
        return
      }
      await openPath(path)
    })()
  }, [openPath])

  const readOnly =
    status === 'ready' &&
    documentEncrypted &&
    (!sessionUnlocked || (diskLock !== null && !diskLock.unlockedAsOwner && !diskLock.modifying))

  const protectionEditable = mayChangeProtection(readOnly, diskLock)

  useEffect(() => {
    if (
      activeFormWidgetId &&
      formCatalog &&
      !formCatalog.widgets.some((widget) => widget.id === activeFormWidgetId)
    ) {
      setActiveFormWidgetId(null)
    }
  }, [activeFormWidgetId, formCatalog])

  const clampScale = (s: number) => Math.min(MAX_SCALE, Math.max(MIN_SCALE, s))

  const rowSize = useCallback(
    (row: number[]): PageSize => {
      const dims = row.map((i) => dispSize(i))
      return {
        width: dims.reduce((w, d) => w + d.width, 0) + (dims.length - 1) * PAGE_GAP,
        height: Math.max(...dims.map((d) => d.height)),
      }
    },
    [dispSize],
  )

  // Share layout measurements between fit, zoom, scroll and view persistence.
  const { rowHeights, maxWidth, maxHeight } = useMemo(() => {
    let maxWidth = 0
    let maxHeight = 0
    const rowHeights = rows.map((row) => {
      const { width, height } = rowSize(row)
      maxWidth = Math.max(maxWidth, width)
      maxHeight = Math.max(maxHeight, height)
      return height
    })
    return { rowHeights, maxWidth, maxHeight }
  }, [rows, rowSize])

  const rowTops = useMemo(() => {
    let top = PAGE_GAP
    return rowHeights.map((height) => {
      const current = top
      top += height * scale + PAGE_GAP
      return current
    })
  }, [rowHeights, scale])
  const rowTop = useCallback((rowIdx: number) => rowTops[rowIdx] ?? PAGE_GAP, [rowTops])

  const zoomAnchorRef = useRef<
    (ZoomAnchor & { col: number; pageX: number | null; vx: number; vy: number }) | null
  >(null)
  const rowPages = (el: HTMLElement, rowIdx: number) =>
    el.querySelectorAll(`.pdf-row[data-idx="${rowIdx}"] > .pdf-page`)

  const layoutRef = useRef({ scale, rowHeights })
  useLayoutEffect(() => {
    layoutRef.current = { scale, rowHeights }
  })

  const anchorZoomScroll = useCallback((nextScale: number, vx = 0, vy = 0) => {
    const el = scrollRef.current
    const { scale, rowHeights } = layoutRef.current
    if (!el || nextScale === scale || zoomAnchorRef.current) return
    const anchor = captureZoomAnchor({ y: el.scrollTop + vy, rowHeights, gap: PAGE_GAP, scale })
    if (!anchor) return

    const pages = rowPages(el, anchor.rowIdx)
    const elLeft = el.getBoundingClientRect().left
    let col = 0
    let pageX: number | null = null
    pages.forEach((page, i) => {
      const left = page.getBoundingClientRect().left - elLeft
      if (i === 0 || left <= vx) {
        col = i
        pageX = (vx - left) / scale
      }
    })
    zoomAnchorRef.current = { ...anchor, col, pageX, vx, vy }
  }, [])
  useLayoutEffect(() => {
    const anchor = zoomAnchorRef.current
    if (!anchor) return
    zoomAnchorRef.current = null
    const el = scrollRef.current
    if (!el || anchor.rowIdx >= rowHeights.length) return
    el.scrollTop = zoomAnchorY(anchor, rowHeights, PAGE_GAP, scale) - anchor.vy
    if (anchor.pageX === null) return
    const page = rowPages(el, anchor.rowIdx)[anchor.col]
    if (!page) return
    const pageLeft =
      page.getBoundingClientRect().left - el.getBoundingClientRect().left + el.scrollLeft
    el.scrollLeft = pageLeft + anchor.pageX * scale - anchor.vx
  }, [scale, rowHeights])

  const noteMarginOn = useMemo(
    () =>
      drawTool === 'note' ||
      noteDraft !== null ||
      drawings.some((d) => d.input.kind === 'note') ||
      (() => {
        const deletedObjs = new Set(annotDeletes.map((d) => d.annot.objNum))
        return [...savedNotes.values()].some((l) => l.some((a) => !deletedObjs.has(a.objNum)))
      })(),
    [drawTool, noteDraft, drawings, annotDeletes, savedNotes],
  )

  const recomputeFit = useCallback(() => {
    const mode = fitModeRef.current
    const el = scrollRef.current
    if (!mode || !el || rows.length === 0) return

    const availW = el.clientWidth - SCROLL_PAD * 2 - (noteMarginOn ? NOTE_MARGIN_W + PAGE_GAP : 0)
    const next =
      mode === 'width'
        ? clampScale(availW / maxWidth)
        : clampScale(
            Math.min(
              availW / maxWidth,
              (el.clientHeight - PAGE_GAP * 2) / maxHeight,
            ),
          )
    anchorZoomScroll(next)
    setScale(next)
  }, [rows.length, maxWidth, maxHeight, anchorZoomScroll, noteMarginOn])

  useEffect(() => {
    if (status !== 'ready') return
    recomputeFit()
    const el = scrollRef.current
    if (!el) return
    const ro = new ResizeObserver(recomputeFit)
    ro.observe(el)
    return () => ro.disconnect()
  }, [status, recomputeFit])

  useEffect(() => {
    if (status !== 'ready' || rows.length === 0) return
    const savedView = pendingViewRestoreRef.current
    if (!savedView) return
    const page = Math.min(Math.max(1, savedView.page), pageCount)
    if (page <= 1 && savedView.frac === 0) {
      pendingViewRestoreRef.current = null
      return
    }
    const rowIdx = rowOfVis(page - 1)
    requestAnimationFrame(() =>
      requestAnimationFrame(() => {

        pendingViewRestoreRef.current = null
        const el = scrollRef.current
        const rowEl = el?.querySelector<HTMLElement>(`.pdf-row[data-idx="${rowIdx}"]`)
        if (!el || !rowEl) return
        const rowTopPx =
          rowEl.getBoundingClientRect().top - el.getBoundingClientRect().top + el.scrollTop
        el.scrollTop = rowTopPx + savedView.frac * rowEl.offsetHeight
      }),
    )
  }, [status, rows, pageCount, rowOfVis])

  useEffect(() => {
    if (status !== 'ready' || !filePath || rows.length === 0) return
    const el = scrollRef.current
    if (!el) return
    let timer = 0
    const saveNow = () => {
      window.clearTimeout(timer)

      if (pendingViewRestoreRef.current) return
      saveViewState(
        filePath,
        captureViewState({
          scrollTop: el.scrollTop,
          rowHeights: rowHeights.map((height) => height * scale),
          rowPages: rows.map((_, i) => i * spread + 1),
          gap: PAGE_GAP,
          scale,
          fitMode: fitModeRef.current,
        }),
      )
    }
    const schedule = () => {
      window.clearTimeout(timer)
      timer = window.setTimeout(saveNow, 300)
    }
    el.addEventListener('scroll', schedule, { passive: true })

    window.addEventListener('pagehide', saveNow)
    schedule()
    return () => {
      el.removeEventListener('scroll', schedule)
      window.removeEventListener('pagehide', saveNow)
      window.clearTimeout(timer)
    }
  }, [status, filePath, rows, rowHeights, spread, scale])

  const pageTop = useCallback((visIdx: number) => rowTop(rowOfVis(visIdx)), [rowTop, rowOfVis])

  const handleScroll = useCallback(() => {
    const el = scrollRef.current
    if (!el || rows.length === 0) return
    const anchor = el.scrollTop + el.clientHeight * 0.4
    let rowIdx = 0
    let end = rowTops.length
    while (rowIdx + 1 < end) {
      const mid = Math.floor((rowIdx + end) / 2)
      if (rowTops[mid]! <= anchor) rowIdx = mid
      else end = mid
    }
    const page = rowIdx * spread + 1
    setCurrentPage(page)
    setPageInput(String(page))
  }, [rows.length, rowTops, spread])

  const scrollToPage = (n: number) => {
    const el = scrollRef.current
    if (!el) return
    const target = Math.min(Math.max(1, n), pageCount)
    el.scrollTop = rowTop(rowOfVis(target - 1)) - PAGE_GAP / 2
  }

  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__neuproseControl = (req: ControlRequest) =>
      handlePdfControl(req, {
        loaded: doc !== null && scrollRef.current !== null && rows.length > 0,
        pageCount,
        currentPage,
        scrollToPage,
        selectedText: () => window.getSelection()?.toString() ?? '',
      })
  })

  const scrollAfterReorderRef = useRef<number | null>(null)
  useEffect(() => {
    const origIdx = scrollAfterReorderRef.current
    if (origIdx === null) return
    scrollAfterReorderRef.current = null
    const visIdx = visList.indexOf(origIdx)
    if (visIdx >= 0) scrollToPage(visIdx + 1)
    // eslint-disable-next-line react-hooks/exhaustive-deps -- scrollToPage reads the same render's rows
  }, [visList])

  const formWidgets = visibleFormWidgets(formCatalog, visList)
  const signedFormWidgetIds = useMemo(
    () =>
      new Set(
        drawings.flatMap((drawing) =>
          drawing.formWidgetId === undefined ? [] : [drawing.formWidgetId],
        ),
      ),
    [drawings],
  )
  const hasFillableForm = formWidgets.length > 0
  const activeFormIndex = formWidgets.findIndex((widget) => widget.id === activeFormWidgetId)

  const registerFormControl = (id: string, element: HTMLElement | null) => {
    if (element) formControlRefs.current.set(id, element)
    else formControlRefs.current.delete(id)
  }

  const focusFormWidget = (widget: FormWidget) => {
    const visibleIndex = visList.indexOf(widget.pageIndex)
    if (visibleIndex < 0) return
    setActiveFormWidgetId(widget.id)
    scrollToPage(visibleIndex + 1)
    setCurrentPage(visibleIndex + 1)
    setPageInput(String(visibleIndex + 1))
    let attempts = 0
    const focusWhenMounted = () => {
      const control = formControlRefs.current.get(widget.id)
      if (control) {
        control.focus()
        return
      }
      if (attempts++ < 8) requestAnimationFrame(focusWhenMounted)
    }
    requestAnimationFrame(focusWhenMounted)
  }

  const stepFormWidget = (direction: 1 | -1) => {
    if (formWidgets.length === 0) return
    const current = activeFormIndex >= 0 ? activeFormIndex : direction === 1 ? -1 : 0
    const next = (current + direction + formWidgets.length) % formWidgets.length
    focusFormWidget(formWidgets[next]!)
  }

  const formFieldFilled = (field: FormField): boolean => {
    const edit = formEdits.get(field.name)
    if (field.kind === 'checkbox') return edit ? !!edit.checked : field.checked

    if (field.kind === 'signature') return false
    const value = edit && edit.kind !== 'checkbox' ? (edit.value ?? '') : field.value
    return value.trim().length > 0
  }

  const visibleFormFieldNames = new Set(formWidgets.map((widget) => widget.fieldName))
  const missingRequiredFields = [...(formCatalog?.fields.values() ?? [])].filter(
    (field) =>
      visibleFormFieldNames.has(field.name) &&
      field.required &&
      !field.readOnly &&
      !formFieldFilled(field),
  )

  const applyScale = (next: number, mode: FitMode) => {
    fitModeRef.current = mode
    const clamped = clampScale(next)
    anchorZoomScroll(clamped)
    setScale(clamped)
  }

  const zoomIn = () => applyScale(ZOOM_STEPS.find((s) => s > scale + 0.001) ?? MAX_SCALE, null)
  const zoomOut = () =>
    applyScale([...ZOOM_STEPS].reverse().find((s) => s < scale - 0.001) ?? MIN_SCALE, null)

  const commitPageInput = () => {
    const n = Number.parseInt(pageInput, 10)
    if (Number.isFinite(n)) scrollToPage(n)
    else setPageInput(String(currentPage))
  }

  const staticFormFillsNow = () => {
    const records = new Map(savedStaticFormFills.map((record) => [record.id, record]))
    for (const edit of imageEditsRef.current) {
      if (!edit.staticFill) continue
      if (edit.input.kind === 'deleteImage') {
        records.delete(edit.staticFill.id)
        continue
      }
      records.set(edit.staticFill.id, {
        ...edit.staticFill,
        pageIndex: edit.input.pageIndex,
        rect: edit.input.rect,
      })
    }
    return [...records.values()]
  }
  const staticFormFills = useMemo(staticFormFillsNow, [imageEdits, savedStaticFormFills])

  const ordinaryDirty =
    checkpointRestoreDirty || noteDraftBlocksSave(noteDraft) ||
    markups.length > 0 ||
    annotDeletes.length > 0 ||
    noteEdits.length > 0 ||
    drawings.length > 0 ||
    textEdits.length > 0 ||
    textInserts.length > 0 ||
    imageEdits.length > 0 ||
    stampCfg !== null ||
    formEdits.size > 0 ||
    blankPages.length > 0 ||
    rotations.size > 0 ||
    deleted.size > 0 ||
    order !== null ||
    metadata !== null ||
    protectionDirty ||
    (pendingOutline?.edited ?? false) ||
    pendingAttachmentAdds.length > 0 ||
    pendingAttachmentRemoves.length > 0
  const dirty = redactions.length > 0 || ordinaryDirty || textDraft !== null || noteEditDraft !== null
  useEffect(() => {
    compareGeneration.current++
    compareSidesRef.current = null
    setCompareResult(null)
    setCompareName(null)
    setReviewedPages(new Set())
  }, [doc, dirty])

  useEffect(() => {
    window.pdfApi.setDirty(dirty)
  }, [dirty])

  useEffect(() => {
    if (!editImageMode || !filePath || !doc) {
      setPageImages([])
      return
    }
    let cancelled = false
    window.pdfApi
      .listPageImages(filePath, nativeSourceShaRef.current)
      .then((refs) => {
        if (!cancelled) setPageImages(refs)
      })
      .catch(() => {

      })
    return () => {
      cancelled = true
    }
  }, [editImageMode, filePath, doc])

  const snapshot = (): EditSnapshot => ({
    markups: markupsRef.current,
    annotDeletes: annotDeletesRef.current,
    noteEdits: noteEditsRef.current,
    drawings: drawingsRef.current,
    textEdits: textEditsRef.current,
    textInserts: textInsertsRef.current,
    imageEdits: imageEditsRef.current,
    stampCfg: stampRef.current,
    formEdits: formEditsRef.current,
    blankPages: blankPagesRef.current,
    rotations: rotationsRef.current,
    deleted: deletedRef.current,
    order: orderRef.current,
    metadata: metadataRef.current,
  })

  const pushUndo = (coalesceKey?: string) => {
    closeSaveFence.changed()
    // The delete toast must only offer undo while that deletion is the latest edit.
    setDeleteToast(false)
    if (coalesceKey && coalesceKeyRef.current === coalesceKey) return
    coalesceKeyRef.current = coalesceKey ?? null
    const snap = snapshot()
    setUndoStack((prev) => [...prev.slice(-49), snap])
    setRedoStack([])
    if (writtenRef.current.redo.length > 0) setWritten({ ...writtenRef.current, redo: [] })
  }

  const newId = () => `d${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`

  const editOpContext = (): OpContext => ({
    readOnly,
    pageCount: pageCountNow(),
    deleted: deletedRef.current,
    claimedImages: new Set(
      imageEditsRef.current.flatMap((e) =>
        e.input.kind === 'insertImage'
          ? []
          : [`${e.input.pageIndex}:${imageRectKey(e.input.oldRect)}`],
      ),
    ),
  })

  const applyEditOps = (ops: Op[], opts?: { coalesceKey?: string }): PlanResult => {
    const structuralIndex = ops.findIndex(
      (op) => op.op === 'rotatePages' || op.op === 'deletePage' || op.op === 'setPageOrder',
    )
    if (redactions.length > 0 && structuralIndex >= 0) {
      return {
        ops: [],
        records: [],
        touched: new Set(),
        failures: [
          { index: structuralIndex, op: ops[structuralIndex]!, error: t('redactStructureBlocked') },
        ],
      }
    }
    const plan = planEditOps(ops, editOpContext(), newId)
    if (plan.failures.length > 0 || plan.ops.length === 0) return plan
    pushUndo(opts?.coalesceKey)
    const base = snapshot()
    const { ops: planned, touched } = plan
    const reduce = <K extends Bucket>(bucket: K, prev: EditSnapshot[K]) =>
      reduceBucket(bucket, prev, planned, base)
    if (touched.has('markups')) {
      markupsRef.current = reduce('markups', markupsRef.current)
      setMarkups(markupsRef.current)
    }
    if (touched.has('annotDeletes')) {
      annotDeletesRef.current = reduce('annotDeletes', annotDeletesRef.current)
      setAnnotDeletes(annotDeletesRef.current)
    }
    if (touched.has('noteEdits')) {
      noteEditsRef.current = reduce('noteEdits', noteEditsRef.current)
      setNoteEdits(noteEditsRef.current)
    }
    if (touched.has('drawings')) {
      drawingsRef.current = reduce('drawings', drawingsRef.current)
      setDrawings(drawingsRef.current)
    }
    if (touched.has('textEdits')) applyTextEdits((p) => reduce('textEdits', p))
    if (touched.has('textInserts')) commitTextInserts(reduce('textInserts', textInsertsRef.current))
    if (touched.has('imageEdits')) updateImageEdits((p) => reduce('imageEdits', p))
    if (touched.has('stampCfg')) {
      stampRef.current = reduce('stampCfg', stampRef.current)
      setStampCfg(stampRef.current)
    }
    if (touched.has('formEdits')) {
      formEditsRef.current = reduce('formEdits', formEditsRef.current)
      setFormEdits(formEditsRef.current)
    }
    if (touched.has('blankPages')) commitBlankPages(reduce('blankPages', blankPagesRef.current))
    if (touched.has('rotations')) {
      rotationsRef.current = reduce('rotations', rotationsRef.current)
      setRotations(rotationsRef.current)
    }
    if (touched.has('deleted')) {
      deletedRef.current = reduce('deleted', deletedRef.current)
      setDeleted(deletedRef.current)
    }
    if (touched.has('order')) {
      orderRef.current = reduce('order', orderRef.current)
      setOrder(orderRef.current)
    }
    if (touched.has('metadata')) {
      metadataRef.current = reduce('metadata', metadataRef.current)
      setMetadata(metadataRef.current)
    }
    return plan
  }

  const applyEditOpsRef = useRef(applyEditOps)
  applyEditOpsRef.current = applyEditOps

  const textEditListOps = (prev: LocalTextEdit[], next: LocalTextEdit[]): Op[] => {
    const keep = new Set(next.map((e) => e.id))
    const before = new Map(prev.map((e) => [e.id, e]))
    return [
      ...prev.filter((e) => !keep.has(e.id)).map((e): Op => ({ op: 'removeTextEdit', id: e.id })),
      ...next
        .filter((e) => before.get(e.id) !== e)
        .map((e): Op => ({
          op: 'putTextEdit',
          id: e.id,
          input: e.input,
          cover: e.cover,
          moveBy: e.moveBy,
          baseInk: e.baseInk,
          baseFont: e.baseFont,
          paper: e.paper,
        })),
    ]
  }

  const commitOrder = (vis: number[]) =>
    applyEditOps([
      {
        op: 'setPageOrder',
        order: [...vis, ...allSizes.map((_, i) => i).filter((i) => !vis.includes(i))],
      },
    ])

  const applySnapshot = (s: EditSnapshot) => {
    closeSaveFence.changed()
    markupsRef.current = s.markups
    formEditsRef.current = s.formEdits
    annotDeletesRef.current = s.annotDeletes
    noteEditsRef.current = s.noteEdits
    drawingsRef.current = s.drawings
    rotationsRef.current = s.rotations
    deletedRef.current = s.deleted
    orderRef.current = s.order
    metadataRef.current = s.metadata
    setMarkups(s.markups)
    setAnnotDeletes(s.annotDeletes)
    setNoteEdits(s.noteEdits)
    setDrawings(s.drawings)
    applyTextEdits(() => s.textEdits)
    commitTextInserts(s.textInserts)
    commitBlankPages(s.blankPages)
    updateImageEdits(() => s.imageEdits)
    setTextDraft(null)

    setNoteEditDraft(null)
    setStampCfg(s.stampCfg)
    setFormEdits(s.formEdits)
    setRotations(s.rotations)
    setDeleted(s.deleted)
    setOrder(s.order)
    setMetadata(s.metadata)

    setSelected(null)
  }

  const undo = () => {
    setDeleteToast(false)
    const top = undoStack[undoStack.length - 1]
    if (!top) return void stepWritten('undo')

    const cur = snapshot()
    setRedoStack((r) => [...r, cur])
    setUndoStack((u) => u.slice(0, -1))
    applySnapshot(top)
    coalesceKeyRef.current = null
  }

  const redo = () => {
    const top = redoStack[redoStack.length - 1]
    if (!top) return void stepWritten('redo')
    const cur = snapshot()
    setUndoStack((u) => [...u, cur])
    setRedoStack((r) => r.slice(0, -1))
    applySnapshot(top)
    coalesceKeyRef.current = null
  }

  const reviewSha = nativeSourceShaRef.current
  const extractionEnabled = status === 'ready' && !!filePath && !!reviewSha && !dirty && !documentEncrypted
  const extractionArmed = extractionEnabled && sidebar === 'extraction' && extractionPicker?.doc === doc
  useEffect(() => {
    if (sidebar !== 'extraction' || !extractionEnabled) setExtractionPicker(null)
  }, [sidebar, extractionEnabled, doc])

  const locateExtraction = (region: Region | null) => {
    if (!region) { setExtractionMark(null); return }
    if (!doc || !extractionEnabled) return
    const el = scrollRef.current, visIdx = visList.indexOf(region.pageIndex)
    if (!el || visIdx < 0) return
    const box = pdfRectToCss(pageGeom(region.pageIndex), region.rect, scale)
    setExtractionMark({ doc, region })
    el.scrollTop = Math.max(0, pageTop(visIdx) + box.top + box.height / 2 - el.clientHeight / 2)
    requestAnimationFrame(() => {
      const page = el.querySelector(`.pdf-page[data-page="${region.pageIndex}"]`)
      if (!page) return
      const viewport = el.getBoundingClientRect()
      const left = page.getBoundingClientRect().left + box.left
      if (left < viewport.left || left + box.width > viewport.right)
        el.scrollLeft += left + box.width / 2 - (viewport.left + el.clientWidth / 2)
    })
  }
  const readingPage = visList[currentPage - 1] ?? -1
  const activeReview = !dirty && reviewBinding?.path === filePath && reviewBinding.sha === reviewSha ? reviewBinding : null
  useEffect(() => {
    let active = true
    setReviewBinding(null)
    if (doc && filePath && reviewSha) {
      void window.pdfApi.ocrReview(filePath, reviewSha).then(data => {
        if (active) setReviewBinding({ path: filePath, sha: reviewSha, data })
      }).catch(() => {})
    }
    return () => { active = false }
  }, [doc, filePath, reviewSha, reviewReload])
  useEffect(() => {
    if (sidebar !== 'reading') return
    let active = true
    const recognized = ocrPages.get(readingPage)
    setOriginalReading(recognized?.entry.text ?? '')
    setOriginalReadingReady(Boolean(recognized))
    if (!recognized && doc && readingPage >= 0 && readingPage < doc.numPages)
      void searchIndexCache.get(doc).then(index => {
        if (active) {
          setOriginalReading(index[readingPage]?.text ?? '')
          setOriginalReadingReady(true)
        }
      }).catch(() => { if (active) setOriginalReadingReady(true) })
    return () => { active = false }
  }, [doc, readingPage, sidebar, ocrPages, searchIndexCache])

  const saveReadingReview = async (change: { page: number; text: string | null } | { id: string; region: PdfReviewedRegion | null }) => {
    if (!activeReview || !reviewSha || !doc) return false
    try {
      const data = await window.pdfApi.ocrReview(filePath, reviewSha, { ...change, expectedRevision: activeReview.data.revision })
      setReviewBinding(previous => previous === activeReview ? { ...activeReview, data } : previous)
      return true
    } catch (error) {
      showNotice(error instanceof Error ? error.message : String(error))
      setReviewReload(previous => previous + 1)
      return false
    }
  }

  const getSearchIndex = useCallback((): Promise<SearchIndex> | null => {
    if (!doc) return null
    const base = searchIndexCache.get(doc)
    if (!activeReview && ocrPages.size === 0) return base
    return base.then(idx => idx.map((entry, i) => {
      const confirmed = activeReview?.data.pages[i + 1]
      const ocr = ocrPages.get(i)?.entry
      const selected = confirmed !== undefined ? reviewedPageEntry(confirmed) : ocr ?? entry
      return withReviewedRegions(selected, activeReview?.data.regions?.filter(region => region.page === i + 1) ?? [], selected === ocr)
    }))
  }, [doc, ocrPages, searchIndexCache, activeReview])

  const startOcrPass = useCallback(
    (pending: number[] | null, doneBefore = 0) => {
      if (!doc) return
      const live = ocrAbortRef.current
      const controller = live && !live.signal.aborted ? live : new AbortController()
      ocrAbortRef.current = controller
      setOcrRun((prev) => ({
        done: doneBefore,
        total: prev?.total ?? 0,
        stop: null,
        pending: null,
      }))
      void (async () => {
        let result: AutoOcrResult | null = null
        try {
          result = await runAutoOcr({
            doc,
            cache: searchIndexCache,
            fromPage: () => currentOrigIdxRef.current,
            ...(pending === null ? {} : { pending }),
            signal: controller.signal,
            geom: (origIdx) => pageGeomRef.current(origIdx),
            render: renderPageForOcr,
            ocrPage: (png) => window.pdfApi.ocrPage(png),
            onPage: (origIdx, data) => setOcrPages((prev) => new Map(prev).set(origIdx, data)),
            onProgress: (done, total) =>
              setOcrRun({ done: doneBefore + done, total, stop: null, pending: null }),
          })
        } catch {

        }
        if (ocrAbortRef.current !== controller) return

        setOcrRun(
          result && (result.stop === 'cap' || result.stop === 'cancelled')
            ? {
                done: doneBefore + result.done,
                total: result.total,
                stop: result.stop,
                pending: result.pending,
              }
            : null,
        )
      })()
    },
    [doc, searchIndexCache],
  )

  const ocrPending = ocrRun?.stop === 'cap' ? (ocrRun.pending ?? null) : null

  useEffect(() => {
    setOcrPages(new Map())
    setOcrRun(null)
    if (!doc || sizes.length !== doc.numPages) return
    startOcrPass(null)
    return () => {

      ocrAbortRef.current?.abort()
      ocrAbortRef.current = null
    }
  }, [doc, sizes.length, searchIndexCache, startOcrPass])

  useEffect(() => {
    setPageBlocks(new Map())
    setDocFonts(new Map())
    clearBlockHover()

    clearLineHover()

  }, [doc])

  useEffect(() => {
    if (!editTextMode || readOnly || !doc) return
    const missing: number[] = []
    for (const r of visibleRows)
      for (const i of rows[r] ?? []) if (!pageBlocks.has(i)) missing.push(i)
    if (missing.length === 0) return
    const index = getSearchIndex()
    if (!index) return
    let stale = false
    void index.then((entries) => {
      if (stale) return
      const grouped = new Map<number, TextBlock[]>()
      for (const i of missing) {
        const entry = entries[i]
        grouped.set(i, entry ? groupPageBlocks(entry) : [])
      }
      setPageBlocks((prev) => {
        const next = new Map(prev)
        for (const [i, blocks] of grouped) if (!next.has(i)) next.set(i, blocks)
        return next
      })

      for (const [i, blocks] of grouped)
        for (const b of blocks) for (const l of b.lines) if (l.font) void resolveDocFont(i, l.font)
    })
    return () => {
      stale = true
    }
  }, [editTextMode, readOnly, doc, visibleRows, rows, pageBlocks, getSearchIndex])

  useEffect(() => {
    setSavedMarkups(new Map())
    setSavedNotes(new Map())
    setActiveNote(null)
  }, [doc])

  useEffect(() => {
    if (!doc) return
    const missing: number[] = []
    for (const r of visibleRows)
      for (const i of rows[r] ?? []) if (!savedMarkups.has(i)) missing.push(i)
    if (missing.length === 0) return
    let stale = false
    void (async () => {
      const markupEntries: [number, SavedMarkupAnnot[]][] = []
      const noteEntries: [number, SavedNoteAnnot[]][] = []
      for (const origIdx of missing) {
        const { markups: markupList, notes: noteList } = await loadSavedAnnots(doc, origIdx)
        markupEntries.push([origIdx, markupList])
        noteEntries.push([origIdx, noteList])
      }
      if (!stale) {
        setSavedMarkups((prev) => new Map([...prev, ...markupEntries]))
        setSavedNotes((prev) => new Map([...prev, ...noteEntries]))
      }
    })()
    return () => {
      stale = true
    }
  }, [doc, visibleRows, rows, savedMarkups])

  useEffect(() => {
    if (!searchOpen || !searchQuery.trim()) {
      setSearchMatches([])
      setSearchCur(0)
      return
    }
    let cancelled = false
    const timer = setTimeout(() => {
      void getSearchIndex()?.then((idx) => {
        if (cancelled) return
        setSearchMatches(
          searchInIndex(idx, searchQuery.trim(), {
            matchCase: searchMatchCase,
            wholeWord: searchWholeWord,
          }),
        )
        setSearchCur(0)
      })
    }, 200)
    return () => {
      cancelled = true
      clearTimeout(timer)
    }
  }, [searchOpen, searchQuery, searchMatchCase, searchWholeWord, getSearchIndex])

  const activeMatches = useMemo(
    () => searchMatches.filter((m) => !deleted.has(m.pageIndex)),
    [searchMatches, deleted],
  )
  const searchCurClamped = Math.min(searchCur, Math.max(0, activeMatches.length - 1))

  const gotoMatch = useCallback(
    (idx: number) => {
      const m = activeMatches[idx]
      const el = scrollRef.current
      if (!m || !el) return
      const visIdx = visList.indexOf(m.pageIndex)
      if (visIdx < 0) return
      const box = pdfRectToCss(pageGeom(m.pageIndex), m.rects[0] ?? [0, 0, 0, 0], scale)
      el.scrollTop = Math.max(0, pageTop(visIdx) + box.top - el.clientHeight * 0.35)
    },
    [activeMatches, visList, pageGeom, scale, pageTop],
  )

  useEffect(() => {
    if (!searchOpen || activeMatches.length === 0) return
    const last = searchJumpRef.current
    if (last && last.matches === activeMatches && last.cur === searchCurClamped) return
    searchJumpRef.current = { matches: activeMatches, cur: searchCurClamped }
    gotoMatch(searchCurClamped)
  }, [searchOpen, activeMatches, searchCurClamped, gotoMatch])

  const searchStep = (dir: 1 | -1) => {
    const n = activeMatches.length
    if (n === 0) return
    setSearchCur((searchCurClamped + dir + n) % n)
  }

  const openSearch = () => {
    setSearchOpen(true)
    requestAnimationFrame(() => {
      searchInputRef.current?.focus()
      searchInputRef.current?.select()
    })
  }

  const closeSearch = () => setSearchOpen(false)

  const selectionQuads = (range?: Range): Map<number, number[][]> | null => {
    const el = scrollRef.current
    if (!el) return null
    const byVisPage = selectionQuadsByPage(
      el,
      visList.map((i) => pageGeom(i)),
      scale,
      range,
    )
    if (!byVisPage) return null
    const quads = new Map<number, number[][]>()
    for (const [visIdx, q] of byVisPage) {
      const origIdx = visList[visIdx]
      if (origIdx !== undefined) quads.set(origIdx, q)
    }
    return quads.size > 0 ? quads : null
  }
  const pdfFocusGeometryDigest = () => JSON.stringify({
    source: nativeSourceShaRef.current,
    pages: visListOf(orderRef.current).map((pageIndex) => [pageIndex, pageGeomRef.current(pageIndex)]),
  })

  const canPreviewPdfPage = (pageIndex: number): boolean =>
    isPdfPageCanvasPreviewSafe(pageIndex, {
      ready: status === 'ready',
      globalOverlay: !!(redactionRequestInFlightRef.current || redactionCopyInFlight || textDraft || drawTool ||
        editTextMode || editImageMode || pendingSign || imagePick || pendingTextInsert || stampCfg ||
        formEdits.size || postSaveRenderWaitRef.current),
      redactions, textEdits, textInserts, imageEdits, drawings, markups, livePreview, savedNotes,
      formWidgets: formCatalog?.byPage ?? null,
      noteDraftPage: noteDraft?.origIdx ?? null,
      selectedMarkupPage: selected?.kind === 'savedMarkup' ? selected.annot.pageIndex : null,
      searchMatchPages: searchOpen ? activeMatches : [],
    })

  useEffect(() => {
    setHighlightArmed(false)
    highlightDrag.current = false
  }, [currentPage, ribbonTab])

  useEffect(() => {
    if (readOnly || drawTool || editTextMode || editImageMode || pendingTextInsert || imagePick || pendingSign) {
      setHighlightArmed(false)
      highlightDrag.current = false
    }
  }, [readOnly, drawTool, editTextMode, editImageMode, pendingTextInsert, imagePick, pendingSign])

  const handleMouseUp = (event?: ReactMouseEvent) => {
    const useArmed = event !== undefined && highlightArmed && highlightDrag.current
    if (event) highlightDrag.current = false
    const startedSource = nativeSourceShaRef.current
    if ((event && event.button !== 0) || (editTextMode && !readOnly)) return
    setTimeout(() => {
      const el = scrollRef.current
      const sel = window.getSelection()
      if (nativeSourceShaRef.current !== startedSource || !el || !sel || sel.isCollapsed || sel.rangeCount !== 1) {
        setSelPopup(null)
        return
      }
      const range = sel.getRangeAt(0)
      if (!el.contains(range.commonAncestorContainer)) return
      const box = range.getBoundingClientRect()
      const quads = box.width >= 1 || box.height >= 1 ? selectionQuads(range) : null
      if (!quads) { setSelPopup(null); return }
      if (useArmed && !readOnly) {
        applyMarkup('highlight', quads, false)
        setHighlightArmed(false)
        setSelPopup(null)
        sel.removeAllRanges()
        return
      }
      setSelPopup({
        x: Math.min(Math.max(box.left + box.width / 2, 70), window.innerWidth - 70),
        y: box.top >= 52 ? box.top - 44 : Math.min(box.bottom + 8, window.innerHeight - 44),
        quads,
      })
    }, 0)
  }

  useEffect(() => {
    const onSelectionKeyUp = (event: KeyboardEvent) => {
      const target = event.target
      if (target instanceof HTMLElement && target.closest('input, textarea, [contenteditable="true"]')) return
      if (
        !['Shift', 'ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End', 'PageUp', 'PageDown'].includes(event.key) &&
        !((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'a')
      ) return
      const selection = window.getSelection()
      const scroll = scrollRef.current
      if (!scroll) return
      if (selection?.rangeCount) {
        if (!scroll.contains(selection.getRangeAt(0).commonAncestorContainer)) return
      } else if (target !== document.body) return
      handleMouseUp()
    }
    document.addEventListener('keyup', onSelectionKeyUp)
    return () => document.removeEventListener('keyup', onSelectionKeyUp)
  })

  const markupMatching = (
    origIdx: number,
    type: MarkupType,
    quads: number[][],
  ): { pending: LocalMarkup } | { saved: SavedMarkupAnnot } | null => {
    const pending = markups.find(
      (m) => m.pageIndex === origIdx && m.type === type && quadSetsMatch(m.quads, quads),
    )
    if (pending) return { pending }
    const pendingDeleted = new Set(annotDeletes.map((d) => d.annot.objNum))
    const saved = (savedMarkups.get(origIdx) ?? []).find(
      (a) => a.type === type && !pendingDeleted.has(a.objNum) && quadSetsMatch(a.quads, quads),
    )
    return saved ? { saved } : null
  }

  const applyMarkup = (type: MarkupType, selQuads = selectionQuads(), toggle = true) => {
    if (readOnly) return
    if (!selQuads) {
      setSelPopup(null)
      return
    }
    const matches = [...selQuads].map(
      ([origIdx, quads]) => [origIdx, quads, markupMatching(origIdx, type, quads)] as const,
    )
    if (toggle && matches.every(([, , m]) => m !== null)) {

      applyEditOps(
        matches.flatMap(([, , m]): Op[] =>
          m && 'pending' in m
            ? [{ op: 'removeMarkup', id: m.pending.id }]
            : m && 'saved' in m
              ? [{ op: 'deleteSavedAnnot', annot: m.saved }]
              : [],
        ),
      )
      return
    }

    applyEditOps(
      matches.flatMap(([origIdx, quads, m]): Op[] =>
        m
          ? []
          : [
              {
                op: 'addMarkup',
                markup: {
                  pageIndex: origIdx,
                  type,
                  color: type === 'highlight' ? highlightColor : MARKUP_COLORS[type],
                  quads,
                },
              },
            ],
      ),
    )
  }

  const bodyRangeForMenu = (event: ReactMouseEvent) => {
    const target = event.target
    if (!(target instanceof Element) || !target.closest('.pdf-page .textLayer, .pdf-page .pdf-ocr-layer')) return null
    const sel = window.getSelection()
    if (!sel || sel.rangeCount !== 1 || sel.isCollapsed) return null
    const range = sel.getRangeAt(0)
    if (!scrollRef.current?.contains(range.commonAncestorContainer) || !range.toString().trim()) return null
    if ((event.clientX || event.clientY) && !Array.from(range.getClientRects()).some(rect =>
      event.clientX >= rect.left && event.clientX <= rect.right && event.clientY >= rect.top && event.clientY <= rect.bottom)) return null
    return range
  }

  const bodyQuoteSelection = () => {
    const el = scrollRef.current
    if (!doc || status !== 'ready' || !bodyMenu || bodyMenu.doc !== doc || !el ||
        bodyMenu.focusGeometryDigest !== pdfFocusGeometryDigest()) return
    const range = bodyMenu.range, quads = selectionQuads(range)
    if (!quads || !selectionTextHasPageGeometry(range, el, new Set(quads.keys()), true)) return
    const focus: PdfFocusSelection = {
      text: range.toString(),
      pages: [...quads].map(([pageIndex, entries]) => ({ pageIndex, rects: entries.map(quadToRect) })),
    }
    const quote = pdfSelectionQuote(focus, visList, idx => redactions.some(item => item.pageIndex === idx))
    if (quote) return { focus, quote, pages: [...quads.keys()], range, el }
  }

  const insertBodyQuote = () => {
    const selection = bodyQuoteSelection()
    if (!selection || !doc || !bodyMenu) return
    const { focus, quote, pages, range, el } = selection
    const authority = nativePdfAuthorityRef.current
    try {
      const expiresAt = Date.now() + PDF_FOCUS_TTL_MS
      const focusToken = authority?.captureFocus(focus)
      if (!authority || !focusToken) throw new Error('HOST_UNAVAILABLE: The PDF live editor is not ready')
      const image = capturePdfSelectionPreview({ scroll: el, range, document: doc, selection: focus,
        pageOrder: visList, geometry: pageGeom, rotationDelta: rotDelta, scale, pageIsSafe: canPreviewPdfPage })
      setInsertedQuote({ doc, revision: authority.currentRevision(), focusGeometryDigest: bodyMenu.focusGeometryDigest,
        expiresAt, quote, focusToken, pages, image })
      setAiCollapsed(false)
      requestAnimationFrame(() => aiDockRef.current?.querySelector<HTMLTextAreaElement>('.ai-v3-textarea')?.focus())
    } catch (error) { opFailed(error instanceof Error ? error.message : String(error)) }
  }

  const activeMarkupTypes = useMemo(() => {
    const active = new Set<MarkupType>()
    if (!selPopup) return active
    for (const type of ['highlight', 'underline', 'squiggly', 'strikeout'] as const) {
      if ([...selPopup.quads].every(([origIdx, quads]) => markupMatching(origIdx, type, quads)))
        active.add(type)
    }
    return active

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selPopup, markups, annotDeletes, savedMarkups])

  const popupPos = (x: number, y: number) => ({
    x: Math.min(Math.max(x, 70), window.innerWidth - 70),
    y: y >= 96 ? y - 48 : Math.min(y + 12, window.innerHeight - 44),
  })

  const clampFloatingBar = (el: HTMLElement | null) => {
    if (!el) return
    el.style.marginLeft = '0px'
    const r = el.getBoundingClientRect()
    const pad = 8
    const shift = r.left < pad ? pad - r.left : Math.min(0, window.innerWidth - pad - r.right)
    el.style.marginLeft = `${shift}px`
  }
  const selPopupRef = useRef<HTMLDivElement>(null)
  useLayoutEffect(() => {
    clampFloatingBar(selPopupRef.current)
  }, [selPopup])
  const delPopupRef = useRef<HTMLDivElement>(null)
  useLayoutEffect(() => {
    clampFloatingBar(delPopupRef.current)
  }, [selected])
  const textEditBarRef = useRef<HTMLDivElement>(null)

  const flipBelowIfClipped = (el: HTMLElement | null, offset: string) => {
    if (!el) return
    el.style.top = ''
    el.style.bottom = ''
    const clipTop = scrollRef.current?.getBoundingClientRect().top ?? 0
    if (el.getBoundingClientRect().top < clipTop) {
      el.style.bottom = 'auto'
      el.style.top = offset
    }
  }
  const placeTextEditBars = () => {
    flipBelowIfClipped(textEditBarRef.current, 'calc(100% + 5px)')
    clampFloatingBar(textEditBarRef.current)
  }

  useLayoutEffect(placeTextEditBars, [textDraft])

  useEffect(() => {
    if (!textDraft) return
    const el = scrollRef.current
    if (!el) return
    el.addEventListener('scroll', placeTextEditBars, { passive: true })
    return () => el.removeEventListener('scroll', placeTextEditBars)

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [textDraft])

  const handlePageClick = (origIdx: number, e: ReactMouseEvent<HTMLDivElement>) => {

    if (!(e.target as Element).closest?.('.pdf-page-content')) return
    const sel = window.getSelection()
    if (sel && !sel.isCollapsed) return
    const box = e.currentTarget.getBoundingClientRect()
    const g = pageGeom(origIdx)
    const [px, py] = viewToPdf(g, (e.clientX - box.left) / scale, (e.clientY - box.top) / scale)
    const hitQuads = (quads: number[][]) =>
      quads.some((q) => {
        const r = quadToRect(q)
        return px >= r[0] && px <= r[2] && py >= r[1] && py <= r[3]
      })
    const select = (selection: AnnotSelection) => {
      e.stopPropagation()
      setSelected(selection)
    }
    const at = popupPos(e.clientX, e.clientY)
    const onPage = markups.filter((m) => m.pageIndex === origIdx)
    for (let i = onPage.length - 1; i >= 0; i--) {
      const m = onPage[i]!
      if (hitQuads(m.quads)) return select({ kind: 'markup', id: m.id, ...at })
    }
    if (readOnly) return

    const pendingDeleted = new Set(annotDeletes.map((d) => d.annot.objNum))
    const saved = savedMarkups.get(origIdx) ?? []
    for (let i = saved.length - 1; i >= 0; i--) {
      const a = saved[i]!
      if (pendingDeleted.has(a.objNum) || !hitQuads(a.quads)) continue
      return select({ kind: 'savedMarkup', annot: a, ...at })
    }
  }

  const moveDrawing = (id: string, dx: number, dy: number) => {
    setSelected(null)
    applyEditOps([{ op: 'moveDrawing', id, dx, dy }])
  }

  const resizeDrawing = (id: string, rect: [number, number, number, number]) => {
    applyEditOps([{ op: 'setDrawingRect', id, rect }])
  }

  const isFoldableLineEdit = (i: TextEditInput) => i.origin === undefined && !i.translate

  const lineEditCharStyles = (i: TextEditInput): string[] | undefined => {
    const baseKey = encodeStyle({
      color: i.newColor ? rgb255ToHex(i.newColor) : undefined,
      font: i.newFont,
      size: i.newFontSize,
      bold: i.newBold ? true : undefined,
      italic: i.newItalic ? true : undefined,
    })
    const keyRuns = styleRunsToKeyRuns(i.styleRuns ?? i.colorRuns ?? [])
    if (!baseKey && keyRuns.length === 0) return undefined
    const perChar = runsToColors(i.newText.length, keyRuns)
    return perChar.map((k) => (k ? patchStyle(baseKey, decodeStyle(k)) : baseKey))
  }

  const foldBlockValue = (
    origIdx: number,
    block: TextBlock,
    blockText: string,
    edits: LocalTextEdit[] = textEditsRef.current,
  ): { value: string; editId: string; foldedIds: string[]; charStyles?: string[] } | null => {
    const inside = edits.filter((e) => {
      if (e.input.pageIndex !== origIdx) return false
      const r = e.input.rect
      const cx = (r[0] + r[2]) / 2
      const cy = (r[1] + r[3]) / 2
      return (
        cx >= block.rect[0] && cx <= block.rect[2] && cy >= block.rect[1] && cy <= block.rect[3]
      )
    })
    if (inside.length === 0) return null
    if (!inside.every((e) => isFoldableLineEdit(e.input))) return null

    const offsets: number[] = []
    let acc = 0
    for (const l of block.lines) {
      offsets.push(acc)
      acc += l.text.replace(/\s+/g, '').length
    }
    const outRanges: [number, number][] = []
    const folded = spliceBlockText(
      blockText,
      inside.map((e) => {
        const cy = (e.input.rect[1] + e.input.rect[3]) / 2
        const li = block.lines.findIndex((l) => cy >= l.rect[1] && cy <= l.rect[3])
        return { oldText: e.input.oldText, newText: e.input.newText, hint: offsets[li] ?? 0 }
      }),
      outRanges,
    )
    if (folded === null) return null

    let styles: string[] | undefined
    for (const [k, e] of inside.entries()) {
      const perChar = lineEditCharStyles(e.input)
      if (!perChar) continue
      const [s0] = outRanges[k]!

      const unified = unifyRadicals(e.input.newText)
      const onUnified =
        unified === e.input.newText ? perChar : mapCharColors(e.input.newText, perChar, unified)
      styles ??= new Array<string>(folded.length).fill('')
      for (let i = 0; i < onUnified.length && s0 + i < folded.length; i++)
        styles[s0 + i] = onUnified[i]!
    }
    return {
      value: folded,
      editId: inside[0]!.id,
      foldedIds: inside.slice(1).map((e) => e.id),
      charStyles: styles?.some((k) => k) ? styles : undefined,
    }
  }

  const resolveDocFont = async (origIdx: number, fontId: string): Promise<DocFontStyle | null> => {
    const cached = docFontsRef.current.get(fontId)
    if (cached) return cached
    if (!doc || isBlankPage(origIdx)) return null
    try {
      const page = await doc.getPage(origIdx + 1)
      const f = page.commonObjs.get(fontId) as { name?: string } | null
      if (!f?.name) return null
      const style = mapDocFont(f.name)
      setDocFonts((prev) => new Map(prev).set(fontId, style))
      return style
    } catch {

      return null
    }
  }

  const samplePaper = (origIdx: number, rect: readonly [number, number, number, number]) =>
    samplePaperColor(
      document.querySelector(`.pdf-page[data-page="${origIdx}"]`),
      pdfRectToCss(pageGeom(origIdx), rect, scale),
    ) ?? undefined

  const seedDraftFont = (origIdx: number, rect: [number, number, number, number]) => {
    const index = getSearchIndex()
    if (!index) return
    void index.then(async (entries) => {
      const items = entries[origIdx]?.items
      if (!items) return
      const weight = new Map<string, number>()
      for (const it of items) {
        if (!it.font) continue
        const cx = it.x + it.w / 2
        const cy = it.y + it.h / 2
        if (cx < rect[0] || cx > rect[2] || cy < rect[1] || cy > rect[3]) continue
        weight.set(it.font, (weight.get(it.font) ?? 0) + (it.end - it.start))
      }
      let best: string | undefined
      let bestN = 0
      for (const [f, n] of weight)
        if (n > bestN) {
          bestN = n
          best = f
        }
      if (!best) return
      const style = await resolveDocFont(origIdx, best)
      if (!style) return
      setTextDraft((d) =>
        d && d.origIdx === origIdx && d.rect === rect && !d.seedFont
          ? { ...d, seedFont: style }
          : d,
      )
    })
  }

  const pendingDraft = (te: LocalTextEdit): TextDraft => {

    const blk =
      te.input.origin && te.input.lineLeading
        ? {
            leftPt: te.input.origin[0],
            firstBaseline: te.input.origin[1],
            widthPt: te.input.rect[2] - te.input.rect[0],
            lineHeight:
              te.input.lineLeading *
              (te.input.fontSize / (te.input.newFontSize ?? te.input.fontSize)),
            align: te.input.align ?? ('left' as const),

            bottomPt: te.input.rect[1] + (te.moveBy?.[1] ?? 0),
          }
        : undefined
    const value = blk
      ? (te.input.blockSource ?? joinBlockLines(te.input.newText.split('\n')))
      : te.input.newText

    const keyRuns = styleRunsToKeyRuns(te.input.styleRuns ?? te.input.colorRuns ?? [])
    const onNew = keyRuns.length ? runsToColors(te.input.newText.length, keyRuns) : undefined
    return {
      origIdx: te.input.pageIndex,
      rect: te.input.rect,
      oldText: te.input.oldText,
      fontSize: te.input.fontSize,
      value,
      charStyles: onNew
        ? value === te.input.newText
          ? onNew
          : mapCharColors(te.input.newText, onNew, value)
        : undefined,
      size: te.input.newFontSize,
      color: te.input.newColor ? rgb255ToHex(te.input.newColor) : undefined,
      font: te.input.newFont,
      bold: te.input.newBold ? true : undefined,
      italic: te.input.newItalic ? true : undefined,
      editId: te.id,
      cover: te.cover,
      seedInk: te.baseInk,
      seedFont: te.baseFont,
      paper: te.paper,
      block: blk,
      moveBy: te.moveBy,
    }
  }

  const startBlockEdit = (
    origIdx: number,
    block: TextBlock,
    fallbackSpan?: HTMLElement,
    preselect?: [number, number],
  ) => {

    const pending = pendingEditFor(origIdx, block)
    if (pending) {
      setSelected(null)
      draftSelectedRef.current = false
      draftPreselectRef.current = null
      setTextDraft(pendingDraft(pending))
      return
    }
    const oldText = joinBlockLines(block.lines.map((l) => l.text))
    if (!oldText.trim()) return
    const rect: [number, number, number, number] = [...block.rect]
    const fold = foldBlockValue(origIdx, block, oldText)
    setSelected(null)
    draftSelectedRef.current = false

    draftPreselectRef.current = preselect && (fold?.value ?? oldText) === oldText ? preselect : null
    setTextDraft({
      origIdx,
      rect,
      oldText,
      fontSize: block.fontSize,
      value: fold?.value ?? oldText,
      paper: samplePaper(origIdx, rect),
      charStyles: fold?.charStyles,
      editId: fold?.editId,
      foldedIds: fold && fold.foldedIds.length > 0 ? fold.foldedIds : undefined,
      foldBase: fold?.value,
      foldStyles: fold?.charStyles,
      block: {
        leftPt: block.rect[0],
        firstBaseline: block.lines[0]!.y,
        widthPt: block.rect[2] - block.rect[0],
        lineHeight: block.lineHeight,
        align: block.align,
        bottomPt: block.rect[1],
      },
    })
    seedDraftFont(origIdx, rect)
    if (filePath) {
      const probe: TextEditInput = {
        pageIndex: origIdx,
        rect,
        oldText,
        newText: oldText,
        fontSize: block.fontSize,
      }
      void window.pdfApi
        .validateTextEdits({ path: filePath, sourceSha256: nativeSourceShaRef.current, edits: [probe] })
        .then(([v]) => {
          if (!v) return
          if (v.reason) {

            const d = textDraftRef.current
            if (!d || d.origIdx !== origIdx || d.rect !== rect) return
            if (d.value !== (d.foldBase ?? d.oldText)) return
            setTextDraft(null)
            if (fallbackSpan?.isConnected) openLineEdit(origIdx, fallbackSpan)
            return
          }
          setTextDraft((d) => {
            if (!d || d.origIdx !== origIdx || d.rect !== rect) return d
            let next = d
            if (v.bounds) next = { ...next, cover: v.bounds }
            next = seedDraftColors(next, v)
            return next
          })
        })
        .catch(() => {

        })
    }
  }

  const dragEditFromSelection = (origIdx: number, e: ReactMouseEvent<HTMLDivElement>): boolean => {
    const sel = window.getSelection()
    if (!sel || sel.isCollapsed || sel.rangeCount === 0) return false
    const range = sel.getRangeAt(0)
    const layer = e.currentTarget.querySelector('.textLayer')
    if (!layer) return false
    const spanOf = (node: Node): HTMLElement | null => {
      const el = node instanceof Element ? node : node.parentElement
      const span = el?.closest('.textLayer span')
      return span instanceof HTMLElement && layer.contains(span) ? span : null
    }
    const offsetIn = (span: HTMLElement, node: Node, off: number) =>
      node === span ? (off === 0 ? 0 : (span.textContent ?? '').length) : off
    const startSpan = spanOf(range.startContainer)
    const endSpan = spanOf(range.endContainer)
    if (!startSpan || !endSpan) return false
    const gs = groupLineSpans(startSpan)
    const ge = gs.spans.includes(endSpan) ? gs : groupLineSpans(endSpan)
    const si = gs.spans.indexOf(startSpan)
    const ei = ge.spans.indexOf(endSpan)
    if (si < 0 || ei < 0 || !gs.text.trim()) return false
    const rawS = gs.starts[si]! + offsetIn(startSpan, range.startContainer, range.startOffset)
    const rawE = ge.starts[ei]! + offsetIn(endSpan, range.endContainer, range.endOffset)

    const pageBox = e.currentTarget.getBoundingClientRect()
    const sr = startSpan.getBoundingClientRect()
    const [px, py] = viewToPdf(
      pageGeom(origIdx),
      (sr.left + sr.width / 2 - pageBox.left) / scale,
      (sr.top + sr.height / 2 - pageBox.top) / scale,
    )
    const block = pageBlocks
      .get(origIdx)
      ?.find((b) => px >= b.rect[0] && px <= b.rect[2] && py >= b.rect[1] && py <= b.rect[3])
    if (block && block.lines.length > 1) {
      const blockText = joinBlockLines(block.lines.map((l) => l.text))

      const pre =
        gs === ge
          ? mapLineRangeToBlock(blockText, gs.text, Math.min(rawS, rawE), Math.max(rawS, rawE))
          : (() => {
              const a = mapLineRangeToBlock(blockText, gs.text, rawS, gs.text.length)
              const b = mapLineRangeToBlock(blockText, ge.text, 0, rawE)
              return a && b
                ? ([Math.min(a[0], b[0]), Math.max(a[1], b[1])] as [number, number])
                : null
            })()
      sel.removeAllRanges()
      startBlockEdit(origIdx, block, startSpan, pre ?? undefined)
      return true
    }
    const pre: [number, number] =
      gs === ge ? [Math.min(rawS, rawE), Math.max(rawS, rawE)] : [rawS, gs.text.length]
    sel.removeAllRanges()
    openLineEdit(origIdx, startSpan, pre)
    return true
  }

  const caretFromPoint = (e: ReactMouseEvent<HTMLDivElement>) => {
    const layer = e.currentTarget.querySelector('.textLayer')
    const r = document.caretRangeFromPoint(e.clientX, e.clientY)
    if (!layer || !r) return null
    const el =
      r.startContainer instanceof Element ? r.startContainer : r.startContainer.parentElement
    const span = el?.closest('.textLayer span')
    if (!(span instanceof HTMLElement) || !layer.contains(span)) return null
    const group = groupLineSpans(span)
    const i = group.spans.indexOf(span)
    if (i < 0) return null
    const off =
      r.startContainer === span ? 0 : Math.min(r.startOffset, (span.textContent ?? '').length)
    return { span, group, raw: group.starts[i]! + off }
  }

  const startTextEdit = (origIdx: number, e: ReactMouseEvent<HTMLDivElement>) => {
    if (!readOnly && dragEditFromSelection(origIdx, e)) {
      e.stopPropagation()
      return
    }
    const span = (e.target as HTMLElement).closest('.textLayer span')
    const caret = caretFromPoint(e)

    if (!e.altKey && !readOnly) {
      const blocks = pageBlocks.get(origIdx)
      if (blocks && blocks.length > 0) {
        const pageBox = e.currentTarget.getBoundingClientRect()
        const [px, py] = viewToPdf(
          pageGeom(origIdx),
          (e.clientX - pageBox.left) / scale,
          (e.clientY - pageBox.top) / scale,
        )
        const block = blocks.find(
          (b) => px >= b.rect[0] && px <= b.rect[2] && py >= b.rect[1] && py <= b.rect[3],
        )

        if (block && (block.lines.length > 1 || pendingEditFor(origIdx, block))) {
          e.stopPropagation()
          const pre = caret
            ? (mapLineRangeToBlock(
                joinBlockLines(block.lines.map((l) => l.text)),
                caret.group.text,
                caret.raw,
                caret.raw,
              ) ?? undefined)
            : undefined
          startBlockEdit(origIdx, block, span instanceof HTMLElement ? span : undefined, pre)
          return
        }
      }
    }
    const anchor = caret?.span ?? (span instanceof HTMLElement ? span : null)
    if (!anchor) return
    if (!(anchor.textContent ?? '').trim()) return
    e.stopPropagation()
    openLineEdit(origIdx, anchor, caret ? [caret.raw, caret.raw] : undefined)
  }

  const openLineEdit = (origIdx: number, span: HTMLElement, preselect?: [number, number]) => {
    const pageEl = span.closest('.pdf-page')
    if (!pageEl) return

    const lineGroup = groupLineSpans(span)
    const oldText = lineGroup.text
    if (!oldText.trim()) return
    const pageBox = pageEl.getBoundingClientRect()
    const sb = lineGroup.rect
    const geom = pageGeom(origIdx)
    const [ax, ay] = viewToPdf(
      geom,
      (sb.left - pageBox.left) / scale,
      (sb.bottom - pageBox.top) / scale,
    )
    const [bx, by] = viewToPdf(
      geom,
      (sb.right - pageBox.left) / scale,
      (sb.top - pageBox.top) / scale,
    )
    const rect: [number, number, number, number] = [
      Math.min(ax, bx),
      Math.min(ay, by),
      Math.max(ax, bx),
      Math.max(ay, by),
    ]
    const unionH = sb.bottom - sb.top
    const fontSize =
      unionH > 0 ? Math.abs(by - ay) * (lineGroup.fontHeight / unionH) : Math.abs(by - ay)
    setSelected(null)
    draftSelectedRef.current = false
    draftPreselectRef.current = preselect ?? null
    setTextDraft({
      origIdx,
      rect,
      oldText,
      fontSize,
      value: oldText,
      paper: samplePaper(origIdx, rect),
    })
    seedDraftFont(origIdx, rect)

    if (filePath) {
      const probe: TextEditInput = {
        pageIndex: origIdx,
        rect,
        oldText,
        newText: oldText,
        fontSize,
      }
      void window.pdfApi
        .validateTextEdits({ path: filePath, sourceSha256: nativeSourceShaRef.current, edits: [probe] })
        .then(([v]) => {
          if (!v) return
          if (v.reason) {

            const d = textDraftRef.current
            if (!d || d.editId || d.origIdx !== origIdx || d.rect !== rect) return
            if (d.value !== d.oldText) return
            setTextDraft(null)
            showNotice(t('textEditNoMatch'))
            return
          }
          setTextDraft((d) => {
            if (!d || d.editId || d.origIdx !== origIdx || d.rect !== rect) return d
            let next = d
            if (v.bounds) next = { ...next, cover: v.bounds }
            next = seedDraftColors(next, v)
            return next
          })
        })
        .catch(() => {

        })
    }
  }

  type StylePatch = { [K in keyof CharStyle]?: CharStyle[K] | null }

  const applyDraftStyle = (
    partialPatch: (d: TextDraft, start: number, end: number) => StylePatch,
    whole: (d: TextDraft) => TextDraft,
    refocus: boolean,
  ) => {
    const ta = draftTaRef.current
    setTextDraft((d) => {
      if (!d) return d
      const start = ta?.selectionStart ?? 0
      const end = ta?.selectionEnd ?? 0
      const partial = ta !== null && end > start && !(start === 0 && end >= d.value.length)
      if (!partial) {
        const next = whole(d)
        if (!d.charStyles) return next
        const clear: StylePatch = {}
        for (const k of Object.keys(partialPatch(d, 0, 0)) as (keyof CharStyle)[]) clear[k] = null
        const styles = d.charStyles.map((key) => patchStyle(key, clear))
        return { ...next, charStyles: styles.some((k) => k) ? styles : undefined }
      }
      const patch = partialPatch(d, start, end)
      const styles = d.charStyles ? [...d.charStyles] : Array<string>(d.value.length).fill('')
      for (let i = start; i < end; i++) styles[i] = patchStyle(styles[i]!, patch)
      return { ...d, charStyles: styles.some((k) => k) ? styles : undefined }
    })
    if (refocus && ta) {
      const { selectionStart, selectionEnd } = ta
      ta.focus()
      ta.setSelectionRange(selectionStart, selectionEnd)
    }
  }

  const applyDraftColor = (hex: string, refocus: boolean) =>
    applyDraftStyle(
      () => ({ color: hex }),
      (d) => ({ ...d, color: hex }),
      refocus,
    )

  const toggleDraftFlag = (flag: 'bold' | 'italic') =>
    applyDraftStyle(
      (d, start, end) => {
        const base = d[flag] ?? false
        let all = true
        for (let i = start; i < end && all; i++) {
          all = decodeStyle(d.charStyles?.[i] ?? '')[flag] ?? base
        }
        const target = !all
        return { [flag]: target === base ? null : target }
      },
      (d) => ({ ...d, [flag]: d[flag] ? undefined : true }),
      true,
    )

  const mergeTextDraft = (
    edits: LocalTextEdit[],
    d: TextDraft,
  ): LocalTextEdit[] | null | 'overflow' => {
    const existing = d.editId ? edits.find((e) => e.id === d.editId) : undefined

    let newText = d.value
    let origin: [number, number] | undefined
    let lineLeading: number | undefined
    let lineXOffsets: number[] | undefined
    let overflowed = false

    if (d.value.trim() === '') newText = ''
    if (d.block && d.value.trim() !== '') {
      const size = d.size ?? d.fontSize

      const seedF = d.font ? undefined : d.seedFont
      const css =
        (d.font ? EDIT_FONT_BY_ID.get(d.font)?.css : undefined) ??
        seedF?.css ??
        getComputedStyle(document.body).fontFamily
      const cssStyle = `${d.italic || seedF?.italic ? 'italic ' : ''}${boldToken(
        d.bold,
        !!d.font,
        seedF?.weight,
      )}`.trim()
      lineLeading = d.block.lineHeight * (size / d.fontSize)
      const wrapped = d.value
        .split('\n')
        .flatMap((p) => (p.trim() ? wrapText(p, d.block!.widthPt, size, css, cssStyle) : []))

      overflowed = reflowOverflows(
        d.block,
        wrapped.length,
        lineLeading,
        size,
        pageBlocks.get(d.origIdx),
        d.rect,
      )
      newText = wrapped.join('\n')
      origin = [d.block.leftPt, d.block.firstBaseline]
      if (d.block.align !== 'left') {
        lineXOffsets = wrapped.map((l) => {
          const slack = d.block!.widthPt - measurePt(l, size, css, cssStyle)
          return Math.max(0, d.block!.align === 'center' ? slack / 2 : slack)
        })
      }
    }

    const draftStyles = d.charStyles?.some((c) => c) ? d.charStyles : undefined
    const keyRuns = draftStyles
      ? colorsToRuns(
          newText === d.value ? draftStyles : mapCharColors(d.value, draftStyles, newText),
        )
      : []
    const styleRuns = keyRuns.length ? keyRunsToStyleRuns(keyRuns) : undefined
    const prevValue = existing ? existing.input.newText : d.oldText
    const cmpValue = existing && d.block ? newText : d.value
    const prevSize = existing?.input.newFontSize
    const prevColor = existing?.input.newColor && rgb255ToHex(existing.input.newColor)
    const prevFont = existing?.input.newFont
    const prevBold = existing?.input.newBold ? true : undefined
    const prevItalic = existing?.input.newItalic ? true : undefined

    const prevRuns = existing
      ? styleRunsToKeyRuns(existing.input.styleRuns ?? existing.input.colorRuns ?? [])
      : (d.seedStyleRuns ?? [])
    const cmpRuns = existing ? keyRuns : draftStyles ? colorsToRuns(draftStyles) : []

    if (
      d.foldBase !== undefined &&
      d.value === d.foldBase &&
      d.size === undefined &&
      d.color === undefined &&
      d.font === undefined &&
      d.bold === undefined &&
      d.italic === undefined &&
      colorRunsEqual(
        draftStyles ? colorsToRuns(draftStyles) : [],
        d.foldStyles ? colorsToRuns(d.foldStyles) : [],
      )
    )
      return null
    if (
      cmpValue === prevValue &&
      d.size === prevSize &&
      d.color === prevColor &&
      d.font === prevFont &&
      d.bold === prevBold &&
      d.italic === prevItalic &&
      colorRunsEqual(cmpRuns, prevRuns)
    )
      return null
    const dropFolded = (list: LocalTextEdit[]) =>
      d.foldedIds && d.foldedIds.length > 0
        ? list.filter((e) => !d.foldedIds!.includes(e.id))
        : list

    if (
      existing?.input.translate &&
      d.value === d.oldText &&
      d.size === undefined &&
      d.color === undefined &&
      d.font === undefined &&
      d.bold === undefined &&
      d.italic === undefined &&
      keyRuns.length === 0
    )
      return null
    if (
      d.value === d.oldText &&
      d.size === undefined &&
      d.color === undefined &&
      d.font === undefined &&
      d.bold === undefined &&
      d.italic === undefined &&
      keyRuns.length === 0
    ) {

      return dropFolded(edits.filter((e) => e.id !== d.editId))
    }
    if (overflowed) return 'overflow'
    const input: TextEditInput = {
      pageIndex: d.origIdx,
      rect: d.rect,
      oldText: d.oldText,
      newText,
      fontSize: d.fontSize,
      newFontSize: d.size,
      newColor: d.color === undefined ? undefined : hexTo255(d.color),
      styleRuns,
      newFont: d.font,
      newBold: d.bold,
      newItalic: d.italic,
      origin,
      lineLeading,
      lineXOffsets,
      align: d.block && d.block.align !== 'left' ? d.block.align : undefined,
      blockSource: d.block ? d.value : undefined,
    }
    return d.editId
      ? dropFolded(edits).map((e) =>
          e.id === d.editId
            ? {
                ...e,
                input,
                cover: d.cover ?? e.cover,
                baseInk: d.seedInk ?? e.baseInk,
                baseFont: d.seedFont ?? e.baseFont,
                paper: d.paper ?? e.paper,
              }
            : e,
        )
      : [
          ...edits,
          {
            id: newId(),
            input,
            cover: d.cover,
            baseInk: d.seedInk,
            baseFont: d.seedFont,
            paper: d.paper,
          },
        ]
  }

  const validateTextEdit = (edit: LocalTextEdit) => {
    if (!filePath) return
    void window.pdfApi
      .validateTextEdits({ path: filePath, sourceSha256: nativeSourceShaRef.current, edits: [edit.input] })
      .then(([v]) => {

        if (!v || !textEditsRef.current.some((e) => e.id === edit.id)) return
        if (v.reason) {
          applyTextEdits((prev) => prev.filter((e) => e.id !== edit.id))
          showNotice(t(edit.input.translate ? 'textBlockMoveNoMatch' : 'textEditNoMatch'))
        } else if (v.bounds) {
          const bounds = v.bounds
          applyTextEdits((prev) =>
            prev.map((e) => (e.id === edit.id ? { ...e, cover: bounds } : e)),
          )
        }
      })
      .catch(() => {

      })
  }

  const commitTextDraft = (): LocalTextEdit[] => {
    const d = textDraft
    if (!d) return textEdits
    const merged = mergeTextDraft(textEdits, d)
    if (merged === 'overflow') {

      showNotice(t('textBlockOverflow'))
      return textEdits
    }
    setTextDraft(null)
    if (!merged) return textEdits
    applyEditOps(textEditListOps(textEdits, merged))

    const committed = d.editId ? merged.find((e) => e.id === d.editId) : merged[merged.length - 1]
    if (committed) validateTextEdit(committed)
    return merged
  }

  const deleteDraftRun = () => {
    const d = textDraft
    if (!d) return
    setTextDraft(null)
    const merged = mergeTextDraft(textEdits, { ...d, value: '' })

    if (!merged || merged === 'overflow') return
    applyEditOps(textEditListOps(textEdits, merged))
    const committed = d.editId ? merged.find((e) => e.id === d.editId) : merged[merged.length - 1]
    if (committed) validateTextEdit(committed)
  }

  const planBlockMove = (
    origIdx: number,
    block: TextBlock,
    d: [number, number],
    edits: LocalTextEdit[],
  ):
    | { te: LocalTextEdit; remove: ReadonlySet<string>; kind: 'shift' | 'fold' | 'move' }
    | 'overflow'
    | null => {
    const none: ReadonlySet<string> = new Set()
    const shift = (existing: LocalTextEdit) => ({
      te: shiftPendingEdit(existing, block, d),
      remove: none,
      kind: 'shift' as const,
    })
    const existing = pendingEditFor(origIdx, block, edits)
    if (existing) return shift(existing)
    const oldText = joinBlockLines(block.lines.map((l) => l.text))
    if (!oldText.trim()) return null
    const fold = foldBlockValue(origIdx, block, oldText, edits)
    if (fold) {
      const draft: TextDraft = {
        origIdx,
        rect: [...block.rect],
        oldText,
        fontSize: block.fontSize,
        value: fold.value,
        charStyles: fold.charStyles,
        editId: fold.editId,
        foldedIds: fold.foldedIds.length > 0 ? fold.foldedIds : undefined,
        block: {
          leftPt: block.rect[0] + d[0],
          firstBaseline: block.lines[0]!.y + d[1],
          widthPt: block.rect[2] - block.rect[0],
          lineHeight: block.lineHeight,
          align: block.align,
          bottomPt: block.rect[1] + d[1],
        },
      }
      const merged = mergeTextDraft(edits, draft)
      if (merged === 'overflow') return 'overflow'
      if (!merged) return null
      const folded = merged.find((e) => e.id === fold.editId)
      if (!folded) return null
      const remove = new Set(
        edits.filter((e) => !merged.some((m) => m.id === e.id)).map((e) => e.id),
      )
      return { te: { ...folded, moveBy: d }, remove, kind: 'fold' }
    }

    const overlapping = blockOverlapEdit(origIdx, block, edits)
    if (overlapping) return shift(overlapping)
    const te: LocalTextEdit = { id: newId(), input: blockMoveInput(origIdx, block, d), moveBy: d }
    return { te, remove: none, kind: 'move' }
  }

  const commitBlockMove = (
    origIdx: number,
    block: TextBlock,
    d: [number, number],
    edits: LocalTextEdit[] = textEdits,
  ): LocalTextEdit | null => {
    const plan = planBlockMove(origIdx, block, d, edits)
    if (plan === 'overflow') {
      showNotice(t('textBlockOverflow'))
      return null
    }
    if (!plan) return null
    const prev = textEditsRef.current
    applyEditOps(
      textEditListOps(
        prev,
        patchPendingEdits(prev, plan.te, plan.remove, plan.kind === 'move' ? 'upsert' : 'replace'),
      ),
    )
    if (plan.kind !== 'shift') validateTextEdit(plan.te)
    return plan.te
  }

  const deleteSelected = () => {
    const sel = selected
    if (!sel) return
    const op: Op =
      sel.kind === 'markup'
        ? { op: 'removeMarkup', id: sel.id }
        : sel.kind === 'savedMarkup'
          ? { op: 'deleteSavedAnnot', annot: sel.annot }
          : sel.kind === 'drawing'
            ? { op: 'removeDrawing', id: sel.id }
            : sel.kind === 'textEdit'
              ? { op: 'removeTextEdit', id: sel.id }
              : sel.kind === 'textInsert'
                ? { op: 'removeTextInsert', id: sel.id }
                : sel.kind === 'imageEdit'
                  ? { op: 'removeImageEdit', id: sel.id }
                  : sel.kind === 'pageImage'
                    ? {

                        op: 'addImageEdit',
                        input: {
                          kind: 'deleteImage',
                          pageIndex: sel.ref.pageIndex,
                          oldRect: sel.ref.rect,
                        },
                        staticFill: savedStaticFillForRef(sel.ref),
                      }
                    : { op: 'setStamps', cfg: null }
    applyEditOps([op])
    setSelected(null)

    if (toastTimerRef.current !== null) window.clearTimeout(toastTimerRef.current)
    setDeletedInsertedText(sel.kind === 'textInsert')
    setDeleteToast(true)
    toastTimerRef.current = window.setTimeout(() => setDeleteToast(false), 5000)
  }

  const runCompare = async (): Promise<void> => {
    if (!doc || compareBusy) return

    if (!filePath || dirty) {
      showNotice(t('compareNeedsSaved'))
      return
    }
    const generation = compareGeneration.current
    setCompareBusy(true)
    try {
      const picked = await window.pdfApi.compareReadPdf()
      if (!picked.ok) {
        if (!('canceled' in picked)) showNotice(picked.reason)
        return
      }
      const mine = await window.pdfApi.compareReadOpen(filePath, passwordRef.current)
      if (!mine.ok) {
        showNotice(mine.reason)
        return
      }
      const mineSide: PageText[] = mine.pages.map((text, pageIndex) => ({ pageIndex, text }))
      const theirs: PageText[] = picked.pages.map((text, pageIndex) => ({ pageIndex, text }))
      if (compareGeneration.current !== generation) return
      setReviewedPages(new Set())
      compareSidesRef.current = { mine: mineSide, theirs }
      setCompareName(picked.name)
      setCompareResult(compareSides(mineSide, theirs, compareSwapped))
    } catch (err) {
      showNotice(err instanceof Error ? err.message : String(err))
    } finally {
      setCompareBusy(false)
    }
  }

  const comparedPageKey = (page: PageDiff) => JSON.stringify(compareSwapped
    ? [page.revisedPage, page.originalPage] : [page.originalPage, page.revisedPage])

  const exportCompareReport = async () => {
    if (!compareResult || !compareName) return
    const report = {
      method: 'extracted-page-text', original: compareSwapped ? compareName : fileName,
      revised: compareSwapped ? fileName : compareName, equalText: compareResult.equal,
      pages: compareResult.pages.filter(page => page.change !== 'same').map(page => ({
        ...page, reviewed: reviewedPages.has(comparedPageKey(page)),
      })),
    }
    try {
      const bytes = new Blob([JSON.stringify(report, null, 2)], { type: 'application/json' })
      const reader = new FileReader()
      const encoded = await new Promise<string>((resolve, reject) => {
        reader.onload = () => resolve(String(reader.result).split(',')[1]!)
        reader.onerror = () => reject(reader.error)
        reader.readAsDataURL(bytes)
      })
      const name = fileName.replace(/\.pdf$/i, '') + '-comparison.json'
      const outcome = await window.pdfApi.exportAttachment(filePath, name, encoded)
      if ('targetPath' in outcome) showNotice(t('attachmentsExported', { name }))
      else if (!('cancelled' in outcome)) showNotice(outcome.reason)
    } catch (err) { showNotice(err instanceof Error ? err.message : String(err)) }
  }

  const compareSides = (mine: PageText[], theirs: PageText[], swapped: boolean): CompareResult =>
    swapped ? compareDocuments(theirs, mine) : compareDocuments(mine, theirs)

  const attachmentRows = (): AttachmentRow[] => {
    const rows: AttachmentRow[] = []
    const saved = savedAttachments ?? new Map<string, number>()
    for (const [name, bytes] of saved) {
      if (pendingAttachmentRemoves.includes(name)) {
        rows.push({ name, bytes, saved: true, removing: true })
        continue
      }
      rows.push({ name, bytes, saved: true })
    }
    for (const add of pendingAttachmentAdds) {
      if (!pendingAttachmentRemoves.includes(add.name)) {
        rows.push({
          name: add.name,
          bytes: Math.floor((add.bytesBase64.length * 3) / 4),
          saved: false,
        })
      }
    }
    return rows
  }

  const addAttachment = async () => {
    const epoch = attachmentDocumentEpoch.current
    const picked = await window.pdfApi.pickAttachmentFile()
    if (epoch !== attachmentDocumentEpoch.current || redactionRequestInFlightRef.current) return
    if (!picked.ok) {
      if (!('cancelled' in picked)) showNotice(picked.reason)
      return
    }
    closeSaveFence.changed()
    const latest = attachmentEditsRef.current
    commitAttachmentChanges({ ...latest, add: [...latest.add, { name: picked.name, bytesBase64: picked.bytesBase64 }] })
  }

  const exportAttachment = async (row: AttachmentRow) => {
    const base64 = savedAttachmentBytesRef.current.get(row.name)
    if (!filePath || base64 === undefined) return
    const outcome = await window.pdfApi.exportAttachment(filePath, row.name, base64)
    if ('targetPath' in outcome) showNotice(t('attachmentsExported', { name: row.name }))
    else if (!('cancelled' in outcome)) showNotice(outcome.reason)
  }

  const toggleAttachmentRemove = (row: AttachmentRow): void => {
    const latest = attachmentEditsRef.current
    if (!row.saved) {
      closeSaveFence.changed()
      commitAttachmentChanges({ ...latest, add: latest.add.filter((a) => a.name !== row.name) })
      return
    }
    // Cannot preserve an undo of a removal without the original bytes.
    if (!savedAttachmentBytesRef.current.has(row.name)) return
    closeSaveFence.changed()
    commitAttachmentChanges({ ...latest, remove: latest.remove.includes(row.name)
      ? latest.remove.filter((n) => n !== row.name) : [...latest.remove, row.name] })
  }

  const showNotice = (msg: string | typeof NOTE_DRAFT_NOTICE) => {
    if (noticeTimerRef.current !== null) window.clearTimeout(noticeTimerRef.current)
    setNotice(msg)
    noticeTimerRef.current = window.setTimeout(() => setNotice(null), 8000)
  }

  useEffect(() => {
    if (!formHasXfa || !filePath || warnedXfaPathRef.current === filePath) return
    warnedXfaPathRef.current = filePath
    showNotice(t('formXfaWarning'))
  }, [filePath, formHasXfa])

  const friendlySaveError = (error: string): string => {
    const incomplete = /^save-incomplete pages=([\d,]+): ([\s\S]*)$/.exec(error)
    if (incomplete) return t('saveVerifyFailed', { pages: incomplete[1]!.split(',').join(', ') }) + ' ' + incomplete[2]
    const verify = /save-verify-failed pages=([\d,]+)/.exec(error)
    if (verify) return t('saveVerifyFailed', { pages: verify[1]!.split(',').join(', ') })
    return error
  }

  const opFailed = (error: string) => {
    const friendly = friendlySaveError(error)
    setSaveError(friendly)
    setSaveState('error')
    showNotice(`${t('saveFailed')}: ${friendly}`)
  }

  const editsPayload = (
    edits: LocalTextEdit[] = textEdits,
    noteFlush?: { drawings: LocalDrawing[]; noteEdits: LocalNoteEdit[] },
  ) => ({
    ...(nativeSourceShaRef.current ? { sourceSha256: nativeSourceShaRef.current } : {}),
    markups: markupsRef.current.map(({ id: _id, ...rest }) => rest),
    ...(noteAuthor ? { annotationAuthor: noteAuthor } : {}),
    annotDeletes: annotDeletesRef.current.map((d): AnnotDeleteInput => ({
      pageIndex: d.annot.pageIndex,
      objNum: d.annot.objNum,
      subtype: d.annot.type,
      rect: d.annot.rect,

      ...(d.annot.type === 'note' ? { contents: d.annot.contents } : {}),
    })),
    noteEdits: (noteFlush?.noteEdits ?? noteEditsRef.current).map((e): NoteEditInput => ({
      pageIndex: e.annot.pageIndex,
      objNum: e.annot.objNum,
      rect: e.annot.rect,
      oldContents: e.annot.contents,
      contents: e.contents,
    })),
    drawings: (noteFlush?.drawings ?? drawingsRef.current).map((d) => d.input),
    textEdits: edits.map((e) => e.input),
    textInserts: [
      ...textInsertsRef.current.map((insert) => insert.input),
      ...ocrBakeInserts.map((insert) => insert.input),
    ],
    imageEdits: imageEditsRef.current.map((e) => e.input),
    staticFormFills: staticFormFillsNow(),
    stamps: stampRef.current ? renderStamps(stampRef.current, visListOf(orderRef.current)) : [],
    formValues: [...formEditsRef.current.values()],
    blankPages: blankPagesRef.current.map((b) => b.input),
    rotations: [...rotationsRef.current].map(([pageIndex, delta]) => ({ pageIndex, delta })),
    deletedPages: [...deletedRef.current],
    ...(orderRef.current ? { pageOrder: visListOf(orderRef.current) } : {}),
    ...(metadataRef.current ? { metadata: metadataRef.current } : {}),

    protectionDirty,
    ...(diskPasswordRef.current !== null
      ? { decryption: { userPassword: diskPasswordRef.current } }
      : {}),
    ...(encryption ? { encryption } : {}),
    ...(pendingOutline?.edited && pendingOutline.tree ? { outline: pendingOutline.tree } : {}),
    ...(attachmentEditsRef.current.add.length > 0 || attachmentEditsRef.current.remove.length > 0
      ? { attachments: attachmentEditsRef.current }
      : {}),
  })

  const committedReloadErrorRef = useRef<string | null>(null)
  const failAfterCommit = (error: string): false => {
    committedReloadErrorRef.current = 'PDF written; reload required before saving again: ' + error
    opFailed(committedReloadErrorRef.current)
    return false
  }
  const [, wakeSaveQueue] = useState(0)
  const saveInFlightRef = useRef<Promise<boolean> | null>(null)

  const inFlightNoteWritesRef = useRef<Map<number, string>>(new Map())

  const inFlightPageMapRef = useRef<Map<number, number> | null>(null)

  const queuedSavesRef = useRef<
    { autosave: boolean; flushAll: boolean; resolve: (ok: boolean) => void }[]
  >([])

  const save = (autosave = false, flushAll = false): Promise<boolean> => {
    if (noteDraftBlocksSave(noteDraftRef.current)) {
      if (!autosave) showNotice(NOTE_DRAFT_NOTICE)
      return Promise.resolve(false)
    }
    if (committedReloadErrorRef.current) {
      opFailed(committedReloadErrorRef.current)
      return Promise.resolve(false)
    }
    if (redactionRequestInFlightRef.current) return Promise.resolve(false)

    if (autosave && (agentRunActiveRef.current || agentNativeSaveHeldRef.current)) {
      return Promise.resolve(false)
    }

    if (saveInFlightRef.current !== null) {
      return new Promise<boolean>((resolve) =>
        queuedSavesRef.current.push({ autosave, flushAll, resolve }),
      )
    }

    if (textDraft && mergeTextDraft(textEdits, textDraft) === 'overflow') {
      if (!autosave) showNotice(t('textBlockOverflow'))
      return Promise.resolve(false)
    }
    const edits = commitTextDraft()

    const noteFlush = commitNoteEdit()
    const anythingToSave =
      ordinaryDirty || attachmentEditsRef.current.add.length > 0 || attachmentEditsRef.current.remove.length > 0 ||
      edits !== textEdits ||
      noteFlush.drawings !== drawings ||
      noteFlush.noteEdits !== noteEdits ||
      ocrBakeInserts.length > 0
    if (!anythingToSave || !filePath) return Promise.resolve(!anythingToSave)
    // A blank placement is not an edit. Close it before changing page indices on save.
    setNoteDraft(dismissEmptyNoteDraft)

    if (
      protectionDirty &&
      encryption !== null &&
      encryption.userPassword === '' &&
      encryption.ownerPassword === ''
    ) {
      showNotice(t('pwOwnerNeeded'))
      return Promise.resolve(false)
    }

    if (!autosave) savedOnceRef.current = true

    const submittedGeneration = closeSaveFence.capture()
    const snapshot: SavedSnapshot = {
      attachments: attachmentEditsRef.current,
      attachmentBaseline: savedAttachmentBytesRef.current,
      restoreEpoch: checkpointRestoreEpochRef.current,
      markupIds: new Set(markups.map((mk) => mk.id)),
      annotDeleteIds: new Set(annotDeletes.map((d) => d.id)),
      noteEditIds: new Set(noteFlush.noteEdits.map((e) => e.id)),
      noteEditWritten: new Map(noteFlush.noteEdits.map((e) => [e.annot.objNum, e.contents])),
      drawingIds: new Set(noteFlush.drawings.map((dr) => dr.id)),
      textEditIds: new Set(edits.map((te) => te.id)),
      textInsertIds: new Set(textInserts.map((insert) => insert.id)),
      imageEditIds: new Set(imageEdits.map((ie) => ie.id)),
      stampCfg,
      formEdits,
      blankPageIds: new Set(blankPages.map((b) => b.id)),
      rotations,
      metadata,
      outline: pendingOutline?.edited ? pendingOutline.tree : null,
      pageMap: new Map(visList.map((origIdx, i) => [origIdx, i])),
    }
    inFlightNoteWritesRef.current = snapshot.noteEditWritten
    inFlightPageMapRef.current = snapshot.pageMap
    let nativeSaveToken: string | undefined
    const run = (async (): Promise<boolean> => {
      setSaveState('saving')
      const result = await window.pdfApi.save({
        path: filePath,
        ...editsPayload(edits, noteFlush),
      })
      if (!result.ok) {
        if (result.committed) return failAfterCommit(result.error)
        opFailed(result.error)
        return false
      }
      nativeSaveToken = result.nativeSaveToken
      if (pendingDiskPasswordRef.current !== undefined) {
        diskPasswordRef.current =
          pendingDiskPasswordRef.current === '' ? null : pendingDiskPasswordRef.current
        pendingDiskPasswordRef.current = undefined
      }

      try {
        const el = scrollRef.current
        const scrollTop = el?.scrollTop ?? 0

        const canRetainPreview = rotations.size === 0 && deleted.size === 0 && order === null
        const renderedPageNos = canRetainPreview
          ? [...visibleRows].flatMap((rowIdx) => (rows[rowIdx] ?? []).map((origIdx) => origIdx + 1))
          : []
        await loadDoc(filePath, doc, snapshot, renderedPageNos)
        requestAnimationFrame(() => {
          if (scrollRef.current) scrollRef.current.scrollTop = scrollTop
        })
      } catch (err) {
        // Disk is committed. Do not acknowledge close or replay old anchors.
        return failAfterCommit(err instanceof Error ? err.message : String(err))
      }

      const nameCandidate = [...textInserts]
        .sort(
          (a, b) => a.input.pageIndex - b.input.pageIndex || b.input.origin[1] - a.input.origin[1],
        )[0]
        ?.input.text.split('\n')[0]
        ?.trim()
      if (nameCandidate) {
        try {
          const renamed = await window.pdfApi.autoRename(filePath, nameCandidate)
          if (renamed.renamed && renamed.path) setFilePath(renamed.path)
        } catch {

        }
      }
      const lateAttachments = attachmentEditsRef.current.add.length > 0 || attachmentEditsRef.current.remove.length > 0
      const lateNoteDraft = noteDraftBlocksSave(noteDraftRef.current)
      if (flushAll && lateNoteDraft) showNotice(NOTE_DRAFT_NOTICE)
      setSaveState(lateAttachments || lateNoteDraft ? 'idle' : 'saved')
      setTimeout(() => setSaveState((s) => (s === 'saved' ? 'idle' : s)), 2000)
      return !flushAll || (!lateAttachments && !lateNoteDraft)
    })()
    const tracked = run.catch((err: unknown) => {
      opFailed(err instanceof Error ? err.message : String(err))
      return false
    }).finally(async () => {
      try {
        if (nativeSaveToken) await window.pdfApi.releaseNativeSave(nativeSaveToken)
      } finally {
        if (saveInFlightRef.current === tracked) {
          saveInFlightRef.current = null
          inFlightNoteWritesRef.current = new Map()
          inFlightPageMapRef.current = null
          // Releasing the IPC reservation may finish after the last state render.
          if (queuedSavesRef.current.length) wakeSaveQueue((n) => n + 1)
        }
      }
    }).then((ok) => {
      if (!ok || !flushAll) return ok
      const blockedDraft = noteDraftBlocksSave(noteDraftRef.current) || textDraftRef.current !== null
      const pendingAttachments = attachmentEditsRef.current.add.length > 0 || attachmentEditsRef.current.remove.length > 0
      return closeSaveFence.canClose(submittedGeneration, blockedDraft || pendingAttachments)
    })
    saveInFlightRef.current = tracked
    return tracked
  }

  useEffect(() => {
    if (queuedSavesRef.current.length === 0 || saveInFlightRef.current !== null) return
    const queued = queuedSavesRef.current
    queuedSavesRef.current = []

    const autosaveOnly = queued.every((q) => q.autosave)
    const flushAll = queued.some((q) => q.flushAll)
    void save(autosaveOnly, flushAll).catch(() => false).then((ok) => {
      for (const q of queued) q.resolve(ok)
    })
  })

  const saveAsTo = async (targetPath: string): Promise<boolean> => {
    if (noteDraftBlocksSave(noteDraftRef.current)) {
      showNotice(NOTE_DRAFT_NOTICE)
      return false
    }
    if (committedReloadErrorRef.current) {
      opFailed(committedReloadErrorRef.current)
      return false
    }
    if (!filePath) return false
    if (nativeSaveAsBusyRef.current) return false
    setNoteDraft(dismissEmptyNoteDraft)
    nativeSaveAsBusyRef.current = true
    let nativeSaveToken: string | undefined
    try {

    if (textDraft && mergeTextDraft(textEdits, textDraft) === 'overflow') {
      showNotice(t('textBlockOverflow'))
      return false
    }
    const draftEdits = commitTextDraft()
    const noteFlush = commitNoteEdit()

    const inFlight = saveInFlightRef.current

    const inFlightWrites = new Map(inFlightNoteWritesRef.current)
    const inFlightPageMap = inFlightPageMapRef.current ? new Map(inFlightPageMapRef.current) : null
    const flushed = inFlight ? await inFlight.catch(() => false) : false
    if (inFlight && !flushed) return false

    const preFlushIds = new Set(noteEdits.map((e) => e.id))
    const lateNoteEdits = flushed
      ? noteFlush.noteEdits
          .filter((e) => !preFlushIds.has(e.id))
          .flatMap((e): NoteEditInput[] => {

            const ni = inFlightPageMap ? inFlightPageMap.get(e.annot.pageIndex) : e.annot.pageIndex
            if (ni === undefined) return []
            return [
              {
                pageIndex: ni,
                objNum: e.annot.objNum,
                rect: e.annot.rect,
                oldContents: inFlightWrites.get(e.annot.objNum) ?? e.annot.contents,
                contents: e.contents,
              },
            ]
          })
      : []
    const applyingRedactions = redactionApplyConfirmedRef.current && redactions.length > 0
    if (applyingRedactions && (attachmentEditsRef.current.add.length || attachmentEditsRef.current.remove.length)) {
      showNotice(t('redactSaveFirst'))
      return false
    }
    const edits = applyingRedactions
      ? {
          markups: [],
          drawings: [],
          formValues: [],
          stamps: [],
          textEdits: [],
          textInserts: [],
          imageEdits: [],
          staticFormFills,
          redactions: redactions.map(({ pageIndex, rect }) => ({ pageIndex, rect })),
        }
      : flushed
        ? {
            markups: [],
            drawings: [],
            formValues: [],
            stamps: [],
            textEdits: [],
            textInserts: [],
            imageEdits: [],
            ...(lateNoteEdits.length > 0 ? { noteEdits: lateNoteEdits } : {}),
            ...(attachmentEditsRef.current.add.length || attachmentEditsRef.current.remove.length
              ? { attachments: attachmentEditsRef.current } : {}),
          }
        : editsPayload(draftEdits, noteFlush)
    setSaveState('saving')

    const protection = {
      ...(encryption !== null ? { encryption } : {}),
      ...(diskPasswordRef.current !== null
        ? { decryption: { userPassword: diskPasswordRef.current } }
        : {}),
      protectionDirty,
    }
    const result = await window.pdfApi.save({
      path: filePath,
      targetPath,
      ...(nativeSourceShaRef.current ? { sourceSha256: nativeSourceShaRef.current } : {}),
      ...edits,
      ...protection,
    })
    if (!result.ok) {
      if (result.committed) return failAfterCommit(result.error)
      opFailed(result.error)
      return false
    }
    nativeSaveToken = result.nativeSaveToken
    if (applyingRedactions) {

      const scrollTop = scrollRef.current?.scrollTop ?? 0

      if (pendingDiskPasswordRef.current !== undefined) {
        diskPasswordRef.current =
          pendingDiskPasswordRef.current === '' ? null : pendingDiskPasswordRef.current
        pendingDiskPasswordRef.current = undefined
      }
      setFilePath(targetPath)
      setStatus('loading')
      try {
        await loadDoc(targetPath, doc)

        searchIndexCache.clear()
        setSearchMatches([])
        setSearchCur(0)
        setStatus('ready')
        requestAnimationFrame(() => {
          if (scrollRef.current) scrollRef.current.scrollTop = scrollTop
        })
      } catch (err) {

        setStatus('error')
        redactionApplyConfirmedRef.current = false
        return failAfterCommit(err instanceof Error ? err.message : String(err))
      }
      redactionApplyConfirmedRef.current = false
      setSaveState('idle')
      return true
    }

    setSaveState('idle')
    return true
    } finally {
      try {
        if (nativeSaveToken) await window.pdfApi.releaseNativeSave(nativeSaveToken)
      } finally {
        nativeSaveAsBusyRef.current = false
      }
    }
  }

  const requestRedactionSaveAs = () => {
    if (redactions.length === 0 || redactionRequestInFlightRef.current) return
    const otherPending =
      attachmentEditsRef.current.add.length > 0 ||
      attachmentEditsRef.current.remove.length > 0 ||
      saveInFlightRef.current !== null ||
      textDraft !== null ||
      noteDraft !== null ||
      markups.length > 0 ||
      annotDeletes.length > 0 ||
      noteEdits.length > 0 ||
      drawings.length > 0 ||
      textEdits.length > 0 ||
      textInserts.length > 0 ||
      imageEdits.length > 0 ||
      stampCfg !== null ||
      formEdits.size > 0 ||
      blankPages.length > 0 ||
      rotations.size > 0 ||
      deleted.size > 0 ||
      order !== null ||
      metadata !== null
    if (otherPending) {
      showNotice(t('redactSaveFirst'))
      return
    }
    if (!window.confirm(t('redactConfirm'))) return
    redactionApplyConfirmedRef.current = true
    redactionRequestInFlightRef.current = true
    setRedactionCopyInFlight(true)
    void window.pdfApi
      .requestRedactionCopy(filePath)
      .catch((err: unknown) => opFailed(err instanceof Error ? err.message : String(err)))
      .finally(() => {
        redactionRequestInFlightRef.current = false
        redactionApplyConfirmedRef.current = false
        setRedactionCopyInFlight(false)
      })
  }

  const saveAsFlowRef = useRef(false)
  useEffect(() => window.pdfApi.onSaveAsFlow((inFlight) => (saveAsFlowRef.current = inFlight)), [])

  useAutosave(
    () =>
      canRunPdfAutosave({
        savedOnce: savedOnceRef.current,
        ordinaryDirty,
        saveInFlight: saveInFlightRef.current !== null,
        agentRunActive: agentRunActiveRef.current,
        agentNativeSaveHeld: agentNativeSaveHeldRef.current,
        hasFilePath: filePath !== '',
        readOnly,
        saveAsFlow: saveAsFlowRef.current,
        redactionRequestInFlight: redactionRequestInFlightRef.current,
      }),
    () => void save(true),
  )

  const rotatePages = (origIdxs: number[], dir: RotateDelta): string | null => {
    if (redactions.length > 0) return t('redactStructureBlocked')
    if (readOnly || origIdxs.length === 0) return null
    return applyEditOps([{ op: 'rotatePages', pages: origIdxs, dir }]).failures[0]?.error ?? null
  }

  const rotatePage = (origIdx: number, dir: 90 | -90) => rotatePages([origIdx], dir)

  const rotateAllPages = (dir: 90 | -90) => rotatePages(visList, dir)

  const reversePages = () => {
    if (redactions.length > 0) {
      showNotice(t('redactStructureBlocked'))
      return
    }
    if (pageCount <= 1 || readOnly) return
    commitOrder([...visList].reverse())
  }

  const deletePage = (origIdx: number) => {
    if (noteDraftRef.current?.origIdx === origIdx) {
      if (noteDraftBlocksSave(noteDraftRef.current)) {
        showNotice(NOTE_DRAFT_NOTICE)
        return
      }
      setNoteDraft(null)
    }
    if (redactions.length > 0) {
      showNotice(t('redactStructureBlocked'))
      return
    }
    if (pageCount <= 1 || readOnly) return
    applyEditOps([{ op: 'deletePage', pageIndex: origIdx }])
  }

  const [linkDraft, setLinkDraft] = useState<LinkDraft | null>(null)

  const commitDrawing = (origIdx: number, input: DrawingInput) => {

    if (input.kind === 'link') {
      setLinkDraft({ pageIndex: origIdx, rect: input.rect })
      return
    }
    if (input.kind === 'measure') {
      const scale = measureScaleRef.current

      if (!scale || measureRecalibrateRef.current) {
        pendingMeasureRef.current = { ...input, pageIndex: origIdx }
        setMeasureDrawnPts(Math.hypot(input.to[0] - input.from[0], input.to[1] - input.from[1]))
        setMeasureScaleDlg(true)
        return
      }
      input = {
        ...input,
        label: formatLength(
          Math.hypot(input.to[0] - input.from[0], input.to[1] - input.from[1]),
          scale,
        ),
      }
    }
    const plan = applyEditOps([{ op: 'addDrawing', drawing: { ...input, pageIndex: origIdx } }])

    if (plan.failures.length > 0) showNotice(plan.failures[0]!.error)
  }

  const renderStamps = useCallback(
    (cfg: StampConfig, pages: number[]): StampInput[] =>
      buildStamps(
        pages.map((origIdx, i) => ({
          origIdx,
          pw: allSizes[origIdx]!.width,
          ph: allSizes[origIdx]!.height,
          displayNo: i + 1,
        })),
        cfg.wm,
        cfg.hf,
      ),
    [allSizes],
  )

  const applyStamps = (wm: WatermarkConfig | null, hf: HeaderFooterConfig | null) => {
    setStampDlg(false)
    if (!wm && !hf) return
    applyEditOps([{ op: 'setStamps', cfg: { wm, hf } }])
  }

  const stampPreview = useMemo(() => {
    if (!stampCfg) return new Map<number, StampInput[]>()
    const shown = new Set([...visibleRows].flatMap((r) => rows[r] ?? []))
    const byPage = new Map<number, StampInput[]>()
    for (const s of renderStamps(stampCfg, visList)) {
      if (!shown.has(s.pageIndex)) continue
      const list = byPage.get(s.pageIndex)
      if (list) list.push(s)
      else byPage.set(s.pageIndex, [s])
    }
    return byPage
  }, [stampCfg, visList, rows, visibleRows, renderStamps])

  const movePage = (from: number, to: number) => {
    if (from === to || readOnly) return
    const next = [...visList]
    const [moved] = next.splice(from, 1)
    next.splice(to, 0, moved!)
    commitOrder(next)
  }

  const placeSignature = (origIdx: number, vx: number, vy: number) => {
    const sig = pendingSign
    if (!sig) return
    const geom = pageGeom(origIdx)
    const disp = geomDispSize(geom)
    const k = signPlaceK(sig, disp.width, disp.height)
    const targetW = sig.width * k
    const targetH = sig.height * k
    const left = Math.min(Math.max(vx - targetW / 2, 0), Math.max(disp.width - targetW, 0))
    const top = Math.min(Math.max(vy - targetH / 2, 0), Math.max(disp.height - targetH, 0))
    let drawing: DrawingInput
    if (sig.kind === 'image') {
      const [ax, ay] = viewToPdf(geom, left, top)
      const [bx, by] = viewToPdf(geom, left + targetW, top + targetH)
      const rect: [number, number, number, number] = [
        Math.min(ax, bx),
        Math.min(ay, by),
        Math.max(ax, bx),
        Math.max(ay, by),
      ]
      drawing = { kind: 'image', pageIndex: origIdx, image: sig.image, rect }
    } else {
      const paths = sig.paths.map((p) => {
        const out: number[] = []

        for (let i = 0; i + 1 < p.length; i += 2) {
          const x = p[i]!
          const y = p[i + 1]!
          if (!Number.isFinite(x) || !Number.isFinite(y)) continue
          out.push(...viewToPdf(geom, left + x * k, top + y * k))
        }
        return out
      })
      drawing = { kind: 'ink', pageIndex: origIdx, color: drawColor, width: 1.6, paths }
    }
    applyEditOps([{ op: 'addDrawing', drawing }])
    setPendingSign(null)
  }

  const placeSignatureInField = (sig: SignatureData, target: FormWidget) => {
    applyEditOps([
      {
        op: 'addDrawing',
        drawing: signatureDrawingForField(sig, target, drawColor),
        formWidgetId: target.id,
      },
    ])
    setSignatureTarget(null)
    setActiveFormWidgetId(target.id)
  }

  const prepareStaticFormFill = (
    kind: StaticFormFillKind,
    image: Extract<SignatureData, { kind: 'image' }>,
  ) => {
    setEditTextMode(false)
    setTextDraft(null)
    setPendingTextInsert(null)
    setDrawTool(null)
    setPendingSign(null)
    setSignatureTarget(null)
    setEditImageMode(false)
    setPendingStaticFill(kind)
    setImagePick(image)
  }

  const startStaticFormMark = (kind: 'check' | 'cross') => {
    if (pendingStaticFill === kind) {
      setImagePick(null)
      setPendingStaticFill(null)
      return
    }
    const image = renderStaticFormMark(kind)
    if (image) prepareStaticFormFill(kind, image)
  }

  const textInsertOffsets = (
    text: string,
    fontSize: number,
    align: 'left' | 'center' | 'right',
  ): number[] => {
    if (align === 'left') return text.split('\n').map(() => 0)
    const font = `${fontSize}px ${getComputedStyle(document.body).fontFamily}`
    return text
      .split('\n')
      .map((line) => measureTextWidth(line, font) * (align === 'center' ? -0.5 : -1))
  }

  const textInsertConfig = (
    text: string,
    fontSize: number,
    color: [number, number, number],
    align: 'left' | 'center' | 'right',
  ): Omit<TextInsertInput, 'pageIndex' | 'origin'> => ({
    text,
    fontSize,
    color,
    lineLeading: fontSize * 1.2,
    lineXOffsets: textInsertOffsets(text, fontSize, align),
    align,
  })

  const patchTextInsert = (id: string, patch: Partial<TextInsertInput>) =>
    applyEditOpsRef.current([{ op: 'patchTextInsert', id, input: patch }])

  const textInsertConfirmBusy = useRef(false)

  const confirmTextInsert = async () => {
    const text = staticText.trim()
    if (!text) return
    if (textInsertConfirmBusy.current) return
    textInsertConfirmBusy.current = true
    try {

      const drawable = await window.pdfApi.canDrawText(text).catch(() => true)
      if (!drawable) {
        showNotice(t('textInsertNoFont'))
        return
      }
      const config = textInsertConfig(
        text,
        staticTextSize,
        hexTo255(staticTextColor),
        staticTextAlign,
      )
      setStaticTextDialog(false)
      if (textInsertEditId) {
        patchTextInsert(textInsertEditId, config)
        setTextInsertEditId(null)
        return
      }
      setPendingTextInsert(config)
    } finally {
      textInsertConfirmBusy.current = false
    }
  }

  const confirmStaticFormText = () => {
    if (staticTextPurpose === 'insert') {
      void confirmTextInsert()
      return
    }
    const image = renderStaticFormText(staticText, staticTextSize, staticTextColor, staticTextAlign)
    if (!image) return
    setStaticTextDialog(false)
    const target = staticTextEditTarget
    if (target) {
      const updated: StaticFormFillRecord = {
        ...target.record,
        text: staticText,
        fontSize: staticTextSize,
        color: staticTextColor,
        align: staticTextAlign,
      }
      setStaticTextEditTarget(null)
      if (target.kind === 'saved') {
        replaceExisting(target.ref, image.image, updated)
      } else {
        setSelected(null)
        applyEditOps([
          { op: 'setStaticFillImage', id: target.editId, image: image.image, staticFill: updated },
        ])
      }
      return
    }
    prepareStaticFormFill('text', image)
  }

  const placeTextInsert = (origIdx: number, vx: number, vy: number) => {
    const pending = pendingTextInsert
    if (!pending) return
    const geom = pageGeom(origIdx)
    applyEditOps([
      {
        op: 'addTextInsert',
        input: {
          ...pending,
          pageIndex: origIdx,
          origin: viewToPdf(geom, vx, vy),
          rotate: ((geom.rot % 360) + 360) % 360,
        },
      },
    ])
    setPendingTextInsert(null)
    setTextInsertPointer(null)
  }

  const pickInsertImage = () => {
    setEditTextMode(false)
    setTextDraft(null)
    setPendingTextInsert(null)
    setDrawTool(null)
    setPendingSign(null)
    setSignatureTarget(null)
    setPendingStaticFill(null)
    replaceTargetRef.current = null
    imageFileRef.current?.click()
  }

  const onImageFilePicked = async (file: File) => {
    const canvas = await fileToCanvas(file, 2400)
    const base64 = canvas?.toDataURL('image/png').split(',')[1]
    if (!canvas || !base64) return
    const target = replaceTargetRef.current
    if (target) {
      replaceTargetRef.current = null
      commitBaked(target, base64)
      return
    }
    setImagePick({ kind: 'image', image: base64, width: canvas.width, height: canvas.height })
    setPendingStaticFill(null)
  }

  const pdfRectFromView = (
    geom: PageGeom,
    left: number,
    top: number,
    w: number,
    h: number,
  ): [number, number, number, number] => {
    const [ax, ay] = viewToPdf(geom, left, top)
    const [bx, by] = viewToPdf(geom, left + w, top + h)
    return [Math.min(ax, bx), Math.min(ay, by), Math.max(ax, bx), Math.max(ay, by)]
  }

  const pageBoxShapesRef = useRef(
    new Map<number, readonly (readonly [number, number, number, number])[]>(),
  )
  useEffect(() => {
    pageBoxShapesRef.current = new Map()
  }, [doc])
  const pageBoxShapes = async (origIdx: number) => {
    const cached = pageBoxShapesRef.current.get(origIdx)
    if (cached) return cached
    if (!doc) return []
    const shapes = await collectPageBoxShapes(await doc.getPage(origIdx + 1)).catch(() => [])
    pageBoxShapesRef.current.set(origIdx, shapes)
    return shapes
  }

  const placeFormMark = async (
    kind: 'check' | 'cross',
    pick: Extract<SignatureData, { kind: 'image' }>,
    origIdx: number,
    vx: number,
    vy: number,
  ) => {
    const geom = pageGeom(origIdx)
    const [px, py] = viewToPdf(geom, vx, vy)
    const widget = checkboxWidgetAt(formCatalog?.byPage.get(origIdx) ?? [], px, py)
    if (widget) {
      applyEditOps([
        { op: 'setFormValue', value: { name: widget.fieldName, kind: 'checkbox', checked: true } },
      ])
      return
    }
    const box = printedBoxAt(await pageBoxShapes(origIdx), px, py)
    if (box) {
      const rect = markRectForBox(box)
      const image = renderStaticFormMark(kind, rect[2] - rect[0])
      if (image) commitPlacedImage(origIdx, image.image, rect, kind)
      return
    }
    const disp = geomDispSize(geom)
    const left = Math.min(Math.max(vx - pick.width / 2, 0), Math.max(disp.width - pick.width, 0))
    const top = Math.min(Math.max(vy - pick.height / 2, 0), Math.max(disp.height - pick.height, 0))
    commitPlacedImage(
      origIdx,
      pick.image,
      pdfRectFromView(geom, left, top, pick.width, pick.height),
      kind,
    )
  }

  const placeImage = (origIdx: number, vx: number, vy: number) => {
    const pick = imagePick
    if (!pick) return
    const fill = pendingStaticFill
    setImagePick(null)
    setPendingStaticFill(null)
    if (fill === 'check' || fill === 'cross') {
      void placeFormMark(fill, pick, origIdx, vx, vy)
      return
    }
    const geom = pageGeom(origIdx)
    const disp = geomDispSize(geom)
    const k = fill ? staticFormFillPlaceK() : imagePlaceK(pick, disp.width, disp.height)
    const w = pick.width * k
    const h = pick.height * k
    const left = Math.min(Math.max(vx - w / 2, 0), Math.max(disp.width - w, 0))
    const top = Math.min(Math.max(vy - h / 2, 0), Math.max(disp.height - h, 0))
    commitPlacedImage(origIdx, pick.image, pdfRectFromView(geom, left, top, w, h), fill)
  }

  const commitPlacedImage = (
    origIdx: number,
    image: string,
    rect: [number, number, number, number],
    fill: StaticFormFillKind | null,
  ) => {
    const id = newId()
    const staticFill: StaticFormFillRecord | undefined = fill
      ? {
          id,
          kind: fill,
          pageIndex: origIdx,
          rect,
          ...(fill === 'text'
            ? {
                text: staticText,
                fontSize: staticTextSize,
                color: staticTextColor,
                align: staticTextAlign,
              }
            : {}),
        }
      : undefined
    applyEditOpsRef.current([
      {
        op: 'addImageEdit',
        id,
        input: {
          kind: 'insertImage',
          pageIndex: origIdx,
          image,
          rect,
          layer: fill ? 'aboveText' : 'belowText',
          rotate: ((pageGeom(origIdx).rot % 360) + 360) % 360,
        },
        staticFill,
      },
    ])
  }

  const updateImageEditRect = (id: string, rect: [number, number, number, number]) => {
    setSelected(null)
    applyEditOps([{ op: 'setImageEditRect', id, rect }])
  }

  const [existingPngs, setExistingPngs] = useState<Map<string, string>>(new Map())
  const existingPngFetches = useRef(new Set<string>())

  const existingPngEpoch = useRef(0)

  const prefetchExistingPng = (ref: PageImageRef) => {
    const key = `${ref.pageIndex}:${imageRectKey(ref.rect)}`
    if (existingPngFetches.current.has(key)) return
    existingPngFetches.current.add(key)
    const epoch = existingPngEpoch.current
    void window.pdfApi
      .pageImagePng({ path: filePath, sourceSha256: nativeSourceShaRef.current, pageIndex: ref.pageIndex, rect: ref.rect })
      .then((png) => {
        if (existingPngEpoch.current !== epoch) return
        if (png) setExistingPngs((prev) => new Map(prev).set(key, png))
      })
      .catch(() => {
        if (existingPngEpoch.current === epoch) existingPngFetches.current.delete(key)
      })
  }

  useEffect(() => {
    existingPngEpoch.current++
    setExistingPngs(new Map())
    existingPngFetches.current.clear()
  }, [doc])

  const savedStaticFillForRef = (ref: PageImageRef): StaticFormFillRecord | undefined =>
    savedStaticFormFills.find(
      (record) => record.pageIndex === ref.pageIndex && rectsNear(record.rect, ref.rect),
    )

  const selectedStaticTextTarget = () => {
    if (selected?.kind === 'pageImage') {
      const record = savedStaticFillForRef(selected.ref)
      return record?.kind === 'text'
        ? ({ kind: 'saved', ref: selected.ref, record } as const)
        : null
    }
    if (selected?.kind === 'imageEdit') {
      const edit = imageEdits.find((candidate) => candidate.id === selected.id)
      return edit?.staticFill?.kind === 'text'
        ? ({ kind: 'pending', editId: edit.id, record: edit.staticFill } as const)
        : null
    }
    return null
  }

  const startEditStaticText = () => {
    const target = selectedStaticTextTarget()
    if (!target) return
    setStaticText(target.record.text ?? '')
    setStaticTextSize(target.record.fontSize ?? 14)
    setStaticTextColor(target.record.color ?? '#111111')
    setStaticTextAlign(target.record.align ?? 'left')
    setStaticTextEditTarget(target)
    setStaticTextPurpose('form')
    setTextInsertEditId(null)
    setSelected(null)
    setStaticTextDialog(true)
  }

  const transformExisting = (
    ref: PageImageRef,
    rect: [number, number, number, number],
    layer?: ImageLayer,
    quarterTurns?: number,
  ) => {
    setSelected(null)
    const id = newId()
    const cached = existingPngs.get(`${ref.pageIndex}:${imageRectKey(ref.rect)}`) ?? null
    const savedStaticFill = savedStaticFillForRef(ref)
    const plan = applyEditOps([
      {
        op: 'addImageEdit',
        id,
        input: {
          kind: 'transformImage',
          pageIndex: ref.pageIndex,
          oldRect: ref.rect,
          rect,
          ...(layer ? { layer } : {}),
          ...(quarterTurns ? { quarterTurns } : {}),
        },
        png: cached,
        origAbove: ref.aboveText,
        staticFill: savedStaticFill ? { ...savedStaticFill, rect } : undefined,
      },
    ])
    if (cached || plan.failures.length > 0) return
    void window.pdfApi
      .pageImagePng({ path: filePath, sourceSha256: nativeSourceShaRef.current, pageIndex: ref.pageIndex, rect: ref.rect })
      .then((png) => {
        if (png) setImageEdits((prev) => prev.map((e) => (e.id === id ? { ...e, png } : e)))
      })
      .catch(() => {

      })
  }

  const rotatedRect = (r: readonly number[]): [number, number, number, number] => {
    const cx = (r[0]! + r[2]!) / 2
    const cy = (r[1]! + r[3]!) / 2
    const w = r[2]! - r[0]!
    const h = r[3]! - r[1]!
    return [cx - h / 2, cy - w / 2, cx + h / 2, cy + w / 2]
  }

  const rotatePngTurns = (b64: string, turns: number): Promise<string | null> => {
    const tn = ((turns % 4) + 4) % 4
    if (tn === 0) return Promise.resolve(b64)
    return new Promise((resolve) => {
      const img = new Image()
      img.onload = () => {
        const c = document.createElement('canvas')
        c.width = tn % 2 === 0 ? img.width : img.height
        c.height = tn % 2 === 0 ? img.height : img.width
        const ctx = c.getContext('2d')
        if (!ctx) return resolve(null)
        ctx.translate(c.width / 2, c.height / 2)
        ctx.rotate((tn * 90 * Math.PI) / 180)
        ctx.drawImage(img, -img.width / 2, -img.height / 2)
        resolve(c.toDataURL('image/png').split(',')[1] ?? null)
      }
      img.onerror = () => resolve(null)
      img.src = `data:image/png;base64,${b64}`
    })
  }

  const rotateSelected = (dir: 1 | -1) => {
    const sel = selected
    if (!sel) return
    const turn = dir === 1 ? 1 : 3
    if (sel.kind === 'pageImage') {
      prefetchExistingPng(sel.ref)
      transformExisting(sel.ref, rotatedRect(sel.ref.rect), undefined, turn)
      return
    }
    if (sel.kind !== 'imageEdit') return
    const edit = imageEdits.find((e) => e.id === sel.id)
    if (!edit || edit.input.kind === 'deleteImage') return
    setSelected(null)
    if (edit.input.kind === 'insertImage') {
      const { image } = edit.input
      void rotatePngTurns(image, turn).then((rotated) => {
        if (!rotated) return

        const target = imageEditsRef.current.find((e) => e.id === sel.id)
        if (!target || target.input.kind !== 'insertImage' || target.input.image !== image) return
        applyEditOpsRef.current([
          {
            op: 'patchImageEdit',
            id: sel.id,
            input: { image: rotated, rect: rotatedRect(target.input.rect) },

            opacityBase: null,
          },
        ])
      })
      return
    }
    applyEditOps([
      {
        op: 'patchImageEdit',
        id: sel.id,
        input: {
          quarterTurns: ((edit.input.quarterTurns ?? 0) + turn) % 4,
          rect: rotatedRect(edit.input.rect),
        },
      },
    ])
  }

  const replaceExisting = (ref: PageImageRef, png: string, staticFill?: StaticFormFillRecord) => {
    setSelected(null)
    applyEditOps([
      {
        op: 'addImageEdit',
        input: {
          kind: 'replaceImage',
          pageIndex: ref.pageIndex,
          oldRect: ref.rect,
          rect: ref.rect,
          image: png,
        },
        origAbove: ref.aboveText,
        staticFill,
      },
    ])
  }

  type ImageBakeTarget =
    { kind: 'existing'; ref: PageImageRef } | { kind: 'edit'; id: string; before: ImageEditInput }

  const bakeTargetOf = (sel: AnnotSelection | null): ImageBakeTarget | null => {
    if (sel?.kind === 'pageImage') return { kind: 'existing', ref: sel.ref }
    if (sel?.kind !== 'imageEdit') return null
    const e = imageEdits.find((x) => x.id === sel.id)
    if (!e || e.input.kind === 'deleteImage') return null
    return { kind: 'edit', id: sel.id, before: e.input }
  }

  const BAKE_SCALE = 3

  const bakeSourcePng = async (target: ImageBakeTarget): Promise<string | null> => {
    const fetchPng = (pageIndex: number, rect: [number, number, number, number]) =>
      window.pdfApi
        .pageImagePng({ path: filePath, sourceSha256: nativeSourceShaRef.current, pageIndex, rect, scale: BAKE_SCALE })
        .catch(() => null)
    if (target.kind === 'existing') return fetchPng(target.ref.pageIndex, target.ref.rect)
    const input = target.before
    if (input.kind === 'insertImage') return input.image
    if (input.kind === 'replaceImage') return rotatePngTurns(input.image, input.quarterTurns ?? 0)
    if (input.kind === 'transformImage') {
      const src = await fetchPng(input.pageIndex, input.oldRect)
      return src ? rotatePngTurns(src, input.quarterTurns ?? 0) : null
    }
    return null
  }

  const decodePng = (b64: string): Promise<HTMLImageElement | null> =>
    new Promise((resolve) => {
      const img = new Image()
      img.onload = () => resolve(img.naturalWidth && img.naturalHeight ? img : null)
      img.onerror = () => resolve(null)
      img.src = `data:image/png;base64,${b64}`
    })

  const transformPngPixels = async (
    b64: string,
    fn: (img: PixelImage) => Uint8ClampedArray<ArrayBuffer>,
  ): Promise<string | null> => {
    const img = await decodePng(b64)
    if (!img) return null
    const w = img.naturalWidth
    const h = img.naturalHeight
    const c = document.createElement('canvas')
    c.width = w
    c.height = h
    const ctx = c.getContext('2d')
    if (!ctx) return null
    ctx.drawImage(img, 0, 0)
    const d = ctx.getImageData(0, 0, w, h)
    ctx.putImageData(new ImageData(fn({ data: d.data, width: w, height: h }), w, h), 0, 0)
    return c.toDataURL('image/png').split(',')[1] ?? null
  }

  const cropPng = async (b64: string, crop: CropFractions): Promise<string | null> => {
    const img = await decodePng(b64)
    try {
      return img ? cropImagePng(img, crop) : null
    } catch {
      return null
    }
  }

  const cropRectDisplay = (
    pageIndex: number,
    rect: [number, number, number, number],
    crop: CropFractions,
  ): [number, number, number, number] => {
    const geom = pageGeom(pageIndex)
    const box = pdfRectToCss(geom, rect, 1)
    const [ax, ay] = viewToPdf(geom, box.left + crop.l * box.width, box.top + crop.t * box.height)
    const [bx, by] = viewToPdf(geom, box.left + crop.r * box.width, box.top + crop.b * box.height)
    return [Math.min(ax, bx), Math.min(ay, by), Math.max(ax, bx), Math.max(ay, by)]
  }

  const isImageClaimedNow = (ref: PageImageRef): boolean => {
    const key = `${ref.pageIndex}:${imageRectKey(ref.rect)}`
    return imageEditsRef.current.some(
      (e) =>
        e.input.kind !== 'insertImage' &&
        `${e.input.pageIndex}:${imageRectKey(e.input.oldRect)}` === key,
    )
  }

  const commitBaked = (
    target: ImageBakeTarget,
    png: string,
    crop?: CropFractions,
    opacityBase?: string,
  ): boolean => {
    if (target.kind === 'existing') {
      const ref = target.ref
      if (isImageClaimedNow(ref)) return false
      const plan = applyEditOpsRef.current([
        {
          op: 'addImageEdit',
          input: {
            kind: 'replaceImage',
            pageIndex: ref.pageIndex,
            oldRect: ref.rect,
            rect: crop ? cropRect(ref.rect, crop) : ref.rect,
            image: png,
          },
          origAbove: ref.aboveText,
          opacityBase,
        },
      ])
      return plan.failures.length === 0
    }
    const cur = imageEditsRef.current.find((x) => x.id === target.id)
    if (!cur || cur.input !== target.before || cur.input.kind === 'deleteImage') return false

    const rect = !crop
      ? cur.input.rect
      : cur.input.kind === 'insertImage'
        ? cropRectDisplay(cur.input.pageIndex, cur.input.rect, crop)
        : cropRect(cur.input.rect, crop)
    const plan = applyEditOpsRef.current([
      { op: 'bakeImageEdit', id: target.id, image: png, rect, opacityBase },
    ])
    return plan.failures.length === 0
  }

  const bakeExisting = async (
    ref: PageImageRef,
    op: ImageBakeOp,
    signal?: AbortSignal,
  ): Promise<boolean> => {
    if (readOnly || isImageClaimedNow(ref)) return false
    const target: ImageBakeTarget = { kind: 'existing', ref }
    const src = await bakeSourcePng(target)
    if (!src || signal?.aborted) return false
    const out =
      op.kind === 'crop'
        ? await cropPng(src, op.crop)
        : await transformPngPixels(src, (img) =>
            op.kind === 'flip'
              ? flipPixels(img, op.axis)
              : op.kind === 'opacity'
                ? multiplyAlpha(img, op.alpha)
                : removeBackground(img, op.tolerance).data,
          )
    if (!out || signal?.aborted) return false
    const landed = commitBaked(
      target,
      out,
      op.kind === 'crop' ? op.crop : undefined,
      op.kind === 'opacity' ? src : undefined,
    )
    if (landed) setSelected(null)
    return landed
  }

  const bakeSelected = (fn: (img: PixelImage) => Uint8ClampedArray<ArrayBuffer>) => {
    const target = bakeTargetOf(selected)
    if (!target) return
    setSelected(null)
    void (async () => {
      const src = await bakeSourcePng(target)
      const out = src ? await transformPngPixels(src, fn) : null
      if (out) commitBaked(target, out)
    })()
  }

  const flipSelected = (axis: 'h' | 'v') => bakeSelected((img) => flipPixels(img, axis))

  const applyImageOpacity = (pct: number) => {
    const target = bakeTargetOf(selected)
    if (!target) return
    setSelected(null)
    const alpha = (img: PixelImage) => multiplyAlpha(img, 1 - pct / 100)
    void (async () => {
      const prior =
        target.kind === 'edit'
          ? imageEditsRef.current.find((x) => x.id === target.id)?.opacityBase
          : undefined
      if (prior && target.kind === 'edit') {
        const out = await transformPngPixels(prior, alpha)
        if (!out) return

        const cur = imageEditsRef.current.find((x) => x.id === target.id)
        if (
          !cur ||
          cur.input !== target.before ||
          (cur.input.kind !== 'insertImage' && cur.input.kind !== 'replaceImage')
        ) {
          return
        }
        applyEditOpsRef.current([
          { op: 'patchImageEdit', id: target.id, input: { image: out }, opacityBase: prior },
        ])
        return
      }
      const src = await bakeSourcePng(target)
      const out = src ? await transformPngPixels(src, alpha) : null
      if (out) commitBaked(target, out, undefined, src ?? undefined)
    })()
  }

  const [imageDialog, setImageDialog] = useState<{
    kind: 'crop' | 'cutout'
    target: ImageBakeTarget
    image: string
  } | null>(null)

  const openImageDialog = (kind: 'crop' | 'cutout') => {
    const target = bakeTargetOf(selected)
    if (!target) return
    setSelected(null)
    void bakeSourcePng(target).then((src) => {
      if (src) setImageDialog({ kind, target, image: src })
    })
  }

  const replaceTargetRef = useRef<ImageBakeTarget | null>(null)
  const startReplaceImage = () => {
    const target = bakeTargetOf(selected)
    if (!target) return
    replaceTargetRef.current = target
    setSelected(null)
    imageFileRef.current?.click()
  }

  const selectedImageLayer = (): ImageLayer | null => {
    const sel = selected
    if (sel?.kind === 'pageImage') return sel.ref.aboveText ? 'aboveText' : 'belowText'
    if (sel?.kind !== 'imageEdit') return null
    const e = imageEdits.find((x) => x.id === sel.id)
    if (!e || e.input.kind === 'deleteImage') return null
    if (e.input.kind === 'insertImage') return e.input.layer
    return e.input.layer ?? (e.origAbove ? 'aboveText' : 'belowText')
  }

  const toggleImageLayer = () => {
    const sel = selected
    const cur = selectedImageLayer()
    if (!sel || !cur) return
    const next: ImageLayer = cur === 'aboveText' ? 'belowText' : 'aboveText'
    if (sel.kind === 'pageImage') {
      transformExisting(sel.ref, sel.ref.rect, next)
    } else if (sel.kind === 'imageEdit') {
      applyEditOps([{ op: 'patchImageEdit', id: sel.id, input: { layer: next } }])
    }
    setSelected(null)
  }

  const claimedImageKeys = useMemo(
    () =>
      new Set(
        imageEdits.flatMap((e) =>
          e.input.kind === 'insertImage'
            ? []
            : [`${e.input.pageIndex}:${imageRectKey(e.input.oldRect)}`],
        ),
      ),
    [imageEdits],
  )

  const draftProbe = useMemo(
    () =>
      textDraft
        ? {
            probe: textEraseProbe(
              textDraft.origIdx,
              textDraft.rect,
              textDraft.oldText,
              textDraft.fontSize,
            ),
            rect: textDraft.cover ? unionCover(textDraft.rect, textDraft.cover) : textDraft.rect,
          }
        : null,
    // eslint-disable-next-line react-hooks/exhaustive-deps -- keyed on the run, not the draft (typing must not re-request)
    [
      textDraft?.origIdx,
      textDraft?.rect,
      textDraft?.oldText,
      textDraft?.fontSize,
      textDraft?.cover,
    ],
  )

  const draftOwnedIds = useMemo(
    () => draftOwnedEditIds(textDraft),
    // eslint-disable-next-line react-hooks/exhaustive-deps -- same: identity fields only
    [textDraft?.editId, textDraft?.foldedIds],
  )

  const livePreviewRects = useMemo(() => {
    const map = new Map<
      number,
      {
        rects: [number, number, number, number][]
        annots: (SavedMarkupAnnot | SavedNoteAnnot)[]
        text: { probe: TextEditInput; rect: [number, number, number, number] }[]
      }
    >()
    const jobFor = (pageIndex: number) => {
      let job = map.get(pageIndex)
      if (!job) {
        job = { rects: [], annots: [], text: [] }
        map.set(pageIndex, job)
      }
      return job
    }
    for (const e of imageEdits) {
      if (e.input.kind !== 'insertImage') jobFor(e.input.pageIndex).rects.push(e.input.oldRect)
    }
    for (const d of annotDeletes) jobFor(d.annot.pageIndex).annots.push(d.annot)

    if (draftProbe) jobFor(draftProbe.probe.pageIndex).text.push(draftProbe)
    for (const te of textEdits) {
      if (draftOwnedIds.has(te.id)) continue
      const { pageIndex, rect, oldText, fontSize } = te.input
      jobFor(pageIndex).text.push({
        probe: textEraseProbe(pageIndex, rect, oldText, fontSize),
        rect: te.cover ? unionCover(rect, te.cover) : rect,
      })
    }
    return map
  }, [imageEdits, annotDeletes, textEdits, draftProbe, draftOwnedIds])

  const [livePreview, setLivePreview] = useState<
    Map<
      number,
      {
        png: string
        clip: { x: number; y: number; width: number; height: number }

        erased: Set<string>
      }
    >
  >(new Map())

  const runErased = (te: LocalTextEdit): boolean => {
    const lp = livePreview.get(te.input.pageIndex)
    if (!lp) return false
    const probe = draftOwnedIds.has(te.id) && draftProbe ? draftProbe.probe : te.input
    return lp.erased.has(textEraseKey(probe))
  }
  const draftErased =
    !!draftProbe &&
    !!livePreview.get(draftProbe.probe.pageIndex)?.erased.has(textEraseKey(draftProbe.probe))

  const livePreviewKeys = useRef(new Map<number, string>())

  useEffect(() => {

    for (const p of [...livePreviewKeys.current.keys()]) {
      if (!livePreviewRects.has(p)) livePreviewKeys.current.delete(p)
    }
    setLivePreview((prev) => {
      if (![...prev.keys()].some((p) => !livePreviewRects.has(p))) return prev
      const next = new Map(prev)
      for (const p of [...next.keys()]) if (!livePreviewRects.has(p)) next.delete(p)
      return next
    })
    for (const [pageIndex, job] of livePreviewRects) {
      const geom = pageGeom(pageIndex)
      const disp = geomDispSize(geom)

      let x1 = Infinity
      let y1 = Infinity
      let x2 = -Infinity
      let y2 = -Infinity
      for (const r of [
        ...job.rects,
        ...job.annots.map((a) => a.rect),
        ...job.text.map((t) => t.rect),
      ]) {
        const b = pdfRectToCss(geom, r, 1)
        x1 = Math.min(x1, b.left)
        y1 = Math.min(y1, b.top)
        x2 = Math.max(x2, b.left + b.width)
        y2 = Math.max(y2, b.top + b.height)
      }
      const pad = 2
      x1 = Math.max(0, x1 - pad)
      y1 = Math.max(0, y1 - pad)
      x2 = Math.min(disp.width, x2 + pad)
      y2 = Math.min(disp.height, y2 + pad)
      if (x2 - x1 <= 0 || y2 - y1 <= 0) continue
      const clip = { x: x1, y: y1, width: x2 - x1, height: y2 - y1 }
      const dpr = Math.min(window.devicePixelRatio || 1, 2)
      const pxWidth = Math.min(Math.ceil(clip.width * scale * dpr), 2800)
      const rotIdx = ((Math.round(rotDelta(pageIndex) / 90) % 4) + 4) % 4
      const excludedAnnots = job.annots.map((a): AnnotDeleteInput => ({
        pageIndex: a.pageIndex,
        objNum: a.objNum,
        subtype: a.type,
        rect: a.rect,
        ...(a.type === 'note' ? { contents: a.contents } : {}),
      }))
      const annotKey = excludedAnnots
        .map((a) => `${a.objNum}:${a.subtype}:${imageRectKey(a.rect)}`)
        .join(',')
      const textKey = job.text.map((t) => textEraseKey(t.probe)).join(';')

      const clipKey = [clip.x, clip.y, clip.width, clip.height].map(Math.round).join(',')
      const key = `${job.rects.map(imageRectKey).join(';')}|${annotKey}|${textKey}|${clipKey}|${pxWidth}|${rotIdx}`
      if (livePreviewKeys.current.get(pageIndex) === key) continue
      livePreviewKeys.current.set(pageIndex, key)
      void window.pdfApi
        .pagePreviewPng({
          path: filePath,
          sourceSha256: nativeSourceShaRef.current,
          pageIndex,
          excludeRects: job.rects,
          ...(excludedAnnots.length > 0 ? { excludeAnnots: excludedAnnots } : {}),
          ...(job.text.length > 0 ? { excludeText: job.text.map((t) => t.probe) } : {}),
          clip,
          pxWidth,
          rotate: rotIdx,
        })
        .then((res) => {

          if (livePreviewKeys.current.get(pageIndex) !== key) return
          if (!res) return
          const erased = new Set<string>()
          job.text.forEach((t, i) => {
            if (res.textErased[i]) erased.add(textEraseKey(t.probe))
          })
          setLivePreview((prev) => new Map(prev).set(pageIndex, { png: res.png, clip, erased }))
        })
        .catch(() => {

          if (livePreviewKeys.current.get(pageIndex) === key) {
            livePreviewKeys.current.delete(pageIndex)
          }
        })
    }
  }, [livePreviewRects, scale, pageGeom, rotDelta, filePath])

  const exportImages = (allPages: boolean, format: 'png' | 'jpg' = 'png') =>
    flushThen(async () => {
      if (!doc || exporting) return
      setExporting(format)
      try {
        const targets = allPages ? visList : [curOrigIdx].filter((i) => i >= 0)
        const images: string[] = []
        const pageNumbers: number[] = []
        const canvas = document.createElement('canvas')
        const encodePage = (cvs: HTMLCanvasElement) =>
          format === 'jpg'
            ? (cvs.toDataURL('image/jpeg', 0.92).split(',')[1] ?? '')
            : (cvs.toDataURL('image/png').split(',')[1] ?? '')
        for (const origIdx of targets) {
          if (isBlankPage(origIdx)) {
            const d = dispSize(origIdx)
            canvas.width = Math.floor((d.width * 150) / 72)
            canvas.height = Math.floor((d.height * 150) / 72)
            const ctx2d = canvas.getContext('2d')
            if (ctx2d) {
              ctx2d.fillStyle = '#fff'
              ctx2d.fillRect(0, 0, canvas.width, canvas.height)
            }
            images.push(encodePage(canvas))
            pageNumbers.push(visList.indexOf(origIdx) + 1)
            continue
          }
          const page = await doc.getPage(origIdx + 1)
          const viewport = page.getViewport({
            scale: 150 / 72,
            rotation: (page.rotate + rotDelta(origIdx)) % 360,
          })
          canvas.width = Math.floor(viewport.width)
          canvas.height = Math.floor(viewport.height)
          await page.render({ canvas, viewport }).promise
          images.push(encodePage(canvas))
          pageNumbers.push(visList.indexOf(origIdx) + 1)
        }
        canvas.width = 0
        canvas.height = 0
        const result = await window.pdfApi.exportImages({
          images,
          pageNumbers,
          baseName: fileName.replace(/\.pdf$/i, ''),
          format,
        })
        if (!result.ok) opFailed(result.error)
      } catch (err) {
        opFailed(err instanceof Error ? err.message : String(err))
      } finally {
        setExporting(null)
      }
    })

  const confirmNoteDraft = (text: string) => {
    const target = noteDraftRef.current
    setNoteDraft(null)
    if (!target || !text) return
    const id = newId()
    applyEditOps([
      {
        op: 'addDrawing',
        id,
        drawing: {
          kind: 'note',
          pageIndex: target.origIdx,
          color: drawColor,
          at: target.at,
          contents: text,
          author: noteAuthor || undefined,
          createdMs: Date.now(),
        },
      },
    ])
    setActiveNote({ origIdx: target.origIdx, rootKey: pendingNoteKey(id) })
  }

  const pendingNotesOn = (origIdx: number): { id: string; input: NoteInput }[] =>
    drawingsRef.current.flatMap((d) =>
      d.input.kind === 'note' && d.input.pageIndex === origIdx
        ? [{ id: d.id, input: d.input }]
        : [],
    )

  const threadsFromSaved = (origIdx: number, savedList: SavedNoteAnnot[]): NoteThreadItem[] =>
    visibleNoteThreads(
      savedList,
      pendingNotesOn(origIdx),
      new Set(annotDeletesRef.current.map((d) => d.annot.objNum)),
      new Map(
        noteEditsRef.current
          .filter((e) => e.annot.pageIndex === origIdx)
          .map((e) => [e.annot.objNum, e.contents]),
      ),
    )

  const noteThreadsOn = (origIdx: number): NoteThreadItem[] =>
    threadsFromSaved(origIdx, savedNotes.get(origIdx) ?? [])

  const noteThreadsFor = async (origIdx: number): Promise<NoteThreadItem[]> => {
    const cached = savedNotes.get(origIdx)
    if (cached) return threadsFromSaved(origIdx, cached)
    if (!doc) return threadsFromSaved(origIdx, [])
    return threadsFromSaved(origIdx, (await loadSavedAnnots(doc, origIdx)).notes)
  }

  const [commentEntries, setCommentEntries] = useState<CommentEntry[] | null>(null)
  const [commentsLoading, setCommentsLoading] = useState(false)

  useEffect(() => {
    if (sidebar !== 'comments' || status !== 'ready' || !doc) {
      setCommentEntries(null)
      setCommentsLoading(false)
      return
    }
    let cancelled = false
    setCommentsLoading(true)
    void (async () => {

      const out: CommentEntry[] = []
      for (let origIdx = 0; origIdx < doc.numPages; origIdx++) {
        for (const root of await noteThreadsFor(origIdx)) {
          if (cancelled) return
          const pageNo = visList.indexOf(origIdx) + 1
          if (pageNo > 0) out.push({ origIdx, pageNo, root })
        }
      }
      if (!cancelled) {
        setCommentEntries(out)
        setCommentsLoading(false)
      }
    })()
    return () => {
      cancelled = true
    }


    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sidebar, status, doc, drawings, annotDeletes, noteEdits, savedNotes, visList])

  const savedNotePins = (origIdx: number): SavedNotePin[] =>
    noteThreadsOn(origIdx).flatMap((root) =>
      root.saved
        ? [{
            key: root.key, at: root.at, color: root.color, contents: root.contents,
            appearanceRect: root.saved.hasAppearance ? root.saved.rect : undefined,
          }]
        : [],
    )

  const replyToNote = (origIdx: number, root: NoteThreadItem, text: string, author?: string) => {
    applyEditOpsRef.current([
      {
        op: 'addDrawing',
        drawing: {
          kind: 'note',
          pageIndex: origIdx,
          color: root.color ?? drawColor,
          at: root.at,
          contents: text,
          author: author ?? (noteAuthor || undefined),
          createdMs: Date.now(),
          ...(root.saved
            ? {
                replyToSaved: {
                  objNum: root.saved.objNum,
                  rect: root.saved.rect,
                  contents: root.saved.contents,
                },
              }
            : root.pendingId !== null
              ? { replyToLocalId: root.pendingId }
              : {}),
        },
      },
    ])
  }

  const noteEditOps = (item: NoteThreadItem, trimmed: string): Op[] | null => {
    if (!trimmed || trimmed === item.contents) return null
    if (item.pendingId !== null)
      return [{ op: 'setNoteContents', id: item.pendingId, contents: trimmed }]
    if (item.saved) {

      const force = inFlightNoteWritesRef.current.has(item.saved.objNum)
      return [{ op: 'editSavedNote', annot: item.saved, contents: trimmed, force }]
    }
    return null
  }

  const editNoteItem = (item: NoteThreadItem, text: string) => {
    const ops = noteEditOps(item, text.trim())
    if (ops) applyEditOpsRef.current(ops)
  }

  const commitNoteEdit = (): { drawings: LocalDrawing[]; noteEdits: LocalNoteEdit[] } => {
    const unchanged = { drawings, noteEdits }
    const draft = noteEditDraft
    if (!draft) return unchanged
    setNoteEditDraft(null)
    const item = noteThreadsOn(draft.origIdx)
      .flatMap((root) => flattenThread(root))
      .map(({ item: it }) => it)
      .find((it) => it.key === draft.itemKey)
    const ops = item ? noteEditOps(item, draft.text.trim()) : null
    if (!ops) return unchanged
    const plan = applyEditOps(ops)
    if (plan.failures.length > 0) return unchanged
    return { drawings: drawingsRef.current, noteEdits: noteEditsRef.current }
  }

  const deleteNoteItem = (item: NoteThreadItem) => {
    const { saved, pendingIds } = threadSubtree(item)
    applyEditOps([
      ...saved.map((annot): Op => ({ op: 'deleteSavedAnnot', annot })),
      ...pendingIds.map((id): Op => ({ op: 'removeDrawing', id })),
    ])
    if (activeNote && item.key === activeNote.rootKey) setActiveNote(null)

    if (toastTimerRef.current !== null) window.clearTimeout(toastTimerRef.current)
    setDeletedInsertedText(false)
    setDeleteToast(true)
    toastTimerRef.current = window.setTimeout(() => setDeleteToast(false), 5000)
  }

  const flushThen = async <T,>(fn: () => Promise<T>): Promise<T | undefined> => {
    if (redactions.length > 0) {
      opFailed(t('redactStructureBlocked'))
      return undefined
    }
    if (dirty && !(await save(false, true))) return undefined
    return fn()
  }

  const FLUSH_FAILED = { ok: false, error: 'saving the pending edits failed' } as const

  const runFileOp = async <R extends { ok: true } | { ok: false; error: string }>(
    run: () => Promise<R>,
  ): Promise<Exclude<R, { canceled: true }> | FileOpCanceled | typeof FLUSH_FAILED> => {
    const flushed = dirty
    const result = await flushThen(run)
    if (result === undefined) return FLUSH_FAILED
    if (!result.ok) opFailed(result.error)
    else if ('canceled' in result) return { ok: true, canceled: true, flushed }
    return result as Exclude<R, { canceled: true }>
  }

  const reloadWritten = async (before: ArrayBuffer): Promise<number> => {
    const kept = writtenRef.current.undo
    const pageCount = await loadDoc(filePath, doc)
    const after = await window.pdfApi.readFile(filePath)
    setWritten({ undo: [...kept.slice(-(MAX_WRITTEN_STEPS - 1)), { before, after }], redo: [] })
    return pageCount
  }

  const stepWritten = (direction: 'undo' | 'redo'): boolean => {
    const { undo: undoable, redo: redoable } = writtenRef.current
    const steps = direction === 'undo' ? undoable : redoable
    const step = steps[steps.length - 1]
    if (!step || dirty || writtenStepBusyRef.current) return false
    writtenStepBusyRef.current = true
    void (async () => {
      try {
        const bytes = direction === 'undo' ? step.before : step.after
        const result = await window.pdfApi.restoreFile({ path: filePath, bytes })
        if (!result.ok) {
          opFailed(result.error)
          return
        }
        await loadDoc(filePath, doc)
        setWritten(
          direction === 'undo'
            ? { undo: undoable.slice(0, -1), redo: [...redoable, step] }
            : { undo: [...undoable, step], redo: redoable.slice(0, -1) },
        )
      } finally {
        writtenStepBusyRef.current = false
      }
    })()
    return true
  }

  const rewriteInPlace = async (
    run: () => Promise<{ ok: true } | { ok: true; canceled: true } | { ok: false; error: string }>,
  ): Promise<FileOpResult> => {
    const held: { before?: ArrayBuffer } = {}
    const result = await runFileOp(async () => {
      held.before = await window.pdfApi.readFile(filePath)
      return run()
    })
    if (!result.ok || 'canceled' in result) return result
    return {
      ok: true,
      pageCount: held.before ? await reloadWritten(held.before) : await loadDoc(filePath, doc),
    }
  }
  const baseName = () => fileName.replace(/\.pdf$/i, '')

  const extractPagesToFile = (visIdxs: number[]) => {
    const first = visIdxs[0]! + 1
    const last = visIdxs[visIdxs.length - 1]! + 1
    return runFileOp(() =>
      window.pdfApi.extractPages({
        path: filePath,
        pages: visIdxs,
        suggestedName: `${baseName()}-${first === last ? `p${first}` : `p${first}-${last}`}.pdf`,
      }),
    )
  }
  const splitPdfToFolder = (chunkSize: number) =>
    runFileOp(() => window.pdfApi.splitPdf({ path: filePath, chunkSize, baseName: baseName() }))
  const mergePagesToFile = (
    perSheet: number,
    direction: 'horizontal' | 'vertical',
    separator: boolean,
  ) =>
    runFileOp(() =>
      window.pdfApi.mergePages({
        path: filePath,
        perSheet,
        direction,
        separator,
        suggestedName: `${baseName()}-${perSheet}in1.pdf`,
      }),
    )
  const replacePagesOnDisk = (visIdxs: number[]) =>
    rewriteInPlace(() => window.pdfApi.replacePages({ path: filePath, pages: visIdxs }))
  const resizePages = (width: number, height: number) =>
    rewriteInPlace(() => window.pdfApi.setPageSize({ path: filePath, width, height }))
  const splitPagesToFile = (perPage: 2 | 4 | 9) =>
    runFileOp(() =>
      window.pdfApi.splitPages({
        path: filePath,
        perPage,
        suggestedName: `${baseName()}-split.pdf`,
      }),
    )
  const cropPagesOnDisk = (visIdxs: number[], rect: CropRect) =>
    rewriteInPlace(() => window.pdfApi.cropPages({ path: filePath, pages: visIdxs, rect }))

  const extractPage = (origIdx: number) => extractPagesToFile([visList.indexOf(origIdx)])

  const openExtractDlg = () => {
    setExtractInput(String(currentPage))
    setExtractInvalid(false)
    setExtractDlg(true)
  }

  const confirmExtract = () => {
    const pages = parsePageRanges(extractInput, pageCount)
    if (!pages) {
      setExtractInvalid(true)
      return
    }
    setExtractDlg(false)
    void extractPagesToFile(pages.map((n) => n - 1))
  }

  const reduceFileSize = async (): Promise<void> => {
    if (!filePath) return
    const outcome = await window.pdfApi.reduceFileSize(filePath)
    if (!outcome.ok) {
      if (!('canceled' in outcome)) showNotice(outcome.reason)
      return
    }
    const savedPct =
      outcome.bytesBefore > 0 ? Math.round((1 - outcome.bytesAfter / outcome.bytesBefore) * 100) : 0

    showNotice(savedPct > 0 ? t('reduceDone', { pct: savedPct }) : t('reduceAlreadySmall'))
  }

  const insertPdf = (afterOrigIdx: number) => {

    const afterPageIndex = visListOf(orderRef.current).indexOf(afterOrigIdx)
    return flushThen(async () => {
      const before = await window.pdfApi.readFile(filePath)
      const result = await window.pdfApi.insertPdf({ path: filePath, afterPageIndex })
      if (!result.ok) {
        opFailed(result.error)
        return
      }
      if (!('canceled' in result)) await reloadWritten(before)
    })
  }

  const insertBlankPage = (
    afterOrigIdx: number | null,
  ): { ok: true; pageIndex: number } | { ok: false; error: string } => {
    const after = afterOrigIdx !== null && afterOrigIdx >= 0 ? afterOrigIdx : null
    const neighbor = after ?? visListOf(orderRef.current)[0]
    const size =
      neighbor !== undefined && (allSizes[neighbor] ?? blankSizeNow(neighbor))
        ? geomDispSize(pageGeomRef.current(neighbor))
        : { width: 595.28, height: 841.89 }
    const pageIndex = sizes.length + blankPagesRef.current.length
    const plan = applyEditOpsRef.current([
      { op: 'insertBlankPage', after, pageIndex, width: size.width, height: size.height },
    ])
    if (plan.failures.length > 0) {
      const error = plan.failures[0]!.error
      opFailed(error)
      return { ok: false, error }
    }
    scrollAfterReorderRef.current = pageIndex
    return { ok: true, pageIndex }
  }

  const openSplitDlg = () => {
    setSplitInput('1')
    setSplitInvalid(false)
    setSplitDlg(true)
  }

  const confirmSplit = () => {
    const n = Number(splitInput.trim())
    if (!Number.isInteger(n) || n < 1 || n >= pageCount) {
      setSplitInvalid(true)
      return
    }
    setSplitDlg(false)
    void splitPdfToFolder(n)
  }

  const mergePdf = () =>
    flushThen(async () => {
      const base = fileName.replace(/\.pdf$/i, '')
      const result = await window.pdfApi.mergePdf({
        path: filePath,
        suggestedName: `${base}-merged.pdf`,
      })
      if (!result.ok) opFailed(result.error)
    })

  const openMergePagesDlg = () => {
    setMergeCount('2')
    setMergeCountInvalid(false)
    setMergeDirection('vertical')
    setMergeSeparator(false)
    setMergePagesDlg(true)
  }

  const confirmMergePages = () => {
    const n = Number(mergeCount.trim())
    if (!Number.isInteger(n) || n < 2 || n > 16) {
      setMergeCountInvalid(true)
      return
    }
    setMergePagesDlg(false)
    void mergePagesToFile(n, mergeDirection, mergeSeparator)
  }

  const openReplaceDlg = () => {
    setReplaceInput(String(currentPage))
    setReplaceInvalid(false)
    setReplaceDlg(true)
  }

  const confirmReplace = () => {
    const pages = parsePageRanges(replaceInput, pageCount)
    if (!pages) {
      setReplaceInvalid(true)
      return
    }
    setReplaceDlg(false)
    void replacePagesOnDisk(pages.map((n) => n - 1))
  }

  const applyPageSize = (width: number, height: number) => {
    setPageSizeDlg(false)
    void resizePages(width, height)
  }

  const runSplitPages = (perPage: 2 | 4 | 9) => {
    setSplitPagesDlg(false)
    void splitPagesToFile(perPage)
  }

  const openPageCrop = async (origIdx: number) => {
    if (!doc || isBlankPage(origIdx)) return
    try {
      const page = await doc.getPage(origIdx + 1)
      const rotation = (((page.rotate + rotDelta(origIdx)) % 360) + 360) % 360
      const base = page.getViewport({ scale: 1, rotation })
      const k = Math.min(1600 / base.width, 1600 / base.height, 4)
      const viewport = page.getViewport({ scale: k, rotation })
      const canvas = document.createElement('canvas')
      canvas.width = Math.floor(viewport.width)
      canvas.height = Math.floor(viewport.height)
      await page.render({ canvas, viewport }).promise
      const png = canvas.toDataURL('image/png').split(',')[1]
      canvas.width = 0
      if (!png) return
      setCropAllPages(false)
      setPageCropDlg({ png, origIdx })
    } catch (err) {
      opFailed(err instanceof Error ? err.message : String(err))
    }
  }

  const confirmPageCrop = (crop: { l: number; t: number; r: number; b: number }) => {
    const dlg = pageCropDlg
    if (!dlg) return
    setPageCropDlg(null)

    if (crop.l <= 0 && crop.t <= 0 && crop.r >= 1 && crop.b >= 1) return
    const pages = cropAllPages ? visList.map((_, i) => i) : [visList.indexOf(dlg.origIdx)]
    if (pages[0]! < 0) return
    void cropPagesOnDisk(pages, crop)
  }

  const printCurrentPage = Math.max(1, Math.min(currentPage, pageCount))
  const openPrintDlg = () => {
    setPrintMode('all')
    setPrintInput(String(printCurrentPage))
    setPrintInvalid(false)
    setPrintParity('all')
    setPrintDlg(true)
    window.pdfApi
      .listPrinters()
      .then(setPrinters)
      .catch(() => undefined)
  }

  const printBusyRef = useRef(false)

  const printDoc = async (pages?: number[]) => {
    if (printBusyRef.current) return
    printBusyRef.current = true
    const job =
      printDevice === PRINT_SYSTEM_DIALOG
        ? undefined
        : {
            deviceName: printDevice,
            copies: printCopies,
            collate: printCollate,
            duplex: printDuplex,
            driverOptions: driverOptions
              .filter(
                (g) =>
                  driverChoices[g.name] !== undefined && driverChoices[g.name] !== g.defaultValue,
              )
              .map((g) => ({ name: g.name, value: driverChoices[g.name]! })),
          }
    try {
      await flushThen(async () => {
        setPrinting(true)
        try {
          if (job && IS_MAC && maySpoolOriginal(diskPasswordRef.current)) {

            // cannot open, so those fall through to the raster path below.
            const r = await window.pdfApi.printFile({ ...job, pages, path: filePath })
            if (!r.ok && r.error) opFailed(r.error)
            return
          }
          const data = await readFileBytes(window.pdfApi, filePath)
          const pdoc = await getDocument({ data, ...DOC_OPTS }).promise
          try {
            await printPdf(pdoc, pages, job)
          } finally {
            void pdoc.loadingTask.destroy()
          }
        } catch (err) {
          opFailed(err instanceof Error ? err.message : String(err))
        } finally {
          setPrinting(false)
        }
      })
    } finally {
      printBusyRef.current = false
    }
  }

  const confirmPrint = () => {
    const pages =
      printMode === 'all'
        ? Array.from({ length: pageCount }, (_x, i) => i + 1)
        : printMode === 'current'
          ? [printCurrentPage]
          : parsePageRanges(printInput, pageCount)
    const subset = pages ? filterPageParity(pages, printParity) : []
    if (subset.length === 0) {
      setPrintInvalid(true)
      return
    }
    setPrintDlg(false)
    void printDoc(printMode === 'all' && printParity === 'all' ? undefined : subset)
  }

  const aiPendingSummary = (): string => {
    const parts: string[] = []
    const add = (n: number, label: string) => {
      if (n > 0) parts.push(`${label}: ${n}`)
    }
    add(textEdits.length, 'text edits')
    add(textInserts.length, 'text inserts')
    add(imageEdits.length, 'image edits')
    add(markups.length, 'markups')
    add(annotDeletes.length, 'annotation deletions')
    add(noteEdits.length, 'note edits')
    add(drawings.length, 'drawings')
    add(formEdits.size, 'form field changes')
    add(blankPages.length, 'blank pages added')
    add(rotations.size, 'page rotations')
    add(deleted.size, 'page deletions')
    if (order) parts.push('page order changed')
    if (metadata) parts.push('document properties changed')
    if (stampCfg?.wm) parts.push('watermark')
    if (stampCfg?.hf) parts.push('header/footer')
    return parts.length > 0
      ? `Unsaved changes queued this session (pending until the user saves, not yet visible in the file): ${parts.join(', ')}.`
      : ''
  }

  const aiAnnotationSummary = (): string => {
    const pendingRoots = drawings.filter(
      (d) =>
        d.input.kind === 'note' &&
        !d.input.replyToSaved &&
        d.input.replyToLocalId === undefined &&
        !deleted.has(d.input.pageIndex),
    ).length
    let deletedThreads = 0
    let deletedMarkups = 0
    for (const d of annotDeletes) {
      if (deleted.has(d.annot.pageIndex)) continue
      if (d.annot.type === 'note') {
        if (d.annot.inReplyTo === null) deletedThreads++
      } else deletedMarkups++
    }

    if (!aiAnnotCounts) {
      startAiAnnotCountScan()
      return 'Whether the file contains notes/markups has not been determined yet; use read_annotations to check when the user asks about review feedback.'
    }
    let savedThreads = 0
    let savedMarkups = 0
    aiAnnotCounts.threads.forEach((n, i) => {
      if (!deleted.has(i)) savedThreads += n
    })
    aiAnnotCounts.markups.forEach((n, i) => {
      if (!deleted.has(i)) savedMarkups += n
    })
    const threads = Math.max(0, savedThreads - deletedThreads) + pendingRoots
    const markupCount =
      Math.max(0, savedMarkups - deletedMarkups) +
      markups.filter((m) => !deleted.has(m.pageIndex)).length
    if (threads + markupCount === 0) return ''
    const bits: string[] = []
    if (threads > 0) bits.push(`${threads} note thread(s)`)
    if (markupCount > 0) bits.push(`${markupCount} text markup(s)`)
    return `The document has ${bits.join(' and ')}; use read_annotations to read them.`
  }

  const currentQuote = insertedQuote && status === 'ready' && insertedQuote.doc === doc &&
    insertedQuote.focusGeometryDigest === pdfFocusGeometryDigest() && insertedQuote.expiresAt > Date.now() &&
    !redactions.some(item => insertedQuote.pages.includes(item.pageIndex)) ? insertedQuote : null
  const selectionQuote = currentQuote ? {
    ...currentQuote.quote, selectionKey: currentQuote.focusToken, focusToken: currentQuote.focusToken,
    preview: <PdfSelectionPreview image={currentQuote.image}
      quote={preparePdfPreviewExcerpt(currentQuote.quote, currentQuote.pages.length)}
      safe={currentQuote.pages.every(canPreviewPdfPage)} />,
  } : undefined
  useEffect(() => {
    if (!insertedQuote) return
    const timer = window.setTimeout(() => setInsertedQuote(prev => prev === insertedQuote ? null : prev),
      Math.max(0, insertedQuote.expiresAt - Date.now()))
    return () => window.clearTimeout(timer)
  }, [insertedQuote])

  const aiApi: PdfAppDeps = {
    doc: () => doc,
    fileName: () => fileName,
    pageCount: pageCountNow,
    currentPage: () => (visList[currentPage - 1] ?? 0) + 1,
    readOnly: () => readOnly,
    confirmedReading: origIdx => activeReview?.data.pages[origIdx + 1],
    reviewedRegions: origIdx => activeReview?.data.regions?.filter(region => region.page === origIdx + 1) ?? [],
    ocrText: (origIdx) => {
      const entry = ocrPages.get(origIdx)?.entry
      if (!entry) return null
      const regions = activeReview?.data.regions?.filter(region => region.page === origIdx + 1) ?? []
      // Exclude superseded OCR words before the confirmed region text is attached by the reader.
      return regions.length ? withReviewedRegions(entry, regions, true).text.slice(0, entry.text.length) : entry.text
    },
    selection: () => null,
    pendingSummary: aiPendingSummary,
    annotationSummary: aiAnnotationSummary,
    annotationsOn: async (origIdx) => {

      let notes = savedNotes.get(origIdx)
      let savedList = savedMarkups.get(origIdx)
      if ((!notes || !savedList) && doc && origIdx < doc.numPages) {
        const loaded = await loadSavedAnnots(doc, origIdx)
        notes ??= loaded.notes
        savedList ??= loaded.markups
      }
      const pendingDeleted = new Set(annotDeletesRef.current.map((d) => d.annot.objNum))
      return {
        threads: threadsFromSaved(origIdx, notes ?? []),
        markups: [
          ...(savedList ?? [])
            .filter((a) => !pendingDeleted.has(a.objNum))
            .map((a) => ({ key: `S${a.objNum}`, type: a.type, quads: a.quads, saved: true })),
          ...markupsRef.current
            .filter((m) => m.pageIndex === origIdx)
            .map((m) => ({ key: `P${m.id}`, type: m.type, quads: m.quads, saved: false })),
        ],
      }
    },
    deleteMarkups: async (origIdx, keys) => {
      const pendingIds = new Set(keys.filter((k) => k[0] === 'P').map((k) => k.slice(1)))
      const savedNums = new Set(keys.filter((k) => k[0] === 'S').map((k) => Number(k.slice(1))))
      let savedList = savedMarkups.get(origIdx)
      if (!savedList && doc) savedList = (await loadSavedAnnots(doc, origIdx)).markups
      const pendingDeleted = new Set(annotDeletesRef.current.map((d) => d.annot.objNum))
      const saved = (savedList ?? []).filter(
        (a) => savedNums.has(a.objNum) && !pendingDeleted.has(a.objNum),
      )
      if (pendingIds.size === 0 && saved.length === 0) return
      applyEditOpsRef.current([
        ...markupsRef.current
          .filter((m) => m.pageIndex === origIdx && pendingIds.has(m.id))
          .map((m): Op => ({ op: 'removeMarkup', id: m.id })),
        ...saved.map((annot): Op => ({ op: 'deleteSavedAnnot', annot })),
      ])
    },
    deleteNoteThread: (_origIdx, root) => deleteNoteItem(root),
    addNote: (origIdx, at, contents, color) => {
      const id = newId()
      const plan = applyEditOpsRef.current([
        {
          op: 'addDrawing',
          id,
          drawing: {
            kind: 'note',
            pageIndex: origIdx,
            color: color ?? drawColor,
            at,
            contents,
            author: 'AI Assistant',
            createdMs: Date.now(),
          },
        },
      ])
      if (plan.failures.length > 0) return { error: plan.failures[0]!.error }
      setActiveNote({ origIdx, rootKey: pendingNoteKey(id) })
      return { key: pendingNoteKey(id) }
    },
    findNoteRoot: async (origIdx, rootKey) =>
      (await noteThreadsFor(origIdx)).find((r) => r.key === rootKey) ?? null,
    replyToThread: (origIdx, root, contents) =>
      replyToNote(origIdx, root, contents, 'AI Assistant'),
    editNote: (_origIdx, item, contents) => {
      const ops = noteEditOps(item, contents)
      if (ops) applyEditOpsRef.current(ops)
    },
    outline: () => outline,
    searchIndex: getSearchIndex,
    isDeleted: (i) => deletedRef.current.has(i),
    gotoPage: (p) => {
      if (orderRef.current !== order) {
        if (!visListOf(orderRef.current).includes(p - 1)) return false
        scrollAfterReorderRef.current = p - 1
        return true
      }
      const visIdx = visList.indexOf(p - 1)
      if (visIdx < 0) return false
      scrollToPage(visIdx + 1)
      return true
    },
    addMarkup: (type, origIdx, rects, color) => {
      const quads = rects.map((r) => [r[0], r[3], r[2], r[3], r[0], r[1], r[2], r[1]])
      applyEditOpsRef.current([
        {
          op: 'addMarkup',
          markup: {
            pageIndex: origIdx,
            type,

            color: color ?? (type === 'highlight' ? highlightColor : MARKUP_COLORS[type]),
            quads,
          },
        },
      ])
    },
    editText: async (raw) => {
      const resolved = resolveTextEdit(textEditsRef.current, raw)
      if ('reason' in resolved) return resolved.reason
      const { input, replaces, moveBy } = resolved
      let cover: [number, number, number, number] | undefined
      if (filePath) {
        try {
          const [v] = await window.pdfApi.validateTextEdits({ path: filePath, sourceSha256: nativeSourceShaRef.current, edits: [input] })
          if (v?.reason) return v.reason
          cover = v?.bounds
        } catch {

        }
      }
      const te: LocalTextEdit = { id: newId(), input, cover, moveBy }
      const gone = new Set(replaces.map((e) => e.id))
      const prev = textEditsRef.current
      const plan = applyEditOpsRef.current(textEditListOps(prev, patchPendingEdits(prev, te, gone)))
      return plan.failures[0]?.error ?? null
    },
    moveTextBlock: async (origIdx, block, d) => {
      const plan = planBlockMove(origIdx, block, d, textEditsRef.current)
      if (plan === 'overflow') {
        return { reason: 'the moved paragraph would overlap the content below it' }
      }
      if (!plan || !editCarriesBlock(plan.te, block)) {
        return {
          reason:
            'a pending edit of a line inside this paragraph keeps it from moving as one unit; undo that edit or rewrite the paragraph with edit_block first',
        }
      }
      let te = plan.te

      if (filePath && !(plan.kind === 'shift' && isBlockEditOf(te, block))) {
        try {
          const [v] = await window.pdfApi.validateTextEdits({ path: filePath, sourceSha256: nativeSourceShaRef.current, edits: [te.input] })
          if (v?.reason) return { reason: v.reason }
          if (v?.bounds) te = { ...te, cover: v.bounds }
        } catch {

        }
      }

      if (plan.kind !== 'move' && !textEditsRef.current.some((e) => e.id === te.id)) {
        return { reason: 'the pending edits changed while the move was validated; retry' }
      }
      const prev = textEditsRef.current
      const result = applyEditOpsRef.current(
        textEditListOps(
          prev,
          patchPendingEdits(prev, te, plan.remove, plan.kind === 'move' ? 'upsert' : 'replace'),
        ),
      )
      if (result.failures.length > 0) return { reason: result.failures[0]!.error }
      return { moveBy: te.moveBy ?? d }
    },
    insertText: (input) => {
      const id = newId()
      const plan = applyEditOpsRef.current([{ op: 'addTextInsert', id, input }])
      return plan.failures.length > 0 ? { error: plan.failures[0]!.error } : { id }
    },
    textInserts: () => textInsertsRef.current,
    updateTextInsert: (id, edit) => {
      applyEditOpsRef.current([{ op: 'patchTextInsert', id, input: edit }])
    },
    moveTextInsert: (id, origin) => {
      applyEditOpsRef.current([{ op: 'patchTextInsert', id, input: { origin } }])
    },
    deleteTextInsert: (id) => {
      applyEditOpsRef.current([{ op: 'removeTextInsert', id }])
      setSelected((sel) => (sel?.kind === 'textInsert' && sel.id === id ? null : sel))
    },
    addFormMark: (origIdx, kind, rect) => {
      const image = renderStaticFormMark(kind, Math.max(rect[2] - rect[0], rect[3] - rect[1]))
      if (image) commitPlacedImage(origIdx, image.image, rect, kind)
    },
    formWidgets: (origIdx) => formCatalog?.byPage.get(origIdx) ?? [],
    pageBoxes: pageBoxShapes,
    editFonts: () => editFonts,
    formEdits: () => formEdits,
    applyOps: (ops, opts) =>
      opts?.dryRun ? planEditOps(ops, editOpContext(), newId) : applyEditOpsRef.current(ops),
    metadata: () => metadataRef.current ?? docInfo,
    pageOrder: () => visListOf(orderRef.current),
    pageGeom: (origIdx) =>
      (allSizes[origIdx] ?? blankSizeNow(origIdx)) ? pageGeom(origIdx) : null,
    listImages: () => (filePath ? window.pdfApi.listPageImages(filePath, nativeSourceShaRef.current) : Promise.resolve([])),
    isImageClaimed: isImageClaimedNow,
    insertImage: (origIdx, png, rect, layer) => {
      applyEditOpsRef.current([
        {
          op: 'addImageEdit',
          input: {
            kind: 'insertImage',
            pageIndex: origIdx,
            image: png,
            rect,
            layer,
            rotate: ((pageGeom(origIdx).rot % 360) + 360) % 360,
          },
        },
      ])
    },
    transformImage: (ref, rect, layer, quarterTurns) =>
      transformExisting(ref, rect, layer, quarterTurns),
    replaceImage: (ref, png) => replaceExisting(ref, png),
    bakeImage: bakeExisting,
    deleteImage: (ref) => {
      applyEditOpsRef.current([
        {
          op: 'addImageEdit',
          input: { kind: 'deleteImage', pageIndex: ref.pageIndex, oldRect: ref.rect },
        },
      ])
    },
    searchImages: (query, maxResults) => window.pdfApi.imageSearch(query, maxResults),
    generateImage: (op) => window.pdfApi.generateImage(op),
    fetchImage: async (url) => {
      const fetched = await window.pdfApi.fetchImage(url)
      if (!fetched) return null
      try {
        const bytes = Uint8Array.from(atob(fetched.base64), (c) => c.charCodeAt(0))
        const canvas = await fileToCanvas(
          new File([bytes], 'ai-image', { type: fetched.mime }),
          2400,
        )
        const png = canvas?.toDataURL('image/png').split(',')[1]
        return canvas && png ? { png, width: canvas.width, height: canvas.height } : null
      } catch {
        return null
      }
    },
    stamps: () => stampRef.current,
    setStamps: (cfg) => {
      applyEditOpsRef.current([{ op: 'setStamps', cfg }])
    },
    createDocument: (request) => window.pdfApi.createDocument(request),
    insertBlankPage,
    setPageSize: resizePages,
    cropPages: cropPagesOnDisk,
    replacePages: replacePagesOnDisk,
    extractPages: extractPagesToFile,
    splitPdf: splitPdfToFolder,
    splitPages: splitPagesToFile,
    mergePages: mergePagesToFile,
  }

  const replacePdfPendingSnapshot = (next: EditSnapshot) => {
    markupsRef.current = next.markups
    setMarkups(next.markups)
    annotDeletesRef.current = next.annotDeletes
    setAnnotDeletes(next.annotDeletes)
    noteEditsRef.current = next.noteEdits
    setNoteEdits(next.noteEdits)
    drawingsRef.current = next.drawings
    setDrawings(next.drawings)
    applyTextEdits(() => next.textEdits)
    commitTextInserts(next.textInserts)
    updateImageEdits(() => next.imageEdits)
    stampRef.current = next.stampCfg
    setStampCfg(next.stampCfg)
    formEditsRef.current = next.formEdits
    setFormEdits(next.formEdits)
    commitBlankPages(next.blankPages)
    rotationsRef.current = next.rotations
    setRotations(next.rotations)
    deletedRef.current = next.deleted
    setDeleted(next.deleted)
    orderRef.current = next.order
    setOrder(next.order)
    metadataRef.current = next.metadata
    setMetadata(next.metadata)
  }
  const capturePdfCheckpointState = () => {
    const bytes = nativeSourceBytesRef.current, sha256 = nativeSourceShaRef.current
    if (!doc || !bytes?.byteLength || !sha256)
      throw new Error('DOCUMENT_UNAVAILABLE: The PDF native source has not finished loading')
    return {
      schemaVersion: 1 as const,
      source: { bytes, sha256 },
      edit: snapshot(),
      side: {
        pendingOutline, pendingAttachmentAdds, pendingAttachmentRemoves, savedStaticFormFills,
        ocrPages, redactions, protectionDirty, encryption, diskPassword: diskPasswordRef.current,
        pendingDiskPassword: pendingDiskPasswordRef.current, password: passwordRef.current,
        diskLock, documentEncrypted, sessionUnlocked, textDraft: textDraftRef.current,
        noteEditDraft, noteDraft, activeNote,
      },
    }
  }
  type NativePdfCheckpointState = ReturnType<typeof capturePdfCheckpointState>
  const validatePdfCheckpointState = (value: NativePdfCheckpointState) => {
    const bytes = nativeSourceBytesRef.current
    if (!doc || status !== 'ready' || readOnly || saveInFlightRef.current || nativeSaveAsBusyRef.current)
      throw new Error('CAPABILITY_DENIED: The PDF is not available for native checkpoint restoration')
    if (value.source.sha256 !== nativeSourceShaRef.current || !bytes ||
      value.source.bytes.length !== bytes.length || value.source.bytes.some((byte, index) => byte !== bytes[index]))
      throw new Error('REVISION_CONFLICT: The PDF checkpoint source differs from the currently opened native PDF bytes')
    const sideKeys = Object.keys(capturePdfCheckpointState().side), side = value.side
    if (Object.keys(side).length !== sideKeys.length || sideKeys.some((key) => !Object.hasOwn(side, key)) ||
      !Array.isArray(side.pendingAttachmentAdds) || !Array.isArray(side.pendingAttachmentRemoves) ||
      !Array.isArray(side.savedStaticFormFills) || !Array.isArray(side.redactions) || !(side.ocrPages instanceof Map) ||
      typeof side.protectionDirty !== 'boolean' || typeof side.documentEncrypted !== 'boolean' ||
      typeof side.sessionUnlocked !== 'boolean')
      throw new Error('INVALID_ARGUMENT: The PDF checkpoint native side stores are incomplete')
  }
  const restorePdfCheckpointState = (value: NativePdfCheckpointState) => {
    validatePdfCheckpointState(value)
    pushUndo()
    replacePdfPendingSnapshot(value.edit)
    const side = value.side
    setPendingOutline(side.pendingOutline)
    commitAttachmentChanges({ add: side.pendingAttachmentAdds, remove: side.pendingAttachmentRemoves })
    setSavedStaticFormFills(side.savedStaticFormFills)
    setOcrPages(side.ocrPages)
    setRedactions(side.redactions)
    setProtectionDirty(side.protectionDirty)
    setEncryption(side.encryption)
    diskPasswordRef.current = side.diskPassword
    pendingDiskPasswordRef.current = side.pendingDiskPassword
    passwordRef.current = side.password
    setDiskLock(side.diskLock)
    setDocumentEncrypted(side.documentEncrypted)
    setSessionUnlocked(side.sessionUnlocked)
    textDraftRef.current = side.textDraft
    setTextDraft(side.textDraft)
    setNoteEditDraft(side.noteEditDraft)
    setNoteDraft(side.noteDraft)
    setActiveNote(side.activeNote)
    setSelected(null)
    clearAiSelection()
    searchIndexCache.clear()
  }
  const nativePdfSaveSnapshot = (): PdfNativeSaveSnapshot => {
    const edit = snapshot(), request = { path: filePath, ...editsPayload() }
    const hasPending = edit.markups.length > 0 || edit.annotDeletes.length > 0 || edit.noteEdits.length > 0 ||
      edit.drawings.length > 0 || edit.textEdits.length > 0 || edit.textInserts.length > 0 || edit.imageEdits.length > 0 ||
      edit.stampCfg !== null || edit.formEdits.size > 0 || edit.blankPages.length > 0 || edit.rotations.size > 0 ||
      edit.deleted.size > 0 || edit.order !== null || edit.metadata !== null
    return {
      path: filePath,
      document: doc,
      request,
      fingerprint: canonicalNativeFingerprint({ edit, request, redactions, textDraft: textDraftRef.current, noteEditDraft,
        pendingOutline, pendingAttachmentAdds, pendingAttachmentRemoves, savedStaticFormFills, ocrPages,
        pendingDiskPassword: pendingDiskPasswordRef.current }),
      dirty: checkpointRestoreDirty || hasPending || redactions.length > 0 || protectionDirty ||
        (pendingOutline?.edited ?? false) || pendingAttachmentAdds.length > 0 || pendingAttachmentRemoves.length > 0 ||
        ocrBakeInserts.length > 0 || textDraftRef.current !== null || noteEditDraft !== null,
      canSave: status === 'ready' && !!doc && !readOnly && redactions.length === 0 && noteDraft === null &&
        !staticTextDialog && pendingTextInsert === null && imagePick === null,
    }
  }
  const livePdfFocusState = (): PdfFocusState => {
    if (!doc || status !== 'ready') throw new Error('DOCUMENT_NOT_READY: The PDF native page mapping is not ready')
    const documentKey = pdfFocusDocumentId(doc)
    const focusGeometryDigest = pdfFocusGeometryDigest()
    return {
      documentKey,
      pageOrder: aiApi.pageOrder(),
      currentPageIndex: currentOrigIdxRef.current,
      focusGeometryDigest,
      selection: null,
    }
  }
  const flushPdfSaveDrafts = () => {
    commitTextDraft()
    commitNoteEdit()
  }
  const adoptPdfNativeSave = (view: PdfStagedNativeView, captured: PdfNativeSaveSnapshot, serializedSha256: string) => {
    const now = nativePdfSaveSnapshot()
    if (now.document !== captured.document || now.fingerprint !== captured.fingerprint)
      throw new Error('REVISION_CONFLICT: The PDF changed before native save acknowledgement')
    const previous = doc

    if (previous) pdfFocusDocumentIds.set(view.doc, pdfFocusDocumentId(previous))
    replacePdfPendingSnapshot({
      markups: [], annotDeletes: [], noteEdits: [], drawings: [], textEdits: [], textInserts: [], imageEdits: [],
      stampCfg: null, formEdits: new Map(), blankPages: [], rotations: new Map(), deleted: new Set(), order: null, metadata: null,
    })
    setRedactions([])
    setPendingOutline(null)
    commitAttachmentChanges(noAttachmentChanges())
    setSavedStaticFormFills(view.staticFormFills)
    setOcrPages(new Map())
    textDraftRef.current = null
    setTextDraft(null)
    setNoteEditDraft(null)
    setNoteDraft(null)
    setPendingTextInsert(null)
    setSelected(null)
    clearAiSelection()
    setSignatureTarget(null)
    setActiveFormWidgetId(null)
    formControlRefs.current.clear()
    setSavedNotes(new Map())
    setSavedMarkups(new Map())
    setFormCatalog(view.formCatalog)
    setFormHasXfa(view.formFeatures.hasXfa)
    setDocumentEncrypted(view.formFeatures.encrypted)
    setDocInfo(view.docInfo)
    setSizes(view.pageGeometry.map((page) => ({ width: page.width, height: page.height })))
    setPageOrigins(view.pageGeometry.map((page) => page.origin))
    setPageUserUnits(view.pageGeometry.map((page) => page.userUnit))
    setBaseRots(view.pageGeometry.map((page) => page.rotate))
    setFailedPages(new Set())
    setFileSize(view.byteLength)
    attachmentReadGeneration.current++
    setSavedAttachments(view.attachments)
    savedAttachmentBytesRef.current = view.attachmentBytes
    setOutline(view.outline)
    setOutlineGenerated(view.outlineGenerated)
    outlineDocRef.current = view.doc
    setUndoStack([])
    setRedoStack([])
    setWritten({ undo: [], redo: [] })
    searchIndexCache.clear()
    setSearchMatches([])
    setSearchCur(0)
    setProtectionDirty(false)
    pendingDiskPasswordRef.current = undefined
    passwordRef.current = view.password
    diskPasswordRef.current = view.formFeatures.encrypted ? view.password ?? '' : null
    if (!view.formFeatures.encrypted) {
      setEncryption(null)
      setSessionUnlocked(false)
      setDiskLock(null)
    } else {
      setSessionUnlocked(true)
      if (captured.request.encryption) {
        setEncryption(captured.request.encryption)
        if (captured.request.protectionDirty) setDiskLock({
          unlockedAsOwner: view.password === captured.request.encryption.ownerPassword,
          modifying: captured.request.encryption.permissions.modifying,
        })
      }
    }
    nativeSourceShaRef.current = serializedSha256
    nativeSourceBytesRef.current = view.sourceBytes
    setCheckpointRestoreDirty(false)
    savedOnceRef.current = true
    setDoc(view.doc)
    if (previous && previous !== view.doc) void previous.loadingTask.destroy()
  }

  const capturePdfPages = async (pages: number[], dpi: number, check: () => void) => {
    check()
    if (!doc || status !== 'ready' || textDraftRef.current || noteDraft || noteEditDraft || staticTextDialog ||
        pendingTextInsert !== null || imagePick || redactionRequestInFlightRef.current || postSaveRenderWaitRef.current)
      throw new Error('DOCUMENT_NOT_READY: Finish the active PDF edit before capturing pages')
    const captured = nativePdfSaveSnapshot()
    if (!captured.dirty) return renderPdfLivePages(doc, pages, dpi, check)
    const bytes = await window.pdfApi.livePreviewBytes(captured.request)
    check()
    const pwd = captured.request.protectionDirty === false ? captured.request.decryption?.userPassword : captured.request.encryption?.userPassword
    const task = loadPdfForView(bytes, pwd)
    try { return await renderPdfLivePages(await task.promise, pages, dpi, check) }
    finally { await task.destroy() }
  }
  const livePdfRef = useRef({
    api: aiApi, snapshot, redactions, extra: {} as unknown,
    checkpoint: { capture: capturePdfCheckpointState, validate: validatePdfCheckpointState, restore: restorePdfCheckpointState },
    nativeSave: { current: nativePdfSaveSnapshot, flush: flushPdfSaveDrafts, adopt: adoptPdfNativeSave },
    capturePdfPages, focus: livePdfFocusState,
  })
  livePdfRef.current = {
    api: aiApi,
    snapshot,
    redactions,
    checkpoint: { capture: capturePdfCheckpointState, validate: validatePdfCheckpointState, restore: restorePdfCheckpointState },
    nativeSave: { current: nativePdfSaveSnapshot, flush: flushPdfSaveDrafts, adopt: adoptPdfNativeSave },
    capturePdfPages, focus: livePdfFocusState,
    extra: {
      filePath,
      pendingOutline,
      redactions,
      pendingAttachmentAdds,
      pendingAttachmentRemoves,
      protectionDirty,
      formCatalog,
      pendingTextInsert, staticTextDialog: !!staticTextDialog, imageDraft: !!imagePick,
      textDraft: textDraftRef.current,
      noteEditDraft,
      noteDraft,
      encryption,
      pendingDiskPassword: pendingDiskPasswordRef.current,
    },
  }
  useLayoutEffect(() => {
    if (insertedQuote && (!currentQuote || nativePdfAuthorityRef.current?.currentRevision() !== insertedQuote.revision))
      setInsertedQuote(null)
  })
  useEffect(() => {
    const bridge = (window as Window & { agentWorkspace?: AgentWorkspaceApi }).agentWorkspace
    if (!bridge) return
    const authority = createPdfLiveAuthority({
      api: () => livePdfRef.current.api,
      state: () => livePdfRef.current.snapshot(),
      extraState: () => livePdfRef.current.extra,
      focus: () => livePdfRef.current.focus(),
      editPagesCommitted: (pages) => {
        const viewport = scrollRef.current
        if (!viewport) return
        const reduceMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches
        for (const page of pages) {
          const target = viewport.querySelector<HTMLElement>(`.pdf-page[data-page="${page}"]`)
          if (!target) continue
          const outline = '2px solid var(--accent)'
          target.animate(
            [
              { outline, outlineOffset: '-2px' },
              { outline: reduceMotion ? outline : '2px solid transparent', outlineOffset: '-2px' },
            ],
            { duration: reduceMotion ? 1000 : 720, easing: 'ease-out' },
          )
        }
      },
      validateTextEdit: async (input) => {
        const {request} = livePdfRef.current.nativeSave.current()
        if (!request.sourceSha256) throw new Error('DOCUMENT_NOT_READY: Versioned PDF source is unavailable')
        const [checked] = await window.pdfApi.validateTextEdits({path:request.path,sourceSha256:request.sourceSha256,edits:[input]})
        if (!checked) throw new Error('DOCUMENT_NOT_READY: Native PDF text preflight is unavailable')
        return checked
      },
      renderPages: (pages, dpi, check) => livePdfRef.current.capturePdfPages(pages, dpi, check),
      hasPendingRedaction: (pageIndex) =>
        livePdfRef.current.redactions.some((redaction) => redaction.pageIndex === pageIndex),
      checkpoint: createPdfNativeCheckpoint({
        capture: () => livePdfRef.current.checkpoint.capture(),
        validate: (state: NativePdfCheckpointState) => livePdfRef.current.checkpoint.validate(state),
        fingerprint: (state: NativePdfCheckpointState) => {
          const { activeNote: _activeNote, diskLock: _diskLock, documentEncrypted: _encrypted,
            sessionUnlocked: _unlocked, password: _password, diskPassword: _diskPassword, ...authored } = state.side
          return { schemaVersion: state.schemaVersion, source: state.source, edit: state.edit, side: authored }
        },
        restore: (state: NativePdfCheckpointState) => flushSync(() => livePdfRef.current.checkpoint.restore(state)),
        forceDirty: () => flushSync(() => {
          checkpointRestoreEpochRef.current++
          setCheckpointRestoreDirty(true)
        }),
      }),
      save: (revision) => createPdfNativeSave({
        current: () => livePdfRef.current.nativeSave.current(),
        revision,
        busy: () => saveInFlightRef.current !== null || nativeSaveAsBusyRef.current || saveAsFlowRef.current,
        flush: () => flushSync(() => livePdfRef.current.nativeSave.flush()),
        reserve: () => {
          if (saveInFlightRef.current !== null || agentNativeSaveHeldRef.current)
            throw new Error('SAVE_BUSY: Another PDF save already owns this renderer')
          let resolveHold!: (saved: boolean) => void
          const held = new Promise<boolean>((resolve) => { resolveHold = resolve })
          saveInFlightRef.current = held
          agentNativeSaveHeldRef.current = true
          setSaveState('saving')
          return (saved) => {
            if (saveInFlightRef.current === held) saveInFlightRef.current = null
            agentNativeSaveHeldRef.current = false
            setSaveState(saved ? 'saved' : 'idle')
            resolveHold(saved)
          }
        },
        stage: stagePdfNativeView,
        stageDetails: (view) => ({ pageCount: view.doc.numPages, nativeReader: 'pdfjs' }),
        adopt: (view, captured, digest) => flushSync(() => livePdfRef.current.nativeSave.adopt(view, captured, digest)),
        destroy: (view) => { void view.doc.loadingTask.destroy() },
      }),
    })
    nativePdfAuthorityRef.current = authority
    const unregister = registerAgentWorkspaceAuthority(
      bridge,
      authority,
      () => authority.dispose(),
    )
    return () => {
      if (nativePdfAuthorityRef.current === authority) nativePdfAuthorityRef.current = null
      unregister()
    }
  }, [])

  const autoSaveAfterAiRun = async () => {
    if (!filePath || readOnly) return
    try {
      if (!(await window.pdfApi.isUntitled(filePath))) return
    } catch {
      return
    }

    savedOnceRef.current = true
    void save(true)
  }

  const resolveOutlineForEdit = async (
    nodes: OutlineNode[],
  ): Promise<{
    tree: {
      title: string
      pageIndex: number
      top?: number | null
      children?: { title: string; pageIndex: number; top?: number | null }[]
    }[]
    unresolvable: boolean
  }> => {
    let unresolvable = false
    const walk = async (
      list: OutlineNode[],
    ): Promise<
      {
        title: string
        pageIndex: number
        top?: number | null
        children?: { title: string; pageIndex: number; top?: number | null }[]
      }[]
    > => {
      const out: {
        title: string
        pageIndex: number
        top?: number | null
        children?: { title: string; pageIndex: number; top?: number | null }[]
      }[] = []
      for (const node of list) {
        let pageIndex: number | null = null
        let top: number | null = null
        if (Array.isArray(node.dest)) {
          const ref = node.dest[0]
          try {
            pageIndex =
              typeof ref === 'number'
                ? ref
                : await doc!.getPageIndex(ref as Parameters<PDFDocumentProxy['getPageIndex']>[0])
            top = destTop(node.dest)
          } catch {
            pageIndex = null
          }
        } else if (typeof node.dest === 'string') {
          try {
            const arr = await doc!.getDestination(node.dest)
            if (Array.isArray(arr)) {
              const ref = arr[0]
              pageIndex =
                typeof ref === 'number'
                  ? ref
                  : await doc!.getPageIndex(ref as Parameters<PDFDocumentProxy['getPageIndex']>[0])
              top = destTop(arr)
            }
          } catch {
            pageIndex = null
          }
        }
        if (node.url || pageIndex === null) unresolvable = true
        out.push({
          title: node.title,
          ...(pageIndex !== null ? { pageIndex } : { pageIndex: 0 }),
          ...(top !== null ? { top } : {}),
          ...(node.items?.length ? { children: await walk(node.items) } : {}),
        })
      }
      return out
    }
    if (!doc) return { tree: [], unresolvable: true }
    const tree = await walk(nodes)
    return { tree, unresolvable }
  }

  const startBookmarkEdit = (): void => {

    if (pendingOutline?.tree) {
      setPendingOutline({ ...pendingOutline, editing: true })
      return
    }
    if (!outline || outlineGenerated || !doc) return
    void resolveOutlineForEdit(outline).then((resolved) =>
      setPendingOutline({
        ...resolved,
        tree: resolved.unresolvable ? null : resolved.tree,
        edited: false,
        editing: true,
      }),
    )
  }

  const finishBookmarkEdit = (): void => {
    setPendingOutline((prev) => (prev?.edited && prev.tree ? { ...prev, editing: false } : null))
  }

  const addBookmarkForCurrentPage = (): void => {
    const base = pendingOutline
    if (!base || base.tree === null) return
    const title = t('outlineNewTitle')
    const entry = {
      title,
      pageIndex: visList[currentPage - 1] ?? 0,
      top: null,
      children: [],
    }
    closeSaveFence.changed()
    setPendingOutline({ ...base, edited: true, tree: [...base.tree, { ...entry, children: [] }] })
  }

  type BookmarkNode = {
    title: string
    pageIndex: number
    top?: number | null
    children?: BookmarkNode[]
  }

  const mutateBookmark = (
    list: BookmarkNode[],
    path: number[],
    fn: (node: BookmarkNode) => BookmarkNode | null,
  ): BookmarkNode[] => {
    const [head, ...rest] = path
    const next: BookmarkNode[] = []
    list.forEach((node, index) => {
      if (index !== head) {
        next.push(node)
        return
      }
      if (rest.length === 0) {
        const outcome = fn(node)
        if (outcome !== null) next.push(outcome)
        return
      }
      next.push(
        node.children?.length
          ? { ...node, children: mutateBookmark(node.children, rest, fn) }
          : node,
      )
    })
    return next
  }

  const deleteBookmarkAt = (path: string): void => {
    const base = pendingOutline
    if (!base?.tree) return
    closeSaveFence.changed()
    setPendingOutline({
      ...base,
      edited: true,
      tree: mutateBookmark(base.tree, path.split('.').map(Number), () => null),
    })
  }

  const renameBookmarkAt = (path: string, title: string): void => {
    const base = pendingOutline
    if (!base?.tree) return
    const trimmed = title.trim()
    if (trimmed === '') return
    closeSaveFence.changed()
    setPendingOutline({
      ...base,
      edited: true,
      tree: mutateBookmark(base.tree, path.split('.').map(Number), (entry) => ({
        ...entry,
        title: trimmed,
      })),
    })
  }

  const goToDest = async (dest: unknown) => {
    if (!doc) return
    try {
      const arr = typeof dest === 'string' ? await doc.getDestination(dest) : dest
      if (!Array.isArray(arr)) return
      const ref = arr[0]
      const origIdx =
        typeof ref === 'number'
          ? ref
          : await doc.getPageIndex(ref as Parameters<PDFDocumentProxy['getPageIndex']>[0])
      const visIdx = visList.indexOf(origIdx)
      if (visIdx >= 0) scrollToPage(visIdx + 1)
    } catch {

    }
  }

  const curOrigIdx = visList[currentPage - 1] ?? -1

  const drawColorWrapRef = useRef<HTMLDivElement | null>(null)
  const draftColorWrapRef = useRef<HTMLSpanElement | null>(null)
  const highlightWrapRef = useRef<HTMLDivElement | null>(null)
  const opacityBtnRef = useRef<HTMLButtonElement | null>(null)
  const staticColorFieldRef = useRef<HTMLDivElement | null>(null)
  const fileButtonRef = useRef<HTMLButtonElement | null>(null)
  const convertButtonRef = useRef<HTMLButtonElement | null>(null)

  useDismissablePopover(colorOpen, () => setColorOpen(false), {
    inside: () => [drawColorWrapRef.current],
  })

  useEffect(() => {
    if (!textDraft) setDraftColorOpen(false)
  }, [textDraft])
  useDismissablePopover(draftColorOpen, () => setDraftColorOpen(false), {
    inside: () => [draftColorWrapRef.current],
  })

  useDismissablePopover(highlightColorOpen, () => setHighlightColorOpen(false), {
    inside: () => [highlightWrapRef.current],
  })

  useDismissablePopover(staticTextColorOpen, () => setStaticTextColorOpen(false), {
    inside: () => [staticColorFieldRef.current],
  })

  useEffect(() => {
    return window.pdfApi.onCloseSaveRequest(({ flushAll }) => {
      if (redactions.length > 0) {
        showNotice(t('redactSaveAsHint'))
        window.pdfApi.sendCloseSaveResult(false)
        return
      }
      void save(false, flushAll).catch(() => false).then((ok) => window.pdfApi.sendCloseSaveResult(ok))
    })
  })

  useEffect(() => {
    return window.pdfApi.onSaveAsRequest((targetPath) => {
      void saveAsTo(targetPath)
        .catch((err: unknown) => {
          opFailed(err instanceof Error ? err.message : String(err))
          return false
        })
        .then((ok) => window.pdfApi.sendSaveAsResult(ok))
    })
  })

  useEffect(() => {
    return window.pdfApi.onPrintRequest(openPrintDlg)
  })

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (redactionRequestInFlightRef.current) return
      const target = e.target as HTMLElement | null
      const inEditable =
        !!target &&
        (target.tagName === 'INPUT' ||
          target.tagName === 'TEXTAREA' ||
          target.tagName === 'SELECT' ||
          target.isContentEditable)
      if (!shouldHandleDocumentUndo(e.target, e.key, e.metaKey || e.ctrlKey)) return
      if (e.metaKey || e.ctrlKey) {
        const k = e.key.toLowerCase()
        if (k === 's') {
          e.preventDefault()
          void save()
        } else if (k === 'z') {
          e.preventDefault()
          if (e.shiftKey) redo()
          else undo()
        } else if (k === 'f') {
          e.preventDefault()
          openSearch()
        } else if (k === 'p' && !e.shiftKey) {
          e.preventDefault()
          openPrintDlg()
        } else if (e.key === '=' || e.key === '+') {
          e.preventDefault()
          zoomIn()
        } else if (e.key === '-') {
          e.preventDefault()
          zoomOut()
        } else if (e.key === '0') {
          e.preventDefault()
          fitModeRef.current = 'width'
          recomputeFit()
        }
        return
      }
      if (e.key === 'Escape') {
        if (e.defaultPrevented) return

        if (
          signDlg ||
          stampDlg ||
          propsDlg ||
          protectionDlg ||
          measureScaleDlg ||
          linkDraft !== null ||
          imageDialog !== null ||
          pageCropDlg !== null ||
          staticTextDialog ||
          extractDlg ||
          splitDlg ||
          printDlg ||
          mergePagesDlg ||
          replaceDlg ||
          pageSizeDlg ||
          splitPagesDlg
        )
          return
        if (bodyMenu) setBodyMenu(null)
        else if (textDraft) setTextDraft(null)
        else if (pendingTextInsert) setPendingTextInsert(null)
        else if (imagePick) setImagePick(null)
        else if (editTextMode) setEditTextMode(false)
        else if (editImageMode) setEditImageMode(false)
        else if (pendingSign) setPendingSign(null)
        else if (noteDraft) setNoteDraft(null)
        else if (activeNote) setActiveNote(null)
        else if (drawTool) setDrawTool(null)
        else if (highlightArmed) setHighlightArmed(false)
        else if (selected) setSelected(null)
        else if (searchOpen) closeSearch()
        return
      }
      if (inEditable) return
      if ((e.key === 'Delete' || e.key === 'Backspace') && selected) {
        e.preventDefault()
        deleteSelected()
        return
      }

      if (e.shiftKey && !window.getSelection()?.isCollapsed) return
      const el = scrollRef.current
      if (!el) return
      const inThumbs = !!thumbsRef.current?.contains(document.activeElement)
      const action = navAction(e.key, inThumbs)
      if (!action) return
      e.preventDefault()
      switch (action.type) {
        case 'scrollViewport':
          el.scrollTop += action.dir * (el.clientHeight - 40)
          break
        case 'scrollEdge':
          el.scrollTop = action.edge === 'top' ? 0 : el.scrollHeight
          break
        case 'scrollBy':
          el.scrollTop += action.delta
          break
        case 'stepPage': {
          const target = stepPage(visList, spread, currentPage, action.dir)
          scrollToPage(target)
          if (inThumbs) {
            const thumbEl = thumbsRef.current?.querySelector<HTMLElement>(
              `[data-idx="${target - 1}"]`,
            )
            thumbEl?.focus({ preventScroll: true })
            thumbEl?.scrollIntoView({ block: 'nearest' })
          }
          break
        }
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  })

  const queuedScaleRef = useRef<number | null>(null)
  useLayoutEffect(() => {
    queuedScaleRef.current = null
  }, [scale])

  useEffect(() => window.pdfApi.onFileRenamed((next) => setFilePath(next)), [])

  useEffect(() => {
    const el = scrollRef.current
    if (!el) return
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return
      e.preventDefault()
      if (e.deltaY === 0) return

      const committed = layoutRef.current.scale
      const current = queuedScaleRef.current ?? committed
      const next = clampScale(current - e.deltaY * 0.006)
      if (next === current) return
      if (next === committed) {

        queuedScaleRef.current = null
        zoomAnchorRef.current = null
        setScale(committed)
        return
      }
      fitModeRef.current = null
      queuedScaleRef.current = next
      const box = el.getBoundingClientRect()
      anchorZoomScroll(next, e.clientX - box.left, e.clientY - box.top)
      setScale(next)
    }
    el.addEventListener('wheel', onWheel, { passive: false })
    return () => el.removeEventListener('wheel', onWheel)
  })

  if (status === 'password') {
    return (
      <div className="app">
        <div className="pdf-placeholder" />
        <PasswordDialog
          fileName={fileName}
          value={pwInput}
          wrong={pwWrong}
          onChange={(value) => {
            setPwInput(value)
            setPwWrong(false)
          }}
          onSubmit={() => {
            passwordRef.current = pwInput
            setStatus('loading')
            void openPath(filePath)
          }}
          onCancel={() => {

            setPwInput('')
            setPwWrong(false)
            passwordRef.current = undefined
            setStatus('empty')
          }}
        />
      </div>
    )
  }

  if (status !== 'ready' || !doc) {
    return (
      <div className="app">
        <div className="pdf-placeholder">
          {status === 'loading'
            ? t('loading')
            : status === 'error'
              ? openError
                ? `${t('loadError')}: ${openError}`
                : t('loadError')
              : t('noFile')}
        </div>
      </div>
    )
  }

  const menuOrig = thumbMenu?.origIdx ?? -1
  const menuInGap = thumbMenu != null && thumbMenu.origIdx === null
  const menuInsertAfter = menuInGap ? (thumbMenu.afterOrigIdx ?? -1) : menuOrig

  const convertTo = async (format: PdfConvertFormat): Promise<void> => {
    setConvertOpen(false)
    if (convertBusy) return
    setConvertBusy(true)
    try {
      await window.pdfApi.convertOffice(format)
    } catch {

    } finally {
      setConvertBusy(false)
    }
  }

  const clickHighlight = () => {
    const quads = selectionQuads()
    if (quads && !highlightArmed) {
      applyMarkup('highlight', quads)
      return
    }
    highlightDrag.current = false
    setDrawTool(null)
    setEditTextMode(false)
    setEditImageMode(false)
    setPendingTextInsert(null)
    setImagePick(null)
    setPendingSign(null)
    setSelPopup(null)
    setHighlightArmed((armed) => !armed)
  }

  const markupGroup = (
    <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgMarkup')} onMouseDown={(e) => e.preventDefault()}>
      <div className="ribbon-group-label">{t('rgMarkup')}</div>
      <div className="ribbon-group-items">
        <div ref={highlightWrapRef} className="rb-drop-wrap rb-highlight-drop-wrap">
          <button
            className={`rb-big rb-split${highlightArmed ? ' active' : ''}`}
            disabled={readOnly}
            aria-pressed={highlightArmed}
            data-tip={t('highlight')}
            onClick={clickHighlight}
          >
            <span className="rb-big-icon">
              <span className="rb-split-main">
                <span className="rb-big-icon-colored">
                  <IconHighlight />
                  <span className="rb-color-bar" style={{ background: cssRgb(highlightColor) }} />
                </span>
              </span>
              <span
                className={`rb-caret-hit${highlightColorOpen ? ' active' : ''}`}
                aria-label={t('drawColor')}
                aria-haspopup="dialog"
                aria-expanded={highlightColorOpen}
                data-tip={t('drawColor')}
                onMouseDown={(e) => e.stopPropagation()}
                onClick={(e) => {
                  e.stopPropagation()
                  if (!readOnly) setHighlightColorOpen((open) => !open)
                }}
              >
                <RbCaret />
              </span>
            </span>
            <span>{t('highlight')}</span>
          </button>
          {highlightColorOpen && (
            <ColorPickerPopover
              className="rb-drop"
              value={rgbToHex(highlightColor)}
              onPick={(hex) => setHighlightColor(hexToRgb(hex))}
              onClose={() => setHighlightColorOpen(false)}
            />
          )}
        </div>
        <button
          className="rb-big"
          disabled={readOnly}
          data-tip={t('underline')}
          onClick={() => applyMarkup('underline')}
        >
          <span className="rb-big-icon">
            <IconUnderline />
          </span>
          <span>{t('underline')}</span>
        </button>
        <button
          className="rb-big"
          disabled={readOnly}
          data-tip={t('squiggly')}
          onClick={() => applyMarkup('squiggly')}
        >
          <span className="rb-big-icon">
            <IconSquiggly />
          </span>
          <span>{t('squiggly')}</span>
        </button>
        <button
          className="rb-big"
          disabled={readOnly}
          data-tip={t('strikeout')}
          onClick={() => applyMarkup('strikeout')}
        >
          <span className="rb-big-icon">
            <IconStrike />
          </span>
          <span>{t('strikeout')}</span>
        </button>
      </div>
    </div>
  )

  const pageZoomGroup = (
    <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgZoom')}>
      <div className="ribbon-group-label">{t('rgZoom')}</div>
      <div className="ribbon-group-items">
        <div className="rb-col">
          <div className="rb-row">
            <input
              className="tb-page-input"
              value={pageInput}
              onChange={(e) => setPageInput(e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && commitPageInput()}
              onBlur={commitPageInput}
            />
            <span className="tb-page-total">{t('pageOf', { total: pageCount })}</span>
          </div>
          <div className="rb-row">
            <button
              className="rb-icon"
              data-tip={t('zoomOut')}
              aria-label={t('zoomOut')}
              onClick={zoomOut}
            >
              <V2Icon name="minus" size={14} />
            </button>
            <span className="tb-zoom">{Math.round(scale * 100)}%</span>
            <button
              className="rb-icon"
              data-tip={t('zoomIn')}
              aria-label={t('zoomIn')}
              onClick={zoomIn}
            >
              <V2Icon name="plus" size={14} />
            </button>
          </div>
        </div>
        <button
          className="rb-big"
          onClick={() => {
            fitModeRef.current = 'width'
            recomputeFit()
          }}
        >
          <span className="rb-big-icon">
            <IconFitWidth />
          </span>
          <span>{t('fitWidth')}</span>
        </button>
        <button
          className="rb-big"
          onClick={() => {
            fitModeRef.current = 'page'
            recomputeFit()
          }}
        >
          <span className="rb-big-icon">
            <IconFitPage />
          </span>
          <span>{t('fitPage')}</span>
        </button>
      </div>
    </div>
  )

  const searchBtn = (
    <button
      className={`rb-big${searchOpen ? ' active' : ''}`}
      data-tip={`${t('search')} (${platformShortcuts('⌘F')})`}
      onClick={() => (searchOpen ? closeSearch() : openSearch())}
    >
      <span className="rb-big-icon">
        <IconSearch />
      </span>
      <span>{t('search')}</span>
    </button>
  )

  const editTextBtn = (
    <button
      className={`rb-big${editTextMode ? ' active' : ''}`}
      disabled={readOnly}
      data-tip={t('editTextHint')}
      onClick={() => {
        setTextDraft(null)
        setPendingTextInsert(null)
        setDrawTool(null)
        setPendingSign(null)
        setImagePick(null)
        setEditImageMode(false)
        setEditTextMode((v) => !v)
      }}
    >
      <span className="rb-big-icon">
        <IconEditText />
      </span>
      <span>{t('editText')}</span>
    </button>
  )

  const insertTextBtn = (
    <button
      className={`rb-big${pendingTextInsert ? ' active' : ''}`}
      disabled={readOnly}
      data-tip={t('insertTextHint')}
      onClick={() => {
        if (pendingTextInsert) {
          setPendingTextInsert(null)
          return
        }
        setEditTextMode(false)
        setTextDraft(null)
        setDrawTool(null)
        setPendingSign(null)
        setSignatureTarget(null)
        setImagePick(null)
        setPendingStaticFill(null)
        setEditImageMode(false)
        setTextInsertEditId(null)
        setStaticTextPurpose('insert')
        setStaticText('')
        setStaticTextDialog(true)
      }}
    >
      <span className="rb-big-icon">
        <IconFormText />
      </span>
      <span>{t('insertText')}</span>
    </button>
  )

  const activeFormWidget = activeFormIndex >= 0 ? formWidgets[activeFormIndex]! : null
  const formWidgetSigned = (widget: FormWidget): boolean =>
    widget.signed || signedFormWidgetIds.has(widget.id)
  const firstSignatureWidget =
    formWidgets.find((widget) => widget.kind === 'signature' && !formWidgetSigned(widget)) ?? null

  const applyProtection = (result: {
    userPassword: string
    ownerPassword: string
    permissions: PdfPermissions
  }): void => {
    if (!mayChangeProtection(readOnly, diskLock)) {
      showNotice(t('pwOwnerNeeded'))
      setProtectionDlg(false)
      return
    }
    closeSaveFence.changed()
    setEncryption(result)
    setProtectionDirty(true)

    passwordRef.current = result.userPassword
    pendingDiskPasswordRef.current = result.userPassword
    setProtectionDlg(false)
  }

  const removeProtection = (): void => {
    if (!mayChangeProtection(readOnly, diskLock)) {
      showNotice(t('pwOwnerNeeded'))
      setProtectionDlg(false)
      return
    }
    closeSaveFence.changed()
    setEncryption(null)
    setProtectionDirty(true)

    passwordRef.current = undefined
    pendingDiskPasswordRef.current = ''
    setProtectionDlg(false)
  }

  const openSignatureDialog = (target: FormWidget | null) => {
    setEditTextMode(false)
    setTextDraft(null)
    setPendingTextInsert(null)
    setDrawTool(null)
    setImagePick(null)
    setEditImageMode(false)
    setPendingSign(null)
    setSignatureTarget(target)
    if (target) focusFormWidget(target)
    setSignDlg(true)
  }

  const completeForm = () => {
    if (missingRequiredFields.length > 0) {
      showNotice(t('formMissingRequired', { count: missingRequiredFields.length }))
      const firstMissing = formWidgets.find(
        (widget) => widget.fieldName === missingRequiredFields[0]!.name,
      )
      if (firstMissing) focusFormWidget(firstMissing)
      return
    }
    showNotice(t('formCompleteDone'))
    setRibbonTab('home')
  }

  const viewNavGroup = (
    <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgPanes')}>
      <div className="ribbon-group-label">{t('rgPanes')}</div>
      <div className="ribbon-group-items">
        <button
          className={`rb-big${sidebar === 'thumbs' ? ' active' : ''}`}
          onClick={() => setSidebar((v) => (v === 'thumbs' ? null : 'thumbs'))}
        >
          <span className="rb-big-icon">
            <IconThumbs />
          </span>
          <span>{t('thumbs')}</span>
        </button>
        <button
          className={`rb-big${sidebar === 'outline' ? ' active' : ''}`}
          disabled={!outline}
          onClick={() => setSidebar((v) => (v === 'outline' ? null : 'outline'))}
        >
          <span className="rb-big-icon">
            <IconOutline />
          </span>
          <span>{t('outline')}</span>
        </button>
        <button
          className={`rb-big${sidebar === 'comments' ? ' active' : ''}`}
          onClick={() => setSidebar((v) => (v === 'comments' ? null : 'comments'))}
        >
          <span className="rb-big-icon">
            <IconComments />
          </span>
          <span>{t('commentsPanel')}</span>
        </button>
        <button
          className={`rb-big${sidebar === 'compare' ? ' active' : ''}`}
          disabled={status !== 'ready'}
          onClick={() => setSidebar((v) => (v === 'compare' ? null : 'compare'))}
        >
          <span className="rb-big-icon">
            <V2Icon name="compare" size={24} />
          </span>
          <span>{t('compare')}</span>
        </button>
        <button
          className={`rb-big${sidebar === 'reading' ? ' active' : ''}`}
          disabled={status !== 'ready'}
          onClick={() => setSidebar(v => v === 'reading' ? null : 'reading')}>
          <span className="rb-big-icon"><V2Icon name="document" size={24} /></span>
          <span>{t('ocrReviewTitle')}</span>
        </button>
        <button type="button" className={`rb-big${sidebar === 'extraction' ? ' active' : ''}`}
          disabled={status !== 'ready'} onClick={() => setSidebar(v => v === 'extraction' ? null : 'extraction')}>
          <span className="rb-big-icon"><IconEditText /></span>
          <span>{t('extractTitle')}</span>
        </button>
        <button
          className={`rb-big${sidebar === 'attachments' ? ' active' : ''}`}
          disabled={status !== 'ready'}
          onClick={() => setSidebar((v) => (v === 'attachments' ? null : 'attachments'))}
        >
          <span className="rb-big-icon">
            <V2Icon name="paperclip" size={24} />
          </span>
          <span>{t('attachments')}</span>
        </button>
        {searchBtn}
        <button
          className={`rb-big${spread === 2 ? ' active' : ''}`}
          data-tip={spread === 2 ? t('singlePage') : t('twoPage')}
          onClick={() => setSpread((v) => (v === 1 ? 2 : 1))}
        >
          <span className="rb-big-icon">{spread === 2 ? <IconSinglePage /> : <IconSpread />}</span>
          <span>{spread === 2 ? t('singlePage') : t('twoPage')}</span>
        </button>
        <button
          className={`rb-big${nightMode ? ' active' : ''}`}
          data-tip={t('nightMode')}
          onClick={() => setNightMode((v) => !v)}
        >
          <span className="rb-big-icon">
            <IconNight />
          </span>
          <span>{t('nightMode')}</span>
        </button>
      </div>
    </div>
  )

  return (
    <div className="app" inert={redactionCopyInFlight} aria-busy={redactionCopyInFlight}>
      <div className={`ribbon ${collapse.rootClass}`} ref={collapse.rootRef}>
        <div
          className={`ribbon-tabs ${IN_TAB ? '' : IS_MAC ? 'ribbon-tabs-mac' : 'ribbon-tabs-win'}`}
          ref={ribbonBarRef}
          onDoubleClick={collapse.onTabsDoubleClick}
        >
          {!IS_MAC && (
            <div className="file-tab-wrap">
              <button
                ref={fileButtonRef}
                type="button"
                className={`ribbon-tab ribbon-tab-file${fileMenuOpen ? ' open' : ''}`}
                aria-haspopup="menu"
                aria-expanded={fileMenuOpen}
                onClick={() => setFileMenuOpen((v) => !v)}
              >
                {t('ribbonTabFile')}
              </button>
            </div>
          )}
          <button
            className="qa-btn"
            data-tip={`${t('save')} (${platformShortcuts('⌘S')})`}
            aria-label={t('save')}
            disabled={!dirty || saveState === 'saving'}
            onClick={() => void save()}
          >
            <IconSave />
          </button>
          <button
            className="qa-btn"
            data-tip={`${t('undo')} (${platformShortcuts('⌘Z')})`}
            aria-label={`${t('undo')} (${platformShortcuts('⌘Z')})`}
            disabled={undoStack.length === 0 && written.undo === 0}
            onClick={undo}
          >
            <IconUndo />
          </button>
          <button
            className="qa-btn"
            data-tip={`${t('redo')} (${platformShortcuts('⇧⌘Z')})`}
            aria-label={`${t('redo')} (${platformShortcuts('⇧⌘Z')})`}
            disabled={redoStack.length === 0 && written.redo === 0}
            onClick={redo}
          >
            <IconRedo />
          </button>
          <span className="qa-sep" aria-hidden="true" />
          <div className="ribbon-tab-track" role="tablist" aria-label={t('rgTools')}>
            {(readOnly ? RIBBON_TABS : [...RIBBON_TABS, { id: 'fillForm', labelKey: 'ribbonTabFillForm' } as const]).map(({ id, labelKey }) => (
              <button
                key={id}
                type="button"
                role="tab"
                id={`pdf-ribbon-tab-${id}`}
                aria-controls="pdf-ribbon-panel"
                aria-selected={ribbonTab === id}
                className={`ribbon-tab ${collapse.tabClass(ribbonTab === id)}`}
                data-tip={collapse.tabTip(ribbonTab === id)}
                onClick={() => {
                  collapse.onTabPress(ribbonTab === id)
                  setRibbonTab(id)
                }}
              >
                {t(labelKey)}
              </button>
            ))}
          </div>
          <RibbonTabsOverflow hiddenTabs={hiddenTabs} moreLabel={moreLabel} />
          <span className="ribbon-tabs-spacer" />
          {readOnly && <span className="tb-readonly">{t('roEncrypted')}</span>}
          {/* The file on disk is only touched by an explicit save until then. */}
          {saveState === 'saving' ? (
            <span className="tb-save-pending">{t('saving')}</span>
          ) : (
            dirty &&
            saveState !== 'error' && <span className="tb-save-pending">{t('unsaved')}</span>
          )}
          {saveState === 'error' && (
            <span className="tb-save-error" data-tip={saveError}>
              {t('saveFailed')}
            </span>
          )}
          {saveState === 'saved' && <span className="tb-save-ok">{t('savedOk')}</span>}
          {formHasXfa && (
            <span className="tb-form-warning" data-tip={t('formXfaWarning')}>
              XFA
            </span>
          )}
          {/* Compact density toggle, ribbon collapse switch, and Agent pill */}
          <div className="ribbon-mode-cluster">
            <button
              type="button"
              className={`ribbon-agent-btn${!aiCollapsed ? ' active' : ''}`}
              data-testid="agent-toggle"
              data-tip={t('aiOpenAssistant')}
              aria-label={t('aiOpenAssistant')}
              aria-pressed={!aiCollapsed}
              onClick={() => setAiCollapsed((v) => !v)}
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
        </div>
        <AdaptiveRibbonBody tabKey={ribbonTab} moreLabel={moreLabel} id="pdf-ribbon-panel" role="tabpanel" aria-labelledby={`pdf-ribbon-tab-${ribbonTab}`}>
          {ribbonTab === 'home' && (
            <>
              {markupGroup}
              <div className="ribbon-sep" />
              {/* Edit entries lead; Search moved after page/zoom (⌘F is the common path) */}
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgEdit')}>
                <div className="ribbon-group-label">{t('rgEdit')}</div>
                <div className="ribbon-group-items">
                  {editTextBtn}
                  {insertTextBtn}
                </div>
              </div>
              <div className="ribbon-sep" />
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgConvert')}>
                <div className="ribbon-group-label">{t('rgConvert')}</div>
                <div className="ribbon-group-items">
                  <div className="rb-drop-wrap">
                    <button
                      ref={convertButtonRef}
                      className={`rb-big${convertOpen ? ' active' : ''}`}
                      data-tip={t('convertPdfTip')}
                      aria-haspopup="menu"
                      aria-expanded={convertOpen}
                      disabled={convertBusy || exporting !== null}
                      onClick={() => setConvertOpen((v) => !v)}
                    >
                      <span className="rb-big-icon">
                        <IconConvertPdf />
                        <RbCaret />
                      </span>
                      <span>{exporting ? t('exporting') : t('convertPdf')}</span>
                    </button>
                  </div>
                </div>
              </div>
              <div className="ribbon-sep" />
              {pageZoomGroup}
              <div className="ribbon-sep" />
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgTools')}>
                <div className="ribbon-group-label">{t('rgTools')}</div>
                <div className="ribbon-group-items">
                  {searchBtn}
                  <button
                    className="rb-big"
                    data-tip={`${t('print')} (${platformShortcuts('⌘P')})`}
                    disabled={printing}
                    onClick={openPrintDlg}
                  >
                    <span className="rb-big-icon">
                      <IconPrint />
                    </span>
                    <span>{printing ? t('printPreparing') : t('print')}</span>
                  </button>
                  <button
                    className="rb-big"
                    data-tip={t('propsTitle')}
                    onClick={() => setPropsDlg(true)}
                  >
                    <span className="rb-big-icon">
                      <IconProps />
                    </span>
                    <span>{t('props')}</span>
                  </button>
                </div>
              </div>
            </>
          )}
          {ribbonTab === 'annotate' && (
            <>
              {markupGroup}
              <div className="ribbon-sep" />
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgDraw')}>
                <div className="ribbon-group-label">{t('rgDraw')}</div>
                <div className="ribbon-group-items">
                  {DRAW_TOOLS.map(({ tool, icon: DrawIcon, key }) => (
                    <button
                      key={tool}
                      className={`rb-big${drawTool === tool ? ' active' : ''}`}
                      aria-pressed={drawTool === tool}
                      disabled={readOnly}
                      data-tip={t(key)}
                      onClick={() => {
                        setEditTextMode(false)
                        setTextDraft(null)
                        setPendingTextInsert(null)
                        setImagePick(null)
                        setEditImageMode(false)
                        if (tool === 'measure' && drawTool === 'measure') {

                          measureRecalibrateRef.current = true
                          keepMeasureRecalibrateRef.current = true
                        }
                        setDrawTool((v) => (v === tool ? null : tool))
                      }}
                    >
                      <span className="rb-big-icon">
                        <DrawIcon />
                      </span>
                      <span>{t(key)}</span>
                    </button>
                  ))}
                  <button
                    className={`rb-big${drawTool === 'redact' ? ' active' : ''}`}
                    disabled={readOnly}
                    data-tip={t('redactHint')}
                    onClick={() => {
                      setEditTextMode(false)
                      setTextDraft(null)
                      setEditImageMode(false)
                      setDrawTool((tool) => (tool === 'redact' ? null : 'redact'))
                    }}
                  >
                    <span className="rb-big-icon">
                      <IconRect />
                    </span>
                    <span>{t('redact')}</span>
                  </button>
                  {redactions.length > 0 && (
                    <>
                      <button
                        className="rb-big"
                        data-tip={t('redactClear')}
                        onClick={() => setRedactions([])}
                      >
                        <span className="rb-big-icon">
                          <V2Icon name="eraser" size={24} />
                        </span>
                        <span>{t('redactClear')}</span>
                      </button>
                      <button
                        className="rb-big"
                        data-tip={t('redactApply')}
                        onClick={requestRedactionSaveAs}
                      >
                        <span className="rb-big-icon">
                          <V2Icon name="redaction" size={24} />
                        </span>
                        <span>{t('redactApply')}</span>
                      </button>
                    </>
                  )}
                  <button
                    className={`rb-big${pendingSign ? ' active' : ''}`}
                    disabled={readOnly}
                    data-tip={t('signTitle')}
                    onClick={() => {
                      if (pendingSign) setPendingSign(null)
                      else openSignatureDialog(null)
                    }}
                  >
                    <span className="rb-big-icon">
                      <IconSign />
                    </span>
                    <span>{t('sign')}</span>
                  </button>
                  <button
                    className="rb-big"
                    disabled={!protectionEditable || status !== 'ready'}
                    data-tip={t('protectHint')}
                    onClick={() => setProtectionDlg(true)}
                  >
                    <span className="rb-big-icon">
                      <IconProtect />
                    </span>
                    <span>{t('protect')}</span>
                  </button>
                  <div ref={drawColorWrapRef} className="rb-drop-wrap">
                    <button
                      className={`rb-big${colorOpen ? ' active' : ''}`}
                      disabled={readOnly}
                      data-tip={t('drawColor')}
                      aria-haspopup="dialog"
                      aria-expanded={colorOpen}
                      onClick={() => setColorOpen((v) => !v)}
                    >
                      <span className="rb-big-icon">
                        <span className="rb-big-icon-colored">
                          <IconDrawColor />
                          <span
                            className="rb-color-bar"
                            style={{ background: cssRgb(drawColor) }}
                          />
                        </span>
                        <RbCaret />
                      </span>
                      <span>{t('drawColor')}</span>
                    </button>
                    {colorOpen && (
                      <ColorPickerPopover
                        className="rb-drop"
                        value={rgbToHex(drawColor)}
                        onPick={(hex) => setDrawColor(hexToRgb(hex))}
                        onClose={() => setColorOpen(false)}
                      />
                    )}
                  </div>
                </div>
              </div>
            </>
          )}
          {ribbonTab === 'edit' && (
            <>
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgContent')}>
                <div className="ribbon-group-label">{t('rgContent')}</div>
                <div className="ribbon-group-items">
                  {editTextBtn}
                  {insertTextBtn}
                  <button
                    className={`rb-big${imagePick && !pendingStaticFill ? ' active' : ''}`}
                    disabled={readOnly}
                    data-tip={t('insertImageHint')}
                    onClick={() => (imagePick ? setImagePick(null) : pickInsertImage())}
                  >
                    <span className="rb-big-icon">
                      <IconInsertImage />
                    </span>
                    <span>{t('insertImage')}</span>
                  </button>
                  <button
                    className={`rb-big${editImageMode ? ' active' : ''}`}
                    disabled={readOnly}
                    data-tip={t('editImageHint')}
                    onClick={() => {
                      setEditTextMode(false)
                      setTextDraft(null)
                      setDrawTool(null)
                      setPendingSign(null)
                      setImagePick(null)
                      setPendingTextInsert(null)
                      setEditImageMode((v) => !v)
                    }}
                  >
                    <span className="rb-big-icon">
                      <IconEditImage />
                    </span>
                    <span>{t('editImage')}</span>
                  </button>
                  <button
                    className={`rb-big${drawTool === 'link' ? ' active' : ''}`}
                    disabled={readOnly}
                    data-tip={t('editLinkHint')}
                    onClick={() => {
                      setEditTextMode(false)
                      setTextDraft(null)
                      setPendingTextInsert(null)
                      setPendingSign(null)
                      setImagePick(null)
                      setEditImageMode(false)
                      setDrawTool((tool) => (tool === 'link' ? null : 'link'))
                    }}
                  >
                    <span className="rb-big-icon">
                      <IconLink />
                    </span>
                    <span>{t('editLink')}</span>
                  </button>
                </div>
              </div>
              <div className="ribbon-sep" />
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgWatermark')}>
                <div className="ribbon-group-label">{t('rgWatermark')}</div>
                <div className="ribbon-group-items">
                  <button
                    className="rb-big"
                    disabled={readOnly}
                    data-tip={t('stampTitle')}
                    onClick={() => setStampDlg(true)}
                  >
                    <span className="rb-big-icon">
                      <IconWatermark />
                    </span>
                    <span>{t('watermark')}</span>
                  </button>
                </div>
              </div>
            </>
          )}
          {ribbonTab === 'fillForm' && (
            <>
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgFields')}>
                <div className="ribbon-group-label">{t('rgFields')}</div>
                <div className="ribbon-group-items">
                  <button
                    className={`rb-big${pendingStaticFill === 'text' ? ' active' : ''}`}
                    disabled={readOnly}
                    data-tip={t('formAddTextHint')}
                    onClick={() => {
                      setImagePick(null)
                      setPendingTextInsert(null)
                      setStaticTextEditTarget(null)
                      setStaticTextPurpose('form')
                      setStaticText('')
                      setStaticTextDialog(true)
                    }}
                  >
                    <span className="rb-big-icon">
                      <IconFormText />
                    </span>
                    <span>{t('formAddText')}</span>
                  </button>
                  <button
                    className={`rb-big${pendingStaticFill === 'check' ? ' active' : ''}`}
                    disabled={readOnly}
                    data-tip={t('formAddCheckHint')}
                    onClick={() => startStaticFormMark('check')}
                  >
                    <span className="rb-big-icon">
                      <IconFormCheck />
                    </span>
                    <span>{t('formAddCheck')}</span>
                  </button>
                  <button
                    className={`rb-big${pendingStaticFill === 'cross' ? ' active' : ''}`}
                    disabled={readOnly}
                    data-tip={t('formAddCrossHint')}
                    onClick={() => startStaticFormMark('cross')}
                  >
                    <span className="rb-big-icon">
                      <IconFormCross />
                    </span>
                    <span>{t('formAddCross')}</span>
                  </button>
                </div>
              </div>
              <div className="ribbon-sep" />
              {hasFillableForm && (
                <>
                  <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgNavigate')}>
                    <div className="ribbon-group-label">{t('rgNavigate')}</div>
                    <div className="ribbon-group-items">
                      <button
                        className="rb-big"
                        data-tip={t('formPreviousField')}
                        onClick={() => stepFormWidget(-1)}
                      >
                        <span className="rb-big-icon">
                          <IconPreviousField />
                        </span>
                        <span>{t('formPreviousField')}</span>
                      </button>
                      <button
                        className="rb-big"
                        data-tip={t('formNextField')}
                        onClick={() => stepFormWidget(1)}
                      >
                        <span className="rb-big-icon">
                          <IconNextField />
                        </span>
                        <span>{t('formNextField')}</span>
                      </button>
                      <span className="form-ribbon-progress">
                        {t('formFieldProgress', {
                          current: activeFormIndex >= 0 ? activeFormIndex + 1 : 0,
                          total: formWidgets.length,
                        })}
                      </span>
                    </div>
                  </div>
                  <div className="ribbon-sep" />
                </>
              )}
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgSign')}>
                <div className="ribbon-group-label">{t('rgSign')}</div>
                <div className="ribbon-group-items">
                  <button
                    className="rb-big"
                    disabled={readOnly}
                    data-tip={t('signTitle')}
                    onClick={() =>
                      openSignatureDialog(
                        activeFormWidget?.kind === 'signature' &&
                          !formWidgetSigned(activeFormWidget)
                          ? activeFormWidget
                          : firstSignatureWidget,
                      )
                    }
                  >
                    <span className="rb-big-icon">
                      <IconSign />
                    </span>
                    <span>{t('sign')}</span>
                  </button>
                  <button
                    className={`rb-big${imagePick && !pendingStaticFill ? ' active' : ''}`}
                    disabled={readOnly}
                    data-tip={t('insertImageHint')}
                    onClick={() => (imagePick ? setImagePick(null) : pickInsertImage())}
                  >
                    <span className="rb-big-icon">
                      <IconInsertImage />
                    </span>
                    <span>{t('insertImage')}</span>
                  </button>
                </div>
              </div>
              <div className="ribbon-sep" />
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgFinish')}>
                <div className="ribbon-group-label">{t('rgFinish')}</div>
                <div className="ribbon-group-items">
                  <button className="rb-big" onClick={completeForm}>
                    <span className="rb-big-icon">
                      <IconCompleteForm />
                    </span>
                    <span>{t('formComplete')}</span>
                  </button>
                </div>
              </div>
            </>
          )}
          {ribbonTab === 'page' && (
            <>
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgPages')}>
                <div className="ribbon-group-label">{t('rgPages')}</div>
                <div className="ribbon-group-items">
                  <button
                    className="rb-big"
                    disabled={curOrigIdx < 0 || readOnly}
                    onClick={() => rotatePage(curOrigIdx, -90)}
                  >
                    <span className="rb-big-icon">
                      <IconRotateL />
                    </span>
                    <span>{t('rotateLeft')}</span>
                  </button>
                  <button
                    className="rb-big"
                    disabled={curOrigIdx < 0 || readOnly}
                    onClick={() => rotatePage(curOrigIdx, 90)}
                  >
                    <span className="rb-big-icon">
                      <IconRotateR />
                    </span>
                    <span>{t('rotateRight')}</span>
                  </button>
                  <button
                    className="rb-big"
                    disabled={pageCount === 0 || readOnly}
                    onClick={() => rotateAllPages(90)}
                  >
                    <span className="rb-big-icon">
                      <IconRotateAll />
                    </span>
                    <span>{t('rotateAllPages')}</span>
                  </button>
                </div>
              </div>
              <div className="ribbon-sep" />
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgOrganize')}>
                <div className="ribbon-group-label">{t('rgOrganize')}</div>
                <div className="ribbon-group-items">
                  <button
                    className="rb-big"
                    disabled={curOrigIdx < 0 || pageCount <= 1 || readOnly}
                    onClick={() => deletePage(curOrigIdx)}
                  >
                    <span className="rb-big-icon">
                      <IconDeletePage />
                    </span>
                    <span>{t('deletePage')}</span>
                  </button>
                  <button
                    className="rb-big"
                    disabled={curOrigIdx < 0 || readOnly}
                    onClick={openExtractDlg}
                  >
                    <span className="rb-big-icon">
                      <IconExtract />
                    </span>
                    <span>{t('extractPage')}</span>
                  </button>
                  <button
                    className="rb-big"
                    disabled={readOnly}
                    onClick={() => void insertPdf(curOrigIdx)}
                  >
                    <span className="rb-big-icon">
                      <IconInsertPdf />
                    </span>
                    <span>{t('insertPdf')}</span>
                  </button>
                  <button
                    className="rb-big"
                    disabled={status !== 'ready' || readOnly}
                    data-tip={t('reduceHint')}
                    onClick={() => void reduceFileSize()}
                  >
                    <span className="rb-big-icon">
                      <V2Icon name="compress" size={24} />
                    </span>
                    <span>{t('reduce')}</span>
                  </button>
                  <button
                    className="rb-big"
                    disabled={readOnly}
                    onClick={() => insertBlankPage(curOrigIdx)}
                  >
                    <span className="rb-big-icon">
                      <IconInsertBlank />
                    </span>
                    <span>{t('insertBlankPage')}</span>
                  </button>
                  <button
                    className="rb-big"
                    disabled={curOrigIdx < 0 || readOnly}
                    onClick={openReplaceDlg}
                  >
                    <span className="rb-big-icon">
                      <IconReplacePages />
                    </span>
                    <span>{t('replacePages')}</span>
                  </button>
                </div>
              </div>
              <div className="ribbon-sep" />
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgLayout')}>
                <div className="ribbon-group-label">{t('rgLayout')}</div>
                <div className="ribbon-group-items">
                  <button
                    className="rb-big"
                    disabled={curOrigIdx < 0 || readOnly}
                    onClick={() => void openPageCrop(curOrigIdx)}
                  >
                    <span className="rb-big-icon">
                      <IconCropPages />
                    </span>
                    <span>{t('cropPages')}</span>
                  </button>
                  <button
                    className="rb-big"
                    disabled={pageCount === 0 || readOnly}
                    onClick={() => setPageSizeDlg(true)}
                  >
                    <span className="rb-big-icon">
                      <IconPageSize />
                    </span>
                    <span>{t('pageSize')}</span>
                  </button>
                </div>
              </div>
              <div className="ribbon-sep" />
              <div className="ribbon-group" data-ribbon-group="" role="group" aria-label={t('rgSplitMerge')}>
                <div className="ribbon-group-label">{t('rgSplitMerge')}</div>
                <div className="ribbon-group-items">
                  <button
                    className="rb-big"
                    disabled={pageCount <= 1 || readOnly}
                    onClick={reversePages}
                  >
                    <span className="rb-big-icon">
                      <IconReverse />
                    </span>
                    <span>{t('reversePages')}</span>
                  </button>
                  <button
                    className="rb-big"
                    disabled={pageCount <= 1 || readOnly}
                    onClick={openSplitDlg}
                  >
                    <span className="rb-big-icon">
                      <IconSplitPdf />
                    </span>
                    <span>{t('splitPdf')}</span>
                  </button>
                  <button className="rb-big" disabled={readOnly} onClick={() => void mergePdf()}>
                    <span className="rb-big-icon">
                      <IconMergePdf />
                    </span>
                    <span>{t('mergePdf')}</span>
                  </button>
                  <button
                    className="rb-big"
                    disabled={pageCount <= 1 || readOnly}
                    onClick={openMergePagesDlg}
                  >
                    <span className="rb-big-icon">
                      <IconMergePages />
                    </span>
                    <span>{t('mergePages')}</span>
                  </button>
                  <button
                    className="rb-big"
                    disabled={pageCount === 0 || readOnly}
                    onClick={() => setSplitPagesDlg(true)}
                  >
                    <span className="rb-big-icon">
                      <IconSplitPages />
                    </span>
                    <span>{t('splitPages')}</span>
                  </button>
                </div>
              </div>
            </>
          )}
          {ribbonTab === 'view' && (
            <>
              {viewNavGroup}
              <div className="ribbon-sep" />
              {pageZoomGroup}
            </>
          )}
        </AdaptiveRibbonBody>
      </div>
      <input
        ref={imageFileRef}
        type="file"
        accept="image/png,image/jpeg,image/webp,image/gif,image/bmp"
        hidden
        onChange={(e) => {
          const f = e.target.files?.[0]
          e.target.value = ''
          if (f) void onImageFilePicked(f)
        }}
      />
      <div className="app-main">
        {/* dock wrapper animates the width between panel and rail (docs-style 180ms ease);
              the panel stays mounted while collapsed so the chat history survives */}
        <div ref={aiDockRef} className={`ai-dock${aiCollapsed ? ' collapsed ai-dock-off' : ''}`}>
          <AiPanel
            open={!aiCollapsed}
            hideRail
            api={aiApi}
            filePath={filePath}
            selectionQuote={selectionQuote}
            onCollapse={() => setAiCollapsed(true)}
            onActiveRunChange={(running) => { agentRunActiveRef.current = running }}
            onRunDone={() => void autoSaveAfterAiRun()}
            onClearSelection={clearAiSelection}
          />
        </div>
        <div className="app-content">
          <div className="pdf-body">
            <PdfStreamOverlay />
            {/* Non-interactive ambient depth focus layer shown softly while busy */}
            <div
              className={`as-depth-focus${compareBusy || convertBusy || redactionCopyInFlight ? ' is-active' : ''}`}
              aria-hidden="true"
            />
            {sidebar === 'outline' && outline && (
              <div className="pdf-thumbs pdf-outline-pane" style={{ width: sidebarW }}>
                <div className="pdf-outline-header">
                  <span>{t('outline')}</span>
                  {!outlineGenerated && (
                    <button
                      type="button"
                      className="rb-icon"
                      aria-label={t('outlineEdit')}
                      data-tip={t('outlineEdit')}
                      disabled={status !== 'ready' || readOnly}
                      onClick={() =>
                        pendingOutline?.editing ? finishBookmarkEdit() : startBookmarkEdit()
                      }
                    >
                      <V2Icon name={pendingOutline?.editing ? 'check' : 'pencil'} size={14} />
                    </button>
                  )}
                  <button
                    type="button"
                    className="rb-icon"
                    aria-label={t('aiCollapsePanel')}
                    data-tip={t('aiCollapsePanel')}
                    onClick={() => setSidebar(null)}
                  >
                    <V2Icon name="close" size={14} />
                  </button>
                </div>
                <OutlinePanel
                  outline={outline}
                  note={outlineGenerated ? t('outlineGenerated') : undefined}
                  label={t('outline')}
                  emptyLabel={t('searchNoResults')}
                  onGoToDest={(dest) => void goToDest(dest)}
                  pending={pendingOutline?.tree ?? null}
                  editing={pendingOutline?.editing ?? false}
                  labels={{
                    add: t('outlineAdd'),
                    rename: t('outlineRename'),
                    delete: t('outlineDelete'),
                  }}
                  onGoToPage={(pageIndex) => scrollToPage(visList.indexOf(pageIndex) + 1)}
                  onAdd={addBookmarkForCurrentPage}
                  onRename={renameBookmarkAt}
                  onDelete={deleteBookmarkAt}
                />
              </div>
            )}
            {sidebar === 'comments' && (
              <div className="pdf-thumbs pdf-outline-pane" style={{ width: sidebarW }}>
                <div className="pdf-outline-header">
                  <span>{t('commentsPanel')}</span>
                  <button
                    type="button"
                    className="rb-icon"
                    aria-label={t('aiCollapsePanel')}
                    data-tip={t('aiCollapsePanel')}
                    onClick={() => setSidebar(null)}
                  >
                    <V2Icon name="close" size={14} />
                  </button>
                </div>
                <CommentsPanel
                  t={t}
                  entries={commentEntries ?? []}
                  loading={commentsLoading || commentEntries === null}
                  onOpen={(e) => {
                    scrollToPage(visList.indexOf(e.origIdx) + 1)
                    setNoteDraft(dismissEmptyNoteDraft)
                    setActiveNote({ origIdx: e.origIdx, rootKey: e.root.key })
                  }}
                />
              </div>
            )}
            {sidebar === 'compare' && (
              <div
                className="pdf-thumbs pdf-outline-pane pdf-compare-pane"
                style={{ width: Math.max(sidebarW, 272) }}
              >
                <div className="pdf-outline-header">
                  <span>{t('compare')}</span>
                  <button
                    type="button"
                    className="rb-icon"
                    aria-label={t('aiCollapsePanel')}
                    data-tip={t('aiCollapsePanel')}
                    onClick={() => setSidebar(null)}
                  >
                    <V2Icon name="close" size={14} />
                  </button>
                </div>
                <ComparePanel
                  t={t}
                  result={compareResult}
                  otherName={compareName}
                  swapped={compareSwapped}
                  onExport={() => void exportCompareReport()}
                  isReviewed={page => reviewedPages.has(comparedPageKey(page))}
                  toggleReviewed={page => setReviewedPages(previous => {
                    const next = new Set(previous), key = comparedPageKey(page)
                    if (next.has(key)) next.delete(key)
                    else next.add(key)
                    return next
                  })}
                  busy={compareBusy}
                  onPick={() => void runCompare()}
                  onSwap={() => {
                    const swapped = !compareSwapped
                    setCompareSwapped(swapped)
                    const sides = compareSidesRef.current
                    setCompareResult(sides ? compareSides(sides.mine, sides.theirs, swapped) : null)
                  }}
                  onGoToPage={(pageNo) => scrollToPage(pageNo)}
                />
              </div>
            )}
            {sidebar === 'reading' && (
              <PdfReadingReview key={JSON.stringify([filePath, reviewSha, readingPage])} t={t} page={currentPage}
                extracted={originalReading} confirmed={activeReview?.data.pages[readingPage + 1]}
                stale={reviewBinding?.data.status === 'stale' || (reviewBinding !== null && !activeReview)}
                partial={originalReadingReady && !originalReading.trim() && (!ocrRun || ocrRun.stop !== null)}
                disabled={!activeReview || !doc || readingPage < 0 || readingPage >= doc.numPages}
                close={() => setSidebar(null)}
                save={text => doc && readingPage >= 0 && readingPage < doc.numPages ? saveReadingReview({ page: readingPage + 1, text }) : Promise.resolve(false)} />
            )}
            {doc && <PdfExtraction key={JSON.stringify([filePath, reviewSha])} t={t} doc={doc} source={fileName} path={filePath} sha={reviewSha}
              active={sidebar === 'extraction'} enabled={extractionEnabled} armed={extractionArmed}
              reviewed={activeReview?.data.regions} stale={activeReview?.data.status === 'stale'}
              saveRegion={activeReview ? (id, region) => saveReadingReview({ id, region }) : undefined}
              geometry={pageGeom} ocrPages={ocrPages} start={pick => setExtractionPicker({ doc, pick })}
              cancel={() => setExtractionPicker(null)} locate={locateExtraction} close={() => setSidebar(null)} notify={showNotice} />}
            {sidebar === 'attachments' && (
              <div className="pdf-thumbs pdf-outline-pane" style={{ width: sidebarW }}>
                <div className="pdf-outline-header">
                  <span>{t('attachments')}</span>
                  <button
                    type="button"
                    className="rb-icon"
                    aria-label={t('aiCollapsePanel')}
                    data-tip={t('aiCollapsePanel')}
                    onClick={() => setSidebar(null)}
                  >
                    <V2Icon name="close" size={14} />
                  </button>
                </div>
                <AttachmentsPanel
                  t={t}
                  rows={attachmentRows()}
                  onAdd={() => void addAttachment()}
                  onExport={(row) => void exportAttachment(row)}
                  onToggleRemove={toggleAttachmentRemove}
                />
              </div>
            )}
            {sidebar === 'thumbs' && (
              <div
                ref={thumbsRef}
                className="pdf-thumbs"
                style={{ width: sidebarW }}
                onContextMenu={(e) => {

                  const target = e.target as HTMLElement
                  if (
                    readOnly ||
                    (target !== e.currentTarget && !target.classList.contains('pdf-thumb'))
                  )
                    return
                  e.preventDefault()

                  let above = -1
                  for (const el of e.currentTarget.querySelectorAll<HTMLElement>('.pdf-thumb')) {
                    if (el.getBoundingClientRect().top < e.clientY) above = Number(el.dataset.idx)
                  }
                  setThumbMenu({
                    x: e.clientX,
                    y: e.clientY,
                    origIdx: null,
                    afterOrigIdx: visList[above] ?? null,
                  })
                }}
              >
                {visList.map((origIdx, v) => {
                  const size = dispSize(origIdx)
                  return (
                    <div
                      key={origIdx}
                      ref={setThumbRef(v)}
                      data-idx={v}
                      tabIndex={-1}
                      className={`pdf-thumb${currentPage === v + 1 ? ' pdf-thumb-active' : ''}${
                        dragOver === v && dragFrom !== null && dragFrom !== v
                          ? ' pdf-thumb-dropbefore'
                          : ''
                      }`}
                      draggable={!readOnly}
                      onDragStart={(e) => {
                        e.dataTransfer.effectAllowed = 'move'
                        setDragFrom(v)
                      }}
                      onDragOver={(e) => {
                        if (dragFrom === null) return
                        e.preventDefault()
                        e.dataTransfer.dropEffect = 'move'
                        setDragOver(v)
                      }}
                      onDragLeave={() => setDragOver((o) => (o === v ? null : o))}
                      onDrop={(e) => {

                        if (dragFrom === null) return
                        e.preventDefault()
                        movePage(dragFrom, v)
                        setDragFrom(null)
                        setDragOver(null)
                      }}
                      onDragEnd={() => {
                        setDragFrom(null)
                        setDragOver(null)
                      }}
                      onClick={() => scrollToPage(v + 1)}
                      onContextMenu={(e) => {
                        if (e.target === e.currentTarget) return
                        e.preventDefault()
                        setThumbMenu({
                          x: e.clientX,
                          y: e.clientY,
                          origIdx,
                        })
                      }}
                    >
                      <div
                        className="pdf-thumb-box"
                        style={{ aspectRatio: `${size.width} / ${size.height}` }}
                      >
                        {!isBlankPage(origIdx) && (
                          <PdfThumb
                            doc={doc}
                            pageNo={origIdx + 1}
                            rotationDelta={rotDelta(origIdx)}
                            visible={visibleThumbs.has(v)}
                            rasterW={thumbRasterW}
                          />
                        )}
                        {/* Pending erase ops patch the thumb too, so it tracks the canvas */}
                        {livePreview.has(origIdx) &&
                          (() => {
                            const lp = livePreview.get(origIdx)!
                            return (
                              <img
                                className="pdf-thumb-livepreview"
                                src={`data:image/png;base64,${lp.png}`}
                                alt=""
                                style={{
                                  left: `${(lp.clip.x / size.width) * 100}%`,
                                  top: `${(lp.clip.y / size.height) * 100}%`,
                                  width: `${(lp.clip.width / size.width) * 100}%`,
                                  height: `${(lp.clip.height / size.height) * 100}%`,
                                }}
                              />
                            )
                          })()}
                        {/* Pending edits mirror (markups/drawings/text/images/stamps) */}
                        {visibleThumbs.has(v) &&
                          (() => {
                            const mk = markups.filter((m) => m.pageIndex === origIdx)
                            const dw = drawings.filter((d) => d.input.pageIndex === origIdx)
                            const tes = textEdits.filter((te) => te.input.pageIndex === origIdx)
                            const tis = textInserts.filter((ti) => ti.input.pageIndex === origIdx)
                            const ies = imageEdits.filter((ie) => ie.input.pageIndex === origIdx)
                            const sts = stampPreview.get(origIdx) ?? []
                            if (
                              !mk.length &&
                              !dw.length &&
                              !tes.length &&
                              !tis.length &&
                              !ies.length &&
                              !sts.length
                            )
                              return null
                            return (
                              <ThumbPendingOverlay
                                geom={pageGeom(origIdx)}
                                k={thumbRasterW / size.width}
                                markups={mk}
                                drawings={dw}
                                textEdits={tes}
                                erasedText={livePreview.get(origIdx)?.erased}
                                textInserts={tis}
                                imageEdits={ies}
                                stamps={sts}
                              />
                            )
                          })()}
                      </div>
                      <span className="pdf-thumb-no">{v + 1}</span>
                    </div>
                  )
                })}
              </div>
            )}
            {(sidebar === 'thumbs' ||
              (sidebar === 'outline' && !!outline) ||
              sidebar === 'comments' ||
              sidebar === 'compare' ||
              sidebar === 'attachments') && (
              <div className="pdf-side-resizer" onPointerDown={startSidebarResize} />
            )}
            <div
              ref={scrollRef}
              className={`pdf-scroll${drawTool ? ' pdf-drawing' : ''}${nightMode ? ' pdf-night' : ''}`}
              onScroll={() => {
                handleScroll()
                setSelPopup(null)
                setBodyMenu(null)
                setSelected(null)
                clearLineHover()
                clearBlockHover()
              }}
              onMouseDownCapture={(e) => {
                highlightDrag.current = highlightArmed && canStartHighlight(e.target, e.button)
                if (e.button === 2 && bodyRangeForMenu(e)) e.preventDefault()
              }}
              onContextMenu={(e) => {
                const range = bodyRangeForMenu(e)
                if (!doc || !range) return
                e.preventDefault()
                setSelPopup(null)
                setBodyMenu({ x: e.clientX, y: e.clientY, range: range.cloneRange(), doc,
                  focusGeometryDigest: pdfFocusGeometryDigest() })
              }}
              onMouseUp={drawTool ? undefined : handleMouseUp}
              onClick={(e) => {

                if (
                  !(e.target as Element).closest?.(
                    '.pdf-draw-shape, .pdf-note-pin, .pdf-stamp-preview, .pdf-textedit-preview, .pdf-textinsert-preview, .pdf-textedit-input, .pdf-imgedit-layer, .pdf-imgedit-under, .pdf-del-popup',
                  )
                )
                  setSelected(null)
                if (!(e.target as Element).closest?.('.pdf-note-pin, .pdf-note-margin')) {
                  setActiveNote(null)

                  if (drawTool !== 'note' || !(e.target as Element).closest?.('.pdf-draw-layer'))
                    setNoteDraft(dismissEmptyNoteDraft)
                }
              }}
            >
              {rows.map((row, r) => {
                const rowVisible = visibleRows.has(r)

                const rowWidths = row.map((i) => Math.floor(dispSize(i).width * scale))
                const rowW = rowWidths.reduce((a, b) => a + b, 0) + PAGE_GAP * (row.length - 1)
                const pageOffset = (i: number) =>
                  rowWidths.slice(0, i).reduce((a, b) => a + b, 0) + PAGE_GAP * i
                const pinAnchor = (
                  pageIdxInRow: number,
                  geom: PageGeom,
                  at: [number, number],
                  appearanceRect?: SavedNotePin['appearanceRect'],
                ): [number, number] => {
                  const box = notePinBox(geom, scale, at, appearanceRect)
                  return [
                    pageOffset(pageIdxInRow) + box.left + box.width / 2 - (rowW + PAGE_GAP),
                    box.top + box.height / 2,
                  ]
                }
                const marginThreads: NoteMarginThread[] =
                  noteMarginOn && rowVisible
                    ? row.flatMap((origIdx, i) =>
                        noteThreadsOn(origIdx).map((root) => {
                          const [pinX, pinY] = pinAnchor(
                            i, pageGeom(origIdx), root.at, root.saved?.hasAppearance ? root.saved.rect : undefined,
                          )
                          return { origIdx, root, pinX, pinY }
                        }),
                      )
                    : []
                const draftIdxInRow = noteDraft ? row.indexOf(noteDraft.origIdx) : -1
                const marginDraft: NoteMarginDraft | null =
                  noteDraft && draftIdxInRow >= 0
                    ? (() => {
                        const [pinX, pinY] = pinAnchor(
                          draftIdxInRow,
                          pageGeom(noteDraft.origIdx),
                          noteDraft.at,
                        )
                        return {

                          placementKey: `${noteDraft.origIdx}:${noteDraft.at[0]}:${noteDraft.at[1]}`,
                          text: noteDraft.text ?? '',
                          origIdx: noteDraft.origIdx,
                          pinX,
                          pinY,
                          color: drawColor,
                        }
                      })()
                    : null
                return (
                  <div key={r} ref={setRowRef(r)} data-idx={r} className="pdf-row">
                    {row.map((origIdx) => {
                      const size = dispSize(origIdx)
                      const geom = pageGeom(origIdx)
                      return (
                        <div
                          key={origIdx}
                          data-page={origIdx}
                          className={`pdf-page${editTextMode && !readOnly ? ' pdf-editing-text' : ''}${
                            pendingTextInsert ? ' pdf-inserting-text' : ''
                          }`}
                          style={
                            {
                              width: Math.floor(size.width * scale),
                              height: Math.floor(size.height * scale),
                              '--scale-factor': scale,
                            } as CSSProperties
                          }
                          onClick={(e) => {
                            if (Date.now() - blockDragReleaseAt.current < 400) return
                            if (pendingTextInsert && !readOnly) {
                              const pageBox = e.currentTarget.getBoundingClientRect()
                              placeTextInsert(
                                origIdx,
                                (e.clientX - pageBox.left) / scale,
                                (e.clientY - pageBox.top) / scale,
                              )
                            } else if (editTextMode && !readOnly) startTextEdit(origIdx, e)
                            else handlePageClick(origIdx, e)
                          }}
                          onMouseMove={(e) => {
                            if (pendingTextInsert && !readOnly) {
                              const pageBox = e.currentTarget.getBoundingClientRect()
                              setTextInsertPointer({
                                pageIndex: origIdx,
                                x: (e.clientX - pageBox.left) / scale,
                                y: (e.clientY - pageBox.top) / scale,
                              })
                            } else if (editTextMode && !readOnly) {

                              updateLineHover(origIdx, e)
                            }
                          }}
                          onMouseLeave={() => {
                            setTextInsertPointer((pointer) =>
                              pointer?.pageIndex === origIdx ? null : pointer,
                            )
                            if (editTextMode && !readOnly) {
                              clearLineHover()
                              clearBlockHover()
                            }
                          }}
                        >
                          {!isBlankPage(origIdx) &&
                            (failedPages.has(origIdx + 1) ? (
                              <div className="pdf-page-broken">
                                <span>{t('loadError')}</span>
                                <span>#{origIdx + 1}</span>
                              </div>
                            ) : (
                              <PdfPage
                                doc={doc}
                                pageNo={origIdx + 1}
                                scale={scale}
                                rotationDelta={rotDelta(origIdx)}
                                visible={rowVisible}
                                onRenderState={pageRenderState}
                              />
                            ))}
                          {extractionEnabled && sidebar === 'extraction' && extractionMark?.doc === doc &&
                            extractionMark.region.pageIndex === origIdx && <ExtractionMark geom={geom} region={extractionMark.region} scale={scale} />}
                          {extractionArmed && !isBlankPage(origIdx) && !failedPages.has(origIdx + 1) &&
                            <ExtractionSelection t={t} geom={geom} pageIndex={origIdx} pick={region => {
                              setExtractionPicker(null)
                              locateExtraction(region)
                              extractionPicker.pick(region)
                            }} />}
                          {livePreview.has(origIdx) &&
                            (() => {
                              const lp = livePreview.get(origIdx)!
                              return (
                                <img
                                  className="pdf-page-livepreview"
                                  src={`data:image/png;base64,${lp.png}`}
                                  alt=""
                                  style={{
                                    left: lp.clip.x * scale,
                                    top: lp.clip.y * scale,
                                    width: lp.clip.width * scale,
                                    height: lp.clip.height * scale,
                                  }}
                                />
                              )
                            })()}
                          {pendingSign && (
                            <SignDropOverlay
                              sig={pendingSign}
                              dispW={geomDispSize(geom).width}
                              dispH={geomDispSize(geom).height}
                              scale={scale}
                              color={drawColor}
                              title={t('signHint')}
                              onPlace={(vx, vy) => placeSignature(origIdx, vx, vy)}
                            />
                          )}
                          {imagePick && (
                            <SignDropOverlay
                              sig={imagePick}
                              dispW={geomDispSize(geom).width}
                              dispH={geomDispSize(geom).height}
                              scale={scale}
                              color={drawColor}
                              title={
                                pendingStaticFill ? t('formPlaceStaticHint') : t('imagePlaceHint')
                              }
                              onPlace={(vx, vy) => placeImage(origIdx, vx, vy)}
                              placeK={pendingStaticFill ? staticFormFillPlaceK : imagePlaceK}
                            />
                          )}
                          {/* Paragraph boxes (WPS-style): every text block outlined while
                            edit-text mode is on; hovered one highlighted, all dimmed
                            while the floating editor is open. The hovered block grows
                            border grips — dragging them moves the whole block. */}
                          {editTextMode &&
                            !readOnly &&
                            rowVisible &&
                            (pageBlocks.get(origIdx) ?? []).map((b, i) => {
                              const drawRect = blockDrawRect(origIdx, b)
                              const box = pdfRectToCss(geom, drawRect, scale)
                              const hovered =
                                blockHover?.origIdx === origIdx && blockHover.idx === i
                              const dragging = blockDrag?.origIdx === origIdx && blockDrag.idx === i
                              const dragCss: CSSProperties = dragging
                                ? {
                                    transform: `translate(${blockDrag.to[0] - blockDrag.from[0]}px, ${
                                      blockDrag.to[1] - blockDrag.from[1]
                                    }px)`,
                                  }
                                : {}
                              const grip = {
                                onPointerDown: (e: React.PointerEvent<HTMLDivElement>) => {
                                  if (e.button !== 0) return
                                  e.preventDefault()
                                  e.stopPropagation()
                                  e.currentTarget.setPointerCapture(e.pointerId)
                                  setBlockDrag({
                                    origIdx,
                                    idx: i,
                                    from: [e.clientX, e.clientY],
                                    to: [e.clientX, e.clientY],
                                  })
                                },
                                onPointerMove: (e: React.PointerEvent<HTMLDivElement>) => {
                                  setBlockDrag((cur) =>
                                    cur ? { ...cur, to: [e.clientX, e.clientY] } : cur,
                                  )
                                },
                                onPointerUp: (e: React.PointerEvent<HTMLDivElement>) => {
                                  blockDragReleaseAt.current = Date.now()
                                  const dr = blockDrag
                                  setBlockDrag(null)
                                  if (!dr) return
                                  const dxPx = e.clientX - dr.from[0]
                                  const dyPx = e.clientY - dr.from[1]
                                  if (Math.hypot(dxPx, dyPx) < 3) return
                                  const [ax, ay] = viewToPdf(geom, 0, 0)
                                  const [bx, by] = viewToPdf(geom, dxPx / scale, dyPx / scale)
                                  commitBlockMove(origIdx, b, [bx - ax, by - ay])
                                },
                                onPointerCancel: () => setBlockDrag(null),
                              }
                              return (
                                <Fragment key={i}>
                                  <div
                                    className={`pdf-textblock-box${hovered ? ' is-hover' : ''}${
                                      textDraft ? ' is-faded' : ''
                                    }`}
                                    style={{ ...box, ...dragCss }}
                                  />
                                  {(hovered || dragging) && !textDraft && (
                                    <div
                                      className="pdf-textblock-frame"
                                      style={{ ...box, ...dragCss }}
                                      data-tip={t('textBlockMoveHint')}
                                    >
                                      <div className="pdf-textblock-grip grip-t" {...grip} />
                                      <div className="pdf-textblock-grip grip-b" {...grip} />
                                      <div className="pdf-textblock-grip grip-l" {...grip} />
                                      <div className="pdf-textblock-grip grip-r" {...grip} />
                                    </div>
                                  )}
                                  {dragging &&
                                    (() => {

                                      const claims = blockClaimEdits(origIdx, b)
                                      const rows = b.lines
                                        .map((l, j) => [l, j] as const)
                                        .filter(
                                          ([l]) =>
                                            !claims.some(
                                              (te) =>
                                                overlapOfSmaller(te.input.rect, l.rect) >= 0.5,
                                            ),
                                        )
                                      if (rows.length === 0) return null
                                      return (
                                        <div
                                          className="pdf-textblock-ghost"
                                          style={{ ...box, ...dragCss }}
                                        >
                                          {rows.map(([l, j]) => {
                                            const lb = pdfRectToCss(
                                              geom,
                                              shiftRect(l.rect, [
                                                drawRect[0] - b.rect[0],
                                                drawRect[1] - b.rect[1],
                                              ]),
                                              scale,
                                            )
                                            const gf = l.font ? docFonts.get(l.font) : undefined
                                            return (
                                              <div
                                                key={j}
                                                className="pdf-textblock-ghost-line"
                                                style={{
                                                  left: lb.left - box.left,
                                                  top: lb.top - box.top,
                                                  height: lb.height,
                                                  fontSize: l.fontSize * scale * 0.92,
                                                  ...(gf ? { fontFamily: gf.css } : {}),
                                                  ...(gf?.weight ? { fontWeight: gf.weight } : {}),
                                                  ...(gf?.italic
                                                    ? { fontStyle: 'italic' as const }
                                                    : {}),
                                                }}
                                              >
                                                {l.text}
                                              </div>
                                            )
                                          })}
                                        </div>
                                      )
                                    })()}
                                </Fragment>
                              )
                            })}
                          {editTextMode && !readOnly && lineHover?.origIdx === origIdx && (
                            <div className="pdf-textline-hover" style={lineHover.box} />
                          )}
                          {rowVisible && (
                            <>
                              {pendingTextInsert && textInsertPointer?.pageIndex === origIdx && (
                                <div
                                  className="pdf-textinsert-placement-preview"
                                  style={{
                                    left: textInsertPointer.x * scale,
                                    top: (textInsertPointer.y - pendingTextInsert.fontSize) * scale,
                                    fontSize: pendingTextInsert.fontSize * scale * 0.92,
                                    lineHeight: pendingTextInsert.lineLeading
                                      ? `${pendingTextInsert.lineLeading * scale}px`
                                      : 1.2,
                                    color: `rgb(${pendingTextInsert.color.join(', ')})`,
                                    whiteSpace: 'pre',
                                    transform:
                                      pendingTextInsert.align === 'center'
                                        ? 'translateX(-50%)'
                                        : pendingTextInsert.align === 'right'
                                          ? 'translateX(-100%)'
                                          : undefined,
                                    textAlign: pendingTextInsert.align ?? 'left',
                                  }}
                                >
                                  {pendingTextInsert.text}
                                </div>
                              )}
                              {textInserts
                                .filter((insert) => insert.input.pageIndex === origIdx)
                                .map((insert) => {
                                  const style = textInsertPreviewStyle(insert, geom, scale)
                                  if (insertDrag?.id === insert.id) {

                                    style.transform = `translate(${insertDrag.to[0] - insertDrag.from[0]}px, ${
                                      insertDrag.to[1] - insertDrag.from[1]
                                    }px)${style.transform ? ` ${style.transform}` : ''}`
                                  }
                                  return (
                                    <div
                                      key={insert.id}
                                      className={`pdf-textinsert-preview${
                                        selected?.kind === 'textInsert' && selected.id === insert.id
                                          ? ' is-selected'
                                          : ''
                                      }`}
                                      style={style}
                                      onPointerDown={(e) => {
                                        if (e.button !== 0) return
                                        e.preventDefault()
                                        e.stopPropagation()
                                        e.currentTarget.setPointerCapture(e.pointerId)
                                        setInsertDrag({
                                          id: insert.id,
                                          from: [e.clientX, e.clientY],
                                          to: [e.clientX, e.clientY],
                                        })
                                      }}
                                      onPointerMove={(e) => {
                                        setInsertDrag((cur) =>
                                          cur && cur.id === insert.id
                                            ? { ...cur, to: [e.clientX, e.clientY] }
                                            : cur,
                                        )
                                      }}
                                      onPointerUp={(e) => {
                                        const dr = insertDrag
                                        setInsertDrag(null)
                                        if (!dr || dr.id !== insert.id) return
                                        const dxPx = e.clientX - dr.from[0]
                                        const dyPx = e.clientY - dr.from[1]

                                        if (Math.hypot(dxPx, dyPx) < 3) return
                                        blockDragReleaseAt.current = Date.now()
                                        const [ax, ay] = viewToPdf(geom, 0, 0)
                                        const [bx, by] = viewToPdf(geom, dxPx / scale, dyPx / scale)
                                        applyEditOps([
                                          {
                                            op: 'patchTextInsert',
                                            id: insert.id,
                                            input: {
                                              origin: [
                                                insert.input.origin[0] + (bx - ax),
                                                insert.input.origin[1] + (by - ay),
                                              ],
                                            },
                                          },
                                        ])
                                        setSelected(null)
                                      }}
                                      onPointerCancel={() => setInsertDrag(null)}
                                      onClick={(e) => {
                                        e.stopPropagation()

                                        if (Date.now() - blockDragReleaseAt.current < 400) return
                                        setSelected({
                                          kind: 'textInsert',
                                          id: insert.id,
                                          ...popupPos(e.clientX, e.clientY),
                                        })
                                      }}
                                      onDoubleClick={(e) => {
                                        e.stopPropagation()
                                        setSelected(null)
                                        setPendingTextInsert(null)
                                        setTextInsertEditId(insert.id)
                                        setStaticTextPurpose('insert')
                                        setStaticText(insert.input.text)
                                        setStaticTextSize(insert.input.fontSize)
                                        setStaticTextColor(rgb255ToHex(insert.input.color))
                                        setStaticTextAlign(insert.input.align ?? 'left')
                                        setStaticTextDialog(true)
                                      }}
                                    >
                                      {insert.input.text}
                                    </div>
                                  )
                                })}
                              {/* Pending text edits: cover the original run and preview the replacement */}
                              {textEdits
                                .filter((te) => previewsTextEdit(te, origIdx, draftOwnedIds))
                                .map((te) => {
                                  const { style, coverStyle } = textEditPreviewParts(
                                    te,
                                    geom,
                                    scale,
                                    runErased(te),
                                  )

                                  const draggedBlock =
                                    blockDrag && blockDrag.origIdx === origIdx
                                      ? pageBlocks.get(origIdx)?.[blockDrag.idx]
                                      : undefined
                                  if (
                                    blockDrag &&
                                    draggedBlock &&
                                    (blockOwnerEdit(origIdx, draggedBlock)?.id === te.id ||
                                      blockClaimEdits(origIdx, draggedBlock).some(
                                        (c) => c.id === te.id,
                                      ))
                                  ) {
                                    style.transform = `translate(${
                                      blockDrag.to[0] - blockDrag.from[0]
                                    }px, ${blockDrag.to[1] - blockDrag.from[1]}px)`
                                    style.pointerEvents = 'none'

                                    style.zIndex = 6
                                  }
                                  return (
                                    <Fragment key={te.id}>
                                      {coverStyle && (
                                        <div className="pdf-textedit-cover" style={coverStyle} />
                                      )}
                                      <div
                                        className={`pdf-textedit-preview${
                                          selected?.kind === 'textEdit' && selected.id === te.id
                                            ? ' pdf-textedit-selected'
                                            : ''
                                        }`}
                                        style={style}
                                        data-tip={
                                          editTextMode ? t('editTextHint') : t('removeMarkup')
                                        }
                                        onClick={(e) => {
                                          e.stopPropagation()
                                          if (editTextMode && !readOnly) {
                                            draftSelectedRef.current = false

                                            if (isFoldableLineEdit(te.input)) {
                                              const r = te.input.rect
                                              const cx = (r[0] + r[2]) / 2
                                              const cy = (r[1] + r[3]) / 2
                                              const block = pageBlocks
                                                .get(origIdx)
                                                ?.find(
                                                  (b) =>
                                                    b.lines.length > 1 &&
                                                    cx >= b.rect[0] &&
                                                    cx <= b.rect[2] &&
                                                    cy >= b.rect[1] &&
                                                    cy <= b.rect[3],
                                                )
                                              if (
                                                block &&
                                                foldBlockValue(
                                                  origIdx,
                                                  block,
                                                  joinBlockLines(block.lines.map((l) => l.text)),
                                                )
                                              ) {
                                                startBlockEdit(origIdx, block)
                                                return
                                              }
                                            }
                                            const draft = pendingDraft(te)

                                            {
                                              const host = e.currentTarget
                                              const cr = document.caretRangeFromPoint(
                                                e.clientX,
                                                e.clientY,
                                              )
                                              let pre: [number, number] | null = null
                                              if (cr && host.contains(cr.startContainer)) {
                                                let off = 0
                                                const walk = document.createTreeWalker(
                                                  host,
                                                  NodeFilter.SHOW_TEXT,
                                                )
                                                for (
                                                  let n = walk.nextNode();
                                                  n;
                                                  n = walk.nextNode()
                                                ) {
                                                  if (n === cr.startContainer) {
                                                    pre = mapLineRangeToBlock(
                                                      draft.value,
                                                      host.textContent ?? '',
                                                      off + cr.startOffset,
                                                      off + cr.startOffset,
                                                    )
                                                    break
                                                  }
                                                  off += (n.textContent ?? '').length
                                                }
                                              }
                                              draftPreselectRef.current = pre
                                            }
                                            setTextDraft(draft)
                                          } else {
                                            setSelected({
                                              kind: 'textEdit',
                                              id: te.id,
                                              ...popupPos(e.clientX, e.clientY),
                                            })
                                          }
                                        }}
                                      >
                                        {textEditPreviewContent(te, scale)}
                                      </div>
                                    </Fragment>
                                  )
                                })}
                              {textDraft &&
                                textDraft.origIdx === origIdx &&
                                (() => {

                                  const box = pdfRectToCss(
                                    geom,
                                    textDraft.moveBy
                                      ? shiftRect(textDraft.rect, textDraft.moveBy)
                                      : textDraft.rect,
                                    scale,
                                  )
                                  const fs = (textDraft.size ?? textDraft.fontSize) * scale * 0.92
                                  const lines = textDraft.value.split('\n')

                                  const seedF = textDraft.font ? undefined : textDraft.seedFont
                                  const draftCss = textDraft.font
                                    ? EDIT_FONT_BY_ID.get(textDraft.font)?.css
                                    : seedF?.css
                                  const bodyFamily = getComputedStyle(document.body).fontFamily
                                  const blk = textDraft.block
                                  const sizePt = textDraft.size ?? textDraft.fontSize
                                  const draftStyle = `${
                                    textDraft.italic || seedF?.italic ? 'italic ' : ''
                                  }${boldToken(textDraft.bold, !!textDraft.font, seedF?.weight)}`.trim()

                                  const leadPx = blk
                                    ? blk.lineHeight * (sizePt / textDraft.fontSize) * scale
                                    : fs * 1.2
                                  const wrapCount = blk
                                    ? lines.reduce(
                                        (n, p) =>
                                          n +
                                          (p.trim()
                                            ? wrapText(
                                                p,
                                                blk.widthPt,
                                                sizePt,
                                                draftCss ?? bodyFamily,
                                                draftStyle,
                                              ).length
                                            : 1),
                                        0,
                                      )
                                    : lines.length

                                  const editorFont =
                                    `${draftStyle} ${fs}px ${draftCss ?? bodyFamily}`.trim()

                                  const draftStyles = textDraft.charStyles?.some((c) => c)
                                    ? textDraft.charStyles
                                    : undefined
                                  const longest = Math.max(
                                    ...lines.map((l) => measureTextWidth(l, editorFont)),
                                  )
                                  const pageEdgeCap =
                                    geomDispSize(geom).width * scale - box.left - 8
                                  const editorWidth = blk
                                    ? box.width + 8
                                    : Math.min(
                                        Math.max(box.width, 120, longest + 12),
                                        Math.max(pageEdgeCap, box.width, 120),
                                      )
                                  return (
                                    <>
                                      {textDraft.cover && !draftErased && (
                                        <div
                                          className="pdf-textedit-cover"
                                          style={{
                                            ...inflateCss(
                                              pdfRectToCss(
                                                geom,
                                                unionCover(textDraft.rect, textDraft.cover),
                                                scale,
                                              ),
                                              1.5,
                                            ),
                                            ...paperCss(false, textDraft.paper),
                                          }}
                                        />
                                      )}
                                      <div
                                        className="pdf-textedit-editor"
                                        style={{ left: box.left, top: box.top }}
                                        onClick={(e) => e.stopPropagation()}
                                        onBlur={(e) => {

                                          if (!e.currentTarget.contains(e.relatedTarget)) {
                                            commitTextDraft()
                                          }
                                        }}
                                      >
                                        <div ref={textEditBarRef} className="pdf-textedit-bar">
                                          {editFonts.length > 0 && (
                                            <Dropdown
                                              className="pdf-textedit-fontsel"
                                              tip={t('texteditFont')}
                                              ariaLabel={t('texteditFont')}
                                              value={textDraft.font ?? ''}
                                              options={[
                                                { value: '', label: t('texteditFontOriginal') },
                                                ...editFonts.map((id) => ({
                                                  value: id,
                                                  label: EDIT_FONT_BY_ID.get(id)?.label ?? id,
                                                })),
                                              ]}
                                              onPick={(v) => {
                                                const id = v || undefined
                                                applyDraftStyle(

                                                  () => ({ font: id ?? null }),
                                                  (d) => ({ ...d, font: id }),
                                                  true,
                                                )
                                              }}
                                            />
                                          )}
                                          <input
                                            className="pdf-textedit-sizenum"
                                            type="number"
                                            min={4}
                                            max={200}
                                            data-tip={t('watermarkSize')}
                                            value={
                                              textDraft.size ??
                                              Math.round(textDraft.fontSize * 10) / 10
                                            }
                                            onChange={(e) => {
                                              const v = Number(e.target.value)
                                              if (v >= 1) {
                                                applyDraftStyle(
                                                  () => ({ size: v }),
                                                  (d) => ({ ...d, size: v }),
                                                  false,
                                                )
                                              }
                                            }}
                                          />
                                          <button
                                            className={`pdf-textedit-toggle${textDraft.bold ? ' active' : ''}`}
                                            data-tip={t('texteditBold')}
                                            onClick={() => toggleDraftFlag('bold')}
                                          >
                                            B
                                          </button>
                                          <button
                                            className={`pdf-textedit-toggle pdf-textedit-toggle-i${
                                              textDraft.italic ? ' active' : ''
                                            }`}
                                            data-tip={t('texteditItalic')}
                                            onClick={() => toggleDraftFlag('italic')}
                                          >
                                            I
                                          </button>
                                          <span
                                            ref={draftColorWrapRef}
                                            className="pdf-textedit-colorwrap"
                                          >
                                            <button
                                              className="pdf-textedit-swatch"
                                              style={{
                                                background:
                                                  textDraft.color ??
                                                  textDraft.seedInk ??
                                                  canvasColors.defaultTextInk,
                                              }}
                                              data-tip={t('drawColor')}
                                              aria-label={t('drawColor')}
                                              onClick={() => setDraftColorOpen((v) => !v)}
                                            />
                                            {draftColorOpen && (
                                              <ColorPickerPopover
                                                value={textDraft.color ?? textDraft.seedInk}
                                                onPick={(hex) => applyDraftColor(hex, true)}
                                                onClose={() => setDraftColorOpen(false)}
                                              />
                                            )}
                                          </span>
                                          <button
                                            className="pdf-textedit-toggle pdf-textedit-trash"
                                            data-tip={t('texteditDeleteRun')}
                                            aria-label={t('texteditDeleteRun')}
                                            onClick={deleteDraftRun}
                                          >
                                            <IconTrash />
                                          </button>
                                        </div>
                                        <textarea
                                          ref={draftTaRef}
                                          className={`pdf-textedit-input${blk ? ' pdf-textedit-block' : ''}`}
                                          style={{
                                            width: editorWidth,
                                            height: wrapCount * leadPx + (blk ? leadPx : 0) + 6,
                                            fontSize: fs,
                                            lineHeight: `${leadPx}px`,
                                            ...paperCss(draftErased, textDraft.paper),
                                            ...(blk && blk.align !== 'left'
                                              ? { textAlign: blk.align }
                                              : {}),

                                            ...(textDraft.color || textDraft.seedInk
                                              ? { color: textDraft.color ?? textDraft.seedInk }
                                              : {}),
                                            ...(draftStyles
                                              ? {
                                                  color: 'transparent',
                                                  caretColor:
                                                    textDraft.color ??
                                                    textDraft.seedInk ??
                                                    'var(--pdf-textedit-ink)',
                                                }
                                              : {}),
                                            ...(draftCss ? { fontFamily: draftCss } : {}),
                                            ...(textDraft.bold
                                              ? boldCss(true, !!textDraft.font, seedF?.weight)
                                              : seedF?.weight
                                                ? { fontWeight: seedF.weight }
                                                : {}),
                                            ...(textDraft.italic || seedF?.italic
                                              ? { fontStyle: 'italic' }
                                              : {}),
                                          }}
                                          value={textDraft.value}
                                          autoFocus
                                          onFocus={(e) => {
                                            if (!draftSelectedRef.current) {
                                              draftSelectedRef.current = true
                                              const pre = draftPreselectRef.current
                                              draftPreselectRef.current = null
                                              const len = e.currentTarget.value.length
                                              if (pre)
                                                e.currentTarget.setSelectionRange(
                                                  Math.min(pre[0], len),
                                                  Math.min(pre[1], len),
                                                )
                                              else e.currentTarget.setSelectionRange(len, len)
                                            }
                                          }}
                                          onChange={(e) => {
                                            const v = e.target.value
                                            setTextDraft((d) =>
                                              d
                                                ? {
                                                    ...d,
                                                    value: v,
                                                    charStyles: d.charStyles?.some((c) => c)
                                                      ? spliceCharColors(d.value, d.charStyles, v)
                                                      : undefined,
                                                  }
                                                : d,
                                            )
                                          }}
                                          onScroll={(e) => {
                                            const g = draftGhostRef.current
                                            if (g) g.scrollLeft = e.currentTarget.scrollLeft
                                          }}
                                          onKeyDown={(e) => {
                                            if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) {
                                              e.preventDefault()
                                              commitTextDraft()
                                            } else if (e.key === 'Escape') {
                                              e.stopPropagation()
                                              setTextDraft(null)
                                            } else if (
                                              (e.key === 'Backspace' || e.key === 'Delete') &&
                                              textDraft.value === ''
                                            ) {

                                              e.preventDefault()
                                              deleteDraftRun()
                                            }
                                          }}
                                        />
                                        {draftStyles && (
                                          <div
                                            ref={draftGhostRef}
                                            aria-hidden
                                            className={`pdf-textedit-ghost${
                                              blk ? ' pdf-textedit-block' : ''
                                            }`}
                                            style={{
                                              width: editorWidth,
                                              height: wrapCount * leadPx + (blk ? leadPx : 0) + 6,
                                              fontSize: fs,
                                              lineHeight: `${leadPx}px`,
                                              ...(blk && blk.align !== 'left'
                                                ? { textAlign: blk.align }
                                                : {}),
                                              color:
                                                textDraft.color ??
                                                textDraft.seedInk ??
                                                'var(--pdf-textedit-ink)',
                                              ...(draftCss ? { fontFamily: draftCss } : {}),
                                              ...(textDraft.bold
                                                ? boldCss(true, !!textDraft.font, seedF?.weight)
                                                : seedF?.weight
                                                  ? { fontWeight: seedF.weight }
                                                  : {}),
                                              ...(textDraft.italic || seedF?.italic
                                                ? { fontStyle: 'italic' }
                                                : {}),
                                            }}
                                          >
                                            {colorSegments(textDraft.value, draftStyles).map(
                                              (seg, i) => {
                                                if (!seg.color)
                                                  return <Fragment key={i}>{seg.text}</Fragment>
                                                const s = decodeStyle(seg.color)
                                                return (
                                                  <span
                                                    key={i}
                                                    style={styleSegCss(s, scale, textDraft.font)}
                                                  >
                                                    {seg.text}
                                                  </span>
                                                )
                                              },
                                            )}
                                          </div>
                                        )}
                                      </div>
                                    </>
                                  )
                                })()}
                              {(imageEdits.some((ie) => ie.input.pageIndex === origIdx) ||
                                (ribbonTab === 'fillForm' &&
                                  savedStaticFormFills.some(
                                    (record) => record.pageIndex === origIdx,
                                  )) ||
                                (editImageMode &&
                                  pageImages.some((ref) => ref.pageIndex === origIdx))) && (
                                <div
                                  className={
                                    editTextMode || drawTool || pendingSign || imagePick
                                      ? 'pdf-imgedit-passive'
                                      : undefined
                                  }
                                >
                                  <ImageEditLayer
                                    geom={geom}
                                    scale={scale}
                                    edits={imageEdits.filter(
                                      (ie) => ie.input.pageIndex === origIdx,
                                    )}
                                    existing={[
                                      ...(editImageMode
                                        ? pageImages.filter((ref) => ref.pageIndex === origIdx)
                                        : []),
                                      ...(ribbonTab === 'fillForm'
                                        ? savedStaticFormFills
                                            .filter((record) => record.pageIndex === origIdx)
                                            .map((record): PageImageRef => ({
                                              pageIndex: record.pageIndex,
                                              rect: record.rect,
                                              aboveText: true,
                                            }))
                                        : []),
                                    ].filter(
                                      (ref, index, refs) =>
                                        !claimedImageKeys.has(
                                          `${ref.pageIndex}:${imageRectKey(ref.rect)}`,
                                        ) &&
                                        refs.findIndex(
                                          (candidate) =>
                                            candidate.pageIndex === ref.pageIndex &&
                                            rectsNear(candidate.rect, ref.rect),
                                        ) === index,
                                    )}
                                    selectedId={selected?.kind === 'imageEdit' ? selected.id : null}
                                    selectedKey={
                                      selected?.kind === 'pageImage' &&
                                      selected.ref.pageIndex === origIdx
                                        ? imageRectKey(selected.ref.rect)
                                        : null
                                    }
                                    editHint={t('editImageHint')}
                                    onSelectEdit={(id, x, y) =>
                                      setSelected({ kind: 'imageEdit', id, ...popupPos(x, y) })
                                    }
                                    onSelectExisting={(ref, x, y) => {
                                      prefetchExistingPng(ref)
                                      setSelected({ kind: 'pageImage', ref, ...popupPos(x, y) })
                                    }}
                                    onRect={readOnly ? undefined : updateImageEditRect}
                                    onExistingRect={
                                      readOnly
                                        ? undefined
                                        : (ref, rect) => transformExisting(ref, rect)
                                    }
                                    existingPng={(ref) =>
                                      existingPngs.get(`${ref.pageIndex}:${imageRectKey(ref.rect)}`)
                                    }
                                    onExistingDragStart={prefetchExistingPng}
                                  />
                                </div>
                              )}
                              {/* Preview of unsaved stamps; clicking selects the whole watermark/header-footer set */}
                              {(stampPreview.get(origIdx) ?? []).map((s, si) => (
                                <img
                                  key={si}
                                  className={`pdf-stamp-preview${selected?.kind === 'stamp' ? ' pdf-stamp-selected' : ''}`}
                                  src={`data:image/png;base64,${s.image}`}
                                  alt=""
                                  data-tip={t('removeStamp')}
                                  style={{
                                    ...pdfRectToCss(geom, s.rect, scale),
                                    opacity: s.opacity ?? 1,
                                  }}
                                  onClick={(e) =>
                                    setSelected({
                                      kind: 'stamp',
                                      ...popupPos(e.clientX, e.clientY),
                                    })
                                  }
                                />
                              ))}
                              {searchOpen && (
                                <div className="pdf-search-layer">
                                  {activeMatches.flatMap((m, mi) =>
                                    m.pageIndex === origIdx
                                      ? m.rects.map((r, ri) => (
                                          <div
                                            key={`${mi}-${ri}`}
                                            className={`pdf-search-hit${mi === searchCurClamped ? ' pdf-search-hit-cur' : ''}`}
                                            style={pdfRectToCss(geom, r, scale)}
                                          />
                                        ))
                                      : [],
                                  )}
                                </div>
                              )}
                              {(() => {
                                const ocr = ocrPages.get(origIdx)
                                return ocr ? (
                                  <OcrTextLayer data={ocr} geom={geom} scale={scale} />
                                ) : null
                              })()}
                              <MarkupOverlay
                                markups={markups.filter((m) => m.pageIndex === origIdx)}
                                geom={geom}
                                scale={scale}
                                selectedId={selected?.kind === 'markup' ? selected.id : null}
                              />
                              {/* Selection outline for a saved markup annotation (the markup
                                itself is painted in the canvas raster) */}
                              {selected?.kind === 'savedMarkup' &&
                                selected.annot.pageIndex === origIdx &&
                                selected.annot.quads.map((q, i) => (
                                  <div
                                    key={i}
                                    className="pdf-markup pdf-markup-selected"
                                    style={pdfRectToCss(geom, quadToRect(q), scale)}
                                  />
                                ))}
                              <DrawLayer
                                geom={geom}
                                scale={scale}
                                pageWidth={size.width}
                                pageHeight={size.height}
                                drawings={drawings.filter((d) => d.input.pageIndex === origIdx)}
                                savedNotes={savedNotePins(origIdx)}
                                activeNoteKey={
                                  activeNote?.origIdx === origIdx ? activeNote.rootKey : null
                                }
                                tool={readOnly ? null : drawTool}
                                color={drawColor}
                                strokeWidth={STROKE_WIDTH}
                                selectedId={selected?.kind === 'drawing' ? selected.id : null}
                                selectTitle={t('removeMarkup')}
                                noteOpenTitle={t('noteOpen')}
                                onCommit={(input) => commitDrawing(origIdx, input)}
                                onNoteAt={(at) => {
                                  if (saveInFlightRef.current || nativeSaveAsBusyRef.current) return
                                  setActiveNote(null)
                                  setNoteDraft((previous) => placeNoteDraft(previous, origIdx, at))
                                }}
                                onNoteOpen={(key) => {
                                  setNoteDraft(dismissEmptyNoteDraft)
                                  setActiveNote((prev) =>
                                    prev?.origIdx === origIdx && prev.rootKey === key
                                      ? null
                                      : { origIdx, rootKey: key },
                                  )
                                }}
                                onSelect={(id, x, y) =>
                                  setSelected({ kind: 'drawing', id, ...popupPos(x, y) })
                                }
                                onMove={readOnly ? undefined : moveDrawing}
                                onResize={readOnly ? undefined : resizeDrawing}
                              />
                              <RedactionLayer
                                active={
                                  !readOnly && !redactionCopyInFlight && drawTool === 'redact'
                                }
                                geom={geom}
                                scale={scale}
                                pageWidth={size.width}
                                pageHeight={size.height}
                                marks={redactions.filter((mark) => mark.pageIndex === origIdx)}
                                markLabel={t('redact')}
                                onCommit={(rect) => {
                                  closeSaveFence.changed()
                                  setRedactions((prev) => [
                                    ...prev,
                                    { id: newId(), pageIndex: origIdx, rect },
                                  ])
                                }}
                                onTooSmall={() => showNotice(t('redactHint'))}
                              />
                              {/* Ghost pin for the note being typed into the margin draft card */}
                              {noteDraft?.origIdx === origIdx &&
                                (() => {
                                  const [vx, vy] = pdfToView(geom, noteDraft.at[0], noteDraft.at[1])
                                  return (
                                    <div
                                      className="pdf-note-pin pdf-note-pin-ghost"
                                      style={{
                                        left: vx * scale,
                                        top: vy * scale - 20,
                                        background: cssRgb(drawColor),
                                      }}
                                    >
                                      <svg
                                        width="11"
                                        height="11"
                                        viewBox="0 0 16 16"
                                        fill="none"
                                        stroke={canvasColors.notePinGlyph}
                                        strokeWidth="1.6"
                                        aria-hidden
                                      >
                                        <path
                                          d="M2.5 3.5h11v8h-6l-3 2.5V11.5h-2z"
                                          strokeLinejoin="round"
                                        />
                                      </svg>
                                    </div>
                                  )
                                })()}
                              {!isBlankPage(origIdx) && (
                                <LinkLayer
                                  doc={doc}
                                  pageNo={origIdx + 1}
                                  geom={geom}
                                  scale={scale}
                                  onGoToDest={(dest) => void goToDest(dest)}
                                />
                              )}
                              <FormLayer
                                widgets={formCatalog?.byPage.get(origIdx) ?? []}
                                geom={geom}
                                scale={scale}
                                readOnly={readOnly}
                                edits={formEdits}
                                activeWidgetId={activeFormWidgetId}
                                signedWidgetIds={signedFormWidgetIds}
                                signatureLabel={t('formSignField')}
                                dateInvalidLabel={(format) => t('formDateInvalid', { format })}
                                datePickLabel={t('formDatePick')}
                                registerControl={registerFormControl}
                                onFocus={(widget) => {
                                  setActiveFormWidgetId(widget.id)
                                  setRibbonTab('fillForm')
                                }}
                                onSignature={(widget) => openSignatureDialog(widget)}
                                onEdit={(v2) =>
                                  applyEditOps([{ op: 'setFormValue', value: v2 }], {
                                    coalesceKey: `form:${v2.name}`,
                                  })
                                }
                              />
                            </>
                          )}
                        </div>
                      )
                    })}
                    {noteMarginOn && (
                      <NoteMarginColumn
                        width={NOTE_MARGIN_W}
                        threads={marginThreads}
                        draft={marginDraft}
                        activeKey={
                          activeNote && row.includes(activeNote.origIdx) ? activeNote.rootKey : null
                        }
                        author={noteAuthor}
                        lang={lang}
                        readOnly={readOnly}
                        t={t}
                        onActivate={(th) => {
                          setNoteDraft(dismissEmptyNoteDraft)
                          setActiveNote({ origIdx: th.origIdx, rootKey: th.root.key })
                        }}
                        onReply={(th, text) => replyToNote(th.origIdx, th.root, text)}
                        editingKey={noteEditDraft?.itemKey ?? null}
                        editingText={noteEditDraft?.text ?? ''}
                        onEditStart={(th, item) =>
                          setNoteEditDraft({
                            origIdx: th.origIdx,
                            rootKey: th.root.key,
                            itemKey: item.key,
                            text: item.contents,
                          })
                        }
                        onEditChange={(text) => {
                          closeSaveFence.changed()
                          setNoteEditDraft((prev) => (prev ? { ...prev, text } : prev))
                        }}
                        onEditCancel={() => setNoteEditDraft(null)}
                        onEditSubmit={(_th, item) => {
                          if (noteEditDraft) editNoteItem(item, noteEditDraft.text)
                          setNoteEditDraft(null)
                        }}
                        onDeleteItem={(_th, item) => deleteNoteItem(item)}
                        onClose={() => setActiveNote(null)}
                        onDraftChange={(text) => {
                          closeSaveFence.changed()
                          setNoteDraft((previous) => previous ? { ...previous, text } : null)
                        }}
                        onDraftConfirm={confirmNoteDraft}
                        onDraftCancel={() => setNoteDraft(null)}
                      />
                    )}
                  </div>
                )
              })}
            </div>
            {searchOpen && (
              <div className="pdf-search-bar">
                <input
                  ref={searchInputRef}
                  className="pdf-search-input"
                  placeholder={t('search')}
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') searchStep(e.shiftKey ? -1 : 1)
                    else if (e.key === 'Escape') closeSearch()
                  }}
                />
                <button
                  className={`rb-icon pdf-search-opt${searchMatchCase ? ' is-active' : ''}`}
                  data-tip={t('searchMatchCase')}
                  aria-label={t('searchMatchCase')}
                  aria-pressed={searchMatchCase}
                  onClick={() => setSearchMatchCase((v) => !v)}
                >
                  Aa
                </button>
                <button
                  className={`rb-icon pdf-search-opt${searchWholeWord ? ' is-active' : ''}`}
                  data-tip={t('searchWholeWord')}
                  aria-label={t('searchWholeWord')}
                  aria-pressed={searchWholeWord}
                  onClick={() => setSearchWholeWord((v) => !v)}
                >
                  W
                </button>
                <span className="pdf-search-count">
                  {searchQuery.trim()
                    ? activeMatches.length > 0
                      ? t('searchCount', {
                          current: searchCurClamped + 1,
                          total: activeMatches.length,
                        })
                      : t('searchNoResults')
                    : ''}
                </span>
                <button
                  type="button"
                  className="rb-icon"
                  data-tip={t('searchPrev')}
                  aria-label={t('searchPrev')}
                  disabled={activeMatches.length === 0}
                  onClick={() => searchStep(-1)}
                >
                  <V2Icon name="chevron-up" size={14} />
                </button>
                <button
                  type="button"
                  className="rb-icon"
                  data-tip={t('searchNext')}
                  aria-label={t('searchNext')}
                  disabled={activeMatches.length === 0}
                  onClick={() => searchStep(1)}
                >
                  <V2Icon name="chevron-down" size={14} />
                </button>
                <button
                  type="button"
                  className="rb-icon"
                  aria-label={t('cancel')}
                  onClick={closeSearch}
                >
                  <V2Icon name="close" size={14} />
                </button>
              </div>
            )}
            {selPopup && !readOnly && (
              <div
                ref={selPopupRef}
                className="pdf-sel-popup"
                style={{ left: selPopup.x, top: selPopup.y }}
                onMouseDown={(e) => e.preventDefault()}
              >
                {!readOnly && (
                  <>
                    <button
                      type="button"
                      className={activeMarkupTypes.has('highlight') ? 'is-active' : undefined}
                      data-tip={
                        activeMarkupTypes.has('highlight') ? t('removeMarkup') : t('highlight')
                      }
                      aria-label={
                        activeMarkupTypes.has('highlight') ? t('removeMarkup') : t('highlight')
                      }
                      onClick={() => applyMarkup('highlight')}
                    >
                      <span
                        className="sel-swatch sel-swatch-hl"
                        style={{ background: cssRgb(highlightColor) }}
                      />
                    </button>
                    <button
                      type="button"
                      className={activeMarkupTypes.has('underline') ? 'is-active' : undefined}
                      data-tip={
                        activeMarkupTypes.has('underline') ? t('removeMarkup') : t('underline')
                      }
                      aria-label={
                        activeMarkupTypes.has('underline') ? t('removeMarkup') : t('underline')
                      }
                      onClick={() => applyMarkup('underline')}
                    >
                      <span className="sel-swatch sel-swatch-ul">U</span>
                    </button>
                    <button
                      type="button"
                      className={activeMarkupTypes.has('squiggly') ? 'is-active' : undefined}
                      data-tip={
                        activeMarkupTypes.has('squiggly') ? t('removeMarkup') : t('squiggly')
                      }
                      aria-label={
                        activeMarkupTypes.has('squiggly') ? t('removeMarkup') : t('squiggly')
                      }
                      onClick={() => applyMarkup('squiggly')}
                    >
                      {/* Swatch painted inline from the palette so it always matches the applied color */}
                      <span className="sel-swatch">
                        <svg width="14" height="10" viewBox="0 0 28 10" fill="none" aria-hidden>
                          <polyline
                            points="1,5 4.5,1.5 8,8.5 11.5,1.5 15,8.5 18.5,1.5 22,8.5 25.5,5"
                            stroke={cssRgb(MARKUP_COLORS.squiggly)}
                            strokeWidth="2.2"
                            strokeLinecap="round"
                            strokeLinejoin="round"
                          />
                        </svg>
                      </span>
                    </button>
                    <button
                      type="button"
                      className={activeMarkupTypes.has('strikeout') ? 'is-active' : undefined}
                      data-tip={
                        activeMarkupTypes.has('strikeout') ? t('removeMarkup') : t('strikeout')
                      }
                      aria-label={
                        activeMarkupTypes.has('strikeout') ? t('removeMarkup') : t('strikeout')
                      }
                      onClick={() => applyMarkup('strikeout')}
                    >
                      <span className="sel-swatch sel-swatch-st">S</span>
                    </button>
                  </>
                )}
              </div>
            )}
            {bodyMenu && bodyMenu.doc === doc && (
              <ContextMenu x={bodyMenu.x} y={bodyMenu.y} keepFocus onClose={() => setBodyMenu(null)} items={[
                { id: 'copy-body-text', label: t('selectionCopy'), onSelect: () => {
                  void navigator.clipboard.writeText(bodyMenu.range.toString()).catch(error => opFailed(String(error)))
                } },
                { id: 'insert-body-quote', label: t('insertSelectionIntoChat'), disabled: !aiSidebarEnabled || !bodyQuoteSelection(),
                  onSelect: insertBodyQuote },
              ]} />
            )}
            {selected && (
              <div
                ref={delPopupRef}
                className="pdf-del-popup"
                style={{ left: selected.x, top: selected.y }}
                onMouseDown={(e) => e.preventDefault()}
              >
                {selectedStaticTextTarget() && (
                  <>
                    <button
                      type="button"
                      data-tip={t('formEditText')}
                      aria-label={t('formEditText')}
                      onClick={startEditStaticText}
                    >
                      <IconFormText />
                    </button>
                    <span className="pdf-del-popup-sep" />
                  </>
                )}
                {selectedImageLayer() !== null && (
                  <>
                    <button
                      type="button"
                      data-tip={t('imageRotateCw')}
                      aria-label={t('imageRotateCw')}
                      onClick={() => rotateSelected(1)}
                    >
                      <IconRotateCw />
                    </button>
                    <button
                      type="button"
                      data-tip={t('imageRotateCcw')}
                      aria-label={t('imageRotateCcw')}
                      onClick={() => rotateSelected(-1)}
                    >
                      <IconRotateCcw />
                    </button>
                    <button
                      type="button"
                      data-tip={t('imageFlipH')}
                      aria-label={t('imageFlipH')}
                      onClick={() => flipSelected('h')}
                    >
                      <IconFlipH />
                    </button>
                    <button
                      type="button"
                      data-tip={t('imageFlipV')}
                      aria-label={t('imageFlipV')}
                      onClick={() => flipSelected('v')}
                    >
                      <IconFlipV />
                    </button>
                    <span className="pdf-del-popup-sep" />
                    <button
                      type="button"
                      data-tip={t('imageCrop')}
                      aria-label={t('imageCrop')}
                      onClick={() => openImageDialog('crop')}
                    >
                      <IconCrop />
                    </button>
                    <button
                      type="button"
                      data-tip={t('imageCutout')}
                      aria-label={t('imageCutout')}
                      onClick={() => openImageDialog('cutout')}
                    >
                      <IconCutout />
                    </button>
                    <button
                      ref={opacityBtnRef}
                      type="button"
                      className={opacityMenu ? 'is-active' : undefined}
                      data-tip={t('imageOpacity')}
                      aria-label={t('imageOpacity')}
                      aria-haspopup="menu"
                      aria-expanded={opacityMenu}
                      onClick={() => setOpacityMenu((v) => !v)}
                    >
                      <IconOpacity />
                    </button>
                    <button
                      type="button"
                      data-tip={t('imageReplace')}
                      aria-label={t('imageReplace')}
                      onClick={startReplaceImage}
                    >
                      <IconSwapImage />
                    </button>
                    <span className="pdf-del-popup-sep" />
                    <button type="button" onClick={toggleImageLayer}>
                      {selectedImageLayer() === 'aboveText' ? <IconLayerDown /> : <IconLayerUp />}
                      {t(
                        selectedImageLayer() === 'aboveText'
                          ? 'imageLayerBelow'
                          : 'imageLayerAbove',
                      )}
                    </button>
                    <span className="pdf-del-popup-sep" />
                  </>
                )}
                <button type="button" className="pdf-del-popup-danger" onClick={deleteSelected}>
                  <IconTrash />
                  {t(
                    selected.kind === 'pageImage' || selected.kind === 'imageEdit'
                      ? 'deleteImage'
                      : selected.kind === 'textInsert'
                        ? 'deleteInsertedText'
                        : 'deleteAnnotation',
                  )}
                </button>
              </div>
            )}
            {deleteToast && (
              <div className="pdf-toast" role="status">
                <span>{t(deletedInsertedText ? 'insertedTextDeleted' : 'annotationDeleted')}</span>
                <button
                  type="button"
                  onClick={() => {
                    setDeleteToast(false)
                    undo()
                  }}
                >
                  {t('undo')}
                </button>
              </div>
            )}
            {notice && (
              <div className="pdf-toast pdf-toast-notice" role="status">
                <span>{notice === NOTE_DRAFT_NOTICE ? t('noteDraftFinish') : notice}</span>
                <button type="button" onClick={() => setNotice(null)}>
                  {t('ok')}
                </button>
              </div>
            )}
            {ocrRun && (
              <div className="pdf-toast pdf-toast-notice" role="status">
                <span>
                  {ocrRun.stop === null
                    ? t('ocrRunning', { done: ocrRun.done, total: ocrRun.total })
                    : ocrRun.stop === 'cap'
                      ? t('ocrPageCap', {
                          done: ocrRun.done,
                          total: ocrRun.total,
                          limit: AUTO_OCR_PAGE_CAP,
                        })
                      : t('ocrStopped', { done: ocrRun.done, total: ocrRun.total })}
                </span>
                {ocrRun.stop === null ? (
                  <button type="button" onClick={() => ocrAbortRef.current?.abort()}>
                    {t('cancel')}
                  </button>
                ) : (
                  <>
                    {ocrPending !== null && (
                      <button
                        type="button"
                        onClick={() => startOcrPass(ocrPending, ocrRun?.done ?? 0)}
                      >
                        {t('ocrContinue')}
                      </button>
                    )}
                    <button type="button" onClick={() => setOcrRun(null)}>
                      {t('ok')}
                    </button>
                  </>
                )}
              </div>
            )}
            <MenuPopover
              open={fileMenuOpen}
              anchorEl={fileButtonRef.current}
              onClose={() => setFileMenuOpen(false)}
              ariaLabel={t('ribbonTabFile')}
              className="rb-menu"
              items={[
                {
                  id: 'file-save',
                  label: t('save'),
                  icon: 'save',
                  shortcut: platformShortcuts('⌘S'),
                  disabled: !dirty || saveState === 'saving',
                  onSelect: () => void save(),
                },
                {
                  id: 'file-print',
                  label: t('print'),
                  icon: 'print',
                  shortcut: platformShortcuts('⌘P'),
                  ariaHasPopup: 'dialog',
                  disabled: printing,
                  onSelect: openPrintDlg,
                },
                {
                  id: 'file-props',
                  label: t('propsTitle'),
                  icon: 'info',
                  ariaHasPopup: 'dialog',
                  onSelect: () => setPropsDlg(true),
                },
                {
                  id: 'file-protect',
                  label: t('protect'),
                  icon: 'lock',
                  ariaHasPopup: 'dialog',
                  disabled: !protectionEditable || status !== 'ready',
                  onSelect: () => setProtectionDlg(true),
                },
                { type: 'separator', id: 'file-sep-1' },
                {
                  id: 'file-reduce',
                  label: t('reduce'),
                  icon: 'compress',
                  ariaHasPopup: 'dialog',
                  disabled: status !== 'ready' || readOnly,
                  onSelect: () => void reduceFileSize(),
                },
                {
                  id: 'file-export-png',
                  label: t('exportImages'),
                  icon: 'image',
                  ariaHasPopup: 'dialog',
                  disabled: convertBusy || exporting !== null,
                  onSelect: () => void exportImages(true),
                },
                {
                  id: 'file-export-jpg',
                  label: t('exportImagesJpg'),
                  icon: 'image',
                  ariaHasPopup: 'dialog',
                  disabled: convertBusy || exporting !== null,
                  onSelect: () => void exportImages(true, 'jpg'),
                },
                { type: 'separator', id: 'file-sep-2' },
                {
                  id: 'file-docx',
                  label: t('convertToWord'),
                  icon: 'file-text',
                  ariaHasPopup: 'dialog',
                  disabled: convertBusy || exporting !== null,
                  onSelect: () => void convertTo('docx'),
                },
                {
                  id: 'file-xlsx',
                  label: t('convertToExcel'),
                  icon: 'file-sheet',
                  ariaHasPopup: 'dialog',
                  disabled: convertBusy || exporting !== null,
                  onSelect: () => void convertTo('xlsx'),
                },
                {
                  id: 'file-pptx',
                  label: t('convertToPpt'),
                  icon: 'file-slides',
                  ariaHasPopup: 'dialog',
                  disabled: convertBusy || exporting !== null,
                  onSelect: () => void convertTo('pptx'),
                },
                {
                  id: 'file-md',
                  label: t('convertToMarkdown'),
                  icon: 'file-markdown',
                  ariaHasPopup: 'dialog',
                  disabled: convertBusy || exporting !== null,
                  onSelect: () => void convertTo('md'),
                },
                {
                  id: 'file-html',
                  label: t('convertToHtml'),
                  icon: 'file-code',
                  ariaHasPopup: 'dialog',
                  disabled: convertBusy || exporting !== null,
                  onSelect: () => void convertTo('html'),
                },
              ]}
            />
            <MenuPopover
              open={convertOpen}
              anchorEl={convertButtonRef.current}
              onClose={() => setConvertOpen(false)}
              ariaLabel={t('convertPdf')}
              className="rb-menu"
              items={[
                {
                  id: 'docx',
                  label: t('convertToWord'),
                  icon: 'file-text',
                  ariaHasPopup: 'dialog',
                  onSelect: () => void convertTo('docx'),
                },
                {
                  id: 'xlsx',
                  label: t('convertToExcel'),
                  icon: 'file-sheet',
                  ariaHasPopup: 'dialog',
                  onSelect: () => void convertTo('xlsx'),
                },
                {
                  id: 'pptx',
                  label: t('convertToPpt'),
                  icon: 'file-slides',
                  ariaHasPopup: 'dialog',
                  onSelect: () => void convertTo('pptx'),
                },
                {
                  id: 'md',
                  label: t('convertToMarkdown'),
                  icon: 'file-markdown',
                  ariaHasPopup: 'dialog',
                  onSelect: () => void convertTo('md'),
                },
                {
                  id: 'html',
                  label: t('convertToHtml'),
                  icon: 'file-code',
                  ariaHasPopup: 'dialog',
                  onSelect: () => void convertTo('html'),
                },
                { type: 'separator', id: 'convert-sep' },
                {
                  id: 'export-png',
                  label: t('exportImages'),
                  icon: 'image',
                  ariaHasPopup: 'dialog',
                  onSelect: () => void exportImages(true),
                },
                {
                  id: 'export-jpg',
                  label: t('exportImagesJpg'),
                  icon: 'image',
                  ariaHasPopup: 'dialog',
                  onSelect: () => void exportImages(true, 'jpg'),
                },
              ]}
            />
            <MenuPopover
              open={Boolean(selected && opacityMenu)}
              anchorEl={opacityBtnRef.current}
              onClose={() => setOpacityMenu(false)}
              keepFocus
              ariaLabel={t('imageOpacity')}
              className="pdf-opacity-menu"
              items={[0, 15, 30, 50, 65, 80, 95].map((p) => ({
                id: `opacity-${p}`,
                label: `${p}%`,
                onSelect: () => applyImageOpacity(p),
              }))}
            />
            {thumbMenu && (
              <ContextMenu
                x={thumbMenu.x}
                y={thumbMenu.y}
                onClose={() => setThumbMenu(null)}
                className="thumb-menu"
                items={[
                  ...(!menuInGap
                    ? [
                        {
                          id: 'rotate-left',
                          label: t('rotateLeft'),
                          icon: 'rotate-left' as const,
                          onSelect: () => rotatePage(menuOrig, -90),
                        },
                        {
                          id: 'rotate-right',
                          label: t('rotateRight'),
                          icon: 'rotate-right' as const,
                          onSelect: () => rotatePage(menuOrig, 90),
                        },
                        {
                          id: 'extract-page',
                          label: t('extractPageMenu'),
                          icon: 'page-extract' as const,
                          ariaHasPopup: 'dialog' as const,
                          onSelect: () => void extractPage(menuOrig),
                        },
                        { type: 'separator' as const, id: 'thumb-org-sep' },
                      ]
                    : []),
                  {
                    id: 'insert-pdf',
                    label: t('insertPdfMenu'),
                    icon: 'page-insert' as const,
                    ariaHasPopup: 'dialog' as const,
                    onSelect: () => void insertPdf(menuInsertAfter),
                  },
                  {
                    id: 'insert-blank',
                    label: t('insertBlankPage'),
                    icon: 'file-plus' as const,
                    onSelect: () => insertBlankPage(menuInsertAfter),
                  },
                  ...(!menuInGap
                    ? [
                        { type: 'separator' as const, id: 'thumb-del-sep' },
                        {
                          id: 'delete-page',
                          label: t('deletePage'),
                          icon: 'page-delete' as const,
                          danger: true,
                          disabled: pageCount <= 1,
                          onSelect: () => deletePage(menuOrig),
                        },
                      ]
                    : []),
                ]}
              />
            )}
            {stampDlg && (
              <StampDialog t={t} initial={stampCfg} onCancel={() => setStampDlg(false)} onApply={applyStamps} />
            )}
            {linkDraft && (
              <LinkDialog
                t={t}
                pageCount={pageCount}
                onCancel={() => setLinkDraft(null)}
                onApply={(target) => {
                  const draft = linkDraft
                  setLinkDraft(null)
                  if (!draft) return
                  applyEditOps([
                    {
                      op: 'addDrawing',
                      drawing: {
                        kind: 'link',
                        pageIndex: draft.pageIndex,
                        rect: draft.rect,
                        ...('destPage' in target
                          ? { destPage: (visList[target.destPage - 1] ?? target.destPage - 1) + 1 }
                          : target),
                      },
                    },
                  ])
                }}
              />
            )}
            {imageDialog?.kind === 'crop' && (
              <CropDialog
                t={t}
                image={imageDialog.image}
                onCancel={() => setImageDialog(null)}
                onApply={(png, crop) => {
                  setImageDialog(null)
                  commitBaked(imageDialog.target, png, crop)
                }}
              />
            )}
            {imageDialog?.kind === 'cutout' && (
              <CutoutDialog
                t={t}
                image={imageDialog.image}
                onCancel={() => setImageDialog(null)}
                onApply={(png) => {
                  setImageDialog(null)
                  commitBaked(imageDialog.target, png)
                }}
              />
            )}
            {propsDlg && (
              <PropertiesDialog
                doc={doc}
                fileName={fileName}
                fileSize={fileSize}
                pageCount={pageCount}
                pending={metadata}
                readOnly={readOnly}
                t={t}
                onCancel={() => setPropsDlg(false)}
                onApply={(meta) => {
                  setPropsDlg(false)
                  applyEditOps([{ op: 'setMetadata', metadata: meta }])
                }}
              />
            )}
            {protectionDlg && (
              <ProtectionDialog
                t={t}
                hasPassword={encryption !== null || documentEncrypted}
                permissions={
                  encryption?.permissions ?? {
                    printing: true,
                    modifying: true,
                    annotating: true,
                    copying: true,
                  }
                }
                onApply={applyProtection}
                onRemove={removeProtection}
                onClose={() => setProtectionDlg(false)}
              />
            )}
            {measureScaleDlg && (
              <MeasureScaleDialog
                t={t}
                drawnPts={measureDrawnPts}
                onApply={(unitsPerPt, unit) => {
                  measureScaleRef.current = { unitsPerPt, unit }
                  setMeasureScaleDlg(false)
                  measureRecalibrateRef.current = false
                  const pending = pendingMeasureRef.current
                  pendingMeasureRef.current = null
                  if (pending) {
                    const pts = Math.hypot(
                      pending.to[0] - pending.from[0],
                      pending.to[1] - pending.from[1],
                    )
                    commitDrawing(pending.pageIndex, {
                      ...pending,
                      label: formatLength(pts, measureScaleRef.current),
                    })
                  }
                  showNotice(t('measureCalibrated', { unit }))
                }}
                onClose={() => {

                  pendingMeasureRef.current = null
                  measureRecalibrateRef.current = false
                  setMeasureScaleDlg(false)
                }}
              />
            )}
            {signDlg && (
              <SignatureDialog
                color={drawColor}
                t={t}
                onCancel={() => {
                  setSignDlg(false)
                  setSignatureTarget(null)
                }}
                onConfirm={(sig) => {
                  setSignDlg(false)
                  if (signatureTarget) placeSignatureInField(sig, signatureTarget)
                  else setPendingSign(sig)
                }}
              />
            )}
            {staticTextDialog && (
              <PdfModal
                size="md"
                title={t(
                  staticTextPurpose === 'insert'
                    ? textInsertEditId
                      ? 'editInsertedText'
                      : 'insertTextTitle'
                    : staticTextEditTarget
                      ? 'formEditText'
                      : 'formAddTextTitle',
                )}
                escapeEnabled={!staticTextColorOpen}
                onEscapeIntercept={() => setStaticTextColorOpen(false)}
                onClose={() => {
                  setStaticTextDialog(false)
                  setStaticTextEditTarget(null)
                  setTextInsertEditId(null)
                }}
                footer={
                  <>
                    <button
                      type="button"
                      className="as-v2-btn"
                      onClick={() => {
                        setStaticTextDialog(false)
                        setStaticTextEditTarget(null)
                        setTextInsertEditId(null)
                      }}
                    >
                      {t('cancel')}
                    </button>
                    <button
                      type="button"
                      className="as-v2-btn is-primary"
                      disabled={!staticText.trim()}
                      onClick={confirmStaticFormText}
                    >
                      {t('ok')}
                    </button>
                  </>
                }
              >
                <textarea
                  className="pdf-modal-textarea"
                  value={staticText}
                  placeholder={t('formAddTextPlaceholder')}
                  autoFocus
                  onChange={(e) => setStaticText(e.target.value)}
                />
                <label className="pdf-field">
                  <span>{t('formTextSize')}</span>
                  <input
                    className="pdf-modal-input"
                    type="number"
                    min={6}
                    max={72}
                    value={staticTextSize}
                    onChange={(e) =>
                      setStaticTextSize(Math.min(72, Math.max(6, Number(e.target.value) || 14)))
                    }
                  />
                </label>
                <div className="pdf-field-grid">
                  <div ref={staticColorFieldRef} className="pdf-field pdf-color-field">
                    <span>{t('formTextColor')}</span>
                    <button
                      type="button"
                      className="pdf-color-trigger"
                      aria-expanded={staticTextColorOpen}
                      onClick={() => setStaticTextColorOpen((open) => !open)}
                    >
                      <span
                        className="pdf-color-trigger-swatch"
                        style={{ background: staticTextColor }}
                      />
                      <span>{staticTextColor.toUpperCase()}</span>
                    </button>
                    {staticTextColorOpen && (
                      <ColorPickerPopover
                        value={staticTextColor}
                        onPick={setStaticTextColor}
                        onClose={() => setStaticTextColorOpen(false)}
                      />
                    )}
                  </div>
                  <label className="pdf-field">
                    <span>{t('formTextAlign')}</span>
                    <Dropdown
                      className="pdf-modal-dd"
                      ariaLabel={t('formTextAlign')}
                      value={staticTextAlign}
                      options={[
                        { value: 'left', label: t('formAlignLeft') },
                        { value: 'center', label: t('formAlignCenter') },
                        { value: 'right', label: t('formAlignRight') },
                      ]}
                      onPick={setStaticTextAlign}
                    />
                  </label>
                </div>
              </PdfModal>
            )}
            {extractDlg && (
              <PdfModal
                size="sm"
                title={t('extractRangeTitle')}
                onClose={() => setExtractDlg(false)}
                footer={
                  <>
                    <button
                      type="button"
                      className="as-v2-btn"
                      onClick={() => setExtractDlg(false)}
                    >
                      {t('cancel')}
                    </button>
                    <button
                      type="button"
                      className="as-v2-btn is-primary"
                      onClick={confirmExtract}
                    >
                      {t('ok')}
                    </button>
                  </>
                }
              >
                <input
                  className={`pdf-modal-input${extractInvalid ? ' invalid' : ''}`}
                  value={extractInput}
                  placeholder={t('extractRangeHint', { total: pageCount })}
                  autoFocus
                  onChange={(e) => {
                    setExtractInput(e.target.value)
                    setExtractInvalid(false)
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') confirmExtract()
                  }}
                />
              </PdfModal>
            )}
            {splitDlg && (
              <PdfModal
                size="sm"
                title={t('splitDlgTitle')}
                onClose={() => setSplitDlg(false)}
                footer={
                  <>
                    <button type="button" className="as-v2-btn" onClick={() => setSplitDlg(false)}>
                      {t('cancel')}
                    </button>
                    <button type="button" className="as-v2-btn is-primary" onClick={confirmSplit}>
                      {t('ok')}
                    </button>
                  </>
                }
              >
                <input
                  className={`pdf-modal-input${splitInvalid ? ' invalid' : ''}`}
                  value={splitInput}
                  placeholder={t('splitDlgHint', { total: pageCount })}
                  autoFocus
                  onChange={(e) => {
                    setSplitInput(e.target.value)
                    setSplitInvalid(false)
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') confirmSplit()
                  }}
                />
              </PdfModal>
            )}
            {printDlg && (
              <PdfModal
                size="md"
                title={t('print')}
                onClose={() => setPrintDlg(false)}
                footer={
                  <>
                    <button type="button" className="as-v2-btn" onClick={() => setPrintDlg(false)}>
                      {t('cancel')}
                    </button>
                    <button type="button" className="as-v2-btn is-primary" onClick={confirmPrint}>
                      {t('print')}
                    </button>
                  </>
                }
              >
                <label className="pdf-modal-row pdf-print-field">
                  <span>{t('printPrinter')}</span>
                  <Dropdown
                    className="pdf-modal-dd"
                    ariaLabel={t('printPrinter')}
                    value={printDevice}
                    options={[
                      { value: '', label: t('printDefaultPrinter') },
                      ...printers.map((p) => ({ value: p.name, label: p.displayName })),
                      { value: PRINT_SYSTEM_DIALOG, label: t('printSystemDialog') },
                    ]}
                    onPick={(device) => {
                      const request = ++driverOptionsRequest.current
                      setPrintDevice(device)
                      setDriverChoices({})
                      setDriverOptions([])
                      if (device && IS_MAC)
                        void window.pdfApi
                          .printerOptions(device)
                          .then((options) => {
                            if (request === driverOptionsRequest.current)
                              setDriverOptions(options)
                          })
                          .catch(() => {
                            if (request === driverOptionsRequest.current) setDriverOptions([])
                          })
                    }}
                  />
                </label>
                <div className="pdf-modal-row pdf-print-field">
                  <label className="pdf-print-copies">
                    <span>{t('printCopies')}</span>
                    <input
                      className="pdf-modal-input"
                      type="number"
                      min={1}
                      max={999}
                      value={printCopies}
                      disabled={printDevice === PRINT_SYSTEM_DIALOG}
                      onChange={(e) =>
                        setPrintCopies(
                          Math.min(999, Math.max(1, Math.round(Number(e.target.value)) || 1)),
                        )
                      }
                    />
                  </label>
                  <RibbonCheckbox
                    variant="form"
                    checked={printCollate}
                    disabled={printDevice === PRINT_SYSTEM_DIALOG || printCopies < 2}
                    onChange={setPrintCollate}
                    label={t('printCollate')}
                  />
                </div>
                <label className="pdf-modal-row pdf-print-field">
                  <span>{t('printDuplex')}</span>
                  <Dropdown
                    className="pdf-modal-dd"
                    ariaLabel={t('printDuplex')}
                    value={printDuplex}
                    disabled={printDevice === PRINT_SYSTEM_DIALOG}
                    options={PRINT_DUPLEX_MODES.map((m) => ({
                      value: m,
                      label: t(
                        m === 'simplex'
                          ? 'printDuplexOff'
                          : m === 'longEdge'
                            ? 'printDuplexLong'
                            : 'printDuplexShort',
                      ),
                    }))}
                    onPick={setPrintDuplex}
                  />
                </label>
                {driverOptions.map((group) => (
                  <label key={group.name} className="pdf-modal-row pdf-print-field">
                    <span>{group.translation}</span>
                    <Dropdown
                      className="pdf-modal-dd"
                      ariaLabel={group.translation}
                      value={
                        driverChoices[group.name] ?? group.defaultValue ?? group.values[0] ?? ''
                      }
                      options={group.values.map((v) => ({ value: v, label: v }))}
                      onPick={(v) => setDriverChoices((c) => ({ ...c, [group.name]: v }))}
                    />
                  </label>
                ))}
                <div className="pdf-print-divider" />
                <label className="pdf-modal-row">
                  <input
                    type="radio"
                    name="print-range"
                    checked={printMode === 'all'}
                    onChange={() => {
                      setPrintMode('all')
                      setPrintInvalid(false)
                    }}
                  />
                  <span>{t('printRangeAll')}</span>
                </label>
                <label className="pdf-modal-row">
                  <input
                    type="radio"
                    name="print-range"
                    checked={printMode === 'current'}
                    onChange={() => {
                      setPrintMode('current')
                      setPrintInvalid(false)
                    }}
                  />
                  <span>
                    {t('printRangeCurrent')} ({printCurrentPage})
                  </span>
                </label>
                <label className="pdf-modal-row">
                  <input
                    type="radio"
                    name="print-range"
                    checked={printMode === 'custom'}
                    onChange={() => setPrintMode('custom')}
                  />
                  <span>{t('printRangeCustom')}</span>
                </label>
                {printMode === 'custom' && (
                  <input
                    className={`pdf-modal-input${printInvalid ? ' invalid' : ''}`}
                    value={printInput}
                    placeholder={t('printRangeHint')}
                    autoFocus
                    onChange={(e) => {
                      setPrintInput(e.target.value)
                      setPrintInvalid(false)
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') confirmPrint()
                    }}
                  />
                )}
                <label className="pdf-modal-row pdf-print-field">
                  <span>{t('printSubset')}</span>
                  <Dropdown<PageParity>
                    className="pdf-modal-dd"
                    ariaLabel={t('printSubset')}
                    value={printParity}
                    options={[
                      { value: 'all', label: t('printSubsetAll') },
                      { value: 'odd', label: t('printSubsetOdd') },
                      { value: 'even', label: t('printSubsetEven') },
                    ]}
                    onPick={(v) => {
                      setPrintParity(v)
                      setPrintInvalid(false)
                    }}
                  />
                </label>
                {printInvalid && printMode !== 'custom' && (
                  <div className="pdf-modal-hint pdf-print-empty">{t('printSubsetEmpty')}</div>
                )}
              </PdfModal>
            )}
            {mergePagesDlg && (
              <PdfModal
                size="sm"
                title={t('mergePages')}
                description={t('mergePagesHint', { total: pageCount })}
                onClose={() => setMergePagesDlg(false)}
                footer={
                  <>
                    <button
                      type="button"
                      className="as-v2-btn"
                      onClick={() => setMergePagesDlg(false)}
                    >
                      {t('cancel')}
                    </button>
                    <button
                      type="button"
                      className="as-v2-btn is-primary"
                      onClick={confirmMergePages}
                    >
                      {t('ok')}
                    </button>
                  </>
                }
              >
                <label className="pdf-modal-row">
                  <span>{t('mergePagesCount')}</span>
                  <input
                    className={`pdf-modal-input${mergeCountInvalid ? ' invalid' : ''}`}
                    value={mergeCount}
                    autoFocus
                    onChange={(e) => {
                      setMergeCount(e.target.value)
                      setMergeCountInvalid(false)
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') confirmMergePages()
                    }}
                  />
                </label>
                <div className="pdf-modal-row">
                  <span>{t('mergePagesSeq')}</span>
                  <label className="pdf-modal-check">
                    <input
                      type="radio"
                      name="merge-seq"
                      checked={mergeDirection === 'horizontal'}
                      onChange={() => setMergeDirection('horizontal')}
                    />
                    {t('seqHorizontal')}
                  </label>
                  <label className="pdf-modal-check">
                    <input
                      type="radio"
                      name="merge-seq"
                      checked={mergeDirection === 'vertical'}
                      onChange={() => setMergeDirection('vertical')}
                    />
                    {t('seqVertical')}
                  </label>
                </div>
                <RibbonCheckbox
                  variant="form"
                  checked={mergeSeparator}
                  onChange={setMergeSeparator}
                  label={t('mergePagesSeparator')}
                />
              </PdfModal>
            )}
            {replaceDlg && (
              <PdfModal
                size="sm"
                title={t('replacePages')}
                onClose={() => setReplaceDlg(false)}
                footer={
                  <>
                    <button
                      type="button"
                      className="as-v2-btn"
                      onClick={() => setReplaceDlg(false)}
                    >
                      {t('cancel')}
                    </button>
                    <button type="button" className="as-v2-btn is-primary" onClick={confirmReplace}>
                      {t('ok')}
                    </button>
                  </>
                }
              >
                <input
                  className={`pdf-modal-input${replaceInvalid ? ' invalid' : ''}`}
                  value={replaceInput}
                  placeholder={t('replaceRangeHint', { total: pageCount })}
                  autoFocus
                  onChange={(e) => {
                    setReplaceInput(e.target.value)
                    setReplaceInvalid(false)
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') confirmReplace()
                  }}
                />
              </PdfModal>
            )}
            {pageSizeDlg && (
              <PdfModal
                size="sm"
                title={t('pageSize')}
                description={t('pageSizeHint', { total: pageCount })}
                onClose={() => setPageSizeDlg(false)}
                footer={
                  <button type="button" className="as-v2-btn" onClick={() => setPageSizeDlg(false)}>
                    {t('cancel')}
                  </button>
                }
              >
                <div className="merge-pages-options">
                  {PAPER_SIZES.slice(0, 3).map((p) => (
                    <button
                      type="button"
                      key={p.label}
                      className="as-v2-btn"
                      onClick={() => applyPageSize(p.w, p.h)}
                    >
                      {p.label}
                    </button>
                  ))}
                </div>
                <div className="merge-pages-options">
                  {PAPER_SIZES.slice(3).map((p) => (
                    <button
                      type="button"
                      key={p.label}
                      className="as-v2-btn"
                      onClick={() => applyPageSize(p.w, p.h)}
                    >
                      {p.label}
                    </button>
                  ))}
                </div>
              </PdfModal>
            )}
            {splitPagesDlg && (
              <PdfModal
                size="sm"
                title={t('splitPages')}
                description={t('splitPagesHint', { total: pageCount })}
                onClose={() => setSplitPagesDlg(false)}
                footer={
                  <button
                    type="button"
                    className="as-v2-btn"
                    onClick={() => setSplitPagesDlg(false)}
                  >
                    {t('cancel')}
                  </button>
                }
              >
                <div className="merge-pages-options">
                  {([2, 4, 9] as const).map((n) => (
                    <button
                      type="button"
                      key={n}
                      className="as-v2-btn"
                      onClick={() => runSplitPages(n)}
                    >
                      {t('splitNLabel', { n })}
                    </button>
                  ))}
                </div>
              </PdfModal>
            )}
            {pageCropDlg && (
              <CropDialog
                t={t}
                title={t('cropPages')}
                image={pageCropDlg.png}
                extraFooter={
                  <RibbonCheckbox
                    variant="form"
                    checked={cropAllPages}
                    onChange={setCropAllPages}
                    label={t('cropAllPages')}
                  />
                }
                onApply={(_png, crop) => confirmPageCrop(crop)}
                onCancel={() => setPageCropDlg(null)}
              />
            )}
          </div>

          <footer className="status-bar">
            <div className="status-left">
              <span className="status-item">
                {t('appPageOf', { current: currentPage, total: pageCount })}
              </span>
            </div>
            <div className="status-right">
              <button
                type="button"
                className="zoom-btn"
                data-tip={t('zoomOut')}
                aria-label={t('zoomOut')}
                onClick={zoomOut}
              >
                <V2Icon name="minus" size={12} />
              </button>
              <input
                className="zoom-slider"
                type="range"
                min={MIN_SCALE * 100}
                max={MAX_SCALE * 100}
                step={5}
                value={Math.round(scale * 100)}
                onChange={(e) => applyScale(Number(e.target.value) / 100, null)}
              />
              <button
                type="button"
                className="zoom-btn"
                data-tip={t('zoomIn')}
                aria-label={t('zoomIn')}
                onClick={zoomIn}
              >
                <V2Icon name="plus" size={12} />
              </button>
              <span className="zoom-value">{Math.round(scale * 100)}%</span>
            </div>
          </footer>
        </div>
      </div>
    </div>
  )
}
