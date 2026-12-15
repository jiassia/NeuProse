import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import type {
  GroupRenderNode,
  RenderNode,
  RenderSlide,
  ShapeRenderNode,
  ChartRenderNode,
  PictureRenderNode,
  TableRenderNode,
} from '@neuprose/pptx-render'
import { animGalleryKind } from './animation-play'
import { handleSlidesControl, type ControlRequest } from './control'
import type {
  AiSettings,
  AnimEffectKind,
  AnimationItem,
  AttachmentMeta,
  EditChartOp,
  EditParagraph,
  EditStrokeOp,
  EditTableStyleOp,
  GetLayoutsResult,
  GradientFillSpec,
  InsertKind,
  LinkTargetOp,
  MasterPartItem,
  NativeDraftPreview as NativeDraftPreviewData,
  PasteSlideMode,
  SectionInfo,
  SetEffectsPatch,
  SlideComment,
  TransitionKind,
} from '../shared/ipc'
import { baseName } from '../shared/base-name'
import { mergeBroadcastUpdate, mergeSlideUpdate, setDeckRefresh } from '../shared/slide-update'
import { SlideCanvas, selectionChromeColor, type SlideCanvasHandle } from './SlideCanvas'
import { tableCellOverlayBox } from './table-hit'
import { ZOOM_PREVIEW_EVENT } from './zoom-preview'
import { ZOOM_MAX, ZOOM_MIN, clampZoom, nextPreset, notchStep, prevPreset } from './zoom-steps'
import type { DrawRect } from './draw-shape'
import { paragraphsBlank } from './textbox-insert'
import { SlideThumb } from './SlideThumb'
import { useVisibleThumbs } from './use-visible-thumbs'
import { MasterView } from './MasterView'
import {
  TextEditOverlay,
  firstFontFamily,
  liveAlign,
  liveBulletChar,
  liveRtl,
} from './TextEditOverlay'
import { CropOverlay } from './CropOverlay'
import { assertSlideImagesReady, collectSlideImageUrls, createImageLoader, missingSlideImages } from './image-loader'
import { runHeadlessPdfExport } from './headless-export'
import { syncPrivateFonts } from './doc-fonts'
import { toPickerHex } from './color-input'
import { InkOverlay } from './InkOverlay'
import { inkNodesOf, type InkStroke, type InkTool } from './ink'
import { loadInkPresets, saveInkPresets, type InkPreset } from './ink-presets'
import type { SlideThemePreset } from './themes'
import { captureAnnotatedSlidePng } from './annotated-capture'
import { Ribbon, type FormatCmd, type SlidesViewMode } from './components/Ribbon'
import {
  contextElementTypeForNode,
  type ContextElementType,
  type ContextTab,
  type ContextTabRequest,
} from './components/context-tabs'
import { SlideShowView } from './components/SlideShowView'
import type { NarrationTake } from './narration/use-recording'
import { IconNotes, IconPlayBoxed } from './components/icons'
import { PresenterView } from './components/PresenterView'
import { CustomShowDialog } from './components/CustomShowDialog'
import { PrintDialog } from './components/PrintDialog'
import { FindReplaceDialog } from './components/FindReplaceDialog'
import { SlideEvidenceBar, SlideSourcePractice } from './components/SlideSourcePractice'
import { ResearchDemoGuide } from './components/ResearchDemoGuide'
import { estimateNotesSeconds } from '../shared/speaking-plan'
import { formatClock, type CustomShow } from './slideshow-utils'
import { ContextMenu } from './components/ContextMenu'
import { ShapeGalleryPopover } from './components/ShapeGalleryPopover'
import { PasteOptionsFloater } from './components/PasteOptionsFloater'
import {
  AiAskPopover,
  type AnchorRect,
  type AskTarget,
} from './components/AiAskPopover'
import {
  anchorId,
  buildSelectionInstruction,
  describeNode,
  EDIT_QUEUE_MAX,
  resolveQueueItem,
  type EditQueueItem,
} from './ai/edit-queue'
import { FormatBackgroundPane, type BgPaneOp } from './components/FormatBackgroundPane'
import { FormatPane } from './components/FormatPane'
import { CommentsPane } from './components/CommentsPane'
import { AnimationPane } from './components/AnimationPane'
import { AnimPreviewOverlay } from './components/AnimatedSlide'
import { EquationDialog, HeaderFooterDialog, LinkDialog } from './components/InsertDialogs'
import { EquationSourceEditor } from './EquationSourceEditor'
import { RedactDialog } from './components/RedactDialog'
import { ZoomDialog } from './components/ZoomDialog'
import { SlideSizeDialog } from './components/SlideSizeDialog'
import { defaultNewSlideSize } from './slide-size'
import { CutoutDialog } from './components/CutoutDialog'
import {
  V2Icon,
  createWheelPager,
  createZoomWheelClassifier,
  useAutoSavePref,
  type AiScopeQuoteData,
  type WordArtPreset,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  useAiSidebarEnabled,
} from '@neuprose/ui'
import type { ChartPresetDef, IconDef, SmartArtDef } from './insert-presets'
import { ToastHost } from './components/toast'
import { showToast } from './components/toast-bus'
import { t, useI18n } from './i18n/locale'
import { Layers } from 'lucide-react'
import { SlideLayerPreview } from './ai/SlideLayerPreview'
import { AiPanel } from './ai/AiPanel'
import { NativeDraftPreview } from './ai/NativeDraftPreview'
import { useAgentSidebarResize } from './ai/useAgentSidebarResize'
import { SlidesStreamOverlay } from './ai/SlidesStreamOverlay'
import { findSelectionNode, nodeSelectionText, remapSelectedText, selectedTextForModel, selectionLabel, selectionOffsets, selectionRedactionFingerprint, slideSelectionQuoteKind } from './ai/selection-quote'
import { captureSlideTextPreview, nodeHasPreviewRedaction, prepareSlidePreviewExcerpt, selectedPreviewNodes, type SlideTextPreviewData } from './ai/selection-preview'
import { SlideObjectPreview, SlidePreviewUnavailable, SlideTextPreview } from './ai/selection-preview-view'
import { captureAfterTextCommit } from './ai/focus-after-edit'
import { prepareAgentSelectionQuote } from '../../../../packages/agent-runtime/src/ui-contracts'
import { ChartDataDialog } from './components/ChartDataDialog'
import type { BrushFormat } from './format-brush'
import { isTextUndoTarget, shouldRouteHistoryToDeck } from './undo-routing'
import type {
  ActionCtx,
  ChartDataDialogInit,
  CropTargetState,
  CtxMenuState,
  CutoutTargetState,
  EditingCellState,
  EditCaret,
  EditingState,
  HfDialogState,
  LinkDialogState,
  RedactDialogState,
  SlideShowState, TimedRehearsal, DocumentRecording,
  EditPointsState,
  UngroupedSet,
} from './action-context'
import type { PathCmd } from './edit-points'
import { createPreviewTracker, type EditPointsCommit } from './edit-points-actions'
import { FIT_WIDTH } from './app-constants'
import { StageRuler } from './components/StageRuler'
import { formatRulerValue, type RulerUnit } from './ruler-ticks'
import * as fileActions from './file-actions'
import * as clipboardActions from './clipboard-actions'
import * as insertActions from './insert-actions'
import * as model3dActions from './model3d/actions'
import { Model3dTurnHandle } from './model3d/Model3dTurnHandle'
import type { Model3dRotation } from '@neuprose/pptx-engine/model3d'
import { bytesToBase64 } from './insert-actions'
import { classifyDroppedFile, fileExt } from '../shared/media-kinds'
import * as animationActions from './animation-actions'
import * as showActions from './show-actions'
import * as slideActions from './slide-actions'
import * as zoomActions from './zoom-actions'
import { groupSections } from './section-groups'
import * as pictureEditActions from './picture-edit-actions'
import * as redactActions from './redact-actions'
import * as arrangeActions from './arrange-actions'
import * as tableActions from './table-actions'
import * as styleActions from './style-actions'
import { handleGlobalKeydown, slideRailHasFocus } from './keyboard-actions'
import { clickSelection, currentAfterHistory, normalizeSelection } from '../shared/slide-selection'
import {
  notesBaselineAfterFlush,
  notesDraftIndex,
  retargetNotesDraft,
  startNotesDraft,
  type LoadedNotes,
  type NotesDraft,
} from '../shared/notes-draft'
import { useEscOverlay, useEscOverlayOpen } from './esc-overlay'
import { buildCtxItems } from './context-menu-items'
import { isMac, nextSelection } from './platform-modifiers'
import * as placeholderNav from './placeholder-nav'

const PREVIEWABLE_TRANSITIONS: TransitionKind[] = [
  'morph',
  'fade',
  'push',
  'wipe',
  'split',
  'circle',
  'cover',
  'pull',
  'dissolve',
  'zoom',
]

const THUMBS_W_KEY = 'ai-slides-thumbs-width'
const THUMBS_W_DEFAULT = 120
const THUMBS_W_MIN = 110

function clampThumbsW(w: number): number {
  return Math.min(Math.max(w, THUMBS_W_MIN), Math.min(400, Math.round(window.innerWidth * 0.4)))
}

function loadThumbsW(): number {
  const saved = Number(localStorage.getItem(THUMBS_W_KEY))
  return Number.isFinite(saved) && saved > 0 ? clampThumbsW(saved) : THUMBS_W_DEFAULT
}

function outlineOf(s: RenderSlide): { title: string; lines: string[] } {
  const texts: Array<{ y: number; fontSize: number; text: string }> = []
  const walk = (nodes: readonly RenderNode[]) => {
    for (const n of nodes) {
      if ((n.type === 'shape' || n.type === 'text') && n.text?.lines?.length) {
        const text = n.text.lines
          .map((l) => l.runs.map((r) => r.text).join(''))
          .join(' ')
          .replace(/\s+/g, ' ')
          .trim()
        if (text) {
          texts.push({
            y: n.box?.y ?? 0,
            fontSize: n.text.lines[0]?.runs[0]?.fontSizePx ?? 0,
            text,
          })
        }
      }
      if (n.type === 'group' && Array.isArray(n.children)) walk(n.children)
    }
  }
  walk(s.nodes)
  if (texts.length === 0) return { title: '', lines: [] }
  const title = [...texts].sort((a, b) => b.fontSize - a.fontSize || a.y - b.y)[0]!
  const lines = texts
    .filter((t) => t !== title)
    .sort((a, b) => a.y - b.y)
    .map((t) => t.text)
  return { title: title.text, lines }
}

function collectFontRuns(
  node: RenderNode,
  scale: number,
  out: Array<{ family: string; sizePt: number }>,
) {
  const pushLayout = (text?: {
    lines: Array<{
      runs: Array<{ fontFamily: string; srcFontFamily?: string; fontSizePx: number }>
    }>
    fontScale?: number
  }) => {
    const norm = scale * (text?.fontScale ?? 1) || 1
    for (const line of text?.lines ?? [])
      for (const run of line.runs)
        out.push({

          family: run.srcFontFamily ?? run.fontFamily,
          sizePt: Math.round((((run.fontSizePx / norm) * 72) / 96) * 2) / 2,
        })
  }
  if (node.type === 'shape' || node.type === 'text') pushLayout(node.text)
  else if (node.type === 'table') for (const cell of node.cells) pushLayout(cell.text)
  else if (node.type === 'group')
    for (const child of node.children) collectFontRuns(child, scale, out)
}

function collectBodyBulletChars(
  text:
    | {
        lines: Array<{
          runs: Array<{ text: string; isBullet?: boolean; image?: string; numType?: string }>
          paraStart?: boolean
        }>
      }
    | undefined,
  out: Set<string>,
) {
  if (!text) return
  if (!text.lines.length) {
    out.add('')
    return
  }
  for (let i = 0; i < text.lines.length;) {
    let j = i + 1
    while (j < text.lines.length && !text.lines[j]!.paraStart) j++
    const bullet = text.lines
      .slice(i, j)
      .flatMap((l) => l.runs)
      .find((r) => r.isBullet)
    out.add(
      bullet
        ? bullet.image
          ? '#img'
          : bullet.numType
            ? `#num:${bullet.numType}`
            : bullet.text.trim()
        : '',
    )
    i = j
  }
}

function collectBulletChars(node: RenderNode, out: Set<string>) {
  if (node.type === 'shape' || node.type === 'text') collectBodyBulletChars(node.text, out)
  else if (node.type === 'table')
    for (const cell of node.cells) collectBodyBulletChars(cell.text, out)
  else if (node.type === 'group') for (const child of node.children) collectBulletChars(child, out)
}

type ParaAlign = 'left' | 'center' | 'right' | 'justify'

function collectBodyAligns(
  text: { lines: Array<{ align?: ParaAlign; paraStart?: boolean }> } | undefined,
  out: Set<ParaAlign>,
) {
  if (!text) return
  if (!text.lines.length) {
    out.add('left')
    return
  }
  for (const line of text.lines) if (line.paraStart) out.add(line.align ?? 'left')
}

function collectAligns(node: RenderNode, out: Set<ParaAlign>) {
  if (node.type === 'shape' || node.type === 'text') collectBodyAligns(node.text, out)
  else if (node.type === 'table') for (const cell of node.cells) collectBodyAligns(cell.text, out)
  else if (node.type === 'group') for (const child of node.children) collectAligns(child, out)
}

function collectBodyRtls(
  text: { lines: Array<{ rtl?: boolean; paraStart?: boolean }> } | undefined,
  out: Set<boolean>,
) {
  if (!text) return
  if (!text.lines.length) {
    out.add(false)
    return
  }
  for (const line of text.lines) if (line.paraStart) out.add(line.rtl === true)
}

function collectRtls(node: RenderNode, out: Set<boolean>) {
  if (node.type === 'shape' || node.type === 'text') collectBodyRtls(node.text, out)
  else if (node.type === 'table') for (const cell of node.cells) collectBodyRtls(cell.text, out)
  else if (node.type === 'group') for (const child of node.children) collectRtls(child, out)
}

function thumbBox(slide: RenderSlide, width: number) {
  return { width, height: (slide.heightPx * width) / slide.widthPx }
}

// Insertions can occur anywhere, including before the selected slide.
// Follow stable OOXML parts rather than animating the last N thumbnails.
function useThumbnailEntry(slides: RenderSlide[], list: React.RefObject<HTMLDivElement | null>, path: string | null) {
  const previous = useRef({ slides, path })
  useLayoutEffect(() => {
    const before = previous.current
    previous.current = { slides, path }
    const root = list.current
    if (!root || before.path !== path || !before.slides.length || before.slides.length >= slides.length ||
        window.matchMedia?.('(prefers-reduced-motion: reduce)').matches) return
    const known = new Set(before.slides.map(item => item.partPath))
    let order = 0
    for (const thumb of root.querySelectorAll<HTMLElement>('.thumb[data-index]')) {
      const part = slides[Number(thumb.dataset.index)]?.partPath
      if (!part || known.has(part)) continue
      thumb.animate?.(
        [{ transform: 'translateY(7px)', opacity: 0.6 }, { transform: 'none', opacity: 1 }],
        { duration: 240, delay: Math.min(order++, 6) * 32, easing: 'cubic-bezier(.2,.82,.2,1)', fill: 'backwards' },
      )
    }
  }, [slides, list, path])
}

export function App() {
  const { lang } = useI18n()
  const [slides, setSlides] = useState<RenderSlide[]>([])
  const [nativeDraftPreview, setNativeDraftPreview] = useState<NativeDraftPreviewData | null>(null)
  const nativeDraftPreviewRef = useRef<NativeDraftPreviewData | null>(null)
  nativeDraftPreviewRef.current = nativeDraftPreview
  useEffect(() => window.slidesApi.onNativeDraftPreview?.(setNativeDraftPreview), [])
  const [layerSlide, setLayerSlide] = useState<RenderSlide | null>(null)
  const layerTrigger = useRef<HTMLButtonElement>(null)
  const closeLayers = useCallback(() => {
    setLayerSlide(null)
    layerTrigger.current?.focus({ preventScroll: true })
  }, [])

  useEffect(() => {
    if (slides.length) void syncPrivateFonts()
  }, [slides])
  const [path, setPath] = useState<string | null>(null)

  const [missingFonts, setMissingFonts] = useState<string[]>([])
  const [fontBannerBusy, setFontBannerBusy] = useState(false)
  const missingFontsDismissed = useRef(false)
  const refreshMissingFonts = useCallback(() => {
    if (missingFontsDismissed.current) return
    window.slidesApi
      .fontMissing?.()
      .then((m) => setMissingFonts(m ?? []))
      .catch(() => {})
  }, [])
  const hasSlides = slides.length > 0
  useEffect(() => {
    missingFontsDismissed.current = false
    if (hasSlides) refreshMissingFonts()
  }, [path, hasSlides, refreshMissingFonts])

  useEffect(
    () =>
      window.slidesApi.onFontsChanged?.(() => {
        void syncPrivateFonts()
        refreshMissingFonts()
      }),
    [refreshMissingFonts],
  )
  const downloadMissingFonts = useCallback(async () => {
    setFontBannerBusy(true)
    try {
      for (const f of missingFonts) await window.slidesApi.fontDownload?.(f)
    } finally {
      setFontBannerBusy(false)
      refreshMissingFonts()
    }
  }, [missingFonts, refreshMissingFonts])

  const [aiPanelKey, setAiPanelKey] = useState(0)
  useEffect(() => { setNativeDraftPreview(null) }, [aiPanelKey])

  const [defaultFont, setDefaultFont] = useState<string | null>(null)
  const [current, setCurrent] = useState(0)
  const [slideSelRaw, setSelectedSlides] = useState<number[]>([0])
  const [selectedIds, setSelectedIds] = useState<string[]>([])

  const [enteredGroupId, setEnteredGroupId] = useState<string | null>(null)
  const [ungroupedSets, setUngroupedSets] = useState<UngroupedSet[]>([])
  const [contextTabRequest, setContextTabRequest] = useState<ContextTabRequest | null>(null)
  const openContextTab = useCallback(
    (tab: ContextTab) => setContextTabRequest((prev) => ({ tab, seq: (prev?.seq ?? 0) + 1 })),
    [],
  )
  const [editing, setEditing] = useState<EditingState | null>(null)
  const [editingCell, setEditingCell] = useState<EditingCellState | null>(null)
  const [agentDirtyEditor, setAgentDirtyEditor] = useState<EditingState | EditingCellState | null>(null)
  const reportEditorDirty = useCallback((session: EditingState | EditingCellState, changed: boolean) => {
    setAgentDirtyEditor((previous) => changed ? session : previous === session ? null : previous)
  }, [])
  const [agentTextSelection, setAgentTextSelection] = useState<{
    partPath: string
    id: string
    text: string
    raw: string
    start: number
    end: number
    redaction: string
    node: RenderNode
    preview: SlideTextPreviewData | null
    cell?: { row: number; col: number } | undefined
  } | null>(null)
  const [insertedQuote, setInsertedQuote] = useState<{
    focusToken: string; label: string; excerpt: string; preview: React.ReactNode
    deck: RenderSlide[]; documentKey: number
  } | null>(null)
  const insertEpoch = useRef(0)
  const dismissQuote = useCallback(() => { insertEpoch.current++; setInsertedQuote(null) }, [])
  const activeQuote = insertedQuote?.documentKey === aiPanelKey && insertedQuote.deck === slides ? insertedQuote : null
  useEffect(() => {
    if (!insertedQuote) return
    if (!activeQuote) { dismissQuote(); return }
    const timer = setTimeout(dismissQuote, 5 * 60_000)
    return () => clearTimeout(timer)
  }, [activeQuote, insertedQuote, dismissQuote])

  const [editQueue, setEditQueue] = useState<EditQueueItem[]>([])

  const [drawKind, setDrawKind] = useState<InsertKind | null>(null)

  const ctxRef = useRef<ActionCtx>(null as unknown as ActionCtx)
  const [zoom, setZoom] = useState(1)

  const stageScaleRef = useRef<HTMLDivElement | null>(null)
  const stageRelRef = useRef<HTMLDivElement | null>(null)
  const zoomBoxRef = useRef<HTMLDivElement | null>(null)
  const [scaleBox, setScaleBox] = useState<{ w: number; h: number } | null>(null)
  const [dirty, setDirty] = useState(false)
  const [status, setStatus] = useState('')

  useEffect(() => {
    if (!status) return
    const t = window.setTimeout(() => setStatus(''), 4000)
    return () => window.clearTimeout(t)
  }, [status])
  const [showThumbs, setShowThumbs] = useState(true)
  const agentSidebarResize = useAgentSidebarResize()

  const [thumbsW, setThumbsW] = useState(loadThumbsW)
  const thumbsListRef = useRef<HTMLDivElement | null>(null)
  useThumbnailEntry(slides, thumbsListRef, path)

  useEffect(() => {
    const onResize = () => setThumbsW((w) => clampThumbsW(w))
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])

  const startThumbsResize = (e: React.PointerEvent<HTMLDivElement>) => {
    e.preventDefault()
    const list = thumbsListRef.current
    if (!list) return
    const left = list.getBoundingClientRect().left
    document.body.style.cursor = 'col-resize'
    document.body.style.userSelect = 'none'
    let w = thumbsW
    let raf = 0
    const onMove = (ev: PointerEvent) => {
      w = clampThumbsW(ev.clientX - left)
      if (!raf)
        raf = requestAnimationFrame(() => {
          raf = 0
          setThumbsW(w)
        })
    }
    const onUp = () => {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', onUp)
      if (raf) cancelAnimationFrame(raf)
      document.body.style.cursor = ''
      document.body.style.userSelect = ''
      setThumbsW(w)
      localStorage.setItem(THUMBS_W_KEY, String(Math.round(w)))
    }
    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', onUp)
  }
  const [autoSave, setAutoSave] = useAutoSavePref('ai-slides-auto-save', window.slidesApi)
  useEffect(() => {
    window.slidesApi.setAutoSavePref?.(autoSave)
  }, [autoSave])
  const [showAi, setShowAi] = useState(
    () =>
      aiPanelInitiallyOpen('ai-slides-show-ai') &&
      localStorage.getItem('ai-slides-show-ai') === '1',
  )

  const aiSidebarEnabled = useAiSidebarEnabled(setShowAi)
  const [showFormat, setShowFormat] = useState(false)
  const [showBgFormat, setShowBgFormat] = useState(false)
  const [aiSettings, setAiSettings] = useState<AiSettings | null>(null)
  const [aiPreset, setAiPreset] = useState<{
    text: string
    nonce: number
    autoRun?: boolean
    displayText?: string
    attachments?: AttachmentMeta[]
    slideShot?: boolean
  } | null>(null)
  const [_recent, setRecent] = useState<string[]>([])
  const consumePendingRef = useRef<ReturnType<typeof window.slidesApi.consumePendingOpen> | null>(
    null,
  )
  const bootHandledRef = useRef(false)
  const [images, setImages] = useState<Map<string, HTMLImageElement>>(new Map())
  const imagesRef = useRef(images)
  imagesRef.current = images
  const imageLoaderRef = useRef<ReturnType<typeof createImageLoader> | null>(null)

  useEffect(() => {
    return window.slidesApi.onCaptureAnnotatedSlideRequest?.((req) => {
      void captureAnnotatedSlidePng(req.slide, imagesRef.current, req.options)
        .then((output) => {
          window.slidesApi.replyCaptureAnnotatedSlide?.({
            requestId: req.requestId,
            ok: true,
            output,
          })
        })
        .catch((error) => {
          window.slidesApi.replyCaptureAnnotatedSlide?.({
            requestId: req.requestId,
            ok: false,
            error: error instanceof Error ? error.message : String(error),
          })
        })
    })
  }, [])

  const committedExportContextRef = useRef<ActionCtx | null>(null)
  const [hasClipboard, setHasClipboard] = useState(false)

  useEffect(() => {
    const probe = () => void window.slidesApi.clipboardProbe().then(setHasClipboard)
    probe()
    window.addEventListener('focus', probe)
    return () => window.removeEventListener('focus', probe)
  }, [])
  const [transition, setTransition] = useState<TransitionKind>('none')

  const [animations, setAnimations] = useState<AnimationItem[]>([])
  const [showAnimPane, setShowAnimPane] = useState(false)

  const [selAnim, setSelAnim] = useState(-1)

  const [animPreview, setAnimPreview] = useState(0)

  const [hoverAnim, setHoverAnim] = useState<{ nonce: number; items: AnimationItem[] } | null>(null)
  const [inkTool, setInkTool] = useState<InkTool>('select')
  const [inkPresets, setInkPresets] = useState<InkPreset[]>(loadInkPresets)
  const [inkActiveId, setInkActiveId] = useState(() => loadInkPresets()[0]!.id)
  const inkActive = inkPresets.find((p) => p.id === inkActiveId) ?? inkPresets[0]!
  const onInkPresets = useCallback((next: InkPreset[]) => {
    setInkPresets(next)
    saveInkPresets(next)
  }, [])
  const [ctxMenu, setCtxMenu] = useState<CtxMenuState>(null)

  const [shapeGalleryAt, setShapeGalleryAt] = useState<{
    targetId: string
    x: number
    y: number
  } | null>(null)

  const [sections, setSections] = useState<SectionInfo[]>([])
  const [collapsedSecs, setCollapsedSecs] = useState<Set<string>>(new Set())
  const [renamingSec, setRenamingSec] = useState<{ id: string; value: string } | null>(null)
  const stageWrapRef = useRef<HTMLDivElement | null>(null)
  const [stageViewportSize, setStageViewportSize] = useState({ w: 0, h: 0 })

  const [viewMode, setViewMode] = useState<SlidesViewMode>('normal')

  useEffect(() => {
    thumbsListRef.current?.querySelector('.thumb.active')?.scrollIntoView({ block: 'nearest' })
  }, [current, showThumbs, viewMode])
  const [masterItems, setMasterItems] = useState<MasterPartItem[] | null>(null)

  const [slideShow, setSlideShow] = useState<SlideShowState | null>(null)

  const [presenter, setPresenter] = useState<{ startAt: number } | null>(null)

  const [customShows, setCustomShows] = useState<CustomShow[]>([])
  const [customShowDlgOpen, setCustomShowDlgOpen] = useState(false)
  const [findOpen, setFindOpen] = useState(false)

  const [pendingRehearse, setPendingRehearse] = useState<TimedRehearsal | null>(null)
  const [pendingRecording, setPendingRecording] = useState<DocumentRecording | null>(null)
  const [showRuler, setShowRuler] = useState(false)
  const [showGrid, setShowGrid] = useState(false)
  const [showGuides, setShowGuides] = useState(false)
  const [formatSizeNonce, setFormatSizeNonce] = useState(0)

  const [guides, setGuides] = useState<Array<{ axis: 'v' | 'h'; pos: number }>>([
    { axis: 'v', pos: 0.5 },
    { axis: 'h', pos: 0.5 },
  ])

  const [showNotes, setShowNotes] = useState(true)
  const [notesText, setNotesText] = useState('')
  const estimatedNotesSeconds = useMemo(() => estimateNotesSeconds(notesText), [notesText])

  const notesDraftRef = useRef<NotesDraft | null>(null)
  const notesWriteRef = useRef<Promise<void> | null>(null)

  const notesLoadedRef = useRef<LoadedNotes | null>(null)

  const [notesHeight, setNotesHeight] = useState(100)
  const notesDragRef = useRef<{ startY: number; startH: number } | null>(null)

  const startNotesDrag = useCallback((e: React.MouseEvent, startH: number) => {
    e.preventDefault()
    notesDragRef.current = { startY: e.clientY, startH }
    const onMove = (ev: MouseEvent) => {
      const d = notesDragRef.current
      if (!d) return
      const raw = d.startH - (ev.clientY - d.startY)
      if (raw < 20) {
        setShowNotes(false)
        if (d.startH >= 30) setNotesHeight(Math.max(30, Math.min(480, d.startH)))
      } else {
        setShowNotes(true)
        setNotesHeight(Math.max(30, Math.min(480, raw)))
      }
    }
    const onUp = () => {
      notesDragRef.current = null
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', onUp)
    }
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', onUp)
  }, [])

  const [comments, setComments] = useState<SlideComment[]>([])
  const [showComments, setShowComments] = useState(false)
  const [commentsFocusNonce, setCommentsFocusNonce] = useState(0)

  const [annotationsNonce, setAnnotationsNonce] = useState(0)

  const [linkDialog, setLinkDialog] = useState<LinkDialogState | null>(null)
  const [redactDialog, setRedactDialog] = useState<RedactDialogState | null>(null)
  const [hfDialog, setHfDialog] = useState<HfDialogState | null>(null)
  const [eqDialogOpen, setEqDialogOpen] = useState(false)
  const [zoomDialog, setZoomDialog] = useState<zoomActions.ZoomMode | null>(null)

  const [slideSizeDialog, setSlideSizeDialog] = useState<{ cx: number; cy: number } | null>(null)
  const recorderRef = useRef<{ rec: MediaRecorder; stream: MediaStream } | null>(null)
  const [recording, setRecording] = useState(false)

  const [layoutsResult, setLayoutsResult] = useState<GetLayoutsResult | null>(null)

  const [cropTarget, setCropTarget] = useState<CropTargetState | null>(null)
  const [editPointsTarget, setEditPointsTarget] = useState<EditPointsState | null>(null)

  const [cutoutTarget, setCutoutTarget] = useState<CutoutTargetState | null>(null)

  const [brushFormat, setBrushFormat] = useState<BrushFormat | null>(null)

  const [brushMode, setBrushMode] = useState<'once' | 'continuous' | null>(null)

  const slide = slides[current]
  const showLayers = !!layerSlide && layerSlide === slide && !nativeDraftPreview &&
    (viewMode === 'normal' || viewMode === 'outline')
  useEffect(() => {
    if (!showLayers) setLayerSlide(null)
  }, [showLayers])

  const selectedSlides = useMemo(
    () => normalizeSelection(slideSelRaw, current, slides.length),
    [slideSelRaw, current, slides.length],
  )
  useEffect(() => {

    const same =
      selectedSlides.length === slideSelRaw.length &&
      selectedSlides.every((v, k) => v === slideSelRaw[k])
    if (!same) setSelectedSlides(selectedSlides)
  }, [selectedSlides, slideSelRaw])
  const hasDoc = !!slide

  const deckEmpty = useMemo(() => {
    const nodesHaveContent = (nodes: RenderNode[]): boolean =>
      nodes.some((n) => {
        if (n.decoration) return false
        if (n.type === 'group') return nodesHaveContent(n.children)
        if (n.type === 'picture' || n.type === 'table' || n.type === 'chart') return true
        if (n.type === 'shape' || n.type === 'text') {
          const hasText = (n.text?.lines ?? []).some((line) =>
            line.runs.some((run) => run.text.trim() !== ''),
          )

          return hasText || (n.type === 'shape' && !n.placeholder)
        }
        return false
      })
    return slides.every((s) => !nodesHaveContent(s.nodes))
  }, [slides])

  const flushNotes = useCallback(async () => {
    const pending = notesDraftRef.current
    if (!pending) return notesWriteRef.current ?? undefined
    notesDraftRef.current = null
    const prior = notesWriteRef.current
    const write = (async () => {
      if (prior) await prior.catch(() => undefined)
      const ok = await window.slidesApi.setNotes({ slideIndex: pending.index, text: pending.text })
      if (!ok) throw new Error(t('ribbonNotes'))
      const stored = await window.slidesApi.getNotes(pending.index)
      notesLoadedRef.current = notesBaselineAfterFlush(notesLoadedRef.current, pending.index, stored)
    })()
    notesWriteRef.current = write
    try {
      await write
    } catch (error) {
      notesDraftRef.current ??= pending
      setDirty(true)
      const message = t('appStatusSaveFailed', { error: error instanceof Error ? error.message : String(error) })
      setStatus(message)
      showToast(message, 'error')
      throw error
    } finally {
      if (notesWriteRef.current === write) notesWriteRef.current = null
    }
  }, [])

  const rawFit = useCallback(
    (s?: RenderSlide) => {
      if (!s) return 1
      const el = stageWrapRef.current
      const viewportW =
        el?.clientWidth ||
        stageViewportSize.w ||
        window.innerWidth - (showThumbs ? thumbsW : 0) - (showAi ? 360 : 0)
      const viewportH = el?.clientHeight || stageViewportSize.h || window.innerHeight - 150
      const availW = viewportW - 56

      const availH = viewportH - 72
      return Math.min(availW / s.widthPx, availH / s.heightPx)
    },
    [showThumbs, showAi, stageViewportSize.h, stageViewportSize.w, thumbsW],
  )

  const fitZoom = useCallback(
    (s?: RenderSlide) => Math.min(1.5, Math.max(0.1, rawFit(s))),
    [rawFit],
  )

  const stageFitsViewport = !slide || zoom <= rawFit(slide) + 0.001

  const needsFitRef = useRef(false)

  const lastFitRef = useRef<number | null>(null)
  const zoomLiveRef = useRef(1)

  useLayoutEffect(() => {
    zoomLiveRef.current = zoom
  }, [zoom])
  const slideLiveRef = useRef<RenderSlide | undefined>(undefined)
  useEffect(() => {
    slideLiveRef.current = slide
  }, [slide])

  const rawFitRef = useRef(rawFit)
  useEffect(() => {
    rawFitRef.current = rawFit
  }, [rawFit])

  const resetFitScroll = useCallback((z: number) => {
    if (z > rawFitRef.current(slideLiveRef.current) + 0.001) return
    const wrap = stageWrapRef.current
    if (wrap && (wrap.scrollLeft !== 0 || wrap.scrollTop !== 0)) {
      wrap.scrollLeft = 0
      wrap.scrollTop = 0
    }
  }, [])

  useLayoutEffect(() => {
    if (stageFitsViewport) resetFitScroll(zoom)
  }, [stageFitsViewport, zoom, resetFitScroll])

  useLayoutEffect(() => {
    if (!slide || !needsFitRef.current) return
    needsFitRef.current = false
    const z = fitZoom(slide)
    lastFitRef.current = z
    setZoom(z)
  }, [slide, fitZoom])

  useLayoutEffect(() => {
    const el = stageScaleRef.current
    if (!el) {
      setScaleBox(null)
      return
    }
    setScaleBox({ w: el.offsetWidth, h: el.offsetHeight })
  }, [slide?.widthPx, slide?.heightPx])

  const rulerUnit: RulerUnit = lang === 'en' ? 'in' : 'cm'

  const [rulerOrigin, setRulerOrigin] = useState<{ x: number; y: number } | null>(null)
  useLayoutEffect(() => {
    if (!showRuler) return
    const wrap = stageWrapRef.current
    const rel = stageRelRef.current
    if (!wrap || !rel) return
    let raf = 0
    const measure = () => {
      raf = 0
      const w = wrap.getBoundingClientRect()
      const r = rel.getBoundingClientRect()
      const next = { x: r.left - w.left, y: r.top - w.top }
      setRulerOrigin((prev) =>
        prev && Math.abs(prev.x - next.x) < 0.5 && Math.abs(prev.y - next.y) < 0.5 ? prev : next,
      )
    }
    const queue = () => {
      if (!raf) raf = requestAnimationFrame(measure)
    }
    measure()
    wrap.addEventListener('scroll', queue, { passive: true })
    return () => {
      wrap.removeEventListener('scroll', queue)
      if (raf) cancelAnimationFrame(raf)
    }

  }, [showRuler, zoom, stageViewportSize, scaleBox, viewMode, hasDoc])

  const [guidePreview, setGuidePreview] = useState<{ axis: 'v' | 'h'; pos: number } | null>(null)

  const [guideBubble, setGuideBubble] = useState<{ x: number; y: number; text: string } | null>(
    null,
  )

  const guideFracAt = useCallback((axis: 'v' | 'h', client: { x: number; y: number }) => {
    const rect = stageRelRef.current?.getBoundingClientRect()
    if (!rect) return 0
    return axis === 'v' ? (client.x - rect.left) / rect.width : (client.y - rect.top) / rect.height
  }, [])

  useEffect(() => {
    const el = stageWrapRef.current
    if (!hasDoc || !el) return

    let outerBox: { w: number; h: number } | null = null
    const ro = new ResizeObserver(() => {
      const nextSize = { w: el.clientWidth, h: el.clientHeight }
      setStageViewportSize((previous) =>
        previous.w === nextSize.w && previous.h === nextSize.h ? previous : nextSize,
      )
      const prevOuter = outerBox
      outerBox = { w: el.offsetWidth, h: el.offsetHeight }
      const z = fitZoom(slideLiveRef.current)
      const lf = lastFitRef.current
      const inFitMode = lf != null && Math.abs(zoomLiveRef.current - lf) <= 0.001
      if (!inFitMode) {

        if (zoomLiveRef.current <= rawFit(slideLiveRef.current) + 0.001) return
        const outerResized =
          prevOuter != null && (outerBox.w !== prevOuter.w || outerBox.h !== prevOuter.h)
        if (!outerResized) return
      }
      lastFitRef.current = z
      setZoom(z)
    })
    ro.observe(el)
    return () => ro.disconnect()

  }, [hasDoc, fitZoom, rawFit, viewMode])

  const applyOpen = useCallback(
    (result: { path: string; slides: RenderSlide[]; defaultFont?: string } | null) => {
      if (!result) return
      setPendingRehearse(null)
      setPendingRecording(null)
      setSlideShow(null)
      imageLoaderRef.current?.resetFailures()
      dismissQuote()
      setSlides(result.slides)
      setDefaultFont(result.defaultFont ?? null)
      setPath(result.path)
      setCurrent(0)
      setSelectedSlides([0])
      setSelectedIds([])
      setEditing(null)
      setDirty(false)
      setInkTool('select')
      setUngroupedSets([])
      setAiPanelKey((k) => k + 1)

      setEditQueue([])
      setAskState(null)
      needsFitRef.current = true
      setStatus(
        result.path
          ? t('appStatusOpened', {
              name: baseName(result.path),
              count: result.slides.length,
            })
          : t('appStatusNewBlank'),
      )

      void window.slidesApi.getLayouts().then((r) => setLayoutsResult(r))
    },
    [fitZoom],
  )

  const setSelectedId = useCallback((id: string | null, additive = false) => {
    setSelectedIds((prev) => nextSelection(prev, id, additive))
  }, [])

  const enteredGroupNode = useMemo(() => {
    if (!enteredGroupId) return null
    const n = slides[current]?.nodes.find((x) => x.sourceId === enteredGroupId)
    return n?.type === 'group' ? (n as GroupRenderNode) : null
  }, [enteredGroupId, slides, current])
  useEffect(() => {
    if (enteredGroupId && !enteredGroupNode) setEnteredGroupId(null)
  }, [enteredGroupId, enteredGroupNode])

  const findNodeCtx = useCallback(
    (id: string): { node: RenderNode; groupId?: string } | null => {
      const top = slides[current]?.nodes.find((n) => n.sourceId === id)
      if (top) return { node: top }
      const c = enteredGroupNode?.children.find((x) => x.sourceId === id)
      return c ? { node: c, groupId: enteredGroupNode!.sourceId } : null
    },
    [slides, current, enteredGroupNode],
  )

  const agentIds = editing ? [editing.sourceId] : editingCell ? [editingCell.sourceId] : selectedIds
  const agentPartPath = slides[current]?.partPath
  const agentScopeKey = JSON.stringify([agentPartPath, [...agentIds].sort()])
  const agentNodes = (slides[current]?.nodes ?? [])
  const agentTargets = agentIds.map((id) => findSelectionNode(agentNodes, id))
  const textSelection = (editing || editingCell) && agentTextSelection && agentTextSelection.partPath === agentPartPath &&
    agentIds.length === 1 && agentTextSelection.id === agentIds[0] ? agentTextSelection : null
  const textTarget = agentTargets[0]
  let agentText: string | null = null
  if (textSelection && textTarget) {
    if (textTarget.node === textSelection.node &&
        textSelection.redaction === selectionRedactionFingerprint(textTarget.node, textTarget.hidden)) {
      agentText = textSelection.text
    } else {
      const mapped = remapSelectedText(textTarget.node, textSelection.start, textSelection.end, textTarget.hidden, textSelection.cell)
      if (mapped?.raw === textSelection.raw) agentText = mapped.excerpt
    }
  }
  const agentExcerpt = agentText ?? agentTargets.map((hit) => hit ? nodeSelectionText(hit.node, hit.hidden) : '').join('\n')
  const safePreviewExcerpt = prepareSlidePreviewExcerpt(agentExcerpt)
  const showTextPreview = !!textSelection && !!textTarget && !textTarget.hidden &&
    !nodeHasPreviewRedaction(textTarget.node) && textTarget.node === textSelection.node && !!textSelection.preview
  const showObjectPreview = !textSelection && !safePreviewExcerpt.truncated && !!selectedPreviewNodes(agentNodes, agentIds)
  const textFill = textTarget?.node.type === 'shape' || textTarget?.node.type === 'text'
    ? textTarget.node.fill
    : textTarget?.node.type === 'table' && textSelection?.cell
      ? textTarget.node.cells.find((cell) => cell.row === textSelection.cell?.row && cell.col === textSelection.cell?.col)?.fill
      : undefined
  const textPreviewBackground = textFill?.kind === 'solid' ? textFill.color
    : slide?.background.kind === 'solid' ? slide.background.color : undefined
  const activeEditor = editing ?? editingCell
  const quoteKind = slideSelectionQuoteKind({
    hasTextSelection: !!textSelection,
    hasValidSelectedText: !!agentText,
    editing: !!activeEditor,
    editorChanged: !!activeEditor && (agentDirtyEditor === activeEditor || !!editing?.replaceWith),
  })
  const agentQuote = agentPartPath && agentIds.length &&
    agentTargets.every(Boolean) && quoteKind !== null
    ? {
        label: selectionLabel(current, agentIds.length),
        selectionKey: JSON.stringify([aiPanelKey, agentScopeKey, agentText && textSelection ? [textSelection.cell ?? null, textSelection.start, textSelection.end] : null]),
        excerpt: agentExcerpt,
        preview: showTextPreview && textSelection?.preview
          ? <SlideTextPreview preview={textSelection.preview} background={textPreviewBackground} />
          : showObjectPreview
            ? <SlideObjectPreview nodes={agentNodes} ids={agentIds} images={images} excerpt={safePreviewExcerpt.excerpt} />
            : <SlidePreviewUnavailable excerpt={safePreviewExcerpt.excerpt} />,
      }
    : undefined

  const insertSelectionIntoChat = async () => {
    if (!aiSidebarEnabled || !agentPartPath || !agentQuote || !window.slidesApi.captureAgentFocus) return
    dismissQuote()
    const epoch = insertEpoch.current
    const token = crypto.randomUUID()
    const ids = [...new Set(agentIds)]
    const excerpt = prepareAgentSelectionQuote(agentQuote).excerpt
    const capture = { token, partPath: agentPartPath, selectedIds: ids,
      ...(excerpt !== undefined ? { selectionExcerpt: excerpt } : {}),
      ...(excerpt !== undefined && agentText ? { selectionText: excerpt } : {}) }
    let preview = agentQuote.preview
    let verifiedDeck: RenderSlide[] | undefined
    try {
      await captureAfterTextCommit({
        blurEditor: () => {
          const active = document.activeElement
          if (active instanceof HTMLElement && active.classList.contains('slide-text-editor')) active.blur()
        },
        editing: () => ctxRef.current.editingActiveRef.current,
        flushNotes,
        capture: () => {
          const deck = ctxRef.current.slides
          const page = deck.find((item) => item.partPath === agentPartPath)
          if (!page || epoch !== insertEpoch.current) throw new Error('幻灯片引用已失效')
          const currentTargets = ids.map((id) => findSelectionNode(page.nodes, id))
          const target = currentTargets[0]
          if (!target) throw new Error('引用目标已移除')
          if (textSelection) {
            const mapped = remapSelectedText(target.node, textSelection.start, textSelection.end, target.hidden, textSelection.cell)
            if (mapped?.raw !== textSelection.raw || mapped?.excerpt !== agentText) throw new Error('文本引用已更改')
            if (selectionRedactionFingerprint(target.node, target.hidden) !== textSelection.redaction)
              preview = <SlidePreviewUnavailable excerpt={safePreviewExcerpt.excerpt} />
          } else if (currentTargets.some((hit, i) => !hit || hit.node !== agentTargets[i]?.node || hit.hidden !== agentTargets[i]?.hidden)) {
            throw new Error('对象引用已更改')
          }
          verifiedDeck = deck
          return window.slidesApi.captureAgentFocus(capture)
        },
      })
      if (epoch !== insertEpoch.current || verifiedDeck !== ctxRef.current.slides) return
      setInsertedQuote({ focusToken: token, label: agentQuote.label, excerpt: agentQuote.excerpt,
        preview, deck: ctxRef.current.slides, documentKey: aiPanelKey })
      rememberAiPanelOpen('ai-slides-show-ai', true)
      setShowAi(true)
      requestAnimationFrame(() => document.querySelector<HTMLTextAreaElement>('.ai-dock .ai-v3-textarea')?.focus())
    } catch {
      if (epoch === insertEpoch.current) dismissQuote()
    }
  }

  useEffect(() => {
    setAgentTextSelection((previous) =>
      previous && (previous.partPath !== agentPartPath || agentIds.length !== 1 || previous.id !== agentIds[0])
        ? null
        : previous,
    )
  }, [agentScopeKey])

  useEffect(() => {
    const editingId = editing?.sourceId ?? editingCell?.sourceId
    const partPath = slides[current]?.partPath
    if (!editingId || !partPath) return
    const update = () => {
      const root = document.activeElement
      if (!(root instanceof HTMLElement) || !root.classList.contains('slide-text-editor')) return
      const selection = window.getSelection()
      const found = findSelectionNode(slides[current]?.nodes ?? [], editingId)
      const text = selection && found ? selectedTextForModel(selection, root, found.hidden) : null
      const offsets = selection ? selectionOffsets(selection, root) : null
      setAgentTextSelection(text && offsets && found && selection ? {
        partPath, id: editingId, text, raw: selection.getRangeAt(0).toString(), ...offsets,
        redaction: selectionRedactionFingerprint(found.node, found.hidden), node: found.node,
        preview: !found.hidden && !nodeHasPreviewRedaction(found.node) ? captureSlideTextPreview(selection, root, text) : null,
        ...(editingCell ? { cell: { row: editingCell.row, col: editingCell.col } } : {}),
      } : null)
    }
    document.addEventListener('selectionchange', update)
    document.addEventListener('input', update)
    update()
    return () => {
      document.removeEventListener('selectionchange', update)
      document.removeEventListener('input', update)
    }
  }, [editing, editingCell, slides, current])

  const groupIdOf = useCallback(
    (id: string): string | undefined =>
      enteredGroupNode?.children.some((c) => c.sourceId === id)
        ? enteredGroupNode!.sourceId
        : undefined,
    [enteredGroupNode],
  )

  const openDialog = useCallback(async () => {
    const r = await window.slidesApi.openPptx(FIT_WIDTH)
    applyOpen(r)
  }, [applyOpen])

  const editingActiveRef = useRef(false)
  editingActiveRef.current = !!editing || !!editingCell

  const askOpenRef = useRef(false)

  const save = useCallback(
    (quiet = false): Promise<boolean> => fileActions.save(() => ctxRef.current, quiet),
    [],
  )

  useEffect(() => {
    return window.slidesApi.onCloseSaveRequest?.(() => {
      void save().then(
        (ok) => window.slidesApi.reportCloseSaveResult(ok),
        () => window.slidesApi.reportCloseSaveResult(false),
      )
    })
  }, [save])

  const [histState, setHistState] = useState({ canUndo: false, canRedo: false })
  useEffect(() => window.slidesApi.onHistoryChanged?.(setHistState), [])

  const refreshDeck = useCallback(() => {
    void window.slidesApi
      .getRenderSlides()
      .then((slides) => {
        if (slides) setSlides(slides)
      })
      .catch((error) => console.error('Failed to refresh deck:', error))
  }, [])
  useEffect(() => {
    setDeckRefresh(refreshDeck)
    return () => setDeckRefresh(null)
  }, [refreshDeck])
  useEffect(
    () =>
      window.slidesApi.onDeckChanged?.(({ slides: all, order }) => {
        setNativeDraftPreview(null)
        setSlides((current) =>
          order
            ? (mergeBroadcastUpdate(current, { slides: all, order }, refreshDeck) ?? current)
            : all,
        )
        setCurrent((c) => Math.min(c, Math.max(0, (order?.length ?? all.length) - 1)))

        void window.slidesApi.isDirty?.().then((d) => setDirty(!!d))
      }),
    [refreshDeck],
  )

  const mouseDownRef = useRef(false)
  useEffect(() => {
    const down = () => {
      mouseDownRef.current = true
    }
    const up = () => {
      mouseDownRef.current = false
    }
    window.addEventListener('mousedown', down)
    window.addEventListener('mouseup', up)
    return () => {
      window.removeEventListener('mousedown', down)
      window.removeEventListener('mouseup', up)
    }
  }, [])
  useEffect(() => {
    if (!autoSave || !path) return
    let saving = false
    const tick = () => {
      if (saving || editing || editingCell || mouseDownRef.current) return
      void window.slidesApi.isDirty().then((d) => {
        if (!d || saving) return
        saving = true
        void save(true).finally(() => {
          saving = false
        })
      })
    }
    const id = window.setInterval(tick, 30_000)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      window.removeEventListener('blur', tick)
    }
  }, [autoSave, path, editing, editingCell, save])

  const saveAs = useCallback(() => fileActions.saveAs(() => ctxRef.current), [])
  const nameWithAi = useCallback(() => fileActions.nameWithAi(() => ctxRef.current), [])
  const exportImages = useCallback(
    (format: 'png' | 'jpg' = 'png') => fileActions.exportImages(ctxRef.current, format),
    [],
  )
  const exportPdf = useCallback(() => void fileActions.exportPdf(ctxRef.current), [])

  const headlessExportStartedRef = useRef(false)
  useEffect(() => {
    if (headlessExportStartedRef.current) return
    headlessExportStartedRef.current = true
    void (async () => {
      const headlessTarget = await window.slidesApi.consumeHeadlessExport()
      if (!headlessTarget) return
      const report = await runHeadlessPdfExport(
        headlessTarget.outPath,
        () => {

          const deck = committedExportContextRef.current
          const fromFile = typeof deck?.path === 'string' && deck.path !== ''
          const visible = deck && fromFile ? deck.slides.filter((slide) => !slide.hidden) : []
          const missing = deck ? missingSlideImages(visible, deck.images) : []
          return {
            slideCount: fromFile ? visible.length : 0,

            pendingImages: missing.length,
            failedImages: missing.filter((url) => imageLoaderRef.current?.status(url) === 'failed').length,
            failed: deck?.path === '',
          }
        },
        (target) => {
          const deck = committedExportContextRef.current
          if (!deck) throw new Error('Slide export has no committed render snapshot')
          assertSlideImagesReady(deck.slides.filter((slide) => !slide.hidden), deck.images)
          return fileActions.exportPdf(deck, target, { throwOnError: true, rasterPages: headlessTarget.rasterPages })
        },
      )
      window.slidesApi.headlessExportDone(report)
    })()
  }, [])

  const [printDlgOpen, setPrintDlgOpen] = useState(false)

  const inTextField = () => {
    const el = document.activeElement as HTMLElement | null
    return !!el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.isContentEditable)
  }

  const hasDomTextSelection = () => {
    const sel = window.getSelection()
    return !!sel && !sel.isCollapsed
  }

  const applyHistoryResult = useCallback(
    (r: RenderSlide[] | null, current: number, partPath?: string) => {
      if (!r) return
      setSlides(r)
      setCurrent(currentAfterHistory(r, current, partPath))
      setSelectedSlides([])
      setSelectedIds([])
      setEditing(null)
      setPasteFloater(null)
      notesDraftRef.current = null
      setAnnotationsNonce((n) => n + 1)
      void window.slidesApi.isDirty().then(setDirty)
    },
    [],
  )

  const undo = useCallback(async () => {

    const target = document.activeElement as HTMLElement | null
    if (editing || (isTextUndoTarget(target) && !shouldRouteHistoryToDeck(target))) {
      document.execCommand('undo')
      return
    }
    const { current, slide } = ctxRef.current
    applyHistoryResult(await window.slidesApi.undo(), current, slide?.partPath)
  }, [editing, applyHistoryResult])

  const redo = useCallback(async () => {
    const target = document.activeElement as HTMLElement | null
    if (editing || (isTextUndoTarget(target) && !shouldRouteHistoryToDeck(target))) {
      document.execCommand('redo')
      return
    }
    const { current, slide } = ctxRef.current
    applyHistoryResult(await window.slidesApi.redo(), current, slide?.partPath)
  }, [editing, applyHistoryResult])

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.defaultPrevented || e.isComposing || e.keyCode === 229) return
      const target = e.target
      if (nativeDraftPreviewRef.current &&
          (target === document.body || (target instanceof Element && target.closest('.native-draft-preview')))) {
        if (e.key === 'Escape') { e.preventDefault(); setNativeDraftPreview(null) }
        return
      }
      handleGlobalKeydown(ctxRef.current, e)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  const zoomGestureRef = useRef<{
    raf: number
    timer: number
    pending: number | null
    anchor: { x: number; y: number } | null
  }>({
    raf: 0,
    timer: 0,
    pending: null,
    anchor: null,
  })

  const previewZoom = useCallback(
    (next: number | ((current: number) => number), anchor?: { x: number; y: number }) => {
      const g = zoomGestureRef.current
      const target = typeof next === 'function' ? next(g.pending ?? zoomLiveRef.current) : next
      g.pending = clampZoom(target)
      g.anchor = anchor ?? null
      if (!g.raf) {
        g.raf = requestAnimationFrame(() => {
          g.raf = 0
          const scaleEl = stageScaleRef.current
          if (g.pending == null || !scaleEl) return
          const wrap = stageWrapRef.current

          let ax = 0
          let ay = 0
          let px = 0
          let py = 0
          if (wrap) {
            const wr = wrap.getBoundingClientRect()
            ax = anchorClamp(g.anchor?.x, wr.left, wr.right) ?? wr.left + wr.width / 2
            ay = anchorClamp(g.anchor?.y, wr.top, wr.bottom) ?? wr.top + wr.height / 2
            const r = scaleEl.getBoundingClientRect()
            const applied = scaleEl.offsetWidth ? r.width / scaleEl.offsetWidth : 1
            px = (ax - r.left) / applied
            py = (ay - r.top) / applied
          }
          scaleEl.style.transform = `scale(${g.pending})`
          const box = zoomBoxRef.current
          if (box) {

            box.style.width = `${scaleEl.offsetWidth * g.pending}px`
            box.style.height = `${scaleEl.offsetHeight * g.pending}px`
          }

          if (wrap) {
            const r = scaleEl.getBoundingClientRect()
            wrap.scrollLeft += px * g.pending - (ax - r.left)
            wrap.scrollTop += py * g.pending - (ay - r.top)

            resetFitScroll(g.pending)
          }

          window.dispatchEvent(new CustomEvent(ZOOM_PREVIEW_EVENT, { detail: g.pending }))
        })
      }
      window.clearTimeout(g.timer)
      g.timer = window.setTimeout(() => {
        if (g.pending == null) return
        setZoom(g.pending)

        resetFitScroll(g.pending)
        g.pending = null
        g.anchor = null
      }, 150)
    },
    [resetFitScroll],
  )
  useEffect(() => {
    const g = zoomGestureRef.current
    return () => {
      cancelAnimationFrame(g.raf)
      window.clearTimeout(g.timer)
    }
  }, [])

  useEffect(() => {
    const el = stageWrapRef.current
    if (!el) return
    const pager = createWheelPager()
    const zoomWheel = createZoomWheelClassifier()
    const onWheel = (ev: WheelEvent) => {
      if (ev.ctrlKey || ev.metaKey) {
        ev.preventDefault()
        const intent = zoomWheel.feed(ev, ev.timeStamp)
        if (!intent) return
        const anchor = { x: ev.clientX, y: ev.clientY }
        if (intent === 'pinch') {
          const factor = Math.exp(-ev.deltaY * 0.01)
          previewZoom((z) => z * factor, anchor)
        } else {
          const dir = intent === 'zoom-in' ? 1 : -1
          previewZoom((z) => notchStep(z, dir), anchor)
        }
        return
      }

      if (editingActiveRef.current || askOpenRef.current) return
      const fits = zoomLiveRef.current <= rawFitRef.current(slideLiveRef.current) + 0.001
      if (!fits) return
      const flip = pager.feed(ev.deltaY, ev.timeStamp)
      if (flip) setCurrent((c) => Math.min(Math.max(c + flip, 0), slides.length - 1))
    }
    el.addEventListener('wheel', onWheel, { passive: false })
    return () => el.removeEventListener('wheel', onWheel)
  }, [hasDoc, viewMode, previewZoom, slides.length])

  const newBlank = useCallback(async () => {
    const r = await window.slidesApi.newBlank(FIT_WIDTH, defaultNewSlideSize() ?? undefined)
    applyOpen(r)
    return r
  }, [applyOpen])

  useEffect(() => {

    const bootBlank = () =>
      newBlank().catch((err: unknown) => {
        void newBlank().catch(() => {
          showToast(err instanceof Error ? err.message : String(err), 'error')
        })
      })
    const off = window.slidesApi.onOpened((r) => applyOpen(r))
    consumePendingRef.current ??= window.slidesApi.consumePendingOpen(FIT_WIDTH)
    void consumePendingRef.current
      .then((r) => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        if (r) applyOpen(r)
        else void bootBlank()
      })

      .catch(() => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        void bootBlank()
      })
    return off
  }, [applyOpen, newBlank])

  useEffect(
    () =>
      window.slidesApi.onRenamed((p) => {
        setPath(p)
        void window.slidesApi.isDirty().then(setDirty)
      }),
    [],
  )

  useEffect(() => {
    const loadSettings = () => void window.slidesApi.getAiSettings().then(setAiSettings)
    loadSettings()
    return window.slidesApi.onAiSettingsChanged?.(loadSettings)
  }, [])

  useEffect(() => {
    if (slides.length === 0) void window.slidesApi.getRecentFiles().then(setRecent)
  }, [slides.length])

  const toggleAi = useCallback(() => {
    setShowAi((v) => {
      rememberAiPanelOpen('ai-slides-show-ai', !v)
      return !v
    })
  }, [])

  const pushAiPreset = useCallback(
    (
      text: string,
      autoRun = true,
      displayText?: string,
      attachments?: AttachmentMeta[],
      slideShot?: boolean,
      scope?: AiScopeQuoteData,
    ) => {
      setShowAi(() => {
        rememberAiPanelOpen('ai-slides-show-ai', true)
        return true
      })
      setAiPreset({
        text,
        nonce: Date.now(),
        autoRun,
        displayText,
        ...(attachments && attachments.length > 0 ? { attachments } : {}),
        ...(slideShot ? { slideShot } : {}),
        ...(scope ? { scope } : {}),
      })
    },
    [],
  )

  const [askState, setAskState] = useState<{ ids: string[]; itemKey?: string } | null>(null)
  askOpenRef.current = askState !== null

  const askClosedAtRef = useRef(0)

  useEffect(() => {
    setAskState(null)
  }, [current])

  const askTargets = useMemo((): AskTarget[] => {
    if (!askState) return []
    return askState.ids.flatMap((id) => {
      const node = findNodeCtx(id)?.node
      return node ? [{ id: anchorId(node), sourceId: node.sourceId, desc: describeNode(node) }] : []
    })
  }, [askState, findNodeCtx])

  const askScopeQuote = (): AiScopeQuoteData => {
    const text = askTargets
      .map((target) => target.desc.text?.trim() ?? '')
      .filter(Boolean)
      .join(' / ')
    return {
      label: `${t('aiScopeSlide', { n: current + 1 })} · ${t('aiScopeSelection', { count: askTargets.length })}`,
      ...(text ? { text } : {}),
    }
  }

  const selectionRect = useCallback(
    (ids: string[]): AnchorRect | null => {
      const rel = stageRelRef.current
      const slide = slides[current]
      if (!rel || !slide) return null
      const r = rel.getBoundingClientRect()
      const scale = slide.widthPx > 0 ? r.width / slide.widthPx : 1
      let minX = Infinity
      let minY = Infinity
      let maxX = -Infinity
      let maxY = -Infinity
      for (const id of ids) {
        const ctx = findNodeCtx(id)
        if (!ctx) continue

        const parent = ctx.groupId ? findNodeCtx(ctx.groupId)?.node : null
        const ox = parent?.box.x ?? 0
        const oy = parent?.box.y ?? 0
        const b = ctx.node.box
        minX = Math.min(minX, ox + b.x)
        minY = Math.min(minY, oy + b.y)
        maxX = Math.max(maxX, ox + b.x + b.w)
        maxY = Math.max(maxY, oy + b.y + b.h)
      }
      if (!Number.isFinite(minX)) return null

      const view = stageRelRef.current?.closest('.stage-wrap')?.getBoundingClientRect()
      const rect = {
        left: Math.max(r.left + minX * scale, view?.left ?? -Infinity),
        top: Math.max(r.top + minY * scale, view?.top ?? -Infinity),
        right: Math.min(r.left + maxX * scale, view?.right ?? Infinity),
        bottom: Math.min(r.top + maxY * scale, view?.bottom ?? Infinity),
        viewTop: view?.top ?? 0,
        viewBottom: view?.bottom ?? window.innerHeight,
      }
      return rect.right <= rect.left || rect.bottom <= rect.top ? null : rect
    },
    [findNodeCtx, slides, current],
  )

  const getAskAnchorRect = useCallback(
    (): AnchorRect | null => (askState ? selectionRect(askState.ids) : null),
    [askState, selectionRect],
  )

  const commitAsk = useCallback(
    (instruction: string) => {
      const state = askState
      setAskState(null)
      if (!state) return
      setEditQueue((prev) => {
        if (state.itemKey) {
          return prev.map((it) => (it.key === state.itemKey ? { ...it, instruction } : it))
        }
        if (prev.length >= EDIT_QUEUE_MAX || askTargets.length === 0) return prev
        const item: EditQueueItem = {
          key: globalThis.crypto.randomUUID(),
          slideIndex: current,
          targets: askTargets.map((tg) => ({
            id: tg.id,
            sourceId: tg.sourceId,
            type: tg.desc.type,
          })),
          instruction,
          status: 'pending',
        }
        return [...prev, item]
      })

      setShowAi(() => {
        rememberAiPanelOpen('ai-slides-show-ai', true)
        return true
      })
    },
    [askState, askTargets, current],
  )

  const focusQueueItem = useCallback(
    (key: string) => {
      const item = editQueue.find((it) => it.key === key)
      if (!item) return
      const resolved = resolveQueueItem(slides, item)
      if (!resolved.ok) return
      if (resolved.slideIndex !== current) setCurrent(resolved.slideIndex)
      setEditing(null)
      setSelectedIds(resolved.nodes.map((n) => n.sourceId))
    },
    [editQueue, slides, current],
  )

  const applySlide = useCallback((slideIndex: number, updated: RenderSlide) => {
    setSlides((s) => s.map((sl, i) => (i === slideIndex ? updated : sl)))
    setDirty(true)
  }, [])

  const effectsInFlight = useRef(false)
  const effectsPending = useRef<{
    slideIndex: number
    id: string
    effects: SetEffectsPatch
  } | null>(null)
  const sendEffects = useCallback(
    (slideIndex: number, id: string, effects: SetEffectsPatch) => {
      if (effectsInFlight.current) {
        effectsPending.current = { slideIndex, id, effects }
        return
      }
      effectsInFlight.current = true
      void window.slidesApi
        .setEffects({ slideIndex, sourceId: id, effects })
        .then((r) => r && applySlide(slideIndex, r))
        .finally(() => {
          effectsInFlight.current = false
          const p = effectsPending.current
          effectsPending.current = null
          if (p) sendEffects(p.slideIndex, p.id, p.effects)
        })
    },
    [applySlide],
  )

  const drawKindRef = useRef<InsertKind | null>(null)
  const pickShape = useCallback((kind: InsertKind) => {
    setEditing(null)
    setEditingCell(null)
    setSelectedIds([])
    drawKindRef.current = kind
    setDrawKind(kind)
  }, [])
  const commitDraw = useCallback((rect: DrawRect) => {
    const kind = drawKindRef.current
    drawKindRef.current = null
    setDrawKind(null)
    if (kind === 'textbox') void insertActions.insertTextBoxAt(ctxRef.current, rect)
    else if (kind) void insertActions.insertShapeAt(ctxRef.current, kind, rect)
  }, [])
  const insertImage = useCallback(() => insertActions.insertImage(ctxRef.current), [])

  const onBackground = useCallback((op: BgPaneOp, allSlides?: boolean) => {
    const cur = ctxRef.current.current
    return styleActions.onBackground(ctxRef.current, {
      ...op,
      slideIndex: allSlides ? -1 : cur,

      ...(op.kind === 'image' && op.pick === false ? { sourceSlideIndex: cur } : {}),
    })
  }, [])
  const applyThemePreset = useCallback(
    (preset: SlideThemePreset) => styleActions.applyThemePreset(ctxRef.current, preset),
    [],
  )
  const onStroke = useCallback(
    (sourceId: string, stroke: EditStrokeOp['stroke']) =>
      styleActions.onStroke(ctxRef.current, sourceId, stroke),
    [],
  )

  const applyDeck = useCallback((all: RenderSlide[], goTo?: number) => {
    setSlides(all)
    if (goTo != null) setCurrent(goTo)
    setSelectedIds([])
    setEditing(null)
    setDirty(true)

    const draft = notesDraftRef.current
    notesDraftRef.current = null
    if (!draft) {
      setAnnotationsNonce((n) => n + 1)
      return
    }
    const index = notesDraftIndex(draft, all)
    void (index < 0 ? Promise.resolve('') : window.slidesApi.getNotes(index)).then((stored) => {
      const kept = retargetNotesDraft(draft, all, stored)
      const typedSince = notesDraftRef.current
      if (kept && (!typedSince || typedSince.index === draft.index)) {
        notesDraftRef.current = typedSince ? { ...typedSince, index: kept.index } : kept
      }
      setAnnotationsNonce((n) => n + 1)
    })
  }, [])

  const addSlide = useCallback(() => slideActions.addSlide(ctxRef.current), [])
  const addSlideWithLayout = useCallback(
    (layoutPath: string) => slideActions.addSlideWithLayout(ctxRef.current, layoutPath),
    [],
  )

  const copySelected = useCallback(() => clipboardActions.copySelected(ctxRef.current), [])
  const cutSelected = useCallback(() => clipboardActions.cutSelected(ctxRef.current), [])

  const insertExternalImage = useCallback(
    (base64: string, ext: string, atPx?: { x: number; y: number }) =>
      clipboardActions.insertExternalImage(ctxRef.current, base64, ext, atPx),
    [],
  )

  const insertDroppedMedia = useCallback(
    (file: File, kind: 'video' | 'audio', atPx: { x: number; y: number }) =>
      insertActions.insertDroppedMedia(ctxRef.current, file, kind, atPx),
    [],
  )

  const [canPasteSlide, setCanPasteSlide] = useState(false)

  const [pasteFloater, setPasteFloater] = useState<{
    index: number
    mode: PasteSlideMode
  } | null>(null)
  const repasteSlideAs = useCallback(
    (mode: PasteSlideMode) => void clipboardActions.repasteSlideAs(ctxRef.current, mode),
    [],
  )

  const pasteClipboard = useCallback(() => clipboardActions.pasteClipboard(ctxRef.current), [])
  const duplicateSelected = useCallback(
    (ids: string[], dxPx = 16, dyPx = 16) =>
      clipboardActions.duplicateSelected(ctxRef.current, ids, dxPx, dyPx),
    [],
  )

  const onFormatBrushClick = useCallback(
    () => clipboardActions.onFormatBrushClick(ctxRef.current),
    [],
  )
  const onFormatBrushDoubleClick = useCallback(
    () => clipboardActions.onFormatBrushDoubleClick(ctxRef.current),
    [],
  )
  const applyBrushToElement = useCallback(
    (targetId: string) => clipboardActions.applyBrushToElement(ctxRef.current, targetId),
    [],
  )

  const handleCanvasSelect = useCallback(
    (id: string | null, additive = false) => {
      if (brushMode && id) {
        void applyBrushToElement(id)
        return
      }
      setAgentTextSelection(null)

      if (
        enteredGroupId &&
        (id == null || !enteredGroupNode?.children.some((c) => c.sourceId === id))
      ) {
        setEnteredGroupId(null)
      }
      setSelectedId(id, additive)
    },
    [brushMode, applyBrushToElement, setSelectedId, enteredGroupId, enteredGroupNode],
  )

  const handleEnterGroup = useCallback((groupId: string, childId: string | null) => {
    setEnteredGroupId(groupId)
    setSelectedIds(childId ? [childId] : [])
  }, [])

  const insertTable = useCallback(
    (rows: number, cols: number) => insertActions.insertTable(ctxRef.current, rows, cols),
    [],
  )

  const insertIcon = useCallback(
    (def: IconDef, color: string) => insertActions.insertIcon(ctxRef.current, def, color),
    [],
  )
  const insertChart = useCallback(
    (kind: ChartPresetDef['kind']) => insertActions.insertChart(ctxRef.current, kind),
    [],
  )
  const insertSmartArt = useCallback(
    (def: SmartArtDef) => insertActions.insertSmartArt(ctxRef.current, def),
    [],
  )
  const insertWordArt = useCallback(
    (preset: WordArtPreset) => insertActions.insertWordArt(ctxRef.current, preset),
    [],
  )
  const insertField = useCallback(
    (type: 'datetime' | 'slidenum') => insertActions.insertField(ctxRef.current, type),
    [],
  )
  const openLinkDialog = useCallback(() => insertActions.openLinkDialog(ctxRef.current), [])
  const applyLink = useCallback(
    (target: LinkTargetOp | null) => insertActions.applyLink(ctxRef.current, target),
    [],
  )
  const applyRedaction = useCallback(
    (label: string | null) => {
      setAgentTextSelection(null)
      return redactActions.applyRedaction(ctxRef.current, label)
    },
    [],
  )
  const insertZooms = useCallback((mode: zoomActions.ZoomMode, keys: number[]) => {
    setZoomDialog(null)
    if (mode === 'summary') return zoomActions.insertSummaryZoom(ctxRef.current, keys)
    if (mode === 'section') return zoomActions.insertSectionZooms(ctxRef.current, keys)
    return zoomActions.insertSlideZooms(ctxRef.current, keys)
  }, [])
  const openHeaderFooter = useCallback(() => insertActions.openHeaderFooter(ctxRef.current), [])
  const applyHf = useCallback(
    (opts: { footer: string | null; slideNum: boolean; date: string | null; dateAuto: boolean }) =>
      insertActions.applyHf(ctxRef.current, opts),
    [],
  )
  const insertEquation = useCallback(
    (text: string) => insertActions.insertEquation(ctxRef.current, text),
    [],
  )
  const insertMediaFile = useCallback(
    (kind: 'video' | 'audio') => insertActions.insertMediaFile(ctxRef.current, kind),
    [],
  )
  const insertModel3dFile = useCallback(() => model3dActions.insertModel3dFile(ctxRef.current), [])
  const toggleScreenRecord = useCallback(() => insertActions.toggleScreenRecord(ctxRef.current), [])

  useEffect(() => {
    if (!hasDoc) return
    void window.slidesApi.getTransition(current).then(setTransition)
  }, [hasDoc, current, path])

  const applyTransition = useCallback(
    (kind: TransitionKind, allSlides: boolean) =>
      animationActions.applyTransition(ctxRef.current, kind, allSlides),
    [],
  )

  const [transPreviewKind, setTransPreviewKind] = useState<TransitionKind | null>(null)
  const previewTransitionOnCanvas = useCallback((kind: TransitionKind) => {
    const concrete =
      kind === 'random'
        ? PREVIEWABLE_TRANSITIONS[Math.floor(Math.random() * PREVIEWABLE_TRANSITIONS.length)]!
        : kind
    if (concrete === 'none') return

    setTransPreviewKind(null)
    requestAnimationFrame(() => setTransPreviewKind(concrete))
  }, [])

  useEffect(() => {
    if (!hasDoc) {
      setAnimations([])
      return
    }
    let cancelled = false
    void window.slidesApi.getAnimations(current).then((items) => {
      if (!cancelled) setAnimations(items)
    })
    return () => {
      cancelled = true
    }
  }, [hasDoc, current, path, slide, annotationsNonce])

  useEffect(() => {
    if (!path) return
    try {
      const raw = localStorage.getItem(`ai-slides-guides:${path}`)
      setGuides(
        raw
          ? JSON.parse(raw)
          : [
              { axis: 'v', pos: 0.5 },
              { axis: 'h', pos: 0.5 },
            ],
      )
    } catch {
      setGuides([
        { axis: 'v', pos: 0.5 },
        { axis: 'h', pos: 0.5 },
      ])
    }
  }, [path])
  useEffect(() => {
    if (!path) return
    try {
      localStorage.setItem(`ai-slides-guides:${path}`, JSON.stringify(guides))
    } catch {

    }
  }, [path, guides])

  useEffect(() => {
    setSelAnim(-1)
    setAnimPreview(0)
    setHoverAnim(null)
  }, [current, path])

  const endHoverPreview = useCallback(() => setHoverAnim(null), [])
  const endAnimationPreview = useCallback(() => setAnimPreview(0), [])
  const startAnimationPreview = useCallback(() => {
    setHoverAnim(null)
    setAnimPreview((n) => n + 1)
  }, [])
  const hoverPreviewAnimation = useCallback(
    (effect: AnimEffectKind, motionPath?: string) =>
      animationActions.hoverPreviewAnimation(ctxRef.current, effect, motionPath),
    [],
  )

  const [animByParagraph, setAnimByParagraph] = useState(false)

  const applyAnimation = useCallback(
    (effect: AnimEffectKind | 'none') => animationActions.applyAnimation(ctxRef.current, effect),
    [],
  )
  const addAnimation = useCallback(
    (effect: AnimEffectKind) => animationActions.addAnimation(ctxRef.current, effect),
    [],
  )
  const applyMotionPath = useCallback(
    (path: string) => animationActions.applyMotionPath(ctxRef.current, path),
    [],
  )

  const timingIdx = useMemo(() => {
    if (selAnim >= 0 && selAnim < animations.length) return selAnim
    if (selectedIds.length > 0) {
      for (let i = animations.length - 1; i >= 0; i--) {
        if (animations[i]!.sourceId === selectedIds[0]) return i
      }
    }
    return -1
  }, [selAnim, animations, selectedIds])

  const patchAnimTiming = useCallback(
    (patch: animationActions.AnimTimingPatch) =>
      animationActions.patchAnimTiming(ctxRef.current, patch),
    [],
  )
  const moveAnimation = useCallback(
    (idx: number, dir: -1 | 1) => animationActions.moveAnimation(ctxRef.current, idx, dir),
    [],
  )
  const deleteAnimation = useCallback(
    (idx: number) => animationActions.deleteAnimation(ctxRef.current, idx),
    [],
  )

  const selectedAnimEffect = useMemo(() => {
    if (selAnim >= 0 && selAnim < animations.length) {
      return animGalleryKind(animations[selAnim]!)
    }
    if (selectedIds.length === 0) return null
    const first = animations.find((a) => a.sourceId === selectedIds[0])
    return first ? animGalleryKind(first) : null
  }, [selAnim, selectedIds, animations])

  const toggleAnimPane = useCallback(() => {
    setShowAnimPane((v) => {
      if (!v) {
        setShowFormat(false)
        setShowBgFormat(false)
        setShowComments(false)
      }
      return !v
    })
  }, [])

  const openBgFormat = useCallback(() => {
    setShowBgFormat(true)
    setShowFormat(false)
    setShowAnimPane(false)
    setShowComments(false)
  }, [])

  const openFormat = useCallback((section?: 'size') => {
    setShowFormat(true)
    setShowBgFormat(false)
    setShowAnimPane(false)
    setShowComments(false)
    if (section === 'size') setFormatSizeNonce((n) => n + 1)
  }, [])

  const startSlideShow = useCallback(
    (fromStart: boolean) => showActions.startSlideShow(ctxRef.current, fromStart),
    [],
  )
  const exitSlideShow = useCallback(
    (lastIndex: number) => showActions.exitSlideShow(ctxRef.current, lastIndex),
    [],
  )

  useEffect(() => {
    setCustomShowDlgOpen(false)
    if (!path) {
      setCustomShows([])
      return
    }
    try {
      const raw = localStorage.getItem(`ai-slides-custom-shows:${path}`)
      const parsed: unknown = raw ? JSON.parse(raw) : []
      setCustomShows(Array.isArray(parsed) ? (parsed as CustomShow[]) : [])
    } catch {
      setCustomShows([])
    }
  }, [path])

  const updateCustomShows = useCallback(
    (shows: CustomShow[]) => showActions.updateCustomShows(ctxRef.current, shows),
    [],
  )
  const playCustomShow = useCallback(
    (show: CustomShow) => showActions.playCustomShow(ctxRef.current, show),
    [],
  )
  const startRehearseShow = useCallback(() => showActions.startRehearseShow(ctxRef.current), [])
  const onRehearseDone = useCallback(
    (perPageSec: number[]) => showActions.onRehearseDone(ctxRef.current, perPageSec),
    [],
  )
  const saveRehearseTimings = useCallback(() => showActions.saveRehearseTimings(ctxRef.current), [])
  const startRecordShow = useCallback(
    (fromStart: boolean) => showActions.startRecordShow(ctxRef.current, fromStart),
    [],
  )
  const onRecordDone = useCallback(
    (take: Promise<NarrationTake | null>) => showActions.onRecordDone(ctxRef.current, take),
    [],
  )
  const saveRecording = useCallback(() => showActions.saveRecording(ctxRef.current), [])
  const clearNarration = useCallback(
    (all: boolean) => void showActions.clearNarration(ctxRef.current, all),
    [],
  )
  const startPresenterView = useCallback(
    (fromStart: boolean) => showActions.startPresenterView(ctxRef.current, fromStart),
    [],
  )
  const exitPresenterView = useCallback(
    (lastIndex: number) => showActions.exitPresenterView(ctxRef.current, lastIndex),
    [],
  )
  const switchPresenterToShow = useCallback(
    (lastIndex: number) => showActions.switchPresenterToShow(ctxRef.current, lastIndex),
    [],
  )
  const toggleHidden = useCallback(
    () =>
      showActions.setSlidesHidden(
        ctxRef.current,
        ctxRef.current.selectedSlides,
        !ctxRef.current.slide?.hidden,
      ),
    [],
  )

  const startCrop = useCallback(() => pictureEditActions.startCrop(ctxRef.current), [])
  const commitCrop = useCallback(
    (rect: { l: number; t: number; r: number; b: number } | null) =>
      pictureEditActions.commitCrop(ctxRef.current, rect),
    [],
  )
  const cancelCrop = useCallback(() => pictureEditActions.cancelCrop(ctxRef.current), [])
  const startCutout = useCallback(() => pictureEditActions.startCutout(ctxRef.current), [])
  const replacePicture = useCallback(() => pictureEditActions.replacePicture(ctxRef.current), [])
  const applyCutout = useCallback(
    (pngDataUrl: string) => pictureEditActions.applyCutout(ctxRef.current, pngDataUrl),
    [],
  )

  const alignSelected = useCallback(
    (op: Parameters<typeof arrangeActions.alignSelected>[1]) =>
      arrangeActions.alignSelected(ctxRef.current, op),
    [],
  )
  const flipSelected = useCallback(
    (axis: 'h' | 'v') => arrangeActions.flipSelected(ctxRef.current, axis),
    [],
  )
  const rotateSelected = useCallback(
    (deltaDeg: number) => arrangeActions.rotateSelected(ctxRef.current, deltaDeg),
    [],
  )

  useEffect(() => {
    if (!hasDoc) return
    let cancelled = false
    void flushNotes()
      .then(() => window.slidesApi.getNotes(current))
      .then((t) => {
        if (cancelled) return
        notesLoadedRef.current = { index: current, text: t }
        setNotesText(t)
      })
      .catch(() => undefined)
    return () => {
      cancelled = true
    }
  }, [hasDoc, current, path, annotationsNonce, flushNotes])

  const onNotesChange = useCallback(
    (text: string) => {
      setNotesText(text)
      setDirty(true)
      notesDraftRef.current = startNotesDraft(
        notesDraftRef.current,
        notesLoadedRef.current,
        current,
        text,
        ctxRef.current.slides[current]?.partPath,
      )
    },
    [current],
  )

  useEffect(() => {
    if (!hasDoc) {
      setComments([])
      return
    }
    let cancelled = false
    void window.slidesApi.getComments(current).then((c) => {
      if (!cancelled) setComments(c)
    })
    return () => {
      cancelled = true
    }
  }, [hasDoc, current, path, annotationsNonce])

  const addComment = useCallback(
    async (text: string) => {
      const r = await window.slidesApi.addComment({ slideIndex: current, text })
      if (r) {
        setComments(r)
        setDirty(true)
        setStatus(t('appStatusCommentAdded'))
      }
    },
    [current],
  )

  const deleteComment = useCallback(
    async (c: SlideComment) => {
      const r = await window.slidesApi.deleteComment({
        slideIndex: current,
        authorId: c.authorId,
        idx: c.idx,
      })
      if (r) {
        setComments(r)
        setDirty(true)
      }
    },
    [current],
  )

  const openComments = useCallback((focus: boolean) => {
    setShowComments(true)
    setShowFormat(false)
    setShowBgFormat(false)
    setShowAnimPane(false)
    if (focus) setCommentsFocusNonce((n) => n + 1)
  }, [])

  const onViewMode = useCallback((mode: SlidesViewMode) => {
    setViewMode(mode)
    setEditing(null)
    setSelectedIds([])
    setCtxMenu(null)
  }, [])

  const enterMasterView = useCallback(async () => {
    if (!hasDoc) return
    setEditing(null)
    setEditingCell(null)
    setSelectedIds([])
    setCtxMenu(null)
    const r = await window.slidesApi.masterEnter(FIT_WIDTH)
    if (r?.items.length) setMasterItems(r.items)
  }, [hasDoc])

  const closeMasterView = useCallback(async () => {
    const all = await window.slidesApi.masterClose()
    setMasterItems(null)
    if (all) {

      setSlides(all)
      setSelectedIds([])
    }
    void window.slidesApi.isDirty().then(setDirty)
  }, [])

  const zoomToFit = useCallback(() => {
    const z = fitZoom(slide)
    lastFitRef.current = z
    setZoom(z)
  }, [fitZoom, slide])

  useEffect(() => {
    if (viewMode !== 'reading') return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault()
        setViewMode('normal')
      } else if (
        e.key === 'ArrowRight' ||
        e.key === 'ArrowDown' ||
        e.key === ' ' ||
        e.key === 'PageDown' ||
        e.key === 'Enter'
      ) {
        e.preventDefault()
        setCurrent((c) => Math.min(c + 1, slides.length - 1))
      } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp' || e.key === 'PageUp') {
        e.preventDefault()
        setCurrent((c) => Math.max(c - 1, 0))
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [viewMode, slides.length])

  const [winSize, setWinSize] = useState({ w: window.innerWidth, h: window.innerHeight })
  useEffect(() => {
    if (viewMode !== 'reading') return
    const onResize = () => setWinSize({ w: window.innerWidth, h: window.innerHeight })
    onResize()
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [viewMode])

  useEffect(() => {
    if (!hasDoc) {
      setSections([])
      return
    }
    let alive = true
    void window.slidesApi.getSections().then((r) => {
      if (alive) setSections(r ?? [])
    })
    return () => {
      alive = false
    }
  }, [hasDoc, slides])

  const addSectionAt = useCallback(
    (index: number) => slideActions.addSectionAt(ctxRef.current, index),
    [],
  )

  const [dragThumb, setDragThumb] = useState<number | null>(null)

  const [dropPos, setDropPos] = useState<number | null>(null)

  const moveSlidesTo = useCallback(
    (indexes: number[], insertAt: number) =>
      slideActions.moveSlidesTo(ctxRef.current, indexes, insertAt),
    [],
  )

  const selectThumb = (i: number, e?: React.MouseEvent) => {
    const next = clickSelection({ selected: selectedSlides, current }, i, {
      shift: !!e?.shiftKey,
      toggle: !!e && (e.metaKey || e.ctrlKey),
    })
    setCurrent(next.current)
    setSelectedSlides(next.selected)
    setSelectedIds([])
    setEditing(null)
  }

  const openThumbMenu = (i: number, e: React.MouseEvent) => {
    e.preventDefault()
    if (!selectedSlides.includes(i)) selectThumb(i)
    else {
      setSelectedIds([])
      setEditing(null)
    }
    void window.slidesApi.hasSlideClipboard().then(setCanPasteSlide)
    setCtxMenu({ kind: 'thumb', x: e.clientX, y: e.clientY, index: i })
  }

  const dragBlock = (grabbed: number) =>
    selectedSlides.includes(grabbed) ? selectedSlides : [grabbed]

  const thumbDragProps = (i: number, horizontal = false) => ({
    draggable: true,
    onDragStart: (e: React.DragEvent) => {
      e.dataTransfer.effectAllowed = 'move'
      if (!selectedSlides.includes(i)) selectThumb(i)
      setDragThumb(i)
    },
    onDragOver: (e: React.DragEvent) => {
      if (dragThumb == null) return
      e.preventDefault()
      e.dataTransfer.dropEffect = 'move'
      const r = e.currentTarget.getBoundingClientRect()
      const before = horizontal
        ? e.clientX < r.left + r.width / 2
        : e.clientY < r.top + r.height / 2
      setDropPos(before ? i : i + 1)
    },
    onDrop: (e: React.DragEvent) => {

      if (dragThumb == null) return
      e.preventDefault()

      const r = e.currentTarget.getBoundingClientRect()
      const before = horizontal
        ? e.clientX < r.left + r.width / 2
        : e.clientY < r.top + r.height / 2
      void moveSlidesTo(dragBlock(dragThumb), before ? i : i + 1)
      setDragThumb(null)
      setDropPos(null)
    },
    onDragEnd: () => {
      setDragThumb(null)
      setDropPos(null)
    },
  })

  const gapPos = ctxMenu?.kind === 'gap' ? ctxMenu.pos : null

  const thumbDragCls = (i: number) => {
    const mark = dropPos ?? gapPos
    const dragging = dragThumb != null && dragBlock(dragThumb).includes(i)
    return `${dragging ? ' dragging' : ''}${
      mark === i ? ' drop-before' : mark === i + 1 && i === slides.length - 1 ? ' drop-after' : ''
    }`
  }

  const onGapContextMenu = (e: React.MouseEvent<HTMLDivElement>, horizontal = false) => {
    if ((e.target as Element).closest('.thumb, .sorter-item, .section-header')) return
    e.preventDefault()
    let pos = -1
    let last = -1
    for (const el of e.currentTarget.querySelectorAll<HTMLElement>('[data-index]')) {
      const i = Number(el.dataset.index)
      last = Math.max(last, i)
      if (pos >= 0) continue
      const r = el.getBoundingClientRect()
      const after = horizontal
        ? r.top > e.clientY || (e.clientY <= r.bottom && e.clientX < r.left + r.width / 2)
        : e.clientY < r.top + r.height / 2
      if (after) pos = i
    }
    if (pos < 0) pos = last + 1
    void window.slidesApi.hasSlideClipboard().then(setCanPasteSlide)
    setCtxMenu({ kind: 'gap', x: e.clientX, y: e.clientY, pos })
  }
  const commitRenameSection = useCallback(
    () => slideActions.commitRenameSection(ctxRef.current),
    [],
  )

  const toggleSection = useCallback((id: string) => {
    setCollapsedSecs((prev) => {
      const next = new Set(prev)
      if (next.has(id)) next.delete(id)
      else next.add(id)
      return next
    })
  }, [])

  const sectionGroups = useMemo(
    () => groupSections(sections, slides.length),
    [sections, slides.length],
  )
  const sorterViewRef = useRef<HTMLDivElement | null>(null)
  const visibleThumbs = useVisibleThumbs(thumbsListRef, '.thumb', [
    slides.length,
    sectionGroups,
    collapsedSecs,
    showThumbs,
    viewMode,
  ])
  const visibleSorterItems = useVisibleThumbs(sorterViewRef, '.sorter-item', [
    slides.length,
    viewMode,
  ])

  const onCanvasContextMenu = useCallback(
    (sourceId: string | null, x: number, y: number, cell?: { row: number; col: number }) => {
      if (editing) return

      void window.slidesApi.clipboardProbe().then(setHasClipboard)
      if (sourceId) {
        setSelectedIds((prev) => (prev.includes(sourceId) ? prev : [sourceId]))
        setCtxMenu({ kind: 'element', x, y, targetId: sourceId, ...(cell ? { cell } : {}) })
      } else {
        setSelectedIds([])
        setCtxMenu({ kind: 'canvas', x, y })
      }
    },
    [editing],
  )

  const onTextContextMenu = useCallback((x: number, y: number, collapsed: boolean) => {
    void window.slidesApi.clipboardProbe().then(setHasClipboard)
    setCtxMenu({ kind: 'text', x, y, collapsed })
  }, [])

  useEffect(() => {
    return window.slidesApi.onMenuCommand((cmd) => {

      if (cmd === 'paste' && document.activeElement?.matches('.asp-input')) {
        void window.slidesApi.nativeClipboard('paste')
        return
      }
      if (masterItems) {
        if (cmd === 'save') void save()
        return
      }
      if (cmd === 'open') void openDialog()
      else if (cmd === 'save') void save()
      else if (cmd === 'save-as') void saveAs()
      else if (cmd === 'name-with-ai') void nameWithAi()

      else if (cmd === 'export-pdf') void exportPdf()
      else if (cmd === 'export-images') void exportImages('png')
      else if (cmd === 'export-images-jpg') void exportImages('jpg')
      else if (cmd === 'print') setPrintDlgOpen(true)

      else if (cmd === 'zoom-in') previewZoom(nextPreset)
      else if (cmd === 'zoom-out') previewZoom(prevPreset)
      else if (cmd === 'zoom-reset') previewZoom(1)
      else if (cmd === 'undo') void undo()
      else if (cmd === 'redo') void redo()
      else if (cmd === 'cut') {
        if (editing || inTextField() || hasDomTextSelection())
          void window.slidesApi.nativeClipboard('cut')
        else void cutSelected()
      } else if (cmd === 'copy') {
        if (editing || inTextField() || hasDomTextSelection())
          void window.slidesApi.nativeClipboard('copy')
        else void copySelected()
      } else if (cmd === 'paste') {
        if (editing || inTextField()) void window.slidesApi.nativeClipboard('paste')
        else void pasteClipboard()
      }
    })
  }, [
    openDialog,
    save,
    saveAs,
    nameWithAi,
    exportPdf,
    exportImages,
    undo,
    redo,
    editing,
    cutSelected,
    copySelected,
    pasteClipboard,
    masterItems,
    previewZoom,
  ])

  useEffect(() => {
    if (slides.length === 0) return
    const urls = collectSlideImageUrls(slides)
    if (!imageLoaderRef.current) {
      imageLoaderRef.current = createImageLoader((entries) => {
        setImages((prev) => {
          const m = new Map(prev)
          for (const [k, v] of entries) m.set(k, v)
          return m
        })
      })
    }
    imageLoaderRef.current.load(urls)
  }, [slides])

  useEffect(
    () => () => {
      imageLoaderRef.current?.dispose()
      imageLoaderRef.current = null
    },
    [],
  )

  const canvasRef = useRef<SlideCanvasHandle>(null)
  const editNode = useMemo(() => {
    if (!editing || !slide) return null

    if (editing.groupId) {
      const g = slide.nodes.find((n) => n.sourceId === editing.groupId)
      if (g?.type !== 'group') return null
      const c = (g as GroupRenderNode).children.find((x) => x.sourceId === editing.sourceId)
      if (!c) return null
      return {
        ...c,
        box: { ...c.box, x: g.box.x + c.box.x, y: g.box.y + c.box.y },
      } as ShapeRenderNode
    }
    return slide.nodes.find((n) => n.sourceId === editing.sourceId) as ShapeRenderNode | undefined
  }, [editing, slide])

  const startEdit = useCallback(
    (sourceId: string, caret?: EditCaret) => {
      if (brushMode) return
      const isChild = enteredGroupNode?.children.some((c) => c.sourceId === sourceId)
      setEditing({ sourceId, caret, ...(isChild ? { groupId: enteredGroupNode!.sourceId } : {}) })
    },
    [enteredGroupNode, brushMode],
  )

  const [mediaPlay, setMediaPlay] = useState<{
    sourceId: string
    kind: 'video' | 'audio'
    dataUrl: string
  } | null>(null)
  useEffect(() => setMediaPlay(null), [current])
  const startMediaPlayback = useCallback(
    async (sourceId: string) => {
      const r = await window.slidesApi.getMediaData(current, sourceId)
      if (r) setMediaPlay({ sourceId, ...r })
    },
    [current],
  )
  const mediaPlayNode = useMemo(
    () =>
      mediaPlay ? (slide?.nodes.find((n) => n.sourceId === mediaPlay.sourceId) ?? null) : null,
    [mediaPlay, slide],
  )
  useEffect(() => {
    if (!mediaPlay) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setMediaPlay(null)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [mediaPlay])
  useEscOverlay(!!mediaPlay || !!drawKind || viewMode === 'reading')
  const overlayOpen = useEscOverlayOpen()

  const startEditCell = useCallback((sourceId: string, row: number, col: number) => {
    setEditing(null)
    setEditingCell({ sourceId, row, col })
  }, [])

  const cellEditNode = useMemo(() => {
    if (!editingCell || !slide) return null
    const tbl = slide.nodes.find((n) => n.sourceId === editingCell.sourceId)
    if (!tbl || tbl.type !== 'table') return null
    const cell = tbl.cells.find((c) => c.row === editingCell.row && c.col === editingCell.col)
    if (!cell) return null
    return {
      id: `cellEdit_${tbl.sourceId}_${cell.row}_${cell.col}`,
      type: 'shape',
      sourceId: tbl.sourceId,
      box: {
        ...tableCellOverlayBox(tbl.box, cell),
      },
      fill: { kind: 'none' },
      ...(cell.text ? { text: cell.text } : {}),
    } as unknown as ShapeRenderNode
  }, [editingCell, slide])

  const onTableColResize = useCallback(
    (sourceId: string, col: number, wPx: number) =>
      tableActions.onTableColResize(ctxRef.current, sourceId, col, wPx),
    [],
  )
  const onTableRowResize = useCallback(
    (sourceId: string, row: number, hPx: number) =>
      tableActions.onTableRowResize(ctxRef.current, sourceId, row, hPx),
    [],
  )
  const commitCellEdit = useCallback(
    (paragraphs: EditParagraph[]) => tableActions.commitCellEdit(ctxRef.current, paragraphs),
    [],
  )
  const navigateCell = useCallback(
    (paragraphs: EditParagraph[] | null, dir: 1 | -1) =>
      tableActions.navigateCell(ctxRef.current, paragraphs, dir),
    [],
  )
  const nextPlaceholder = useCallback(
    (paragraphs: EditParagraph[] | null) =>
      placeholderNav.nextPlaceholder(ctxRef.current, paragraphs),
    [],
  )

  const discardEmptyTextBox = useCallback(async () => {
    if (!editing) return
    const updated = await window.slidesApi.deleteElement({
      slideIndex: current,
      sourceId: editing.sourceId,
    })
    if (updated) applySlide(current, updated)
    setEditing(null)
    setSelectedIds([])
  }, [editing, current, applySlide])

  const commitEdit = useCallback(
    async (paragraphs: EditParagraph[]) => {
      if (!editing) return
      if (editing.discardIfEmpty && paragraphsBlank(paragraphs)) return discardEmptyTextBox()
      const updated = await window.slidesApi.editText({
        slideIndex: current,
        sourceId: editing.sourceId,
        paragraphs,
        ...(editing.groupId ? { groupId: editing.groupId } : {}),
      })
      if (updated) {
        setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
        setDirty(true)
      }
      setEditing(null)
      setSelectedIds([editing.sourceId])
    },
    [editing, current, discardEmptyTextBox],
  )

  const followRunLink = useCallback(
    (target: LinkTargetOp) => {
      if (target.kind === 'slide') {
        if (target.slideIndex >= 0 && target.slideIndex < slides.length) {
          setCurrent(target.slideIndex)
        }
        return
      }
      if (target.kind === 'action') {

        const last = slides.length - 1
        const to = {
          nextslide: Math.min(current + 1, last),
          previousslide: Math.max(current - 1, 0),
          firstslide: 0,
          lastslide: last,
          lastslideviewed: null,
          endshow: null,
        }[target.action]
        if (to != null) setCurrent(to)
        return
      }
      window.open(target.url, '_blank', 'noreferrer')
    },
    [slides.length, current],
  )

  const onTransform = useCallback(
    async (
      sourceId: string,
      box: { x: number; y: number; w: number; h: number; rotationDeg: number },
      preview?: boolean,
      groupId?: string,
    ) => {
      const updated = await window.slidesApi.editTransform({
        slideIndex: current,
        sourceId,
        xPx: box.x,
        yPx: box.y,
        wPx: box.w,
        hPx: box.h,
        rotationDeg: box.rotationDeg,
        fitWidthPx: FIT_WIDTH,
        ...(preview ? { preview: true } : {}),
        ...(groupId ? { groupId } : {}),
      })
      if (updated) {
        setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
        setDirty(true)
      }
    },
    [current],
  )

  const onTransformMulti = useCallback(
    async (
      items: Array<{
        sourceId: string
        groupId?: string
        box: { x: number; y: number; w: number; h: number; rotationDeg: number }
      }>,
    ) => {
      const updated = await window.slidesApi.editTransformMulti({
        slideIndex: current,
        fitWidthPx: FIT_WIDTH,
        items: items.map((it) => ({
          sourceId: it.sourceId,
          ...(it.groupId ? { groupId: it.groupId } : {}),
          xPx: it.box.x,
          yPx: it.box.y,
          wPx: it.box.w,
          hPx: it.box.h,
          rotationDeg: it.box.rotationDeg,
        })),
      })
      if (updated) {
        setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
        setDirty(true)
      }
    },
    [current],
  )

  const onTransformCancel = useCallback(async () => {
    const updated = await window.slidesApi.cancelTransformPreview({ slideIndex: current })
    if (updated) setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))

    void window.slidesApi.isDirty().then(setDirty)
  }, [current])

  const adjustLastSent = useRef(0)
  const onAdjust = useCallback(
    (sourceId: string, adjust: Record<string, number>, preview: boolean) => {
      const now = performance.now()
      if (preview && now - adjustLastSent.current < 80) return
      adjustLastSent.current = now
      void window.slidesApi
        .setShapeAdjust({
          slideIndex: current,
          sourceId,
          adjust,
          ...(preview ? { preview: true } : {}),
        })
        .then((r) => {
          if (r) {
            setSlides((s) => s.map((sl, i) => (i === current ? r : sl)))
            setDirty(true)
          }
        })
    },
    [current],
  )

  const editPointsLastSent = useRef(0)
  const editPointsPreview = useRef(createPreviewTracker())
  const sendEditPoints = useCallback((commit: EditPointsCommit, preview: boolean) => {
    editPointsPreview.current.note(commit, preview)
    const { slideIndex } = commit
    void window.slidesApi
      .setShapeGeometry({
        slideIndex,
        sourceId: commit.sourceId,
        pathPx: commit.path,
        fitWidthPx: FIT_WIDTH,
        ...(preview ? { preview: true } : {}),
      })
      .then((r) => {
        if (r) {
          setSlides((s) => s.map((sl, i) => (i === slideIndex ? r : sl)))
          setDirty(true)
        }
      })
  }, [])
  const commitEditPoints = useCallback(
    (sourceId: string, path: { w: number; h: number; cmds: PathCmd[] }, preview: boolean) => {
      const now = performance.now()
      if (preview && now - editPointsLastSent.current < 80) return
      editPointsLastSent.current = now
      sendEditPoints({ slideIndex: current, sourceId, path }, preview)
    },
    [current, sendEditPoints],
  )

  useEffect(() => {
    if (!editPointsTarget) return
    const alive =
      !editing &&
      selectedIds.length === 1 &&
      selectedIds[0] === editPointsTarget.sourceId &&
      slides[current]?.nodes.some((n) => n.sourceId === editPointsTarget.sourceId)
    if (!alive) setEditPointsTarget(null)
  }, [editPointsTarget, selectedIds, slides, current, editing])

  useEffect(() => {
    if (editPointsTarget) return
    const open = editPointsPreview.current.flush()
    if (open) sendEditPoints(open, false)
  }, [editPointsTarget, sendEditPoints])

  const onEditConnectorEndpoints = useCallback(
    async (
      sourceId: string,
      ep: {
        x1: number
        y1: number
        x2: number
        y2: number
        start?: { targetId: string; idx: number } | null
        end?: { targetId: string; idx: number } | null
      },
    ) => {
      const updated = await window.slidesApi.editConnectorEndpoints({
        slideIndex: current,
        sourceId,
        x1Px: ep.x1,
        y1Px: ep.y1,
        x2Px: ep.x2,
        y2Px: ep.y2,
        fitWidthPx: FIT_WIDTH,
        ...(ep.start !== undefined ? { start: ep.start } : {}),
        ...(ep.end !== undefined ? { end: ep.end } : {}),
      })
      if (updated) {
        setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
        setDirty(true)
      }
    },
    [current],
  )

  const onFormat = useCallback((cmd: FormatCmd) => styleActions.onFormat(cmd), [])
  const onFontFamily = useCallback(
    (family: string) => styleActions.onFontFamily(ctxRef.current, family),
    [],
  )
  const onFontSize = useCallback((pt: number) => styleActions.onFontSize(ctxRef.current, pt), [])

  const [selFont, setSelFont] = useState<{ family: string; sizePt: number } | null>(null)

  const [selAlign, setSelAlign] = useState<ParaAlign | null>(null)

  const [selRtl, setSelRtl] = useState<boolean | null>(null)
  const inTextEdit = !!editing || !!editingCell
  useEffect(() => {
    if (!inTextEdit) {
      setSelFont(null)
      setSelAlign(null)
      setSelRtl(null)
      return
    }
    const update = () => {
      const focus = window.getSelection()?.focusNode
      const el = focus instanceof HTMLElement ? focus : focus?.parentElement
      if (!el?.isContentEditable) return
      setSelAlign(liveAlign() ?? null)
      setSelRtl(liveRtl() ?? null)
      const cs = window.getComputedStyle(el)

      const container = el.closest('[data-display-font]') as HTMLElement | null
      const displayed = firstFontFamily(cs.fontFamily)
      const family =
        container?.dataset.font &&
        container.dataset.displayFont?.toLowerCase() === displayed.toLowerCase()
          ? container.dataset.font
          : displayed

      const root = el.closest('[contenteditable="true"]') as HTMLElement | null
      const norm = parseFloat(root?.dataset.norm ?? '') || 1
      const sizePt = Math.round(((parseFloat(cs.fontSize) * 72) / (96 * norm)) * 2) / 2
      setSelFont((v) => (v && v.family === family && v.sizePt === sizePt ? v : { family, sizePt }))
    }
    update()
    document.addEventListener('selectionchange', update)
    return () => document.removeEventListener('selectionchange', update)
  }, [inTextEdit])

  const onTextColor = useCallback((hex: string) => {
    document.execCommand('styleWithCSS', false, 'true')
    document.execCommand('foreColor', false, hex)
  }, [])

  const onAlign = useCallback((align: ParaAlign) => {
    styleActions.onAlign(ctxRef.current, align)

    if (ctxRef.current.editing || ctxRef.current.editingCell) setSelAlign(liveAlign() ?? null)
  }, [])
  const onTextToggle = useCallback(
    (kind: 'bold' | 'italic' | 'underline' | 'strike') =>
      styleActions.onTextToggle(ctxRef.current, kind),
    [],
  )
  const onStrike = useCallback(() => onTextToggle('strike'), [onTextToggle])
  const onElementTextColor = useCallback(
    (hex: string) => styleActions.onElementTextColor(ctxRef.current, hex),
    [],
  )

  const [paraFmtTick, setParaFmtTick] = useState(0)
  const onParagraphFormat = useCallback(
    (patch: Parameters<typeof styleActions.onParagraphFormat>[1]) => {
      styleActions.onParagraphFormat(ctxRef.current, patch)
      if (ctxRef.current.editing || ctxRef.current.editingCell) setParaFmtTick((n) => n + 1)
    },
    [],
  )
  const onDirection = useCallback((rtl: boolean) => {
    styleActions.onParagraphFormat(ctxRef.current, { rtl })

    if (ctxRef.current.editing || ctxRef.current.editingCell) setSelRtl(liveRtl() ?? null)
  }, [])
  const onFill = useCallback(
    (sourceId: string, fill: string | GradientFillSpec) =>
      styleActions.onFill(ctxRef.current, sourceId, fill),
    [],
  )

  const selectedNode = useMemo(
    () => (selectedIds.length === 1 ? (findNodeCtx(selectedIds[0]!)?.node ?? null) : null),
    [selectedIds, findNodeCtx],
  )

  const model3dNode = useMemo(
    () =>
      selectedNode?.type === 'picture' && selectedNode.model3d
        ? (selectedNode as PictureRenderNode & { model3d: Model3dRotation })
        : null,
    [selectedNode],
  )

  const [selectedChartData, setSelectedChartData] = useState<Awaited<
    ReturnType<typeof window.slidesApi.getChartData>
  > | null>(null)
  useEffect(() => {
    if (selectedNode?.type !== 'chart') {
      setSelectedChartData(null)
      return
    }
    let alive = true
    void window.slidesApi.getChartData(current, selectedNode.sourceId).then((d) => {
      if (alive) setSelectedChartData(d)
    })
    return () => {
      alive = false
    }
  }, [selectedNode, current, slides])

  const contextElementType = useMemo((): ContextElementType => {
    if (selectedNode) {
      return contextElementTypeForNode(selectedNode)
    }

    if (selectedIds.length >= 2) {
      const nodes = selectedIds.map((id) => findNodeCtx(id)?.node)
      if (nodes.every((n) => n?.type === 'shape')) return 'shape'
      if (
        nodes.every((n) => n && (n.type === 'shape' || n.type === 'picture' || n.type === 'group'))
      )
        return 'mixed'
    }
    return null
  }, [selectedNode, selectedIds, findNodeCtx])

  const contextPictureCanCutout = useMemo(() => {
    if (selectedNode?.type !== 'picture') return false
    const pic = selectedNode as PictureRenderNode
    return !pic.media && !!pic.dataUrl
  }, [selectedNode])

  const contextPictureStroke = useMemo(() => {

    const strokeable = (n: RenderNode | undefined): PictureRenderNode | undefined => {
      if (!n) return undefined
      if (n.type === 'picture' || n.type === 'shape') return n as PictureRenderNode
      if (n.type === 'group')
        return (n as GroupRenderNode).children.find(
          (c) => c.type === 'picture' || c.type === 'shape',
        ) as PictureRenderNode | undefined
      return undefined
    }
    let s: PictureRenderNode['stroke']
    for (const id of selectedIds) {
      s = strokeable(findNodeCtx(id)?.node)?.stroke
      if (s) break
    }
    return s ? { color: s.color, widthPt: s.widthPt, dashPreset: s.dashPreset } : null
  }, [selectedIds, findNodeCtx])

  const contextChartStyle = useMemo(
    () =>
      selectedNode?.type === 'chart' ? ((selectedNode as ChartRenderNode).styleInfo ?? null) : null,
    [selectedNode],
  )

  const tableStyleFlags = useMemo(() => {
    if (selectedNode?.type !== 'table') return null
    const tbl = selectedNode as TableRenderNode
    const flags = tbl.styleFlags ?? { firstRow: false, bandRow: false }
    return { ...flags, rtl: tbl.rtl === true }
  }, [selectedNode])

  const tableActiveCell = useMemo(
    () =>
      editingCell &&
      selectedNode?.type === 'table' &&
      selectedNode.sourceId === editingCell.sourceId
        ? { row: editingCell.row, col: editingCell.col }
        : null,
    [editingCell, selectedNode],
  )

  const [chartColorSchemes, setChartColorSchemes] = useState<Array<{
    key: string
    label: string
    colors: string[]
  }> | null>(null)
  useEffect(() => {
    if (selectedNode?.type !== 'chart') return
    let stale = false

    void window.slidesApi.getChartColorSchemes?.().then((r) => {
      if (!stale && r) setChartColorSchemes(r)
    })
    return () => {
      stale = true
    }
  }, [selectedNode])

  const onEditTableStyle = useCallback(
    (op: Omit<EditTableStyleOp, 'slideIndex' | 'sourceId'>) =>
      styleActions.onEditTableStyle(ctxRef.current, op),
    [],
  )
  const onEditChart = useCallback(
    (op: Omit<EditChartOp, 'slideIndex' | 'sourceId'>) =>
      styleActions.onEditChart(ctxRef.current, op),
    [],
  )

  const [chartDataDialogOpen, setChartDataDialogOpen] = useState(false)
  const [chartDataDialogInit, setChartDataDialogInit] = useState<ChartDataDialogInit | null>(null)

  const openChartDataDialog = useCallback(
    (sourceId?: string) => styleActions.openChartDataDialog(ctxRef.current, sourceId),
    [],
  )

  const hasTextSelection = useMemo(
    () =>
      selectedIds.some((id) => {
        const n = slide?.nodes.find((x) => x.sourceId === id)
        return !!n && (n.type === 'shape' || n.type === 'text' || n.type === 'table')
      }),
    [selectedIds, slide],
  )

  const lastFontRef = useRef<{ family: string; sizePt: number; sizeMixed?: boolean } | null>(null)
  const fontStatus = useMemo(() => {
    let st: { family: string; sizePt: number; sizeMixed?: boolean } | null = null
    if (inTextEdit) {
      st = selFont
    } else if (selectedIds.length) {
      const runs: Array<{ family: string; sizePt: number }> = []
      for (const n of slide?.nodes ?? []) {
        if (selectedIds.includes(n.sourceId)) collectFontRuns(n, slide?.scale ?? 1, runs)
      }
      if (runs.length) {
        const families = new Set(runs.map((r) => r.family))
        const sizes = runs.map((r) => r.sizePt)
        const minSize = Math.min(...sizes)
        st = {
          family: families.size === 1 ? runs[0]!.family : '',
          sizePt: minSize,
          sizeMixed: sizes.some((s) => s !== minSize),
        }
      } else {
        st = lastFontRef.current
      }
    }
    if (!st && defaultFont) st = { family: defaultFont, sizePt: 18 }
    if (st) lastFontRef.current = st
    return st
  }, [inTextEdit, selFont, selectedIds, slide, defaultFont])

  const curBulletChar = useMemo(() => {
    void paraFmtTick
    if (inTextEdit) {

      const live = liveBulletChar()
      if (live !== undefined) return live
    }
    if (editingCell) {

      const tbl = findNodeCtx(editingCell.sourceId)?.node
      if (tbl?.type !== 'table') return null
      const cell = tbl.cells.find((c) => c.row === editingCell.row && c.col === editingCell.col)
      if (!cell) return null
      const cellFound = new Set<string>()
      collectBodyBulletChars(cell.text, cellFound)
      return cellFound.size === 1 ? [...cellFound][0]! : null
    }
    const ids = selectedIds.length ? selectedIds : editing ? [editing.sourceId] : []
    if (!ids.length) return null
    const found = new Set<string>()

    for (const id of ids) {
      const node = findNodeCtx(id)?.node
      if (node) collectBulletChars(node, found)
    }
    if (found.size !== 1) return null
    return [...found][0]!
  }, [selectedIds, editing, editingCell, inTextEdit, findNodeCtx, paraFmtTick])

  const curAlign = useMemo((): ParaAlign | null => {
    if (inTextEdit) return selAlign
    if (!selectedIds.length) return null
    const found = new Set<ParaAlign>()
    for (const id of selectedIds) {
      const node = findNodeCtx(id)?.node
      if (node) collectAligns(node, found)
    }
    return found.size === 1 ? [...found][0]! : null
  }, [inTextEdit, selAlign, selectedIds, findNodeCtx])

  const curRtl = useMemo((): boolean | null => {
    if (inTextEdit) return selRtl
    if (!selectedIds.length) return null
    const found = new Set<boolean>()
    for (const id of selectedIds) {
      const node = findNodeCtx(id)?.node
      if (node) collectRtls(node, found)
    }
    return found.size === 1 ? [...found][0]! : null
  }, [inTextEdit, selRtl, selectedIds, findNodeCtx])

  const renderContext: ActionCtx = {
    slides,
    setSlides,
    current,
    setCurrent,
    selectedSlides,
    setSelectedSlides,
    slide,
    path,
    setPath,
    setDirty,
    setStatus,
    images,
    selectedIds,
    setSelectedIds,
    editing,
    setEditing,
    editingCell,
    setEditingCell,
    enteredGroupId,
    setEnteredGroupId,
    enteredGroupNode,
    selectedNode,
    ungroupedSets,
    setUngroupedSets,
    hasClipboard,
    setHasClipboard,
    canPasteSlide,
    setCanPasteSlide,
    pasteFloater,
    setPasteFloater,
    brushFormat,
    setBrushFormat,
    brushMode,
    setBrushMode,
    inkTool,
    setInkTool,
    viewMode,
    animations,
    setAnimations,
    selAnim,
    setSelAnim,
    setHoverAnim,
    setTransition,
    animByParagraph,
    timingIdx,
    slideShow,
    setSlideShow,
    presenter,
    setPresenter,
    setCustomShows,
    setCustomShowDlgOpen,
    pendingRehearse,
    setPendingRehearse,
    pendingRecording,
    setPendingRecording,
    sections,
    setSections,
    renamingSec,
    setRenamingSec,
    setCollapsedSecs,
    ctxMenu,
    setCtxMenu,
    cropTarget,
    setCropTarget,
    overlayOpen,
    cutoutTarget,
    setCutoutTarget,
    editPointsTarget,
    setEditPointsTarget,
    commitEditPoints,
    linkDialog,
    setLinkDialog,
    redactDialog,
    setRedactDialog,
    setHfDialog,
    setEqDialogOpen,
    setChartDataDialogInit,
    setChartDataDialogOpen,
    setFindOpen,
    setPrintDlgOpen,
    zoom,
    setZoom,
    masterItems,
    layouts: layoutsResult?.layouts ?? null,
    showRuler,
    showGrid,
    showGuides,
    toggleRuler: () => setShowRuler((v) => !v),
    toggleGrid: () => setShowGrid((v) => !v),
    toggleGuides: () => setShowGuides((v) => !v),
    recorderRef,
    setRecording,
    editingActiveRef,
    applySlide,
    applyDeck,
    flushNotes,
    findNodeCtx,
    groupIdOf,
    startEdit,
    undo,
    redo,
    onTransform,
    openBgFormat,
    openFormat,
    newComment: () => openComments(true),
    openChangeShape: (targetId, x, y) => setShapeGalleryAt({ targetId, x, y }),
  }
  ctxRef.current = renderContext

  useLayoutEffect(() => {
    committedExportContextRef.current = renderContext
  }, [slides, images, path])

  const ctxItems = useMemo(
    () => buildCtxItems(ctxRef.current),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [
      ctxMenu,
      slides,
      sections,
      hasClipboard,
      canPasteSlide,
      selectedIds,
      slide,
      lang,
      layoutsResult,
      showRuler,
      showGrid,
      showGuides,
    ],
  )

  const onInkTool = useCallback((tool: InkTool) => {
    setInkTool(tool)
    if (tool !== 'select') {
      setSelectedIds([])
      setEditing(null)
    }
  }, [])

  const commitInk = useCallback(
    (stroke: InkStroke) => arrangeActions.commitInk(ctxRef.current, stroke),
    [],
  )
  const eraseInk = useCallback(
    (sourceIds: string[]) => arrangeActions.eraseInk(ctxRef.current, sourceIds),
    [],
  )
  const inkCount = useMemo(() => (slide ? inkNodesOf(slide).length : 0), [slide])
  const clearInk = useCallback(() => arrangeActions.clearInk(ctxRef.current), [])

  const _fileName = slide ? path?.split('/').pop() || t('appUntitledPresentation') : undefined

  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__neuproseControl = (req: ControlRequest) =>
      handleSlidesControl(req, {
        slides,
        path,
        current,
        selectedIds,
        setCurrent,
        setSelectedIds,
        clearEditing: () => setEditing(null),
      })
  })

  const applySlideSize = (cx: number, cy: number) =>
    void window.slidesApi.setSlideSize({ cx, cy }).then((all) => {
      if (all) {
        setSlides(all)

        setSelectedIds([])
        setEditing(null)
        setDirty(true)
      }
    })

  return (
    <div className="app">
      <ToastHost />
      <Ribbon
        hasDoc={!!slide}
        deckEmpty={deckEmpty}
        canUndo={histState.canUndo}
        canRedo={histState.canRedo}
        dirty={dirty}
        editing={!!editing || !!editingCell}
        autoSave={autoSave}
        onAutoSaveChange={setAutoSave}
        onOpen={() => void openDialog()}
        onSave={() => void save()}
        onUndo={() => void undo()}
        onRedo={() => void redo()}
        onSaveAs={() => void saveAs()}
        onNameWithAi={() => void nameWithAi()}
        onExportPdf={() => void exportPdf()}
        onPrint={() => setPrintDlgOpen(true)}
        onExportImages={() => void exportImages('png')}
        onExportImagesJpg={() => void exportImages('jpg')}
        onFormat={onFormat}
        zoom={zoom}
        onZoom={previewZoom}
        showThumbs={showThumbs}
        onToggleThumbs={() => setShowThumbs((v) => !v)}
        aiOpen={showAi}
        onToggleAi={toggleAi}
        onAiPreset={(text, opts) => pushAiPreset(text, true, undefined, undefined, opts?.slideShot)}
        onPickShape={pickShape}
        onInsertImage={() => void insertImage()}
        onFormatBackground={openBgFormat}
        onApplyTheme={(preset) => void applyThemePreset(preset)}
        onAddSlide={() => void addSlide()}
        onAddSection={() => void addSectionAt(current)}
        onAddSlideWithLayout={(lp) => void addSlideWithLayout(lp)}
        layouts={layoutsResult?.layouts ?? null}
        layoutSize={layoutsResult?.size ?? null}
        formatOpen={showFormat}
        onToggleFormat={() =>
          setShowFormat((v) => {
            if (!v) {
              setShowAnimPane(false)
              setShowBgFormat(false)
            }
            return !v
          })
        }
        hasSelection={selectedIds.length > 0}
        hasTextSelection={hasTextSelection}
        canPaste={hasClipboard}
        onCopy={() => void copySelected()}
        onCut={() => void cutSelected()}
        onPaste={() => void pasteClipboard()}
        hasBrushFormat={brushFormat !== null}
        brushMode={brushMode}
        onFormatBrushClick={onFormatBrushClick}
        onFormatBrushDoubleClick={onFormatBrushDoubleClick}
        onTextColor={onTextColor}
        onAlign={onAlign}
        onStrike={onStrike}
        onTextToggle={onTextToggle}
        onElementTextColor={onElementTextColor}
        onFindReplace={() => setFindOpen(true)}
        animByParagraph={animByParagraph}
        onToggleAnimByParagraph={() => setAnimByParagraph((v) => !v)}
        onSetLayout={(layoutPath) =>
          void slideActions.setSlideLayoutAt(ctxRef.current, current, layoutPath)
        }
        onResetLayout={() => void slideActions.setSlideLayoutAt(ctxRef.current, current)}
        onSlideSize={applySlideSize}
        getSlideSize={() => window.slidesApi.getSlideSize()}
        onCustomSlideSize={() =>
          void window.slidesApi.getSlideSize().then((size) => {
            if (size) setSlideSizeDialog(size)
          })
        }
        onParagraphFormat={onParagraphFormat}
        onDirection={onDirection}
        curBulletChar={curBulletChar}
        curAlign={curAlign}
        curRtl={curRtl}
        curFontFamily={fontStatus?.family ?? null}
        curFontSizePt={fontStatus?.sizePt ?? null}
        curFontSizeMixed={fontStatus?.sizeMixed ?? false}
        onFontFamily={onFontFamily}
        onFontSize={onFontSize}
        onInsertTable={(rows, cols) => void insertTable(rows, cols)}
        transition={transition}
        onTransition={(kind, all) => {
          void applyTransition(kind, all)
          if (!all) previewTransitionOnCanvas(kind)
        }}
        selectedAnimEffect={selectedAnimEffect}
        selectionIsMedia={
          selectedNode?.type === 'picture' && !!(selectedNode as PictureRenderNode).media
        }
        timingAnim={timingIdx >= 0 ? animations[timingIdx]! : null}
        timingIdx={timingIdx}
        onApplyAnimation={applyAnimation}
        onAnimHoverPreview={hoverPreviewAnimation}
        onAnimHoverEnd={endHoverPreview}
        onAddAnimation={addAnimation}
        onApplyMotionPath={applyMotionPath}
        onAnimTiming={patchAnimTiming}
        onMoveAnim={moveAnimation}
        animPaneOpen={showAnimPane}
        onToggleAnimPane={toggleAnimPane}
        animCount={animations.length}
        onAnimPreview={startAnimationPreview}
        onSlideShow={startSlideShow}
        onPresenterView={startPresenterView}
        onCustomShow={() => setCustomShowDlgOpen(true)}
        onRehearse={startRehearseShow}
        onRecord={startRecordShow}
        onClearNarration={clearNarration}
        currentHidden={!!slide?.hidden}
        onToggleHidden={() => void toggleHidden()}
        inkTool={inkTool}
        onInkTool={onInkTool}
        inkPresets={inkPresets}
        inkActiveId={inkActive.id}
        onInkPresets={onInkPresets}
        onInkActivate={setInkActiveId}
        inkCount={inkCount}
        onInkClearAll={() => void clearInk()}
        viewMode={viewMode}
        onViewMode={onViewMode}
        onSlideMaster={() => void enterMasterView()}
        onZoomFit={zoomToFit}
        showRuler={showRuler}
        onToggleRuler={() => setShowRuler((v) => !v)}
        showGrid={showGrid}
        onToggleGrid={() => setShowGrid((v) => !v)}
        showGuides={showGuides}
        onToggleGuides={() => setShowGuides((v) => !v)}
        showNotes={showNotes}
        onToggleNotes={() => setShowNotes((v) => !v)}
        commentsOpen={showComments}
        onToggleComments={() => (showComments ? setShowComments(false) : openComments(false))}
        onNewComment={() => openComments(true)}
        commentCount={comments.length}
        onInsertIcon={(def, color) => void insertIcon(def, color)}
        onInsertChart={(kind) => void insertChart(kind)}
        onInsertSmartArt={(def) => void insertSmartArt(def)}
        onInsertWordArt={(preset) => void insertWordArt(preset)}
        onInsertField={(type) => void insertField(type)}
        onOpenLink={() => void openLinkDialog()}
        onOpenZoom={setZoomDialog}
        hasSections={sections.length > 0}
        slideCount={slides.length}
        currentSlide={current}
        onOpenHeaderFooter={() => void openHeaderFooter()}
        onOpenEquation={() => setEqDialogOpen(true)}
        onInsertMedia={(kind) => void insertMediaFile(kind)}
        onInsertModel3d={() => void insertModel3dFile()}
        recording={recording}
        onToggleScreenRecord={() => void toggleScreenRecord()}
        contextElementType={contextElementType}
        onModel3dView={
          model3dNode
            ? (rot) =>
                void model3dActions.storeModel3dView(
                  ctxRef.current,
                  model3dNode.sourceId,
                  model3dNode.box,
                  rot,
                )
            : undefined
        }
        tabRequest={contextTabRequest}
        contextElementId={selectedNode?.sourceId}
        contextSlideIndex={current}
        contextChartStyle={contextChartStyle}
        chartColorSchemes={chartColorSchemes}
        contextPictureCanCutout={contextPictureCanCutout}
        contextPictureStroke={contextPictureStroke}
        onPictureStroke={(stroke) => {

          for (const id of selectedIds) {
            const n = findNodeCtx(id)?.node
            if (!n) continue
            if (n.type === 'picture' || n.type === 'shape') {
              void onStroke(id, stroke)
            } else if (n.type === 'group') {
              for (const c of (n as GroupRenderNode).children) {
                if (c.type === 'picture' || c.type === 'shape')
                  void window.slidesApi
                    .editStroke({
                      slideIndex: current,
                      sourceId: c.sourceId,
                      stroke,
                      groupId: n.sourceId,
                    })
                    .then((r) => r && applySlide(current, r))
              }
            }
          }
        }}
        onChangeShape={
          selectedNode?.type === 'shape' && !selectedNode.line
            ? (prst) => {
                void window.slidesApi
                  .changeShape({
                    slideIndex: current,
                    sourceId: selectedNode.sourceId,
                    prst,
                    groupId: groupIdOf(selectedNode.sourceId),
                  })
                  .then((r) => r && applySlide(current, r))
              }
            : undefined
        }
        onShapeStyle={(s) => {

          void (async () => {
            const applyTo = async (shape: ShapeRenderNode, groupId?: string) => {
              const st = shape.stroke
              const stroke = { color: s.stroke, widthPt: st?.widthPt ?? 1, dash: s.dash ?? 'solid' }
              if (groupId) {
                const r1 = await window.slidesApi.editFill({
                  slideIndex: current,
                  sourceId: shape.sourceId,
                  fill: s.fill,
                  groupId,
                })
                if (r1) applySlide(current, r1)
                const r2 = await window.slidesApi.editStroke({
                  slideIndex: current,
                  sourceId: shape.sourceId,
                  stroke,
                  groupId,
                })
                if (r2) applySlide(current, r2)
              } else {
                await onFill(shape.sourceId, s.fill)
                await onStroke(shape.sourceId, stroke)
              }
            }
            for (const id of selectedIds) {
              const n = findNodeCtx(id)?.node
              if (n?.type === 'shape') {
                await applyTo(n as ShapeRenderNode)
              } else if (n?.type === 'group') {
                for (const c of (n as GroupRenderNode).children) {
                  if (c.type === 'shape') await applyTo(c as ShapeRenderNode, n.sourceId)
                }
              }
            }
          })()
        }}
        onShapeFill={(fill) => {
          void (async () => {
            for (const id of selectedIds) {
              const n = findNodeCtx(id)?.node
              if (n?.type === 'shape') {
                await onFill(id, fill)
              } else if (n?.type === 'group') {
                for (const c of (n as GroupRenderNode).children) {
                  if (c.type !== 'shape') continue
                  const r = await window.slidesApi.editFill({
                    slideIndex: current,
                    sourceId: c.sourceId,
                    fill,
                    groupId: n.sourceId,
                  })
                  if (r) applySlide(current, r)
                }
              }
            }
          })()
        }}
        onShapeFillImage={(mode, source) => {
          void (async () => {
            const targets: Array<{ sourceId: string; groupId?: string }> = []
            for (const id of selectedIds) {
              const n = findNodeCtx(id)?.node
              if (n?.type === 'shape') {
                targets.push({ sourceId: id })
              } else if (n?.type === 'group') {
                for (const c of (n as GroupRenderNode).children) {
                  if (c.type === 'shape')
                    targets.push({ sourceId: c.sourceId, groupId: n.sourceId })
                }
              }
            }
            if (targets.length === 0) return
            const r = await window.slidesApi.editImageFill({
              slideIndex: current,
              targets,
              mode,
              ...(source ? { source } : {}),
            })
            if (r) applySlide(current, r)
          })()
        }}
        contextShapeFill={
          selectedNode?.type === 'shape'
            ? (selectedNode as ShapeRenderNode).fill.kind === 'solid'
              ? toPickerHex(
                  (selectedNode as ShapeRenderNode & { fill: { color: string } }).fill.color,
                )
              : (selectedNode as ShapeRenderNode).fill.kind === 'none'
                ? 'none'
                : null
            : null
        }
        onPictureCrop={startCrop}
        cropActive={cropTarget != null}
        onPictureCutout={startCutout}
        onPictureReplace={() => void replacePicture()}
        onPictureRotate={(delta) => void rotateSelected(delta)}
        onPictureOpacity={(opacity) => {
          if (!selectedNode || selectedNode.type !== 'picture') return
          void window.slidesApi
            .editPictureOpacity({ slideIndex: current, sourceId: selectedNode.sourceId, opacity })
            .then((r) => r && applySlide(current, r))
        }}
        onEditTableStyle={(op) => void onEditTableStyle(op)}
        tableStyleFlags={tableStyleFlags}
        tableActiveCell={tableActiveCell}
        onEditChart={(op) => void onEditChart(op)}
        onOpenChartDataDialog={() => void openChartDataDialog()}
        onArrange={(op) => void alignSelected(op)}
        onFlip={(axis) => void flipSelected(axis)}
        canDistribute={selectedIds.length >= 3}
      />

      <div className="app-main" data-preview={!!nativeDraftPreview || showLayers || undefined}>
        {slide && viewMode !== 'reading' && viewMode !== 'sorter' && (
          <div
            className={`ai-dock${showAi && aiSettings ? '' : ' collapsed ai-dock-off'}${
              agentSidebarResize.resizing ? ' is-resizing' : ''
            }`}
            style={{ '--ai-panel-width': `${agentSidebarResize.width}px` } as React.CSSProperties}
          >
            {showAi && agentSidebarResize.handle}
            {/* always mounted once settings load: collapse must not drop state or in-flight runs */}
            {aiSettings ? (
              <AiPanel
                key={aiPanelKey}
                scopeQuote={activeQuote ? { label: activeQuote.label, excerpt: activeQuote.excerpt, preview: activeQuote.preview,
                  focusToken: activeQuote.focusToken, selectionKey: activeQuote.focusToken, onDismiss: dismissQuote } : undefined}
                slides={slides}
                current={current}
                selectedIds={selectedIds}
                deckEmpty={deckEmpty}
                images={images}
                applySlide={applySlide}
                applyDeck={applyDeck}
                fitWidthPx={FIT_WIDTH}
                settings={aiSettings}
                preset={aiPreset}
                open={showAi}
                hideRail={true}
                onExpand={toggleAi}
                onCollapse={toggleAi}
                onUndo={() => void undo()}
                onPathChange={(p) => {
                  setPath(p)
                  setDirty(false)
                }}
                onBeforeRun={async () => {
                  await fileActions.flushActiveEdit(ctxRef.current)
                  await flushNotes()
                }}
                currentFilePath={path}
                editQueue={editQueue}
                onQueueEditInstruction={(key, instruction) =>
                  setEditQueue((prev) =>
                    prev.map((it) => (it.key === key ? { ...it, instruction } : it)),
                  )
                }
                onQueueRemove={(key) => setEditQueue((prev) => prev.filter((it) => it.key !== key))}
                onQueueClear={() => setEditQueue([])}
                onQueueFocus={focusQueueItem}
                onQueueConsume={(keys) =>
                  setEditQueue((prev) => prev.filter((it) => !keys.includes(it.key)))
                }
              />
            ) : null}
            {showAi && aiSettings && agentSidebarResize.handle}
          </div>
        )}
        <div className="app-content">
          {missingFonts.length > 0 && (
            <div className="font-missing-banner">
              <span className="fmb-text">
                {t('fontMissingBanner')}
                <span className="fmb-fonts">{missingFonts.join(', ')}</span>
              </span>
              <button
                className="fmb-download"
                disabled={fontBannerBusy}
                onClick={() => void downloadMissingFonts()}
              >
                {fontBannerBusy ? t('ribbonFontDownloading') : t('fontMissingDownloadAll')}
              </button>
              <button
                className="fmb-dismiss"
                onClick={() => {
                  missingFontsDismissed.current = true
                  setMissingFonts([])
                }}
              >
                {t('fontMissingDismiss')}
              </button>
            </div>
          )}
          <div className="workspace">
            {!slide ? (
              <div className="start-screen start-booting">{t('appStartOpening')}</div>
            ) : viewMode === 'reading' ? (
              (() => {

                const availH = Math.max(240, winSize.h - 40 - 112 - 24 - 76)
                const availW = Math.max(320, winSize.w - 120)
                const readW = Math.round(
                  Math.min(availW, availH * (slide.widthPx / slide.heightPx)),
                )
                return (
                  <div className="reading-view">
                    <div
                      className="reading-slide"
                      data-tip={t('appReadingSlideTitle')}
                      onClick={() => setCurrent((c) => Math.min(c + 1, slides.length - 1))}
                    >
                      <SlideThumb slide={slide} images={images} width={readW} />
                    </div>
                    <div className="reading-bar">
                      <button
                        disabled={current === 0}
                        onClick={() => setCurrent((c) => Math.max(c - 1, 0))}
                      >
                        {t('appReadingPrev')}
                      </button>
                      <span className="reading-page">
                        {current + 1} / {slides.length}
                      </span>
                      <button
                        disabled={current === slides.length - 1}
                        onClick={() => setCurrent((c) => Math.min(c + 1, slides.length - 1))}
                      >
                        {t('appReadingNext')}
                      </button>
                      <button className="reading-exit" onClick={() => onViewMode('normal')}>
                        {t('appReadingExit')}
                      </button>
                    </div>
                  </div>
                )
              })()
            ) : viewMode === 'sorter' ? (
              <div
                className="sorter-view"
                role="listbox"
                tabIndex={0}
                ref={sorterViewRef}
                onContextMenu={(e) => onGapContextMenu(e, true)}
              >
                {slides.map((s, i) => (
                  <div
                    key={i}
                    data-index={i}
                    role="option"
                    aria-selected={selectedSlides.includes(i)}
                    className={`sorter-item ${i === current ? 'active' : selectedSlides.includes(i) ? 'selected' : ''} ${s.hidden ? 'thumb-hidden' : ''}${thumbDragCls(i)}`}
                    data-tip={s.hidden ? t('appSorterHiddenTitle') : t('appSorterItemTitle')}
                    {...thumbDragProps(i, true)}
                    onClick={(e) => selectThumb(i, e)}
                    onDoubleClick={() => {
                      selectThumb(i)
                      onViewMode('normal')
                    }}
                    onContextMenu={(e) => openThumbMenu(i, e)}
                  >
                    {visibleSorterItems.has(i) ? (
                      <SlideThumb slide={s} images={images} width={208} />
                    ) : (
                      <div className="thumb-placeholder" style={thumbBox(s, 208)} />
                    )}
                    <span className="sorter-num">{i + 1}</span>
                    {pasteFloater?.index === i && (
                      <PasteOptionsFloater
                        mode={pasteFloater.mode}
                        onSelect={repasteSlideAs}
                        onDismiss={() => setPasteFloater(null)}
                      />
                    )}
                  </div>
                ))}
              </div>
            ) : (
              <>
                {viewMode === 'outline' ? (
                  <div className="outline-pane" role="listbox" tabIndex={0}>
                    {slides.map((s, i) => {
                      const o = outlineOf(s)
                      return (
                        <div
                          key={i}
                          role="option"
                          aria-selected={i === current}
                          className={`outline-item ${i === current ? 'active' : ''}`}
                          onClick={() => selectThumb(i)}
                        >
                          <span className="outline-num">{i + 1}</span>
                          <div className="outline-body">
                            <div className="outline-title">{o.title || t('appOutlineNoText')}</div>
                            {o.lines.slice(0, 5).map((t, j) => (
                              <div key={j} className="outline-line">
                                {t}
                              </div>
                            ))}
                            {o.lines.length > 5 && (
                              <div className="outline-line outline-more">…</div>
                            )}
                          </div>
                        </div>
                      )
                    })}
                  </div>
                ) : (
                  showThumbs && (
                    <>
                      <div
                        className="slide-list"
                        role="listbox"
                        tabIndex={0}
                        ref={thumbsListRef}
                        style={{ width: thumbsW }}
                        onContextMenu={(e) => onGapContextMenu(e)}
                      >
                        {(() => {

                          const thumbW = Math.max(60, thumbsW - 24)
                          const thumbItem = (s: RenderSlide, i: number) => {
                            return (
                            <div
                              key={s.partPath ?? i}
                              data-index={i}
                              role="option"
                              aria-selected={selectedSlides.includes(i)}
                              className={`thumb ${i === current ? 'active' : selectedSlides.includes(i) ? 'selected' : ''} ${s.hidden ? 'thumb-hidden' : ''}${thumbDragCls(i)}`}
                              data-tip={s.hidden ? t('appThumbHiddenTitle') : undefined}
                              {...thumbDragProps(i)}
                              onClick={(e) => selectThumb(i, e)}
                              onContextMenu={(e) => openThumbMenu(i, e)}
                            >
                              {visibleThumbs.has(i) ? (
                                <SlideThumb slide={s} images={images} width={thumbW} />
                              ) : (
                                <div className="thumb-placeholder" style={thumbBox(s, thumbW)} />
                              )}
                              <span className="thumb-num">{i + 1}</span>
                              {pasteFloater?.index === i && (
                                <PasteOptionsFloater
                                  mode={pasteFloater.mode}
                                  onSelect={repasteSlideAs}
                                  onDismiss={() => setPasteFloater(null)}
                                />
                              )}
                            </div>
                          )}
                          if (!sectionGroups) return slides.map((s, i) => thumbItem(s, i))
                          return sectionGroups.map((g, gi) => {
                            const collapsed = g.id != null && collapsedSecs.has(g.id)
                            return (
                              <div key={g.id ?? `lead-${gi}`} className="section-group">
                                <div
                                  className={`section-header${g.id == null ? ' section-header-none' : ''}`}
                                  onClick={g.id != null ? () => toggleSection(g.id!) : undefined}
                                  onContextMenu={(e) => {
                                    e.preventDefault()
                                    setCtxMenu({
                                      kind: 'section',
                                      x: e.clientX,
                                      y: e.clientY,
                                      sectionId: g.id,
                                    })
                                  }}
                                  title={g.id != null ? t('appSectionHeaderTitle') : undefined}
                                >
                                  {g.id != null && (
                                    <span
                                      className={`section-arrow${collapsed ? '' : ' open'}`}
                                      aria-hidden="true"
                                    >
                                      <V2Icon name="chevron-right" size={12} />
                                    </span>
                                  )}
                                  {renamingSec && g.id != null && renamingSec.id === g.id ? (
                                    <input
                                      className="section-rename-input"
                                      autoFocus
                                      value={renamingSec.value}
                                      onClick={(e) => e.stopPropagation()}
                                      onChange={(e) =>
                                        setRenamingSec({ id: g.id!, value: e.target.value })
                                      }
                                      onKeyDown={(e) => {
                                        if (e.key === 'Enter') commitRenameSection()
                                        else if (e.key === 'Escape') setRenamingSec(null)
                                      }}
                                      onBlur={commitRenameSection}
                                    />
                                  ) : (
                                    <span
                                      className="section-name"
                                      onDoubleClick={
                                        g.id != null
                                          ? () => setRenamingSec({ id: g.id!, value: g.name })
                                          : undefined
                                      }
                                    >
                                      {g.id == null ? t('appSectionDefault') : g.name}
                                    </span>
                                  )}
                                  <span className="section-count">{g.end - g.start}</span>
                                </div>
                                {!collapsed &&
                                  slides
                                    .slice(g.start, g.end)
                                    .map((s, k) => thumbItem(s, g.start + k))}
                              </div>
                            )
                          })
                        })()}
                      </div>
                      <div className="thumb-resizer" onPointerDown={startThumbsResize} />
                    </>
                  )
                )}
                <div className="stage-col">
                  {showRuler && (
                    <div className="ruler-row">
                      <div className="ruler-corner" />
                      <StageRuler
                        unit={rulerUnit}
                        zoom={zoom}
                        slideLen={slide.widthPx}
                        origin={rulerOrigin?.x ?? 0}
                        wrapRef={stageWrapRef}
                        onGuidePreview={(client) => {
                          const pos = Math.min(1, Math.max(0, guideFracAt('h', client)))
                          setGuidePreview({ axis: 'h', pos })
                          setGuideBubble({
                            x: client.x,
                            y: client.y,
                            text: formatRulerValue(pos, slide.heightPx, rulerUnit),
                          })
                        }}
                        onGuideCommit={(client) => {
                          setGuidePreview(null)
                          setGuideBubble(null)

                          const raw = guideFracAt('h', client)
                          if (raw < -0.02 || raw > 1.02) return
                          setGuides((g) => [
                            ...g,
                            { axis: 'h', pos: Math.min(1, Math.max(0, raw)) },
                          ])
                          setShowGuides(true)
                        }}
                      />
                    </div>
                  )}
                  <div className="ruler-track">
                    {showLayers && (
                        <SlideLayerPreview slide={slide} images={images} onClose={closeLayers}
                          onSelect={sourceId => {
                            setEnteredGroupId(null)
                            setAgentTextSelection(null)
                            setSelectedIds([sourceId])
                            closeLayers()
                          }} />
                    )}
                    {!showLayers && !nativeDraftPreview && <SlidesStreamOverlay />}
                    {nativeDraftPreview && (
                      <NativeDraftPreview preview={nativeDraftPreview} onClose={() => setNativeDraftPreview(null)} />
                    )}
                    {showRuler && (
                      <StageRuler
                        vertical
                        unit={rulerUnit}
                        zoom={zoom}
                        slideLen={slide.heightPx}
                        origin={rulerOrigin?.y ?? 0}
                        wrapRef={stageWrapRef}
                        onGuidePreview={(client) => {
                          const pos = Math.min(1, Math.max(0, guideFracAt('v', client)))
                          setGuidePreview({ axis: 'v', pos })
                          setGuideBubble({
                            x: client.x,
                            y: client.y,
                            text: formatRulerValue(pos, slide.widthPx, rulerUnit),
                          })
                        }}
                        onGuideCommit={(client) => {
                          setGuidePreview(null)
                          setGuideBubble(null)

                          const raw = guideFracAt('v', client)
                          if (raw < -0.02 || raw > 1.02) return
                          setGuides((g) => [
                            ...g,
                            { axis: 'v', pos: Math.min(1, Math.max(0, raw)) },
                          ])
                          setShowGuides(true)
                        }}
                      />
                    )}
                    <div
                      className={`stage-wrap${stageFitsViewport ? ' stage-fits-viewport' : ''}${brushMode ? ' format-brush-mode' : ''}`}
                      ref={stageWrapRef}
                      onMouseDownCapture={() => {

                        if (slideRailHasFocus()) (document.activeElement as HTMLElement).blur()
                      }}
                    >
                      {/* transform: scale() doesn't grow layout, so the scroll range ignores the
                    zoomed size and the left/top overflow becomes unreachable; the zoom-box
                    is sized to the scaled dimensions to give the scroller the real extent */}
                      <div
                        ref={zoomBoxRef}
                        className="stage-zoom-box"
                        style={
                          scaleBox
                            ? { width: scaleBox.w * zoom, height: scaleBox.h * zoom }
                            : undefined
                        }
                      >
                        <div
                          ref={stageScaleRef}
                          className="stage-scale"
                          style={{ transform: `scale(${zoom})`, transformOrigin: 'top left' }}
                        >
                          <div
                            ref={stageRelRef}
                            className={`stage-rel${transPreviewKind ? ` tp-${transPreviewKind}` : ''}`}
                            onAnimationEnd={(e) => {
                              if (e.target === e.currentTarget) setTransPreviewKind(null)
                            }}
                            style={{
                              position: 'relative',
                              width: slide.widthPx,
                              height: slide.heightPx,
                            }}
                            onDragOver={(e) => {
                              if (e.dataTransfer.types.includes('Files')) e.preventDefault()
                            }}
                            onDrop={(e) => {

                              const files = Array.from(e.dataTransfer.files)
                                .map((f) => ({ f, kind: classifyDroppedFile(f.name, f.type) }))
                                .filter(
                                  (x): x is { f: File; kind: 'image' | 'video' | 'audio' } =>
                                    x.kind !== 'other',
                                )
                              if (!files.length) return
                              e.preventDefault()
                              const rect = e.currentTarget.getBoundingClientRect()
                              const at = {
                                x: ((e.clientX - rect.left) / rect.width) * slide.widthPx,
                                y: ((e.clientY - rect.top) / rect.height) * slide.heightPx,
                              }
                              for (const { f, kind } of files) {
                                if (kind !== 'image') {
                                  void insertDroppedMedia(f, kind, at)
                                  continue
                                }
                                void f.arrayBuffer().then((buf) => {
                                  const ext = fileExt(f.name) || 'png'
                                  void insertExternalImage(
                                    bytesToBase64(new Uint8Array(buf)),
                                    ext === 'jpeg' ? 'jpg' : ext,
                                    at,
                                  )
                                })
                              }
                            }}
                          >
                            <SlideCanvas
                              ref={canvasRef}
                              slide={slide}
                              selectedIds={selectedIds}
                              onSelect={handleCanvasSelect}
                              onEditText={startEdit}
                              onTransform={onTransform}
                              onEditTableCell={startEditCell}
                              onTableColResize={onTableColResize}
                              onTableRowResize={(id, row, hPx) =>
                                void onTableRowResize(id, row, hPx)
                              }
                              onPlayMedia={(id) => void startMediaPlayback(id)}
                              onOpenContextTab={openContextTab}
                              onEditChartData={openChartDataDialog}
                              onContextMenu={onCanvasContextMenu}
                              onMarqueeSelect={(ids) => {
                                setAgentTextSelection(null)
                                setSelectedIds(ids)
                              }}
                              onDuplicateTo={(ids, dx, dy) => void duplicateSelected(ids, dx, dy)}
                              onTransformMulti={onTransformMulti}
                              onTransformCancel={onTransformCancel}
                              images={images}
                              zoom={zoom}
                              enteredGroupId={enteredGroupId}
                              onEnterGroup={handleEnterGroup}
                              onEditConnectorEndpoints={onEditConnectorEndpoints}
                              drawMode={drawKind ? { kind: drawKind } : null}
                              onDrawCommit={commitDraw}
                              onDrawCancel={() => {
                                drawKindRef.current = null
                                setDrawKind(null)
                              }}
                              onAdjust={onAdjust}
                              editPoints={editPointsTarget}
                              onEditPoints={commitEditPoints}
                              onEditPointsVertex={(vertex) =>
                                setEditPointsTarget((prev) => (prev ? { ...prev, vertex } : prev))
                              }
                              onEditPointsDragging={(dragging) =>
                                setEditPointsTarget((prev) => (prev ? { ...prev, dragging } : prev))
                              }
                              editingText={
                                editing
                                  ? { sourceId: editing.sourceId }
                                  : editingCell
                                    ? {
                                        sourceId: editingCell.sourceId,
                                        cell: { row: editingCell.row, col: editingCell.col },
                                      }
                                    : null
                              }
                            />
                            {showGrid && <div className="grid-overlay" />}
                            {showGuides &&
                              guides.map((g, gi) => (
                                <div
                                  key={`${g.axis}${gi}`}
                                  className={`guide-line guide-${g.axis} guide-draggable`}
                                  style={
                                    g.axis === 'v'
                                      ? { left: `${g.pos * 100}%` }
                                      : { top: `${g.pos * 100}%` }
                                  }
                                  data-tip={t('appGuideDragTip')}
                                  onPointerDown={(e) => {
                                    e.preventDefault()
                                    e.currentTarget.setPointerCapture(e.pointerId)
                                    const host = e.currentTarget.parentElement!
                                    const rect = host.getBoundingClientRect()
                                    const move = (ev: PointerEvent) => {
                                      const p = Math.min(
                                        1,
                                        Math.max(
                                          0,
                                          g.axis === 'v'
                                            ? (ev.clientX - rect.left) / rect.width
                                            : (ev.clientY - rect.top) / rect.height,
                                        ),
                                      )
                                      setGuides((list) =>
                                        list.map((x, i) => (i === gi ? { ...x, pos: p } : x)),
                                      )
                                      setGuideBubble({
                                        x: ev.clientX,
                                        y: ev.clientY,
                                        text: formatRulerValue(
                                          p,
                                          g.axis === 'v' ? slide.widthPx : slide.heightPx,
                                          rulerUnit,
                                        ),
                                      })
                                    }
                                    const up = (ev: PointerEvent) => {
                                      window.removeEventListener('pointermove', move)
                                      window.removeEventListener('pointerup', up)
                                      setGuideBubble(null)

                                      const outside =
                                        ev.clientX < rect.left - 24 ||
                                        ev.clientX > rect.right + 24 ||
                                        ev.clientY < rect.top - 24 ||
                                        ev.clientY > rect.bottom + 24
                                      if (outside)
                                        setGuides((list) => list.filter((_, i) => i !== gi))
                                    }
                                    window.addEventListener('pointermove', move)
                                    window.addEventListener('pointerup', up)
                                  }}
                                  onDoubleClick={() =>
                                    setGuides((list) => list.filter((_, i) => i !== gi))
                                  }
                                />
                              ))}
                            {guidePreview && (
                              <div
                                className={`guide-line guide-${guidePreview.axis}`}
                                style={
                                  guidePreview.axis === 'v'
                                    ? { left: `${guidePreview.pos * 100}%` }
                                    : { top: `${guidePreview.pos * 100}%` }
                                }
                              />
                            )}
                            {editing && editNode && !editNode.mathParagraphs && (
                              <TextEditOverlay
                                node={editNode}
                                scale={slide.scale}
                                caretPoint={editing.caret}
                                replaceWith={editing.replaceWith}
                                selectAll={editing.selectAll}
                                onCommit={commitEdit}
                                onDirtyChange={(changed) => reportEditorDirty(editing, changed)}
                                onCancel={() => {
                                  if (editing.discardIfEmpty) void discardEmptyTextBox()
                                  else setEditing(null)
                                }}
                                onNextPlaceholder={
                                  isMac
                                    ? undefined
                                    : (paragraphs) => void nextPlaceholder(paragraphs)
                                }
                                onFollowLink={followRunLink}
                                frameColor={selectionChromeColor(slide, images, editNode.box)}
                                zoom={zoom}
                                onContextMenu={onTextContextMenu}
                                onFrameDrag={(ev) => {

                                  setEditing(null)
                                  canvasRef.current?.startNodeDrag(editing.sourceId, ev)
                                }}
                              />
                            )}
                            {editingCell && cellEditNode && (
                              <TextEditOverlay
                                node={cellEditNode}
                                scale={slide.scale}
                                onCommit={commitCellEdit}
                                onDirtyChange={(changed) => reportEditorDirty(editingCell, changed)}
                                onCancel={() => setEditingCell(null)}
                                onTabNav={(paragraphs, dir) => void navigateCell(paragraphs, dir)}
                                onFollowLink={followRunLink}
                                frameColor={selectionChromeColor(slide, images, cellEditNode.box)}
                                zoom={zoom}
                                onContextMenu={onTextContextMenu}
                              />
                            )}
                            {model3dNode && !mediaPlay && !cropTarget && (
                              <Model3dTurnHandle
                                key={model3dNode.sourceId}
                                node={model3dNode}
                                slideIndex={current}
                                onTurn={(rot, view) =>
                                  model3dActions.storeModel3dView(
                                    ctxRef.current,
                                    model3dNode.sourceId,
                                    model3dNode.box,
                                    rot,
                                    view,
                                  )
                                }
                              />
                            )}
                            {mediaPlay && mediaPlayNode && (
                              <div
                                style={{
                                  position: 'absolute',
                                  left: mediaPlayNode.box.x,
                                  top: mediaPlayNode.box.y,
                                  width: mediaPlayNode.box.w,
                                  height:
                                    mediaPlay.kind === 'video'
                                      ? mediaPlayNode.box.h
                                      : Math.max(mediaPlayNode.box.h, 40),
                                  zIndex: 20,
                                  background: mediaPlay.kind === 'video' ? '#000' : 'transparent',
                                  borderRadius: 4,
                                  overflow: 'hidden',
                                  boxShadow: '0 2px 12px rgba(0,0,0,.35)',
                                }}
                              >
                                {mediaPlay.kind === 'video' ? (
                                  <video
                                    src={mediaPlay.dataUrl}
                                    controls
                                    autoPlay
                                    style={{ width: '100%', height: '100%', objectFit: 'contain' }}
                                  />
                                ) : (
                                  <audio
                                    src={mediaPlay.dataUrl}
                                    controls
                                    autoPlay
                                    style={{ width: '100%' }}
                                  />
                                )}
                                <button
                                  onClick={() => setMediaPlay(null)}
                                  data-tip={t('appMediaCloseTitle')}
                                  aria-label={t('appMediaCloseTitle')}
                                  style={{
                                    position: 'absolute',
                                    top: 4,
                                    right: 4,
                                    width: 22,
                                    height: 22,
                                    lineHeight: '20px',
                                    padding: 0,
                                    border: 'none',
                                    borderRadius: '50%',
                                    background: 'rgba(0,0,0,.55)',
                                    color: '#fff',
                                    cursor: 'pointer',
                                  }}
                                >
                                  ×
                                </button>
                              </div>
                            )}
                            {animPreview > 0 && (
                              <AnimPreviewOverlay
                                key={animPreview}
                                slide={slide}
                                images={images}
                                items={animations}
                                onDone={endAnimationPreview}
                              />
                            )}
                            {hoverAnim && animPreview === 0 && (
                              <AnimPreviewOverlay
                                key={`hover-${hoverAnim.nonce}`}
                                slide={slide}
                                images={images}
                                items={hoverAnim.items}
                                onDone={endHoverPreview}
                              />
                            )}
                            {cropTarget && (
                              <CropOverlay
                                box={cropTarget.box}
                                fullBox={cropTarget.fullBox}
                                imgSrc={cropTarget.dataUrl}
                                onConfirm={(rect) => void commitCrop(rect)}
                                onCancel={cancelCrop}
                              />
                            )}
                            {inkTool !== 'select' && !editing && (
                              <InkOverlay
                                slide={slide}
                                tool={inkTool}
                                color={inkActive.color}
                                width={inkActive.width}
                                onCommit={(stroke) => void commitInk(stroke)}
                                onErase={(ids) => void eraseInk(ids)}
                              />
                            )}
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>
                  {guideBubble && (
                    <div
                      className="ruler-bubble"
                      style={{ left: guideBubble.x + 14, top: guideBubble.y + 16 }}
                    >
                      {guideBubble.text}
                    </div>
                  )}
                  {/* Notes pane, PowerPoint-style: shown by default at a few
                      lines tall, typed into directly; drag the top edge to any
                      height (dragging to the very bottom hides it); the
                      ribbon/status Notes buttons hide/show it entirely. When
                      hidden, an invisible strip along the bottom edge stays
                      grabbable to pull the pane back out, like PPT's splitter. */}
                  {path && slides.length > 0 &&
                    <ResearchDemoGuide documentPath={path} currentSlide={current} onSelectSlide={setCurrent} />}
                  {slides[current]?.partPath && <SlideEvidenceBar key={(path ?? '') + ':' + slides[current]!.partPath}
                    partPath={slides[current]!.partPath!} />}
                  {!showNotes && (
                    <div className="notes-pull-zone" onMouseDown={(e) => startNotesDrag(e, 0)} />
                  )}
                  {showNotes && (
                    <div
                      className={`notes-pane${notesHeight < 60 ? ' notes-thin' : ''}`}
                      style={{ height: notesHeight }}
                    >
                      <div
                        className="notes-resize-handle"
                        onMouseDown={(e) => startNotesDrag(e, notesHeight)}
                      />
                      <textarea
                        value={notesText}
                        placeholder={
                          notesHeight < 60 ? t('appNotesClickToAdd') : t('appNotesPlaceholder')
                        }
                        onChange={(e) => onNotesChange(e.target.value)}
                        onBlur={() => void flushNotes().catch(() => undefined)}
                      />
                      {notesHeight >= 72 && <div className="notes-tools">
                        {slides[current]?.partPath && <SlideSourcePractice key={(path ?? '') + ':' + slides[current]!.partPath}
                          documentPath={path} partPath={slides[current]!.partPath!} />}
                        {estimatedNotesSeconds !== null && <small className="notes-estimate" title={t('appSpeakingRate')}>
                          {t('appSpeakingPage', { time: formatClock(estimatedNotesSeconds * 1000) })}
                        </small>}
                      </div>}
                    </div>
                  )}
                </div>
                {showBgFormat ? (
                  <FormatBackgroundPane
                    key={current}
                    slide={slide}
                    onApply={(op, all) => void onBackground(op, all)}
                    onCollapse={() => setShowBgFormat(false)}
                  />
                ) : showFormat ? (
                  <FormatPane
                    node={selectedNode}
                    viewScale={slide?.scale}
                    slideSizePx={slide ? { w: slide.widthPx, h: slide.heightPx } : undefined}
                    onTransform={onTransform}
                    sizeRequest={formatSizeNonce}
                    onSizeRequestDone={() => setFormatSizeNonce(0)}
                    onFill={(id, fill) => void onFill(id, fill)}
                    onImageFill={(id) =>
                      void window.slidesApi
                        .editImageFill({
                          slideIndex: current,
                          targets: [{ sourceId: id }],
                          mode: 'stretch',
                        })
                        .then((r) => r && applySlide(current, r))
                    }
                    onTextAnchor={(id, anchor) =>
                      void window.slidesApi
                        .setTextAnchor({ slideIndex: current, sourceId: id, anchor })
                        .then((r) => r && applySlide(current, r))
                    }
                    onTextBodyProps={(id, props) =>
                      void window.slidesApi
                        .setTextBodyProps({ slideIndex: current, sourceId: id, props })
                        .then((r) => r && applySlide(current, r))
                    }
                    onEffects={(id, effects) => sendEffects(current, id, effects)}
                    onStroke={(id, stroke) => void onStroke(id, stroke)}
                    onCollapse={() => setShowFormat(false)}
                    onPictureCrop={startCrop}
                    onPictureCutout={startCutout}
                    pictureCanCutout={contextPictureCanCutout}
                    chartData={selectedChartData}
                    onChartPointColor={(si, pi, color) =>
                      void onEditChart({ pointColors: { [si]: { [pi]: color } } })
                    }
                  />
                ) : showAnimPane ? (
                  <AnimationPane
                    slideIndex={current}
                    items={animations}
                    selected={selAnim}
                    onSelect={setSelAnim}
                    onMove={moveAnimation}
                    onDelete={deleteAnimation}
                    onPreview={startAnimationPreview}
                    onCollapse={() => setShowAnimPane(false)}
                  />
                ) : showComments ? (
                  <CommentsPane
                    slideIndex={current}
                    comments={comments}
                    focusNonce={commentsFocusNonce}
                    onAdd={(text) => void addComment(text)}
                    onDelete={(c) => void deleteComment(c)}
                    onCollapse={() => setShowComments(false)}
                  />
                ) : null}
              </>
            )}
          </div>

          <footer className="status-bar">
            <div className="status-left">
              {slide ? (
                <span className="status-item">
                  {t('appStatusBarSlide', { current: current + 1, total: slides.length })}
                </span>
              ) : (
                t('appStatusBarReady')
              )}
              {status && <span className="status-msg"> — {status}</span>}
            </div>
            <div className="status-right">
              {slide && (viewMode === 'normal' || viewMode === 'outline') && (
                <button ref={layerTrigger} type="button" className="deck-layer-toggle"
                  data-testid="slide-layer-preview-toggle" aria-label={t('appLayerPreview')}
                  title={t('appLayerPreview')} aria-pressed={showLayers}
                  disabled={!!nativeDraftPreview || !!editing || !!editingCell || !!brushMode ||
                    (slide.nodes.length === 0 && slide.background.kind !== 'image')}
                  onClick={() => setLayerSlide(showLayers ? null : slide)}>
                  <Layers size={16} aria-hidden="true" />
                  <span>{t('appLayerPreview')}</span>
                </button>
              )}
              {hasDoc && (
                <button
                  className={`status-notes-btn${showNotes ? ' on' : ''}`}
                  data-tip={showNotes ? t('appNotesHide') : t('appNotesShow')}
                  onClick={() => setShowNotes((v) => !v)}
                >
                  <IconNotes size={18} />
                  <span>{t('appNotesLabel')}</span>
                </button>
              )}
              {hasDoc && (
                <button
                  className="status-play-btn"
                  data-tip={t('ribbonFromCurrentTip')}
                  aria-label={t('ribbonFromCurrentTip')}
                  onClick={() => startSlideShow(false)}
                >
                  <IconPlayBoxed size={18} />
                </button>
              )}
              <ZoomControls zoom={zoom} onPreview={previewZoom} />
            </div>
          </footer>
        </div>
      </div>

      {masterItems && (
        <MasterView
          key={masterItems[0]?.partPath}
          initialItems={masterItems}
          onClose={() => void closeMasterView()}
        />
      )}

      {slideShow && slides.length > 0 && (
        <SlideShowView
          slides={slideShow.captured?.slides ?? slides}
          images={images}
          startAt={slideShow.startAt}
          customOrder={slideShow.customOrder}
          rehearseMode={slideShow.rehearse}
          onRehearseDone={onRehearseDone}
          recordMode={slideShow.record}
          onRecordDone={onRecordDone}
          onExit={exitSlideShow}
        />
      )}

      {presenter && slides.length > 0 && (
        <PresenterView
          slides={slides}
          images={images}
          startAt={presenter.startAt}
          onExit={exitPresenterView}
          onUseSlideShow={switchPresenterToShow}
        />
      )}

      {chartDataDialogOpen && chartDataDialogInit && (
        <ChartDataDialog
          init={chartDataDialogInit}
          onClose={() => setChartDataDialogOpen(false)}
          onConfirm={(categories, series) => {
            setChartDataDialogOpen(false)
            void styleActions.onEditChart(ctxRef.current, { categories, series }, chartDataDialogInit.target)
          }}
        />
      )}

      {linkDialog && (
        <LinkDialog
          initial={linkDialog.initial}
          slideCount={slides.length}
          currentSlide={current}
          onApply={(target) => void applyLink(target)}
          onClose={() => setLinkDialog(null)}
        />
      )}
      {redactDialog && (
        <RedactDialog
          seed={redactDialog.seed}
          onSubmit={(label) => void applyRedaction(label)}
          onCancel={() => setRedactDialog(null)}
        />
      )}
      {hfDialog && (
        <HeaderFooterDialog
          initial={hfDialog}
          onApply={(opts) => void applyHf(opts)}
          onClose={() => setHfDialog(null)}
        />
      )}
      {editing && editNode?.mathParagraphs && (
        <EquationSourceEditor
          key={`${current}:${editing.groupId ?? ''}:${editing.sourceId}`}
          node={editNode}
          slideIndex={current}
          groupId={editing.groupId}
          onApplied={(result) => {
            if (result.slides) setSlides(result.slides)
            setDirty(true)
          }}
          onClose={() => setEditing(null)}
        />
      )}
      {eqDialogOpen && (
        <EquationDialog
          onInsert={insertEquation}
          onClose={() => setEqDialogOpen(false)}
        />
      )}
      {zoomDialog && (
        <ZoomDialog
          mode={zoomDialog}
          slides={slides}
          images={images}
          sections={sections}
          currentSlide={current}
          onInsert={(keys) => void insertZooms(zoomDialog, keys)}
          onClose={() => setZoomDialog(null)}
        />
      )}

      {slideSizeDialog && (
        <SlideSizeDialog
          initial={slideSizeDialog}
          defaultUnit={rulerUnit}
          onApply={(cx, cy) => {
            setSlideSizeDialog(null)
            applySlideSize(cx, cy)
          }}
          onClose={() => setSlideSizeDialog(null)}
        />
      )}

      {cutoutTarget && (
        <CutoutDialog
          dataUrl={cutoutTarget.dataUrl}
          onApply={(png) => void applyCutout(png)}
          onCancel={() => setCutoutTarget(null)}
        />
      )}

      {customShowDlgOpen && (
        <CustomShowDialog
          shows={customShows}
          slideCount={slides.length}
          onChange={updateCustomShows}
          onPlay={playCustomShow}
          onClose={() => setCustomShowDlgOpen(false)}
        />
      )}

      {printDlgOpen && (
        <PrintDialog
          slides={slides}
          images={images}
          current={current}
          onClose={() => setPrintDlgOpen(false)}
          setStatus={setStatus}
        />
      )}

      {findOpen && (
        <FindReplaceDialog
          slides={slides}
          onNavigate={(si, id) => {
            setCurrent(si)
            setSelectedIds([id])
          }}
          onReplaced={(update) => {
            setSlides((current) => mergeSlideUpdate(current, update))
            setDirty(true)
          }}
          onClose={() => setFindOpen(false)}
        />
      )}

      {pendingRehearse && (
        <div className="modal-backdrop as-v2-backdrop" onClick={() => setPendingRehearse(null)}>
          <div
            className="modal as-v2-modal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="rehearse-modal-title"
            onClick={(e) => e.stopPropagation()}
          >
            <h2 id="rehearse-modal-title" className="as-v2-modal-title">
              {t('appRehearseTitle')}
            </h2>
            <p className="rehearse-summary">
              {t('appRehearseSummary', {
                duration: formatClock(pendingRehearse.seconds.reduce((a, b) => a + b, 0) * 1000),
              })}
            </p>
            <div className="modal-actions as-v2-modal-footer">
              <button className="as-v2-btn" onClick={() => setPendingRehearse(null)}>
                {t('appRehearseDiscard')}
              </button>
              <button
                className="primary as-v2-btn is-primary"
                onClick={() => void saveRehearseTimings()}
              >
                {t('appRehearseSave')}
              </button>
            </div>
          </div>
        </div>
      )}

      {pendingRecording && (
        <div className="modal-backdrop as-v2-backdrop" onClick={() => setPendingRecording(null)}>
          <div
            className="modal as-v2-modal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="record-modal-title"
            onClick={(e) => e.stopPropagation()}
          >
            <h2 id="record-modal-title" className="as-v2-modal-title">
              {t('appRecordTitle')}
            </h2>
            <p className="rehearse-summary">
              {t('appRecordSummary', { duration: formatClock(pendingRecording.endMs) })}
            </p>
            <div className="modal-actions as-v2-modal-footer">
              <button className="as-v2-btn" onClick={() => setPendingRecording(null)}>
                {t('appRecordDiscard')}
              </button>
              <button className="primary as-v2-btn is-primary" onClick={() => void saveRecording()}>
                {t('appRecordSave')}
              </button>
            </div>
          </div>
        </div>
      )}

      {askState && askTargets.length > 0 && (
        <AiAskPopover
          targets={askTargets}
          getAnchorRect={getAskAnchorRect}
          queueFull={editQueue.length >= EDIT_QUEUE_MAX}
          onSubmit={(instruction) => {
            askClosedAtRef.current = Date.now()
            commitAsk(instruction)
          }}
          onCancel={() => {
            askClosedAtRef.current = Date.now()
            setAskState(null)
          }}
          onSendNow={
            askState.itemKey
              ? undefined
              : (instruction) => {
                  askClosedAtRef.current = Date.now()
                  setAskState(null)

                  pushAiPreset(
                    buildSelectionInstruction(current, askTargets, instruction),
                    true,
                    instruction,
                    undefined,
                    undefined,
                    askScopeQuote(),
                  )
                }
          }
        />
      )}

      {ctxMenu && (
        <ContextMenu
          x={ctxMenu.x}
          y={ctxMenu.y}
          items={aiSidebarEnabled && (ctxMenu.kind === 'element' || ctxMenu.kind === 'text') ? [
            { label: lang === 'zh' ? '插入到对话' : lang === 'zh-TW' ? '插入到對話' : 'Insert into chat',
              disabled: !agentQuote || (ctxMenu.kind === 'text' ? ctxMenu.collapsed || quoteKind !== 'text' : quoteKind !== 'object'),
              onClick: () => { void insertSelectionIntoChat() } }, null, ...ctxItems,
          ] : ctxItems}
          onClose={() => setCtxMenu(null)}
          keepEdit={ctxMenu.kind === 'text'}
        />
      )}

      {shapeGalleryAt && (
        <ShapeGalleryPopover
          x={shapeGalleryAt.x}
          y={shapeGalleryAt.y}
          onPick={(prst) => {
            const { targetId } = shapeGalleryAt
            void window.slidesApi
              .changeShape({
                slideIndex: current,
                sourceId: targetId,
                prst,
                groupId: groupIdOf(targetId),
              })
              .then((r) => r && applySlide(current, r))
          }}
          onClose={() => setShapeGalleryAt(null)}
        />
      )}
    </div>
  )
}

function anchorClamp(v: number | undefined, min: number, max: number): number | undefined {
  return v == null ? undefined : Math.min(Math.max(v, min), max)
}

function ZoomControls({
  zoom,
  onPreview,
}: {
  readonly zoom: number
  readonly onPreview: (z: number | ((current: number) => number)) => void
}) {
  const [live, setLive] = useState(() => Math.round(zoom * 100))

  useEffect(() => setLive(Math.round(zoom * 100)), [zoom])

  const step = (dir: 1 | -1) => {
    setLive((v) => Math.round(notchStep(v / 100, dir) * 100))
    onPreview((z) => notchStep(z, dir))
  }
  return (
    <>
      <button className="zoom-btn" onClick={() => step(-1)}>
        −
      </button>
      <input
        className="zoom-slider"
        type="range"
        min={ZOOM_MIN * 100}
        max={ZOOM_MAX * 100}
        step={5}
        style={
          {
            '--zoom-pct': `${((live - ZOOM_MIN * 100) / ((ZOOM_MAX - ZOOM_MIN) * 100)) * 100}%`,
          } as React.CSSProperties
        }
        value={live}
        onChange={(e) => {
          const v = Number(e.target.value)
          setLive(v)
          onPreview(v / 100)
        }}
      />
      <button className="zoom-btn" onClick={() => step(1)}>
        +
      </button>
      <span className="zoom-value">{live}%</span>
    </>
  )
}
