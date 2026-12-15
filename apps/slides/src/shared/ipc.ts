import type { Lang } from '@neuprose/i18n'
import type { AiPanelPrefs } from '@neuprose/ui'

import type { RenderSlide } from '@neuprose/pptx-render'

export type SlideEvidenceStatus = 'opened' | 'unbound' | 'outside-project' | 'changed' | 'missing' | 'position-unavailable' | 'unavailable'

export interface ResearchDemoGuidePages {
  evidenceSlide: number
  editSlide: number
}

export interface AnnotatedCaptureElement {
  index: number
  tag: string
  id: string
  sourceId: string
  type: string
  groupId?: string
  boxPx: { x: number; y: number; w: number; h: number }
  boxPt: { x: number; y: number; w: number; h: number }
  rotationDeg: number
  textSummary?: string
}

export interface AnnotatedCaptureOptions {
  showGrid?: boolean
  showBoxes?: boolean
  includeDecorations?: boolean
  pixelRatio?: number
}

export interface AnnotatedCaptureOutput {
  pngBase64: string
  widthPx: number
  heightPx: number
  canvasPt: { width: number; height: number }
  annotations: AnnotatedCaptureElement[]
}

export interface AnnotatedCaptureRequest {
  requestId: string
  slide: RenderSlide
  options?: AnnotatedCaptureOptions
}

export interface AnnotatedCaptureResult {
  requestId: string
  ok: boolean
  output?: AnnotatedCaptureOutput
  error?: string
}

export interface SlidesAgentFocusCapture {
  token: string
  partPath: string
  selectedIds: string[]
  selectionText?: string
  selectionExcerpt?: string
}
import type { CustGeomPathCmd, SlideComment, SectionInfo } from '@neuprose/pptx-engine'
import type { FontSizeStep } from '@neuprose/pptx-ops/font-size'

import type { CatalogEntry as FontCatalogEntry } from '@neuprose/electron-utils/font-store'
import type { PrintDuplex, PrintJobOptions, PrinterInfo } from '@neuprose/electron-utils/print-job'
import type { PrinterOption } from '@neuprose/electron-utils/printer-options'

export type { PrintDuplex, PrintJobOptions, PrinterInfo }
export type { PrinterOption }
import type { LayoutSkeleton } from '../renderer/ai/layout-skeleton'
import type {
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
} from '@neuprose/ai-provider'

import type {
  EditRun,
  EditParagraph,
  ScriptBoxOp,
  ScriptStylePatch,
  ScriptEditOp,
  ApplyEditScriptOp,
  LinkTargetOp,
} from '@neuprose/pptx-ops'

export type {
  EditRun,
  EditParagraph,
  ScriptBoxOp,
  ScriptStylePatch,
  ScriptEditOp,
  ApplyEditScriptOp,
  LinkTargetOp,
}

export type { SlideComment, SectionInfo } from '@neuprose/pptx-engine'

export type {
  AiProviderConfig,
  AiProviderId,
  AiProviderMeta,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
} from '@neuprose/ai-provider'
export { AI_PROVIDERS } from '@neuprose/ai-provider/browser'
export type { AgentToolCall, AgentToolDef } from '@neuprose/agent-core'

export type UiTheme = 'light' | 'dark' | 'system'

export interface AutoSaveDefault {
  on: boolean
  updatedAt: number
}

export interface SetEffectsPatch {

  shadow?: {
    color: string
    blurRad: number
    dist: number
    dirDeg: number
    inner?: boolean
    sx?: number
    sy?: number
    kxDeg?: number
    kyDeg?: number
    algn?: string
  } | null
  glow?: { color: string; radius: number } | null

  reflection?: { blurRad: number; startA: number; endPos: number; dist: number } | null
  softEdge?: number | null
}

export interface OpenResult {
  path: string
  slides: RenderSlide[]

  size: { cx: number; cy: number }

  defaultFont?: string
}

export const ATTACHMENT_IMAGE_EXTS = new Set(['png', 'jpg', 'jpeg', 'gif', 'webp'])

export interface AttachmentMeta {

  path: string
  name: string

  ext: string
  sizeBytes: number
}

export interface AttachmentAddResult {
  accepted: AttachmentMeta[]

  rejected: string[]
}

export interface AttachmentReadResult {
  ok: boolean
  error?: string
  name?: string

  totalChars?: number

  text?: string
  offset?: number
}

export interface AttachmentImageResult {
  ok: boolean

  base64?: string
  mime?: string
  error?: string
}

export interface DesktopFilesApi {

  pickAttachments(): Promise<AttachmentAddResult | null>

  addAttachmentPaths(paths: string[]): Promise<AttachmentAddResult>

  addPastedImage(data: ArrayBuffer, ext: string): Promise<AttachmentAddResult>

  readAttachment(path: string, offset: number, maxChars: number): Promise<AttachmentReadResult>

  readAttachmentImage(path: string): Promise<AttachmentImageResult>

  getPathForFile(file: File): string
}

export interface ApplyTxnOp {
  ops: unknown[]

  isolation?: 'atomic' | 'per_op'

  dryRun?: boolean
}

export interface ApplyTxnResult {
  applied: boolean
  dryRun?: boolean

  plan?: string[]
  failures?: Array<{ index: number; error: string }>

  records?: Array<{ op: string; target?: string; created?: string[]; note?: string }>

  slides?: RenderSlide[]
}

export interface AiRunFailure {
  kind: 'error' | 'stopped'

  instruction: string

  streamed: string
  error?: string
  tools?: string[]
  durationMs?: number
}

export interface EditTextOp {
  slideIndex: number
  sourceId: string
  paragraphs: EditParagraph[]

  groupId?: string
}

export interface SetElementFontOp {
  slideIndex: number
  sourceIds: string[]
  fontFamily?: string
  fontSizePt?: number

  fontSizeStep?: FontSizeStep

  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean

  color?: string

  groupId?: string
}

export interface SetElementParagraphFormatOp {
  slideIndex: number
  sourceIds: string[]

  bullet?: 'char' | 'number' | 'blip' | 'none'

  bulletChar?: string

  bulletFont?: string

  numType?: string

  startAt?: number

  bulletImage?: { base64: string; ext: string }

  bulletHangEmu?: number

  bulletSizePct?: number

  bulletColor?: string

  lineSpacingPct?: number

  spaceBeforePt?: number
  spaceAfterPt?: number
  align?: 'left' | 'center' | 'right' | 'justify'

  rtl?: boolean

  indentDelta?: 1 | -1

  groupId?: string
}

export interface EditPictureOpacityOp {
  slideIndex: number
  sourceId: string
  opacity: number
}

export interface SetSlideSizeOp {
  cx: number
  cy: number
}

export interface SetSlideLayoutOp {
  slideIndex: number
  layoutPath?: string
}

export interface MasterPartItem {

  partPath: string
  kind: 'master' | 'layout'

  name: string
  slide: RenderSlide
}

export interface MasterEnterResult {

  items: MasterPartItem[]
}

export interface MasterEditTextOp {
  sourceId: string
  paragraphs: EditParagraph[]
}

export interface MasterEditTransformOp {
  sourceId: string
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  rotationDeg: number
  fitWidthPx: number
  preview?: boolean
}

export interface MasterEditFillOp {
  sourceId: string
  fill: string | GradientFillSpec
}

export interface MasterEditStrokeOp {
  sourceId: string
  stroke: { color: string; widthPt: number } | null
}

export interface MasterDeleteElementOp {
  sourceId: string
}

export interface MasterAddElementOp {
  kind: InsertKind
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  fitWidthPx: number

  paragraphs?: EditParagraph[]

  fillColor?: string

  stroke?: { color: string; widthPt: number }

  bodyPr?: { wrap?: 'square' | 'none'; autoFit?: 'shrink' | 'resize' }
}

export interface FindReplaceOp {
  find: string
  replace: string
  matchCase?: boolean
  firstOnly?: boolean
  slideIndex?: number
  elementId?: string
}

export type InsertKind = 'textbox' | (string & {})

export interface AddElementOp {
  slideIndex: number
  kind: InsertKind
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  fitWidthPx: number

  text?: string

  paragraphs?: EditParagraph[]

  fillColor?: string

  stroke?: { color: string; widthPt: number }

  bodyPr?: { wrap?: 'square' | 'none'; autoFit?: 'shrink' | 'resize' }
}

export interface DeleteElementOp {
  slideIndex: number
  sourceId: string
}

export interface DeleteElementsOp {
  slideIndex: number
  sourceIds: string[]
}

export interface FlipElementOp {
  slideIndex: number
  sourceIds: string[]
  axis: 'h' | 'v'

  groupId?: string
}

export interface GradientFillSpec {
  gradient: {
    from: string
    to: string

    stops?: Array<{ pos: number; color: string }>
    angleDeg?: number

    radial?: boolean

    path?: 'circle' | 'rect' | 'shape'

    center?: { x: number; y: number }
  }
}

export interface EditFillOp {
  slideIndex: number
  sourceId: string

  fill: string | GradientFillSpec

  groupId?: string
}

export interface EditFillImageOp {
  slideIndex: number
  targets: Array<{ sourceId: string; groupId?: string }>
  mode: 'stretch' | 'tile'

  source?: { base64: string; ext: string }
}

export interface EditStrokeOp {
  slideIndex: number
  sourceId: string
  stroke: {
    color: string
    widthPt: number
    dash?: string
    cap?: 'flat' | 'rnd' | 'sq'
    join?: 'round' | 'bevel' | 'miter'
    compound?: 'sng' | 'dbl' | 'thickThin' | 'thinThick' | 'tri'
    gradient?: { stops: Array<{ pos: number; color: string }>; angleDeg: number }
  } | null

  groupId?: string
}

export type EditBackgroundOp = {
  slideIndex: number
  fitWidthPx: number
} & (
  | { kind: 'solid'; color: string }
  | { kind: 'gradient'; from: string; to: string; angleDeg?: number; radial?: boolean }
  | { kind: 'image'; mode: 'stretch' | 'tile'; pick?: boolean; sourceSlideIndex?: number }
  | { kind: 'reset' }
  | { kind: 'hideGraphics'; hidden: boolean }
)

export interface CopyElementsOp {
  slideIndex: number
  sourceIds: string[]

  clipboardToken?: string

  cut?: boolean
}

export interface PasteElementsOp {
  slideIndex: number
  fitWidthPx: number
}

export interface DuplicateElementsOp {
  slideIndex: number
  sourceIds: string[]
  dxPx: number
  dyPx: number
  fitWidthPx: number
}

export interface AddInkOp {
  slideIndex: number

  base64: string
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  fitWidthPx: number
  payload: string
}

export interface AddTableOp {
  slideIndex: number
  rows: number
  cols: number
  xPx: number
  yPx: number
  wPx: number
  hPx: number

  rowHeightEmu?: number
  fitWidthPx: number
}

export interface ApplyThemeOp {

  name: string

  colors: Record<string, string>
  majorFont?: string
  minorFont?: string
  fitWidthPx: number
}

export type TransitionKind =
  | 'none'
  | 'morph'
  | 'fade'
  | 'push'
  | 'wipe'
  | 'split'
  | 'circle'
  | 'cover'
  | 'pull'
  | 'dissolve'
  | 'zoom'
  | 'random'

export type AnimDirection = 'top' | 'bottom' | 'left' | 'right'

export type AnimEffectKind =
  | 'appear'
  | 'fade'
  | 'flyIn'
  | 'wipe'

  | 'wipeDown'
  | 'splitIn'
  | 'bounce'
  | 'flipIn'
  | 'zoom'
  | 'pulse'
  | 'spin'
  | 'grow'
  | 'teeter'
  | 'disappear'
  | 'fadeOut'
  | 'flyOut'
  | 'wipeOut'
  | 'shrink'
  | 'zoomOut'
  | 'motionPath'
  | 'mediaPlay'
  | 'mediaPause'
  | 'mediaStop'

export type AnimTrigger = 'onClick' | 'withPrev' | 'afterPrev'

export interface AnimationItem {
  sourceId: string

  targetName: string
  effect: AnimEffectKind
  trigger: AnimTrigger
  durationMs: number
  delayMs: number

  motionPath?: string

  direction?: AnimDirection

  paragraph?: number

  presetXml?: string

  preset?: { id: number; cls: string; sub: number }
}

export interface ShapeKey {
  sourceId: string
  spid: number | null
  name: string
}

export interface SetAnimationsOp {
  slideIndex: number
  items: Array<Omit<AnimationItem, 'targetName'>>
}

export interface SetTransitionOp {
  slideIndex: number
  kind: TransitionKind
}

export interface SetAdvanceTimesOp {
  source?: import('./rehearsal').RehearsalSource
  times: Array<{ slideIndex: number; ms: number | null }>
}

export interface ShowTiming {
  advanceMs: number | null

  narrationIds: string[]
}

export interface SaveRecordingOp {
  source?: import('./rehearsal').RehearsalSource
  slides: Array<{ slideIndex: number; wavBase64: string; durationMs: number; advanceMs: number }>
}

export interface AddSectionOp {
  atSlideIndex: number
  name: string
}

export interface RenameSectionOp {
  id: string
  name: string
}

export interface RemoveSectionOp {
  id: string
}

export interface RemoveSectionSlidesOp {
  id: string | null
}

export interface MoveSectionOp {
  id: string
  dir: 'up' | 'down'
}

export interface MoveSlideOp {
  fromIndex: number
  toIndex: number
}

export interface SetSlideHiddenOp {
  slideIndex: number
  hidden: boolean
}

export interface SetSlidesHiddenOp {
  slideIndexes: number[]
  hidden: boolean
}

export interface DeleteSlidesOp {
  slideIndexes: number[]
}

export interface DuplicateSlidesOp {
  slideIndexes: number[]
  fitWidthPx: number
}

export interface MoveSlidesOp {
  slideIndexes: number[]
  insertAt: number
}

export interface CopySlidesOp {
  slideIndexes: number[]
  pngs?: string[]
}

export interface AddSlideOp {
  sourceIndex: number
  clearText?: boolean
  fitWidthPx: number
}

export type PasteSlideMode = 'theme' | 'source' | 'picture'

export interface PasteSlideOp {
  afterIndex: number
  fitWidthPx: number
  mode?: PasteSlideMode
}

export interface RepasteSlideOp {
  mode: PasteSlideMode
  fitWidthPx: number
}

export interface SlideUpdate {
  order: string[]
  slides: RenderSlide[]
}

export interface DeckChange {
  slides: RenderSlide[]
  size: { cx: number; cy: number }

  order?: string[]
}

export interface NativeDraftPreview {
  runId: string
  draftId: string
  revision: number
  updatedSlideId: string
  pages: Array<{
    slideId: string
    pageIndex: number
    status: 'draft' | 'needs-refinement' | 'checked'
    checkedRevision?: number
    slide: RenderSlide
  }>
}

export interface PasteSlideResult extends SlideUpdate {

  index: number

  count: number

  sourceIds?: string[]
}

export interface AddBlankSlideOp {
  sourceIndex: number
  fitWidthPx: number

  before?: boolean
}

export interface AddSlideWithLayoutOp {
  sourceIndex: number

  layoutPath: string
  fitWidthPx: number
}

export interface GetLayoutsResult {
  layouts: Array<{

    path: string
    name: string
    layoutType: string

    placeholders: Array<{
      type: string
      idx: string
      x: number
      y: number
      cx: number
      cy: number
      hint: string
    }>
  }>

  size: { cx: number; cy: number }
}

export type ReorderDirection = 'front' | 'back' | 'forward' | 'backward'
export interface ReorderElementOp {
  slideIndex: number
  sourceId: string
  dir: ReorderDirection
}

export interface EditTableCellOp {
  slideIndex: number
  sourceId: string
  row: number
  col: number
  paragraphs: EditParagraph[]
}

export interface TableStructureIpcOp {
  slideIndex: number
  sourceId: string
  kind: 'insert-row' | 'delete-row' | 'insert-col' | 'delete-col'
  index: number
  before?: boolean
}

export interface TableMergeIpcOp {
  slideIndex: number
  sourceId: string
  kind: 'merge-right' | 'merge-down' | 'split'
  row: number
  col: number
}

export interface SetTableColWidthOp {
  slideIndex: number
  sourceId: string
  col: number
  wPx: number
  fitWidthPx: number
}

export interface SetTableRowHeightOp {
  slideIndex: number
  sourceId: string
  row: number
  hPx: number
  fitWidthPx: number
}

export interface SetTableCellAnchorOp {
  slideIndex: number
  sourceId: string
  row: number
  col: number
  anchor: 'top' | 'middle' | 'bottom'
}

export interface EditPictureSrcRectOp {
  slideIndex: number
  sourceId: string

  srcRect: { l: number; t: number; r: number; b: number } | null

  boxPx?: { x: number; y: number; w: number; h: number }
  fitWidthPx?: number
}

export interface GroupElementsOp {
  slideIndex: number

  sourceIds: string[]
}

export interface UngroupElementOp {
  slideIndex: number

  sourceId: string
}

export interface BatchEditTransformOp {
  slideIndex: number
  fitWidthPx: number
  items: Array<{
    sourceId: string
    xPx: number
    yPx: number
    wPx: number
    hPx: number
    rotationDeg: number
  }>
}

export interface EditTransformOp {
  slideIndex: number
  sourceId: string

  groupId?: string

  xPx: number
  yPx: number
  wPx: number
  hPx: number
  rotationDeg: number
  fitWidthPx: number

  preview?: boolean
}

export interface EditTransformMultiOp {
  slideIndex: number
  fitWidthPx: number
  items: Array<{
    sourceId: string
    groupId?: string
    xPx: number
    yPx: number
    wPx: number
    hPx: number
    rotationDeg: number
  }>
}

export interface SetShapeGeometryOp {
  slideIndex: number
  sourceId: string
  pathPx: { w: number; h: number; cmds: CustGeomPathCmd[] }
  fitWidthPx: number
  groupId?: string
  preview?: boolean
}

export interface EditConnectorEndpointsOp {
  slideIndex: number
  sourceId: string
  x1Px: number
  y1Px: number
  x2Px: number
  y2Px: number
  fitWidthPx: number
  start?: { targetId: string; idx: number } | null
  end?: { targetId: string; idx: number } | null
}

export interface SetNotesOp {
  slideIndex: number
  text: string
}

export interface AddCommentOp {
  slideIndex: number
  text: string
}

export interface DeleteCommentOp {
  slideIndex: number
  authorId: number
  idx: number
}

export interface AddChartOp {
  slideIndex: number

  kind:
    | 'bar'
    | 'bar3D'
    | 'barStacked'
    | 'barPercentStacked'
    | 'barH'
    | 'line'
    | 'area'
    | 'pie'
    | 'pie3D'
    | 'doughnut'
    | 'scatter'
    | 'radar'
    | 'comboBarLine'
  title?: string
  categories: string[]
  series: Array<{ name: string; values: number[] }>
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  fitWidthPx: number
}

export interface AddSmartArtOp {
  slideIndex: number
  layout: 'list' | 'process' | 'cycle' | 'hierarchy' | 'pyramid' | 'matrix' | 'venn'
  items: string[]
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  fitWidthPx: number
}

export type AddImageBytesOp = {
  slideIndex: number

  base64: string
  ext: string
  fitWidthPx: number
  name?: string
} & (
  | { xPx: number; yPx: number; wPx: number; hPx: number }
  | { naturalPx: { width: number; height: number }; centerPx?: { x: number; y: number } }
)

export interface AddModel3dOp {
  slideIndex: number

  bytes: Uint8Array
  name: string

  posterBase64?: string

  aspect: number
  fitWidthPx: number
}

export interface SetModel3dViewOp {
  slideIndex: number
  sourceId: string
  rot: { ax: number; ay: number; az: number }

  posterBase64?: string
}

export interface ReplacePictureBytesOp {
  slideIndex: number
  sourceId: string

  base64: string
  ext: string

  keepSrcRect?: boolean
}

export type AddMediaBytesOp = {
  slideIndex: number
  kind: 'video' | 'audio'
  ext: string
  fitWidthPx: number
  name?: string

  natural?: { width: number; height: number }

  centerPx?: { x: number; y: number }
} & ({ base64: string } | { path: string })

export interface AddMediaResult {
  slide: RenderSlide
  sourceId: string

  warning?: string
}

export interface SetLinkOp {
  slideIndex: number
  sourceId: string

  target: LinkTargetOp | null
}

export interface HeaderFooterOp {
  footer?: string | null
  slideNum?: boolean
  date?: string | null

  dateAuto?: boolean
  fitWidthPx: number
}

export interface EditTableStyleOp {
  slideIndex: number
  sourceId: string

  styleName?: string

  firstRow?: boolean

  bandRow?: boolean

  rtl?: boolean

  shadingColor?: string | null

  borderColor?: string | null

  borderWidthPt?: number | null

  borderPreset?: 'all' | 'none' | null

  cells?: Array<{ row: number; col: number }>
}

export interface EditChartOp {
  slideIndex: number
  sourceId: string

  kind?:
    | 'bar'
    | 'bar3D'
    | 'barStacked'
    | 'barPercentStacked'
    | 'barH'
    | 'line'
    | 'area'
    | 'pie'
    | 'pie3D'
    | 'doughnut'
    | 'scatter'
    | 'radar'
    | 'comboBarLine'

  categories?: string[]
  series?: Array<{ name: string; values: number[] }>

  colorScheme?: string
  title?: string

  legendPos?: 'b' | 't' | 'r' | 'l' | 'none'
  dataLabels?: boolean
  gridlines?: boolean

  catAxisTitle?: string
  valAxisTitle?: string

  gapWidthPct?: number

  switchRowCol?: boolean

  pointColors?: Record<number, Record<number, string | null>>
}

export interface ExportImagesOp {

  dir: string

  baseName: string

  format?: 'png' | 'jpg'

  pngsBase64: string[]
}

export interface ExportImagesResult {
  ok: boolean

  paths?: string[]
  error?: string
}

export interface SavePictureOp {

  pngBase64: string

  defaultName: string
}

export interface SavePictureResult {

  ok: boolean
  path?: string
  error?: string
}

export interface ExportPdfLink {
  x: number
  y: number
  w: number
  h: number
  href: string
}

export type ExportPdfPage = { svg: string } | { png: string }

export interface FormulaRenderingReceipt {
  engine: 'chromium-mathml-v1'
  status: 'passed' | 'failed'
  equationCount: number
  checks: Array<{ sourceId: string; durableId?: string; slidePartPath: string; equationHashes: string[]; equationCount: number; passed: boolean; nontransparentPixels: number; mathBoxes: Array<{ width: number; height: number }> }>
}
export interface ExportPdfOp {
  formulaRendering?: FormulaRenderingReceipt

  filePath: string

  pages: ExportPdfPage[]

  widthPx: number
  heightPx: number

  links?: ExportPdfLink[][]

  fontCss?: string
}

export interface ExportPdfResult {
  ok: boolean
  path?: string
  error?: string
}

export interface PrintSlidesOp {
  pngsBase64: string[]
  widthPx: number
  heightPx: number

  layout?: 'full' | 'handout2' | 'handout3' | 'handout4' | 'handout6' | 'handout9' | 'notes'

  notes?: string[]

  orientation?: 'portrait' | 'landscape'

  order?: 'horizontal' | 'vertical'

  frame?: boolean

  job?: PrintJobOptions
}

export interface ShowSyncState {

  idx: number

  played: number

  playing: boolean

  fresh: boolean

  ended: boolean

  black: boolean

  white?: boolean
}

export type ShowInkEvent =
  | { type: 'laser'; x: number; y: number }
  | { type: 'stroke-start'; x: number; y: number; color: string }
  | { type: 'stroke-move'; x: number; y: number }
  | { type: 'clear' }

export type AudienceNavAction = 'next' | 'prev' | 'exit'

export type MenuCommand =
  | 'open'
  | 'save'
  | 'save-as'
  | 'name-with-ai'
  | 'export-pdf'
  | 'export-images'
  | 'export-images-jpg'
  | 'print'
  | 'zoom-in'
  | 'zoom-out'
  | 'zoom-reset'
  | 'undo'
  | 'redo'
  | 'cut'
  | 'copy'
  | 'paste'

export interface SlidesApi {

  getLanguage: () => Promise<
    Lang
  >

  onLanguageChanged: (
    handler: (
      lang: Lang,
    ) => void,
  ) => () => void

  getTheme: () => Promise<UiTheme>

  onThemeChanged: (handler: (theme: UiTheme) => void) => () => void

  getAutoSaveDefault: () => Promise<AutoSaveDefault>
  onAutoSaveDefaultChanged: (handler: (value: AutoSaveDefault) => void) => () => void

  getAiPanelPrefs: () => Promise<AiPanelPrefs>
  setAiPanelPrefs(patch: Partial<AiPanelPrefs>): Promise<AiPanelPrefs>
  onAiPanelPrefsChanged: (handler: (prefs: AiPanelPrefs) => void) => () => void

  onChromePressed: (handler: () => void) => () => void

  setShowFullScreen: (on: boolean) => Promise<void>
  openPptx: (fitWidthPx: number) => Promise<OpenResult | null>
  openPptxPath: (path: string, fitWidthPx: number) => Promise<OpenResult | null>

  privateFontFaces: () => Promise<
    Array<{ id: string; family: string; bold: boolean; italic: boolean }>
  >

  privateFontData: (id: string) => Promise<ArrayBuffer | null>

  fontCatalog: () => Promise<FontCatalogEntry[]>

  fontDownload: (family: string) => Promise<{ ok: boolean; error?: string }>

  fontInstallLocal: () => Promise<{ families: string[] }>

  fontMissing: () => Promise<string[]>

  onFontsChanged: (handler: () => void) => () => void
  consumePendingOpen: (fitWidthPx: number) => Promise<OpenResult | null>

  consumeHeadlessExport: () => Promise<{ outPath: string; rasterPages: boolean } | null>

  headlessExportDone: (result: { ok: boolean; error?: string }) => void

  newBlank: (fitWidthPx: number, size?: { cx: number; cy: number }) => Promise<OpenResult>

  landGeneratedPages: (
    pageMarkers: string[],
    fitWidthPx: number,
    mode?: 'replace' | 'append' | 'replace_at' | 'insert_at',
    atIndex?: number,
    deckName?: string,
  ) => Promise<
    | (OpenResult & {
        appendedFrom?: number
        replacedIndex?: number
        insertedIndex?: number
        fallbackReason?: string
        imageFailures?: { page: number; url: string }[]
      })
    | { error: string }
  >

  localGeneratePage: (op: {
    specJson: string
  }) => Promise<{ ok: boolean; marker?: string; error?: string; imageFailures?: string[] }>
  editText: (op: EditTextOp) => Promise<RenderSlide | null>

  setElementFont: (op: SetElementFontOp) => Promise<RenderSlide | null>

  setElementParagraphFormat: (op: SetElementParagraphFormatOp) => Promise<RenderSlide | null>

  findReplace: (op: FindReplaceOp) => Promise<{ count: number; update: SlideUpdate | null } | null>

  setSlideLayout: (op: SetSlideLayoutOp) => Promise<RenderSlide | null>

  setSlideSize: (op: SetSlideSizeOp) => Promise<RenderSlide[] | null>

  getSlideSize: () => Promise<{ cx: number; cy: number } | null>
  editTransform: (op: EditTransformOp) => Promise<RenderSlide | null>

  editTransformMulti: (op: EditTransformMultiOp) => Promise<RenderSlide | null>

  cancelTransformPreview: (op: { slideIndex: number }) => Promise<RenderSlide | null>

  editConnectorEndpoints: (op: EditConnectorEndpointsOp) => Promise<RenderSlide | null>

  batchEditTransform: (op: BatchEditTransformOp) => Promise<RenderSlide | null>

  getRenderSlides: () => Promise<RenderSlide[] | null>

  editPictureSrcRect: (op: EditPictureSrcRectOp) => Promise<RenderSlide | null>

  editPictureOpacity: (op: EditPictureOpacityOp) => Promise<RenderSlide | null>

  editImageFill: (op: EditFillImageOp) => Promise<RenderSlide | null>

  changeShape: (op: {
    slideIndex: number
    sourceId: string
    prst: string
    groupId?: string
  }) => Promise<RenderSlide | null>

  setShapeAdjust: (op: {
    slideIndex: number
    sourceId: string
    adjust: Record<string, number>
    groupId?: string
    preview?: boolean
  }) => Promise<RenderSlide | null>

  setShapeGeometry: (op: SetShapeGeometryOp) => Promise<RenderSlide | null>

  setTextAnchor: (op: {
    slideIndex: number
    sourceId: string
    anchor: 'top' | 'middle' | 'bottom'
  }) => Promise<RenderSlide | null>

  setEffects: (op: {
    slideIndex: number
    sourceId: string
    effects: SetEffectsPatch
  }) => Promise<RenderSlide | null>

  setTextBodyProps: (op: {
    slideIndex: number
    sourceId: string
    props: {
      vert?: 'horz' | 'eaVert' | 'vert' | 'vert270' | 'wordArtVert'
      autofit?: 'none' | 'shrink' | 'resize'

      insets?: Partial<{ l: number; t: number; r: number; b: number }>
      wrap?: boolean
    }
  }) => Promise<RenderSlide | null>

  clipboardExternal: () => Promise<
    | { kind: 'internal' }
    | { kind: 'slide' }
    | { kind: 'image'; base64: string; ext: string }
    | { kind: 'text'; text: string }
    | { kind: 'none' }
  >

  groupElements: (op: GroupElementsOp) => Promise<{ slide: RenderSlide; groupId: string } | null>

  ungroupElement: (op: UngroupElementOp) => Promise<RenderSlide | null>
  addElement: (op: AddElementOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  deleteElement: (op: DeleteElementOp) => Promise<RenderSlide | null>

  deleteElements: (op: DeleteElementsOp) => Promise<RenderSlide | null>
  addSlide: (op: AddSlideOp) => Promise<(SlideUpdate & { index: number }) | null>

  addBlankSlide: (op: AddBlankSlideOp) => Promise<(SlideUpdate & { index: number }) | null>

  copySlides: (op: CopySlidesOp) => Promise<boolean>

  pasteSlide: (op: PasteSlideOp) => Promise<PasteSlideResult | null>

  repasteSlide: (op: RepasteSlideOp) => Promise<PasteSlideResult | null>

  hasSlideClipboard: () => Promise<boolean>

  clipboardProbe: () => Promise<boolean>

  deleteSlide: (slideIndex: number) => Promise<SlideUpdate | null>

  deleteSlides: (op: DeleteSlidesOp) => Promise<SlideUpdate | null>

  duplicateSlides: (op: DuplicateSlidesOp) => Promise<(SlideUpdate & { index: number }) | null>

  reorderElement: (op: ReorderElementOp) => Promise<RenderSlide | null>

  editTableCell: (op: EditTableCellOp) => Promise<RenderSlide | null>

  tableStructure: (
    op: TableStructureIpcOp,
  ) => Promise<{ slide: RenderSlide; sourceId: string } | null>

  tableMerge: (op: TableMergeIpcOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>

  setTableColWidth: (op: SetTableColWidthOp) => Promise<RenderSlide | null>
  setTableRowHeight: (op: SetTableRowHeightOp) => Promise<RenderSlide | null>
  setTableCellAnchor: (op: SetTableCellAnchorOp) => Promise<RenderSlide | null>
  editFill: (op: EditFillOp) => Promise<RenderSlide | null>
  editStroke: (op: EditStrokeOp) => Promise<RenderSlide | null>

  flipElements: (op: FlipElementOp) => Promise<RenderSlide | null>

  editBackground: (op: EditBackgroundOp) => Promise<SlideUpdate | null>

  pickPictureFile: () => Promise<{ base64: string; ext: string } | null>

  insertImage: (
    slideIndex: number,
    fitWidthPx: number,
  ) => Promise<
    { slide: RenderSlide; sourceId: string } | { error: 'unsupported'; ext: string } | null
  >

  copyElements: (op: CopyElementsOp) => Promise<number>

  copyElementsImage: (clipboardToken: string, pngBase64: string) => Promise<boolean>

  pasteElements: (
    op: PasteElementsOp,
  ) => Promise<{ slide: RenderSlide; sourceIds: string[] } | null>
  duplicateElements: (
    op: DuplicateElementsOp,
  ) => Promise<{ slide: RenderSlide; sourceIds: string[] } | null>
  addTable: (op: AddTableOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>

  addInk: (op: AddInkOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>

  addChart: (op: AddChartOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>

  addSmartArt: (op: AddSmartArtOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>

  addImageBytes: (
    op: AddImageBytesOp,
  ) => Promise<
    { slide: RenderSlide; sourceId: string } | { error: 'unsupported'; ext: string } | null
  >

  replacePictureBytes: (
    op: ReplacePictureBytesOp,
  ) => Promise<RenderSlide | { error: 'unsupported'; ext: string } | null>

  insertMedia: (
    slideIndex: number,
    kind: 'video' | 'audio',
    fitWidthPx: number,
  ) => Promise<{ slide: RenderSlide; sourceId: string } | null>

  addMediaBytes: (op: AddMediaBytesOp) => Promise<AddMediaResult | null>

  getMediaData: (
    slideIndex: number,
    sourceId: string,
  ) => Promise<{ kind: 'video' | 'audio'; dataUrl: string } | null>

  pickModel3d: () => Promise<{ name: string; bytes: Uint8Array } | null>
  addModel3d: (op: AddModel3dOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>

  getModel3dData: (slideIndex: number, sourceId: string) => Promise<Uint8Array | null>
  setModel3dView: (op: SetModel3dViewOp) => Promise<RenderSlide | null>

  setLink: (op: SetLinkOp) => Promise<RenderSlide | null>

  getLink: (slideIndex: number, sourceId: string) => Promise<LinkTargetOp | null>

  getSlideLinks: (slideIndex: number) => Promise<Array<{ sourceId: string; target: LinkTargetOp }>>

  getRunLinks: (
    slideIndex: number,
  ) => Promise<
    Array<{ sourceId: string; paraIndex: number; runIndex: number; target: LinkTargetOp }>
  >

  applyHeaderFooter: (op: HeaderFooterOp) => Promise<RenderSlide[] | null>

  getHeaderFooter: (
    slideIndex: number,
  ) => Promise<{ footer: string | null; slideNum: boolean; date: string | null }>

  applyTheme: (op: ApplyThemeOp) => Promise<RenderSlide[] | { error: string } | null>

  setTransition: (op: SetTransitionOp) => Promise<boolean>

  getTransition: (slideIndex: number) => Promise<TransitionKind>
  getShowTiming: (slideIndex: number) => Promise<ShowTiming>

  setAdvanceTimes: (op: SetAdvanceTimesOp) => Promise<boolean>

  saveRecording: (op: SaveRecordingOp) => Promise<RenderSlide[] | null>
  clearNarration: (slideIndexes: number[]) => Promise<RenderSlide[] | null>

  microphoneAccess: () => Promise<boolean>

  getAnimations: (slideIndex: number) => Promise<AnimationItem[]>

  getShapeKeys: (slideIndex: number) => Promise<ShapeKey[]>

  setAnimations: (op: SetAnimationsOp) => Promise<boolean>

  setSlideHidden: (op: SetSlideHiddenOp) => Promise<RenderSlide | null>

  setSlidesHidden: (op: SetSlidesHiddenOp) => Promise<SlideUpdate | null>

  getSections: () => Promise<SectionInfo[]>

  setSections: (sections: SectionInfo[]) => Promise<SectionInfo[] | null>

  addSection: (op: AddSectionOp) => Promise<SectionInfo[] | null>
  renameSection: (op: RenameSectionOp) => Promise<SectionInfo[] | null>

  removeSection: (op: RemoveSectionOp) => Promise<SectionInfo[] | null>

  removeSectionSlides: (
    op: RemoveSectionSlidesOp,
  ) => Promise<(SlideUpdate & { sections: SectionInfo[] }) | null>

  moveSection: (op: MoveSectionOp) => Promise<(SlideUpdate & { sections: SectionInfo[] }) | null>

  moveSlide: (op: MoveSlideOp) => Promise<(SlideUpdate & { sections: SectionInfo[] }) | null>

  moveSlides: (op: MoveSlidesOp) => Promise<(SlideUpdate & { sections: SectionInfo[] }) | null>

  openEvidence: (partPath: string, index: number, expected: import('@neuprose/pipelines/slides').ResearchLocation) => Promise<SlideEvidenceStatus>
  getResearchDemoGuide: () => Promise<ResearchDemoGuidePages | null>
  getSourceExcerpts: (partPath: string) => Promise<import('@neuprose/pipelines/slides').SlideSourceExcerpt[]>
  getNotes: (slideIndex: number) => Promise<string>

  setNotes: (op: SetNotesOp) => Promise<boolean>

  getComments: (slideIndex: number) => Promise<SlideComment[]>

  addComment: (op: AddCommentOp) => Promise<SlideComment[] | null>

  deleteComment: (op: DeleteCommentOp) => Promise<SlideComment[] | null>

  nativeClipboard: (op: 'cut' | 'copy' | 'paste') => Promise<void>

  beginHistoryBatch: () => Promise<boolean>
  endHistoryBatch: () => Promise<number | null>

  applyEditScript: (
    op: ApplyEditScriptOp,
  ) => Promise<{ slide: RenderSlide; notes?: string[] } | { error: string } | null>

  applyTxn: (op: ApplyTxnOp) => Promise<ApplyTxnResult | null>

  aiSnapshotRestore: (id: number) => Promise<RenderSlide[] | null>

  undo: () => Promise<RenderSlide[] | null>
  redo: () => Promise<RenderSlide[] | null>

  editTableStyle: (
    op: EditTableStyleOp,
  ) => Promise<{ slide: RenderSlide; sourceId: string | null } | null>

  editChart: (op: EditChartOp) => Promise<{ slide: RenderSlide; sourceId: string | null } | null>

  getChartColorSchemes: () => Promise<Array<{
    key: string
    label: string
    colors: string[]
  }> | null>

  getChartData: (
    slideIndex: number,
    sourceId: string,
  ) => Promise<{
    kind: string
    title: string
    categories: string[]
    series: Array<{ name: string; values: number[] }>
    seriesColors: Array<string | undefined>
    pointColors: Array<Array<string | undefined> | undefined>
  } | null>

  pickExportDir: () => Promise<string | null>

  exportImages: (op: ExportImagesOp) => Promise<ExportImagesResult>

  pickExportPdfPath: (defaultName: string) => Promise<string | null>

  savePicture: (op: SavePictureOp) => Promise<SavePictureResult>

  exportPdf: (op: ExportPdfOp) => Promise<ExportPdfResult>

  printSlides: (op: PrintSlidesOp) => Promise<{ ok: boolean; error?: string }>

  listPrinters: () => Promise<PrinterInfo[]>

  printerOptions: (queue: string) => Promise<PrinterOption[]>
  captureAgentFocus: (capture: SlidesAgentFocusCapture) => void
  save: () => Promise<{ ok: boolean; path?: string; error?: string; slides?: RenderSlide[]; stillDirty?: boolean }>
  saveAs: (
    defaultName: string,
  ) => Promise<{ ok: boolean; path?: string; error?: string; slides?: RenderSlide[]; stillDirty?: boolean }>

  onCloseSaveRequest: (handler: () => void) => () => void

  onHistoryChanged: (handler: (state: { canUndo: boolean; canRedo: boolean }) => void) => () => void

  onDeckChanged: (handler: (state: DeckChange) => void) => () => void

  onNativeDraftPreview?: (handler: (preview: NativeDraftPreview | null) => void) => () => void
  reportCloseSaveResult: (ok: boolean) => void

  setAutoSavePref: (on: boolean) => void
  isDirty: () => Promise<boolean>
  getRecentFiles: () => Promise<string[]>
  onMenuCommand: (handler: (command: MenuCommand) => void) => () => void
  onOpened: (handler: (result: OpenResult) => void) => () => void

  onRenamed: (handler: (newPath: string) => void) => () => void
  getAiSettings: () => Promise<AiSettings>
  setAiSettings: (settings: AiSettings) => Promise<void>

  onAiSettingsChanged: (handler: () => void) => () => void

  openAiModelSettings: () => Promise<void>

  openSkillsSettings: () => Promise<void>

  skillsList: () => Promise<UserSkillEntry[]>

  skillText: (name: string) => Promise<string>
  aiStream: (request: AiStreamRequest) => Promise<void>
  aiStreamCancel: (requestId: string) => Promise<void>

  aiLogRunFailure: (entry: AiRunFailure) => Promise<void>
  webSearch: (
    query: string,
    maxResults?: number,
  ) => Promise<{
    results: Array<{ title: string; url: string; snippet: string }>
    answer?: string
    method: string

    error?: string
  }>
  imageSearch: (
    query: string,
    maxResults?: number,
  ) => Promise<{
    images: Array<{
      title: string
      imageUrl: string
      sourceUrl: string
      source: string
      width?: number
      height?: number
    }>
    method: string

    error?: string
  }>
  insertImageUrl: (op: {
    slideIndex: number
    url?: string

    base64?: string
    ext?: string
    xPx: number
    yPx: number
    wPx: number
    hPx: number
    fitWidthPx: number
  }) => Promise<{ slide: RenderSlide; sourceId: string } | null>

  replacePictureUrl: (op: {
    slideIndex: number
    sourceId: string
    url?: string

    base64?: string
    ext?: string
    keepSrcRect?: boolean
  }) => Promise<RenderSlide | null>

  generateImage: (op: {
    prompt: string
    referenceImageUrls?: string[]
    aspectRatio?: string
    transparentBackground?: boolean
  }) => Promise<{ url?: string; error?: string }>

  analyzeMedia: (op: {
    mediaUrls: string[]
    requirements: string
  }) => Promise<{ text?: string; error?: string }>
  onAiStream: (handler: (chunk: AiStreamChunk) => void) => () => void

  saveStyleSidecar: (data: {
    topic: string
    styleSkill: string
    createdAt: string
  }) => Promise<{ ok: boolean }>

  saveStyleTemplate: (
    name: string,
    data: {
      topic: string
      styleSkill: string
      createdAt: string

      layout?: LayoutSkeleton
    },
  ) => Promise<{ ok: boolean; error?: string }>

  listStyleTemplates: () => Promise<Array<{ name: string; topic: string; createdAt: string }>>

  loadStyleTemplate: (name: string) => Promise<{
    ok: boolean
    styleSkill?: string
    topic?: string
    layout?: LayoutSkeleton
    error?: string
  }>

  addSlideWithLayout: (
    op: AddSlideWithLayoutOp,
  ) => Promise<(SlideUpdate & { index: number }) | null>

  getLayouts: () => Promise<GetLayoutsResult | null>

  masterEnter: (fitWidthPx: number) => Promise<MasterEnterResult | null>

  masterOpen: (partPath: string) => Promise<RenderSlide | null>

  masterClose: () => Promise<RenderSlide[] | null>
  masterEditText: (op: MasterEditTextOp) => Promise<RenderSlide | null>
  masterEditTransform: (op: MasterEditTransformOp) => Promise<RenderSlide | null>
  masterEditFill: (op: MasterEditFillOp) => Promise<RenderSlide | null>
  masterEditStroke: (op: MasterEditStrokeOp) => Promise<RenderSlide | null>
  masterDeleteElement: (op: MasterDeleteElementOp) => Promise<RenderSlide | null>

  masterAddElement: (
    op: MasterAddElementOp,
  ) => Promise<{ slide: RenderSlide; sourceId: string } | null>

  presenterStart: () => Promise<{ audience: boolean }>

  presenterSync: (state: ShowSyncState) => void

  presenterInk: (ev: ShowInkEvent) => void

  presenterSwap: () => Promise<boolean>

  presenterEnd: () => Promise<void>

  audienceReady: () => Promise<ShowSyncState | null>

  audienceNav: (action: AudienceNavAction) => void

  onShowSync: (handler: (state: ShowSyncState) => void) => () => void

  onShowInk: (handler: (ev: ShowInkEvent) => void) => () => void

  onAudienceNav: (handler: (action: AudienceNavAction) => void) => () => void

  onCaptureAnnotatedSlideRequest?: (handler: (req: AnnotatedCaptureRequest) => void) => () => void

  replyCaptureAnnotatedSlide?: (result: AnnotatedCaptureResult) => void
}

declare global {
  interface Window {
    slidesApi: SlidesApi
    desktop: DesktopFilesApi
  }
}

export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}
