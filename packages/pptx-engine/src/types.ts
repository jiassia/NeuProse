export interface EmuRect {

  x: number

  y: number

  cx: number

  cy: number
}

export interface Transform {
  offset: EmuRect

  rot: number
  flipH: boolean
  flipV: boolean
}

export type ResolvedColor = string

export type Fill =
  | { type: 'none' }
  | { type: 'solid'; color: ResolvedColor }
  | {
      type: 'gradient'
      stops: Array<{ pos: number; color: ResolvedColor }>
      angle?: number

      scaled?: boolean

      path?: 'circle' | 'rect' | 'shape'

      fillTo?: { l: number; t: number; r: number; b: number }

      tileRect?: { l: number; t: number; r: number; b: number }
    }
  | {
      type: 'image'
      mediaRef: string
      mode?: 'stretch' | 'tile'

      alpha?: number

      fillRect?: { l: number; t: number; r: number; b: number }

      duotone?: [string, string]

      clrChange?: { from: string; to: string }

      lum?: { bright: number; contrast: number }

      biLevel?: number

      tile?: { tx: number; ty: number; sx: number; sy: number; algn: string }
    }
  | { type: 'pattern'; fg: ResolvedColor; bg: ResolvedColor; preset: string }

export type ArrowEndSize = 'sm' | 'med' | 'lg'

export interface ArrowEnd {

  type: 'arrow' | 'triangle' | 'stealth' | 'diamond' | 'oval' | 'none'

  w?: ArrowEndSize

  len?: ArrowEndSize
}

export interface Stroke {
  fill: Fill

  width: number
  dash?: string
  cap?: 'flat' | 'round' | 'square'

  join?: 'round' | 'bevel' | 'miter'

  compound?: 'sng' | 'dbl' | 'thickThin' | 'thinThick' | 'tri'

  headEnd?: ArrowEnd

  tailEnd?: ArrowEnd
}

export interface GlowEffect {
  color: ResolvedColor
  radius: number
}

export interface ReflectionEffect {

  blurRad: number

  startA: number

  endPos: number

  dist: number
}

export interface ShadowEffect {
  color: ResolvedColor

  blurRad: number

  dist: number

  dirDeg: number

  inner?: boolean

  sx?: number
  sy?: number

  kxDeg?: number
  kyDeg?: number

  algn?: string
}

export interface RunStyleSource {
  fontSize: string
  fontFamily: string
  color: string
  bold: string
  italic: string
}

export interface TextRun {

  equation?: import('./equation-source').NativeEquationSource
  text: string

  rawXml?: string

  styleSrc?: RunStyleSource
  bold?: boolean

  boldImplicit?: boolean
  italic?: boolean

  italicImplicit?: boolean
  underline?: boolean

  underlineStyle?: string
  strike?: boolean

  strikeStyle?: string

  underlineExplicitNone?: boolean

  redact?: string

  strikeExplicitNone?: boolean

  capExplicit?: string

  colorNodeXml?: string

  fontSize?: number

  fontSizeImplicit?: boolean

  letterSpacing?: number

  kern?: number

  fontFamily?: string

  latinFamily?: string

  fontScriptHint?: 'ja' | 'ko' | 'sc' | 'tc'

  eaLang?: 'ja' | 'ko' | 'sc' | 'tc' | 'none'

  lang?: string
  altLang?: string

  latinFont?: string
  eaFont?: string

  csFont?: string

  fontImplicit?: boolean

  paraMark?: boolean

  cap?: string
  color?: ResolvedColor

  highlight?: ResolvedColor

  colorFollowsTheme?: boolean

  colorInherited?: boolean

  baseline?: number

  hyperlink?: string

  hyperlinkRId?: string
  hyperlinkAction?: string
  hyperlinkTooltip?: string

  underlineImplicit?: boolean

  field?: string

  outline?: { color: ResolvedColor; widthEmu: number }

  shadow?: ShadowEffect

  gradient?: {
    stops: Array<{ pos: number; color: ResolvedColor }>
    angle?: number
    scaled?: boolean
  }

  glow?: GlowEffect

  reflection?: boolean
}

export type TextAlign = 'left' | 'center' | 'right' | 'justify'

export interface ParagraphDefaultRunProps {

  fontSize?: number
  bold?: boolean
  italic?: boolean

  cap?: string
  color?: ResolvedColor

  colorNodeXml?: string
  latinFont?: string
  eaFont?: string
  csFont?: string
}

export interface Paragraph {
  runs: TextRun[]
  align?: TextAlign

  alignSrc?: string

  rtl?: boolean

  hangingPunct?: boolean

  latinLnBrk?: boolean

  eaLnBrk?: boolean

  level?: number

  lineHeight?: number
  lineExact?: number

  spaceBefore?: number
  spaceAfter?: number
  spaceBeforePct?: number
  spaceAfterPct?: number
  bullet?: {
    type: 'none' | 'char' | 'number' | 'blip'
    char?: string

    mediaRef?: string

    blipEmbedId?: string
    color?: ResolvedColor

    colorNodeXml?: string

    font?: string

    sizePct?: number

    sizePt?: number

    numType?: string

    startAt?: number
  }

  marL?: number

  marR?: number

  indent?: number

  tabStops?: Array<{ pos: number; algn?: string }>

  defTabSz?: number

  defRPr?: ParagraphDefaultRunProps

  pPrExplicit?: {
    align?: boolean
    lnSpc?: boolean
    spcBef?: boolean
    spcAft?: boolean
    bullet?: boolean
    marL?: boolean
    marR?: boolean
    indent?: boolean
    tabLst?: boolean
    defTabSz?: boolean
    hangingPunct?: boolean
    latinLnBrk?: boolean
    eaLnBrk?: boolean
  }
}

export interface TextBody {
  paragraphs: Paragraph[]

  anchor?: 'top' | 'middle' | 'bottom'

  anchorCtr?: boolean

  insets?: { l: number; t: number; r: number; b: number }

  autofit?: 'none' | 'shrink' | 'resize'

  fontScale?: number

  lnSpcReduction?: number
  wrap?: boolean

  vert?: 'eaVert' | 'vert' | 'vert270' | 'wordArtVert'

  numCol?: number

  spcCol?: number

  extrusion3d?: { color: ResolvedColor; depthEmu: number; latDeg: number; lonDeg: number }

  txWarp?: { prst: string; adj?: Record<string, number> }
}

export type ElementType =
  | 'text'
  | 'shape'
  | 'picture'
  | 'group'
  | 'table'
  | 'chart'
  | 'passthrough'

export interface ByteAnchor {

  spIndex: number

  originalXml: string

  alternateContentBranchIndex?: number

  range: [number, number]

  gapAfter?: string
}

export interface PPrDirty {
  bullet?: boolean

  level?: boolean
  lnSpc?: boolean
  spcBef?: boolean
  spcAft?: boolean
  align?: boolean

  rtl?: boolean

  indents?: boolean

  paraIndices?: number[]
}

interface ElementBase {
  id: string
  type: ElementType
  anchor: ByteAnchor
  transform: Transform

  dirty?: boolean

  textMoved?: boolean

  dirtyTransform?: boolean

  dirtyFill?: boolean

  dirtyStroke?: boolean

  dirtySrcRect?: boolean

  dirtyPPr?: PPrDirty

  placeholder?: string

  txBox?: boolean
  name?: string

  descr?: string

  redact?: string

  nvId?: string

  connection?: {
    start?: { id: number; idx: number }
    end?: { id: number; idx: number }
  }
}

export interface CustomGeometry {

  path?: string

  fillPath?: string

  strokePath?: string
}

export interface Scene3D {

  cameraPreset: string

  cameraRot?: { lat: number; lon: number; rev: number }

  lightRig?: string

  lightDir?: string

  lightRot?: { lat: number; lon: number; rev: number }

  extrusionEmu?: number

  zEmu?: number

  extrusionColor?: ResolvedColor

  material?: string

  bevelTop?: { wEmu: number; hEmu: number; preset: string }
}

export interface TextElement extends ElementBase {
  type: 'text' | 'shape'

  presetGeometry?: string

  adjust?: Record<string, number>

  customGeometry?: CustomGeometry

  noGeometry?: true
  fill?: Fill

  useBgFill?: boolean

  fillOverlay?: Fill
  stroke?: Stroke
  shadow?: ShadowEffect
  glow?: GlowEffect
  reflection?: ReflectionEffect
  scene3d?: Scene3D

  softEdge?: number
  text?: TextBody
}

export interface PictureElement extends ElementBase {
  type: 'picture'

  mediaRef: string

  dataUrl?: string

  srcRect?: { l: number; t: number; r: number; b: number }

  tile?: true

  opacity?: number

  softEdge?: number

  media?: { kind: 'video' | 'audio'; target?: string; external?: boolean }

  model3d?: { target?: string; rot: { ax: number; ay: number; az: number } }

  presetGeometry?: string
  adjust?: Record<string, number>

  customGeometry?: CustomGeometry

  scene3d?: Scene3D

  fill?: Fill

  duotone?: [string, string]

  clrChange?: { from: string; to: string }

  lum?: { bright: number; contrast: number }

  biLevel?: number
  stroke?: Stroke
  shadow?: ShadowEffect
  glow?: GlowEffect
  reflection?: ReflectionEffect
}

export interface GroupElement extends ElementBase {
  type: 'group'
  children: SlideElement[]

  childOffset?: EmuRect
}

export interface PassthroughElement extends ElementBase {
  type: 'passthrough'

  kind: 'chart' | 'smartart' | 'table' | 'ole' | 'connector' | 'media' | 'unknown'

  previewShapes?: SlideElement[]

  previewPicture?: PictureElement

  noChip?: boolean
}

export interface TableCellBorders {
  l?: Stroke
  r?: Stroke
  t?: Stroke
  b?: Stroke
}

export interface TableCell {

  text?: TextBody

  fill?: Fill
  borders?: TableCellBorders

  bevel?: { widthEmu: number; preset?: string; lightDir?: string }

  gridSpan?: number

  rowSpan?: number

  merged?: boolean
}

export interface TableElement extends ElementBase {
  type: 'table'

  colWidths: number[]

  rowHeights: number[]

  rows: TableCell[][]

  styleId?: string

  styleFlags?: {
    firstRow: boolean
    bandRow: boolean
    lastRow?: boolean
    firstCol?: boolean
    lastCol?: boolean
    bandCol?: boolean
  }

  rtl?: boolean

  bgFill?: Fill
}

export interface ChartElement extends ElementBase {
  type: 'chart'

  chart: import('./chart').ChartModel

  userShapes?: TextElement[]
}

export type SlideElement =
  TextElement | PictureElement | GroupElement | TableElement | ChartElement | PassthroughElement

export interface Slide {

  path: string

  originalXml: string

  bodyPrefix: string
  bodySuffix: string
  elements: SlideElement[]

  structureDirty?: boolean

  layoutPath?: string
  masterPath?: string

  background?: Fill

  bgOwn?: boolean

  masterSpHidden?: boolean

  decorations?: SlideElement[]
}

export interface SlideSize {
  cx: number
  cy: number
}

export interface SlideDeck {

  slides: Slide[]
  size: SlideSize

  originalHash: string
}
