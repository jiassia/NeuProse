import type { Fill, Stroke } from '@neuprose/pptx-engine'
import type { PlacedBox } from './coords'
import type { ExtrusionRender } from './scene3d'

export type RenderNodeType =
  | 'shape'
  | 'picture'
  | 'text'
  | 'group'
  | 'table'
  | 'chart'
  | 'placeholder-chip'

export interface RenderNodeBase {
  id: string
  type: RenderNodeType
  box: PlacedBox

  sourceId: string

  redact?: string

  durableId?: string

  decoration?: boolean

  background?: boolean
}

export type RenderFill =
  | { kind: 'none' }
  | { kind: 'solid'; color: string }
  | {
      kind: 'gradient'
      stops: Array<{ pos: number; color: string }>
      angleDeg: number

      scaled?: boolean
      radial?: boolean

      path?: 'circle' | 'rect' | 'shape'

      center?: { x: number; y: number }

      tileRect?: { l: number; t: number; r: number; b: number }
    }
  | {
      kind: 'image'
      dataUrl?: string
      mode: 'stretch' | 'tile'

      alpha?: number

      fillRect?: { l: number; t: number; r: number; b: number }

      duotone?: [string, string]

      lum?: { bright: number; contrast: number }

      clrChange?: { from: string; to: string }

      biLevel?: number

      tile?: {
        scaleX: number
        scaleY: number
        txPx: number
        tyPx: number
        algn: string
        frame?: { x: number; y: number; w: number; h: number }
      }
    }
  | {
      kind: 'pattern'

      preset: string
      fg: string
      bg: string

      cellPx: number
    }

export interface RenderStroke {
  color: string
  widthPx: number

  widthPt: number
  dash?: number[]

  dashPreset?: string

  cap?: 'butt' | 'round' | 'square'

  join?: 'round' | 'bevel' | 'miter'

  compound?: 'sng' | 'dbl' | 'thickThin' | 'thinThick' | 'tri'

  gradient?: { stops: Array<{ pos: number; color: string }>; angleDeg: number; scaled?: boolean }
}

export interface RenderGlow {
  color: string
  blurPx: number
}

export interface RenderReflection {
  blurPx: number

  startAlpha: number

  endPos: number
  distPx: number
}

export interface RenderShadow {
  color: string
  blurPx: number
  offsetX: number
  offsetY: number

  distPx?: number
  dirDeg?: number

  inner?: boolean

  scaleX?: number
  scaleY?: number

  skewXDeg?: number
  skewYDeg?: number

  algn?: string
}

export interface GlyphRun {
  text: string

  x: number

  baselineY: number
  fontFamily: string

  srcFontFamily?: string
  fontSizePx: number
  color: string
  bold: boolean
  italic: boolean
  underline: boolean

  strike?: boolean

  highlight?: string

  baselinePct?: number

  widthPx: number

  logicalOrder?: number

  letterSpacingPx?: number

  kerningOff?: boolean

  outline?: { color: string; widthPx: number }

  shadow?: { color: string; blurPx: number; offsetX: number; offsetY: number }

  gradient?: { stops: Array<{ pos: number; color: string }>; angleDeg: number; scaled?: boolean }

  glow?: { color: string; blurPx: number }

  reflection?: boolean

  justifyExtraPx?: number

  baselineShiftPx?: number

  rotate90?: boolean

  rotate270?: boolean

  isBullet?: boolean

  redact?: string

  numType?: string

  startAt?: number

  image?: string

  rtl?: boolean

  srcRunIdx?: number

  link?: string

  ascentPx?: number
}

export interface TextLine {
  runs: GlyphRun[]

  top: number
  height: number

  advance?: number

  paraStart?: boolean

  trailingSpace?: boolean

  trailingText?: string

  softBreakAfter?: number

  align?: 'left' | 'center' | 'right' | 'justify'

  rtl?: boolean

  level?: number

  marLPx?: number

  indentPx?: number

  leadAbove?: number
}

export interface RenderTextLayout {
  lines: TextLine[]

  insets: { l: number; t: number; r: number; b: number }

  anchor: 'top' | 'middle' | 'bottom'

  fontScale: number

  lnSpcReduction?: number

  contentHeight: number

  inkBottom?: number

  wrap: boolean

  autofit?: 'none' | 'shrink' | 'resize'

  vert?: 'eaVert' | 'vert' | 'vert270' | 'wordArtVert'

  extrusion?: { color: string; dx: number; dy: number }

  txWarp?: { prst: string; adj?: Record<string, number> }
}

export interface ArrowEndRender {

  type: 'arrow' | 'triangle' | 'stealth' | 'diamond' | 'oval'

  widthPx: number

  lengthPx: number
}

export interface RenderMathParagraph {
  align: 'left' | 'center' | 'right' | 'justify'
  runs: Array<{
    text: string
    fontSizePx: number
    color: string
    fontFamily: string
    bold?: boolean
    italic?: boolean
    equation?: import('@neuprose/pptx-engine').NativeEquationSource
  }>
}
export interface ShapeRenderNode extends RenderNodeBase {
  type: 'shape' | 'text'

  placeholder?: string

  txBox?: boolean
  presetGeometry?: string

  adjust?: Record<string, number>

  cornerRadiusPx?: number

  polygonPoints?: number[]

  pathData?: string

  fillPathData?: string

  strokePathData?: string

  line?: {
    points: number[]

    bezier?: number[]
    headEnd?: ArrowEndRender
    tailEnd?: ArrowEndRender
  }
  fill: RenderFill

  fillOverlay?: RenderFill

  softEdgePx?: number
  stroke?: RenderStroke
  shadow?: RenderShadow
  glow?: RenderGlow
  reflection?: RenderReflection

  extrusion?: ExtrusionRender
  text?: RenderTextLayout

  mathParagraphs?: RenderMathParagraph[]
}

export interface PictureRenderNode extends RenderNodeBase {
  type: 'picture'

  redact?: string
  dataUrl?: string

  bgColor?: string

  ole?: true

  fill?: RenderFill

  duotone?: [string, string]

  lum?: { bright: number; contrast: number }

  clrChange?: { from: string; to: string }

  biLevel?: number

  clip?: { cornerRadiusPx?: number; polygonPoints?: number[]; pathData?: string }

  srcRect?: { l: number; t: number; r: number; b: number }

  opacity?: number

  softEdgePx?: number

  media?: 'video' | 'audio'

  model3d?: { ax: number; ay: number; az: number }
  stroke?: RenderStroke
  shadow?: RenderShadow
  glow?: RenderGlow
  reflection?: RenderReflection

  name?: string

  descr?: string
}

export interface GroupRenderNode extends RenderNodeBase {
  type: 'group'

  selectionSourceKind?: 'smartart'

  children: RenderNode[]

  childScaleX?: number
  childScaleY?: number
}

export interface ChipRenderNode extends RenderNodeBase {
  type: 'placeholder-chip'
  kind: string
  label: string
}

export interface TableCellRender {
  x: number
  y: number
  w: number
  h: number

  row: number
  col: number

  gridSpan?: number
  rowSpan?: number
  fill: RenderFill

  borders?: { l?: RenderStroke; r?: RenderStroke; t?: RenderStroke; b?: RenderStroke }

  bevel?: import('./cell-bevel').CellBevelRender
  text?: RenderTextLayout

  mathParagraphs?: RenderMathParagraph[]
}

export interface TableRenderNode extends RenderNodeBase {
  type: 'table'
  cells: TableCellRender[]

  bgFill?: TableCellRender['fill']

  gridX: number[]
  gridY: number[]

  rtl?: boolean

  styleFlags?: { firstRow: boolean; bandRow: boolean }
}

export interface ChartLabel {
  text: string

  x: number
  y: number
  fontSizePx: number
  color: string
  bold?: boolean
  italic?: boolean

  fontFamily?: string

  rotationDeg?: number

  letterSpacingPx?: number

  fill?: string
  stroke?: string
  w?: number
}

export interface ChartStyleInfo {
  kind:
    | 'bar'
    | 'bar3D'
    | 'barStacked'
    | 'line'
    | 'area'
    | 'pie'
    | 'pie3D'
    | 'doughnut'
    | 'scatter'
    | 'radar'
    | 'comboBarLine'
    | 'unknown'
  legendPos: 'b' | 't' | 'l' | 'r' | 'none'
  dataLabels: boolean
  gridlines: boolean
  title?: string
  catAxisTitle?: string
  valAxisTitle?: string
  gapWidthPct?: number
}

export interface ChartRenderNode extends RenderNodeBase {
  type: 'chart'

  appCreated?: boolean
  styleInfo?: ChartStyleInfo

  bgFill?: RenderFill

  border?: { color: string; widthPx: number }

  plotRect?: {
    x: number
    y: number
    w: number
    h: number
    fill?: RenderFill
    borderColor?: string
    borderWidthPx?: number
  }

  gridLines: Array<{
    x1: number
    y1: number
    x2: number
    y2: number
    color: string
    dash?: number[]
    widthPx?: number
  }>
  axisLines: Array<{
    x1: number
    y1: number
    x2: number
    y2: number
    color: string
    widthPx: number
  }>

  labels: ChartLabel[]

  bars: Array<{ x: number; y: number; w: number; h: number; color: string; fill?: RenderFill }>

  polylines: Array<{
    points: number[]
    color: string
    widthPx: number
    smooth?: boolean
    closed?: boolean
    fill?: string
    dash?: number[]
  }>

  markers: Array<{ x: number; y: number; r: number; color: string }>

  swatches: Array<{ x: number; y: number; w: number; h: number; color: string }>

  paths?: Array<{ d: string; fill: string; stroke?: string; strokeWidthPx?: number; dy?: number }>

  wedges?: Array<{
    cx: number
    cy: number
    outerR: number
    innerR: number
    startDeg: number
    sweepDeg: number
    color: string

    noFill?: boolean

    stroke?: string
    strokeWidthPx?: number
  }>
}

export type RenderNode =
  | ShapeRenderNode
  | PictureRenderNode
  | GroupRenderNode
  | TableRenderNode
  | ChartRenderNode
  | ChipRenderNode

export interface RenderSlide {
  widthPx: number
  heightPx: number

  scale: number
  background: RenderFill

  bgOwn?: boolean

  bgGraphicsHidden?: boolean
  nodes: RenderNode[]

  hidden?: boolean

  partPath?: string
}

export type { Fill, Stroke }
