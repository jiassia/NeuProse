import type { Rect } from './geometry'
import type { UnicodeScript } from './script'

export type Dir = 'ltr' | 'rtl'

export const pageAnchorName = (pageIndex: number): string => `_pdfpage${pageIndex + 1}`

export interface PdfChar {

  code: number

  text: string

  box: Rect

  looseBox: Rect

  originX: number
  originY: number

  angle: number

  fontSize: number

  fontWeight: number

  fontFamily: string
  italic: boolean

  color: string

  hscale?: number

  invisible?: boolean

  isGenerated: boolean

  pdfCharIndex?: number

  textObjId?: number

  isHyphen: boolean
  script: UnicodeScript

  highlight?: string

  underline?: boolean

  strike?: boolean

  noteRef?: string

  href?: string
}

export interface Span {
  text: string
  box: Rect
  fontSize: number
  fontFamily: string
  bold: boolean
  italic: boolean

  color: string
  dir: Dir
  script: UnicodeScript

  highlight?: string
  underline?: boolean
  strike?: boolean

  charScale?: number

  charSpacingPt?: number

  noteRef?: string

  invisible?: boolean

  href?: string
}

export interface Line {
  spans: Span[]
  box: Rect

  baseline: number

  endsWithHyphen: boolean

  hardBreakBefore?: boolean
}

export interface ListInfo {
  kind: 'bullet' | 'ordered'

  level: number

  seqId?: number

  start?: number

  style?: 'dot' | 'paren' | 'parens' | 'multi'

  startValues?: number[]

  marker: string
}

export interface TextBlock {
  kind: 'text'
  lines: Line[]
  box: Rect

  align: 'left' | 'center' | 'right' | 'justify'

  firstLineIndentPt: number

  dir: Dir

  list?: ListInfo

  stitchedFromLine?: number

  tocEntry?: { level: number; pageNumber: string }

  spacingBeforePt?: number

  border?: DecorBorder

  cardId?: number
}

export interface CardRegion {

  box: Rect

  color: string

  rounded?: boolean

  z?: number
}

export interface DecorBorder {
  side: 'top' | 'bottom' | 'left'

  color: string

  widthPt: number

  spacePt: number

  indentRightPt?: number

  indentLeftPt?: number
}

export interface FloatPlacement {
  wrap: 'square-left' | 'square-right' | 'behind'

  xOffsetPt: number
}

export interface ImageBlock {
  kind: 'image'
  box: Rect

  data: Uint8Array
  mime: 'image/png' | 'image/jpeg'
  pixelWidth: number
  pixelHeight: number

  float?: FloatPlacement

  spacingBeforePt?: number

  z?: number

  synthetic?: true

  cardId?: number
}

export interface Stroke {

  box: Rect
  orientation: 'h' | 'v'

  widthPt: number

  color: string

  fromForm?: boolean
}

export interface Fill {
  box: Rect

  color: string

  alpha?: number

  z?: number

  seq?: number

  geometry?: 'roundRect' | 'ellipse'

  cornerRadiusPt?: number
}

export interface PageShapes {
  strokes: Stroke[]
  fills: Fill[]

  ignoredPaths: number

  curvedFills?: Fill[]
}

export interface RawSubpath {

  points: Array<{ x: number; y: number }>
  closed: boolean

  hasCurves: boolean

  lineTo?: boolean[]
}

export interface RawPath {
  subpaths: RawSubpath[]

  filled: boolean
  stroked: boolean

  fillColor: string
  strokeColor: string

  strokeWidth: number

  fillAlpha?: number

  fromForm?: boolean

  z?: number

  clipBox?: Rect
}

export interface TableCellBlock {

  box: Rect

  gridSpan: number

  vMerge?: 'restart' | 'continue'

  fill?: string

  vAlign?: 'center' | 'bottom'

  softEdges?: { left?: boolean; right?: boolean; top?: boolean; bottom?: boolean }

  blocks: TextBlock[]
}

export interface TableBlock {
  kind: 'table'
  box: Rect

  colWidthsPt: number[]

  rows: TableCellBlock[][]

  confidence?: number

  borderColor?: string

  form?: boolean

  sepRule?: 'single' | 'double'

  spacingBeforePt?: number
}

export type PageBlock = TextBlock | ImageBlock | TableBlock

export interface FootnoteIR {

  id: string

  marker?: string

  blocks: TextBlock[]
}

export interface PageRender {
  data: Uint8Array
  mime: 'image/png'
  pixelWidth: number
  pixelHeight: number
}

export interface IrPage {

  index: number

  flowsFromPrev?: boolean
  widthPt: number
  heightPt: number

  rotation: number

  blocks: PageBlock[]

  degraded: boolean

  scanned: boolean

  ocrRecovered?: boolean

  hasStructTree: boolean

  degradedReason?: string

  render?: PageRender

  bgColor?: string

  bgRender?: PageRender

  bgPanels?: ImageBlock[]

  cards?: CardRegion[]

  shapes?: PageShapes

  sections?: PageSection[]

  warnings?: string[]

  confidence?: number

  footnotes?: FootnoteIR[]

  ignoredVerticalDecor?: number

  canvas?: boolean

  decorImages?: ImageBlock[]
}

export interface PageColumn {
  box: Rect

  blocks: PageBlock[]
}

export interface PageSection {
  box: Rect

  columns: PageColumn[]

  gutterWidthsPt: number[]

  dir: Dir

  colSep?: boolean
}
