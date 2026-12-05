import type { RevisionResolution } from './revision-xml'
import type { DocumentProperties } from './doc-properties'
import type { EffectivePPr, EffectiveRPr } from './resolve-props'

export interface PictureWatermarkInfo {

  rId: string
  widthPt: number
  heightPt: number
  washout: boolean
}

export interface RevisionInfo {
  author: string

  date?: string

  dateUtc?: string

  id?: string

  move?: string
}

export interface PropChangeInfo extends RevisionInfo {

  oldXml?: string

  vMerge?: string
  vMergeOrig?: string
  resolved?: 'accept' | 'reject'
}

export interface TextOutline {
  color: string
  widthPt: number
  alpha?: number
}

export type TextEffect = 'outline' | 'emboss' | 'imprint' | 'shadow'

export interface TextGlow {
  color: string
  radiusPt: number
  alpha?: number
}

export interface Run {
  text: string

  rawRPr?: string

  styleId?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean

  color?: string

  sizeHalfPoints?: number

  font?: string

  eaSlotEmpty?: boolean

  fontAscii?: string

  eastAsiaFont?: string

  eastAsiaLang?: string

  fontCs?: string

  themeRFonts?: { font?: string; fontAscii?: string }

  themeColor?: string

  csFont?: string

  rtl?: boolean

  charSpacingTwips?: number

  kernHalfPoints?: number

  caps?: 'all' | 'small' | 'none'

  vanish?: boolean

  vanishOwn?: boolean

  charScalePct?: number

  highlight?: string

  shading?: string

  shadingDisplay?: string

  textOutline?: TextOutline

  textEffect?: TextEffect

  dstrike?: boolean

  glow?: TextGlow

  positionHalfPoints?: number

  bdr?: { val: string; sz: number; color?: string; space?: number }

  cs?: boolean

  effective?: EffectiveRPr

  vertAlign?: 'superscript' | 'subscript'

  em?: 'dot' | 'comma' | 'circle' | 'underDot'

  link?: { href: string; rId?: string; tooltip?: string; plain?: boolean }

  commentIds?: string[]

  ins?: RevisionInfo

  del?: RevisionInfo

  noteRef?: { kind: 'footnote' | 'endnote'; id: string }

  xeTerm?: string

  refField?: string

  refInstr?: string

  instrField?: string

  zoteroFieldId?: number

  zoteroFieldPart?: 'single' | 'begin' | 'inside' | 'end'

  fldBeginXml?: string

  fldDirty?: true

  sdtCheckboxXml?: string

  rPrChange?: RevisionInfo & {
    oldRPr?: string
    old?: {
      bold?: boolean
      italic?: boolean
      underline?: boolean
      strike?: boolean
      color?: string
      sizeHalfPoints?: number
      font?: string
      fontAscii?: string
      charSpacingTwips?: number
      charScalePct?: number
      highlight?: string
      vertAlign?: 'superscript' | 'subscript'
      styleId?: string
      caps?: 'all' | 'small' | 'none'
      dstrike?: boolean
      vanishOwn?: boolean
      kernHalfPoints?: number
      positionHalfPoints?: number
      shading?: string
      rtl?: boolean
      themeColor?: string
    }
  }

  math?: {
    omml: string
    display?: boolean

    breakAfter?: boolean
  }

  sym?: { font: string; char: string }

  ruby?: { rt: string; xml: string }

  image?: {
    dataUrl: string
    widthPx?: number
    heightPx?: number
    xml: string
    wrap?: ImageWrap
    offsetXEmu?: number
    offsetYEmu?: number

    relV?: 'page' | 'margin' | 'line'

    relH?: 'page' | 'margin'

    posH?: 'left' | 'center' | 'right'
    posV?: 'top' | 'center' | 'bottom'

    wrapDistTopEmu?: number
    wrapDistBottomEmu?: number
    wrapDistLeftEmu?: number
    wrapDistRightEmu?: number

    noOverlap?: boolean

    border?: { color: string; widthPt: number }

    lineCenterV?: boolean

    rotDeg?: number
    flipH?: boolean
    flipV?: boolean

    layers?: { dataUrl: string; x: number; y: number; w: number; h: number }[]

    rule?: {
      colorHex?: string
      thicknessPx?: number
      sizeHalfPoints?: number
      widthPx?: number
      align?: 'center' | 'right'
    }
  }
}

export interface CommentImage {
  mime: NewImage['mime']

  base64: string

  widthPx: number
  heightPx: number
}

export interface CommentInfo {
  id: string
  author: string
  initials?: string

  date?: string

  text: string

  image?: CommentImage

  parentId?: string

  done?: boolean

  paraId?: string
}

export type ParaAlign = 'left' | 'center' | 'right' | 'justify' | 'distribute'

export interface SdtShell {

  alias: string

  tag: string

  lock: string

  id: string

  controlType: 'text' | 'date' | 'dropdown' | 'checkbox' | 'unknown'

  openXml: string

  closeXml: string

  group?: number

  level?: number

  openBlock?: number

  openOffset?: number

  closeBlock?: number

  closeOffset?: number
}

export interface InlineContentControl {

  tag: string

  title: string

  lock: string

  id: string

  text: string
}

export interface TabStop {

  pos: number

  val: 'left' | 'center' | 'right' | 'decimal' | 'bar' | 'clear'

  leader?: 'none' | 'dot' | 'hyphen' | 'underscore' | 'heavy' | 'middleDot'

  rel?: 'margin'

  inherited?: true
}

export interface ParaBorderLine {

  color?: string

  szPt?: number

  spacePt?: number

  none?: true
}

export type ParaBorderSides = Partial<Record<'t' | 'b' | 'l' | 'r', ParaBorderLine | null>>

export interface ParaFrame {

  wTwips: number

  hTwips?: number

  hRule?: 'atLeast' | 'exact'

  xTwips: number

  yTwips: number

  hAnchor?: 'page' | 'margin' | 'text'

  vAnchor?: 'page' | 'margin' | 'text'

  wrap?: 'none' | 'around' | 'through' | 'notBeside' | 'auto' | 'tight'

  hSpaceTwips?: number
  vSpaceTwips?: number

  xAlign?: 'left' | 'center' | 'right' | 'inside' | 'outside'
  yAlign?: 'top' | 'center' | 'bottom' | 'inside' | 'outside' | 'inline'

  anchorLock?: boolean
}

export type TextFlowDirection = 'tbRl' | 'tbRlV' | 'btLr'

export interface ImageEffects {
  bright?: number
  contrast?: number
  grayscale?: boolean

  biLevelThresh?: number
}

export interface ParaFrameBox {
  wTwips?: number
  hTwips?: number
  hRule?: 'atLeast' | 'exact'
  hSpaceTwips?: number
  vSpaceTwips?: number

  floatSide?: 'left' | 'right'
}

export interface CharIndents {
  left?: number
  right?: number
  firstLine?: number
  hanging?: number
}

export type AutoSpace = boolean | 'latin' | 'digits'

export interface ParaFormat {

  align?: ParaAlign

  lineSpacing?: number

  lineRule?: 'auto' | 'atLeast' | 'exact'

  lineRawTwips?: number

  indentLeft?: number

  indentRight?: number

  indentFirstLine?: number

  charIndents?: CharIndents

  directCharIndents?: CharIndents

  spaceBefore?: number

  spaceAfter?: number

  spaceBeforeAuto?: boolean

  spaceAfterAuto?: boolean

  pageBreakBefore?: boolean

  keepNext?: boolean

  keepLines?: boolean

  suppressLineNumbers?: boolean

  widowControl?: boolean

  snapToGrid?: boolean

  autoSpace?: AutoSpace

  autoSpaceDE?: boolean

  autoSpaceDN?: boolean

  wordWrap?: boolean

  overflowPunct?: boolean

  eastAsiaLang?: string

  contextualSpacing?: boolean

  shadingFill?: string

  shadingDisplay?: string

  shadingClear?: boolean

  borders?: string

  borderStyle?: { color?: string; szEighths?: number; spacePt?: number }

  borderLines?: Partial<Record<'t' | 'b' | 'l' | 'r', ParaBorderLine>>

  borderReset?: string

  borderPad?: Partial<Record<'t' | 'b' | 'l' | 'r', number>>

  tabStops?: TabStop[]

  dropCap?: { type: 'drop' | 'margin'; lines: number }

  frame?: ParaFrame

  frameBox?: ParaFrameBox

  textDirection?: TextFlowDirection

  bidi?: boolean

  bidiInherited?: boolean

  emptyRunSizeHalfPoints?: number

  emptyRunFontFamily?: string

  markSizeHalfPoints?: number

  effective?: EffectivePPr
}

export interface LineNumbering {

  countBy: number

  start: number

  distance?: number

  restart: 'continuous' | 'newPage' | 'newSection'
}

export interface DocGrid {

  type: 'default' | 'lines' | 'linesAndChars' | 'snapToChars'

  linePitch?: number

  charSpace?: number
}

export interface NoteProps {

  pos?: 'pageBottom' | 'beneathText' | 'sectEnd' | 'docEnd'

  numFmt?: string

  numStart?: number

  numRestart?: 'continuous' | 'eachSect' | 'eachPage'
}

export interface SectionSettings {
  pageWidth: number
  pageHeight: number
  orientation: 'portrait' | 'landscape'
  marginTop: number
  marginRight: number
  marginBottom: number
  marginLeft: number

  marginTopFixed?: boolean

  marginBottomFixed?: boolean

  gutter?: number

  gutterAtTop?: boolean

  pageBorder: boolean

  pageBorderProps?: {

    display?: 'firstPage' | 'notFirstPage'

    offsetFrom?: 'page' | 'text'

    zOrder?: 'back'

    spacePt: number

    widthPt: number

    color?: string

    sides?: Partial<
      Record<
        'top' | 'right' | 'bottom' | 'left',
        {

          val: string

          widthPt: number

          spacePt: number

          color?: string

          art?: true

          shadow?: true

          frame?: true
        }
      >
    >
  }

  columns: number

  colSpace?: number

  colWidths?: number[]

  lineNumbers?: LineNumbering

  bidi?: boolean

  headerDist?: number

  footerDist?: number

  vAlign?: 'top' | 'center' | 'both' | 'bottom'

  docGrid?: DocGrid

  textDirection?: string

  footnotePr?: NoteProps

  endnotePr?: NoteProps
}

export interface SectionInfo {
  settings: SectionSettings

  startType: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage' | 'nextColumn'

  firstBlockIndex: number
  lastBlockIndex: number

  sectPrXml: string

  lineNumberingOverride?: string | null

  titlePg: boolean

  pageNumberStart?: number

  pageNumberFmt?: string

  headerRefs: Partial<Record<'default' | 'first' | 'even', string>>
  footerRefs: Partial<Record<'default' | 'first' | 'even', string>>

  pendingBreak?: true
}

export interface HfParagraph extends ParaFormat {

  frameXAlign?: 'left' | 'center' | 'right'

  boxAnchored?: boolean

  box?: HfTextBox

  ptabAligns?: Array<'left' | 'center' | 'right' | undefined>

  emptyRunFont?: string
  runs: Run[]

  lineOnly?: boolean

  cells?: HfTableCell[]

  row?: HfTableRow
}

export interface HfTableRow {

  heightTwips?: number

  heightRule?: 'atLeast' | 'exact'

  indentTwips?: number

  tabOverflow?: 'wrap' | 'clip'

  bidiVisual?: boolean

  additiveSpacing?: boolean

  source?: { tbl: number; tr: number }

  align?: 'center' | 'right'

  widthTwips?: number

  float?: HfTableFloat
}

export interface HfTableFloat {
  xTwips?: number
  yTwips?: number
  horzAnchor?: 'page' | 'margin' | 'text'
  vertAnchor?: 'page' | 'margin' | 'text'
  xSpec?: 'left' | 'center' | 'right' | 'inside' | 'outside'
}

export type HfCellParaProps = Pick<
  ParaFormat,
  | 'align'
  | 'indentLeft'
  | 'indentFirstLine'
  | 'tabStops'
  | 'spaceBefore'
  | 'spaceAfter'
  | 'lineRule'
  | 'lineRawTwips'
  | 'lineSpacing'
  | 'wordWrap'
> & {
  styleId?: string

  sizeHalfPoints?: number
}

export interface HfTextBox extends Pick<
  HfImage,
  | 'widthPx'
  | 'heightPx'
  | 'behind'
  | 'posH'
  | 'posV'
  | 'posXPx'
  | 'posYPx'
  | 'posHRel'
  | 'posVRel'
  | 'wrap'
> {
  id: number

  insets?: [number, number, number, number]

  vAlign?: 'top' | 'center' | 'bottom'

  nowrap?: boolean

  autofit?: boolean

  anchorPara?: number

  rotDeg?: number

  borderWidthPx?: number

  borderColor?: string
}

export interface HfTableCell {

  paras: Run[][]

  paraProps?: Array<HfCellParaProps | undefined>
  align?: ParaAlign

  widthPct?: number

  widthTwips?: number

  fill?: string

  borders?: CellBorders
  vAlign?: 'top' | 'center' | 'bottom'

  marTwips?: CellMargins

  vSpan?: number

  vMergeContinue?: true

  locked?: true

  rewrite?: true

  rewriteFormat?: number[]

  priorParaProps?: Array<HfCellParaProps | undefined>
}

export interface NumberingLevel {

  numFmt: string

  customFormat?: string

  lvlText: string

  start: number

  suff?: 'tab' | 'space' | 'nothing'

  isLgl?: boolean

  lvlJc?: 'left' | 'center' | 'right'

  indentLeft?: number

  indentRight?: number

  bidi?: boolean

  hanging?: number

  firstLine?: number

  szHalfPoints?: number

  font?: string

  color?: string

  picBulletId?: number

  picBulletSrc?: string

  bold?: boolean
  italic?: boolean

  tabStop?: number

  pStyle?: string

  lvlRestart?: number
}

export interface NumberingDef {
  numId: string

  abstractNumId: string

  levels: Record<number, NumberingLevel>

  startOverrides: Record<number, number>
}

export interface HeaderFooter {
  text: string

  pageNumber?: boolean

  paras?: HfParagraph[]

  newPictures?: Record<string, { base64: string; mime: NewImage['mime'] }>

  pictureEdits?: Record<number, HfPictureEdit>

  pictureOnly?: boolean

  revisionsResolved?: RevisionResolution[]

  keepContent?: true
}

export interface HfPictureEdit {
  posXPx?: number
  posYPx?: number
  widthPx: number
  heightPx: number
}

export const TOTAL_PAGES_MARK = '\uE000'

export const PAGE_MARK = '\uE001'

export const SECTION_PAGES_MARK = '\uE002'

export interface HfImage {
  dataUrl: string
  widthPx?: number
  heightPx?: number

  floating?: boolean

  behind?: boolean

  watermark?: boolean

  posH?: 'left' | 'center' | 'right'

  posV?: 'top' | 'center' | 'bottom'

  posXPx?: number

  posYPx?: number

  posHRel?: 'page' | 'margin' | 'leftMargin' | 'rightMargin'

  posVRel?: 'page' | 'margin' | 'paragraph' | 'topMargin' | 'bottomMargin'

  wrap?: 'none' | 'square' | 'tight' | 'through' | 'topBottom'

  washout?: { gain: number; blackLevel: number }

  rotationDeg?: number

  wordArt?: {
    text: string
    fontFamily?: string
    bold?: boolean
    italic?: boolean
    colorHex: string
    opacity: number
  }

  align?: 'left' | 'center' | 'right'

  anchorPara?: number

  crop?: { l: number; t: number; r: number; b: number }

  drawing?: number

  wrapDistPx?: { l: number; r: number; t: number; b: number }
}

export interface HfPartInfo {

  text: string
  hasPageNumber: boolean
  paras: HfParagraph[]

  images?: HfImage[]
}

export interface NoteRun {
  text: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean

  color?: string
  sizeHalfPoints?: number

  fontAscii?: string

  font?: string

  caps?: 'all' | 'small' | 'none'

  textOutline?: TextOutline

  ins?: RevisionInfo

  del?: RevisionInfo
}

export interface NoteInfo {

  id: string

  text: string

  richParas?: NoteRun[][]

  noRefMark?: true

  styleId?: string

  zoteroField?: true

  spacing?: {
    beforeTwips?: number
    afterTwips?: number
    lineRule?: 'auto' | 'atLeast' | 'exact'
    lineRawTwips?: number
  }

  revisionsResolved?: RevisionResolution[]
}

export type FieldRun = Pick<
  Run,
  | 'text'
  | 'bold'
  | 'italic'
  | 'underline'
  | 'color'
  | 'sizeHalfPoints'
  | 'font'
  | 'fontAscii'
  | 'csFont'
  | 'link'
  | 'styleId'
  | 'math'
>

export interface FieldDisplay {

  kind: 'tocLine' | 'text' | 'pageBreak'

  left?: string

  right?: string

  level?: number

  anchor?: string

  deleted?: boolean

  markDeleted?: boolean

  num?: string

  szHalfPoints?: number

  fontFamily?: string

  eaFontFamily?: string

  bold?: boolean

  runStyleId?: string

  numTabTwips?: number

  hangTwips?: number

  leader?: TabStop['leader']

  rightTabTwips?: number

  runs?: FieldRun[]

  emptyLine?: boolean

  align?: 'left' | 'center' | 'right' | 'justify'
  lineRule?: 'auto' | 'atLeast' | 'exact'
  lineRawTwips?: number
  lineSpacing?: number

  spaceBeforeTwips?: number
  spaceAfterTwips?: number

  spaceBeforeAuto?: boolean
  spaceAfterAuto?: boolean
  indentLeftTwips?: number
  indentRightTwips?: number
  indentFirstLineTwips?: number

  additiveSpacing?: boolean
}

export interface FormulaDisplay {
  tokens: string[]

  mathml?: string

  omml?: string

  latex?: string

  sizeHalfPoints?: number

  align?: 'left' | 'right' | 'center' | 'centerGroup'

  spaceBeforeTwips?: number
  spaceAfterTwips?: number
  spaceBeforeAuto?: boolean
  spaceAfterAuto?: boolean
  indentLeftTwips?: number
  indentRightTwips?: number
  indentFirstLineTwips?: number
  additiveSpacing?: boolean
}

export interface ChartAxis {

  title?: string

  line?: string

  deleted?: boolean

  fontPt?: number

  color?: string

  gridLine?: string
}

export interface ChartSeries {
  name?: string

  values: (number | null)[]

  color?: string

  pointColors?: (string | null)[]

  xValues?: (number | null)[]

  sizes?: (number | null)[]

  line?: boolean
}

export interface ChartDisplay {

  partPath: string
  kind: 'bar' | 'line' | 'pie' | 'area' | 'scatter' | 'bubble' | 'radar' | 'other'

  horizontal?: boolean

  grouping?: 'stacked' | 'percentStacked'

  markers?: boolean

  radarStyle?: 'standard' | 'marker' | 'filled'

  holePct?: number

  explosionPct?: number

  dataLabels?: {
    val?: boolean
    pct?: boolean
    cat?: boolean
    fontPt?: number
    color?: string
    numFmt?: string
  }

  titleFontPt?: number

  legendFontPt?: number

  legendPos?: 'b' | 'l' | 'r' | 't' | 'tr'

  noLegend?: boolean

  frameLine?: string

  xAxis?: ChartAxis
  yAxis?: ChartAxis

  dataTable?: { keys: boolean; horz: boolean; vert: boolean; outline: boolean; line?: string }

  title?: string
  categories: string[]
  series: ChartSeries[]

  palette?: string[]

  widthPx?: number
  heightPx?: number
}

export interface DiagramShape {
  xPx: number
  yPx: number
  wPx: number
  hPx: number

  prst?: string

  fillHex?: string

  lnHex?: string

  lnWPx?: number

  imageDataUrl?: string

  fillRect?: { l: number; t: number; r: number; b: number }

  texts?: string[]
  fontSizePt?: number
  textColorHex?: string

  rotDeg?: number
}

export interface DiagramDisplay {
  widthPx: number
  heightPx: number
  shapes: DiagramShape[]

  offsetXEmu?: number
  offsetYEmu?: number

  floating?: boolean

  canvas?: boolean
}

export interface NewChart {
  kind: 'bar' | 'line' | 'pie'
  title?: string
  categories: string[]
  series: Array<{ name: string; values: (number | null)[] }>
}

export interface TableParagraph extends ParaFormat {
  runs: Run[]

  styleId?: string

  list?: { kind: 'bullet' | 'ordered'; numId: string; ilvl: number }
}

export interface CellBorder {

  style: string

  szEighths?: number

  color?: string
}

export interface CellBorders {
  top?: CellBorder
  left?: CellBorder
  bottom?: CellBorder
  right?: CellBorder

  tl2br?: CellBorder

  tr2bl?: CellBorder
}

export interface TableBorders extends CellBorders {
  insideH?: CellBorder
  insideV?: CellBorder
}

export interface CellMargins {
  top?: number
  left?: number
  bottom?: number
  right?: number
}

export interface TableCell {

  paras: string[]

  richParas?: TableParagraph[]

  cellMarTwips?: CellMargins

  nestedTables?: TableModel[]

  anchoredBoxes?: TextboxDisplay[]

  anchoredBoxAnchors?: number[]

  nestedTableAnchors?: number[]
  colSpan?: number

  gridGap?: boolean

  vMerge?: 'restart' | 'continue'

  fill?: string

  color?: string
  bold?: boolean

  styleColor?: string
  styleBold?: true
  align?: ParaAlign

  vAlign?: 'top' | 'center' | 'bottom'

  textDirection?: 'tbRl' | 'btLr' | 'lrTb'

  noWrap?: boolean

  hideMark?: boolean

  tcPrEdited?: boolean

  hMerge?: 'restart' | 'continue'

  borders?: CellBorders

  rawTcPr?: string

  cellRevision?: { kind: 'ins' | 'del' } & RevisionInfo

  tcPrChange?: PropChangeInfo | null

  cellMerge?: PropChangeInfo | null
}

export type TableAutoFitMode = 'contents' | 'window' | 'fixed'

export interface TableLook {
  firstRow: boolean
  lastRow: boolean
  firstColumn: boolean
  lastColumn: boolean
  bandedRows: boolean
  bandedColumns: boolean
}

export interface TableModel {
  rows: TableCell[][]

  colWidthsPct?: number[]

  colWidthsTwips?: number[]

  widthPct?: number

  autoLayout?: boolean

  layoutGrid?: boolean

  contentAutofit?: boolean

  autoFit?: TableAutoFitMode

  dxaWidth?: boolean

  fixedLayout?: boolean

  cellMarTwips?: CellMargins

  cellSpacingTwips?: number

  fill?: string

  borders?: TableBorders

  align?: 'left' | 'center' | 'right'

  indentTwips?: number

  floatPos?: {
    xTwips: number
    yTwips: number
    horzAnchor?: 'page' | 'margin' | 'text'
    vertAnchor?: 'page' | 'margin' | 'text'

    xSpec?: 'left' | 'center' | 'right' | 'inside' | 'outside'
    ySpec?: 'top' | 'center' | 'bottom' | 'inside' | 'outside'

    distanceTwips?: CellMargins
  }

  floatSide?: 'left' | 'right' | null

  rowHeightsTwips?: Array<number | null>

  rowHeightRules?: Array<'atLeast' | 'exact' | null>

  repeatHeaderRows?: Array<boolean | null>

  rowCantSplit?: Array<boolean | null>

  caption?: string
  description?: string

  rawTrPrs?: Array<string | null>

  rowRevisions?: Array<({ kind: 'ins' | 'del' } & RevisionInfo) | null>

  tblStyleId?: string

  tableLook?: TableLook

  bidiVisual?: boolean

  tblPrChange?: PropChangeInfo | null

  tblGridChange?: PropChangeInfo | null

  rowPrChanges?: Array<PropChangeInfo | null>

  rawTblPrExs?: Array<string | null>

  rowTblPrExChanges?: Array<PropChangeInfo | null>
}

export interface NewInkImage {

  blockIndex: number

  base64: string
  widthPx: number
  heightPx: number

  offsetXPx: number

  offsetYPx: number

  payload?: string
}

export interface InkInfo {

  anchorIndex: number
  offsetXPx: number
  offsetYPx: number
  widthPx: number
  heightPx: number

  dataUrl: string | null

  payload: string | null
}

export type ImageWrap =
  | 'square-left'
  | 'square-right'
  | 'tight-left'
  | 'tight-right'
  | 'through-left'
  | 'through-right'
  | 'topBottom'
  | 'behind'
  | 'front'

export interface NewImage {

  base64: string
  mime: 'image/png' | 'image/jpeg' | 'image/gif'

  sourcePart?: string
  widthPx: number
  heightPx: number

  align?: 'left' | 'center' | 'right'

  altText?: string

  wrap?: ImageWrap

  posOffsetEmu?: { x: number; y: number; relativeTo?: 'page' | 'margin' }

  posH?: 'left' | 'center' | 'right'
  posV?: 'top' | 'center' | 'bottom'

  zOrder?: number

  paraSpacing?: {
    beforeTwips?: number
    afterTwips?: number
    lineTwips?: number
    lineRule?: 'exact' | 'atLeast'
  }

  rotDeg?: number

  flipH?: boolean
  flipV?: boolean
}

export type BlockType = 'paragraph' | 'heading' | 'listItem' | 'table' | 'image' | 'passthrough'

export interface StrayIndent {
  leftTwips?: number
  rightTwips?: number
  firstLineTwips?: number
}

export interface RuleOverlay {
  xPx: number
  yPx: number
  widthPx: number

  spaceBeforePx: number
  thicknessPx?: number
  colorHex?: string
}

export interface Block {

  id: string
  type: BlockType

  docxIndex: number | null

  originalXml: string | null

  altChunk?: boolean

  level?: number

  outlineOnly?: boolean

  styleId?: string

  list?: { kind: 'bullet' | 'ordered'; numId: string; ilvl: number }

  format?: ParaFormat

  bookmarks?: string[]

  hiddenBookmarks?: string[]

  commentStarts?: string[]

  commentEnds?: string[]

  rawPPr?: string

  runs?: Run[]

  label?: string

  previewText?: string

  imageDataUrl?: string

  oleProgId?: string

  imageWidthPx?: number
  imageHeightPx?: number

  imageCrop?: { l: number; t: number; r: number; b: number }

  imageEffects?: ImageEffects

  imageFillRect?: { l: number; t: number; r: number; b: number }

  imageLeadingText?: string
  imageLeadingFont?: string
  imageLeadingExplicitSpaceWidthPx?: number
  imageLeadingImplicitSpaceCount?: number
  imageParagraphIndentLeft?: number
  imageParagraphIndentRight?: number
  imageParagraphIndentFirstLine?: number

  imageParagraphSpaceBefore?: number
  imageParagraphSpaceAfter?: number
  imageParagraphSpaceBeforeAuto?: boolean
  imageParagraphSpaceAfterAuto?: boolean

  imageParagraphAdditiveSpacing?: boolean

  imageParagraphLineTwips?: number
  imageParagraphLineRule?: 'auto' | 'atLeast' | 'exact'

  imageMarkFont?: string
  imageMarkFontEastAsia?: string
  imageMarkSizeHalfPoints?: number

  imageEffectExtentTopPx?: number
  imageEffectExtentBottomPx?: number

  anchorLine?: { styleId?: string; format?: ParaFormat; clear?: 'all' | 'left' | 'right' }

  ruleOverlays?: RuleOverlay[]

  imageAlign?: 'left' | 'center' | 'right'

  imageIndentLeftTwips?: number

  imageWrap?: ImageWrap

  imageBand?: boolean

  imageWrapDistTopEmu?: number
  imageWrapDistBottomEmu?: number
  imageWrapDistLeftEmu?: number
  imageWrapDistRightEmu?: number

  imageZOrder?: number

  imageZOrderNormalized?: boolean

  imageOffsetXEmu?: number
  imageOffsetYEmu?: number

  imageRelV?: 'page' | 'margin' | 'line'

  imageRelH?: 'page' | 'margin'

  imageAnchorLocked?: boolean

  imagePosH?: 'left' | 'center' | 'right'
  imagePosV?: 'top' | 'center' | 'bottom'

  imageRotDeg?: number

  imageFlipH?: boolean
  imageFlipV?: boolean

  imageBorder?: { color: string; widthPt: number }

  table?: TableModel

  fieldDisplay?: FieldDisplay

  hidden?: boolean

  decorative?: boolean

  ruleColorHex?: string
  ruleThicknessPx?: number
  ruleWidthPx?: number

  brokenImage?: boolean

  invisibleMarker?: boolean

  textboxes?: TextboxDisplay[]
  anchorSnapToGrid?: false

  strayRuns?: Run[]

  strayStyleId?: string

  strayIndent?: StrayIndent

  strayAlign?: ParaAlign

  strayList?: { numId: string; ilvl: number }

  formulaDisplay?: FormulaDisplay

  chartDisplay?: ChartDisplay

  diagramDisplay?: DiagramDisplay

  sdtShell?: SdtShell

  sdtShells?: SdtShell[]

  inlineContentControls?: InlineContentControl[]

  moveRevision?: 'from' | 'to'

  pPrChangeInfo?: {
    author: string
    date?: string
    dateUtc?: string
    id?: string
    old?: ParaFormat & {
      type?: 'docParagraph' | 'docHeading' | 'docListItem'
      styleId?: string
      level?: number
      kind?: 'bullet' | 'ordered'
      numId?: string
      ilvl?: number
    }
  }

  blockRevision?: { kind: 'ins' | 'del' } & RevisionInfo

  paraMarkDel?: { author: string; date?: string; dateUtc?: string; id?: string }

  paraMarkIns?: { author: string; date?: string; dateUtc?: string; id?: string }

  paraMarkRPrChange?: { author: string; date?: string; dateUtc?: string; id?: string }

  numberingChange?: PropChangeInfo

  sectPrChange?: PropChangeInfo
}

export interface TextboxListMarker {
  text: string

  numId?: string
  ilvl?: number

  kind?: 'bullet' | 'ordered'

  symbol?: boolean

  picBulletSrc?: string

  indentLeft?: number
  indentRight?: number
  hanging?: number
  firstLine?: number

  szHalfPoints?: number

  oversized?: boolean
}

export interface TextboxParaDisplay extends ParaFormat {

  styleId?: string
  runs: Run[]
  listMarker?: TextboxListMarker

  cells?: HfTableCell[]
  row?: HfTableRow
}

export interface TextboxDisplay {

  fill?: string

  fillAlpha?: number

  borderColor?: string

  widthPx?: number

  heightPx?: number

  minHeightPx?: number

  insetTopPx?: number
  insetRightPx?: number
  insetBottomPx?: number
  insetLeftPx?: number

  prst?: string

  pathData?: { path?: string; fillPath?: string; strokePath?: string }

  wordArtId?: string

  textOutline?: { colorHex: string; widthPx: number }

  nowrap?: boolean

  vAlign?: 'center' | 'bottom'

  textColor?: string

  txbxIndex?: number

  shapeId?: string

  readOnly?: boolean

  picture?: boolean
  paras: TextboxParaDisplay[]

  offsetXEmu?: number
  offsetYEmu?: number

  floating?: boolean

  behind?: boolean

  noWrap?: boolean

  z?: number

  pagePinned?: boolean

  pageRelV?: boolean

  pageRelVFrom?: 'page' | 'margin'

  pageRelX?: boolean

  pageRelXFrom?: 'page'

  outsideCell?: boolean

  bandBottomPx?: number

  inlineExtentPx?: number

  bandTopPx?: number

  bandOverflow?: boolean

  wrapSides?: boolean

  wrapDistPx?: { l: number; r: number; t: number; b: number }

  wrapSide?: 'left' | 'right'
  wrapEdgePx?: number
  wrapGapPx?: number

  bandBeside?: boolean

  rotDeg?: number

  borderWidthPx?: number

  borderDash?: 'dashed' | 'dotted'

  fillImageDataUrl?: string

  fillTile?: boolean

  lineDiag?: boolean

  flipH?: boolean
  flipV?: boolean
}

export type FinalBlock =
  { source: 'original'; docxIndex: number } | { source: 'generated'; block: GeneratedBlock }

export interface GeneratedBlock {
  type: 'paragraph' | 'heading' | 'listItem'
  level?: number

  outlineOnly?: boolean
  styleId?: string
  list?: { kind: 'bullet' | 'ordered'; numId: string; ilvl: number }
  format?: ParaFormat

  rawPPr?: string

  bookmarks?: string[]

  hiddenBookmarks?: string[]

  commentStarts?: string[]

  commentEnds?: string[]
  runs: Run[]

  sdtShell?: SdtShell

  pPrChange?: string | null

  paraMarkDel?: string | null
  paraMarkIns?: string | null

  paraMarkRPrChange?: string | null

  numberingChange?: string | null

  sectPrChange?: string | null

  blockRevision?: ({ kind: 'ins' | 'del' } & RevisionInfo) | null
}

export interface StyleDisplay {
  sizeHalfPoints?: number

  kernHalfPoints?: number

  color?: string
  bold?: boolean
  italic?: boolean

  boldCs?: boolean
  italicCs?: boolean
  sizeCsHalfPoints?: number

  rtl?: boolean
  underline?: boolean
  strike?: boolean

  bdr?: Run['bdr']
  eastAsiaFont?: string
  font?: string

  fontAscii?: string

  eaSlotEmpty?: boolean

  csFont?: string

  charSpacingTwips?: number

  tabStops?: TabStop[]

  caps?: 'all' | 'small' | 'none'

  shading?: string

  textOutline?: TextOutline

  lineSpacing?: number

  lineRule?: 'auto' | 'atLeast' | 'exact'

  lineRawTwips?: number
  spaceBeforeTwips?: number
  spaceAfterTwips?: number

  spaceBeforeAuto?: boolean
  spaceAfterAuto?: boolean

  indentLeftTwips?: number
  indentRightTwips?: number
  indentFirstLineTwips?: number

  indentChars?: CharIndents

  keepNext?: boolean

  keepLines?: boolean

  suppressLineNumbers?: boolean

  pageBreakBefore?: boolean

  widowControl?: boolean

  suppressAutoHyphens?: boolean

  contextualSpacing?: boolean

  align?: 'left' | 'center' | 'right' | 'justify' | 'distribute'

  bidi?: boolean

  shadingFill?: string

  borderSides?: ParaBorderSides

  autoSpaceDE?: boolean

  autoSpaceDN?: boolean

  wordWrap?: boolean

  overflowPunct?: boolean

  eastAsiaLang?: string

  vanish?: boolean
}

export interface TableCondFormat {
  fill?: string
  bold?: boolean
  italic?: boolean
  color?: string
  sizeHalfPoints?: number
  caps?: 'all' | 'small' | 'none'

  fontAscii?: string
  charSpacingTwips?: number

  borders?: CellBorders

  cellMarTwips?: CellMargins

  paraSpacing?: TableParaSpacing
  paraJc?: string
}

export interface TableParaSpacing {
  beforeTwips?: number
  afterTwips?: number
  lineRawTwips?: number
  lineRule?: 'auto' | 'atLeast' | 'exact'
  lineSpacing?: number
}

export interface TableStyleDisplay {

  fill?: string

  wholeTable?: {
    color?: string
    bold?: boolean
    italic?: boolean
    sizeHalfPoints?: number
    kernHalfPoints?: number
  }

  firstRow?: TableCondFormat

  firstCol?: TableCondFormat
  lastCol?: TableCondFormat
  lastRow?: TableCondFormat

  band1Fill?: string

  band2Fill?: string

  band1Horz?: TableCondFormat
  band2Horz?: TableCondFormat

  rowBandSize?: number

  borders?: TableBorders

  cellMarTwips?: CellMargins

  paraSpacing?: TableParaSpacing

  paraJc?: string
}

export interface StyleInfo {
  styleId: string
  name: string
  type: 'paragraph' | 'character' | 'table'
  headingLevel?: number

  headingLevelInherited?: true

  headingOutlineOff?: true

  basedOn?: string

  semiHidden?: boolean

  qFormat?: boolean

  uiPriority?: number

  unhideWhenUsed?: boolean

  custom?: boolean

  linkedCharShell?: boolean

  display?: StyleDisplay

  tableDisplay?: TableStyleDisplay

  numPr?: { numId: string; ilvl: number } | 'none'

  isDefault?: boolean
}

export interface DocDefaults {
  sizeHalfPoints?: number

  sizeCsHalfPoints?: number
  boldCs?: boolean
  italicCs?: boolean

  widowControl?: boolean

  indentLeftTwips?: number
  indentRightTwips?: number
  indentFirstLineTwips?: number

  indentChars?: CharIndents

  kernHalfPoints?: number

  asciiFont?: string

  eastAsiaFont?: string

  eaSlotEmpty?: boolean

  eaFromLang?: boolean

  eaThemeSlot?: boolean

  csFont?: string

  bold?: boolean
  italic?: boolean

  color?: string
  lineSpacing?: number

  lineRule?: 'auto' | 'atLeast' | 'exact'

  lineRawTwips?: number

  spaceBeforeTwips?: number

  spaceAfterTwips?: number

  spaceBeforeAuto?: boolean
  spaceAfterAuto?: boolean

  lang?: string

  rtl?: boolean

  bidi?: boolean

  eastAsiaLang?: string

  suppressAutoHyphens?: boolean

  borderSides?: ParaBorderSides
}

export interface DocProtection {

  edit: string

  enforced: boolean

  hash?: string

  salt?: string

  spinCount?: number

  algorithmSid?: number
}

export interface WriteProtection {

  recommended?: boolean

  hash?: string

  salt?: string

  spinCount?: number

  algorithmSid?: number
}

export interface SourceInfo {

  tag: string

  type: string

  author: string
  title: string
  year: string

  publisher?: string

  url?: string
}

export interface ThemeFonts {

  major: string

  minor: string

  eastAsia?: string

  majorEastAsia?: string

  majorCs?: string
  minorCs?: string

  eaLang?: string

  bidiLang?: string

  majorScripts?: Record<string, string>
  minorScripts?: Record<string, string>
}

export interface FontTableEntry {
  name: string

  altName?: string

  panose?: string

  family?: string

  charset?: string

  csb0?: string

  pitch?: string

  embedded?: Partial<Record<EmbeddedFontSlot, EmbeddedFontRef>>
}

export type EmbeddedFontSlot = 'regular' | 'bold' | 'italic' | 'boldItalic'

export interface EmbeddedFontRef {
  rId: string

  fontKey?: string
}

export interface EmbeddedFontLineMetrics {
  ascent: number
  descent: number
  lineGap: number
}

export interface EmbeddedFont {
  family: string
  bold: boolean
  italic: boolean
  data: Uint8Array
  lineMetrics?: EmbeddedFontLineMetrics
}

export interface ThemeColors {
  name?: string

  dk1?: string
  lt1?: string
  hlink?: string
  folHlink?: string
  dk2?: string
  lt2?: string
  accent1?: string
  accent2?: string
  accent3?: string
  accent4?: string
  accent5?: string
  accent6?: string
}

export interface ParsedDoc {
  blocks: Block[]

  zoteroDocumentData: string

  properties: DocumentProperties

  comments: CommentInfo[]

  footnotes: NoteInfo[]

  endnotes: NoteInfo[]

  footnoteProps?: NoteProps

  endnoteProps?: NoteProps

  noteNumbers?: Record<string, number>

  sources: SourceInfo[]

  inks: InkInfo[]

  themeFonts?: ThemeFonts | null

  fontTable?: FontTableEntry[]

  embeddedFonts?: EmbeddedFont[]

  themeColors?: ThemeColors | null

  protection: DocProtection | null

  writeProtection: WriteProtection | null

  removePersonalInfo: boolean

  headerText?: string | null

  headerParas?: HfParagraph[] | null

  footerParas?: HfParagraph[] | null

  headerImages?: HfImage[] | null
  footerImages?: HfImage[] | null

  watermarkText?: string | null

  watermarkPicture?: PictureWatermarkInfo | null

  footerText?: string | null

  footerHasPageNumber?: boolean

  headerHasPageNumber?: boolean

  titlePg?: boolean

  evenAndOddHeaders?: boolean

  mirrorMargins?: boolean

  trackRevisions?: boolean

  gutterAtTop?: boolean

  compatibilityMode?: number

  autoHyphenation?: boolean

  balanceDbcsSpacing?: boolean

  useFELayout?: boolean

  compressPunctuation?: boolean

  adjustLineHeightInTable?: boolean

  indentNotNumberingTabStop?: boolean

  doNotExpandShiftReturn?: boolean

  doNotUseHTMLParagraphAutoSpacing?: boolean

  defaultTabStopTwips?: number

  headerFirst?: HfPartInfo | null
  footerFirst?: HfPartInfo | null

  headerEven?: HfPartInfo | null
  footerEven?: HfPartInfo | null

  hfParts?: Record<string, HfPartInfo>

  styles: Map<string, StyleInfo>

  docDefaults?: DocDefaults

  headingStyleIds: Map<number, string>

  listParagraphStyleId?: string

  numbering: Map<string, NumberingDef>

  internal: {
    originalBytes: Uint8Array
    documentXml: string

    bodyInnerStart: number
    bodyInnerEnd: number
    bodyContentStart: number
    bodyContentEnd: number
  }
}
