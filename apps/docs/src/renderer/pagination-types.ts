import type {
  RevisionInfo,
  SectionInfo,
  TextFlowDirection,
  TextOutline,
} from '@neuprose/docx-engine'

export interface LineBox {
  offsetInBlock: number
  height: number
  lead?: boolean
}
export interface BlockBox {
  top: number
  height: number

  breakBefore?: boolean

  breakBeforeBr?: boolean

  extraBreaksBefore?: number

  breakAfter?: boolean

  extraBreaksAfter?: number

  innerBreaks?: number[]

  leadingBreakCut?: boolean

  hasCellBreak?: boolean

  breakForce?: boolean

  colBreakAfter?: boolean

  colBreakBefore?: boolean

  el?: HTMLElement

  domHeight?: number

  docxIndex?: number

  section?: number

  inlineExtraPx?: number

  floated?: boolean

  lifted?: boolean

  floatTable?: true

  floatFlowed?: true

  carryAppliedPx?: number

  bandKeep?: boolean

  floatBottom?: number

  pageRelVyPx?: number
  pageRelVAnchor?: 'page' | 'margin'

  pageRelVSpec?: 'top' | 'center' | 'bottom'

  pageRelVApplied?: number

  floatShiftPx?: number

  liftPx?: number

  floatPushWhole?: true

  floatKeepWhole?: true
  floatMaxH?: number

  modernFloatTurn?: true

  floatPicture?: true

  anchorDyPx?: number

  lineOffsets?: number[]

  splitMinLines?: number

  emptyPara?: boolean

  anchorOnly?: boolean

  fixedWidthPx?: number

  widthPx?: number

  colWraps?: ColWrapTable[]

  lineBoxes?: LineBox[]

  spaceBeforePx?: number

  leadFoldPx?: number

  padBeforePx?: number

  marginBeforePx?: number

  dropAtPageTop?: boolean

  forcedLeadSpacePx?: number

  leadMtPx?: number

  spaceAfterPx?: number

  lineLeadPx?: number

  footnoteExtraPx?: number
  metaApplied?: boolean

  noteBands?: Array<{ offset: number; height: number }>

  breakOnlyLineH?: number

  oversizeLineH?: number

  keepLines?: boolean

  keepNext?: boolean

  widowControl?: boolean

  tableRows?: TableRowBox[]

  isEndnotes?: boolean

  isFloatSpill?: boolean

  shadowScrape?: Record<string, unknown>

  rowPlan?: RowPlan[]

  modernTableHeaders?: boolean

  cellWidowOff?: true
}

export interface RowPlan {
  isHeader: boolean
  cantSplit: boolean

  keepNext?: true

  minHPt?: number

  vMergeContinue?: true

  hasForcedBreak?: true
}

export interface TableRowBox {

  height: number

  cantSplit?: boolean

  isHeader?: boolean

  keepNext?: boolean

  vMergeContinue?: boolean

  cutYs?: number[]

  forcedCuts?: number[]

  contentBottom?: number

  minHPx?: number

  notesPx?: number

  cells?: RowCellBox[]

  splitExtra?: number
}

export interface RowCellBox {

  lines: Array<[number, number]>

  childOf: number[]

  paraOf: number[]

  childBox?: Array<[number, number]>

  childAfter?: number[]

  childBefore?: number[]

  alignDy: number

  alignFrac: number
}

export interface PageColumn {
  start: number
  end: number

  repeatHeader?: { top: number; height: number }

  leadSpill?: number
}

export interface PageRegion {

  top: number

  height: number

  section: number

  columns: PageColumn[]
}

export interface PageSlice {
  start: number
  end: number

  section: number

  repeatHeader?: { top: number; height: number }

  liftTop?: number

  regions?: PageRegion[]

  physHeight?: number

  leadTable?: true

  cutTable?: true

  tailTable?: true

  continuedSection?: true

  leadSpill?: number
}

export interface SectionGeom {
  contentHeight: number

  firstContentHeight?: number

  evenContentHeight?: number

  pageNumberStart?: number

  contentWidth?: number

  firstBodyHeight?: number
  evenBodyHeight?: number

  topPx?: number

  pageHeightPx?: number

  marginBottomPx?: number
  firstMarginBottomPx?: number
  evenMarginBottomPx?: number

  forceBreak: boolean

  startType?: SectionInfo['startType']

  numberingParity?: 'evenPage' | 'oddPage'

  cols?: number

  colWidths?: number[]

  colBreakStart?: boolean

  vertical?: TextFlowDirection
}

export interface RowFillPatch {

  blockTop: number

  row: number

  targetPx: number

  extraPx?: number
}

export interface FloatVShiftPatch {

  blockTop: number

  dyPx: number
}

export interface FloatFlowPatch {
  blockTop: number
}

export interface FloatSplitPatch {
  blockTop: number

  dyPx: number

  cutYs: number[]

  carryPx: number
}

export interface FloatCarryPatch {

  blockTop: number

  carryPx: number
}

export interface OversizeClipPatch {

  blockTop: number

  clipPx: number
}

export interface RowSplitRule {
  from: number
  cell: number

  child: number
  tail?: true
  dy?: number

  clipTop?: number
  clipBottom?: number
  hide?: true
}

export interface RowSplitPatch {
  blockTop: number
  row: number
  rules: RowSplitRule[]
}

export interface SliceOutputs {

  iterations?: number

  iterationsCapped?: boolean

  runaway?: boolean

  rowSplitOverflows?: number
  fillMs?: number
  sliceRunMs?: number
  rowFills?: RowFillPatch[]
  rowSplits?: RowSplitPatch[]
  floatVShifts?: FloatVShiftPatch[]

  floatPullUps?: FloatVShiftPatch[]

  floatCarries?: FloatCarryPatch[]
  floatFlows?: FloatFlowPatch[]
  floatSplits?: FloatSplitPatch[]
  oversizeClips?: OversizeClipPatch[]

  colWrapRequests?: ColWrapRequest[]

  lineRequests?: Set<BlockBox>

  preParity?: PageSlice[]
}

export interface ColWrapTable {
  headWidthPx: number
  tailWidthPx: number

  n: number
  headH: number[]
  tailH: number[]

  tailBottom: number[]

  shapeY: number[]
}

export interface ColWrapRequest {
  blockTop: number
  headWidthPx: number
  tailWidthPx: number
}

export interface ColumnLineSplit {

  bi: number

  line: number
  headWidthPx: number
  tailWidthPx: number

  cutY: number

  tailBottom?: number

  shapeY?: number
}

export interface SectionHfHeights {
  headerPx: number
  footerPx: number

  firstHeaderPx?: number
  firstFooterPx?: number

  evenHeaderPx?: number
  evenFooterPx?: number
}

export interface ColumnBlockPlacement {
  el: HTMLElement

  widthPx?: number

  contentWPx?: number

  marginLeftPx?: number
  marginRightPx?: number

  marginTopPx?: number

  gridPitchPt?: number

  charSpacePt?: number

  charSpaceSbPt?: number
  dx: number
  dy: number

  pageDx?: number

  vertical?: VerticalBlockSpec

  split?: ColumnSplitShape

  sectionPageStart?: true
}

export interface ColumnSplitShape {

  floatPx: number

  heightPx: number

  insetPx: number

  rtl?: boolean
}

export interface VerticalBlockSpec {
  mode: TextFlowDirection
  marginBottomPx: number

  firstOnPage: boolean
}

export interface MeasuredContent {
  blocks: BlockBox[]
  totalHeight: number

  floats: FloatBox[]

  sectBreaks: Set<number>
}

export interface FloatBox {
  el: HTMLElement
  top: number
  height: number

  anchorTop: number

  pinned: boolean

  pageRelV: boolean
  pageRelFromPage?: boolean

  noSpill?: boolean
}

export interface PageNoteItem {
  no: number
  id: string
  text: string

  noRefMark?: true
  height: number

  lineHeightPx?: number

  fontSizePt?: number

  fontFamily?: string

  richParas?: Array<
    Array<{
      text: string
      bold?: boolean
      italic?: boolean
      underline?: boolean
      strike?: boolean
      color?: string
      sizeHalfPoints?: number
      fontAscii?: string
      caps?: 'all' | 'small' | 'none'
      textOutline?: TextOutline
      ins?: RevisionInfo
      del?: RevisionInfo
    }>
  >
}

export interface BlockMeta {
  keepNext?: boolean
  keepLines?: boolean

  suppressLineNumbers?: boolean

  paraStyle?: {
    keepNext?: boolean
    keepLines?: boolean
    widowControl?: boolean
    suppressLineNumbers?: boolean
  }

  breakBefore?: boolean

  widowControl?: false

  tableRowFlags?: Array<{
    isHeader: boolean
    cantSplit: boolean
    keepNext?: boolean
    minHPx?: number
  }>

  modernTableHeaders?: boolean

  modernAnchorFloats?: boolean

  cellWidowOff?: true

  footnoteExtraPx?: number

  footnoteBands?: Array<{ heightPx: number }>
}

export type BlockMetaOf = (docxIndex: number) => BlockMeta | undefined
