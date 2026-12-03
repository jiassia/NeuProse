import {
  buildAnchoredTextboxParagraphXml,
  buildBlankDocx,
  generateTableModelXml,
  parseDocx,
  saveDocx,
} from '../../../docx-engine/src/index'
import type {
  CustomNumberingLevel,
  GeneratedBlock,
  HeaderFooter,
  HfParagraph,
  NewImage,
  NoteInfo,
  NoteRun,
  ParaFormat,
  Run,
  SaveBlock,
  SaveOptions,
  SectionSettings,
  TableCell,
  TableModel,
  TableParagraph,
  TextboxContentParagraph,
} from '../../../docx-engine/src/index'
import type { FurnitureHf } from '../analyze/furniture'
import { rowBoundaries } from '../analyze/panels'
import { detectCellHAlign } from '../analyze/table'
import { preflightFitBlock } from './fit'
import { applyOutputFontSubstitutions } from './fontmap'
import { rectWidth, rectHeight, rectCenterX, rectUnionAll, approxEq } from '../geometry'
import type {
  CardRegion,
  FloatPlacement,
  ImageBlock,
  IrPage,
  Line,
  PageBlock,
  PageRender,
  PageSection,
  Span,
  TableBlock,
  TextBlock,
} from '../ir'
import { pageAnchorName } from '../ir'
import type { UnicodeScript } from '../script'
import { isEastAsianScript, isNoSpaceScript } from '../script'

const PT_TO_TWIPS = 20
const PT_TO_PX = 96 / 72

const MARGIN_MIN_PT = 12
const MARGIN_MAX_PT = 108
const MARGIN_DEFAULT_PT = 72

const BOTTOM_SLACK_PT = 24
const BOTTOM_MARGIN_FLOOR_PT = 20

const BUDGET_SLACK_PT = 48

const FOOTNOTE_SEPARATOR_PT = 12

const MIN_HEIGHT_SCALE = 0.55

const COMPRESS_SAFETY_PT = 36

const WRAP_RISK_FONT_PT = 28

const B64_ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/'

export function bytesToBase64(bytes: Uint8Array): string {

  const B = (
    globalThis as { Buffer?: { from(b: Uint8Array): { toString(enc: 'base64'): string } } }
  ).Buffer
  if (B) return B.from(bytes).toString('base64')
  const parts: string[] = []
  for (let i = 0; i < bytes.length; i += 3) {
    const b0 = bytes[i]!
    const b1 = bytes[i + 1]
    const b2 = bytes[i + 2]
    parts.push(
      B64_ALPHABET[b0 >> 2]!,
      B64_ALPHABET[((b0 & 3) << 4) | ((b1 ?? 0) >> 4)]!,
      b1 === undefined ? '=' : B64_ALPHABET[((b1 & 15) << 2) | ((b2 ?? 0) >> 6)]!,
      b2 === undefined || b1 === undefined ? '=' : B64_ALPHABET[b2 & 63]!,
    )
  }
  return parts.join('')
}

interface PageGeometry {
  section: SectionSettings

  contentWidthPt: number
  marginLeftPt: number
  marginRightPt: number
  marginTopPt: number

  marginBottomPt: number
}

function clampMargin(pt: number, maxPt = MARGIN_MAX_PT): number {

  if (!Number.isFinite(pt)) return MARGIN_DEFAULT_PT
  if (pt <= 0) return MARGIN_MIN_PT
  return Math.min(maxPt, Math.max(MARGIN_MIN_PT, pt))
}

function computeGeometry(pages: IrPage[]): PageGeometry {
  const first = pages[0]
  const widthPt = first?.widthPt || 612
  const heightPt = first?.heightPt || 792

  let left = Infinity
  let right = Infinity
  let top = Infinity
  let bottom = Infinity

  const isEdgeBandFloat = (block: PageBlock, page: IrPage): boolean =>
    block.kind === 'image' &&
    block.float !== undefined &&
    (block.box.y1 <= 0.12 * page.heightPt || block.box.y0 >= 0.88 * page.heightPt)
  for (const page of pages) {
    for (const block of page.blocks) {
      if (!isEdgeBandFloat(block, page)) {

        if (block.box.x0 >= 0) left = Math.min(left, block.box.x0)
        if (block.box.x1 <= page.widthPt) right = Math.min(right, page.widthPt - block.box.x1)
      }
      top = Math.min(top, page.heightPt - block.box.y1)
      bottom = Math.min(bottom, block.box.y0)
    }
  }

  const hMaxPt = Math.max(MARGIN_MAX_PT, widthPt * 0.48)
  let marginLeftPt = clampMargin(left, hMaxPt)
  let marginRightPt = clampMargin(right, hMaxPt)

  const WRAP_HEADROOM_PT = 24
  if (marginLeftPt > MARGIN_MAX_PT) {
    marginRightPt = Math.max(MARGIN_MIN_PT, marginRightPt - WRAP_HEADROOM_PT)
  } else if (marginRightPt > MARGIN_MAX_PT) {
    marginLeftPt = Math.max(MARGIN_MIN_PT, marginLeftPt - WRAP_HEADROOM_PT)
  }
  const marginBottomPt = Math.max(BOTTOM_MARGIN_FLOOR_PT, clampMargin(bottom) - BOTTOM_SLACK_PT)
  const section: SectionSettings = {
    pageWidth: Math.round(widthPt * PT_TO_TWIPS),
    pageHeight: Math.round(heightPt * PT_TO_TWIPS),
    orientation: widthPt > heightPt ? 'landscape' : 'portrait',
    marginTop: Math.round(clampMargin(top) * PT_TO_TWIPS),
    marginRight: Math.round(marginRightPt * PT_TO_TWIPS),
    marginBottom: Math.round(marginBottomPt * PT_TO_TWIPS),
    marginLeft: Math.round(marginLeftPt * PT_TO_TWIPS),
    pageBorder: false,
    columns: 1,
  }
  return {
    section,
    contentWidthPt: Math.max(72, widthPt - marginLeftPt - marginRightPt),
    marginLeftPt,
    marginRightPt,
    marginTopPt: clampMargin(top),
    marginBottomPt,
  }
}

const RTL_FALLBACK_CS_FONT: Partial<Record<UnicodeScript, string>> = {
  arabic: 'Traditional Arabic',
  hebrew: 'David',
}

const HIGHLIGHT_PALETTE: Array<{ name: string; rgb: [number, number, number] }> = [
  { name: 'black', rgb: [0, 0, 0] },
  { name: 'blue', rgb: [0, 0, 255] },
  { name: 'cyan', rgb: [0, 255, 255] },
  { name: 'green', rgb: [0, 255, 0] },
  { name: 'magenta', rgb: [255, 0, 255] },
  { name: 'red', rgb: [255, 0, 0] },
  { name: 'yellow', rgb: [255, 255, 0] },
  { name: 'white', rgb: [255, 255, 255] },
  { name: 'darkBlue', rgb: [0, 0, 139] },
  { name: 'darkCyan', rgb: [0, 139, 139] },
  { name: 'darkGreen', rgb: [0, 100, 0] },
  { name: 'darkMagenta', rgb: [139, 0, 139] },
  { name: 'darkRed', rgb: [139, 0, 0] },
  { name: 'darkYellow', rgb: [128, 128, 0] },
  { name: 'darkGray', rgb: [128, 128, 128] },
  { name: 'lightGray', rgb: [192, 192, 192] },
]

export function nearestHighlight(hex: string): string | undefined {
  if (!/^[0-9a-f]{6}$/i.test(hex)) return undefined
  const r = parseInt(hex.slice(0, 2), 16)
  const g = parseInt(hex.slice(2, 4), 16)
  const b = parseInt(hex.slice(4, 6), 16)
  let best: string | undefined
  let bestDist = Infinity
  for (const { name, rgb } of HIGHLIGHT_PALETTE) {
    const dist = (r - rgb[0]) ** 2 + (g - rgb[1]) ** 2 + (b - rgb[2]) ** 2
    if (dist < bestDist) {
      bestDist = dist
      best = name
    }
  }
  return best === 'white' ? undefined : best
}

const MAX_HALF_POINTS = 3276

function runFromSpan(span: Span): Run {

  if (span.noteRef !== undefined) {
    return { text: span.text, noteRef: { kind: 'footnote', id: span.noteRef } }
  }
  const run: Run = { text: span.text }
  if (span.bold) run.bold = true
  if (span.italic) run.italic = true
  if (span.underline) run.underline = true
  if (span.strike) run.strike = true
  if (span.highlight) {
    const named = nearestHighlight(span.highlight)
    if (named) run.highlight = named
  }
  if (span.color && span.color !== '000000') run.color = span.color
  const halfPoints = Math.round(span.fontSize * 2)

  if (Number.isInteger(halfPoints) && halfPoints > 0 && halfPoints <= MAX_HALF_POINTS)
    run.sizeHalfPoints = halfPoints
  if (span.fontFamily) {

    if (isEastAsianScript(span.script)) run.font = span.fontFamily
    else run.fontAscii = span.fontFamily
  }
  if (span.dir === 'rtl') {
    run.rtl = true
    run.fontCs = span.fontFamily || RTL_FALLBACK_CS_FONT[span.script] || 'Traditional Arabic'
  }

  if (span.invisible) {
    run.vanish = true
    run.vanishOwn = true
  }

  if (span.charSpacingPt !== undefined) run.charSpacingTwips = Math.round(span.charSpacingPt * 20)
  if (span.charScale !== undefined) {
    const pct = Math.round(span.charScale * 100)
    if (pct !== 100) run.charScalePct = pct
  }
  if (span.href !== undefined) run.link = { href: span.href }
  return run
}

const sameRunStyle = (a: Run, b: Run): boolean =>
  a.bold === b.bold &&
  a.italic === b.italic &&
  a.underline === b.underline &&
  a.strike === b.strike &&
  a.highlight === b.highlight &&
  a.color === b.color &&
  a.sizeHalfPoints === b.sizeHalfPoints &&
  a.font === b.font &&
  a.fontAscii === b.fontAscii &&
  a.fontCs === b.fontCs &&
  a.rtl === b.rtl &&
  a.vanishOwn === b.vanishOwn &&
  a.charSpacingTwips === b.charSpacingTwips &&
  a.charScalePct === b.charScalePct &&
  a.link?.href === b.link?.href

function pushRun(runs: Run[], run: Run): void {
  const last = runs[runs.length - 1]

  if (last && !last.noteRef && !run.noteRef && sameRunStyle(last, run)) last.text += run.text
  else runs.push(run)
}

const TRAILING_HYPHEN = /[-­‐]$/

function paragraphRuns(block: TextBlock): Run[] {
  const runs: Run[] = []
  for (const [i, line] of block.lines.entries()) {
    if (i > 0) {
      const prevLine = block.lines[i - 1]!
      const last = runs[runs.length - 1]
      const lastSpan = prevLine.spans[prevLine.spans.length - 1]
      const nextSpan = line.spans[0]
      if (line.hardBreakBefore) {

        if (last && !last.noteRef) last.text += '\n'
        else runs.push({ text: '\n' })
      } else if (prevLine.endsWithHyphen && last) {
        last.text = last.text.replace(TRAILING_HYPHEN, '')
      } else if (
        last &&
        lastSpan &&
        nextSpan &&
        !isNoSpaceScript(lastSpan.script) &&
        !isNoSpaceScript(nextSpan.script)
      ) {
        last.text += ' '
      }
    }
    for (const span of line.spans) pushRun(runs, runFromSpan(span))
  }
  return runs
}

// falls through to the blank template's docDefaults (w:after=120,

const MIN_LINE_TWIPS = 40

const LINE_LEADING = 1.16

const TIGHT_LINE_TWIPS = 20

function maxFontSizePt(block: TextBlock): number {
  let max = 0
  for (const line of block.lines) {
    for (const span of line.spans) {
      if (span.fontSize > max) max = span.fontSize
    }
  }
  return max
}

function blockFormat(block: TextBlock, heightScale = 1): ParaFormat {

  const nativeLines = Math.min(block.lines.length, block.stitchedFromLine ?? Infinity)
  const measuredPitchTwips = Math.round(
    (rectHeight(block.box) / Math.max(1, nativeLines)) * PT_TO_TWIPS,
  )

  const nativeMaxFontPt = Math.max(
    ...block.lines.slice(0, nativeLines).flatMap((l) => l.spans.map((sp) => sp.fontSize)),
    1,
  )
  const fontFloorTwips =
    nativeLines <= 1 ? Math.round(nativeMaxFontPt * LINE_LEADING * PT_TO_TWIPS) : 0

  const lineTwips = Math.max(MIN_LINE_TWIPS, measuredPitchTwips, fontFloorTwips)
  const format: ParaFormat = {
    lineRule: 'exact',
    lineRawTwips:
      heightScale < 1 ? Math.max(TIGHT_LINE_TWIPS, Math.round(lineTwips * heightScale)) : lineTwips,
    spaceAfter: 0,
  }
  if (block.dir === 'rtl') {
    format.bidi = true
    if (block.align !== 'right') format.align = block.align
  } else {
    if (block.align !== 'left') format.align = block.align
    if (block.firstLineIndentPt > 0) {
      format.indentFirstLine = Math.round(block.firstLineIndentPt * PT_TO_TWIPS)
    }
  }
  return format
}

const BLANK_BULLET_NUM_ID = '1'

const DECIMAL_ABSTRACT_NUM_ID = '1'

const FIRST_ALLOCATED_NUM_ID = 100

const NUM_LEVELS = 5

class ListNumbering {
  restartNums: NonNullable<NonNullable<SaveOptions['numbering']>['restartNums']> = []
  newDefs: NonNullable<NonNullable<SaveOptions['numbering']>['newDefs']> = []
  private byRun = new Map<string, string>()
  private nextId = FIRST_ALLOCATED_NUM_ID

  numIdFor(page: number, list: NonNullable<TextBlock['list']>): string {
    if (list.kind === 'bullet') return BLANK_BULLET_NUM_ID
    const key = `${page}:${list.seqId ?? 0}`
    let numId = this.byRun.get(key)
    if (numId !== undefined) return numId
    numId = String(this.nextId++)
    this.byRun.set(key, numId)
    const start = list.start ?? 1
    if (list.style === 'multi') {

      const levels: CustomNumberingLevel[] = Array.from({ length: NUM_LEVELS }, (_, i) => ({
        numFmt: 'decimal',
        lvlText: `${Array.from({ length: i + 1 }, (_, k) => `%${k + 1}`).join('.')}.`,
        indentLeft: 720,
        hanging: 720,
        start: list.startValues?.[i] ?? 1,
      }))
      this.newDefs.push({ numId, kind: 'ordered', levels })
      return numId
    }
    if (list.style === 'paren' || list.style === 'parens') {

      const levels: CustomNumberingLevel[] = Array.from({ length: NUM_LEVELS }, (_, i) => ({
        numFmt: 'decimal',
        lvlText:
          i === list.level ? (list.style === 'paren' ? `%${i + 1})` : `(%${i + 1})`) : `%${i + 1}.`,
        indentLeft: 720 * (i + 1),
        hanging: 360,
        start: i === list.level ? start : 1,
      }))
      this.newDefs.push({ numId, kind: 'ordered', levels })
    } else {

      const startOverrides: Record<number, number> = {}
      for (let i = 0; i < NUM_LEVELS; i++) startOverrides[i] = i === list.level ? start : 1
      this.restartNums.push({ numId, abstractNumId: DECIMAL_ABSTRACT_NUM_ID, startOverrides })
    }
    return numId
  }

  toSaveOptions(): SaveOptions['numbering'] | undefined {
    if (this.restartNums.length === 0 && this.newDefs.length === 0) return undefined
    return {
      ...(this.newDefs.length > 0 ? { newDefs: this.newDefs } : {}),
      ...(this.restartNums.length > 0 ? { restartNums: this.restartNums } : {}),
    }
  }
}

function textBlockToSave(
  block: TextBlock,
  pageBreakBefore: boolean,
  spacingBeforePt: number,
  pageIndex: number,
  numbering: ListNumbering,
  heightScale = 1,
): SaveBlock {
  const format = blockFormat(block, heightScale)
  if (pageBreakBefore) format.pageBreakBefore = true

  let spacingPt = spacingBeforePt

  if (block.border && block.border.side === 'left') {

    format.borders = 'l'
    format.borderStyle = {
      color: block.border.color,
      szEighths: Math.max(2, Math.round(block.border.widthPt * 8)),
      spacePt: block.border.spacePt,
    }
  } else if (block.border) {
    const b = block.border

    const BORDER_FUND_SLACK_PT = 1

    const gapPt =
      pageBreakBefore && b.side === 'top'
        ? 0
        : Math.max(0, Math.min(b.spacePt, spacingPt - b.widthPt - BORDER_FUND_SLACK_PT))
    format.borders = b.side === 'top' ? 't' : 'b'
    format.borderStyle = {
      color: b.color,
      szEighths: Math.max(2, Math.round(b.widthPt * 8)),
      spacePt: gapPt,
    }
    spacingPt = Math.max(0, spacingPt - gapPt - b.widthPt - BORDER_FUND_SLACK_PT)

    if (block.lines.length === 0) {
      format.lineRawTwips = TIGHT_LINE_TWIPS
      const ownPt = TIGHT_LINE_TWIPS / PT_TO_TWIPS + b.widthPt
      spacingPt = Math.max(0, spacingPt - Math.max(0, ownPt - rectHeight(block.box)))
    }
    if (b.indentRightPt !== undefined && b.indentRightPt > 0) {
      format.indentRight = Math.round(b.indentRightPt * PT_TO_TWIPS)
    }
    if (b.indentLeftPt !== undefined && b.indentLeftPt > 0) {
      format.indentLeft = Math.round(b.indentLeftPt * PT_TO_TWIPS)
    }
  }
  if (spacingPt > 0) format.spaceBefore = Math.round(spacingPt * PT_TO_TWIPS)
  const generated: GeneratedBlock = { type: 'paragraph', runs: paragraphRuns(block) }
  if (block.list) {

    generated.type = 'listItem'
    generated.list = {
      kind: block.list.kind,
      numId: numbering.numIdFor(pageIndex, block.list),
      ilvl: block.list.level,
    }
    delete format.indentFirstLine
  }
  generated.format = format
  return { kind: 'generated', block: generated }
}

const escXml = (s: string): string =>
  s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

function rawRPrXml(run: Run): string {
  const props: string[] = []
  const fonts: string[] = []
  if (run.fontAscii)
    fonts.push(`w:ascii="${escXml(run.fontAscii)}" w:hAnsi="${escXml(run.fontAscii)}"`)
  if (run.font) fonts.push(`w:eastAsia="${escXml(run.font)}"`)
  if (fonts.length > 0) props.push(`<w:rFonts ${fonts.join(' ')}/>`)
  if (run.bold) props.push('<w:b/>')
  if (run.italic) props.push('<w:i/>')
  if (run.color) props.push(`<w:color w:val="${escXml(run.color)}"/>`)
  if (run.sizeHalfPoints) {
    props.push(`<w:sz w:val="${run.sizeHalfPoints}"/><w:szCs w:val="${run.sizeHalfPoints}"/>`)
  }
  return props.length > 0 ? `<w:rPr>${props.join('')}</w:rPr>` : ''
}

function rawRunXml(run: Run): string {
  return `<w:r>${rawRPrXml(run)}<w:t xml:space="preserve">${escXml(run.text)}</w:t></w:r>`
}

const LEADER_STYLES: Record<string, string> = {
  '.': 'dot',
  '…': 'dot',
  '‥': 'dot',
  '·': 'middleDot',
  _: 'underscore',
}

function leaderStyleOf(block: TextBlock): string | null {
  if (block.lines.length !== 1 || block.tocEntry || block.list || block.border) return null
  if (block.dir === 'rtl') return null
  const spans = block.lines[0]!.spans
  if (spans.some((s) => s.noteRef !== undefined)) return null
  const compact = spans
    .map((s) => s.text)
    .join('')
    .replace(/[\s ]+/g, '')
  if (compact.length < 8) return null
  const style = LEADER_STYLES[compact[0]!]
  if (style === undefined) return null
  for (const ch of compact) if (ch !== compact[0]) return null
  return style
}

function leaderToSave(
  block: TextBlock,
  leader: string,
  colBasePt: number,
  pageBreakBefore: boolean,
  spacingPt: number,
  heightScale = 1,
): SaveBlock {
  const format = blockFormat(block, heightScale)
  const indentPt = Math.max(0, block.box.x0 - colBasePt)
  const tabPosTwips = Math.max(
    Math.round(indentPt * PT_TO_TWIPS) + 36,
    Math.round((block.box.x1 - colBasePt) * PT_TO_TWIPS),
  )
  const pPr =
    '<w:pPr>' +
    (pageBreakBefore ? '<w:pageBreakBefore/>' : '') +
    `<w:tabs><w:tab w:val="right" w:leader="${leader}" w:pos="${tabPosTwips}"/></w:tabs>` +
    `<w:spacing w:before="${Math.round(spacingPt * PT_TO_TWIPS)}" w:after="0"` +
    ` w:line="${format.lineRawTwips}" w:lineRule="exact"/>` +
    (indentPt >= 1 ? `<w:ind w:left="${Math.round(indentPt * PT_TO_TWIPS)}"/>` : '') +
    '</w:pPr>'
  const styleRun = runFromSpan(block.lines[0]!.spans[0]!)
  return { kind: 'xml', xml: `<w:p>${pPr}<w:r>${rawRPrXml(styleRun)}<w:tab/></w:r></w:p>` }
}

function tocToSave(
  block: TextBlock,
  colBasePt: number,
  colWidthPt: number,
  pageBreakBefore: boolean,
  spacingPt: number,
  heightScale = 1,
): SaveBlock {
  const toc = block.tocEntry!
  const format = blockFormat(block, heightScale)
  const indentPt = Math.max(0, block.box.x0 - colBasePt)
  const tabPos = Math.min(
    Math.round(colWidthPt * PT_TO_TWIPS),
    Math.max(
      Math.round(indentPt * PT_TO_TWIPS) + 36,
      Math.round((block.box.x1 - colBasePt) * PT_TO_TWIPS),
    ),
  )
  const pPr =
    `<w:pPr><w:pStyle w:val="TOC${Math.min(toc.level, 9)}"/>` +
    (pageBreakBefore ? '<w:pageBreakBefore/>' : '') +
    `<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="${tabPos}"/></w:tabs>` +
    `<w:spacing w:before="${Math.round(spacingPt * PT_TO_TWIPS)}" w:after="0"` +
    ` w:line="${format.lineRawTwips}" w:lineRule="exact"/>` +
    (indentPt >= 1 ? `<w:ind w:left="${Math.round(indentPt * PT_TO_TWIPS)}"/>` : '') +
    '</w:pPr>'
  const runs = paragraphRuns(block)
  const titleXml = runs.map(rawRunXml).join('')
  const numberXml =
    '<w:r><w:tab/></w:r>' +
    rawRunXml({ ...(runs[runs.length - 1] ?? { text: '' }), text: toc.pageNumber })
  const anchor = runs.find((r) => r.link?.href.startsWith('#'))?.link?.href.slice(1)
  const body = anchor
    ? `<w:hyperlink w:anchor="${escXml(anchor)}">${titleXml}${numberXml}</w:hyperlink>`
    : `${titleXml}${numberXml}`
  return { kind: 'xml', xml: `<w:p>${pPr}${body}</w:p>` }
}

function cellParagraphs(
  cell: TableBlock['rows'][number][number],
  padTrailingSpace: boolean,
  heightScale = 1,
): TableParagraph[] {
  const paras = cell.blocks.map((block) => {
    const format = blockFormat(block, heightScale)

    if (block.spacingBeforePt !== undefined && block.spacingBeforePt > 0) {
      const inkTwips = Math.round(rectHeight(block.box) * PT_TO_TWIPS)
      const excess = Math.max(0, (format.lineRawTwips ?? inkTwips) - inkTwips)
      const spaceBefore = Math.round(block.spacingBeforePt * PT_TO_TWIPS) - excess
      if (spaceBefore > 0) format.spaceBefore = spaceBefore
    }
    return { ...format, runs: paragraphRuns(block) }
  })

  if (padTrailingSpace) {
    const lastRun = paras[paras.length - 1]?.runs.at(-1)
    if (lastRun && lastRun.text !== '' && !/\s$/.test(lastRun.text)) lastRun.text += ' '
  }
  return paras
}

function rowHeightTwips(row: TableBlock['rows'][number]): number | null {
  const heights = row.filter((c) => c.vMerge === undefined).map((c) => rectHeight(c.box))
  if (heights.length === 0) return null
  return Math.max(1, Math.round(Math.min(...heights) * PT_TO_TWIPS))
}

function tableRowHeightsPt(block: TableBlock): Array<number | null> {
  const perRow = block.rows.map((row) => {
    const twips = rowHeightTwips(row)
    return twips === null ? null : twips / PT_TO_TWIPS
  })
  if (!perRow.some((h) => h === null)) return perRow
  const ys = rowBoundaries(block)
  if (ys === null || ys.length !== block.rows.length + 1) return perRow
  const bounds = block.rows.map((_, i) => Math.max(1, ys[i]! - ys[i + 1]!))

  const sum = bounds.reduce((a, b) => a + b, 0)
  const boxH = rectHeight(block.box)
  if (Math.abs(sum - boxH) > Math.max(4, boxH * 0.02)) return perRow
  return perRow.map((h, i) => h ?? bounds[i]!)
}

const NO_BORDER = { style: 'none' } as const
const NO_BORDERS = {
  top: NO_BORDER,
  left: NO_BORDER,
  bottom: NO_BORDER,
  right: NO_BORDER,
  insideH: NO_BORDER,
  insideV: NO_BORDER,
}

const CELL_MAR_TWIPS = { left: 15, right: 15 }

function colorBorders(color: string): NonNullable<TableModel['borders']> {
  const line = { style: 'single', szEighths: 4, color }
  return { top: line, left: line, bottom: line, right: line, insideH: line, insideV: line }
}

const BORDER_EAT_TWIPS = 10

const WORD_MAX_PAGE_PT = 22 * 72

const TABLE_SQUEEZE_TOL_TWIPS = 60

function tableSqueezeFactor(block: TableBlock, heightScale: number): number {
  if (block.sepRule !== undefined) return 1
  if (block.rows.some((row) => row.some((c) => c.vMerge !== undefined))) return 1
  const boxTwips = rectHeight(block.box) * PT_TO_TWIPS * heightScale
  let emitTwips = 0
  for (const row of block.rows) {
    let tallest = (rowHeightTwips(row) ?? 0) * heightScale
    for (const cell of row) {
      let cellTwips = 0
      for (const b of cell.blocks) {
        cellTwips +=
          (blockFormat(b, heightScale).lineRawTwips ?? MIN_LINE_TWIPS) * Math.max(1, b.lines.length)
      }
      tallest = Math.max(tallest, cellTwips)
    }
    emitTwips += tallest
  }
  if (emitTwips <= boxTwips + Math.max(TABLE_SQUEEZE_TOL_TWIPS, boxTwips * 0.02)) return 1
  return Math.max(boxTwips / emitTwips, MIN_HEIGHT_SCALE)
}

function tableToSave(
  block: TableBlock,
  heightScale = 1,
  indentPt = 0,
  shavePt = 0,
  floatPos?: NonNullable<TableModel['floatPos']>,
): SaveBlock {

  const rowScale = heightScale * tableSqueezeFactor(block, heightScale)
  const model: TableModel = {
    cellMarTwips: CELL_MAR_TWIPS,

    ...(floatPos !== undefined ? { floatPos } : {}),

    ...(indentPt >= 2 ? { indentTwips: Math.round(indentPt * PT_TO_TWIPS) } : {}),

    ...(block.confidence !== undefined
      ? {
          borders:

            block.sepRule !== undefined
              ? { ...NO_BORDERS, insideV: { style: block.sepRule, szEighths: 4 } }
              : NO_BORDERS,
        }
      : block.borderColor !== undefined
        ? { borders: colorBorders(block.borderColor) }
        : {}),
    rows: block.rows.map((row) => {
      let startCol = 0
      return row.map((cell) => {

        const cellWidthPt = block.colWidthsPt
          .slice(startCol, startCol + Math.max(1, cell.gridSpan))
          .reduce((a, b) => a + b, 0)
        startCol += Math.max(1, cell.gridSpan)
        const cellAvailPt = cellWidthPt - (CELL_MAR_TWIPS.left + CELL_MAR_TWIPS.right) / PT_TO_TWIPS
        for (const cellBlock of cell.blocks) {

          preflightFitBlock(cellBlock, cellAvailPt, undefined, {
            strict: block.sepRule !== undefined,
          })
        }
        const richParas = cellParagraphs(cell, block.form === true, rowScale)

        if (block.confidence === undefined) {
          richParas.forEach((para, i) => {
            const cellBlock = cell.blocks[i]
            if (para.align === undefined && cellBlock !== undefined) {
              const align = detectCellHAlign(cell.box, cellBlock.lines)
              if (align) para.align = align
            }
          })
        }
        const tc: TableCell = {
          paras:
            richParas.length > 0 ? richParas.map((p) => p.runs.map((r) => r.text).join('')) : [''],
        }

        tc.richParas =
          richParas.length > 0
            ? richParas
            : [{ spaceAfter: 0, lineRule: 'exact', lineRawTwips: TIGHT_LINE_TWIPS, runs: [] }]
        if (cell.gridSpan > 1) tc.colSpan = cell.gridSpan
        if (cell.vMerge) tc.vMerge = cell.vMerge
        if (cell.fill) tc.fill = cell.fill
        if (cell.vAlign) tc.vAlign = cell.vAlign

        if (block.confidence === undefined && cell.softEdges !== undefined) {
          tc.borders = {
            ...(cell.softEdges.left ? { left: NO_BORDER } : {}),
            ...(cell.softEdges.right ? { right: NO_BORDER } : {}),
            ...(cell.softEdges.top ? { top: NO_BORDER } : {}),
            ...(cell.softEdges.bottom ? { bottom: NO_BORDER } : {}),
          }
        }
        return tc
      })
    }),
    colWidthsTwips: block.colWidthsPt.map((w) => Math.max(1, Math.round(w * PT_TO_TWIPS))),

    rowHeightsTwips: tableRowHeightsPt(block).map((heightPt) => {
      const h = heightPt === null ? null : Math.max(1, Math.round(heightPt * PT_TO_TWIPS))
      if (h === null) return null

      const borderEat = block.confidence === undefined ? BORDER_EAT_TWIPS : 0

      const rowShave = Math.round((shavePt * PT_TO_TWIPS) / Math.max(1, block.rows.length))
      return Math.max(1, Math.round(h * rowScale) - borderEat - rowShave)
    }),
  }
  return { kind: 'xml', xml: generateTableModelXml(model) }
}

function imageAlign(block: ImageBlock, geo: PageGeometry, pageWidthPt: number): NewImage['align'] {
  const bodyLeft = geo.marginLeftPt
  const bodyRight = pageWidthPt - geo.marginRightPt
  const tol = Math.max(6, geo.contentWidthPt * 0.02)
  if (approxEq(rectCenterX(block.box), (bodyLeft + bodyRight) / 2, 2 * tol)) return 'center'
  if (block.box.x1 >= bodyRight - tol && block.box.x0 > bodyLeft + tol) return 'right'
  return 'left'
}

function imageParaSpacing(spacingBeforePt: number): NewImage['paraSpacing'] {
  return {
    ...(spacingBeforePt > 0 ? { beforeTwips: Math.round(spacingBeforePt * PT_TO_TWIPS) } : {}),
    afterTwips: 0,
    lineTwips: TIGHT_LINE_TWIPS,
    lineRule: 'atLeast',
  }
}

function imageToSave(
  block: ImageBlock,
  geo: PageGeometry,
  pageWidthPt: number,
  spacingBeforePt = 0,
  heightScale = 1,
): SaveBlock {
  const boxW = Math.max(1, rectWidth(block.box))
  const boxH = Math.max(1, rectHeight(block.box))

  const displayW = Math.min(boxW, geo.contentWidthPt) * heightScale
  const displayH = boxH * (displayW / boxW)
  const image: NewImage = {
    base64: bytesToBase64(block.data),
    mime: block.mime,
    widthPx: Math.max(1, Math.round(displayW * PT_TO_PX)),
    heightPx: Math.max(1, Math.round(displayH * PT_TO_PX)),
    align: imageAlign(block, geo, pageWidthPt),
    paraSpacing: imageParaSpacing(spacingBeforePt),
  }
  return { kind: 'image', image }
}

const EMU_PER_PT = 12700

const SQUARE_FLOAT_MAX_HEIGHT_RATIO = 0.6

function floatWrapOf(block: ImageBlock, page: IrPage): FloatPlacement['wrap'] {
  const float = block.float!

  if (float.wrap !== 'behind' && page.widthPt > page.heightPt) return 'behind'
  return float.wrap !== 'behind' &&
    Math.max(1, rectHeight(block.box)) >= page.heightPt * SQUARE_FLOAT_MAX_HEIGHT_RATIO
    ? 'behind'
    : float.wrap
}

function floatImageOf(block: ImageBlock, page: IrPage, zOrder?: number): NewImage {
  const boxW = Math.max(1, rectWidth(block.box))
  const boxH = Math.max(1, rectHeight(block.box))
  const wrap = floatWrapOf(block, page)
  return {
    base64: bytesToBase64(block.data),
    mime: block.mime,
    widthPx: Math.max(1, Math.round(boxW * PT_TO_PX)),
    heightPx: Math.max(1, Math.round(boxH * PT_TO_PX)),
    wrap,
    posOffsetEmu: {
      x: Math.round(block.box.x0 * EMU_PER_PT),
      y: Math.round((page.heightPt - block.box.y1) * EMU_PER_PT),
      relativeTo: 'page',
    },

    ...(zOrder !== undefined ? { zOrder } : {}),

    paraSpacing: { afterTwips: 0, lineTwips: TIGHT_LINE_TWIPS, lineRule: 'exact' },
  }
}

const floatImageToSave = (block: ImageBlock, page: IrPage, zOrder?: number): SaveBlock => ({
  kind: 'image',
  image: floatImageOf(block, page, zOrder),
})

function pinnedImagesToSave(images: NewImage[]): SaveBlock {
  return images.length === 1 ? { kind: 'image', image: images[0] } : { kind: 'images', images }
}

function bgRenderImageOf(render: PageRender, page: IrPage): NewImage {
  return {
    base64: bytesToBase64(render.data),
    mime: render.mime,
    widthPx: Math.max(1, Math.round(page.widthPt * PT_TO_PX)),
    heightPx: Math.max(1, Math.round(page.heightPt * PT_TO_PX)),
    wrap: 'behind',
    posOffsetEmu: { x: 0, y: 0, relativeTo: 'page' },

    paraSpacing: { afterTwips: 0, lineTwips: TIGHT_LINE_TWIPS, lineRule: 'exact' },
  }
}

const bgRenderToSave = (render: PageRender, page: IrPage): SaveBlock => ({
  kind: 'image',
  image: bgRenderImageOf(render, page),
})

function spacerParagraph(heightPt: number, pageBreakBefore: boolean): SaveBlock {
  return {
    kind: 'generated',
    block: {
      type: 'paragraph',
      runs: [],
      format: {
        ...(pageBreakBefore ? { pageBreakBefore: true } : {}),
        spaceAfter: 0,
        lineRule: 'exact',
        lineRawTwips: Math.max(TIGHT_LINE_TWIPS, Math.round(heightPt * PT_TO_TWIPS)),
      },
    },
  }
}

const pageBreakParagraph = (leadPt = 0): SaveBlock => spacerParagraph(leadPt, true)

const emptyParagraph = (spacingPt = 0): SaveBlock => spacerParagraph(spacingPt, false)

const columnBreakParagraph = (): SaveBlock => ({
  kind: 'xml',
  xml:
    `<w:p><w:pPr><w:spacing w:after="0" w:line="${TIGHT_LINE_TWIPS}" w:lineRule="exact"/></w:pPr>` +
    '<w:r><w:br w:type="column"/></w:r></w:p>',
})

const SIG_TWIPS_TOL = 100

const EQUAL_WIDTH_RATIO = 1.05

const DEFAULT_GUTTER_PT = 18

const MIN_LEAD_EMIT_PT = 2

const COLUMN_LEAD_MIN_PT = 24

interface SectionSignature {
  columns: number

  colWidths?: number[]

  spaceTwips: number

  sep?: boolean

  bidi: boolean

  pageWidthTwips: number
  pageHeightTwips: number
}

const singleColumnSig = (page: IrPage): SectionSignature => ({
  columns: 1,
  spaceTwips: 0,
  bidi: false,
  pageWidthTwips: Math.round(page.widthPt * PT_TO_TWIPS),
  pageHeightTwips: Math.round(page.heightPt * PT_TO_TWIPS),
})

const columnWidthsMemo = new WeakMap<PageSection, number[]>()
function columnWidthsPt(section: PageSection, geo: PageGeometry): number[] {
  let widths = columnWidthsMemo.get(section)
  if (widths) return widths
  const n = section.columns.length
  if (n <= 1) {
    widths = [geo.contentWidthPt]
  } else {
    const raw = section.columns.map((c) => Math.max(rectWidth(c.box), 1))
    const gutters =
      section.gutterWidthsPt.length === n - 1
        ? section.gutterWidthsPt
        : Array.from({ length: n - 1 }, () => DEFAULT_GUTTER_PT)
    const total = raw.reduce((a, b) => a + b, 0) + gutters.reduce((a, b) => a + b, 0)
    const scale = geo.contentWidthPt / Math.max(total, 1)
    widths = raw.map((w) => w * scale)
  }
  columnWidthsMemo.set(section, widths)
  return widths
}

function signatureOf(section: PageSection, geo: PageGeometry, page: IrPage): SectionSignature {
  const n = section.columns.length
  if (n <= 1) return singleColumnSig(page)

  const widths = section.columns.map((c) => Math.max(rectWidth(c.box), 1))
  const gutters =
    section.gutterWidthsPt.length === n - 1
      ? section.gutterWidthsPt
      : Array.from({ length: n - 1 }, () => DEFAULT_GUTTER_PT)
  const total = widths.reduce((a, b) => a + b, 0) + gutters.reduce((a, b) => a + b, 0)
  const scale = geo.contentWidthPt / Math.max(total, 1)
  const meanGutter = gutters.reduce((a, b) => a + b, 0) / gutters.length
  const sig: SectionSignature = {
    columns: n,
    spaceTwips: Math.max(0, Math.round(meanGutter * scale * PT_TO_TWIPS)),
    bidi: section.dir === 'rtl',
    pageWidthTwips: Math.round(page.widthPt * PT_TO_TWIPS),
    pageHeightTwips: Math.round(page.heightPt * PT_TO_TWIPS),
  }
  if (section.colSep) sig.sep = true
  if (Math.max(...widths) > EQUAL_WIDTH_RATIO * Math.min(...widths)) {
    sig.colWidths = widths.map((w) => Math.max(1, Math.round(w * scale * PT_TO_TWIPS)))
  }
  return sig
}

function sameSignature(a: SectionSignature, b: SectionSignature): boolean {
  if (a.columns !== b.columns || a.bidi !== b.bidi) return false
  if ((a.sep ?? false) !== (b.sep ?? false)) return false
  if (
    Math.abs(a.pageWidthTwips - b.pageWidthTwips) > SIG_TWIPS_TOL ||
    Math.abs(a.pageHeightTwips - b.pageHeightTwips) > SIG_TWIPS_TOL
  ) {
    return false
  }
  if (a.columns === 1) return true
  if ((a.colWidths === undefined) !== (b.colWidths === undefined)) return false
  if (Math.abs(a.spaceTwips - b.spaceTwips) > SIG_TWIPS_TOL) return false
  if (a.colWidths && b.colWidths) {
    return a.colWidths.every((w, i) => Math.abs(w - b.colWidths![i]!) <= SIG_TWIPS_TOL)
  }
  return true
}

function colsXml(sig: SectionSignature): string {
  if (sig.columns <= 1) return ''
  const sep = sig.sep ? ' w:sep="1"' : ''
  if (sig.colWidths) {
    const children = sig.colWidths
      .map((w, i) =>
        i < sig.colWidths!.length - 1
          ? `<w:col w:w="${w}" w:space="${sig.spaceTwips}"/>`
          : `<w:col w:w="${w}"/>`,
      )
      .join('')
    return `<w:cols w:num="${sig.columns}" w:space="${sig.spaceTwips}"${sep} w:equalWidth="0">${children}</w:cols>`
  }
  return `<w:cols w:num="${sig.columns}" w:space="${sig.spaceTwips}"${sep}/>`
}

function sectionBreakParagraph(
  sig: SectionSignature,
  geo: PageGeometry,
  startType: 'nextPage' | 'continuous',
  titlePg = false,
): SaveBlock {
  const s = geo.section
  const orient = sig.pageWidthTwips > sig.pageHeightTwips ? ' w:orient="landscape"' : ''
  const xml =

    `<w:p><w:pPr><w:spacing w:after="0" w:line="${TIGHT_LINE_TWIPS}" w:lineRule="exact"/><w:sectPr>` +
    (startType === 'continuous' ? '<w:type w:val="continuous"/>' : '') +
    `<w:pgSz w:w="${sig.pageWidthTwips}" w:h="${sig.pageHeightTwips}"${orient}/>` +
    `<w:pgMar w:top="${s.marginTop}" w:right="${s.marginRight}"` +
    ` w:bottom="${s.marginBottom}" w:left="${s.marginLeft}"` +
    ` w:header="${s.headerDist ?? 708}" w:footer="${s.footerDist ?? 708}" w:gutter="0"/>` +
    colsXml(sig) +
    (titlePg ? '<w:titlePg/>' : '') +
    (sig.bidi ? '<w:bidi/>' : '') +
    '</w:sectPr></w:pPr></w:p>'
  return { kind: 'xml', xml }
}

const HF_CJK_RE = /[⺀-鿿豈-﫿぀-ヿ]/

const HF_LINE_FACTOR = 1.4

interface FurnitureHfSave {
  header?: HeaderFooter
  footer?: HeaderFooter
  headerFirst?: HeaderFooter
  footerFirst?: HeaderFooter
  titlePg?: boolean
}

function hfParagraph(s: FurnitureHf, geo: PageGeometry, pageWidthPt: number): HfParagraph {
  const run: Run = { text: s.text }
  const half = Math.round(s.fontSizePt * 2)
  if (half > 0) run.sizeHalfPoints = half
  if (s.bold) run.bold = true
  if (s.italic) run.italic = true
  if (s.color && s.color !== '000000') run.color = s.color
  if (s.fontFamily) {
    if (HF_CJK_RE.test(s.text)) run.font = s.fontFamily
    else run.fontAscii = s.fontFamily
  }

  const para: HfParagraph = {
    runs: [run],
    spaceAfter: 0,
    lineRule: 'exact',
    lineRawTwips: Math.max(TIGHT_LINE_TWIPS, Math.round(s.fontSizePt * LINE_LEADING * PT_TO_TWIPS)),
  }
  const center = (s.x0 + s.x1) / 2
  if (Math.abs(center - pageWidthPt / 2) <= pageWidthPt * 0.06) para.align = 'center'
  else if (s.x1 >= pageWidthPt - geo.marginRightPt - 8) para.align = 'right'
  else {
    const indent = Math.round((s.x0 - geo.marginLeftPt) * PT_TO_TWIPS)
    if (indent > 20) para.indentLeft = indent
  }
  return para
}

function furnitureHfToSave(slots: readonly FurnitureHf[], geo: PageGeometry): FurnitureHfSave {
  const pageWidthPt = geo.section.pageWidth / PT_TO_TWIPS
  const bandOf = (band: 'top' | 'bottom') =>
    slots
      .filter((s) => s.band === band)
      .sort((a, b) => (band === 'top' ? a.edgeDistPt - b.edgeDistPt : b.edgeDistPt - a.edgeDistPt))
  const hfOf = (band: readonly FurnitureHf[]): HeaderFooter | undefined =>
    band.length > 0
      ? {
          text: band.map((s) => s.text).join('\n'),
          paras: band.map((s) => hfParagraph(s, geo, pageWidthPt)),
        }
      : undefined
  const tops = bandOf('top')
  const bottoms = bandOf('bottom')
  const out: FurnitureHfSave = {}
  const header = hfOf(tops)
  const footer = hfOf(bottoms)

  const bandHeightTwips = (band: readonly FurnitureHf[]) =>
    band.reduce((t, s) => t + Math.ceil(s.fontSizePt * HF_LINE_FACTOR * PT_TO_TWIPS), 0)
  if (header) {
    out.header = header

    const distPt = Math.min(...tops.map((s) => Math.max(0, s.edgeDistPt - s.fontSizePt)))
    const capTwips = Math.max(0, geo.section.marginTop - bandHeightTwips(tops))
    geo.section.headerDist = Math.min(Math.round(distPt * PT_TO_TWIPS), capTwips)
  }
  if (footer) {
    out.footer = footer
    const distPt = Math.min(...bottoms.map((s) => Math.max(0, s.edgeDistPt - s.fontSizePt)))
    const capTwips = Math.max(0, geo.section.marginBottom - bandHeightTwips(bottoms))
    geo.section.footerDist = Math.min(Math.round(distPt * PT_TO_TWIPS), capTwips)
  }

  if (slots.some((s) => !s.coversFirstPage)) {
    out.titlePg = true
    const firstTops = tops.filter((s) => s.coversFirstPage)
    const firstBottoms = bottoms.filter((s) => s.coversFirstPage)
    const headerFirst = hfOf(firstTops)
    const footerFirst = hfOf(firstBottoms)
    if (headerFirst) out.headerFirst = headerFirst
    if (footerFirst) out.footerFirst = footerFirst
  }
  return out
}

const isFloatImage = (b: PageBlock): b is ImageBlock => b.kind === 'image' && b.float !== undefined

const FRAME_WRAP_PAD_RATIO = 0.04
const FRAME_WRAP_PAD_MIN_PT = 4

function canvasTextToSave(block: TextBlock, page: IrPage): SaveBlock {
  const format = blockFormat(block)
  const widthPt = Math.max(1, rectWidth(block.box))
  const padPt = Math.max(FRAME_WRAP_PAD_MIN_PT, widthPt * FRAME_WRAP_PAD_RATIO)
  let xPt = block.box.x0
  if (block.align === 'center') xPt -= padPt / 2
  else if (block.align === 'right') xPt -= padPt
  format.frame = {
    wTwips: Math.round((widthPt + padPt) * PT_TO_TWIPS),
    xTwips: Math.round(xPt * PT_TO_TWIPS),
    yTwips: Math.round((page.heightPt - block.box.y1) * PT_TO_TWIPS),
  }

  if (block.border) {
    const b = block.border
    format.borders = b.side === 'top' ? 't' : b.side === 'left' ? 'l' : 'b'
    format.borderStyle = {
      color: b.color,
      szEighths: Math.max(2, Math.round(b.widthPt * 8)),
      spacePt: b.spacePt,
    }
    if (block.lines.length === 0) format.lineRawTwips = TIGHT_LINE_TWIPS
  }
  const runs = paragraphRuns(block)

  if (block.list?.marker !== undefined && runs.length > 0) {
    const first = runs[0]!
    runs.unshift({ ...first, text: `${block.list.marker.trimEnd()} ` })
  }
  const generated: GeneratedBlock = { type: 'paragraph', runs }
  generated.format = format
  return { kind: 'generated', block: generated }
}

const CARD_CORNER_RADIUS_PT = 6

const CARD_Z_BASE = 2000

const CARD_DOCPR_BASE = 7000

const cardOf = (block: PageBlock, page: IrPage): CardRegion | undefined =>
  block.kind === 'text' && block.cardId !== undefined && !page.canvas
    ? page.cards?.[block.cardId]
    : undefined

const cardSpacingBeforePt = (first: TextBlock, card: CardRegion): number =>
  Math.max(0, (first.spacingBeforePt ?? 0) - Math.max(0, card.box.y1 - first.box.y1))

function cardToSave(
  card: CardRegion,
  cardId: number,
  members: TextBlock[],
  pageBreakBefore: boolean,
  spacingBeforePt: number,
  heightScale: number,
  page: IrPage,
): SaveBlock {
  const textUnion = rectUnionAll(members.map((m) => m.box))
  const insLPt = Math.max(0, textUnion.x0 - card.box.x0)
  const insTPt = Math.max(0, card.box.y1 - textUnion.y1) * heightScale

  const wrapPadPt = Math.max(FRAME_WRAP_PAD_MIN_PT, rectWidth(card.box) * FRAME_WRAP_PAD_RATIO)
  const insRPt = Math.max(0, card.box.x1 - textUnion.x1 - wrapPadPt)
  const insBPt = Math.max(0, textUnion.y0 - card.box.y0) * heightScale
  const contentLeftPt = card.box.x0 + insLPt
  const paragraphs: TextboxContentParagraph[] = members.map((m, i) => {
    const format = blockFormat(m, heightScale)

    if (i > 0 && (m.spacingBeforePt ?? 0) > 0) {
      format.spaceBefore = Math.round((m.spacingBeforePt ?? 0) * heightScale * PT_TO_TWIPS)
    }
    const indentPt = m.box.x0 - contentLeftPt
    if (
      (format.align === undefined || format.align === 'left') &&
      m.dir !== 'rtl' &&
      indentPt >= 1
    ) {
      format.indentLeft = Math.round(indentPt * PT_TO_TWIPS)
    }
    const runs = paragraphRuns(m)

    if (m.list?.marker !== undefined && runs.length > 0) {
      runs.unshift({ ...runs[0]!, text: `${m.list.marker.trimEnd()} ` })
    }
    return { runs, format }
  })

  return {
    kind: 'xml',
    xml: buildAnchoredTextboxParagraphXml({
      anchor: 'page',
      wrap: 'topAndBottom',
      xEmu: Math.round(card.box.x0 * EMU_PER_PT),
      yEmu: Math.round((page.heightPt - card.box.y1) * EMU_PER_PT),
      widthEmu: Math.round(rectWidth(card.box) * EMU_PER_PT),
      heightEmu: Math.round(rectHeight(card.box) * heightScale * EMU_PER_PT),
      fillHex: card.color,
      insetsEmu: {
        l: Math.round(insLPt * EMU_PER_PT),
        t: Math.round(insTPt * EMU_PER_PT),
        r: Math.round(insRPt * EMU_PER_PT),
        b: Math.round(insBPt * EMU_PER_PT),
      },
      ...(card.rounded
        ? {
            cornerRadiusEmu: Math.round(
              Math.min(CARD_CORNER_RADIUS_PT, rectHeight(card.box) / 4) * EMU_PER_PT,
            ),
          }
        : {}),
      zOrder: CARD_Z_BASE + cardId,
      id: CARD_DOCPR_BASE + page.index * 8 + cardId,
      paragraphs,
      holderLineTwips: TIGHT_LINE_TWIPS,
      ...(spacingBeforePt > 0
        ? { holderSpacingBeforeTwips: Math.round(spacingBeforePt * PT_TO_TWIPS) }
        : {}),
      ...(pageBreakBefore ? { holderPageBreakBefore: true } : {}),
    }),
  }
}

const WRAP_RISK_LINE_FILL = 0.85

function wrapsAtRisk(b: TextBlock, colWidthPt: number): boolean {
  if (maxFontSizePt(b) < WRAP_RISK_FONT_PT) return false
  const widest = Math.max(...b.lines.map((l) => l.box.x1 - l.box.x0), 0)
  return widest >= WRAP_RISK_LINE_FILL * Math.max(colWidthPt, 1)
}

const BODY_WRAP_RISK_EDGE_TOL = 0.015

const BODY_WRAP_RISK_MIN_FILL = 0.5

const BODY_WRAP_RISK_CAP_PT = 40

const SURPLUS_SKIP_SLACK_PT = 96
const CJK_RE = /[\u2E80-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF\u3000-\u303F]/u

function lineWrapBrittle(l: Line): boolean {
  const text = l.spans.map((s) => s.text).join('')
  let cjk = 0
  for (const ch of text) if (CJK_RE.test(ch)) cjk++
  const glyphs = [...text].filter((c) => c.trim() !== '').length
  return glyphs > 0 && cjk / glyphs >= 0.5
}
function bodyWrapsAtRisk(b: TextBlock, geo: PageGeometry): boolean {
  if (maxFontSizePt(b) >= WRAP_RISK_FONT_PT) return false

  if (b.lines.length > 3) return false
  const rightEdge = geo.marginLeftPt + geo.contentWidthPt
  const tol = BODY_WRAP_RISK_EDGE_TOL * geo.contentWidthPt
  return b.lines.some(
    (l) =>
      rightEdge - l.box.x1 <= tol &&
      l.box.x1 - l.box.x0 >= BODY_WRAP_RISK_MIN_FILL * geo.contentWidthPt &&
      lineWrapBrittle(l),
  )
}

const MICRO_SECTION_MAX_PT = 48
const MICRO_SECTION_CHROME_PT = 16
const MICRO_SECTION_CHROME_CAP_PT = 48
function isMicroSection(s: PageSection, geo: PageGeometry): boolean {
  if (s.columns.length !== 2) return false
  return s.columns.every((c) => {
    let h = 0
    for (const b of c.blocks) if (!isFloatImage(b)) h += flowBlockHeightPt(b, geo)
    return h <= MICRO_SECTION_MAX_PT
  })
}

function flowBlockHeightPt(block: PageBlock, geo: PageGeometry, heightScale = 1): number {
  if (block.kind === 'text') {

    const lineTwips =
      block.border && block.lines.length === 0
        ? TIGHT_LINE_TWIPS
        : (blockFormat(block, heightScale).lineRawTwips ?? MIN_LINE_TWIPS)

    const ownLines = Math.min(block.lines.length, block.stitchedFromLine ?? Infinity)
    return (Math.max(1, ownLines) * lineTwips) / PT_TO_TWIPS
  }
  if (block.kind === 'table') {
    return tableRowHeightsPt(block).reduce((sum: number, h) => sum + (h ?? 0), 0) * heightScale
  }
  const boxW = Math.max(1, rectWidth(block.box))
  const displayW = Math.min(boxW, geo.contentWidthPt) * heightScale
  return Math.max(1, rectHeight(block.box)) * (displayW / boxW)
}

const SURPLUS_FONT_MAX_PT = 14

const FULL_PAGE_TABLE_RATIO = 0.93

const FULL_PAGE_TABLE_SHAVE_PT = 12
function lineSurplusPt(block: PageBlock): number {
  if (block.kind !== 'text' || block.lines.length === 0) return 0
  if (maxFontSizePt(block) > SURPLUS_FONT_MAX_PT) return 0
  const lineTwips = blockFormat(block).lineRawTwips ?? MIN_LINE_TWIPS

  const ownLines = Math.min(block.lines.length, block.stitchedFromLine ?? Infinity)
  return Math.max(0, (lineTwips * ownLines) / PT_TO_TWIPS - rectHeight(block.box))
}

const sectionsFromBlocks = (blocks: PageBlock[]): PageSection[] =>
  blocks.length === 0
    ? []
    : [
        {
          box: rectUnionAll(blocks.map((b) => b.box)),
          columns: [{ box: rectUnionAll(blocks.map((b) => b.box)), blocks }],
          gutterWidthsPt: [],
          dir: 'ltr',
        },
      ]

function internalLinkTargets(pages: readonly IrPage[]): Set<number> {
  const targets = new Set<number>()
  const visit = (block: PageBlock): void => {
    if (block.kind === 'table') {
      for (const row of block.rows) for (const cell of row) cell.blocks.forEach(visit)
      return
    }
    if (block.kind !== 'text') return
    for (const line of block.lines) {
      for (const span of line.spans) {
        const m = span.href !== undefined ? /^#_pdfpage(\d+)$/.exec(span.href) : null
        if (m) targets.add(Number(m[1]) - 1)
      }
    }
  }
  for (const page of pages) page.blocks.forEach(visit)
  return targets
}

export function pagesToSaveBlocks(
  pages: IrPage[],
  furnitureHf: readonly FurnitureHf[] = [],
): {
  blocks: SaveBlock[]
  section: SectionSettings

  sectionStartType?: 'nextPage' | 'continuous'

  numbering?: SaveOptions['numbering']

  footnotes?: NoteInfo[]

  hf?: FurnitureHfSave
} {
  const geo = computeGeometry(pages)

  const hf = furnitureHf.length > 0 ? furnitureHfToSave(furnitureHf, geo) : undefined

  let titlePgPending = hf?.titlePg === true
  const numbering = new ListNumbering()
  const blocks: SaveBlock[] = []

  let lastWasTable = false
  let needBreak: boolean

  let curSig: SectionSignature | null = null
  let curStart: 'nextPage' | 'continuous' = 'nextPage'
  let sectionBreaks = 0

  let forceClose = false

  const linkTargets = internalLinkTargets(pages)
  const pageRanges: { index: number; start: number; end: number }[] = []
  const curRange = (): { index: number; start: number; end: number } | undefined =>
    pageRanges[pageRanges.length - 1]

  const openSection = (sig: SectionSignature, atPageStart: boolean): void => {
    if (curSig === null) {
      curSig = sig
      forceClose = false
      return
    }

    if (!forceClose && sameSignature(curSig, sig) && !(atPageStart && sig.columns > 1)) return
    forceClose = false

    if (!atPageStart) {
      sig.pageWidthTwips = curSig.pageWidthTwips
      sig.pageHeightTwips = curSig.pageHeightTwips
    }
    blocks.push(sectionBreakParagraph(curSig, geo, curStart, titlePgPending))

    if (atPageStart) {
      const cur = curRange()
      const prev = pageRanges[pageRanges.length - 2]
      if (prev) prev.end = blocks.length
      if (cur) cur.start = blocks.length
    }
    titlePgPending = false
    sectionBreaks++
    lastWasTable = false
    curStart = atPageStart ? 'nextPage' : 'continuous'
    if (atPageStart) needBreak = false
    curSig = sig
  }

  for (const page of pages) {

    needBreak = page.index > 0 && page.flowsFromPrev !== true
    const pageStartBlockCount = blocks.length
    const prevRange = curRange()
    if (prevRange) prevRange.end = blocks.length
    pageRanges.push({ index: page.index, start: blocks.length, end: blocks.length })

    if ((page.scanned || page.degraded) && page.render) {
      openSection(singleColumnSig(page), needBreak)
      if (needBreak || lastWasTable)
        blocks.push(needBreak ? pageBreakParagraph() : emptyParagraph())
      lastWasTable = false

      blocks.push(bgRenderToSave(page.render, page))
      continue
    }

    if (page.canvas) {
      forceClose = true
      openSection(singleColumnSig(page), needBreak)
      const pinned = [
        ...(page.bgPanels ?? []),
        ...(page.decorImages ?? []),
        ...page.blocks.filter(isFloatImage),
      ]
        .map((block, order) => ({ block, order }))
        .sort((a, b) => (a.block.z ?? 0) - (b.block.z ?? 0) || a.order - b.order)
      const pins = [
        ...(page.bgRender ? [bgRenderImageOf(page.bgRender, page)] : []),
        ...pinned.map(({ block: pin }, rank) => floatImageOf(pin, page, rank + 1)),
      ]
      if (pins.length > 0) {
        if (needBreak) blocks.push(pageBreakParagraph())
        blocks.push(pinnedImagesToSave(pins))
        lastWasTable = false
        needBreak = false
      }
      for (const block of page.blocks) {

        if (block.kind === 'image' && block.float !== undefined) continue
        if (block.kind === 'text') {
          if (block.lines.length === 0 && !block.border) continue
          if (needBreak) blocks.push(pageBreakParagraph())
          blocks.push(canvasTextToSave(block, page))
          lastWasTable = false
        } else if (block.kind === 'table') {
          if (needBreak) blocks.push(pageBreakParagraph())
          else if (lastWasTable) blocks.push(emptyParagraph())
          blocks.push(
            tableToSave(block, 1, 0, 0, {
              xTwips: Math.round(block.box.x0 * PT_TO_TWIPS),
              yTwips: Math.round((page.heightPt - block.box.y1) * PT_TO_TWIPS),
            }),
          )
          lastWasTable = true
        } else {

          if (needBreak) blocks.push(pageBreakParagraph())
          blocks.push(
            floatImageToSave(
              { ...block, float: { wrap: 'behind', xOffsetPt: block.box.x0 } },
              page,
            ),
          )
          lastWasTable = false
        }
        needBreak = false
      }
      if (needBreak) {
        blocks.push(pageBreakParagraph())
        lastWasTable = false
      }

      forceClose = true
      continue
    }

    const sections = page.sections?.length ? page.sections : sectionsFromBlocks(page.blocks)

    let leadPt = 0
    const firstFlow = sections[0]?.columns[0]?.blocks.find((b) => !isFloatImage(b))

    if (firstFlow && page.flowsFromPrev !== true) {
      leadPt = Math.max(0, page.heightPt - geo.marginTopPt - firstFlow.box.y1)
      if (leadPt < MIN_LEAD_EMIT_PT) leadPt = 0
    }

    const footnoteAreaPt = (page.footnotes ?? []).reduce(
      (sum, f) => sum + f.blocks.reduce((t, b) => t + rectHeight(b.box), 0),
      0,
    )
    const usablePt = Math.max(
      0,
      page.heightPt -
        geo.marginTopPt -
        geo.marginBottomPt -
        BUDGET_SLACK_PT -
        (footnoteAreaPt > 0 ? footnoteAreaPt + FOOTNOTE_SEPARATOR_PT : 0),
    )

    let heightsPt = 0
    let wantTotalPt = 0

    const pinCount =
      (page.bgRender ? 1 : 0) +

      (page.bgPanels?.filter((p) => p.cardId === undefined).length ?? 0) +
      sections.reduce(
        (n, s) => n + s.columns.reduce((m, c) => m + c.blocks.filter(isFloatImage).length, 0),
        0,
      )

    heightsPt += (pinCount > 0 ? 1 : 0) * (TIGHT_LINE_TWIPS / PT_TO_TWIPS)

    let wrapRiskPt = 0

    let bodyWrapRiskPt = 0
    const prePassCards = new Set<number>()

    let cardPadPt = 0
    for (const s of sections) {
      let tallest = 0

      let tallestWithWant = 0
      for (const c of s.columns) {
        let col = 0
        let colWant = 0
        for (const b of c.blocks) {
          if (isFloatImage(b)) continue

          const card = cardOf(b, page)
          if (card !== undefined) {
            const tb = b as TextBlock
            if (!prePassCards.has(tb.cardId!)) {
              prePassCards.add(tb.cardId!)
              col += rectHeight(card.box)
              colWant += Math.max(0, cardSpacingBeforePt(tb, card) - cardPadPt)
              const members = page.blocks.filter(
                (x): x is TextBlock => x.kind === 'text' && x.cardId === tb.cardId,
              )
              cardPadPt = Math.max(0, Math.min(...members.map((m) => m.box.y0)) - card.box.y0)
            }
            continue
          }
          const h = flowBlockHeightPt(b, geo)
          col += h
          colWant += Math.max(0, (b.spacingBeforePt ?? 0) - cardPadPt)
          cardPadPt = 0
          if (b.kind === 'text' && b.lines.length >= 2 && wrapsAtRisk(b, rectWidth(c.box))) {
            wrapRiskPt += h / b.lines.length
          } else if (
            b.kind === 'text' &&
            b.lines.length >= 2 &&
            s.columns.length === 1 &&
            bodyWrapsAtRisk(b, geo)
          ) {
            bodyWrapRiskPt += h / Math.max(1, b.lines.length)
          }
        }
        tallest = Math.max(tallest, col)
        tallestWithWant = Math.max(tallestWithWant, col + colWant)
      }
      heightsPt += tallest
      wantTotalPt += Math.max(0, tallestWithWant - tallest)
    }
    heightsPt += wrapRiskPt
    bodyWrapRiskPt = Math.min(bodyWrapRiskPt, BODY_WRAP_RISK_CAP_PT)

    const pageHasTable = sections.some((s) =>
      s.columns.some((c) => c.blocks.some((b) => b.kind === 'table')),
    )
    const microSections = pageHasTable ? 0 : sections.filter((s) => isMicroSection(s, geo)).length
    const sectionChromePt =
      microSections >= 2
        ? Math.min(microSections * MICRO_SECTION_CHROME_PT, MICRO_SECTION_CHROME_CAP_PT)
        : 0

    const heightScale =
      heightsPt > usablePt
        ? Math.max((usablePt - COMPRESS_SAFETY_PT) / heightsPt, MIN_HEIGHT_SCALE)
        : 1
    if (process.env['PDF2DOCX_DEBUG_BUDGET'] !== undefined) {
      console.error(
        `[budget] page ${page.index + 1} heights=${heightsPt.toFixed(1)} usable=${usablePt.toFixed(1)} ` +
          `want=${wantTotalPt.toFixed(1)} lead=${leadPt.toFixed(1)} scale=${heightScale.toFixed(3)} ` +
          `marginT=${geo.marginTopPt.toFixed(1)} marginB=${geo.marginBottomPt.toFixed(1)}`,
      )
    }
    const scaledHeightsPt = heightsPt * heightScale

    const spacingBudgetPt = usablePt

    let leadFundPt = Math.min(leadPt, Math.max(0, spacingBudgetPt - scaledHeightsPt))

    if (
      wantTotalPt <= 0 ||
      spacingBudgetPt - scaledHeightsPt - sectionChromePt - leadFundPt >= wantTotalPt
    ) {
      bodyWrapRiskPt = 0
    }
    const spacingScale =
      wantTotalPt > 0
        ? Math.max(
            0,
            Math.min(
              1,
              (spacingBudgetPt - scaledHeightsPt - bodyWrapRiskPt - sectionChromePt - leadFundPt) /
                wantTotalPt,
            ),
          )
        : 1

    const pageSurplusPt = sections.reduce(
      (sum, s) =>
        s.columns.length === 1
          ? sum +
            s.columns[0]!.blocks.reduce((t, b) => t + (b.kind === 'text' ? lineSurplusPt(b) : 0), 0)
          : sum,
      0,
    )
    const paySurplus =
      spacingBudgetPt -
        scaledHeightsPt -
        bodyWrapRiskPt -
        sectionChromePt -
        leadFundPt -
        wantTotalPt <
      pageSurplusPt + SURPLUS_SKIP_SLACK_PT
    let pageConsumedPt = 0

    if (sections.length === 0 && page.bgRender) {
      openSection(singleColumnSig(page), needBreak)
      if (needBreak) blocks.push(pageBreakParagraph())
      blocks.push(bgRenderToSave(page.bgRender, page))
      lastWasTable = false
      needBreak = false
    }

    const pageFloats = sections.flatMap((s) =>
      s.columns.flatMap((c) => c.blocks.filter(isFloatImage)),
    )

    const fitPassCards = new Set<number>()
    const columnsFit = sections.every((s) =>
      s.columns.every((c) => {
        let colPt = 0
        for (const b of c.blocks) {
          if (isFloatImage(b)) continue
          const card = cardOf(b, page)
          if (card !== undefined) {
            const tb = b as TextBlock
            if (!fitPassCards.has(tb.cardId!)) {
              fitPassCards.add(tb.cardId!)
              colPt +=
                rectHeight(card.box) * heightScale + cardSpacingBeforePt(tb, card) * spacingScale
            }
            continue
          }
          const h = flowBlockHeightPt(b, geo, heightScale)
          colPt += h + (b.spacingBeforePt ?? 0) * spacingScale
          if (b.kind === 'text' && b.lines.length >= 1 && wrapsAtRisk(b, rectWidth(c.box))) {
            colPt += h / b.lines.length
          }
        }

        return colPt <= usablePt + BUDGET_SLACK_PT / 2 - COMPRESS_SAFETY_PT
      }),
    )
    const pinColumnSplits = columnsFit && pageFloats.every((f) => floatWrapOf(f, page) === 'behind')

    const emittedCards = new Set<number>()
    let cardPadEmitPt = 0
    for (const [si, section] of sections.entries()) {
      openSection(signatureOf(section, geo, page), si === 0 && needBreak)
      if (si === 0) {

        const pinned = [
          ...(page.bgPanels ?? []).filter((p) => p.cardId === undefined),
          ...pageFloats,
        ]
          .map((block, order) => ({ block, order }))
          .sort((a, b) => (a.block.z ?? 0) - (b.block.z ?? 0) || a.order - b.order)
        const pins = [
          ...(page.bgRender ? [bgRenderImageOf(page.bgRender, page)] : []),
          ...pinned.map(({ block: pin }, rank) => floatImageOf(pin, page, rank + 1)),
        ]
        if (pins.length > 0) {
          if (needBreak) blocks.push(pageBreakParagraph())
          blocks.push(pinnedImagesToSave(pins))
          lastWasTable = false
          needBreak = false
        }
      }
      let sectionTallestPt = 0
      for (const [ci, column] of section.columns.entries()) {
        if (ci > 0 && pinColumnSplits) {
          if (needBreak) {
            blocks.push(pageBreakParagraph())
            needBreak = false
          }
          blocks.push(columnBreakParagraph())
          lastWasTable = false
        }
        let colConsumedPt = 0
        let atColumnTop = ci > 0 && pinColumnSplits
        for (const block of column.blocks) {
          if (isFloatImage(block)) continue

          const card = cardOf(block, page)
          if (card !== undefined) {
            const tb = block as TextBlock
            if (emittedCards.has(tb.cardId!)) continue
            emittedCards.add(tb.cardId!)
            const members = page.blocks.filter(
              (x): x is TextBlock => x.kind === 'text' && x.cardId === tb.cardId,
            )
            const cardHeightPt = rectHeight(card.box) * heightScale
            const sectionLeadC = section.box.y1 - card.box.y1
            const columnLeadC =
              atColumnTop && sectionLeadC >= COLUMN_LEAD_MIN_PT ? sectionLeadC * heightScale : 0
            atColumnTop = false
            const measuredC = Math.max(0, cardSpacingBeforePt(tb, card) - cardPadEmitPt)
            const wantC = measuredC * spacingScale + leadFundPt + columnLeadC
            const spacingC = Math.max(
              0,
              Math.min(wantC, spacingBudgetPt - pageConsumedPt - colConsumedPt - cardHeightPt),
            )
            blocks.push(
              cardToSave(card, tb.cardId!, members, needBreak, spacingC, heightScale, page),
            )
            cardPadEmitPt = Math.max(0, Math.min(...members.map((m) => m.box.y0)) - card.box.y0)
            lastWasTable = false
            needBreak = false
            leadFundPt = 0
            colConsumedPt += spacingC + cardHeightPt
            continue
          }
          const heightPt = flowBlockHeightPt(block, geo, heightScale)

          const sectionLead = section.box.y1 - block.box.y1
          const columnLeadPt =
            atColumnTop && sectionLead >= COLUMN_LEAD_MIN_PT ? sectionLead * heightScale : 0
          atColumnTop = false

          const measuredPt = Math.max(0, (block.spacingBeforePt ?? 0) - cardPadEmitPt)
          cardPadEmitPt = 0
          const surplusPt = paySurplus && section.columns.length === 1 ? lineSurplusPt(block) : 0
          const wantPt =
            Math.min(measuredPt * spacingScale, Math.max(0, measuredPt - surplusPt)) +
            leadFundPt +
            columnLeadPt
          const spacingPt = Math.max(
            0,
            Math.min(wantPt, spacingBudgetPt - pageConsumedPt - colConsumedPt - heightPt),
          )

          const colBasePt = section.columns.length > 1 && ci > 0 ? column.box.x0 : geo.marginLeftPt
          if (block.kind === 'text') {
            const leader = leaderStyleOf(block)

            if (!block.tocEntry && leader === null) {

              preflightFitBlock(
                block,
                columnWidthsPt(section, geo)[ci] ?? geo.contentWidthPt,
                undefined,
                {
                  strict: block.lines.some((l) => l.hardBreakBefore),
                },
              )
            }
            blocks.push(
              block.tocEntry
                ? tocToSave(
                    block,
                    colBasePt,
                    columnWidthsPt(section, geo)[ci] ?? geo.contentWidthPt,
                    needBreak,
                    spacingPt,
                    heightScale,
                  )
                : leader !== null
                  ? leaderToSave(block, leader, colBasePt, needBreak, spacingPt, heightScale)
                  : textBlockToSave(
                      block,
                      needBreak,
                      spacingPt,
                      page.index,
                      numbering,
                      heightScale,
                    ),
            )
            lastWasTable = false
          } else if (block.kind === 'table') {

            if (needBreak) blocks.push(pageBreakParagraph(spacingPt))
            else if (lastWasTable || spacingPt >= MIN_LEAD_EMIT_PT) {
              blocks.push(emptyParagraph(spacingPt))
            }
            const tableW = block.colWidthsPt.reduce((a, b) => a + b, 0)
            const tableIndentPt = Math.min(
              Math.max(0, block.box.x0 - colBasePt),
              Math.max(0, geo.contentWidthPt - tableW),
            )

            const tableShavePt =
              heightPt >= FULL_PAGE_TABLE_RATIO * usablePt ? FULL_PAGE_TABLE_SHAVE_PT : 0
            blocks.push(tableToSave(block, heightScale, tableIndentPt, tableShavePt))
            lastWasTable = true
          } else {
            let imageSpacingPt = spacingPt
            if (needBreak) {
              blocks.push(pageBreakParagraph(imageSpacingPt))
              imageSpacingPt = 0
            }
            blocks.push(imageToSave(block, geo, page.widthPt, imageSpacingPt, heightScale))
            lastWasTable = false
          }
          needBreak = false
          leadFundPt = 0
          colConsumedPt += spacingPt + heightPt
        }
        sectionTallestPt = Math.max(sectionTallestPt, colConsumedPt)
      }
      pageConsumedPt += sectionTallestPt
    }

    if (needBreak) {
      blocks.push(pageBreakParagraph())
      lastWasTable = false
    } else if (blocks.length === pageStartBlockCount) {

      openSection(singleColumnSig(page), false)
      blocks.push(emptyParagraph())
    }
  }
  const lastRange = curRange()
  if (lastRange) lastRange.end = blocks.length
  if (lastWasTable) blocks.push(emptyParagraph())

  for (const { index, start, end } of [...pageRanges].reverse()) {
    if (!linkTargets.has(index)) continue
    const name = pageAnchorName(index)
    const first = blocks.slice(start, end).find((b) => b.kind === 'generated')
    if (first?.kind === 'generated') {
      ;(first.block.hiddenBookmarks ??= []).push(name)
    } else {
      const holder = emptyParagraph()
      if (holder.kind === 'generated') holder.block.hiddenBookmarks = [name]
      blocks.splice(start, 0, holder)
    }
  }

  const finalSig: SectionSignature =
    curSig ?? singleColumnSig(pages[0] ?? ({ widthPt: 612, heightPt: 792 } as IrPage))
  const section: SectionSettings = {
    ...geo.section,
    pageWidth: finalSig.pageWidthTwips,
    pageHeight: finalSig.pageHeightTwips,
    orientation: finalSig.pageWidthTwips > finalSig.pageHeightTwips ? 'landscape' : 'portrait',
  }
  if (finalSig.columns > 1) {
    section.columns = finalSig.columns
    section.colSpace = finalSig.spaceTwips
    if (finalSig.colWidths) section.colWidths = finalSig.colWidths
    if (finalSig.bidi) section.bidi = true
  }

  const noteRunOf = (r: Run): NoteRun => ({
    text: r.text,
    ...(r.bold ? { bold: true } : {}),
    ...(r.italic ? { italic: true } : {}),
    ...(r.underline ? { underline: true } : {}),
    ...(r.strike ? { strike: true } : {}),
    ...(r.color ? { color: r.color } : {}),
    ...(r.sizeHalfPoints ? { sizeHalfPoints: r.sizeHalfPoints } : {}),
    ...(r.fontAscii ? { fontAscii: r.fontAscii } : {}),
    ...(r.font ? { font: r.font } : {}),
  })
  const footnotes: NoteInfo[] = pages.flatMap((page) =>
    (page.footnotes ?? []).map((f) => ({
      id: f.id,
      text: f.blocks
        .map((b) =>
          paragraphRuns(b)
            .map((r) => r.text)
            .join(''),
        )
        .join('\n'),
      richParas: f.blocks.map((b) =>
        paragraphRuns(b)
          .filter((r) => !r.noteRef && r.text !== '')
          .map(noteRunOf),
      ),
    })),
  )

  const numberingOptions = numbering.toSaveOptions()

  const hfOut = hf ? { ...hf, titlePg: titlePgPending ? true : undefined } : undefined
  return {
    blocks,
    section,
    ...(hfOut !== undefined ? { hf: hfOut } : {}),
    ...(sectionBreaks > 0 ? { sectionStartType: curStart } : {}),
    ...(numberingOptions !== undefined ? { numbering: numberingOptions } : {}),
    ...(footnotes.length > 0 ? { footnotes } : {}),
  }
}

const BG_CLUSTER_TOL = 18

function maxChannelDist(a: string, b: string): number {
  let d = 0
  for (let i = 0; i < 6; i += 2) {
    d = Math.max(d, Math.abs(parseInt(a.slice(i, i + 2), 16) - parseInt(b.slice(i, i + 2), 16)))
  }
  return d
}

function dominantBgColor(pages: IrPage[]): string | undefined {
  const flowPages = pages.filter((p) => !p.scanned && !p.degraded)
  if (flowPages.length === 0) return undefined
  const votes = new Map<string, number>()
  for (const p of flowPages) {
    if (p.bgColor) votes.set(p.bgColor, (votes.get(p.bgColor) ?? 0) + 1)
  }
  let best: string | undefined
  let bestCluster = 0
  for (const [color, n] of votes) {
    let cluster = 0
    for (const [other, on] of votes) {
      if (maxChannelDist(color, other) <= BG_CLUSTER_TOL) cluster += on
    }
    const moreVotes = best === undefined || (votes.get(best) ?? 0) < n
    if (cluster > bestCluster || (cluster === bestCluster && moreVotes)) {
      best = color
      bestCluster = cluster
    }
  }
  return bestCluster * 2 >= flowPages.length ? best : undefined
}

export interface RebuildOptions {

  furnitureHf?: readonly FurnitureHf[]
}

export async function rebuildDocx(pages: IrPage[], opts: RebuildOptions = {}): Promise<Uint8Array> {

  for (const page of pages) {
    if (!(page.scanned || page.degraded) || !page.render) continue
    const s = Math.min(1, WORD_MAX_PAGE_PT / page.widthPt, WORD_MAX_PAGE_PT / page.heightPt)
    if (s < 1) {
      page.widthPt *= s
      page.heightPt *= s
    }
  }

  applyOutputFontSubstitutions(pages, opts.furnitureHf ?? [])
  const { blocks, section, sectionStartType, numbering, footnotes, hf } = pagesToSaveBlocks(
    pages,
    opts.furnitureHf ?? [],
  )
  const parsed = await parseDocx(await buildBlankDocx())
  const pageColor = dominantBgColor(pages)
  return saveDocx(parsed, blocks, {
    section,
    ...(sectionStartType !== undefined ? { sectionStartType } : {}),
    ...(numbering !== undefined ? { numbering } : {}),
    ...(footnotes !== undefined ? { footnotes } : {}),
    ...(pageColor !== undefined ? { pageColor } : {}),
    ...(hf?.header !== undefined ? { header: hf.header } : {}),
    ...(hf?.footer !== undefined ? { footer: hf.footer } : {}),
    ...(hf?.headerFirst !== undefined ? { headerFirst: hf.headerFirst } : {}),
    ...(hf?.footerFirst !== undefined ? { footerFirst: hf.footerFirst } : {}),
    ...(hf?.titlePg === true ? { titlePg: true } : {}),
    ...(hf !== undefined ? { hfAllSections: true } : {}),
  })
}
