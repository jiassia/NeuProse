import {
  applySectionSettings,
  buildBlankDocx,
  generateParagraphXml,
  inlinePictureDrawingXml,
  keepsHangulKanaSingle,
  NEW_PICTURE_TOKEN_PREFIX,
  parseDocx,
  saveDocx,
  type GeneratedBlock,
  type NewImage,
  type Run,
  type SaveBlock,
  type SectionSettings,
} from '../../docx-engine/src/index'
import JSZip from 'jszip'
import { bmpToPng } from './bmp'
import { addFontTable } from './fonts'
import { addHeaderFooter, type HeaderFooterParts } from './headerfooter'
import { HeadingCounter, readHeadings, type Head } from './numbering'
import { addHangulLayoutSettings } from './settings'
import {
  COMPOUND,
  readHeader,
  type BorderFill,
  type BorderSide,
  type CharShape,
  type HeaderTables,
} from './header'
import { HwpConvertError, loadHwpxPackage, type HwpxPackage } from './package'
import { hwpToEmu, hwpToPx, hwpToTwips, intrinsicSize, sniffImage } from './units'
import {
  attr,
  children,
  elements,
  escapeXml,
  firstChild,
  firstDescendant,
  intAttr,
  nodeName,
  textOf,
  type XNode,
} from './xml'

export { HwpConvertError }

export interface HwpxToDocxResult {
  docx: Uint8Array

  blocks: number

  dropped: Array<{ what: string; count: number }>

  via?: 'rhwp'
}

class Drops {
  private counts = new Map<string, number>()
  add(what: string, count = 1): void {
    this.counts.set(what, (this.counts.get(what) ?? 0) + count)
  }
  list(): Array<{ what: string; count: number }> {
    return [...this.counts].map(([what, count]) => ({ what, count }))
  }
}

const GEN_CTX = {
  headingStyleIds: new Map<number, string>(),
  allocateHyperlinkRel: (href: string): string => {
    throw new Error(`hyperlink reached generated XML: ${href}`)
  },
}

type Segment =
  | { kind: 'run'; run: Run }

  | { kind: 'picture'; xml: string; overHwp?: number; floating?: boolean; heightHwp?: number }

interface DecodedPicture {
  image: { base64: string; mime: NewImage['mime'] }
  widthPx: number
  heightPx: number
}

interface Ctx {
  header: HeaderTables
  pack: HwpxPackage
  drops: Drops
  pictures: Record<string, { base64: string; mime: NewImage['mime'] }>
  pictureSeq: number

  pictureCache: Map<string, DecodedPicture | null>
  section: SectionSettings | null

  current: SectionSettings | null

  tableDepth: number
  headings: HeadingCounter

  cell: {
    contentHwp: number

    textWidthHwp: number
    marginsHwp: number
    vAlign: CellInfo['vAlign']
    overHwp: number
  } | null

  hf: HeaderFooterParts

  hfBoth: { header: boolean; footer: boolean }

  page: number
  lastVertpos: number

  tableMarginHwp: { top: number; bottom: number; left: number; right: number }

  outlineId: string
}

const MAX_TABLE_DEPTH = 8

const MAX_TABLE_ROWS = 4096
const MAX_TABLE_COLS = 63

export async function convertHwpxToDocx(hwpx: Uint8Array): Promise<HwpxToDocxResult> {
  const pack = await loadHwpxPackage(hwpx)
  const ctx: Ctx = {
    header: readHeader(pack.header),
    headings: new HeadingCounter(readHeadings(pack.header)),
    cell: null,
    tableMarginHwp: { top: 0, bottom: 0, left: 0, right: 0 },
    hf: {
      header: null,
      footer: null,
      pageNumber: null,
      hideFirstPageNumber: false,
      pageStart: null,
      headerDistTw: null,
      footerDistTw: null,
    },
    hfBoth: { header: false, footer: false },
    page: 0,
    lastVertpos: -1,
    outlineId: '1',
    pack,
    drops: new Drops(),
    pictures: {},
    pictureSeq: 0,
    pictureCache: new Map(),
    section: null,
    current: null,
    tableDepth: 0,
  }

  const body: string[] = []

  let settled = 0
  const settleSection = (): void => {
    const section = settleTableGaps(body.slice(settled), false)
    body.length = settled
    for (const block of section) body.push(block)
    settled = body.length
  }
  let ended: SectionSettings | null = null
  for (const [index, root] of pack.sections.entries()) {
    const sec = root.find((node) => nodeName(node) === 'hs:sec')
    if (!sec) continue
    if (index > 0 && body.length > 0) {
      settleSection()

      while (body.length > 1 && isEmptyParagraph(body[body.length - 1])) body.pop()

      endSection(body, ctx.current)
      settled = body.length
      ctx.page++
      ctx.lastVertpos = -1
    }
    for (const { name, node } of elements(sec)) {
      if (name !== 'hp:p') continue
      notePage(node, ctx)
      body.push(...(await paragraphBlocks(node, ctx)))
    }
    ended = ctx.current
  }
  settleSection()

  const blocks: SaveBlock[] = body.map((xml) => ({ kind: 'xml', xml }))

  if (blocks.length === 0) {
    blocks.push({ kind: 'generated', block: { type: 'paragraph', runs: [] } })
  } else if (/^<w:tbl[\s>]/.test(body[body.length - 1])) {
    blocks.push({ kind: 'xml', xml: TABLE_END_PARAGRAPH })
  }

  const parsed = await parseDocx(await buildBlankDocx())
  const saved = await saveDocx(parsed, blocks, {
    ...((ended ?? ctx.section) ? { section: (ended ?? ctx.section)! } : {}),
    ...(Object.keys(ctx.pictures).length > 0 ? { newPictures: ctx.pictures } : {}),
  })

  const zip = await JSZip.loadAsync(saved)
  await addHeaderFooter(zip, ctx.hf, pageNumberRunPr(ctx))
  await addFontTable(zip)
  await addHangulLayoutSettings(zip)
  const docx = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
  return { docx, blocks: blocks.length, dropped: ctx.drops.list() }
}

const TABLE_END_PARAGRAPH =
  '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>' +
  '<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>'

async function paragraphBlocks(p: XNode, ctx: Ctx, lastInCell = false): Promise<string[]> {
  const out: string[] = []
  const shape = ctx.header.paraShape(attr(p, 'paraPrIDRef'))
  const format = { ...shape.format }
  if (attr(p, 'pageBreak') === '1') format.pageBreakBefore = true

  let head = shape.numbering
    ? ctx.headings.next(
        shape.numbering,
        shape.numbering === 'outline' ? ctx.outlineId : shape.headingIdRef,
        shape.level ?? 0,
      )
    : undefined
  if (head) ctx.drops.add('auto-numbering-static')
  else if (shape.numbering) ctx.drops.add('auto-numbering')

  let segments: Segment[] = []
  let markSize: number | undefined
  let emittedAny = false
  let hadTable = false

  let hadBox = false
  const trailing: string[] = []

  const flush = (force: boolean, final = false): void => {
    const hasContent = segments.some(
      (segment) => segment.kind === 'picture' || segment.run.text.length > 0,
    )
    if (!hasContent && !force) {
      segments = []
      return
    }
    const paraFormat = emittedAny ? { ...format, pageBreakBefore: undefined } : { ...format }
    const textless = segments.every((s) => s.kind === 'picture' || !s.run.text.trim())

    const over =
      segments.length === 1 && segments[0].kind === 'picture' ? (segments[0].overHwp ?? 0) : 0
    if (shape.linePercent) {

      const sizes = segments.flatMap((segment) =>
        segment.kind === 'run' && segment.run.sizeHalfPoints ? [segment.run.sizeHalfPoints] : [],
      )
      const largest = Math.max(markSize ?? 20, ...sizes)

      const hasPicture =
        !over && segments.some((segment) => segment.kind === 'picture' && !segment.floating)
      paraFormat.lineRule = hasPicture ? 'atLeast' : 'exact'
      paraFormat.lineRawTwips = Math.round(largest * 10 * (shape.linePercent / 100))
      delete paraFormat.lineSpacing
    }

    if (final && lastInCell && !hadTable) paraFormat.spaceAfter = 0
    if (over && segments[0].kind === 'picture') {
      segments = [
        {
          kind: 'picture',
          xml: overCellPictureXml(segments[0].xml, paraFormat, over, ctx.cell!.vAlign),
        },
      ]
    } else if (ctx.cell && textless && segments.some((s) => s.kind === 'picture' && s.floating)) {

      const cell = ctx.cell
      segments = segments.map((segment) =>
        segment.kind === 'picture' && segment.floating && segment.heightHwp
          ? {
              ...segment,
              xml: cellFloatingPictureXml(segment.xml, paraFormat, segment.heightHwp, cell.vAlign),
            }
          : segment,
      )
    }
    out.push(paragraphXml(segments, paraFormat, markSize, shape.eastAsian))
    emittedAny = true
    segments = []
  }

  for (const run of elements(p)) {
    if (run.name !== 'hp:run') continue
    const char = ctx.header.charShape(attr(run.node, 'charPrIDRef'))
    if (char.sizeHalfPoints) markSize = char.sizeHalfPoints
    for (const { name, node } of elements(run.node)) {
      switch (name) {
        case 'hp:t': {
          const text = textOfT(node, ctx)

          if (head && text) {
            appendText(segments, `${head.text}\u2002`, char)
            const headTw = headWidthTw(head, char)

            if (head.autoIndent && !format.indentFirstLine) {
              format.indentLeft = (format.indentLeft ?? 0) + headTw
              format.indentFirstLine = -headTw
            }
          }
          if (text) head = undefined
          appendText(segments, text, char)
          break
        }
        case 'hp:secPr':
          ctx.current = sectionSettings(node) ?? ctx.current
          if (!ctx.section) {
            ctx.section = ctx.current
            const margin = firstChild(firstChild(node, 'hp:pagePr'), 'hp:margin')
            ctx.hf.headerDistTw = hwpToTwips(intAttr(margin, 'top', 0))
            ctx.hf.footerDistTw = hwpToTwips(intAttr(margin, 'bottom', 0))
          }
          ctx.outlineId = attr(node, 'outlineShapeIDRef') ?? ctx.outlineId
          break
        case 'hp:ctrl':
          await controls(node, ctx)
          break
        case 'hp:tbl': {
          flush(false)

          const caption = firstChild(node, 'hp:caption')
          const captionBlocks = caption ? await subListBlocks(caption, ctx) : []
          const below = attr(caption, 'side') !== 'TOP'
          if (!below) out.push(...captionBlocks)
          const host = tableHost(p, node, format, lastInCell)
          out.push(withTableGaps(await tableXml(node, ctx, host), host, node))
          if (below) out.push(...captionBlocks)
          hadTable = true
          emittedAny = true
          break
        }
        case 'hp:pic': {
          const xml = await pictureRunXml(node, ctx)
          if (!xml) break

          const height = intAttr(firstChild(node, 'hp:sz'), 'height', 0)
          const asChar = attr(firstChild(node, 'hp:pos'), 'treatAsChar') === '1'
          const over = ctx.cell && asChar && height > ctx.cell.contentHwp ? height : 0
          if (ctx.cell && (over || !asChar)) {

            ctx.cell.overHwp = Math.max(ctx.cell.overHwp, height + ctx.cell.marginsHwp)
          }
          segments.push({
            kind: 'picture',
            xml,
            heightHwp: height,
            ...(over ? { overHwp: over } : {}),
            ...(asChar ? {} : { floating: true }),
          })
          break
        }
        case 'hp:container':
        case 'hp:rect':
        case 'hp:ellipse':
        case 'hp:polygon':
        case 'hp:curve':
        case 'hp:arc':
        case 'hp:line':
        case 'hp:connectLine': {
          const flattened = trailing.length
          await shapeContent(node, ctx, segments, trailing)
          if (
            trailing.length > flattened &&
            attr(firstChild(node, 'hp:pos'), 'treatAsChar') === '1'
          ) {
            hadBox = true
            const gaps = boxGaps(p, node)
            if (gaps && gaps.bottomTw > 0) trailing.push(gapParagraph(gaps.bottomTw))
            if (gaps && gaps.topTw > 0) trailing.splice(flattened, 0, gapParagraph(gaps.topTw))
          }
          break
        }
        case 'hp:equation':
          ctx.drops.add('equations')
          break
        case 'hp:ole':
          ctx.drops.add('ole-objects')
          break
        case 'hp:textart':
          ctx.drops.add('shapes')
          break
        default:
          break
      }
    }
  }

  flush(!(hadTable || hadBox) || segments.length > 0 ? !emittedAny : false, true)
  out.push(...trailing)
  return out
}

function headWidthTw(head: Head, char: CharShape): number {
  const size = (char.sizeHalfPoints ?? 20) / 2
  let pt = 0
  for (const ch of head.text) {
    pt += /[\u1100-\uffff]/.test(ch) && ch !== ' ' ? size : size / 2
  }
  pt += head.textOffset.percent ? (size * head.textOffset.value) / 100 : head.textOffset.value / 100
  return Math.round(pt * 20)
}

async function subListBlocks(owner: XNode, ctx: Ctx): Promise<string[]> {
  const subList = firstChild(owner, 'hp:subList')
  const out: string[] = []
  if (!subList) return out
  for (const { name, node } of elements(subList)) {
    if (name === 'hp:p') out.push(...(await paragraphBlocks(node, ctx)))
  }
  return settleTableGaps(out, false)
}

const FIXED_SPACE = '\u2005'

function appendText(segments: Segment[], text: string, char: CharShape): void {
  if (!text) return
  if (text.includes(FIXED_SPACE)) {
    text.split(FIXED_SPACE).forEach((part, index) => {
      if (index > 0) pushRun(segments, fixedSpaceRun(char))
      appendText(segments, part, char)
    })
    return
  }
  pushRun(segments, runOf(text, char))
}

function pushRun(segments: Segment[], run: Run): void {
  const last = segments[segments.length - 1]
  if (last && last.kind === 'run' && sameFormat(last.run, run)) last.run.text += run.text
  else segments.push({ kind: 'run', run })
}

function fixedSpaceRun(char: CharShape): Run {
  const run = runOf('\u2002', char)
  const size = (char.sizeHalfPoints ?? 20) / 2
  const ratio = (char.scalePct ?? 100) / 100
  const spacing = (char.spacingPct ?? 0) / 100
  run.charSpacingTwips = Math.round(20 * size * ratio * (0.25 * (1 + spacing) - 0.5))
  return run
}

function sameFormat(a: Run, b: Run): boolean {
  const { text: _a, ...restA } = a
  const { text: _b, ...restB } = b
  return JSON.stringify(restA) === JSON.stringify(restB)
}

const isHangulText = (text: string): boolean =>
  /^[\u1100-\u11ff\u3130-\u318f\uac00-\ud7af]+$/.test(text)

function runOf(text: string, char: CharShape): Run {
  const run: Run = { text }
  if (char.bold) run.bold = true
  if (char.italic) run.italic = true
  if (char.underline) run.underline = true
  if (char.strike) run.strike = true
  if (char.sizeHalfPoints) run.sizeHalfPoints = char.sizeHalfPoints
  if (char.color) run.color = char.color
  if (char.shading) run.shading = char.shading
  if (char.vertAlign) run.vertAlign = char.vertAlign
  const eastAsia = char.fontHangul ?? char.fontLatin
  const latin = char.fontLatin ?? char.fontHangul
  if (eastAsia) {
    run.font = eastAsia
    run.eastAsiaFont = eastAsia
  }
  if (latin) run.fontAscii = latin
  if (char.scalePct) run.charScalePct = Math.min(600, Math.max(1, char.scalePct))
  if (char.spacingPct && char.sizeHalfPoints) {

    const twips = (char.spacingPct / 100) * char.sizeHalfPoints * 10
    const single = keepsHangulKanaSingle(run.eastAsiaFont) && isHangulText(text)
    run.charSpacingTwips = Math.round(single ? twips : twips / 2)
  }
  return run
}

function textOfT(t: XNode, ctx: Ctx): string {
  let out = ''
  for (const child of children(t)) {
    const literal = textOf(child)
    if (literal !== null) {
      out += literal
      continue
    }
    switch (nodeName(child)) {
      case 'hp:tab':
        out += '\t'
        break
      case 'hp:lineBreak':
        out += '\n'
        break
      case 'hp:fwSpace':
        out += FIXED_SPACE
        break
      case 'hp:nbSpace':
        out += ' '
        break
      case 'hp:hyphen':
        out += '-'
        break
      case 'hp:titleMark':
      case 'hp:markpenBegin':
      case 'hp:markpenEnd':
        break
      default:
        ctx.drops.add('inline-markers')
        break
    }
  }
  return out
}

function paragraphXml(
  segments: Segment[],
  format: GeneratedBlock['format'],
  markSize: number | undefined,
  eastAsian?: { autoSpaceDE: boolean; autoSpaceDN: boolean; wordWrap: boolean },
): string {
  const block: GeneratedBlock = { type: 'paragraph', runs: [] }
  if (format && Object.keys(format).length > 0) block.format = format
  let xml = generateParagraphXml(block, GEN_CTX)
  if (eastAsian) xml = withEastAsianBreaking(xml, eastAsian)

  if (markSize) {
    const mark = `<w:rPr><w:sz w:val="${markSize}"/><w:szCs w:val="${markSize}"/></w:rPr>`
    xml = xml.includes('</w:pPr>')
      ? xml.replace('</w:pPr>', `${mark}</w:pPr>`)
      : xml.replace(/^<w:p\b[^>]*>/, (open) => `${open}<w:pPr>${mark}</w:pPr>`)
  }
  let runsXml = ''
  let pending: Run[] = []
  const flushRuns = (): void => {
    if (pending.length === 0) return
    const generated = generateParagraphXml({ type: 'paragraph', runs: pending }, GEN_CTX)
    runsXml += innerRuns(generated)
    pending = []
  }
  for (const segment of segments) {
    if (segment.kind === 'run') pending.push(segment.run)
    else {
      flushRuns()
      runsXml += segment.xml
    }
  }
  flushRuns()
  if (xml.endsWith('/>')) return xml.replace(/\/>$/, `>${runsXml}</w:p>`)
  return xml.replace(/<\/w:p>$/, `${runsXml}</w:p>`)
}

function withEastAsianBreaking(
  xml: string,
  east: { autoSpaceDE: boolean; autoSpaceDN: boolean; wordWrap: boolean },
): string {
  const flags =
    (east.wordWrap ? '' : '<w:wordWrap w:val="0"/>') +
    (east.autoSpaceDE ? '' : '<w:autoSpaceDE w:val="0"/>') +
    (east.autoSpaceDN ? '' : '<w:autoSpaceDN w:val="0"/>')
  if (!flags) return xml
  if (!xml.includes('<w:pPr>')) {
    return xml.replace(/^<w:p\b[^>]*?(\/?)>/, (open, selfClose: string) =>
      selfClose
        ? `${open.slice(0, -2)}><w:pPr>${flags}</w:pPr></w:p>`
        : `${open}<w:pPr>${flags}</w:pPr>`,
    )
  }
  const pPr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(xml)![0]
  const anchor =
    /<w:(snapToGrid|spacing|ind|contextualSpacing|jc|textAlignment|outlineLvl|rPr)\b/.exec(pPr)
  const updated = anchor
    ? pPr.slice(0, anchor.index) + flags + pPr.slice(anchor.index)
    : pPr.replace('</w:pPr>', `${flags}</w:pPr>`)
  return xml.replace(pPr, updated)
}

function innerRuns(paragraph: string): string {
  return paragraph
    .replace(/^<w:p\b[^>]*>/, '')
    .replace(/^<w:pPr>[\s\S]*?<\/w:pPr>/, '')
    .replace(/<\/w:p>$/, '')
}

function isEmptyParagraph(xml: string): boolean {
  return (
    /^<w:p[\s>/]/.test(xml) &&
    !/<w:t[\s>]|<w:drawing|<w:br\b|<w:tab\/>/.test(xml) &&
    !xml.includes('<w:pageBreakBefore/>')
  )
}

function endSection(body: string[], settings: SectionSettings | null): void {
  if (!settings) return
  const base =
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
    '<w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>'
  const sectPr = applySectionSettings(base, settings)
  const last = body[body.length - 1]
  if (last && /^<w:p[\s>]/.test(last) && !last.includes('<w:sectPr')) {
    body[body.length - 1] = last.includes('</w:pPr>')
      ? last.replace('</w:pPr>', `${sectPr}</w:pPr>`)
      : last.replace(/^<w:p\b[^>]*?(\/?)>/, (open, selfClose: string) =>
          selfClose ? `<w:p><w:pPr>${sectPr}</w:pPr></w:p>` : `${open}<w:pPr>${sectPr}</w:pPr>`,
        )
    return
  }
  body.push(TABLE_END_PARAGRAPH.replace('</w:pPr>', `${sectPr}</w:pPr>`))
}

function notePage(p: XNode, ctx: Ctx): void {
  const array = firstChild(p, 'hp:linesegarray')
  const first = array ? elements(array).find((seg) => seg.name === 'hp:lineseg') : undefined
  if (!first) return
  const vertpos = intAttr(first.node, 'vertpos', 0)
  if (attr(p, 'pageBreak') === '1' || vertpos < ctx.lastVertpos) ctx.page++
  ctx.lastVertpos = vertpos
}

async function controls(ctrl: XNode, ctx: Ctx): Promise<void> {
  for (const { name, node } of elements(ctrl)) {
    switch (name) {
      case 'hp:header':
      case 'hp:footer': {
        const key = name === 'hp:header' ? 'header' : 'footer'

        const both = (attr(node, 'applyPageType') ?? 'BOTH') === 'BOTH'
        if (ctx.hf[key] && (ctx.hfBoth[key] || !both)) break
        const cell = ctx.cell
        ctx.cell = null
        try {
          ctx.hf[key] = await subListBlocks(node, ctx)
          ctx.hfBoth[key] = both
        } finally {
          ctx.cell = cell
        }
        break
      }
      case 'hp:pageNum':
        ctx.hf.pageNumber ??= {
          pos: attr(node, 'pos') ?? 'BOTTOM_CENTER',
          formatType: attr(node, 'formatType') ?? 'DIGIT',
          sideChar: attr(node, 'sideChar') ?? '',
        }
        break
      case 'hp:pageHiding':
        if (attr(node, 'hidePageNum') === '1' && ctx.page === 0) ctx.hf.hideFirstPageNumber = true
        break
      case 'hp:newNum':
        if (attr(node, 'numType') === 'PAGE' && ctx.page === 0) {
          ctx.hf.pageStart = intAttr(node, 'num', 1)
        }
        break
      case 'hp:footNote':
        ctx.drops.add('footnotes')
        break
      case 'hp:endNote':
        ctx.drops.add('endnotes')
        break
      default:
        break
    }
  }
}

function sectionSettings(secPr: XNode): SectionSettings | null {
  const pagePr = firstChild(secPr, 'hp:pagePr')
  if (!pagePr) return null
  let width = hwpToTwips(intAttr(pagePr, 'width', 59528))
  let height = hwpToTwips(intAttr(pagePr, 'height', 84188))

  if (attr(pagePr, 'landscape') === 'NARROWLY' && width < height) [width, height] = [height, width]
  const margin = firstChild(pagePr, 'hp:margin')
  const m = (name: string): number => hwpToTwips(intAttr(margin, name, 0))

  return {
    pageWidth: width,
    pageHeight: height,
    orientation: width > height ? 'landscape' : 'portrait',
    marginTop: m('top') + m('header'),
    marginBottom: m('bottom') + m('footer'),
    marginLeft: m('left') + m('gutter'),
    marginRight: m('right'),

    headerDist: m('top'),
    footerDist: m('bottom'),
    pageBorder: false,
    columns: 1,
  }
}

async function shapeContent(
  shape: XNode,
  ctx: Ctx,
  segments: Segment[],
  trailing: string[],
): Promise<void> {
  if (nodeName(shape) === 'hp:container') {
    for (const { name, node } of elements(shape)) {
      if (name === 'hp:pic') {
        const xml = await pictureRunXml(node, ctx)
        if (xml) segments.push({ kind: 'picture', xml })
      } else if (name !== 'hp:offset' && name !== 'hp:orgSz' && name !== 'hp:curSz') {
        await shapeContent(node, ctx, segments, trailing)
      }
    }
    return
  }
  const drawText = firstChild(shape, 'hp:drawText')
  const subList = drawText ? firstChild(drawText, 'hp:subList') : null
  if (subList) {
    ctx.drops.add('textboxes-flattened')
    for (const { name, node } of elements(subList)) {
      if (name === 'hp:p') trailing.push(...(await paragraphBlocks(node, ctx)))
    }
    return
  }
  if (!['hp:offset', 'hp:orgSz', 'hp:curSz', 'hp:flip'].includes(nodeName(shape) ?? '')) {
    ctx.drops.add('shapes')
  }
}

const MIME: Record<string, NewImage['mime']> = {
  png: 'image/png',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
}

function overCellPictureXml(
  runXml: string,
  format: { align?: string; lineRawTwips?: number },
  heightHwp: number,
  vAlign: CellInfo['vAlign'],
): string {
  const lineTw = format.lineRawTwips ?? 0
  const picTw = hwpToTwips(heightHwp)
  const offsetTw =
    vAlign === 'top' ? 0 : vAlign === 'bottom' ? lineTw - picTw : (lineTw - picTw) / 2
  const align = format.align === 'right' ? 'right' : format.align === 'left' ? 'left' : 'center'
  return runXml
    .replace(
      /<wp:inline distT="0" distB="0" distL="0" distR="0">/,
      '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251659264"' +
        ' behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
        `<wp:positionH relativeFrom="column"><wp:align>${align}</wp:align></wp:positionH>` +
        `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${Math.round(offsetTw * 635)}</wp:posOffset></wp:positionV>`,
    )
    .replace(/(<wp:effectExtent [^>]*\/>)/, '$1<wp:wrapNone/>')
    .replace('</wp:inline>', '</wp:anchor>')
}

function cellFloatingPictureXml(
  runXml: string,
  format: { lineRawTwips?: number },
  heightHwp: number,
  vAlign: CellInfo['vAlign'],
): string {
  const lineTw = format.lineRawTwips ?? 0
  const picTw = hwpToTwips(heightHwp)
  const offsetTw =
    vAlign === 'top' ? 0 : vAlign === 'bottom' ? lineTw - picTw : (lineTw - picTw) / 2
  return runXml
    .replace(
      /<wp:positionV relativeFrom="[^"]*">.*?<\/wp:positionV>/,
      `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${Math.round(offsetTw * 635)}</wp:posOffset></wp:positionV>`,
    )
    .replace(/<wp:wrap(?:TopAndBottom|Square)[^>]*\/>/, '<wp:wrapNone/>')
}

async function pictureRunXml(pic: XNode, ctx: Ctx): Promise<string | null> {
  const img = firstDescendant(pic, 'hc:img')
  const id = attr(img, 'binaryItemIDRef')
  if (!id) {
    ctx.drops.add('images')
    return null
  }
  const pos = firstChild(pic, 'hp:pos')

  let decoded = ctx.pictureCache.get(id)
  if (decoded === undefined) {
    decoded = await resolvePicture(id, ctx)
    ctx.pictureCache.set(id, decoded)
  }
  if (!decoded) {
    ctx.drops.add('images')
    return null
  }

  const token = `${NEW_PICTURE_TOKEN_PREFIX}${++ctx.pictureSeq}`
  ctx.pictures[token] = decoded.image
  const resolved = { token, widthPx: decoded.widthPx, heightPx: decoded.heightPx }

  const sz = firstChild(pic, 'hp:sz') ?? firstChild(pic, 'hp:curSz')
  const w = intAttr(sz, 'width', 0)
  const h = intAttr(sz, 'height', 0)
  const widthPx = w > 0 ? hwpToPx(w) : resolved.widthPx
  const heightPx = h > 0 ? hwpToPx(h) : resolved.heightPx
  const drawing = inlinePictureDrawingXml({
    rId: resolved.token,
    docPrId: resolved.token,
    widthPx,
    heightPx,
  })
  const placed = pos && attr(pos, 'treatAsChar') !== '1'
  return `<w:r>${placed ? floatingPictureXml(drawing, pic, pos) : drawing}</w:r>`
}

const signedHwp = (value: number): number => (value > 0x7fffffff ? value - 0x100000000 : value)

const H_RELATIVE: Record<string, string> = {
  PAPER: 'page',
  PAGE: 'margin',
  COLUMN: 'column',
  PARA: 'column',
}
const V_RELATIVE: Record<string, string> = { PAPER: 'page', PAGE: 'margin', PARA: 'paragraph' }
const ALIGN_H: Record<string, string> = {
  CENTER: 'center',
  RIGHT: 'right',
  INSIDE: 'inside',
  OUTSIDE: 'outside',
}
const ALIGN_V: Record<string, string> = {
  CENTER: 'center',
  BOTTOM: 'bottom',
  INSIDE: 'inside',
  OUTSIDE: 'outside',
}

function floatingPictureXml(inlineXml: string, pic: XNode, pos: XNode): string {
  const horz = attr(pos, 'horzAlign') ?? 'LEFT'
  const vert = attr(pos, 'vertAlign') ?? 'TOP'
  const positionH = ALIGN_H[horz]
    ? `<wp:align>${ALIGN_H[horz]}</wp:align>`
    : `<wp:posOffset>${hwpToEmu(signedHwp(intAttr(pos, 'horzOffset', 0)))}</wp:posOffset>`
  const positionV = ALIGN_V[vert]
    ? `<wp:align>${ALIGN_V[vert]}</wp:align>`
    : `<wp:posOffset>${hwpToEmu(signedHwp(intAttr(pos, 'vertOffset', 0)))}</wp:posOffset>`
  const margin = firstChild(pic, 'hp:outMargin')
  const dist = (side: string) => hwpToEmu(intAttr(margin, side, 0))
  const wrapMode = attr(pic, 'textWrap') ?? 'TOP_AND_BOTTOM'
  const behind = wrapMode === 'BEHIND_TEXT'
  const wrap =
    wrapMode === 'TOP_AND_BOTTOM'
      ? '<wp:wrapTopAndBottom/>'
      : wrapMode === 'BEHIND_TEXT' || wrapMode === 'IN_FRONT_OF_TEXT'
        ? '<wp:wrapNone/>'
        : '<wp:wrapSquare wrapText="bothSides"/>'
  const z = 251659264 + Math.max(0, intAttr(pic, 'zOrder', 0))
  return inlineXml
    .replace(
      /<wp:inline distT="0" distB="0" distL="0" distR="0">/,
      `<wp:anchor distT="${dist('top')}" distB="${dist('bottom')}" distL="${dist('left')}" distR="${dist('right')}"` +
        ` simplePos="0" relativeHeight="${z}" behindDoc="${behind ? 1 : 0}" locked="0" layoutInCell="1"` +
        ` allowOverlap="${attr(pos, 'allowOverlap') === '1' ? 1 : 0}"><wp:simplePos x="0" y="0"/>` +
        `<wp:positionH relativeFrom="${H_RELATIVE[attr(pos, 'horzRelTo') ?? 'COLUMN'] ?? 'column'}">${positionH}</wp:positionH>` +
        `<wp:positionV relativeFrom="${V_RELATIVE[attr(pos, 'vertRelTo') ?? 'PARA'] ?? 'paragraph'}">${positionV}</wp:positionV>`,
    )
    .replace(/(<wp:effectExtent [^>]*\/>)/, `$1${wrap}`)
    .replace('</wp:inline>', '</wp:anchor>')
}

async function resolvePicture(id: string, ctx: Ctx): Promise<DecodedPicture | null> {
  const binary = await ctx.pack.readBinary(id)
  if (!binary || binary.bytes.length === 0) return null
  let bytes = binary.bytes
  let kind = sniffImage(bytes)
  if (kind === 'bmp') {

    let png: Uint8Array | null
    try {
      png = bmpToPng(bytes)
    } catch {
      png = null
    }
    if (!png) return null
    bytes = png
    kind = 'png'
  }
  const mime = kind ? MIME[kind] : undefined
  if (!mime) {
    ctx.drops.add(kind === 'wmf' || kind === 'emf' ? 'vector-images' : 'unknown-images')
    return null
  }
  const size = intrinsicSize(bytes) ?? { width: 400, height: 300 }
  const image = { base64: Buffer.from(bytes).toString('base64'), mime }
  return { image, widthPx: size.width, heightPx: size.height }
}

interface CellInfo {
  row: number
  col: number
  rowSpan: number
  colSpan: number
  widthHwp: number
  heightHwp: number
  border: BorderFill | null
  vAlign: 'top' | 'center' | 'bottom'
  margin: { left: number; right: number; top: number; bottom: number } | null

  overHwp: number
  contentXml: string
}

const V_ALIGN: Record<string, CellInfo['vAlign']> = {
  TOP: 'top',
  CENTER: 'center',
  BOTTOM: 'bottom',
}

async function tableXml(tbl: XNode, ctx: Ctx, host: TableHost): Promise<string> {
  if (ctx.tableDepth >= MAX_TABLE_DEPTH) {
    ctx.drops.add('deep-nested-tables')
    return '<w:p/>'
  }
  ctx.tableDepth++
  try {
    const rowCount = Math.min(MAX_TABLE_ROWS, Math.max(1, intAttr(tbl, 'rowCnt', 0)))
    const colCount = Math.min(MAX_TABLE_COLS, Math.max(1, intAttr(tbl, 'colCnt', 0)))
    const parsed: CellInfo[] = []
    let rowIndex = 0
    const inMarginNode = firstChild(tbl, 'hp:inMargin')
    const tableMarginHwp = {
      top: intAttr(inMarginNode, 'top'),
      bottom: intAttr(inMarginNode, 'bottom'),
      left: intAttr(inMarginNode, 'left'),
      right: intAttr(inMarginNode, 'right'),
    }
    for (const { name, node: tr } of elements(tbl)) {
      if (name !== 'hp:tr') continue
      for (const { name: cellName, node: tc } of elements(tr)) {
        if (cellName !== 'hp:tc') continue
        ctx.tableMarginHwp = tableMarginHwp
        parsed.push(await cellInfo(tc, rowIndex, ctx))
      }
      rowIndex++
    }
    const cells = parsed.filter((cell) => cell.row < MAX_TABLE_ROWS && cell.col < MAX_TABLE_COLS)
    if (cells.length < parsed.length) {
      ctx.drops.add('table-cells-out-of-range', parsed.length - cells.length)
    }
    for (const cell of cells) {
      cell.rowSpan = Math.min(cell.rowSpan, MAX_TABLE_ROWS - cell.row)
      cell.colSpan = Math.min(cell.colSpan, MAX_TABLE_COLS - cell.col)
    }
    const rows = Math.max(rowCount, ...cells.map((cell) => cell.row + cell.rowSpan))
    const cols = Math.max(colCount, ...cells.map((cell) => cell.col + cell.colSpan))
    const colHwp = columnWidths(cells, cols, intAttr(firstChild(tbl, 'hp:sz'), 'width', 0))
    const colTw = colHwp.map((width) => Math.max(1, hwpToTwips(width)))

    const grid: Array<Array<CellInfo | null>> = Array.from({ length: rows }, () =>
      Array.from({ length: cols }, () => null),
    )
    for (const cell of cells) {
      for (let r = cell.row; r < Math.min(rows, cell.row + cell.rowSpan); r++) {
        for (let c = cell.col; c < Math.min(cols, cell.col + cell.colSpan); c++) {
          if (!grid[r][c]) grid[r][c] = cell
        }
      }
    }

    const rowHeights = Array.from({ length: rows }, (_, r) => {
      const heights = cells
        .filter((cell) => cell.row === r && cell.rowSpan === 1 && cell.heightHwp > 0)
        .map((cell) => cell.heightHwp)
      const declared = heights.length > 0 ? Math.min(...heights) : 0

      const over = cells
        .filter((cell) => cell.row === r && cell.rowSpan === 1)
        .reduce((max, cell) => Math.max(max, cell.overHwp), 0)
      return Math.max(declared, over)
    })

    const inMargin = firstChild(tbl, 'hp:inMargin')
    const tableMargin = {
      top: hwpToTwips(intAttr(inMargin, 'top')),
      bottom: hwpToTwips(intAttr(inMargin, 'bottom')),
    }
    const defaultMar = inMargin
      ? `<w:tblCellMar><w:top w:w="${hwpToTwips(intAttr(inMargin, 'top'))}" w:type="dxa"/>` +
        `<w:left w:w="${hwpToTwips(intAttr(inMargin, 'left'))}" w:type="dxa"/>` +
        `<w:bottom w:w="${hwpToTwips(intAttr(inMargin, 'bottom'))}" w:type="dxa"/>` +
        `<w:right w:w="${hwpToTwips(intAttr(inMargin, 'right'))}" w:type="dxa"/></w:tblCellMar>`
      : ''
    const widthTw = colTw.reduce((a, b) => a + b, 0)

    const firstCell = grid[0]?.[0]
    const textInsetTw =
      firstCell?.margin?.left ??
      (inMargin ? hwpToTwips(intAttr(inMargin, 'left')) : WORD_CELL_MARGIN_TW)
    const parts: string[] = [
      `<w:tbl><w:tblPr><w:tblW w:w="${widthTw}" w:type="dxa"/>` +
        `${tablePlacementXml(tbl, host, widthTw, textInsetTw)}<w:tblLayout w:type="fixed"/>${defaultMar}<w:tblLook w:val="0000"/></w:tblPr>`,
      `<w:tblGrid>${colTw.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>`,
    ]

    const whole =
      ctx.tableDepth === 1 &&
      attr(firstChild(tbl, 'hp:pos'), 'treatAsChar') === '1' &&
      hwpToTwips(intAttr(firstChild(tbl, 'hp:sz'), 'height', 0)) <= bodyHeightTwips(ctx)
    for (let r = 0; r < rows; r++) {
      let contentTw = rowContentHeight(r, rowHeights[r], cells, tableMargin)

      if (contentTw > bodyHeightTwips(ctx)) contentTw = 0
      const rowPr =
        (contentTw > 0 ? `<w:trHeight w:val="${contentTw}" w:hRule="atLeast"/>` : '') +
        (whole ? '<w:cantSplit/>' : '')
      const trPr = rowPr ? `<w:trPr>${rowPr}</w:trPr>` : ''

      const keep = whole && r < rows - 1
      parts.push(`<w:tr>${trPr}`)
      for (let c = 0; c < cols; c++) {
        const cell = grid[r][c]
        if (!cell) {
          const empty = keep && c === 0 ? withKeepNext('<w:p/>') : '<w:p/>'
          parts.push(
            `<w:tc><w:tcPr><w:tcW w:w="${colTw[c]}" w:type="dxa"/></w:tcPr>${empty}</w:tc>`,
          )
          continue
        }
        if (c !== cell.col) continue
        const widthTw = colTw.slice(cell.col, cell.col + cell.colSpan).reduce((a, b) => a + b, 0)
        const tcPr: string[] = [`<w:tcW w:w="${widthTw}" w:type="dxa"/>`]
        if (cell.colSpan > 1) tcPr.push(`<w:gridSpan w:val="${cell.colSpan}"/>`)
        const origin = cell.row === r
        if (cell.rowSpan > 1) tcPr.push(origin ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>')
        const borders = bordersXml(cell.border)
        if (borders) tcPr.push(borders)
        if (cell.border?.fill) {
          tcPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${cell.border.fill}"/>`)
        }
        if (cell.margin) {
          tcPr.push(
            `<w:tcMar><w:top w:w="${cell.margin.top}" w:type="dxa"/><w:left w:w="${cell.margin.left}" w:type="dxa"/>` +
              `<w:bottom w:w="${cell.margin.bottom}" w:type="dxa"/><w:right w:w="${cell.margin.right}" w:type="dxa"/></w:tcMar>`,
          )
        }
        tcPr.push(`<w:vAlign w:val="${cell.vAlign}"/>`)
        let content = origin ? cell.contentXml : '<w:p/>'
        if (keep && c === 0) content = withKeepNext(content)
        parts.push(`<w:tc><w:tcPr>${tcPr.join('')}</w:tcPr>${content}</w:tc>`)
      }
      parts.push('</w:tr>')
    }
    parts.push('</w:tbl>')
    return parts.join('')
  } finally {
    ctx.tableDepth--
  }
}

function withKeepNext(xml: string): string {
  const m = /<w:p\/>|<w:p>(<w:pPr>(?:<w:pStyle [^>]*\/>)?)?/.exec(xml)
  if (!m) return xml
  const pPr = /^<w:p><w:pPr>(.*?)<\/w:pPr>/.exec(xml.slice(m.index))
  if (pPr && pPr[1].includes('<w:keepNext')) return xml
  let next: string
  if (m[0] === '<w:p/>') next = '<w:p><w:pPr><w:keepNext/></w:pPr></w:p>'
  else if (m[1]) next = `<w:p>${m[1]}<w:keepNext/>`
  else next = '<w:p><w:pPr><w:keepNext/></w:pPr>'
  return xml.slice(0, m.index) + next + xml.slice(m.index + m[0].length)
}

const WORD_CELL_MARGIN_TW = 108

interface TableHost {
  align?: string

  startTw: number

  endTw: number

  roomTw: number | null

  topTw: number

  bottomTw: number
}

function savedSpan(subList: XNode): number | null {
  let top = Infinity
  let bottom = -Infinity
  for (const { name, node } of elements(subList)) {
    if (name !== 'hp:p') continue
    const array = firstChild(node, 'hp:linesegarray')
    for (const seg of array ? elements(array) : []) {
      if (seg.name !== 'hp:lineseg') continue
      const vertpos = intAttr(seg.node, 'vertpos', 0)
      top = Math.min(top, vertpos)
      bottom = Math.max(
        bottom,
        vertpos + intAttr(seg.node, 'vertsize', 0) + intAttr(seg.node, 'spacing', 0),
      )
    }
  }
  return bottom > top ? bottom - top : null
}

function boxGaps(p: XNode, shape: XNode): { topTw: number; bottomTw: number } | null {
  const array = firstChild(p, 'hp:linesegarray')
  const lines = array ? elements(array).filter((seg) => seg.name === 'hp:lineseg') : []
  const subList = firstChild(firstChild(shape, 'hp:drawText'), 'hp:subList')
  if (lines.length !== 1 || !subList) return null
  const out = firstChild(shape, 'hp:outMargin')
  const height = intAttr(firstChild(shape, 'hp:sz'), 'height', 0)
  const vertsize = intAttr(lines[0].node, 'vertsize', 0)
  if (Math.abs(vertsize - (height + intAttr(out, 'top', 0) + intAttr(out, 'bottom', 0))) > 2) {
    return null
  }
  const inner = savedSpan(subList)
  if (inner === null) return null
  const top =
    intAttr(out, 'top', 0) +
    intAttr(firstChild(firstChild(shape, 'hp:drawText'), 'hp:textMargin'), 'top', 0)
  const advance = vertsize + intAttr(lines[0].node, 'spacing', 0)
  return { topTw: hwpToTwips(top), bottomTw: hwpToTwips(advance - top - inner) }
}

function onlyTable(p: XNode): boolean {
  let tables = 0
  for (const { name, node } of elements(p)) {
    if (name === 'hp:linesegarray') continue
    if (name !== 'hp:run') return false
    for (const child of elements(node)) {
      if (child.name === 'hp:tbl') tables++
      else if (child.name === 'hp:t') {
        for (const piece of children(child.node)) {
          const name = nodeName(piece)
          if (name === '#text' ? (textOf(piece) ?? '').trim() : name && name !== 'hp:nbSpace') {
            return false
          }
        }
      } else if (child.name !== 'hp:secPr' && child.name !== 'hp:ctrl') return false
    }
  }
  return tables === 1
}

function tableHost(
  p: XNode,
  tbl: XNode,
  format: {
    align?: string
    indentLeft?: number
    indentRight?: number
    indentFirstLine?: number
    spaceBefore?: number
    spaceAfter?: number
    pageBreakBefore?: boolean
  },
  lastInCell: boolean,
): TableHost {
  const out = firstChild(tbl, 'hp:outMargin')
  const alone = onlyTable(p)
  const array = firstChild(p, 'hp:linesegarray')
  const lines = array ? elements(array).filter((seg) => seg.name === 'hp:lineseg') : []

  const startTw = (format.indentLeft ?? 0) + (alone ? (format.indentFirstLine ?? 0) : 0)
  const endTw = format.indentRight ?? 0
  const saved = lines.length > 0 ? hwpToTwips(intAttr(lines[0].node, 'horzsize', 0)) : 0
  const height = intAttr(firstChild(tbl, 'hp:sz'), 'height', 0)
  const top = intAttr(out, 'top', 0)
  const bottom = intAttr(out, 'bottom', 0)
  const ownLine =
    alone &&
    lines.length === 1 &&
    Math.abs(intAttr(lines[0].node, 'vertsize', 0) - (height + top + bottom)) <= 2

  const gap = ownLine && !lastInCell ? intAttr(lines[0].node, 'spacing', 0) : 0
  return {
    ...(format.align ? { align: format.align } : {}),
    startTw,
    endTw,
    roomTw: saved > 0 ? saved - startTw - endTw : null,

    topTw: hwpToTwips(top) + (alone && !format.pageBreakBefore ? (format.spaceBefore ?? 0) : 0),
    bottomTw: hwpToTwips(bottom + gap) + (alone && !lastInCell ? (format.spaceAfter ?? 0) : 0),
  }
}

const TABLE_GAPS = /^<!--hwp-table-gaps:(-?\d+):(-?\d+)-->/

function withTableGaps(xml: string, host: TableHost, tbl: XNode): string {
  if (!/^<w:tbl[\s>]/.test(xml)) return xml
  if (attr(firstChild(tbl, 'hp:pos'), 'treatAsChar') !== '1') return xml
  return `<!--hwp-table-gaps:${host.topTw}:${host.bottomTw}-->${xml}`
}

function gapParagraph(tw: number): string {
  return (
    '<w:p><w:pPr>' +
    `<w:spacing w:before="0" w:after="0" w:line="${Math.max(2, Math.round(tw))}" w:lineRule="exact"/>` +
    '<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>'
  )
}

function withParagraphSpacing(xml: string, side: 'before' | 'after', tw: number): string | null {
  if (!/^<w:p[\s>]/.test(xml)) return null
  const end = xml.indexOf('</w:pPr>')
  if (end < 0) return null
  const ownEnd = xml.slice(0, end).indexOf('<w:rPr>')
  const pPr = ownEnd >= 0 ? xml.slice(0, ownEnd) : xml.slice(0, end)
  const spacing = /<w:spacing\b[^>]*\/>/.exec(pPr)
  if (!spacing) return null
  let tag = spacing[0]
  const current = new RegExp(`\\bw:${side}="(\\d+)"`).exec(tag)
  if (!current && side === 'after') return null
  let value = (current ? Number(current[1]) : 0) + Math.round(tw)
  if (value < 0 && side === 'before' && !/<w:r[\s>]/.test(xml)) {
    const line = /\bw:line="(\d+)"/.exec(tag)
    if (line && /\bw:lineRule="exact"/.test(tag)) {
      tag = tag.replace(line[0], `w:line="${Math.max(2, Number(line[1]) + value)}"`)
    }
  }
  value = Math.max(0, value)
  tag = current
    ? tag.replace(current[0], `w:${side}="${value}"`)
    : tag.replace('<w:spacing', `<w:spacing w:${side}="${value}"`)
  return xml.slice(0, spacing.index) + tag + xml.slice(spacing.index + spacing[0].length)
}

function settleTableGaps(blocks: string[], closeWithGap: boolean): string[] {
  const out: string[] = []
  let below: number | null = null
  for (const block of blocks) {
    const marked = TABLE_GAPS.exec(block)
    const xml = marked ? block.slice(marked[0].length) : block
    const isTable = /^<w:tbl[\s>]/.test(xml)
    if (below !== null) {
      const widened = isTable ? null : withParagraphSpacing(xml, 'before', below)
      if (widened !== null) {
        out.push(widened)
        below = null
        continue
      }
      if (!isTable && below > 0) out.push(gapParagraph(below))
    }
    if (marked) {
      const top = Number(marked[1])
      if (below !== null) {

        out.push(gapParagraph(Math.max(0, below) + top))
      } else if (top > 0) {
        const widened =
          out.length > 0 ? withParagraphSpacing(out[out.length - 1], 'after', top) : null
        if (widened !== null) out[out.length - 1] = widened
        else out.push(gapParagraph(top))
      }
      below = Number(marked[2])
    } else if (below !== null && isTable) {
      out.push(gapParagraph(Math.max(0, below)))
      below = null
    } else {
      below = null
    }
    out.push(xml)
  }
  if (below !== null && closeWithGap) out.push(gapParagraph(Math.max(0, below)))
  return out
}

function tablePlacementXml(
  tbl: XNode,
  host: TableHost,
  widthTw: number,
  textInsetTw: number,
): string {
  const pos = firstChild(tbl, 'hp:pos')
  if (attr(pos, 'treatAsChar') === '1') {
    const out = firstChild(tbl, 'hp:outMargin')
    const leftTw = hwpToTwips(intAttr(out, 'left', 0))
    const rightTw = hwpToTwips(intAttr(out, 'right', 0))
    const objectTw = widthTw + leftTw + rightTw
    const aligned = host.align === 'center' || host.align === 'right'

    if (
      host.align === 'center' &&
      host.startTw === 0 &&
      host.endTw === 0 &&
      leftTw === rightTw &&
      (host.roomTw === null || objectTw <= host.roomTw)
    ) {
      return '<w:jc w:val="center"/>'
    }
    if (aligned && host.roomTw === null) return `<w:jc w:val="${host.align}"/>`

    let ruleTw = host.startTw + leftTw
    if (aligned && host.roomTw !== null && objectTw <= host.roomTw) {
      const slack = host.roomTw - objectTw
      ruleTw += host.align === 'center' ? slack / 2 : slack
    }
    const indent = Math.round(ruleTw + textInsetTw)
    return indent !== 0 ? `<w:tblInd w:w="${indent}" w:type="dxa"/>` : ''
  }
  const horz = attr(pos, 'horzAlign')
  if (attr(pos, 'horzRelTo') === 'PAGE') return ''
  if (horz === 'CENTER') return '<w:jc w:val="center"/>'
  if (horz === 'RIGHT') return '<w:jc w:val="right"/>'
  const offset = hwpToTwips(intAttr(pos, 'horzOffset', 0))

  return offset > 0 && offset < 20000 ? `<w:tblInd w:w="${offset}" w:type="dxa"/>` : ''
}

function pageNumberRunPr(ctx: Ctx): string {
  const char = ctx.header.charShape('0')
  const face = char.fontHangul ?? char.fontLatin
  const size = char.sizeHalfPoints ?? 20
  const fonts = face
    ? `<w:rFonts w:ascii="${escapeXml(char.fontLatin ?? face)}" w:eastAsia="${escapeXml(face)}" w:hAnsi="${escapeXml(char.fontLatin ?? face)}"/>`
    : ''
  return `<w:rPr>${fonts}<w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`
}

function bodyHeightTwips(ctx: Ctx): number {
  const section = ctx.current ?? ctx.section
  if (!section) return 13606
  return section.pageHeight - section.marginTop - section.marginBottom
}

const borderTwips = (side: BorderSide | null): number =>
  side ? side.sz * 2.5 * (COMPOUND.has(side.val) ? 3 : 1) : 0

function rowContentHeight(
  r: number,
  heightHwp: number,
  cells: CellInfo[],
  tableMargin: { top: number; bottom: number },
): number {
  if (heightHwp <= 0) return 0

  const starting = cells.filter((cell) => cell.row === r)
  const inRow =
    starting.length > 0
      ? starting
      : cells.filter((cell) => cell.row <= r && r < cell.row + cell.rowSpan)
  let top = 0
  let bottom = 0
  let gridline = 0
  for (const cell of inRow) {
    top = Math.max(top, cell.margin?.top ?? tableMargin.top)
    bottom = Math.max(bottom, cell.margin?.bottom ?? tableMargin.bottom)
    gridline = Math.max(
      gridline,
      borderTwips(cell.border?.top ?? null),
      borderTwips(cell.border?.bottom ?? null),
    )
  }
  return Math.max(1, Math.round(hwpToTwips(heightHwp) - top - bottom - gridline))
}

async function cellInfo(tc: XNode, rowIndex: number, ctx: Ctx): Promise<CellInfo> {
  const addr = firstChild(tc, 'hp:cellAddr')
  const span = firstChild(tc, 'hp:cellSpan')
  const size = firstChild(tc, 'hp:cellSz')
  const subList = firstChild(tc, 'hp:subList')

  const marginNode = attr(tc, 'hasMargin') === '1' ? firstChild(tc, 'hp:cellMargin') : null
  const vAlign = V_ALIGN[attr(subList, 'vertAlign') ?? ''] ?? 'top'
  const marginsHwp = marginNode
    ? intAttr(marginNode, 'top') + intAttr(marginNode, 'bottom')
    : ctx.tableMarginHwp.top + ctx.tableMarginHwp.bottom
  const blocks: string[] = []
  const outerCell = ctx.cell
  const outerMargin = ctx.tableMarginHwp
  const sidesHwp = marginNode
    ? intAttr(marginNode, 'left') + intAttr(marginNode, 'right')
    : ctx.tableMarginHwp.left + ctx.tableMarginHwp.right
  const cell = {
    contentHwp: intAttr(size, 'height', 0) - marginsHwp,
    textWidthHwp: intAttr(size, 'width', 0) - sidesHwp,
    marginsHwp,
    vAlign,
    overHwp: 0,
  }
  ctx.cell = cell
  try {
    if (subList) {
      const paragraphs = elements(subList).filter((child) => child.name === 'hp:p')
      for (const [index, { node }] of paragraphs.entries()) {
        blocks.push(...(await paragraphBlocks(node, ctx, index === paragraphs.length - 1)))
      }
    }
  } finally {
    ctx.cell = outerCell
    ctx.tableMarginHwp = outerMargin
  }
  const cellBlocks = settleTableGaps(blocks, true)

  if (cellBlocks.length === 0 || /^<w:tbl[\s>]/.test(cellBlocks[cellBlocks.length - 1])) {
    cellBlocks.push('<w:p/>')
  }
  return {
    row: addr ? intAttr(addr, 'rowAddr', rowIndex) : rowIndex,
    col: intAttr(addr, 'colAddr', 0),
    rowSpan: Math.max(1, intAttr(span, 'rowSpan', 1)),
    colSpan: Math.max(1, intAttr(span, 'colSpan', 1)),
    widthHwp: intAttr(size, 'width', 0),
    heightHwp: intAttr(size, 'height', 0),
    border: ctx.header.borderFill(attr(tc, 'borderFillIDRef')),
    vAlign,
    overHwp: cell.overHwp,
    margin: marginNode
      ? {
          left: hwpToTwips(intAttr(marginNode, 'left')),
          right: hwpToTwips(intAttr(marginNode, 'right')),
          top: hwpToTwips(intAttr(marginNode, 'top')),
          bottom: hwpToTwips(intAttr(marginNode, 'bottom')),
        }
      : null,
    contentXml: cellBlocks.join(''),
  }
}

function columnWidths(cells: CellInfo[], cols: number, tableWidth: number): number[] {
  const x: Array<number | null> = Array.from({ length: cols + 1 }, () => null)
  x[0] = 0
  if (tableWidth > 0) x[cols] = tableWidth
  const constraints = cells
    .filter((cell) => cell.widthHwp > 0 && cell.col < cols)
    .map((cell) => ({ a: cell.col, b: Math.min(cols, cell.col + cell.colSpan), w: cell.widthHwp }))
    .filter((c) => c.a < c.b)
  const widest = constraints.reduce((max, c) => Math.max(max, c.b - c.a), 0)
  for (let span = 1; span <= widest; span++) {
    for (let pass = 0; pass <= cols; pass++) {

      const votes = new Map<number, Map<number, number>>()
      const vote = (k: number, value: number): void => {
        const tally = votes.get(k) ?? new Map<number, number>()
        tally.set(value, (tally.get(value) ?? 0) + 1)
        votes.set(k, tally)
      }
      for (const c of constraints) {
        if (c.b - c.a > span) continue
        if (x[c.a] !== null && x[c.b] === null) vote(c.b, x[c.a]! + c.w)
        else if (x[c.b] !== null && x[c.a] === null) vote(c.a, x[c.b]! - c.w)
      }
      if (votes.size === 0) break
      for (const [k, tally] of votes) {
        let best = 0
        let count = -1
        for (const [value, n] of tally) {
          if (n > count) {
            best = value
            count = n
          }
        }
        x[k] = best
      }
    }
  }
  if (x[cols] === null) x[cols] = 48000

  for (let c = 1; c < cols; c++) {
    if (x[c] !== null) continue
    let next = c + 1
    while (x[next] === null) next++
    const prev = x[c - 1]!
    x[c] = prev + (x[next]! - prev) / (next - c + 1)
  }

  return Array.from({ length: cols }, (_, c) => Math.max(1, Math.round(x[c + 1]! - x[c]!)))
}

function bordersXml(border: BorderFill | null): string {
  const side = (tag: string, value: BorderFill['left']): string =>
    value
      ? `<w:${tag} w:val="${value.val}" w:sz="${value.sz}" w:space="0" w:color="${value.color}"/>`
      : `<w:${tag} w:val="nil"/>`
  if (!border) return ''
  return `<w:tcBorders>${side('top', border.top)}${side('left', border.left)}${side('bottom', border.bottom)}${side('right', border.right)}</w:tcBorders>`
}
