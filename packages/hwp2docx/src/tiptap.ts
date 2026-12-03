import {
  parseDocx,
  readSections,
  type Block,
  type CellBorders,
  type ParaAlign,
  type ParaFormat,
  type Run,
  type TableCell,
  type TableModel,
  type TableParagraph,
} from '../../docx-engine/src/index'
import { convertHwpToDocx } from './hwp'
import type { HwpxToDocxResult } from './hwpx-docx'

export interface TiptapMark {
  type: string
  attrs?: Record<string, unknown>
}

export interface TiptapNode {
  type: string
  attrs?: Record<string, unknown>
  content?: TiptapNode[]
  marks?: TiptapMark[]
  text?: string
}

export interface TiptapPage {
  widthPt: number
  heightPt: number
  marginTopPt: number
  marginRightPt: number
  marginBottomPt: number
  marginLeftPt: number
}

export interface TiptapDocument {

  doc: TiptapNode

  skipped: number
  page?: TiptapPage
}

export type HwpToTiptapResult = HwpxToDocxResult & TiptapDocument

const TWIPS_PER_PX = 15

const ALIGN: Partial<Record<ParaAlign, string>> = {
  left: 'left',
  center: 'center',
  right: 'right',
  justify: 'justify',

  distribute: 'justify',
}

export async function convertHwpToTiptap(bytes: Uint8Array): Promise<HwpToTiptapResult> {
  const converted = await convertHwpToDocx(bytes)
  return { ...converted, ...(await docxToTiptap(converted.docx, { hwpOrigin: true })) }
}

export async function docxToTiptap(
  docx: Uint8Array,
  options: { hwpOrigin?: boolean } = {},
): Promise<TiptapDocument> {
  const parsed = await parseDocx(docx)
  hwpOrigin = options.hwpOrigin === true
  const content: TiptapNode[] = []
  let skipped = 0
  for (const block of parsed.blocks) {
    const node = blockNode(block)
    if (node) content.push(node)
    else skipped++
  }

  if (content.length === 0) content.push({ type: 'paragraph' })
  const sheet = readSections(parsed)[0]?.settings
  const pt = (twips: number) => Math.round(twips / 2) / 10
  const page = sheet
    ? {
        widthPt: pt(sheet.pageWidth),
        heightPt: pt(sheet.pageHeight),
        marginTopPt: pt(sheet.marginTop),
        marginRightPt: pt(sheet.marginRight),
        marginBottomPt: pt(sheet.marginBottom),
        marginLeftPt: pt(sheet.marginLeft),
      }
    : undefined
  return { doc: { type: 'doc', content }, skipped, ...(page ? { page } : {}) }
}

let hwpOrigin = false

function fontFamilyCss(face: string): string {
  return face
}

function paragraphCss(format: ParaFormat): string {
  const pt = (twips: number) => `${Math.round(twips / 2) / 10}pt`
  const css: string[] = []
  if (format.lineRawTwips && (format.lineRule === 'exact' || format.lineRule === 'atLeast')) {
    css.push(`line-height:${pt(format.lineRawTwips)}`)
  }
  if (format.spaceBefore) css.push(`margin-top:${pt(format.spaceBefore)}`)
  if (format.spaceAfter) css.push(`margin-bottom:${pt(format.spaceAfter)}`)
  if (format.indentLeft) css.push(`padding-left:${pt(format.indentLeft)}`)
  if (format.indentRight) css.push(`padding-right:${pt(format.indentRight)}`)
  if (format.indentFirstLine) css.push(`text-indent:${pt(format.indentFirstLine)}`)
  return css.join(';')
}

function blockNode(block: Block): TiptapNode | null {
  switch (block.type) {
    case 'table':
      return block.table ? tableNode(block.table) : null
    case 'image':
      return block.imageDataUrl
        ? paragraphNode({ align: block.imageAlign }, [
            imageNode(block.imageDataUrl, block.imageWidthPx, block.imageHeightPx),
          ])
        : null
    case 'heading': {
      const node = paragraphNode(block.format ?? {}, inlineNodes(block.runs ?? []))
      return {
        ...node,
        type: 'heading',
        attrs: { ...node.attrs, level: Math.min(6, Math.max(1, block.level ?? 1)) },
      }
    }
    case 'paragraph':
    case 'listItem':
      return paragraphNode(block.format ?? {}, inlineNodes(block.runs ?? []))
    default:
      return null
  }
}

function paragraphNode(format: ParaFormat, content: TiptapNode[]): TiptapNode {
  const align = format.align ? ALIGN[format.align] : undefined
  const style = paragraphCss(format)
  const attrs = {
    ...(align && align !== 'left' ? { textAlign: align } : {}),
    ...(style ? { style } : {}),
  }
  return {
    type: 'paragraph',
    ...(Object.keys(attrs).length > 0 ? { attrs } : {}),
    ...(content.length > 0 ? { content } : {}),
  }
}

function imageNode(src: string, width?: number, height?: number): TiptapNode {
  return {
    type: 'image',
    attrs: {
      src,
      ...(width ? { width: Math.round(width) } : {}),
      ...(height ? { height: Math.round(height) } : {}),
    },
  }
}

function inlineNodes(runs: Run[]): TiptapNode[] {
  const out: TiptapNode[] = []
  for (const run of runs) {
    if (run.vanish) continue
    if (run.image?.dataUrl) {
      out.push(imageNode(run.image.dataUrl, run.image.widthPx, run.image.heightPx))
    }
    if (!run.text) continue
    run.text.split('\n').forEach((line, index) => {
      if (index > 0) out.push({ type: 'hardBreak' })
      for (const piece of spacingPieces(line, run)) {
        const marks = runMarks(run, piece.half)

        const last = out[out.length - 1]
        if (last?.type === 'text' && JSON.stringify(last.marks ?? []) === JSON.stringify(marks)) {
          last.text += piece.text
        } else {
          out.push({ type: 'text', text: piece.text, ...(marks.length > 0 ? { marks } : {}) })
        }
      }
    })
  }
  return out
}

const FULL_WIDTH = /[\u1100-\u11ff\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uff60]/

function spacingPieces(text: string, run: Run): Array<{ text: string; half: boolean }> {
  if (!text) return []
  if (!hwpOrigin || !run.charSpacingTwips) return [{ text, half: false }]
  const out: Array<{ text: string; half: boolean }> = []
  for (const ch of text) {
    const half = !FULL_WIDTH.test(ch)
    const last = out[out.length - 1]
    if (last && last.half === half) last.text += ch
    else out.push({ text: ch, half })
  }
  return out
}

function runMarks(run: Run, halfWidth = false): TiptapMark[] {
  const marks: TiptapMark[] = []
  if (run.bold) marks.push({ type: 'bold' })
  if (run.italic) marks.push({ type: 'italic' })
  if (run.underline) marks.push({ type: 'underline' })
  if (run.strike || run.dstrike) marks.push({ type: 'strike' })
  if (run.vertAlign === 'superscript') marks.push({ type: 'superscript' })
  if (run.vertAlign === 'subscript') marks.push({ type: 'subscript' })
  if (run.link?.href) marks.push({ type: 'link', attrs: { href: run.link.href } })
  const style: Record<string, string> = {}
  if (run.color && run.color !== 'auto') style.color = `#${run.color}`
  const font = run.eastAsiaFont ?? run.font
  if (font) style.fontFamily = fontFamilyCss(font)
  if (run.sizeHalfPoints) style.fontSize = `${run.sizeHalfPoints / 2}pt`
  if (run.charSpacingTwips) {

    const twips = hwpOrigin && !halfWidth ? run.charSpacingTwips * 2 : run.charSpacingTwips
    style.letterSpacing = `${Math.round(twips * 5) / 100}pt`
  }
  if (Object.keys(style).length > 0) marks.push({ type: 'textStyle', attrs: style })
  const highlight = run.shading ?? run.highlight
  if (highlight && /^[0-9a-f]{6}$/i.test(highlight)) {
    marks.push({ type: 'highlight', attrs: { color: `#${highlight}` } })
  }
  return marks
}

function tableNode(table: TableModel): TiptapNode {
  const colPx = (table.colWidthsTwips ?? []).map((tw) => Math.max(1, Math.round(tw / TWIPS_PER_PX)))

  const placed = table.rows.map((row) => {
    let col = 0
    return row.map((cell) => {
      const at = col
      col += Math.max(1, cell.colSpan ?? 1)
      return { cell, col: at }
    })
  })
  const rows: TiptapNode[] = placed.map((row, r) => {
    const cells: TiptapNode[] = []
    for (const { cell, col } of row) {
      if (cell.vMerge === 'continue') continue
      let rowspan = 1
      if (cell.vMerge === 'restart') {
        while (
          r + rowspan < placed.length &&
          placed[r + rowspan].some((next) => next.col === col && next.cell.vMerge === 'continue')
        ) {
          rowspan++
        }
      }
      cells.push(cellNode(cell, col, rowspan, colPx))
    }
    return { type: 'tableRow', content: cells.length > 0 ? cells : [emptyCell()] }
  })

  const style =
    table.align === 'right'
      ? 'margin-left:auto;margin-right:0'
      : table.align === 'center'
        ? 'margin-left:auto;margin-right:auto'
        : ''
  return { type: 'table', ...(style ? { attrs: { style } } : {}), content: rows }
}

function cellNode(cell: TableCell, col: number, rowspan: number, colPx: number[]): TiptapNode {
  const colspan = Math.max(1, cell.colSpan ?? 1)
  const widths = colPx.slice(col, col + colspan)
  const content = cellContent(cell)
  return {
    type: 'tableCell',
    attrs: {
      colspan,
      rowspan,
      colwidth: widths.length === colspan ? widths : null,
      ...(cell.fill && /^[0-9a-f]{6}$/i.test(cell.fill)
        ? { backgroundColor: `#${cell.fill}` }
        : {}),
      ...(cellCss(cell) ? { style: cellCss(cell) } : {}),
    },
    content: content.length > 0 ? content : [{ type: 'paragraph' }],
  }
}

function cellCss(cell: TableCell): string {
  const css = cell.borders ? [borderCss(cell.borders)] : []
  if (cell.vAlign === 'center') css.push('vertical-align:middle')
  else if (cell.vAlign === 'bottom') css.push('vertical-align:bottom')
  return css.join(';')
}

const CSS_BORDER: Record<string, string> = {
  dashed: 'dashed',
  dotted: 'dotted',
  double: 'double',
  thinThickSmallGap: 'double',
  thickThinSmallGap: 'double',
}

function borderCss(borders: CellBorders): string {
  const sides = ['top', 'right', 'bottom', 'left'] as const
  return sides
    .map((side) => {
      const line = borders[side]
      if (!line || line.style === 'nil' || line.style === 'none') return `border-${side}:none`
      const px = Math.max(1, Math.round(((line.szEighths ?? 4) / 8) * (96 / 72) * 10) / 10)
      const color = line.color && line.color !== 'auto' ? `#${line.color}` : '#000'
      return `border-${side}:${px}px ${CSS_BORDER[line.style] ?? 'solid'} ${color}`
    })
    .join(';')
}

function cellContent(cell: TableCell): TiptapNode[] {
  const paras: TableParagraph[] =
    cell.richParas ?? cell.paras.map((text) => ({ runs: text ? [{ text }] : [] }))
  const nested = cell.nestedTables ?? []
  const anchors = cell.nestedTableAnchors ?? nested.map(() => paras.length)
  const out: TiptapNode[] = []
  for (let i = 0; i <= paras.length; i++) {
    nested.forEach((table, t) => {
      if (Math.min(anchors[t] ?? paras.length, paras.length) === i) out.push(tableNode(table))
    })
    if (i < paras.length) out.push(paragraphNode(paras[i], inlineNodes(paras[i].runs)))
  }
  return out
}

function emptyCell(): TiptapNode {
  return { type: 'tableCell', attrs: { colspan: 1, rowspan: 1 }, content: [{ type: 'paragraph' }] }
}
