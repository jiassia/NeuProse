import {
  BaselineOffset,
  CellValueType,
  getDisplayValueFromCell,
  type ICellData,
  type IDocumentData,
  type IStyleData,
  type ITextStyle,
} from '@univerjs/core'
import { SpreadsheetSkeleton } from '@univerjs/engine-render'

export function hasVertAlign(style: IStyleData | null | undefined): boolean {
  return style?.va === BaselineOffset.SUBSCRIPT || style?.va === BaselineOffset.SUPERSCRIPT
}

export function vertAlignRunStyle(style: IStyleData): ITextStyle {
  const run: ITextStyle = {}
  if (style.ff) run.ff = style.ff
  if (style.fs) run.fs = style.fs
  if (style.it) run.it = style.it
  if (style.bl) run.bl = style.bl
  if (style.ul) run.ul = style.ul
  if (style.st) run.st = style.st
  if (style.ol) run.ol = style.ol
  if (style.cl) run.cl = style.cl
  if (style.va) run.va = style.va
  return run
}

function valueTypeOf(cell: ICellData): CellValueType {
  if (cell.t !== undefined && cell.t !== null) return cell.t
  if (typeof cell.v === 'number') return CellValueType.NUMBER
  if (typeof cell.v === 'boolean') return CellValueType.BOOLEAN
  return CellValueType.STRING
}

export function vertAlignTwin(
  cell: ICellData | undefined,
  style: IStyleData | null | undefined,
): ICellData | undefined {
  if (!cell || cell.p || cell.v === null || cell.v === undefined || !style) return undefined
  if (!hasVertAlign(style)) return undefined
  const text = getDisplayValueFromCell(cell)
  if (text.length === 0) return undefined

  const dataStream = `${text.replace(/\r\n?|\n/g, '\r')}\r\n`
  const paragraphs: Array<{ startIndex: number }> = []
  for (let i = 0; i < dataStream.length; i += 1) {
    if (dataStream[i] === '\r') paragraphs.push({ startIndex: i })
  }
  const p: IDocumentData = {
    id: 'rich-cell',
    body: {
      dataStream,
      textRuns: [{ st: 0, ed: dataStream.length - 2, ts: vertAlignRunStyle(style) }],
      paragraphs,
      sectionBreaks: [{ startIndex: dataStream.length - 1 }],
    },

    documentStyle: { renderConfig: { cellValueType: valueTypeOf(cell) } },
  }
  return { ...cell, p }
}

interface SkeletonLike {
  _renderRawFormula?: boolean
  _setFontStylesCache(
    row: number,
    col: number,
    cell: ICellData | undefined,
    style: IStyleData | undefined,
  ): void
}

let installed = false

export function installVertAlignRender(): void {
  if (installed) return
  installed = true
  const proto = SpreadsheetSkeleton.prototype as unknown as SkeletonLike
  const original = proto._setFontStylesCache
  if (typeof original !== 'function') return
  proto._setFontStylesCache = function (this: SkeletonLike, row, col, cell, style) {

    const twin = this._renderRawFormula ? undefined : vertAlignTwin(cell, style)
    original.call(this, row, col, twin ?? cell, style)
  }
}
