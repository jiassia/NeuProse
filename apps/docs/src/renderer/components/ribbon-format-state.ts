import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { NodeSelection } from '@tiptap/pm/state'
import { isInTable, mergeCells, selectedRect, splitCell } from '@tiptap/pm/tables'
import type { DocDefaults, Run, StyleInfo, TextboxDisplay } from '@neuprose/docx-engine'
import { getActiveSubEditor } from '../editor/active-editor'
import { shapeWrapOf } from '../editor/floating-z-order'
import { selectedBoxIndex } from '../editor/selected-box'
import { tableCellsSelection } from '../editor/table-ops'
import { effectiveBidi, selectionHasBidi } from '../editor/direction'
import {
  effectiveSizeHalfPoints,
  selectedFonts,
  selectedSizeMixed,
} from '../editor/text-style-resolve'
import { textHasCjk } from '../line-metrics'
import { cachedByDoc } from '../doc-cache'

export interface RibbonFormatState {

  doc: PmNode | null
  docEmpty: boolean

  sub: Editor | null
  editable: boolean
  inTable: boolean
  canMergeCells: boolean
  canSplitCell: boolean

  canSplitTable: boolean
  imageSelected: boolean

  inlinePicture: boolean

  pictureBox: boolean
  imageDataUrl: string | null
  imageWrap: string | null
  imageAlign: string | null
  imageWidthPx: number | null
  imageHeightPx: number | null
  imageFlipH: boolean
  imageFlipV: boolean
  imageHasDocxIndex: boolean

  imageKey: number | null
  textboxSelected: boolean
  shapeFill: string | null
  shapeBorderColor: string | null

  shapeBorderWidthPx: number | null
  shapePrst: string | null

  shapeHasText: boolean
  shapeTextBold: boolean
  shapeTextItalic: boolean
  shapeTextUnderline: boolean
  shapeTextColor: string | null
  shapeTextAlign: string | null
  cellKey: number | null
  cellHeightTwips: number | null
  cellWidthPx: number | null
  cellVAlign: string | null
  cellTextDirection: string | null
  bold: boolean
  italic: boolean
  underline: boolean
  strike: boolean
  vertAlign: string | null
  highlight: string | null
  textColor: string | null
  charStyleId: string | null

  paraStyleId: string | null
  fontSizePt: number

  fontSizeMixed: boolean
  fontEastAsia: string | null
  fontLatin: string | null
  fontFamily: string
  headingLevel: number | null
  listBullet: boolean
  listOrdered: boolean
  align: string | null

  bidi: boolean

  selectionBidi: boolean
  lineSpacing: number | null
  shadingFill: string | null
  paraBorders: unknown
  indentLeft: number
  indentRight: number
  spaceBefore: number
  spaceAfter: number
}

export const EMPTY_FORMAT_STATE: RibbonFormatState = {
  doc: null,
  docEmpty: true,
  sub: null,
  editable: false,
  inTable: false,
  canMergeCells: false,
  canSplitCell: false,
  canSplitTable: false,
  imageSelected: false,
  inlinePicture: false,
  pictureBox: false,
  imageDataUrl: null,
  imageWrap: null,
  imageAlign: null,
  imageWidthPx: null,
  imageHeightPx: null,
  imageFlipH: false,
  imageFlipV: false,
  imageHasDocxIndex: false,
  imageKey: null,
  textboxSelected: false,
  shapeFill: null,
  shapeBorderColor: null,
  shapeBorderWidthPx: null,
  shapePrst: null,
  shapeHasText: false,
  shapeTextBold: false,
  shapeTextItalic: false,
  shapeTextUnderline: false,
  shapeTextColor: null,
  shapeTextAlign: null,
  cellKey: null,
  cellHeightTwips: null,
  cellWidthPx: null,
  cellVAlign: null,
  cellTextDirection: null,
  bold: false,
  italic: false,
  underline: false,
  strike: false,
  vertAlign: null,
  highlight: null,
  textColor: null,
  charStyleId: null,
  paraStyleId: null,
  fontSizePt: 11,
  fontSizeMixed: false,
  fontFamily: '',
  fontEastAsia: '',
  fontLatin: '',
  headingLevel: null,
  listBullet: false,
  listOrdered: false,
  align: null,
  bidi: false,
  selectionBidi: false,
  lineSpacing: null,
  shadingFill: null,
  paraBorders: null,
  indentLeft: 0,
  indentRight: 0,
  spaceBefore: 0,
  spaceAfter: 0,
}

const docEmptyOf = cachedByDoc((doc: PmNode) => {
  let empty = true
  doc.descendants((node) => {
    if (!empty) return false
    if (node.isText && node.text?.trim()) empty = false
    else if (node.isLeaf && !node.isText) empty = false
    return empty
  })
  return empty
})

const str = (v: unknown): string | null => (typeof v === 'string' && v !== '' ? v : null)
const num = (v: unknown): number | null => {
  const n = Number(v)
  return Number.isFinite(n) && n !== 0 ? n : null
}

function paraAttrsOf(editor: Editor): Record<string, unknown> {
  if (editor.isActive('docHeading')) return editor.getAttributes('docHeading')
  if (editor.isActive('docListItem')) return editor.getAttributes('docListItem')
  return editor.getAttributes('docParagraph')
}

function shapeTextStateOf(
  box: TextboxDisplay | undefined,
): Pick<
  RibbonFormatState,
  | 'shapeHasText'
  | 'shapeTextBold'
  | 'shapeTextItalic'
  | 'shapeTextUnderline'
  | 'shapeTextColor'
  | 'shapeTextAlign'
> {
  const runs = box && !box.readOnly ? box.paras.flatMap((p) => p.runs) : []
  if (!box || runs.length === 0) {
    return {
      shapeHasText: false,
      shapeTextBold: false,
      shapeTextItalic: false,
      shapeTextUnderline: false,
      shapeTextColor: null,
      shapeTextAlign: null,
    }
  }
  const every = (has: (run: Run) => boolean): boolean => runs.every(has)

  const colorOf = (r: Run): string | null =>
    r.color === 'auto' ? null : (r.color ?? box.textColor ?? null)
  const firstColor = colorOf(runs[0])
  const firstAlign = box.paras[0]?.align ?? null
  return {
    shapeHasText: true,
    shapeTextBold: every((r) => r.bold === true),
    shapeTextItalic: every((r) => r.italic === true),
    shapeTextUnderline: every((r) => r.underline === true),
    shapeTextColor: every((r) => colorOf(r) === firstColor) ? firstColor : null,
    shapeTextAlign: box.paras.every((p) => (p.align ?? null) === firstAlign) ? firstAlign : null,
  }
}

export function computeFormatState(
  editor: Editor | null,
  styles?: Map<string, StyleInfo>,
  docDefaults?: DocDefaults,
): RibbonFormatState {
  if (!editor || editor.isDestroyed) return EMPTY_FORMAT_STATE
  const sub = getActiveSubEditor()
  const ed = sub ?? editor

  const cells = sub ? null : tableCellsSelection(editor.state)
  const tableState = cells ? editor.state.apply(editor.state.tr.setSelection(cells)) : editor.state
  const inTable = !sub && isInTable(tableState)
  let cellKey: number | null = null
  let cellHeightTwips: number | null = null
  let cellWidthPx: number | null = null
  let cellVAlign: string | null = null
  let cellTextDirection: string | null = null
  let canSplitTable = false
  if (inTable) {
    try {
      const rect = selectedRect(tableState)
      const rowNode = rect.table.maybeChild(rect.top)
      const cellPos = rect.map.map[rect.top * rect.map.width + rect.left]
      const cellNode = tableState.doc.nodeAt(rect.tableStart + cellPos)
      const colwidth = (cellNode?.attrs.colwidth as number[] | null) ?? null
      cellKey = rect.tableStart * 100000 + cellPos
      cellHeightTwips = (rowNode?.attrs.heightTwips as number | null) || null
      cellWidthPx = colwidth?.[0] || null
      cellVAlign = (cellNode?.attrs.vAlign as string | null) ?? null
      cellTextDirection = (cellNode?.attrs.textDirection as string | null) ?? null
      canSplitTable = rect.top > 0
    } catch {

    }
  }

  const protAttrs = editor.getAttributes('docProtected')
  const inlinePic = inlinePictureOf(ed)
  const boxes = Array.isArray(protAttrs.textboxes)
    ? (protAttrs.textboxes as TextboxDisplay[])
    : null
  const box = boxes && boxes.length > 0 ? boxes[selectedBoxIndex(editor.state)] : undefined
  const pictureBox = !!box?.picture
  const imageSelected =
    !!inlinePic || pictureBox || (protAttrs.blockType === 'image' && !!protAttrs.imageDataUrl)

  const textAttrs = ed.getAttributes('docTextStyle')
  const fonts = selectedFonts(ed, styles, docDefaults)

  const displayFont = (): string => {
    const { from, to } = ed.state.selection
    const sample =
      from === to
        ? ed.state.doc.textBetween(
            Math.max(0, from - 1),
            Math.min(ed.state.doc.content.size, from + 1),
          )
        : ed.state.doc.textBetween(from, Math.min(to, from + 32), ' ')
    const slot = textHasCjk(sample)
      ? fonts.fontEastAsia === ''
        ? fonts.fontLatin
        : fonts.fontEastAsia
      : fonts.fontLatin
    return slot ?? ''
  }
  const paraAttrs = sub ? ed.getAttributes('docParagraph') : paraAttrsOf(editor)
  const mainPara = paraAttrsOf(editor)

  return {
    doc: editor.state.doc,
    docEmpty: docEmptyOf(editor.state.doc),
    sub,
    editable: editor.isEditable,
    inTable,
    canMergeCells: inTable && !!mergeCells(tableState),
    canSplitCell: inTable && !!splitCell(tableState),
    canSplitTable,
    imageSelected,
    inlinePicture: !!inlinePic,
    pictureBox,
    imageDataUrl: inlinePic
      ? str(inlinePic.dataUrl)
      : pictureBox
        ? str(box?.fillImageDataUrl)
        : imageSelected
          ? str(protAttrs.imageDataUrl)
          : null,
    imageWrap: inlinePic ? str(inlinePic.wrap) : box ? shapeWrapOf(box) : str(protAttrs.imageWrap),
    imageAlign: str(protAttrs.imageAlign),
    imageWidthPx: num(
      inlinePic ? inlinePic.widthPx : pictureBox ? box?.widthPx : protAttrs.imageWidthPx,
    ),
    imageHeightPx: num(
      inlinePic ? inlinePic.heightPx : pictureBox ? box?.heightPx : protAttrs.imageHeightPx,
    ),
    imageFlipH: !!protAttrs.imageFlipH,
    imageFlipV: !!protAttrs.imageFlipV,
    imageHasDocxIndex: protAttrs.docxIndex != null,
    imageKey: imageSelected ? ed.state.selection.from : null,
    textboxSelected: !!box && !pictureBox,
    shapeFill: str(box?.fill),
    shapeBorderColor: str(box?.borderColor),
    shapeBorderWidthPx: num(box?.borderWidthPx),
    shapePrst: str(box?.prst),
    ...shapeTextStateOf(box),
    cellKey,
    cellHeightTwips,
    cellWidthPx,
    cellVAlign,
    cellTextDirection,
    bold: ed.isActive('bold'),
    italic: ed.isActive('italic'),
    underline: ed.isActive('underline'),
    strike: ed.isActive('strike'),
    vertAlign: str(textAttrs.vertAlign),
    highlight: str(textAttrs.highlight),
    textColor: textAttrs.color === 'auto' ? null : str(textAttrs.color),
    charStyleId: str(textAttrs.styleId),
    paraStyleId: str(paraAttrs.styleId),
    fontSizePt: (effectiveSizeHalfPoints(ed, styles, docDefaults) ?? 20) / 2,
    fontSizeMixed: selectedSizeMixed(ed, styles, docDefaults),
    fontFamily: displayFont(),
    ...fonts,
    headingLevel: editor.isActive('docHeading')
      ? Number(editor.getAttributes('docHeading').level ?? 1)
      : null,

    listBullet: sub
      ? paraAttrs.listMarker?.kind === 'bullet'
      : editor.isActive('docListItem', { kind: 'bullet' }),
    listOrdered: sub
      ? paraAttrs.listMarker?.kind === 'ordered'
      : editor.isActive('docListItem', { kind: 'ordered' }),
    align: str(paraAttrs.align),
    bidi: paraAttrs.bidi === true || paraAttrs.bidiInferred === true,
    selectionBidi: effectiveBidi(paraAttrs) || (!sub && selectionHasBidi(editor)),
    lineSpacing: typeof paraAttrs.lineSpacing === 'number' ? paraAttrs.lineSpacing : null,
    shadingFill: str(paraAttrs.shadingFill),
    paraBorders: paraAttrs.borders ?? null,
    indentLeft: Number(mainPara.indentLeft) || 0,
    indentRight: Number(mainPara.indentRight) || 0,
    spaceBefore: Number(mainPara.spaceBefore) || 0,
    spaceAfter: Number(mainPara.spaceAfter) || 0,
  }
}

function inlinePictureOf(ed: Editor): Record<string, unknown> | null {
  const sel = ed.state.selection
  if (!(sel instanceof NodeSelection) || sel.node.type.name !== 'docInlineImage') return null
  const attrs = sel.node.attrs
  return attrs.rule || !attrs.dataUrl ? null : attrs
}
