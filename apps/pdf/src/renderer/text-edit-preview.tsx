import { Fragment } from 'react'
import type { CSSProperties, ReactNode } from 'react'
import { pdfRectToCss, pdfToView } from './annotations'
import type { PageGeom } from './annotations'
import { colorSegments, decodeStyle, encodeStyle, runsToColors } from './color-runs'
import type { CharStyle } from './color-runs'
import type { DocFontStyle } from './doc-font'
import { EDIT_FONTS, SYNTHETIC_BOLD_STROKE_EM } from '../shared/ipc'
import type { TextEditInput, TextEditValidation, TextInsertInput } from '../shared/ipc'
import type { TextBlock } from './text-block'
import { joinBlockLines } from './text-wrap'

export const EDIT_FONT_BY_ID = new Map<string, (typeof EDIT_FONTS)[number]>(
  EDIT_FONTS.map((f) => [f.id, f]),
)

let measureCtx: CanvasRenderingContext2D | null = null

export function measureTextWidth(text: string, font: string): number {
  measureCtx ??= document.createElement('canvas').getContext('2d')
  if (!measureCtx) return 0
  measureCtx.font = font
  return measureCtx.measureText(text).width
}

export const rgbToHex = (c: readonly [number, number, number]): string =>
  `#${c
    .map((v) =>
      Math.round(v * 255)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')}`
export const hexToRgb = (hex: string): [number, number, number] => [
  parseInt(hex.slice(1, 3), 16) / 255,
  parseInt(hex.slice(3, 5), 16) / 255,
  parseInt(hex.slice(5, 7), 16) / 255,
]

export const hexTo255 = (hex: string): [number, number, number] => [
  parseInt(hex.slice(1, 3), 16),
  parseInt(hex.slice(3, 5), 16),
  parseInt(hex.slice(5, 7), 16),
]
const luminance = ([r, g, b]: readonly [number, number, number]): number =>
  (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255
export const rgb255ToHex = (c: readonly [number, number, number]): string =>
  `#${c
    .map((v) =>
      Math.max(0, Math.min(255, Math.round(v)))
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')}`

export const styleRunsToKeyRuns = (
  runs: NonNullable<TextEditInput['styleRuns']>,
): { start: number; end: number; color: string }[] =>
  runs.map((r) => ({
    start: r.start,
    end: r.end,
    color: encodeStyle({
      color: r.color ? rgb255ToHex(r.color) : undefined,
      font: r.font,
      size: r.size,
      bold: r.bold,
      italic: r.italic,
    }),
  }))

export const boldCss = (
  bold: boolean | undefined,
  explicitFont: boolean,
  baseWeight?: number,
): CSSProperties => {
  if (bold === undefined) return {}
  if (!bold) return { fontWeight: 400, WebkitTextStroke: '0' }
  if (explicitFont) return { fontWeight: 700 }
  if (baseWeight && baseWeight >= 600) return { fontWeight: baseWeight }
  return { WebkitTextStroke: `${SYNTHETIC_BOLD_STROKE_EM}em currentColor` }
}

export const boldToken = (bold: boolean | undefined, explicitFont: boolean, baseWeight?: number) =>
  bold && explicitFont ? 'bold' : baseWeight ? String(baseWeight) : ''

export const styleSegCss = (s: CharStyle, scale: number, draftFont?: string): CSSProperties => ({
  ...(s.color ? { color: s.color } : {}),
  ...(s.font ? { fontFamily: EDIT_FONT_BY_ID.get(s.font)?.css } : {}),
  ...(s.size !== undefined ? { fontSize: s.size * scale * 0.92 } : {}),
  ...boldCss(s.bold, !!(s.font ?? draftFont)),
  ...(s.italic !== undefined ? { fontStyle: s.italic ? 'italic' : 'normal' } : {}),
})

export const keyRunsToStyleRuns = (
  runs: { start: number; end: number; color: string }[],
): NonNullable<TextEditInput['styleRuns']> =>
  runs.map((r) => {
    const s = decodeStyle(r.color)
    return {
      start: r.start,
      end: r.end,
      color: s.color ? hexTo255(s.color) : undefined,
      font: s.font,
      size: s.size,
      bold: s.bold,
      italic: s.italic,
    }
  })

export interface LocalTextEdit {
  id: string
  input: TextEditInput

  cover?: [number, number, number, number]

  baseInk?: string

  baseFont?: DocFontStyle

  paper?: string

  moveBy?: [number, number]
}

export const blockRectKey = (r: readonly number[]): string => r.map((v) => v.toFixed(2)).join(',')

export const textEraseProbe = (
  pageIndex: number,
  rect: [number, number, number, number],
  oldText: string,
  fontSize: number,
): TextEditInput => ({ pageIndex, rect, oldText, newText: '', fontSize })

export const textEraseKey = (p: TextEditInput): string =>
  `${p.pageIndex}|${blockRectKey(p.rect)}|${p.oldText}`

export const paperCss = (erased: boolean, paper: string | undefined): CSSProperties =>
  erased ? { background: 'transparent' } : paper ? { background: paper } : {}

export const shiftRect = (
  r: readonly [number, number, number, number],
  d: readonly [number, number],
): [number, number, number, number] => [r[0] + d[0], r[1] + d[1], r[2] + d[0], r[3] + d[1]]

export const blockMoveInput = (
  origIdx: number,
  block: TextBlock,
  d: readonly [number, number],
): TextEditInput => {
  const lines = block.lines.map((l) => l.text)
  const oldText = joinBlockLines(lines)
  return {
    pageIndex: origIdx,
    rect: [...block.rect],
    oldText,
    newText: lines.join('\n'),
    fontSize: block.fontSize,
    origin: [block.rect[0] + d[0], block.lines[0]!.y + d[1]],
    lineLeading: block.lineHeight,
    align: block.align !== 'left' ? block.align : undefined,
    blockSource: oldText,
    translate: [d[0], d[1]],
  }
}

export const shiftPendingEdit = (
  te: LocalTextEdit,
  block: TextBlock,
  d: readonly [number, number],
): LocalTextEdit => {
  const input = { ...te.input }
  if (input.origin) {
    input.origin = [input.origin[0] + d[0], input.origin[1] + d[1]]
  } else if (!input.translate) {

    const cy = (input.rect[1] + input.rect[3]) / 2
    const row = block.lines.find((l) => cy >= l.rect[1] && cy <= l.rect[3])
    input.origin = [input.rect[0] + d[0], (row?.y ?? input.rect[1] + input.fontSize * 0.2) + d[1]]
    input.lineLeading ??= block.lineHeight
  }
  if (input.translate) input.translate = [input.translate[0] + d[0], input.translate[1] + d[1]]
  return {
    ...te,
    input,
    moveBy: [(te.moveBy?.[0] ?? 0) + d[0], (te.moveBy?.[1] ?? 0) + d[1]],
  }
}

const isBlockEdit = (e: LocalTextEdit): boolean => e.input.blockSource !== undefined

export const isBlockEditOf = (te: LocalTextEdit, block: TextBlock): boolean =>
  isBlockEdit(te) && blockRectKey(te.input.rect) === blockRectKey(block.rect)

export const editCarriesBlock = (te: LocalTextEdit, block: TextBlock): boolean => {
  const squash = (t: string) => t.replace(/\s+/g, '')
  return (
    isBlockEditOf(te, block) ||
    squash(te.input.oldText) === squash(joinBlockLines(block.lines.map((l) => l.text)))
  )
}

export const resolveTextEdit = (
  edits: LocalTextEdit[],
  input: TextEditInput,
):
  | { input: TextEditInput; replaces: LocalTextEdit[]; moveBy?: [number, number] }
  | { reason: string } => {
  const key = blockRectKey(input.rect)
  const inside = (r: readonly number[], of: readonly number[]) => {
    const cx = (r[0]! + r[2]!) / 2
    const cy = (r[1]! + r[3]!) / 2
    return cx >= of[0]! && cx <= of[2]! && cy >= of[1]! && cy <= of[3]!
  }
  const onPage = edits.filter((e) => e.input.pageIndex === input.pageIndex)
  if (input.origin === undefined) {
    const blocker = onPage.find(
      (e) =>
        isBlockEdit(e) && (blockRectKey(e.input.rect) === key || inside(input.rect, e.input.rect)),
    )
    if (blocker) {
      return {
        reason:
          'the paragraph containing this text already has a pending move or rewrite; use edit_block on the whole paragraph (its pending position is kept)',
      }
    }
    return { input, replaces: [] }
  }
  const owner = onPage.find((e) => isBlockEdit(e) && blockRectKey(e.input.rect) === key)
  const embedded = onPage.filter((e) => !isBlockEdit(e) && inside(e.input.rect, input.rect))
  const replaces = owner ? [owner, ...embedded] : embedded
  const moveBy = replaces.find((e) => e.moveBy)?.moveBy
  return {
    input: moveBy
      ? { ...input, origin: [input.origin[0] + moveBy[0], input.origin[1] + moveBy[1]] }
      : input,
    replaces,
    moveBy,
  }
}

export const patchPendingEdits = (
  prev: LocalTextEdit[],
  te: LocalTextEdit,
  remove: ReadonlySet<string> = new Set(),
  mode: 'upsert' | 'replace' = 'upsert',
): LocalTextEdit[] => {
  const present = prev.some((e) => e.id === te.id)
  if (!present && mode === 'replace') return prev
  const kept = prev.filter((e) => e.id === te.id || !remove.has(e.id))
  return present ? kept.map((e) => (e.id === te.id ? te : e)) : [...kept, te]
}

export interface LocalTextInsert {
  id: string
  input: TextInsertInput
}

export const unionCover = (
  rect: readonly [number, number, number, number],
  cover: readonly [number, number, number, number] | undefined,
): [number, number, number, number] =>
  cover
    ? [
        Math.min(rect[0], cover[0]),
        Math.min(rect[1], cover[1]),
        Math.max(rect[2], cover[2]),
        Math.max(rect[3], cover[3]),
      ]
    : [rect[0], rect[1], rect[2], rect[3]]

export const inflateCss = (
  b: { left: number; top: number; width: number; height: number },
  p: number,
) => ({
  left: b.left - p,
  top: b.top - p,
  width: b.width + 2 * p,
  height: b.height + 2 * p,
})

export const textInsertPreviewStyle = (
  insert: LocalTextInsert,
  geom: PageGeom,
  scale: number,
): CSSProperties => {
  const [vx, vy] = pdfToView(geom, insert.input.origin[0], insert.input.origin[1])
  const align = insert.input.align ?? 'left'
  const style: CSSProperties = {
    left: vx * scale,
    top: (vy - insert.input.fontSize) * scale,
    fontSize: insert.input.fontSize * scale * 0.92,
    lineHeight: insert.input.lineLeading ? `${insert.input.lineLeading * scale}px` : 1.2,
    color: `rgb(${insert.input.color.join(', ')})`,
    whiteSpace: 'pre',
    transform:
      align === 'center' ? 'translateX(-50%)' : align === 'right' ? 'translateX(-100%)' : undefined,
    textAlign: align,
  }
  if (insert.input.font) style.fontFamily = EDIT_FONT_BY_ID.get(insert.input.font)?.css
  if (insert.input.bold) Object.assign(style, boldCss(true, !!insert.input.font))
  if (insert.input.italic) style.fontStyle = 'italic'
  return style
}

export const textEditPreviewParts = (
  te: LocalTextEdit,
  geom: PageGeom,
  scale: number,
  erased = false,
): { style: CSSProperties; coverStyle: CSSProperties | null } => {
  const fs = (te.input.newFontSize ?? te.input.fontSize) * scale * 0.92
  const lineCount = te.input.newText.split('\n').length
  const leadPx = te.input.lineLeading ? te.input.lineLeading * scale : fs * 1.2
  const style: CSSProperties = {

    ...pdfRectToCss(geom, te.moveBy ? shiftRect(te.input.rect, te.moveBy) : te.input.rect, scale),
    fontSize: fs,
    ...(te.input.lineLeading ? { lineHeight: `${leadPx}px` } : {}),
    ...paperCss(erased, te.paper),
  }
  if (te.input.newColor) {
    style.color = `rgb(${te.input.newColor.join(', ')})`
  } else if (te.baseInk) {
    style.color = te.baseInk
  }
  const baseF = te.input.newFont ? undefined : te.baseFont
  if (te.input.newFont) {
    style.fontFamily = EDIT_FONT_BY_ID.get(te.input.newFont)?.css
  } else if (baseF) {

    style.fontFamily = baseF.css
  }
  if (te.input.newBold) Object.assign(style, boldCss(true, !!te.input.newFont, baseF?.weight))
  else if (baseF?.weight) style.fontWeight = baseF.weight
  if (te.input.newItalic) style.fontStyle = 'italic'
  else if (baseF?.italic) style.fontStyle = 'italic'
  if (lineCount > 1) {

    style.height = lineCount * leadPx
    style.lineHeight = te.input.lineLeading ? `${leadPx}px` : 1.2
    style.alignItems = 'flex-start'
  } else if (typeof style.height === 'number' && fs + 2 > style.height) {

    const grown = Math.ceil(fs) + 2
    style.top = (style.top as number) - (grown - style.height)
    style.height = grown
    style.alignItems = 'flex-end'
  }

  const previewFont = [
    te.input.newItalic || baseF?.italic ? 'italic' : '',
    boldToken(te.input.newBold, !!te.input.newFont, baseF?.weight),
    `${fs}px`,
    (te.input.newFont && EDIT_FONT_BY_ID.get(te.input.newFont)?.css) ||
      baseF?.css ||
      getComputedStyle(document.body).fontFamily,
  ]
    .filter(Boolean)
    .join(' ')
  const widest = Math.max(
    ...te.input.newText.split('\n').map((l) => measureTextWidth(l, previewFont)),
  )
  if (typeof style.width === 'number' && widest > style.width) {
    style.width = widest + 2
  }
  if (te.input.align) {

    style.textAlign = te.input.align
    if (te.input.align === 'center') style.justifyContent = 'center'
    if (te.input.align === 'right') style.justifyContent = 'flex-end'
  }
  const coverStyle =
    te.cover && !erased
      ? {
          ...inflateCss(pdfRectToCss(geom, unionCover(te.input.rect, te.cover), scale), 1.5),
          ...paperCss(false, te.paper),
        }
      : null
  return { style, coverStyle }
}

export const textEditPreviewContent = (te: LocalTextEdit, scale: number): ReactNode =>
  (te.input.styleRuns ?? te.input.colorRuns)?.length ? (

    <span>
      {colorSegments(
        te.input.newText,
        runsToColors(
          te.input.newText.length,
          styleRunsToKeyRuns(te.input.styleRuns ?? te.input.colorRuns ?? []),
        ),
      ).map((seg, i) => {
        if (!seg.color) return <Fragment key={i}>{seg.text}</Fragment>
        const s = decodeStyle(seg.color)
        return (
          <span key={i} style={styleSegCss(s, scale, te.input.newFont)}>
            {seg.text}
          </span>
        )
      })}
    </span>
  ) : (
    te.input.newText
  )

export interface TextDraft {
  origIdx: number
  rect: [number, number, number, number]
  oldText: string
  fontSize: number
  value: string

  size?: number

  color?: string

  charStyles?: string[]

  seedStyleRuns?: { start: number; end: number; color: string }[]

  seedInk?: string

  seedFont?: DocFontStyle

  paper?: string

  font?: string

  bold?: true
  italic?: true
  editId?: string

  foldedIds?: string[]

  foldBase?: string

  foldStyles?: string[]

  cover?: [number, number, number, number]

  block?: {
    leftPt: number
    firstBaseline: number
    widthPt: number
    lineHeight: number
    align: 'left' | 'center' | 'right'
    bottomPt: number
  }

  moveBy?: [number, number]
}

export const draftOwnedEditIds = (
  d: Pick<TextDraft, 'editId' | 'foldedIds'> | null,
): ReadonlySet<string> =>
  new Set(d ? [d.editId, ...(d.foldedIds ?? [])].filter((id) => id !== undefined) : [])

export const previewsTextEdit = (
  te: LocalTextEdit,
  pageIndex: number,
  draftOwned: ReadonlySet<string>,
): boolean => te.input.pageIndex === pageIndex && !draftOwned.has(te.id)

export const seedDraftColors = (d: TextDraft, v: TextEditValidation): TextDraft => {
  let next = d

  if (v.baseColor && !next.color && !next.seedInk) {
    const paper = next.paper ? hexTo255(next.paper) : ([255, 255, 255] as const)
    if (Math.abs(luminance(v.baseColor) - luminance(paper)) > 0.15)
      next = { ...next, seedInk: rgb255ToHex(v.baseColor) }
  }
  if (!v.colorRuns || v.colorRuns.length === 0) return next
  if (next.charStyles || next.seedStyleRuns || next.value !== next.oldText) return next
  const keyRuns = v.colorRuns.map((r) => ({
    start: r.start,
    end: r.end,
    color: encodeStyle({ color: rgb255ToHex(r.color) }),
  }))
  return {
    ...next,
    charStyles: runsToColors(next.oldText.length, keyRuns),
    seedStyleRuns: keyRuns,
  }
}
