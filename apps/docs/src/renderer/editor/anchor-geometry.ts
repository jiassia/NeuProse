import type { HfImage, HfTextBox, TableModel, TextboxDisplay } from '@neuprose/docx-engine'
import { quarterTurnInsetPx } from './image-rotation'

export const EMU_PER_PX = 9525
export const TWIPS_PER_PX = 15

export type AnchorRelH =
  | 'page'
  | 'margin'
  | 'column'
  | 'character'
  | 'leftMargin'
  | 'rightMargin'
  | 'insideMargin'
  | 'outsideMargin'
export type AnchorRelV =
  | 'page'
  | 'margin'
  | 'paragraph'
  | 'line'
  | 'topMargin'
  | 'bottomMargin'
  | 'insideMargin'
  | 'outsideMargin'

export type AnchorSpec = 'left' | 'center' | 'right' | 'inside' | 'outside' | 'top' | 'bottom'
export type AnchorXAlign = 'left' | 'center' | 'right'
export type AnchorYAlign = 'top' | 'center' | 'bottom'
export type AnchorWrap = 'none' | 'behind' | 'square' | 'tight' | 'through' | 'topBottom'
export type AnchorXOrigin = 'page' | 'margin' | 'column' | 'leftMargin' | 'rightMargin'
export type AnchorYOrigin = 'page' | 'margin' | 'paragraph' | 'line' | 'topMargin' | 'bottomMargin'

export interface AnchorInput {

  relH?: AnchorRelH | 'text' | null

  relV?: AnchorRelV | 'text' | null

  xPx?: number | null
  yPx?: number | null

  xSpec?: string | null

  ySpec?: string | null
  widthPx?: number | null
  heightPx?: number | null
  rotDeg?: number | null
  wrap?: AnchorWrap | null

  side?: 'left' | 'right' | null
}

export interface AnchorFrame {
  page?: { w: number; h: number }
  margins?: { left: number; right: number; top: number; bottom: number }

  sectMargins?: { top: number; bottom: number }

  column?: { x: number; w: number }
  paragraph?: { top?: number; indentLeft?: number; indentFirst?: number; lineTop?: number }
  cell?: { x: number; w: number }
  hfStrip?: { top: number; kind: 'header' | 'footer' }
}

export interface AnchorCtx {
  kind: 'body' | 'cell' | 'textbox' | 'hf' | 'nested'
  surface: 'editor' | 'static' | 'measure'
}

export interface ResolvedAnchor {
  xOrigin: AnchorXOrigin
  yOrigin: AnchorYOrigin

  x: number | null

  y: number | null
  xAlign: AnchorXAlign | null
  yAlign: AnchorYAlign | null

  pageRelX: boolean

  pageRelY: boolean

  pageX?: number
  pageY?: number

  box: { w: number; h: number; inset: number }
  wrap: AnchorWrap
  side: 'left' | 'right' | null

  obstacle?: { left: number; top: number; right: number; bottom: number }

  lift?: number
}

const X_ALIGN: Record<string, AnchorXAlign> = {
  left: 'left',
  center: 'center',
  right: 'right',
  inside: 'left',
  outside: 'right',
}
const Y_ALIGN: Record<string, AnchorYAlign> = {
  top: 'top',
  center: 'center',
  bottom: 'bottom',
  inside: 'top',
  outside: 'bottom',
}

export function yAlignOf(spec: string | null | undefined): AnchorYAlign | null {
  return spec ? (Y_ALIGN[spec] ?? null) : null
}

export function xAlignOf(spec: string | null | undefined): AnchorXAlign | null {
  return spec ? (X_ALIGN[spec] ?? null) : null
}

export function alignedOffset(
  align: AnchorXAlign | AnchorYAlign | null,
  span: number,
  size: number,
): number {
  if (align === 'center') return (span - size) / 2
  if (align === 'bottom' || align === 'right') return span - size
  return 0
}

export function xOriginOf(rel: AnchorInput['relH']): AnchorXOrigin {
  switch (rel) {
    case 'page':
    case 'margin':
    case 'leftMargin':
    case 'rightMargin':
      return rel
    case 'insideMargin':
      return 'leftMargin'
    case 'outsideMargin':
      return 'rightMargin'
    default:
      return 'column'
  }
}

export function yOriginOf(rel: AnchorInput['relV']): AnchorYOrigin {
  switch (rel) {
    case 'page':
    case 'margin':
    case 'line':
    case 'topMargin':
    case 'bottomMargin':
      return rel
    case 'insideMargin':
      return 'topMargin'
    case 'outsideMargin':
      return 'bottomMargin'
    default:
      return 'paragraph'
  }
}

export function anchorXBand(origin: AnchorXOrigin, frame: AnchorFrame): [number, number] | null {
  const { page, margins, column } = frame
  switch (origin) {
    case 'page':
      return page ? [0, page.w] : null
    case 'margin':
      if (page && margins) return [margins.left, page.w - margins.right]
      return column ? [column.x, column.x + column.w] : null
    case 'leftMargin':
      return margins ? [0, margins.left] : null
    case 'rightMargin':
      return page && margins ? [page.w - margins.right, page.w] : null
    default:
      return column ? [column.x, column.x + column.w] : null
  }
}

export function anchorYBand(origin: AnchorYOrigin, frame: AnchorFrame): [number, number] | null {
  const { page, margins, paragraph } = frame
  const sect = frame.sectMargins ?? margins
  switch (origin) {
    case 'page':
      return [0, page?.h ?? Number.POSITIVE_INFINITY]
    case 'margin':
      if (!margins) return null
      return [margins.top, page ? page.h - margins.bottom : Number.POSITIVE_INFINITY]
    case 'topMargin':
      return sect ? [0, sect.top] : null
    case 'bottomMargin':
      return page && sect ? [page.h - sect.bottom, page.h] : null
    case 'line':
      return paragraph?.lineTop !== undefined ? [paragraph.lineTop, paragraph.lineTop] : null
    default:
      return paragraph?.top !== undefined ? [paragraph.top, paragraph.top] : null
  }
}

export function resolveAnchor(
  anchor: AnchorInput,
  frame: AnchorFrame,
  _ctx: AnchorCtx,
): ResolvedAnchor {
  const xOrigin = xOriginOf(anchor.relH)
  const yOrigin = yOriginOf(anchor.relV)
  const w = Math.max(0, Number(anchor.widthPx) || 0)
  const h = Math.max(0, Number(anchor.heightPx) || 0)
  const inset = quarterTurnInsetPx(w, h, anchor.rotDeg)
  const xAlign = anchor.xPx == null ? xAlignOf(anchor.xSpec) : null
  const yAlign = anchor.yPx == null ? yAlignOf(anchor.ySpec) : null
  const out: ResolvedAnchor = {
    xOrigin,
    yOrigin,
    x: anchor.xPx ?? null,
    y: anchor.yPx ?? null,
    xAlign,
    yAlign,
    pageRelX: xOrigin !== 'column',
    pageRelY:
      yOrigin === 'page' ||
      yOrigin === 'margin' ||
      yOrigin === 'topMargin' ||
      yOrigin === 'bottomMargin',
    box: { w, h, inset },
    wrap: anchor.wrap ?? 'none',
    side: anchor.side ?? null,
  }
  const bx = anchorXBand(xOrigin, frame)
  if (bx) out.pageX = bx[0] + (out.x ?? alignedOffset(xAlign, bx[1] - bx[0], w))
  const by = anchorYBand(yOrigin, frame)
  if (by && (out.y != null || Number.isFinite(by[1]))) {
    out.pageY = by[0] + (out.y ?? alignedOffset(yAlign, by[1] - by[0], h))
  }
  if (
    out.pageX !== undefined &&
    out.pageY !== undefined &&
    out.wrap !== 'none' &&
    out.wrap !== 'behind'
  ) {

    out.obstacle = {
      left: out.pageX + inset,
      top: out.pageY - inset,
      right: out.pageX + w - inset,
      bottom: out.pageY + h + inset,
    }
  }
  if (out.pageRelY && out.pageY !== undefined && frame.paragraph?.top !== undefined) {
    out.lift = Math.min(0, out.pageY - frame.paragraph.top)
  }
  return out
}

const SIDE_WRAP_RE = /^(square|tight|through)-(left|right)$/

export function runPictureAnchor(attrs: Record<string, unknown>): AnchorInput {
  const wrap = attrs.wrap as string | null
  const side = SIDE_WRAP_RE.exec(wrap ?? '')
  return {
    relH: (attrs.relH as AnchorRelH | null) ?? null,
    relV: (attrs.relV as AnchorRelV | null) ?? null,
    xPx: attrs.offsetXEmu != null ? Number(attrs.offsetXEmu) / EMU_PER_PX : null,
    yPx: attrs.offsetYEmu != null ? Number(attrs.offsetYEmu) / EMU_PER_PX : null,
    xSpec: (attrs.posH as string | null) ?? null,
    ySpec: (attrs.posV as string | null) ?? null,
    widthPx: Number(attrs.widthPx) || 0,
    heightPx: Number(attrs.heightPx) || 0,
    rotDeg: attrs.rotDeg as number | null,
    wrap:
      wrap === 'front'
        ? 'none'
        : wrap === 'behind' || wrap === 'topBottom'
          ? wrap
          : side
            ? (side[1] as AnchorWrap)
            : null,
    side: side ? (side[2] as 'left' | 'right') : null,
  }
}

export function blockPictureAnchor(attrs: Record<string, unknown>): AnchorInput {
  const wrap = attrs.imageWrap as string | null
  const side = SIDE_WRAP_RE.exec(wrap ?? '')
  return {
    relH: (attrs.imageRelH as AnchorRelH | null) ?? null,
    relV: (attrs.imageRelV as AnchorRelV | null) ?? null,
    xPx: attrs.imageOffsetXEmu != null ? Number(attrs.imageOffsetXEmu) / EMU_PER_PX : null,
    yPx: attrs.imageOffsetYEmu != null ? Number(attrs.imageOffsetYEmu) / EMU_PER_PX : null,
    xSpec: (attrs.imagePosH as string | null) ?? null,
    ySpec: (attrs.imagePosV as string | null) ?? null,
    widthPx: Number(attrs.imageWidthPx) || 0,
    heightPx: Number(attrs.imageHeightPx) || 0,
    rotDeg: attrs.imageRotDeg as number | null,
    wrap:
      wrap === 'front'
        ? 'none'
        : wrap === 'behind' || wrap === 'topBottom'
          ? wrap
          : side
            ? (side[1] as AnchorWrap)
            : null,
    side: side ? (side[2] as 'left' | 'right') : null,
  }
}

export function tableFloatAnchor(
  pos:
    | NonNullable<TableModel['floatPos']>
    | {
        tblFloatXTwips?: unknown
        tblFloatYTwips?: unknown
        tblFloatHorzAnchor?: unknown
        tblFloatVertAnchor?: unknown
        tblFloatXSpec?: unknown
        tblFloatYSpec?: unknown
      },
  side: 'left' | 'right' | null,
  widthPx = 0,
): AnchorInput {
  const p = pos as Record<string, unknown>
  const model = 'xTwips' in p || 'yTwips' in p
  const xT = model ? p.xTwips : p.tblFloatXTwips
  const yT = model ? p.yTwips : p.tblFloatYTwips
  const xSpec = (model ? p.xSpec : p.tblFloatXSpec) as string | null | undefined
  const ySpec = (model ? p.ySpec : p.tblFloatYSpec) as string | null | undefined
  return {
    relH: ((model ? p.horzAnchor : p.tblFloatHorzAnchor) as AnchorInput['relH']) ?? null,
    relV: ((model ? p.vertAnchor : p.tblFloatVertAnchor) as AnchorInput['relV']) ?? null,
    xPx: xSpec ? null : xT != null ? (Number(xT) || 0) / TWIPS_PER_PX : null,
    yPx: ySpec ? null : yT != null ? (Number(yT) || 0) / TWIPS_PER_PX : null,
    xSpec: xSpec ?? null,
    ySpec: ySpec ?? null,
    widthPx,
    wrap: 'square',
    side,
  }
}

export function hfFloatAnchor(img: HfImage | HfTextBox): AnchorInput {
  return {
    relH: img.posHRel ?? null,
    relV: img.posVRel ?? null,
    xPx: img.posXPx ?? null,
    yPx: img.posYPx ?? null,
    xSpec: img.posH ?? null,
    ySpec: img.posV ?? null,
    widthPx: img.widthPx ?? 0,
    heightPx: img.heightPx ?? 0,
    wrap:
      'behind' in img && img.behind
        ? 'behind'
        : (((img as HfImage).wrap as AnchorWrap | undefined) ?? 'none'),
  }
}

export function textboxAnchor(box: TextboxDisplay): AnchorInput {
  return {
    relH: box.pageRelX ? (box.pageRelXFrom ?? 'margin') : null,
    relV: box.pageRelV ? (box.pageRelVFrom ?? 'margin') : null,
    xPx: box.offsetXEmu != null ? box.offsetXEmu / EMU_PER_PX : null,
    yPx: box.offsetYEmu != null ? box.offsetYEmu / EMU_PER_PX : null,
    widthPx: box.widthPx ?? 0,
    heightPx: box.heightPx ?? 0,
    rotDeg: box.rotDeg ?? null,
    wrap: box.behind
      ? 'behind'
      : box.wrapSides
        ? 'square'
        : box.bandTopPx !== undefined
          ? 'topBottom'
          : 'none',
  }
}

export interface TableFloatInput {
  anchor: AnchorInput
  side: 'left' | 'right'

  widthPx: number

  distance: { top: number; right: number; bottom: number; left: number }

  hasX: boolean

  xPx: number

  pctWidth?: boolean
  centerMargin?: string | null

  indentTwips?: number
}

export interface TableFloatPlacement {
  geom: ResolvedAnchor

  pageRelV: boolean
  styles: string[]
  data: Record<string, string>
}

export function tableFloatDistancePx(
  distance: Partial<Record<'top' | 'right' | 'bottom' | 'left', number>> | null | undefined,
): TableFloatInput['distance'] {
  const px = (twips: unknown) => Math.max(0, (Number(twips) || 0) / TWIPS_PER_PX)
  return {
    top: px(distance?.top),
    right: px(distance?.right),
    bottom: px(distance?.bottom),
    left: px(distance?.left),
  }
}

const fx = (n: number) => n.toFixed(1)

export function tableFloatCss(input: TableFloatInput, ctx: AnchorCtx): TableFloatPlacement {
  const geom = resolveAnchor(input.anchor, {}, ctx)
  const { side, widthPx, distance } = input
  const y = geom.y ?? 0
  const styles: string[] = []
  const data: Record<string, string> = {}
  if (ctx.kind === 'nested') {
    const x = geom.x ?? 0

    styles.push(`float:${side}`)
    const top = Math.max(0, y)
    if (top > 0) {
      styles.push(`margin-top:${fx(top)}px`)

      styles.push(`shape-outside:inset(${fx(top)}px 0 0 0)`)
    }

    if (geom.xAlign === 'center' && widthPx > 0)
      styles.push(`margin-left:calc((100% - ${fx(widthPx)}px) / 2)`)
    else if (!geom.xAlign && x > 0 && side === 'left') styles.push(`margin-left:${fx(x)}px`)
    const textSide = side === 'left' ? 'right' : 'left'
    if (distance[textSide]) styles.push(`margin-${textSide}:${fx(distance[textSide])}px`)
    if (distance.bottom) styles.push(`margin-bottom:${fx(distance.bottom)}px`)
    return { geom, pageRelV: false, styles, data }
  }

  const vSpec = geom.yAlign
  const pageRelV = geom.pageRelY && (geom.y != null || vSpec !== null)
  if (pageRelV) {
    data['data-tblp-vy'] = fx(vSpec ? 0 : y)
    data['data-tblp-vanchor'] = geom.yOrigin
    if (vSpec) data['data-tblp-vspec'] = vSpec
    styles.push('margin-top:var(--tblp-dy,0px)')

    styles.push('shape-outside:inset(var(--tblp-dy,0px) 0 0 0)')
  }
  const top = pageRelV ? 0 : y + distance.top
  if (top) styles.push(`margin-top:${fx(top)}px`)

  if (!pageRelV && y >= 16) styles.push(`shape-outside:inset(${fx(y)}px 0 0 0)`)
  if (distance.bottom) styles.push(`margin-bottom:${fx(distance.bottom)}px`)

  const fromPageEdge = geom.xOrigin === 'page'
  const xSpec = input.anchor.xSpec ?? null
  const x = input.xPx
  const xExpr = fromPageEdge ? `calc(${fx(x)}px - var(--doc-margin-left,0px))` : `${fx(x)}px`
  if (side === 'left') {
    if (geom.xAlign === 'left' && fromPageEdge) {

      styles.push('margin-left:calc(0px - var(--doc-margin-left,0px))')
    } else if (geom.xAlign === 'center' && fromPageEdge && widthPx > 0) {

      styles.push(
        `margin-left:calc((var(--doc-content-w,100%) + var(--doc-margin-left,0px) + var(--doc-margin-right,0px) - ${fx(widthPx)}px) / 2 - var(--doc-margin-left,0px))`,
      )
    } else if (xSpec === 'center' && input.centerMargin) {
      styles.push(input.centerMargin)
    } else if (xSpec === 'center' && widthPx > 0 && !input.pctWidth) {
      styles.push(`margin-left:max(0px,calc((var(--doc-content-w,100%) - ${fx(widthPx)}px) / 2))`)
    } else if (xSpec === null && (x || fromPageEdge)) {

      const capped =
        widthPx > 0
          ? `min(${xExpr},max(0px,calc(var(--doc-content-w,100%) - ${fx(widthPx)}px)))`
          : xExpr

      const floor = fromPageEdge ? 'calc(0px - var(--doc-margin-left,0px))' : '0px'
      styles.push(`margin-left:max(${floor},${capped})`)
    } else if (xSpec === null && geom.xOrigin === 'margin' && (input.indentTwips ?? 0) < 0) {
      styles.push(`margin-left:${fx((input.indentTwips ?? 0) / TWIPS_PER_PX)}px`)
    }
    if (distance.right) styles.push(`margin-right:${fx(distance.right)}px`)
  } else {
    if (distance.left) styles.push(`margin-left:${fx(distance.left)}px`)
    if (geom.xAlign === 'right') {

      if (fromPageEdge) styles.push('margin-right:calc(0px - var(--doc-margin-right,0px))')
    } else if (input.hasX && widthPx > 0) {
      styles.push(
        `margin-right:max(0px,calc(var(--doc-content-w,100%) - ${xExpr} - ${fx(widthPx)}px))`,
      )
    }
  }
  return { geom, pageRelV, styles, data }
}

export function tableFloatInlineLeftCss(attrs: Record<string, unknown>): string | null {
  if (!attrs.tblFloatSuppressed || attrs.tblFloatXSpec || attrs.tblFloatXTwips == null) return null
  const x = (Number(attrs.tblFloatXTwips) || 0) / TWIPS_PER_PX

  if (attrs.tblFloatHorzAnchor !== 'page') return x > 0 ? `${fx(x)}px` : null
  return `calc(${fx(x)}px - var(--doc-margin-left,0px))`
}

export function tableFloatSideRoom(
  pos: NonNullable<TableModel['floatPos']> | undefined,
  gridTwips: number,
  fitTwips: number | null,
): { roomTwips: number; leftEdge: boolean } | null {
  if (fitTwips == null) return null
  const floatX = pos?.xTwips ?? 0
  const span =
    (pos?.horzAnchor === 'page' ? 0 : floatX) + gridTwips + (pos?.distanceTwips?.right ?? 0)

  const rightKeyword = pos?.xSpec === 'right' || pos?.xSpec === 'outside'
  return {
    roomTwips: fitTwips - span,
    leftEdge: !rightKeyword && (pos?.horzAnchor === 'page' ? floatX <= 1440 : floatX <= 720),
  }
}

export interface PageRelVTarget {

  yPx: number

  band: 'page' | 'margin' | 'topMargin' | 'bottomMargin'
  spec: AnchorYAlign | null
}

export function pageRelVTarget(geom: ResolvedAnchor): PageRelVTarget | null {
  if (!geom.pageRelY || (geom.y == null && geom.yAlign === null)) return null
  return {
    yPx: geom.y ?? 0,
    band: geom.yOrigin as PageRelVTarget['band'],
    spec: geom.yAlign,
  }
}

export interface TableFloatFacts {

  floated: boolean
  pageRelV: PageRelVTarget | null

  liftPx: number

  pushWhole: boolean
}

const round1 = (n: number) => Math.round(n * 10) / 10

export function tableFloatFacts(attrs: Record<string, unknown>, ctx: AnchorCtx): TableFloatFacts {
  const side = attrs.tblFloat === 'left' || attrs.tblFloat === 'right' ? attrs.tblFloat : null
  const floated = !attrs.tblFloatSuppressed && side !== null
  const vertAnchor = (attrs.tblFloatVertAnchor as string | null | undefined) ?? 'text'
  const yTwips = Number(attrs.tblFloatYTwips) || 0
  const textY = vertAnchor === 'text' ? yTwips : 0
  const distance = attrs.tblFloatDistance as Record<string, number> | null
  let pageRelV: PageRelVTarget | null = null
  if (floated) {
    const widthPx = Number(attrs.widthPx) || Number(attrs.tblFloatWidthPx) || 0
    pageRelV = pageRelVTarget(resolveAnchor(tableFloatAnchor(attrs, side, widthPx), {}, ctx))
  }
  return {
    floated,
    pageRelV,
    liftPx: attrs.tblFloatSuppressed && textY < 0 ? round1(-textY / TWIPS_PER_PX) : 0,
    pushWhole:
      !!attrs.tblFloatSource &&
      vertAnchor === 'text' &&
      yTwips >= 0 &&
      (Number(distance?.top) || 0) > 0,
  }
}

export interface PictureBlockFacts {

  pageRelV: PageRelVTarget | null

  banded: boolean
}

export function pictureBlockFacts(
  attrs: Record<string, unknown>,
  ctx: AnchorCtx,
): PictureBlockFacts {
  const wrap = attrs.imageWrap as string | null
  const banded =
    attrs.imageBand === true &&
    /-(?:left|right)$/.test(String(wrap ?? '')) &&
    attrs.imageOffsetXEmu != null &&
    (Number(attrs.imageHeightPx) || 0) > 0
  const inFlowWrap = !!wrap && wrap !== 'front' && wrap !== 'behind' && !banded
  const pageRelV = inFlowWrap
    ? pageRelVTarget(resolveAnchor(blockPictureAnchor(attrs), {}, ctx))
    : null
  return { pageRelV, banded }
}
