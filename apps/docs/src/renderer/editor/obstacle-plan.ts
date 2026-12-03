import type { TextboxDisplay } from '@neuprose/docx-engine'
import type { BlockPlan, PlanDiff, PlanOf } from '../pagination-plan'
import type { BlockBox } from '../pagination-types'
import { resolveAnchor, textboxAnchor, type AnchorCtx } from './anchor-geometry'
import { quarterTurnInsetPx } from './image-rotation'

const CTX: AnchorCtx = { kind: 'body', surface: 'measure' }

const BOX_MARGIN_TOP_PX = 2

export interface ColumnBox {
  w: number
  marginLeft: number
  marginRight: number
}

export interface ObstacleBox {
  x: number
  y: number
  w: number

  h?: number
  rotDeg?: number

  dist: [number, number, number, number]

  pageRelV: boolean
}

export interface ObstacleFacts {

  sides: ObstacleBox[]

  allSides: boolean
  bandKeep: boolean

  bands: Array<[number, number]>
}

export function textboxBandBottom(box: TextboxDisplay, height = box.heightPx): number {
  if (box.bandTopPx !== undefined && height !== undefined) {

    return box.bandTopPx + height + quarterTurnInsetPx(box.widthPx ?? 0, height, box.rotDeg)
  }
  return box.bandBottomPx ?? 0
}

export function textboxBandTop(box: TextboxDisplay, height = box.heightPx): number {
  return (box.bandTopPx ?? 0) - quarterTurnInsetPx(box.widthPx ?? 0, height ?? 0, box.rotDeg)
}

const round1 = (n: number) => Math.round(n * 10) / 10

function clampedLeft(box: TextboxDisplay, raw: number, col: ColumnBox | undefined): number {
  if (!box.widthPx || box.pagePinned || box.pageRelX || !col) return raw
  const min = -col.marginLeft
  const max = col.w - box.widthPx + col.marginRight
  return Math.max(min, Math.min(raw, max))
}

export interface Bounds {
  x: number
  y: number
  w: number
  h: number
}

export function turnedBounds(b: Bounds, rotDeg: number | undefined): Bounds {
  if (!rotDeg) return b
  const [c, s] = turnFactors(rotDeg)
  const bw = b.w * c + b.h * s
  const bh = b.w * s + b.h * c
  return { x: b.x + (b.w - bw) / 2, y: b.y + (b.h - bh) / 2, w: bw, h: bh }
}

export function layoutHeightOf(
  bw: number,
  bh: number,
  w: number,
  rotDeg: number | undefined,
): number {
  if (!rotDeg) return bh
  const [c, s] = turnFactors(rotDeg)
  return c === 0 ? bw : (bh - w * s) / c
}

function turnFactors(rotDeg: number): [number, number] {
  const rad = (rotDeg * Math.PI) / 180
  const snap = (v: number) =>
    Math.abs(v) < 1e-9 ? 0 : Math.abs(1 - Math.abs(v)) < 1e-9 ? 1 : Math.abs(v)
  return [snap(Math.cos(rad)), snap(Math.sin(rad))]
}

export const obstacleBounds = (b: ObstacleBox, h: number): Bounds =>
  turnedBounds({ x: b.x, y: b.y, w: b.w, h }, b.rotDeg)

export function obstacleFactsOf(
  attrs: Record<string, unknown>,
  col?: ColumnBox,
  heights?: ReadonlyArray<number | undefined>,
): ObstacleFacts | undefined {
  const boxes = attrs.textboxes as TextboxDisplay[] | null
  if (!Array.isArray(boxes) || boxes.length === 0) return undefined
  const diagram = attrs.diagramDisplay as { floating?: boolean } | null
  const anyFloating = boxes.some((b) => b.floating) && (!diagram || !!diagram.floating)
  if (!anyFloating || boxes.every((b) => b.pagePinned)) return undefined
  const liveH = (i: number) => (boxes[i].heightPx === undefined ? heights?.[i] : boxes[i].heightPx)
  const sides: ObstacleBox[] = []
  boxes.forEach((box, i) => {
    if (!box.floating || !box.wrapSides) return
    const geom = resolveAnchor(textboxAnchor(box), {}, CTX)
    const d = box.wrapDistPx
    sides.push({
      x: clampedLeft(box, round1(geom.x ?? 0), col),
      y: round1(geom.y ?? 0) + BOX_MARGIN_TOP_PX,
      w: box.widthPx ?? 0,
      ...(liveH(i) !== undefined ? { h: liveH(i) } : {}),
      ...(box.rotDeg ? { rotDeg: box.rotDeg } : {}),
      dist: d ? [d.l, d.r, d.t, d.b] : [0, 0, 0, 0],
      pageRelV: !!box.pageRelV,
    })
  })
  return {
    sides,
    allSides: sides.length === boxes.length,
    bandKeep: boxes.some((b) => b.bandOverflow),

    bands: boxes
      .filter((b) => textboxBandBottom(b) > 0)
      .map((b) => [Math.max(0, Math.round(textboxBandTop(b))), Math.round(textboxBandBottom(b))]),
  }
}

export function wrapperColumnBox(el: HTMLElement, widthPx: number): ColumnBox {
  const cs = getComputedStyle(el)
  return {
    w: widthPx,
    marginLeft: parseFloat(cs.getPropertyValue('--doc-margin-left')) || 0,
    marginRight: parseFloat(cs.getPropertyValue('--doc-margin-right')) || 0,
  }
}

export const wrapperBoxes = (el: HTMLElement): HTMLElement[] =>
  Array.from(
    el.querySelectorAll<HTMLElement>(':scope > .doc-textbox, :scope > .box-rotator > .doc-textbox'),
  )

export function wrapperBoxHeights(
  boxes: readonly HTMLElement[],
  attrs: Record<string, unknown>,
  factor: number,
): Array<number | undefined> {
  const model = (attrs.textboxes as TextboxDisplay[] | null) ?? []
  return boxes.map((el, i) => {
    const r = el.getBoundingClientRect()
    if (r.height <= 0) return undefined
    const m = model[i]
    return layoutHeightOf(r.width / factor, r.height / factor, m?.widthPx ?? 0, m?.rotDeg)
  })
}

export function wrapperObstacleFacts(
  el: HTMLElement,
  plan: BlockPlan | undefined,
  widthPx: number,
  factor: number,
): ObstacleFacts | undefined {
  if (!plan || plan.kind !== 'protected') return undefined
  const boxes = wrapperBoxes(el)
  if (boxes.length === 0) return undefined
  return obstacleFactsOf(
    plan.node.attrs,
    wrapperColumnBox(el, widthPx),
    wrapperBoxHeights(boxes, plan.node.attrs, factor),
  )
}

export function floatKeepWholeOf(f: ObstacleFacts): { bottom: number; maxH: number } | undefined {
  if (!f.allSides || f.bandKeep) return undefined
  let bottom = 0
  let maxH = 0
  for (const b of f.sides) {
    if (b.pageRelV || b.h === undefined || b.h <= 0) continue
    const r = obstacleBounds(b, b.h)
    bottom = Math.max(bottom, r.y + r.h)
    maxH = Math.max(maxH, r.h)
  }
  return bottom > 0 ? { bottom: round1(bottom), maxH: round1(maxH) } : undefined
}

export interface ObstacleDiff {
  el: HTMLElement
  cls: string
  plan: unknown
  scrape: unknown
}

export interface ObstacleShadow {
  diffs: ObstacleDiff[]
  wrappers: number
  boxes: number
}

export const newObstacleShadow = (): ObstacleShadow => ({ diffs: [], wrappers: 0, boxes: 0 })

export function obstaclePlanDiffs(
  diffs: readonly ObstacleDiff[],
  blocks: readonly BlockBox[],
  planOf: PlanOf,
): PlanDiff[] {
  return diffs.map((d) => {
    const docxIndex = planOf(d.el)?.docxIndex
    return {
      cls: d.cls,
      block: blocks.findIndex((b) => b.el === d.el),
      ...(docxIndex !== undefined ? { docxIndex } : {}),
      plan: d.plan,
      scrape: d.scrape,
    }
  })
}
