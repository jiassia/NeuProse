export interface Rect {

  x0: number

  y0: number

  x1: number

  y1: number
}

export function minOf(values: readonly number[]): number {
  let m = Infinity
  for (const v of values) if (v < m) m = v
  return m
}

export function maxOf(values: readonly number[]): number {
  let m = -Infinity
  for (const v of values) if (v > m) m = v
  return m
}

export const approxEq = (a: number, b: number, tol: number): boolean => Math.abs(a - b) <= tol

export const gteTol = (a: number, b: number, tol: number): boolean => a >= b - tol

export const lteTol = (a: number, b: number, tol: number): boolean => a <= b + tol

export const rectWidth = (r: Rect): number => r.x1 - r.x0
export const rectHeight = (r: Rect): number => r.y1 - r.y0
export const rectArea = (r: Rect): number => Math.max(0, rectWidth(r)) * Math.max(0, rectHeight(r))
export const rectCenterX = (r: Rect): number => (r.x0 + r.x1) / 2
export const rectCenterY = (r: Rect): number => (r.y0 + r.y1) / 2

export function rectUnion(a: Rect, b: Rect): Rect {
  return {
    x0: Math.min(a.x0, b.x0),
    y0: Math.min(a.y0, b.y0),
    x1: Math.max(a.x1, b.x1),
    y1: Math.max(a.y1, b.y1),
  }
}

export function rectUnionAll(rects: readonly Rect[]): Rect {
  if (rects.length === 0) return { x0: 0, y0: 0, x1: 0, y1: 0 }
  return rects.reduce(rectUnion)
}

export function bboxOfPoints(points: readonly { x: number; y: number }[]): Rect {
  let x0 = Infinity
  let y0 = Infinity
  let x1 = -Infinity
  let y1 = -Infinity
  for (const p of points) {
    if (p.x < x0) x0 = p.x
    if (p.x > x1) x1 = p.x
    if (p.y < y0) y0 = p.y
    if (p.y > y1) y1 = p.y
  }
  return { x0, y0, x1, y1 }
}

export function intersectArea(a: Rect, b: Rect): number {
  const w = Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0)
  const h = Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0)
  return w > 0 && h > 0 ? w * h : 0
}

export function overlapRatio(a: Rect, b: Rect): number {
  const area = rectArea(a)
  return area > 0 ? intersectArea(a, b) / area : 0
}

export function verticalOverlapRatio(a: Rect, b: Rect): number {
  const overlap = Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0)
  const minH = Math.min(rectHeight(a), rectHeight(b))
  return minH > 0 ? Math.max(0, overlap) / minH : 0
}

export interface Interval {
  lo: number
  hi: number
}

export function mergeIntervals(intervals: readonly Interval[], minGap = 0): Interval[] {
  const sorted = [...intervals].sort((a, b) => a.lo - b.lo)
  const out: Interval[] = []
  for (const iv of sorted) {
    const last = out[out.length - 1]
    if (last && iv.lo - last.hi <= minGap) last.hi = Math.max(last.hi, iv.hi)
    else out.push({ ...iv })
  }
  return out
}

export function intersectIntervals(a: readonly Interval[], b: readonly Interval[]): Interval[] {
  const out: Interval[] = []
  let i = 0
  let j = 0
  while (i < a.length && j < b.length) {
    const lo = Math.max(a[i]!.lo, b[j]!.lo)
    const hi = Math.min(a[i]!.hi, b[j]!.hi)
    if (hi > lo) out.push({ lo, hi })
    if (a[i]!.hi < b[j]!.hi) i++
    else j++
  }
  return out
}

export function complementIntervals(
  covered: readonly Interval[],
  lo: number,
  hi: number,
): Interval[] {
  const out: Interval[] = []
  let cursor = lo
  for (const iv of covered) {
    if (iv.lo > cursor) out.push({ lo: cursor, hi: Math.min(iv.lo, hi) })
    cursor = Math.max(cursor, iv.hi)
    if (cursor >= hi) break
  }
  if (cursor < hi) out.push({ lo: cursor, hi })
  return out.filter((iv) => iv.hi > iv.lo)
}

export function median(values: readonly number[]): number {

  const finite = values.filter((v) => Number.isFinite(v))
  if (finite.length === 0) return 0
  const sorted = [...finite].sort((a, b) => a - b)
  const mid = Math.floor(sorted.length / 2)
  return sorted.length % 2 === 1 ? sorted[mid]! : (sorted[mid - 1]! + sorted[mid]!) / 2
}

const COVERAGE_GRID = 48

export function coverageRatio(boxes: readonly Rect[], widthPt: number, heightPt: number): number {
  if (widthPt <= 0 || heightPt <= 0) return 0
  const n = COVERAGE_GRID
  const grid = new Uint8Array(n * n)
  const cw = widthPt / n
  const ch = heightPt / n
  for (const b of boxes) {
    const cx0 = Math.max(0, Math.floor(b.x0 / cw))
    const cx1 = Math.min(n - 1, Math.ceil(b.x1 / cw) - 1)
    const cy0 = Math.max(0, Math.floor(b.y0 / ch))
    const cy1 = Math.min(n - 1, Math.ceil(b.y1 / ch) - 1)
    for (let y = cy0; y <= cy1; y++) {
      for (let x = cx0; x <= cx1; x++) grid[y * n + x] = 1
    }
  }
  let covered = 0
  for (const cell of grid) covered += cell
  return covered / (n * n)
}

const CONTENT_BOX_MIN_MARGIN_PT = 8

const CONTENT_BOX_MARGIN_TOL_PT = 4

const CONTENT_BOX_MAX_MARGIN_RATIO = 0.2

const CONTENT_BOX_MIN_INK_SHARE = 0.97
const CONTENT_BOX_INK_TOL_PT = 2

export function printContentBox(
  candidate: Rect,
  inkBoxes: readonly Rect[],
  widthPt: number,
  heightPt: number,
): Rect | null {
  if (inkBoxes.length === 0 || widthPt <= 0 || heightPt <= 0) return null
  const box = {
    x0: Math.max(0, candidate.x0),
    y0: Math.max(0, candidate.y0),
    x1: Math.min(widthPt, candidate.x1),
    y1: Math.min(heightPt, candidate.y1),
  }
  if (box.x1 <= box.x0 || box.y1 <= box.y0) return null
  const left = box.x0
  const right = widthPt - box.x1
  const bottom = box.y0
  const top = heightPt - box.y1
  if ([left, right, top, bottom].some((mg) => mg < CONTENT_BOX_MIN_MARGIN_PT)) return null
  if (Math.max(left, right) > widthPt * CONTENT_BOX_MAX_MARGIN_RATIO) return null
  if (Math.max(top, bottom) > heightPt * CONTENT_BOX_MAX_MARGIN_RATIO) return null
  if (Math.abs(left - right) > CONTENT_BOX_MARGIN_TOL_PT) return null
  if (Math.abs(top - bottom) > CONTENT_BOX_MARGIN_TOL_PT) return null
  let inside = 0
  for (const r of inkBoxes) {
    if (
      r.x0 >= box.x0 - CONTENT_BOX_INK_TOL_PT &&
      r.x1 <= box.x1 + CONTENT_BOX_INK_TOL_PT &&
      r.y0 >= box.y0 - CONTENT_BOX_INK_TOL_PT &&
      r.y1 <= box.y1 + CONTENT_BOX_INK_TOL_PT
    ) {
      inside++
    }
  }
  return inside / inkBoxes.length >= CONTENT_BOX_MIN_INK_SHARE ? box : null
}

export function coversBox(inner: Rect, outer: Rect, ratio: number): boolean {
  const w = Math.min(inner.x1, outer.x1) - Math.max(inner.x0, outer.x0)
  const h = Math.min(inner.y1, outer.y1) - Math.max(inner.y0, outer.y0)
  return w >= (outer.x1 - outer.x0) * ratio && h >= (outer.y1 - outer.y0) * ratio
}
