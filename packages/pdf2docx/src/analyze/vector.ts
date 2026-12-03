import type { Rect } from '../geometry'
import { approxEq, bboxOfPoints, median, rectArea, rectUnion } from '../geometry'
import type { PdfChar, RawPath, RawSubpath } from '../ir'
import { rectOfSubpath } from './shapes'

const ART_CLUSTER_TOL_PT = 10

const ART_MIN_SUBPATHS = 6

const ART_MIN_DIM_PT = 24

const ART_TEXT_DENSITY_MAX = 0.15

const ART_MONOGRAM_MAX_CHARS = 2

const ART_PAD_PT = 2

const AXIS_TOL = 0.5

export const ART_VETO_MIN_LINES = 3

const VETO_LINE_MIN_CHARS = 6

const VETO_LINE_MIN_WIDTH_PT = 60

const VETO_BODY_SIZE_RATIO = 0.75

const VETO_ABS_MIN_FONT_PT = 6.5

function bodyTextLineCount(
  visibleChars: readonly PdfChar[],
  region: Rect,
  pageBodySize: number,
): number {
  const rows = new Map<number, { count: number; x0: number; x1: number }>()
  const bodyMin = Math.max(VETO_BODY_SIZE_RATIO * pageBodySize, VETO_ABS_MIN_FONT_PT)
  for (const c of visibleChars) {
    if (c.fontSize < bodyMin) continue
    if (!centerInside(c.box, region)) continue

    const key = Math.round(c.originY / Math.max(1, pageBodySize / 2))
    const row = rows.get(key)
    if (row) {
      row.count++
      row.x0 = Math.min(row.x0, c.box.x0)
      row.x1 = Math.max(row.x1, c.box.x1)
    } else {
      rows.set(key, { count: 1, x0: c.box.x0, x1: c.box.x1 })
    }
  }
  let lines = 0
  for (const row of rows.values()) {
    if (row.count >= VETO_LINE_MIN_CHARS && row.x1 - row.x0 >= VETO_LINE_MIN_WIDTH_PT) lines++
  }
  return lines
}

const bboxOfSubpath = (sub: RawSubpath): Rect | null =>
  sub.points.length === 0 ? null : bboxOfPoints(sub.points)

function isArtSubpath(path: RawPath, sub: RawSubpath): boolean {
  if (sub.hasCurves) return true
  if (rectOfSubpath(sub)) return false
  if (path.filled) return true

  const pts = sub.closed && sub.points.length > 2 ? [...sub.points, sub.points[0]!] : sub.points
  for (let i = 1; i < pts.length; i++) {
    const a = pts[i - 1]!
    const b = pts[i]!
    if (!approxEq(a.x, b.x, AXIS_TOL) && !approxEq(a.y, b.y, AXIS_TOL)) return true
  }
  return false
}

const touches = (a: Rect, b: Rect, tol: number): boolean =>
  a.x0 <= b.x1 + tol && b.x0 <= a.x1 + tol && a.y0 <= b.y1 + tol && b.y0 <= a.y1 + tol

function clusterRects(boxes: readonly Rect[], tol: number): Rect[][] {
  const parent = boxes.map((_, i) => i)
  const find = (i: number): number => {
    while (parent[i] !== i) {
      parent[i] = parent[parent[i]!]!
      i = parent[i]!
    }
    return i
  }
  for (let i = 0; i < boxes.length; i++) {
    for (let j = i + 1; j < boxes.length; j++) {
      if (touches(boxes[i]!, boxes[j]!, tol)) {
        const ri = find(i)
        const rj = find(j)
        if (ri !== rj) parent[rj] = ri
      }
    }
  }
  const byRoot = new Map<number, Rect[]>()
  for (let i = 0; i < boxes.length; i++) {
    const root = find(i)
    let list = byRoot.get(root)
    if (!list) byRoot.set(root, (list = []))
    list.push(boxes[i]!)
  }
  return [...byRoot.values()]
}

const centerInside = (r: Rect, region: Rect): boolean => {
  const cx = (r.x0 + r.x1) / 2
  const cy = (r.y0 + r.y1) / 2
  return cx >= region.x0 && cx <= region.x1 && cy >= region.y0 && cy <= region.y1
}

export function detectVectorRegions(
  paths: readonly RawPath[],
  chars: readonly PdfChar[],
  pageRect: Rect,
): Rect[] {
  const artBoxes: Rect[] = []
  const allBoxes: Rect[] = []
  for (const path of paths) {
    if (!path.filled && !path.stroked) continue
    for (const sub of path.subpaths) {
      const box = bboxOfSubpath(sub)
      if (!box) continue
      allBoxes.push(box)
      if (isArtSubpath(path, sub)) artBoxes.push(box)
    }
  }
  if (artBoxes.length < ART_MIN_SUBPATHS) return []

  const visibleChars = chars.filter((c) => !c.isGenerated && c.code > 0x20)
  const pageBodySize = median(visibleChars.map((c) => c.fontSize)) || 12

  const admit = (candidate: Rect): Rect | null => {
    if (
      candidate.x1 - candidate.x0 < ART_MIN_DIM_PT ||
      candidate.y1 - candidate.y0 < ART_MIN_DIM_PT
    )
      return null

    const area = rectArea(candidate)
    if (area <= 0) return null
    let charInk = 0
    let charCount = 0
    for (const c of visibleChars) {
      if (centerInside(c.box, candidate)) {
        charInk += rectArea(c.box)
        charCount++
      }
    }
    if (charCount > ART_MONOGRAM_MAX_CHARS && charInk / area > ART_TEXT_DENSITY_MAX) return null

    if (bodyTextLineCount(visibleChars, candidate, pageBodySize) >= ART_VETO_MIN_LINES) return null
    return candidate
  }

  const regions: Rect[] = []
  for (const cluster of clusterRects(artBoxes, ART_CLUSTER_TOL_PT)) {
    if (cluster.length < ART_MIN_SUBPATHS) continue
    const base = cluster.reduce(rectUnion)
    let region = base

    for (let pass = 0; pass < 2; pass++) {
      for (const box of allBoxes) {
        if (centerInside(box, region)) region = rectUnion(region, box)
      }
    }

    const admitted = admit(region) ?? (region !== base ? admit(base) : null)
    if (!admitted) continue

    regions.push({
      x0: Math.max(pageRect.x0, admitted.x0 - ART_PAD_PT),
      y0: Math.max(pageRect.y0, admitted.y0 - ART_PAD_PT),
      x1: Math.min(pageRect.x1, admitted.x1 + ART_PAD_PT),
      y1: Math.min(pageRect.y1, admitted.y1 + ART_PAD_PT),
    })
  }

  const merged: Rect[] = []
  for (const cluster of clusterRects(regions, 0)) {
    merged.push(cluster.reduce(rectUnion))
  }
  return merged
}
