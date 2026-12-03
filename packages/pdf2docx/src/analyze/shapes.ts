import type { Rect } from '../geometry'
import { approxEq, bboxOfPoints, coversBox, intersectArea, rectArea } from '../geometry'
import type { Fill, PageShapes, RawPath, RawSubpath, Stroke } from '../ir'

const AXIS_TOL = 0.5

const FILL_MIN_ALPHA = 128

const THIN_MAX_PT = 3.2

const THIN_MIN_ASPECT = 3

interface Pt {
  x: number
  y: number
}

function hStroke(x0: number, x1: number, y: number, widthPt: number, color: string): Stroke {
  const w = Math.max(widthPt, 0.1)
  return {
    box: { x0: Math.min(x0, x1), x1: Math.max(x0, x1), y0: y - w / 2, y1: y + w / 2 },
    orientation: 'h',
    widthPt: w,
    color,
  }
}

function vStroke(y0: number, y1: number, x: number, widthPt: number, color: string): Stroke {
  const w = Math.max(widthPt, 0.1)
  return {
    box: { x0: x - w / 2, x1: x + w / 2, y0: Math.min(y0, y1), y1: Math.max(y0, y1) },
    orientation: 'v',
    widthPt: w,
    color,
  }
}

export function rectOfSubpath(sub: RawSubpath): Rect | null {

  let pts: Pt[] = []
  for (const p of sub.points) {
    const prev = pts[pts.length - 1]
    if (!prev || !(approxEq(p.x, prev.x, AXIS_TOL) && approxEq(p.y, prev.y, AXIS_TOL))) pts.push(p)
  }
  if (pts.length >= 2) {
    const first = pts[0]!
    const last = pts[pts.length - 1]!
    if (approxEq(first.x, last.x, AXIS_TOL) && approxEq(first.y, last.y, AXIS_TOL)) {
      pts = pts.slice(0, -1)
    }
  }

  for (let i = 0; pts.length > 4 && i < pts.length;) {
    const a = pts[(i - 1 + pts.length) % pts.length]!
    const b = pts[i]!
    const c = pts[(i + 1) % pts.length]!
    const collinear =
      (approxEq(a.x, b.x, AXIS_TOL) && approxEq(b.x, c.x, AXIS_TOL)) ||
      (approxEq(a.y, b.y, AXIS_TOL) && approxEq(b.y, c.y, AXIS_TOL))
    if (collinear) {
      pts.splice(i, 1)
      i = 0
    } else {
      i++
    }
  }
  if (pts.length !== 4) return null
  for (let i = 0; i < 4; i++) {
    const a = pts[i]!
    const b = pts[(i + 1) % 4]!
    const horizontal = approxEq(a.y, b.y, AXIS_TOL)
    const vertical = approxEq(a.x, b.x, AXIS_TOL)
    if (horizontal === vertical) return null

    const c = pts[(i + 2) % 4]!
    const nextHorizontal = approxEq(b.y, c.y, AXIS_TOL)
    if (horizontal === nextHorizontal) return null
  }
  const xs = pts.map((p) => p.x)
  const ys = pts.map((p) => p.y)
  return {
    x0: Math.min(...xs),
    y0: Math.min(...ys),
    x1: Math.max(...xs),
    y1: Math.max(...ys),
  }
}

function allEdgesAxisAligned(sub: RawSubpath): boolean {
  const pts = sub.points.length > 2 ? [...sub.points, sub.points[0]!] : sub.points
  for (let i = 1; i < pts.length; i++) {
    const a = pts[i - 1]!
    const b = pts[i]!
    if (!approxEq(a.x, b.x, AXIS_TOL) && !approxEq(a.y, b.y, AXIS_TOL)) return false
  }
  return true
}

const bboxOf = (sub: RawSubpath): Rect => bboxOfPoints(sub.points)

function thinRectStroke(rect: Rect, color: string): Stroke | null {
  const w = rect.x1 - rect.x0
  const h = rect.y1 - rect.y0
  const minDim = Math.min(w, h)
  const maxDim = Math.max(w, h)
  if (minDim > THIN_MAX_PT || maxDim < THIN_MIN_ASPECT * Math.max(minDim, 0.1)) return null
  return w >= h
    ? hStroke(rect.x0, rect.x1, (rect.y0 + rect.y1) / 2, h, color)
    : vStroke(rect.y0, rect.y1, (rect.x0 + rect.x1) / 2, w, color)
}

const CURVED_FILL_MIN_COVER = 0.55

const ROUNDED_SIDE_COVER = 0.5

const ROUNDED_EDGE_TOL = 1.0

const ROUNDED_MIN_SIDE_PT = 8

function roundedRectEdges(sub: RawSubpath, path: RawPath): Stroke[] | null {

  if (!sub.lineTo || sub.points.length < 8) return null
  const box = bboxOf(sub)
  const w = box.x1 - box.x0
  const h = box.y1 - box.y0
  if (w < ROUNDED_MIN_SIDE_PT || h < ROUNDED_MIN_SIDE_PT) return null
  let top = 0
  let bottom = 0
  let left = 0
  let right = 0
  for (let i = 1; i < sub.points.length; i++) {
    if (!sub.lineTo[i]) continue
    const a = sub.points[i - 1]!
    const b = sub.points[i]!
    if (approxEq(a.y, b.y, AXIS_TOL)) {
      const len = Math.abs(b.x - a.x)
      const y = (a.y + b.y) / 2
      if (y - box.y0 <= ROUNDED_EDGE_TOL) top = Math.max(top, len)
      else if (box.y1 - y <= ROUNDED_EDGE_TOL) bottom = Math.max(bottom, len)
      else return null
    } else if (approxEq(a.x, b.x, AXIS_TOL)) {
      const len = Math.abs(b.y - a.y)
      const x = (a.x + b.x) / 2
      if (x - box.x0 <= ROUNDED_EDGE_TOL) left = Math.max(left, len)
      else if (box.x1 - x <= ROUNDED_EDGE_TOL) right = Math.max(right, len)
      else return null
    } else {
      return null
    }
  }
  const minW = ROUNDED_SIDE_COVER * w
  const minH = ROUNDED_SIDE_COVER * h
  if (top < minW || bottom < minW || left < minH || right < minH) return null

  const clip = path.clipBox
  const edges: Stroke[] = []
  const edgeH = (y: number) => {
    if (clip && (y < clip.y0 - CLIP_STROKE_TOL || y > clip.y1 + CLIP_STROKE_TOL)) return
    const x0 = Math.max(box.x0, clip?.x0 ?? -Infinity)
    const x1 = Math.min(box.x1, clip?.x1 ?? Infinity)
    if (x1 > x0) edges.push(hStroke(x0, x1, y, path.strokeWidth, path.strokeColor))
  }
  const edgeV = (x: number) => {
    if (clip && (x < clip.x0 - CLIP_STROKE_TOL || x > clip.x1 + CLIP_STROKE_TOL)) return
    const y0 = Math.max(box.y0, clip?.y0 ?? -Infinity)
    const y1 = Math.min(box.y1, clip?.y1 ?? Infinity)
    if (y1 > y0) edges.push(vStroke(y0, y1, x, path.strokeWidth, path.strokeColor))
  }
  edgeH(box.y0)
  edgeH(box.y1)
  edgeV(box.x0)
  edgeV(box.x1)
  return edges.length > 0 ? edges : null
}

const CURVED_ART_GROUP_MIN = 3

const CURVED_ART_OVERLAP_SHARE = 0.2

function polygonArea(sub: RawSubpath): number {
  const pts = sub.points
  if (pts.length < 3) return 0
  let sum = 0
  for (let i = 0; i < pts.length; i++) {
    const a = pts[i]!
    const b = pts[(i + 1) % pts.length]!
    sum += a.x * b.y - b.x * a.y
  }
  return Math.abs(sum) / 2
}

const alphaOf = (path: RawPath): { alpha?: number } =>
  path.fillAlpha !== undefined && path.fillAlpha < 255 ? { alpha: path.fillAlpha } : {}

function clipRect(rect: Rect, clip: Rect | undefined): Rect | null {
  if (!clip) return rect
  const x0 = Math.max(rect.x0, clip.x0)
  const y0 = Math.max(rect.y0, clip.y0)
  const x1 = Math.min(rect.x1, clip.x1)
  const y1 = Math.min(rect.y1, clip.y1)
  return x1 > x0 && y1 > y0 ? { x0, y0, x1, y1 } : null
}

const CLIP_STROKE_TOL = 0.5

const ELLIPSE_MAX_STRAIGHT_SHARE = 0.2

function curvedGeometry(
  sub: RawSubpath,
  box: Rect,
): { geometry: 'roundRect' | 'ellipse'; cornerRadiusPt?: number } {
  const w = box.x1 - box.x0
  const h = box.y1 - box.y0
  let straight = 0
  let maxH = 0
  let maxV = 0
  for (let i = 1; i < sub.points.length; i++) {
    if (!sub.lineTo?.[i]) continue
    const a = sub.points[i - 1]!
    const b = sub.points[i]!
    const dx = Math.abs(b.x - a.x)
    const dy = Math.abs(b.y - a.y)
    straight += Math.hypot(dx, dy)
    if (approxEq(a.y, b.y, AXIS_TOL)) maxH = Math.max(maxH, dx)
    else if (approxEq(a.x, b.x, AXIS_TOL)) maxV = Math.max(maxV, dy)
  }
  if (straight < ELLIPSE_MAX_STRAIGHT_SHARE * 2 * (w + h)) return { geometry: 'ellipse' }
  const half = Math.min(w, h) / 2
  const radius = Math.min(half, (w - maxH) / 2, (h - maxV) / 2)
  return { geometry: 'roundRect', cornerRadiusPt: Math.max(0, radius) }
}

const zOf = (path: RawPath): { z?: number } => (path.z !== undefined ? { z: path.z } : {})

export function normalizeShapes(
  paths: readonly RawPath[],
  opts?: { roundedRectEdges?: boolean },
): PageShapes {
  const strokes: Stroke[] = []
  const fills: Fill[] = []
  const curvedFills: Fill[] = []
  let ignoredPaths = 0

  for (const [seq, path] of paths.entries()) {
    const strokesBefore = strokes.length
    if (!path.filled && !path.stroked) continue

    const filled = path.filled && (path.fillAlpha ?? 255) >= FILL_MIN_ALPHA
    if (!filled && !path.stroked) {
      ignoredPaths++
      continue
    }
    for (const sub of path.subpaths) {
      if (sub.hasCurves) {

        if (filled && sub.points.length > 0) {
          const box = clipRect(bboxOf(sub), path.clipBox)
          const bboxArea = box === null ? 0 : (box.x1 - box.x0) * (box.y1 - box.y0)

          if (
            box !== null &&
            bboxArea > 0 &&
            Math.min(polygonArea(sub), bboxArea) >= CURVED_FILL_MIN_COVER * bboxArea
          ) {
            curvedFills.push({
              box,
              color: path.fillColor,
              ...alphaOf(path),
              ...zOf(path),
              seq,
              ...curvedGeometry(sub, box),
            })
          }
        }
        if (opts?.roundedRectEdges && path.stroked) {
          const edges = roundedRectEdges(sub, path)
          if (edges) {
            strokes.push(...edges)
            continue
          }
        }
        ignoredPaths++
        continue
      }
      const rawRect = rectOfSubpath(sub)

      const rect = rawRect === null ? null : clipRect(rawRect, path.clipBox)
      if (rawRect !== null && rect === null) continue
      if (rect) {

        const thin = thinRectStroke(rect, filled ? path.fillColor : path.strokeColor)
        if (thin) {
          strokes.push(thin)
          continue
        }
        if (filled) {
          fills.push({ box: rect, color: path.fillColor, ...alphaOf(path), ...zOf(path), seq })
        }
        if (path.stroked) {

          const clip = path.clipBox
          const edgeH = (y: number) => {
            if (clip && (y < clip.y0 - CLIP_STROKE_TOL || y > clip.y1 + CLIP_STROKE_TOL)) return
            const x0 = Math.max(rawRect!.x0, clip?.x0 ?? -Infinity)
            const x1 = Math.min(rawRect!.x1, clip?.x1 ?? Infinity)
            if (x1 > x0) strokes.push(hStroke(x0, x1, y, path.strokeWidth, path.strokeColor))
          }
          const edgeV = (x: number) => {
            if (clip && (x < clip.x0 - CLIP_STROKE_TOL || x > clip.x1 + CLIP_STROKE_TOL)) return
            const y0 = Math.max(rawRect!.y0, clip?.y0 ?? -Infinity)
            const y1 = Math.min(rawRect!.y1, clip?.y1 ?? Infinity)
            if (y1 > y0) strokes.push(vStroke(y0, y1, x, path.strokeWidth, path.strokeColor))
          }
          edgeH(rawRect!.y1)
          edgeH(rawRect!.y0)
          edgeV(rawRect!.x0)
          edgeV(rawRect!.x1)
        }
        continue
      }

      if (filled) {

        const barBox = allEdgesAxisAligned(sub) ? clipRect(bboxOf(sub), path.clipBox) : null
        const thinBar = barBox ? thinRectStroke(barBox, path.fillColor) : null
        if (thinBar) {
          strokes.push(thinBar)
          continue
        }
        ignoredPaths++
      }
      if (!path.stroked) continue
      const clip = path.clipBox
      const closing =
        sub.closed && sub.points.length > 2 ? [...sub.points, sub.points[0]!] : sub.points
      let sawDiagonal = false
      for (let i = 1; i < closing.length; i++) {
        const a = closing[i - 1]!
        const b = closing[i]!
        if (approxEq(a.y, b.y, AXIS_TOL)) {
          if (!approxEq(a.x, b.x, AXIS_TOL)) {
            const y = (a.y + b.y) / 2
            if (clip && (y < clip.y0 - CLIP_STROKE_TOL || y > clip.y1 + CLIP_STROKE_TOL)) continue
            const x0 = clip ? Math.max(Math.min(a.x, b.x), clip.x0) : Math.min(a.x, b.x)
            const x1 = clip ? Math.min(Math.max(a.x, b.x), clip.x1) : Math.max(a.x, b.x)
            if (x1 <= x0) continue
            strokes.push(hStroke(x0, x1, y, path.strokeWidth, path.strokeColor))
          }
        } else if (approxEq(a.x, b.x, AXIS_TOL)) {
          const x = (a.x + b.x) / 2
          if (clip && (x < clip.x0 - CLIP_STROKE_TOL || x > clip.x1 + CLIP_STROKE_TOL)) continue
          const y0 = clip ? Math.max(Math.min(a.y, b.y), clip.y0) : Math.min(a.y, b.y)
          const y1 = clip ? Math.min(Math.max(a.y, b.y), clip.y1) : Math.max(a.y, b.y)
          if (y1 <= y0) continue
          strokes.push(vStroke(y0, y1, x, path.strokeWidth, path.strokeColor))
        } else {
          sawDiagonal = true
        }
      }
      if (sawDiagonal) ignoredPaths++
    }

    if (path.fromForm) {
      for (let i = strokesBefore; i < strokes.length; i++) strokes[i]!.fromForm = true
    }
  }
  return { strokes, fills, ignoredPaths, ...(curvedFills.length > 0 ? { curvedFills } : {}) }
}

const BG_COVER_RATIO = 0.94

const BG_WHITE_MIN = 0xf7

export function isNearWhite(hex: string): boolean {
  const v = (hex ?? '').trim()
  if (!/^[0-9a-fA-F]{6}$/.test(v)) return false
  return (
    parseInt(v.slice(0, 2), 16) >= BG_WHITE_MIN &&
    parseInt(v.slice(2, 4), 16) >= BG_WHITE_MIN &&
    parseInt(v.slice(4, 6), 16) >= BG_WHITE_MIN
  )
}

const TILE_MAX_COUNT = 6

const TILE_MIN_AREA_RATIO = 0.08

const TILE_COVER_MIN = 0.95

const TILE_GRID = 24

const TILE_MAX_CHARS = 10

export function extractFullBleedTiles(
  shapes: PageShapes,
  charCount: number,
  widthPt: number,
  heightPt: number,
): Fill[] {
  if (charCount > TILE_MAX_CHARS) return []
  const pool = shapes.fills
  const candidates = pool.filter(
    (f) =>
      (f.alpha === undefined || f.alpha >= 250) &&
      (f.box.x1 - f.box.x0) * (f.box.y1 - f.box.y0) >= TILE_MIN_AREA_RATIO * widthPt * heightPt,
  )
  if (candidates.length < 2 || candidates.length > TILE_MAX_COUNT) return []

  let covered = 0
  for (let gy = 0; gy < TILE_GRID; gy++) {
    for (let gx = 0; gx < TILE_GRID; gx++) {
      const cx = ((gx + 0.5) / TILE_GRID) * widthPt
      const cy = ((gy + 0.5) / TILE_GRID) * heightPt
      if (
        candidates.some((f) => cx >= f.box.x0 && cx <= f.box.x1 && cy >= f.box.y0 && cy <= f.box.y1)
      )
        covered++
    }
  }
  if (covered / (TILE_GRID * TILE_GRID) < TILE_COVER_MIN) return []

  const taken = new Set(candidates)
  shapes.fills = pool.filter((f) => !taken.has(f))
  const inTiles = (b: Rect): boolean =>
    candidates.some(
      (f) =>
        b.x0 >= f.box.x0 - 2 &&
        b.x1 <= f.box.x1 + 2 &&
        b.y0 >= f.box.y0 - 2 &&
        b.y1 <= f.box.y1 + 2,
    )
  shapes.strokes = shapes.strokes.filter((s) => !inTiles(s.box))

  return candidates.map((f) => ({
    ...f,
    box: {
      x0: Math.max(0, f.box.x0),
      y0: Math.max(0, f.box.y0),
      x1: Math.min(widthPt, f.box.x1),
      y1: Math.min(heightPt, f.box.y1),
    },
  }))
}

export function extractPageBackground(
  fills: Fill[],
  widthPt: number,
  heightPt: number,

  contentBox?: Rect | null,
): string | undefined {
  let color: string | undefined
  const pageBox = { x0: 0, y0: 0, x1: widthPt, y1: heightPt }
  for (let i = fills.length - 1; i >= 0; i--) {
    const b = fills[i]!.box
    if (
      coversBox(b, pageBox, BG_COVER_RATIO) ||
      (contentBox != null && coversBox(b, contentBox, BG_COVER_RATIO))
    ) {
      if (color === undefined) color = fills[i]!.color
      fills.splice(i, 1)
    }
  }
  return color
}

const PANEL_MIN_AREA_RATIO = 0.18

const PANEL_MAX_AREA_RATIO = 0.85

const PANEL_FULL_DIM_RATIO = 0.96

const PANEL_EDGE_TOL_PT = 2

const PANEL_MIN_CHARS = 4

const PANEL_Z_PREFIX = 3

export function extractBackgroundPanels(
  fills: Fill[],
  charBoxes: readonly Rect[],
  widthPt: number,
  heightPt: number,

  contentBox?: Rect | null,
): Fill[] {
  const pageArea = widthPt * heightPt
  if (pageArea <= 0) return []
  const edge = contentBox ?? { x0: 0, y0: 0, x1: widthPt, y1: heightPt }
  const edgeW = edge.x1 - edge.x0
  const edgeH = edge.y1 - edge.y0
  const panels: Fill[] = []
  const isPanel = (b: Rect, color: string): boolean => {
    if (isNearWhite(color)) return false
    const area = (b.x1 - b.x0) * (b.y1 - b.y0)
    const share = area / pageArea
    if (share < PANEL_MIN_AREA_RATIO || share > PANEL_MAX_AREA_RATIO) return false
    const fullHeight =
      b.y1 - b.y0 >= edgeH * PANEL_FULL_DIM_RATIO &&
      (b.x0 <= edge.x0 + PANEL_EDGE_TOL_PT || b.x1 >= edge.x1 - PANEL_EDGE_TOL_PT)
    const fullWidth =
      b.x1 - b.x0 >= edgeW * PANEL_FULL_DIM_RATIO &&
      (b.y0 <= edge.y0 + PANEL_EDGE_TOL_PT || b.y1 >= edge.y1 - PANEL_EDGE_TOL_PT)
    if (!fullHeight && !fullWidth) return false
    let chars = 0
    for (const c of charBoxes) {
      const cx = (c.x0 + c.x1) / 2
      const cy = (c.y0 + c.y1) / 2
      if (cx >= b.x0 && cx <= b.x1 && cy >= b.y0 && cy <= b.y1 && ++chars >= PANEL_MIN_CHARS) {
        return true
      }
    }
    return false
  }

  for (let i = 0; i < Math.min(fills.length, PANEL_Z_PREFIX);) {
    const fill = fills[i]!
    if (!isPanel(fill.box, fill.color)) break
    panels.push(fill)
    fills.splice(i, 1)
  }
  return panels
}

const BACKDROP_MAX_FILL_LUMA = 0.75

const BACKDROP_MIN_TEXT_LUMA = 0.85

const BACKDROP_MIN_LIGHT_CHARS = 2

const BACKDROP_MIN_LIGHT_SHARE = 0.6

const BACKDROP_MIN_AREA_PT2 = 600

const BACKDROP_MAX_PAGE_RATIO = 0.85

const BACKDROP_CARD_MIN_PAGE_RATIO = 0.1

const BACKDROP_LABEL_MIN_PAGE_RATIO = 0.02

const BACKDROP_LABEL_MIN_TEXT_HEIGHTS = 2.5

const BACKDROP_CARD_MIN_CHARS = 6

const BACKDROP_CARD_MIN_CONTRAST = 0.3

const CAPSULE_MIN_CHARS = 2

const CAPSULE_MIN_CONTRAST = 0.3

const CAPSULE_MIN_ASPECT = 2

const CAPSULE_MIN_TEXT_WIDTH_SHARE = 0.3

const PLATE_MIN_CARD_CONTRAST = 0.3

const PLATE_CARD_MIN_AREA_PT2 = 600

const PLATE_CARD_MAX_SHARE = 0.85

export function hexLuminance(hex: string): number {
  const v = (hex ?? '').trim()
  if (!/^[0-9a-fA-F]{6}$/.test(v)) return 0
  const r = parseInt(v.slice(0, 2), 16)
  const g = parseInt(v.slice(2, 4), 16)
  const b = parseInt(v.slice(4, 6), 16)
  return (0.299 * r + 0.587 * g + 0.114 * b) / 255
}

export function extractTextBackdrops(
  fills: Fill[],
  chars: ReadonlyArray<{ box: Rect; code: number; color: string }>,
  gridBoxes: readonly Rect[],
  widthPt: number,
  heightPt: number,
  curvedFills: readonly Fill[] = [],
  hasPageBackdrop = false,
): Fill[] {
  const pageArea = widthPt * heightPt
  if (pageArea <= 0) return []
  const centerInside = (b: Rect, r: Rect): boolean => {
    const cx = (b.x0 + b.x1) / 2
    const cy = (b.y0 + b.y1) / 2
    return cx >= r.x0 && cx <= r.x1 && cy >= r.y0 && cy <= r.y1
  }

  const pool = [...fills, ...curvedFills]
  const containsRect = (outer: Rect, inner: Rect): boolean =>
    inner.x0 >= outer.x0 - 1 &&
    inner.x1 <= outer.x1 + 1 &&
    inner.y0 >= outer.y0 - 1 &&
    inner.y1 <= outer.y1 + 1
  const qualifies = (fill: Fill, rounded = false): boolean => {
    const area = (fill.box.x1 - fill.box.x0) * (fill.box.y1 - fill.box.y0)

    const poolEligible = !isNearWhite(fill.color) && area >= BACKDROP_MIN_AREA_PT2
    const capsuleEligible = rounded && (hasPageBackdrop || !isNearWhite(fill.color))
    if (!poolEligible && !capsuleEligible) return false
    if (area <= 0 || area > BACKDROP_MAX_PAGE_RATIO * pageArea) return false
    if (gridBoxes.some((g) => centerInside(fill.box, g))) return false
    const fillLuma = hexLuminance(fill.color)
    let total = 0
    let light = 0
    const lumas: number[] = []
    const charHeights: number[] = []
    let textX0 = Infinity
    let textX1 = -Infinity
    for (const c of chars) {
      if (c.code <= 0x20 || !centerInside(c.box, fill.box)) continue
      total++
      const luma = hexLuminance(c.color)
      lumas.push(luma)
      charHeights.push(c.box.y1 - c.box.y0)
      if (luma >= BACKDROP_MIN_TEXT_LUMA) light++
      textX0 = Math.min(textX0, c.box.x0)
      textX1 = Math.max(textX1, c.box.x1)
    }
    if (poolEligible) {

      if (
        fillLuma <= BACKDROP_MAX_FILL_LUMA &&
        light >= BACKDROP_MIN_LIGHT_CHARS &&
        light / Math.max(total, 1) >= BACKDROP_MIN_LIGHT_SHARE
      ) {
        return true
      }

      if (area >= BACKDROP_CARD_MIN_PAGE_RATIO * pageArea && total >= BACKDROP_CARD_MIN_CHARS) {
        lumas.sort((a, b) => a - b)
        const medianLuma = lumas[Math.floor(lumas.length / 2)]!
        if (Math.abs(medianLuma - fillLuma) >= BACKDROP_CARD_MIN_CONTRAST) return true
      }

      if (
        fillLuma <= BACKDROP_MAX_FILL_LUMA &&
        area >= BACKDROP_CARD_MIN_PAGE_RATIO * pageArea &&
        pool.some(
          (other) =>
            other !== fill &&
            rectArea(other.box) >= PLATE_CARD_MIN_AREA_PT2 &&
            rectArea(other.box) <= PLATE_CARD_MAX_SHARE * area &&
            containsRect(fill.box, other.box) &&
            hexLuminance(other.color) - fillLuma >= PLATE_MIN_CARD_CONTRAST,
        )
      ) {
        return true
      }

      if (
        area >= BACKDROP_LABEL_MIN_PAGE_RATIO * pageArea &&
        total >= CAPSULE_MIN_CHARS &&
        charHeights.length > 0
      ) {
        charHeights.sort((a, b) => a - b)
        const medianCharH = charHeights[Math.floor(charHeights.length / 2)]!
        if (fill.box.y1 - fill.box.y0 >= BACKDROP_LABEL_MIN_TEXT_HEIGHTS * medianCharH) {
          lumas.sort((a, b) => a - b)
          const medianLuma = lumas[Math.floor(lumas.length / 2)]!
          if (Math.abs(medianLuma - fillLuma) >= BACKDROP_CARD_MIN_CONTRAST) return true
        }
      }
    }

    if (!capsuleEligible || total < CAPSULE_MIN_CHARS) return false
    const w = fill.box.x1 - fill.box.x0
    const h = fill.box.y1 - fill.box.y0
    if (w < CAPSULE_MIN_ASPECT * h) return false
    if (textX1 - textX0 < CAPSULE_MIN_TEXT_WIDTH_SHARE * w) return false
    lumas.sort((a, b) => a - b)
    const medianLuma = lumas[Math.floor(lumas.length / 2)]!
    return Math.abs(medianLuma - fillLuma) >= CAPSULE_MIN_CONTRAST
  }
  const backdrops: Fill[] = []
  for (let i = fills.length - 1; i >= 0; i--) {
    if (qualifies(fills[i]!)) {
      backdrops.push(fills[i]!)
      fills.splice(i, 1)
    }
  }

  backdrops.reverse()

  const byZ = new Map<number | undefined, Fill[]>()
  for (const fill of curvedFills) {
    const group = byZ.get(fill.z)
    if (group) group.push(fill)
    else byZ.set(fill.z, [fill])
  }
  const artFills = new Set<Fill>()
  for (const group of byZ.values()) {
    if (group.length < CURVED_ART_GROUP_MIN) continue
    let overlapping = 0
    for (let i = 0; i < group.length && overlapping < CURVED_ART_GROUP_MIN; i++) {
      for (let j = i + 1; j < group.length; j++) {
        const inter = intersectArea(group[i]!.box, group[j]!.box)
        const smaller = Math.min(rectArea(group[i]!.box), rectArea(group[j]!.box))
        if (smaller > 0 && inter >= CURVED_ART_OVERLAP_SHARE * smaller) {
          overlapping++
          break
        }
      }
    }
    if (overlapping + 1 >= CURVED_ART_GROUP_MIN) for (const f of group) artFills.add(f)
  }
  for (const fill of curvedFills) {
    if (artFills.has(fill)) continue
    if (qualifies(fill, true)) backdrops.push(fill)
  }
  return backdrops
}
