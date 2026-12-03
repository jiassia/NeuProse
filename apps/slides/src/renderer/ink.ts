import type { PictureRenderNode, RenderNode, RenderSlide } from '@neuprose/pptx-render'

export type InkPenKind = 'pen' | 'highlighter' | 'pencil'
export type InkTool = 'select' | InkPenKind | 'eraser'

export const isPenKind = (tool: InkTool): tool is InkPenKind =>
  tool === 'pen' || tool === 'highlighter' || tool === 'pencil'

export interface InkPoint {
  x: number
  y: number
}

export interface InkStroke {
  tool: InkPenKind

  color: string

  width: number

  points: InkPoint[]
}

export const INK_NAME_PREFIX = 'aislides-ink'

export const HIGHLIGHTER_ALPHA = 0.45

const PAYLOAD_VERSION = 1

export function encodeInkPayload(stroke: InkStroke): string {
  return JSON.stringify({
    v: PAYLOAD_VERSION,
    tool: stroke.tool,
    color: stroke.color,
    width: stroke.width,

    points: stroke.points.map((p) => [Math.round(p.x * 10) / 10, Math.round(p.y * 10) / 10]),
  })
}

const MAX_INK_POINTS = 20_000
const MAX_INK_WIDTH = 200

export function decodeInkPayload(payload: string): InkStroke | null {
  try {
    const data = JSON.parse(payload) as {
      v?: number
      tool?: string
      color?: string
      width?: number
      points?: [number, number][]
    }
    if (data.v !== PAYLOAD_VERSION || !Array.isArray(data.points) || data.points.length === 0) {
      return null
    }
    if (data.points.length > MAX_INK_POINTS) return null
    const points: InkPoint[] = []
    for (const pair of data.points) {
      if (!Array.isArray(pair) || pair.length !== 2) return null
      const [x, y] = pair
      if (
        typeof x !== 'number' ||
        typeof y !== 'number' ||
        !Number.isFinite(x) ||
        !Number.isFinite(y)
      ) {
        return null
      }
      points.push({ x, y })
    }
    return {
      tool: data.tool === 'highlighter' || data.tool === 'pencil' ? data.tool : 'pen',
      color:
        typeof data.color === 'string' && /^[0-9a-fA-F]{6}$/.test(data.color)
          ? data.color
          : '000000',
      width:
        typeof data.width === 'number' && Number.isFinite(data.width) && data.width > 0
          ? Math.min(data.width, MAX_INK_WIDTH)
          : 2,
      points,
    }
  } catch {
    return null
  }
}

export function inkNodesOf(
  slide: RenderSlide,
): Array<{ node: PictureRenderNode; stroke: InkStroke }> {
  const out: Array<{ node: PictureRenderNode; stroke: InkStroke }> = []
  for (const n of slide.nodes) {
    if (n.type !== 'picture' || n.decoration) continue
    const pic = n as PictureRenderNode
    if (!pic.name?.startsWith(INK_NAME_PREFIX) || !pic.descr) continue
    const stroke = decodeInkPayload(pic.descr)
    if (stroke) out.push({ node: pic, stroke })
  }
  return out
}

export function isInkNode(node: RenderNode): boolean {
  return node.type === 'picture' && !!(node as PictureRenderNode).name?.startsWith(INK_NAME_PREFIX)
}

export interface InkBounds {
  x: number
  y: number
  w: number
  h: number
}

export function strokeBounds(stroke: InkStroke): InkBounds {
  let minX = Infinity
  let minY = Infinity
  let maxX = -Infinity
  let maxY = -Infinity
  for (const p of stroke.points) {
    if (p.x < minX) minX = p.x
    if (p.y < minY) minY = p.y
    if (p.x > maxX) maxX = p.x
    if (p.y > maxY) maxY = p.y
  }
  const pad = stroke.width / 2 + 1 + (stroke.tool === 'pencil' ? stroke.width * 0.5 : 0)
  return {
    x: minX - pad,
    y: minY - pad,
    w: maxX - minX + pad * 2,
    h: maxY - minY + pad * 2,
  }
}

function segmentDistance(p: InkPoint, a: InkPoint, b: InkPoint): number {
  const dx = b.x - a.x
  const dy = b.y - a.y
  const lenSq = dx * dx + dy * dy
  const t =
    lenSq === 0 ? 0 : Math.max(0, Math.min(1, ((p.x - a.x) * dx + (p.y - a.y) * dy) / lenSq))
  const cx = a.x + t * dx
  const cy = a.y + t * dy
  return Math.hypot(p.x - cx, p.y - cy)
}

export function strokeHitTest(stroke: InkStroke, point: InkPoint, threshold: number): boolean {
  const reach = threshold + stroke.width / 2
  const pts = stroke.points
  if (pts.length === 1) return Math.hypot(point.x - pts[0]!.x, point.y - pts[0]!.y) <= reach
  for (let i = 1; i < pts.length; i++) {
    if (segmentDistance(point, pts[i - 1]!, pts[i]!) <= reach) return true
  }
  return false
}

export function inkNodeHitTest(
  entry: { node: PictureRenderNode; stroke: InkStroke },
  pagePoint: InkPoint,
  threshold: number,
): boolean {
  const { node, stroke } = entry
  const orig = strokeBounds(stroke)
  const origW = orig.w || 1
  const origH = orig.h || 1
  const sx = node.box.w > 0 ? origW / node.box.w : 1
  const sy = node.box.h > 0 ? origH / node.box.h : 1
  const local = {
    x: (pagePoint.x - node.box.x) * sx + orig.x,
    y: (pagePoint.y - node.box.y) * sy + orig.y,
  }
  return strokeHitTest(stroke, local, threshold * Math.max(sx, sy))
}

export function strokePathD(points: InkPoint[]): string {
  if (points.length === 0) return ''
  if (points.length === 1) {
    return `M ${points[0]!.x} ${points[0]!.y} L ${points[0]!.x + 0.01} ${points[0]!.y}`
  }
  return points.map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x} ${p.y}`).join(' ')
}

export interface InkLayer {
  points: InkPoint[]
  width: number
  alpha: number
}

function jitterSeed(points: InkPoint[], salt: number): number {
  const p = points[0]!
  return (Math.round(p.x * 10) * 31 + Math.round(p.y * 10) * 7 + salt * 1013) | 0
}

function mulberry(seed: number): () => number {
  let a = seed >>> 0
  return () => {
    a = (a + 0x6d2b79f5) | 0
    let t = Math.imul(a ^ (a >>> 15), 1 | a)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

export function strokeLayers(stroke: InkStroke): InkLayer[] {
  if (stroke.tool === 'highlighter')
    return [{ points: stroke.points, width: stroke.width, alpha: HIGHLIGHTER_ALPHA }]
  if (stroke.tool === 'pen') return [{ points: stroke.points, width: stroke.width, alpha: 1 }]
  const spread = stroke.width * 0.45
  const side = (bias: number): InkPoint[] => {
    const rand = mulberry(jitterSeed(stroke.points, bias))
    return stroke.points.map((p, i) => {
      const prev = stroke.points[Math.max(0, i - 1)]!
      const next = stroke.points[Math.min(stroke.points.length - 1, i + 1)]!
      const len = Math.hypot(next.x - prev.x, next.y - prev.y) || 1
      const nx = -(next.y - prev.y) / len
      const ny = (next.x - prev.x) / len
      const d = (bias + (rand() - 0.5) * 0.8) * spread
      return { x: p.x + nx * d, y: p.y + ny * d }
    })
  }
  return [
    { points: stroke.points, width: stroke.width * 0.75, alpha: 0.7 },
    { points: side(1), width: stroke.width * 0.3, alpha: 0.4 },
    { points: side(-1), width: stroke.width * 0.3, alpha: 0.4 },
  ]
}

export interface InkRaster {
  base64: string
  xPx: number
  yPx: number
  wPx: number
  hPx: number

  payload: string
}

export function rasterizeStroke(stroke: InkStroke): InkRaster {
  const bounds = strokeBounds(stroke)
  const rel: InkStroke = {
    ...stroke,
    points: stroke.points.map((p) => ({ x: p.x - bounds.x, y: p.y - bounds.y })),
  }
  const scale = 2
  const canvas = document.createElement('canvas')
  canvas.width = Math.max(1, Math.ceil(bounds.w * scale))
  canvas.height = Math.max(1, Math.ceil(bounds.h * scale))
  const ctx = canvas.getContext('2d')!
  ctx.scale(scale, scale)

  ctx.translate(-bounds.x, -bounds.y)
  ctx.strokeStyle = `#${stroke.color}`
  ctx.lineCap = 'round'
  ctx.lineJoin = 'round'
  for (const layer of strokeLayers(stroke)) {
    ctx.lineWidth = layer.width
    ctx.globalAlpha = layer.alpha
    ctx.beginPath()
    const pts = layer.points
    ctx.moveTo(pts[0]!.x, pts[0]!.y)
    if (pts.length === 1) ctx.lineTo(pts[0]!.x + 0.01, pts[0]!.y)
    for (let i = 1; i < pts.length; i++) ctx.lineTo(pts[i]!.x, pts[i]!.y)
    ctx.stroke()
  }
  return {
    base64: canvas.toDataURL('image/png').split(',')[1]!,
    xPx: bounds.x,
    yPx: bounds.y,
    wPx: Math.max(1, bounds.w),
    hPx: Math.max(1, bounds.h),
    payload: encodeInkPayload(rel),
  }
}
