import React, {
  useCallback,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  useSyncExternalStore,
} from 'react'
import {
  Stage,
  Layer,
  Rect,
  Group,
  Transformer,
  Line,
  Arrow,
  Text,
  Circle,
  Path,
} from 'react-konva'
import Konva from 'konva'
import type {
  RenderSlide,
  RenderNode,
  RenderFill,
  ShapeRenderNode,
  TableRenderNode,
  ChartRenderNode,
  PictureRenderNode,
  GroupRenderNode,
} from '@neuprose/pptx-render'
import { boxPivotProps, fillToKonva, isConnectorNode, isEditableText } from './konva-adapter'
import { tableCellAtPoint, tableCellOverlayBox, tableLocalPointFromStage } from './table-hit'
import { EDGE_GRIP_PX, isPromptPlaceholder, textHitAtPoint } from './text-hit-area'
import { CANVAS_COLORS } from './canvas-colors'
import type { EditCaret, EditPointsState } from './action-context'
import {
  computeSnap,
  computeSpacingSnap,
  type SnapTarget,
  type Guide,
  type SpacingIndicator,
} from './snap'
import { NodeBody, StaticNode } from './NodeBody'
import { ZOOM_PREVIEW_EVENT } from './zoom-preview'
import { useI18n } from './i18n/locale'
import {
  defaultDrawSize,
  isLineDrawKind,
  isStraightLineKind,
  resolveDrawRect,
  type DrawRect,
} from './draw-shape'
import { shapePreviewPath } from './components/gallery-previews'
import { adjustHandleSpecs } from './adjust-handles'
import {
  insertVertex,
  moveControl,
  moveVertex,
  nearestOnPath,
  shapeToEditablePath,
  toSvgPath,
  vertices,
  type PathCmd,
} from './edit-points'
import { isDuplicateDragModifier, isMac, isToggleModifier } from './platform-modifiers'
import { constrainAxis } from './drag-axis-lock'
import { dblClickActionFor } from './dblclick-action'
import type { ContextTab } from './components/context-tabs'
import {
  setChoreographyKonvaRuntime,
  slideChoreography,
  type EntranceTargetInput,
} from './generation-choreography'
import {
  getSlidesStreamState,
  subscribeSlidesStreamState,
  type SlidesStreamPreviewState,
} from './ai/SlidesStreamOverlay'

type LumAlpha = { lum: number; alpha: number }

function colorLumAlpha(color: string): LumAlpha | null {
  const c = color.trim()
  let r: number, g: number, b: number
  let a = 1
  const hex6 = /^#([0-9a-f]{6})([0-9a-f]{2})?/i.exec(c)
  const hex3 = /^#([0-9a-f]{3})$/i.exec(c)
  const rgb = /^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+%?))?/i.exec(c)
  if (hex6) {
    r = parseInt(hex6[1]!.slice(0, 2), 16)
    g = parseInt(hex6[1]!.slice(2, 4), 16)
    b = parseInt(hex6[1]!.slice(4, 6), 16)
    if (hex6[2]) a = parseInt(hex6[2], 16) / 255
  } else if (hex3) {
    r = parseInt(hex3[1]![0]! + hex3[1]![0]!, 16)
    g = parseInt(hex3[1]![1]! + hex3[1]![1]!, 16)
    b = parseInt(hex3[1]![2]! + hex3[1]![2]!, 16)
  } else if (rgb) {
    r = Number(rgb[1])
    g = Number(rgb[2])
    b = Number(rgb[3])
    if (rgb[4]) a = rgb[4].endsWith('%') ? Number(rgb[4].slice(0, -1)) / 100 : Number(rgb[4])
  } else {
    return null
  }
  if (!Number.isFinite(a)) a = 1
  return {
    lum: (0.299 * r + 0.587 * g + 0.114 * b) / 255,
    alpha: Math.max(0, Math.min(1, a)),
  }
}

const imageLumCache = new WeakMap<HTMLImageElement, LumAlpha | null>()
function imageLumAlpha(img: HTMLImageElement | undefined): LumAlpha | null {
  if (!img || !img.complete || !img.naturalWidth) return null
  const hit = imageLumCache.get(img)
  if (hit !== undefined) return hit
  let out: LumAlpha | null
  try {
    const c = document.createElement('canvas')
    c.width = 8
    c.height = 8
    const ctx = c.getContext('2d')!
    ctx.drawImage(img, 0, 0, 8, 8)
    const d = ctx.getImageData(0, 0, 8, 8).data
    let sum = 0
    let cover = 0
    for (let i = 0; i < d.length; i += 4) {
      const a = d[i + 3]! / 255
      sum += ((0.299 * d[i]! + 0.587 * d[i + 1]! + 0.114 * d[i + 2]!) / 255) * a
      cover += a
    }
    out = cover > 0 ? { lum: sum / cover, alpha: cover / (d.length / 4) } : { lum: 1, alpha: 0 }
  } catch {
    out = null
  }
  imageLumCache.set(img, out)
  return out
}

function fillLumAlpha(fill: RenderFill, images: Map<string, HTMLImageElement>): LumAlpha | null {
  if (fill.kind === 'solid') return colorLumAlpha(fill.color)
  if (fill.kind === 'gradient') {
    const stops = fill.stops
      .map((s) => colorLumAlpha(s.color))
      .filter((v): v is LumAlpha => v != null)
    if (!stops.length) return null
    const cover = stops.reduce((acc, s) => acc + s.alpha, 0)
    return {
      lum: cover > 0 ? stops.reduce((acc, s) => acc + s.lum * s.alpha, 0) / cover : 1,
      alpha: cover / stops.length,
    }
  }
  if (fill.kind === 'image') {
    const la = imageLumAlpha(fill.dataUrl ? images.get(fill.dataUrl) : undefined)
    return la && { lum: la.lum, alpha: la.alpha * (fill.alpha ?? 1) }
  }
  return null
}

function slideBackgroundIsDark(slide: RenderSlide, images: Map<string, HTMLImageElement>): boolean {
  let lum: number | null = null
  const blend = (la: LumAlpha | null) => {
    if (!la || la.alpha <= 0) return
    lum = la.alpha >= 1 ? la.lum : la.lum * la.alpha + (lum ?? 1) * (1 - la.alpha)
  }
  const tol = 2
  const coversPage = (n: RenderNode, ox: number, oy: number): boolean =>
    !n.box.rotationDeg &&
    ox + n.box.x <= tol &&
    oy + n.box.y <= tol &&
    ox + n.box.x + n.box.w >= slide.widthPx - tol &&
    oy + n.box.y + n.box.h >= slide.heightPx - tol

  const visit = (nodes: RenderNode[], ox: number, oy: number, inherited: boolean) => {
    for (const n of nodes) {
      const flagged = inherited || !!n.background || !!n.decoration
      if (!n.background && !(flagged && coversPage(n, ox, oy))) continue
      if (n.type === 'group') {
        if (!n.box.rotationDeg)
          visit((n as GroupRenderNode).children, ox + n.box.x, oy + n.box.y, true)
        continue
      }
      if (n.type === 'picture') {
        const pic = n as PictureRenderNode
        const la = imageLumAlpha(pic.dataUrl ? images.get(pic.dataUrl) : undefined)
        blend(la && { lum: la.lum, alpha: la.alpha * (pic.opacity ?? 1) })
      } else if (n.type === 'shape' || n.type === 'text') {
        blend(fillLumAlpha((n as ShapeRenderNode).fill, images))
      }
    }
  }
  blend(fillLumAlpha(slide.background, images))
  visit(slide.nodes, 0, 0, false)
  return (lum ?? 1) < 0.5
}

function regionIsDark(
  slide: RenderSlide,
  images: Map<string, HTMLImageElement>,
  region: { x: number; y: number; w: number; h: number },
): boolean {
  const area = region.w * region.h
  if (!(area > 0)) return slideBackgroundIsDark(slide, images)
  let lum: number | null = null
  const blend = (la: LumAlpha | null, cover: number) => {
    if (!la || la.alpha <= 0 || cover <= 0) return
    const a = Math.min(1, la.alpha * cover)
    lum = a >= 1 ? la.lum : la.lum * a + (lum ?? 1) * (1 - a)
  }
  const coverage = (x: number, y: number, w: number, h: number): number => {
    const ix = Math.max(0, Math.min(x + w, region.x + region.w) - Math.max(x, region.x))
    const iy = Math.max(0, Math.min(y + h, region.y + region.h) - Math.max(y, region.y))
    return (ix * iy) / area
  }

  const visit = (nodes: RenderNode[], ox: number, oy: number) => {
    for (const n of nodes) {
      const cover = coverage(ox + n.box.x, oy + n.box.y, n.box.w, n.box.h)

      if (cover <= 0 && n.type !== 'table') continue
      if (n.type === 'group') {
        if (!n.box.rotationDeg) visit((n as GroupRenderNode).children, ox + n.box.x, oy + n.box.y)
        continue
      }
      if (n.type === 'picture') {
        const pic = n as PictureRenderNode
        const la = imageLumAlpha(pic.dataUrl ? images.get(pic.dataUrl) : undefined)
        blend(la && { lum: la.lum, alpha: la.alpha * (pic.opacity ?? 1) }, cover)
      } else if (n.type === 'shape' || n.type === 'text') {
        blend(fillLumAlpha((n as ShapeRenderNode).fill, images), cover)
      } else if (n.type === 'table') {
        const tbl = n as TableRenderNode
        if (tbl.bgFill && cover > 0) blend(fillLumAlpha(tbl.bgFill, images), cover)

        const placed = { ...n.box, x: ox + n.box.x, y: oy + n.box.y }
        for (const c of tbl.cells) {
          const cb = tableCellOverlayBox(placed, c)
          blend(fillLumAlpha(c.fill, images), coverage(cb.x, cb.y, cb.w, cb.h))
        }
      } else if (n.type === 'chart') {
        const chart = n as ChartRenderNode
        if (chart.bgFill) blend(fillLumAlpha(chart.bgFill, images), cover)
        const plot = chart.plotRect
        if (plot?.fill) {
          const px = ox + n.box.x + plot.x
          const py = oy + n.box.y + plot.y
          blend(fillLumAlpha(plot.fill, images), coverage(px, py, plot.w, plot.h))
        }
      }
    }
  }
  blend(fillLumAlpha(slide.background, images), 1)
  visit(slide.nodes, 0, 0)
  return (lum ?? 1) < 0.5
}

export function selectionChromeColor(
  slide: RenderSlide,
  images: Map<string, HTMLImageElement>,
  region?: { x: number; y: number; w: number; h: number } | null,
): string {
  const dark = region ? regionIsDark(slide, images, region) : slideBackgroundIsDark(slide, images)
  return dark ? CANVAS_COLORS.selection.darkBg : CANVAS_COLORS.selection.lightBg
}

const ROTATER_SIZE = 19
let rotaterIcon: HTMLCanvasElement | null = null
function getRotaterIcon(): HTMLCanvasElement {
  if (rotaterIcon) return rotaterIcon
  const k = 4
  const s = ROTATER_SIZE * k
  const c = document.createElement('canvas')
  c.width = s
  c.height = s
  const ctx = c.getContext('2d')!
  const mid = s / 2

  ctx.beginPath()
  ctx.arc(mid, mid, mid - k, 0, Math.PI * 2)
  ctx.fillStyle = CANVAS_COLORS.rotatePlate
  ctx.fill()
  ctx.lineWidth = k * 0.85
  ctx.strokeStyle = CANVAS_COLORS.rotateInk
  ctx.stroke()

  const r = mid * 0.46
  const end = (Math.PI * 4) / 3
  ctx.beginPath()
  ctx.arc(mid, mid, r, -Math.PI / 3, end)
  ctx.lineWidth = 1.4 * k
  ctx.lineCap = 'round'
  ctx.stroke()

  const ex = mid + r * Math.cos(end)
  const ey = mid + r * Math.sin(end)
  const tx = -Math.sin(end)
  const ty = Math.cos(end)
  const len = 2.7 * k
  const half = 1.75 * k
  ctx.beginPath()
  ctx.moveTo(ex + tx * len, ey + ty * len)
  ctx.lineTo(ex - ty * half, ey + tx * half)
  ctx.lineTo(ex + ty * half, ey - tx * half)
  ctx.closePath()
  ctx.fillStyle = CANVAS_COLORS.rotateInk
  ctx.fill()
  rotaterIcon = c
  return c
}

const setStageCursor = (e: Konva.KonvaEventObject<Event>, cursor: string) => {
  const st = e.target.getStage()
  if (st) st.container().style.cursor = cursor
}

function makeRotateCursor(sizePx: number): string {
  const size = Math.max(10, Math.round(sizePx))
  const arc = 'M16 5.07A8 8 0 1 1 8 5.07'
  const head = 'M11.64 2.97L9.35 7.41L6.65 2.73Z'
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 24 24">` +
    '<g fill="none" stroke-linecap="round">' +
    `<path d="${arc}" stroke="${CANVAS_COLORS.rotatePlate}" stroke-width="5.5"/>` +
    `<path d="${head}" fill="${CANVAS_COLORS.rotatePlate}" stroke="${CANVAS_COLORS.rotatePlate}" stroke-width="3" stroke-linejoin="round"/>` +
    `<path d="${arc}" stroke="${CANVAS_COLORS.rotateInk}" stroke-width="2.4"/>` +
    `<path d="${head}" fill="${CANVAS_COLORS.rotateInk}"/>` +
    '</g></svg>'
  const hot = Math.floor(size / 2)
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}") ${hot} ${hot}, crosshair`
}

function styleRotaterAnchor(anchor: Konva.Rect, size: number): void {
  if (!anchor.hasName('rotater')) return
  anchor.setAttrs({
    width: size,
    height: size,
    offsetX: size / 2,
    offsetY: size / 2,
    cornerRadius: size / 2,
    strokeEnabled: false,
    fillPriority: 'pattern',
    fillPatternImage: getRotaterIcon(),
    fillPatternRepeat: 'no-repeat',
    fillPatternScale: { x: size / (ROTATER_SIZE * 4), y: size / (ROTATER_SIZE * 4) },
  })
}

function findNodeDeep(nodes: RenderNode[], id: string): RenderNode | undefined {
  for (const n of nodes) {
    if (n.sourceId === id) return n
    if (n.type === 'group') {
      const c = findNodeDeep((n as GroupRenderNode).children, id)
      if (c) return c
    }
  }
  return undefined
}

export interface SlideCanvasHandle {

  startNodeDrag: (sourceId: string, ev: MouseEvent) => void
}

interface Props {
  ref?: React.Ref<SlideCanvasHandle>
  slide: RenderSlide
  selectedIds: string[]
  onSelect: (sourceId: string | null, additive?: boolean) => void

  onEditText: (sourceId: string, caret?: EditCaret) => void

  onTransform: (
    sourceId: string,
    box: { x: number; y: number; w: number; h: number; rotationDeg: number },
    preview?: boolean,
    groupId?: string,
  ) => void

  onEditTableCell: (sourceId: string, row: number, col: number) => void

  onPlayMedia?: (sourceId: string) => void

  onOpenContextTab?: (tab: ContextTab) => void

  onContextMenu: (
    sourceId: string | null,
    clientX: number,
    clientY: number,
    cell?: { row: number; col: number },
  ) => void

  onTableColResize: (sourceId: string, col: number, wPx: number) => void
  onTableRowResize?: (sourceId: string, row: number, hPx: number) => void
  images: Map<string, HTMLImageElement>

  editingText?: { sourceId: string; cell?: { row: number; col: number } } | null

  zoom?: number

  onMarqueeSelect?: (sourceIds: string[]) => void

  onDuplicateTo?: (sourceIds: string[], dxPx: number, dyPx: number) => void

  onTransformCancel?: (
    sourceId: string,
    startBox: { x: number; y: number; w: number; h: number; rotationDeg: number },
    groupId?: string,
  ) => void

  onTransformMulti?: (
    items: Array<{
      sourceId: string
      groupId?: string
      box: { x: number; y: number; w: number; h: number; rotationDeg: number }
    }>,
  ) => void

  enteredGroupId?: string | null

  onEnterGroup?: (groupId: string, childId: string | null) => void

  onEditConnectorEndpoints?: (
    sourceId: string,
    ep: {
      x1: number
      y1: number
      x2: number
      y2: number
      start?: { targetId: string; idx: number } | null
      end?: { targetId: string; idx: number } | null
    },
  ) => void

  drawMode?: { kind: string } | null

  onDrawCommit?: (rect: DrawRect) => void

  onDrawCancel?: () => void

  onAdjust?: (sourceId: string, adjust: Record<string, number>, preview: boolean) => void

  editPoints?: EditPointsState | null
  onEditPoints?: (
    sourceId: string,
    path: { w: number; h: number; cmds: PathCmd[] },
    preview: boolean,
  ) => void
  onEditPointsVertex?: (vertex: number | null) => void
  onEditPointsDragging?: (dragging: boolean) => void

  generationActivity?: {
    active: boolean
    route?: 'native' | 'image-guided' | undefined
    stage?: string | undefined
  } | null
}

export const CANVAS_BLEED = 160

const hidePhPromptsListeners = new Set<() => void>()
window.addEventListener('neuprose:hide-ph-prompts', () => {
  for (const l of hidePhPromptsListeners) l()
})
const subscribeHidePhPrompts = (cb: () => void) => {
  hidePhPromptsListeners.add(cb)
  return () => {
    hidePhPromptsListeners.delete(cb)
  }
}
const getHidePhPrompts = () =>
  !!(window as { __neuproseHidePhPrompts?: boolean }).__neuproseHidePhPrompts

const ROTATION_SNAPS = [0, 45, 90, 135, 180, 225, 270, 315]
const ROTATION_SNAP_TOLERANCE = 5

function nodeIdFromTarget(t: Konva.Node | null): string | null {
  while (t && t !== t.getStage()) {
    const id = typeof t.id === 'function' ? t.id() : ''
    if (id && id.startsWith('node_')) return id.slice('node_'.length)
    t = t.getParent()
  }
  return null
}

export const DENSE_SLIDE_NODE_COUNT = 300

function countNodes(nodes: RenderNode[]): number {
  let n = 0
  for (const node of nodes) {
    n += 1
    if (node.type === 'group') n += countNodes((node as GroupRenderNode).children)
  }
  return n
}

export const LIGHT_SLIDE_NODE_COUNT = 100

export function canvasPixelRatio(devicePixelRatio: number, zoom: number, nodeCount = 0): number {
  if (nodeCount >= DENSE_SLIDE_NODE_COUNT) return Math.min(devicePixelRatio || 1, 2)
  const cap = nodeCount < LIGHT_SLIDE_NODE_COUNT ? 6 : 3
  return Math.min((devicePixelRatio || 1) * Math.max(zoom, 1), cap)
}

function chromeHairline(zoom: number, nodeCount = 0): number {
  const dpr = window.devicePixelRatio || 1
  const z = Math.max(zoom, 0.1)
  return Math.max(1.5 / (dpr * z), 1.7 / canvasPixelRatio(dpr, zoom, nodeCount))
}

function applyChromeZoom(tr: Konva.Transformer, zoom: number, nodeCount: number): void {
  const z = Math.max(zoom, 0.1)
  const cs = Math.min(1, Math.sqrt(z))
  const hl = chromeHairline(zoom, nodeCount)
  tr.setAttrs({
    borderStrokeWidth: hl,
    anchorStrokeWidth: hl,
    anchorSize: (8 * cs) / z,
    rotateAnchorOffset: (50 * cs) / z,
    anchorStyleFunc: (a: Konva.Rect) => styleRotaterAnchor(a, (ROTATER_SIZE * cs) / z),
  })
  tr.forceUpdate()
  tr.getLayer()?.batchDraw()
}

const ADJUST_HANDLE_FILL = CANVAS_COLORS.adjustFill
const ADJUST_HANDLE_STROKE = CANVAS_COLORS.adjustStroke

const EDIT_POINT_FILL = CANVAS_COLORS.editPointFill
const EDIT_POINT_CONTROL_FILL = CANVAS_COLORS.editPointControlFill
const EDIT_POINT_SIZE = 7

function boxMappers(b: ShapeRenderNode['box']) {
  const rot = ((b.rotationDeg || 0) * Math.PI) / 180
  const cos = Math.cos(rot)
  const sin = Math.sin(rot)
  const toStage = (px: number, py: number) => {
    const lx = b.flipH ? b.w - px : px
    const ly = b.flipV ? b.h - py : py
    const dx = lx - b.w / 2
    const dy = ly - b.h / 2
    return { x: b.x + b.w / 2 + dx * cos - dy * sin, y: b.y + b.h / 2 + dx * sin + dy * cos }
  }
  const toLocal = (sx: number, sy: number) => {
    const dx = sx - (b.x + b.w / 2)
    const dy = sy - (b.y + b.h / 2)
    let lx = b.w / 2 + dx * cos + dy * sin
    let ly = b.h / 2 - dx * sin + dy * cos
    if (b.flipH) lx = b.w - lx
    if (b.flipV) ly = b.h - ly
    return { x: lx, y: ly }
  }
  return { toStage, toLocal }
}

function EditPointsHandles({
  node,
  zoom,
  chromeScale,
  chrome,
  selected,
  onSelectVertex,
  onChange,
  onDragging,
}: {
  node: ShapeRenderNode
  zoom: number
  chromeScale: number
  chrome: string
  selected: number | null
  onSelectVertex: (vertex: number | null) => void
  onChange: (path: { w: number; h: number; cmds: PathCmd[] }, preview: boolean) => void
  onDragging: (dragging: boolean) => void
}) {
  const b = node.box
  const base = useMemo(() => shapeToEditablePath(node), [node])
  const [live, setLive] = useState<PathCmd[] | null>(null)
  const dragRef = useRef<{ cmds: PathCmd[]; sx: number; sy: number } | null>(null)
  useEffect(() => {
    if (!dragRef.current) setLive(null)
  }, [node])
  const cmds = live ?? base
  if (!cmds) return null
  const { toStage, toLocal } = boxMappers(b)
  const z = Math.max(zoom, 0.1)
  const size = (EDIT_POINT_SIZE * chromeScale) / z
  const verts = vertices(cmds)
  const sel = selected != null ? verts[selected] : undefined
  const commit = (next: PathCmd[], preview: boolean) => {
    setLive(next)
    onChange({ w: b.w, h: b.h, cmds: next }, preview)
  }

  const localDelta = (t: Konva.Node) => {
    const d = dragRef.current!
    const a = toLocal(d.sx, d.sy)
    const c = toLocal(t.x(), t.y())
    return { dx: c.x - a.x, dy: c.y - a.y }
  }
  const startDrag = (t: Konva.Node) => {
    dragRef.current = { cmds, sx: t.x(), sy: t.y() }
    onDragging(true)
  }
  const dragHandlers = (apply: (cmds: PathCmd[], dx: number, dy: number) => PathCmd[]) => ({
    draggable: true,
    onDragStart: (e: Konva.KonvaEventObject<DragEvent>) => startDrag(e.target),
    onDragMove: (e: Konva.KonvaEventObject<DragEvent>) => {
      const d = dragRef.current
      if (!d) return
      const { dx, dy } = localDelta(e.target)
      commit(apply(d.cmds, dx, dy), true)
    },
    onDragEnd: (e: Konva.KonvaEventObject<DragEvent>) => {
      const d = dragRef.current
      if (!d) return
      const { dx, dy } = localDelta(e.target)
      dragRef.current = null
      commit(apply(d.cmds, dx, dy), false)
      onDragging(false)
    },
  })
  const square = (p: { x: number; y: number }, fill: string) => ({
    x: p.x,
    y: p.y,
    width: size,
    height: size,
    offsetX: size / 2,
    offsetY: size / 2,
    fill,
    stroke: fill === EDIT_POINT_FILL ? EDIT_POINT_CONTROL_FILL : EDIT_POINT_FILL,
    strokeWidth: 1 / z,
  })
  const outline = toSvgPath(
    cmds.map((c) => {
      const pts: number[] = []
      for (let i = 0; i < c.pts.length; i += 2) {
        const p = toStage(c.pts[i]!, c.pts[i + 1]!)
        pts.push(p.x, p.y)
      }
      return { op: c.op, pts }
    }),
  )
  return (
    <>
      <Path
        data={outline}
        stroke={chrome}
        strokeWidth={1 / z}
        opacity={0}
        hitStrokeWidth={(10 * chromeScale) / z}
        onDblClick={(e) => {
          const p = e.target.getRelativePointerPosition()
          if (!p) return
          const l = toLocal(p.x, p.y)
          const hit = nearestOnPath(cmds, l.x, l.y)
          if (!hit || hit.dist > (10 * chromeScale) / z) return
          const next = insertVertex(cmds, hit.cmd, hit.t)
          commit(next, false)
          onSelectVertex(vertices(next).findIndex((v) => v.cmd === hit.cmd))
        }}
      />
      {sel &&
        (['in', 'out'] as const).map((which) => {
          const h = which === 'in' ? sel.cIn : sel.cOut
          if (!h) return null
          const from = toStage(sel.x, sel.y)
          const to = toStage(h.x, h.y)
          return (
            <React.Fragment key={which}>
              <Line points={[from.x, from.y, to.x, to.y]} stroke={chrome} strokeWidth={1 / z} />
              <Rect
                {...square(to, EDIT_POINT_CONTROL_FILL)}
                {...dragHandlers((c, dx, dy) =>
                  moveControl(c, vertices(c)[selected!]!, which, dx, dy),
                )}
              />
            </React.Fragment>
          )
        })}
      {verts.map((v, i) => {
        const p = toStage(v.x, v.y)
        return (
          <Rect
            key={i}
            {...square(p, EDIT_POINT_FILL)}
            {...(i === selected ? { stroke: chrome, strokeWidth: 2 / z } : {})}
            onMouseDown={() => onSelectVertex(i)}
            {...dragHandlers((c, dx, dy) => moveVertex(c, vertices(c)[i]!, dx, dy))}
          />
        )
      })}
    </>
  )
}

function AdjustHandles({
  node,
  zoom,
  chromeScale,
  onAdjust,
}: {
  node: ShapeRenderNode
  zoom: number
  chromeScale: number
  onAdjust: (adjust: Record<string, number>, preview: boolean) => void
}) {
  const specs = adjustHandleSpecs(node)
  if (!specs.length) return null
  const b = node.box
  const val = (k: string, d: number) => node.adjust?.[k] ?? d

  const fullAdjust = (): Record<string, number> => {
    const out: Record<string, number> = { ...(node.adjust ?? {}) }
    for (const sp of specs) for (const k of sp.keys) if (out[k.name] == null) out[k.name] = k.def
    return out
  }
  const { toStage, toLocal } = boxMappers(b)
  const z = Math.max(zoom, 0.1)
  return (
    <>
      {specs.map((spec) => {
        const p = spec.pos(b.w, b.h, val)
        const s = toStage(p.x, p.y)
        const valuesAt = (t: Konva.Node) => {
          const l = toLocal(t.x(), t.y())
          return spec.values(b.w, b.h, l.x, l.y, val)
        }
        return (
          <Circle
            key={spec.keys.map((k) => k.name).join('-')}
            x={s.x}
            y={s.y}
            radius={(5 * chromeScale) / z}
            fill={ADJUST_HANDLE_FILL}
            stroke={ADJUST_HANDLE_STROKE}
            strokeWidth={1 / z}
            draggable
            onDragMove={(e) => {
              const merged = { ...fullAdjust(), ...valuesAt(e.target) }

              const np = spec.pos(b.w, b.h, (k, d) => merged[k] ?? d)
              const ns = toStage(np.x, np.y)
              e.target.position(ns)
              onAdjust(merged, true)
            }}
            onDragEnd={(e) => {
              onAdjust({ ...fullAdjust(), ...valuesAt(e.target) }, false)
            }}
          />
        )
      })}
    </>
  )
}

export function SlideCanvas({
  slide,
  selectedIds,
  onSelect,
  onEditText,
  onTransform,
  onEditTableCell,
  onTableColResize,
  onTableRowResize,
  onPlayMedia,
  onOpenContextTab,
  onContextMenu,
  images,
  editingText,
  zoom = 1,
  onMarqueeSelect,
  onDuplicateTo,
  onTransformMulti,
  onTransformCancel,
  enteredGroupId,
  onEnterGroup,
  onEditConnectorEndpoints,
  drawMode,
  onDrawCommit,
  onDrawCancel,
  onAdjust,
  editPoints,
  onEditPoints,
  onEditPointsVertex,
  onEditPointsDragging,
  generationActivity,
  ref,
}: Props) {
  const trRef = useRef<Konva.Transformer>(null)
  const layerRef = useRef<Konva.Layer>(null)
  const stageRef = useRef<Konva.Stage>(null)

  useImperativeHandle(ref, () => ({
    startNodeDrag(sourceId, ev) {
      const stage = stageRef.current
      const n = stage?.findOne<Konva.Node>(`#node_${sourceId}`)
      if (!stage || !n?.draggable()) return

      stage.setPointersPositions(ev)
      n.fire('mousedown', { evt: ev, type: 'mousedown', target: n, currentTarget: n }, false)
    },
  }))

  const nodeCount = useMemo(() => countNodes(slide.nodes), [slide])
  const dense = nodeCount >= DENSE_SLIDE_NODE_COUNT

  const [settledZoom, setSettledZoom] = useState(zoom)
  useEffect(() => {
    if (settledZoom === zoom) return
    const t = window.setTimeout(() => setSettledZoom(zoom), 150)
    return () => window.clearTimeout(t)
  }, [zoom, settledZoom])

  useEffect(() => {
    let live = true
    const redraw = () => {
      if (!live) return
      for (const l of stageRef.current?.getLayers() ?? []) l.batchDraw()
    }
    document.fonts?.ready?.then(redraw).catch(() => {})
    document.fonts?.addEventListener?.('loadingdone', redraw)
    return () => {
      live = false
      document.fonts?.removeEventListener?.('loadingdone', redraw)
    }
  }, [])

  useEffect(() => {
    const apply = () => {
      const ratio = canvasPixelRatio(window.devicePixelRatio, settledZoom, nodeCount)
      for (const l of stageRef.current?.getLayers() ?? []) {
        if (l.getCanvas().getPixelRatio() !== ratio) {
          l.getCanvas().setPixelRatio(ratio)
          l.batchDraw()
        }
      }
    }
    apply()
    let mq: MediaQueryList | null = null
    const onDprChange = () => {
      apply()
      arm()
    }
    const arm = () => {
      mq?.removeEventListener('change', onDprChange)
      mq = window.matchMedia(`(resolution: ${window.devicePixelRatio}dppx)`)
      mq.addEventListener('change', onDprChange)
    }
    arm()
    return () => mq?.removeEventListener('change', onDprChange)
  }, [settledZoom, slide, nodeCount])
  const [guides, setGuides] = useState<Guide[]>([])

  const [spacing, setSpacing] = useState<SpacingIndicator[]>([])
  const [sizeMatch, setSizeMatch] = useState<{ w: string[]; h: string[] } | null>(null)
  const sizeMatchKeyRef = useRef('')

  const suppressClickRef = useRef(false)

  const backgroundIds = useMemo(
    () => new Set(slide.nodes.filter((n) => n.background).map((n) => n.sourceId)),
    [slide],
  )

  const [marquee, setMarquee] = useState<{ x1: number; y1: number; x2: number; y2: number } | null>(
    null,
  )
  const marqueeRef = useRef<{ x1: number; y1: number; x2: number; y2: number } | null>(null)
  const marqueeCleanupRef = useRef<(() => void) | null>(null)
  useEffect(() => () => marqueeCleanupRef.current?.(), [])

  const beginMarquee = (
    stage: Konva.Stage,
    start: { x: number; y: number },
    keep: string[] | null,
  ) => {
    marqueeCleanupRef.current?.()
    marqueeRef.current = { x1: start.x, y1: start.y, x2: start.x, y2: start.y }
    setMarquee(null)
    const onMove = (ev: MouseEvent) => {
      const m = marqueeRef.current
      if (!m) return
      stage.setPointersPositions(ev)
      const raw = stage.getPointerPosition()
      if (!raw) return
      m.x2 = raw.x - CANVAS_BLEED
      m.y2 = raw.y - CANVAS_BLEED

      if (Math.hypot(m.x2 - m.x1, m.y2 - m.y1) * zoom > 3) setMarquee({ ...m })
    }
    const finish = () => {
      marqueeCleanupRef.current?.()
      const m = marqueeRef.current
      marqueeRef.current = null
      if (!m) return
      setMarquee(null)
      if (Math.hypot(m.x2 - m.x1, m.y2 - m.y1) * zoom <= 3) return
      suppressClickRef.current = true
      const [lx, rx] = m.x1 < m.x2 ? [m.x1, m.x2] : [m.x2, m.x1]
      const [ty, by] = m.y1 < m.y2 ? [m.y1, m.y2] : [m.y2, m.y1]
      const inside = slide.nodes
        .filter((n) => {
          if (n.decoration || n.background) return false
          const b = n.box
          return b.x >= lx && b.x + b.w <= rx && b.y >= ty && b.y + b.h <= by
        })
        .map((n) => n.sourceId)
      const ids = keep ? [...keep, ...inside.filter((id) => !keep.includes(id))] : inside
      if (ids.length) onMarqueeSelect!(ids)
      else if (!keep) onSelect(null)
    }
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', finish)
    marqueeCleanupRef.current = () => {
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', finish)
      marqueeCleanupRef.current = null
    }
  }

  const chromeScale = Math.min(1, Math.sqrt(Math.max(zoom, 0.1)))

  const rotateCursor = useMemo(
    () => makeRotateCursor(ROTATER_SIZE * chromeScale * 1.3),
    [chromeScale],
  )

  const selStroke = useMemo(() => {
    const boxes = selectedIds
      .map((id) => slide.nodes.find((n) => n.sourceId === id)?.box)
      .filter((b): b is NonNullable<typeof b> => !!b)
    let region: { x: number; y: number; w: number; h: number } | null = null
    if (boxes.length === selectedIds.length && boxes.length > 0) {
      const x = Math.min(...boxes.map((b) => b.x))
      const y = Math.min(...boxes.map((b) => b.y))
      region = {
        x,
        y,
        w: Math.max(...boxes.map((b) => b.x + b.w)) - x,
        h: Math.max(...boxes.map((b) => b.y + b.h)) - y,
      }
    }
    return selectionChromeColor(slide, images, region)
  }, [slide, images, selectedIds])

  const hairline = useMemo(() => chromeHairline(zoom, nodeCount), [zoom, nodeCount])

  useEffect(() => {
    const onPreview = (e: Event) => {
      const z = (e as CustomEvent<number>).detail
      if (typeof z !== 'number' || !trRef.current) return
      applyChromeZoom(trRef.current, z, nodeCount)
    }
    window.addEventListener(ZOOM_PREVIEW_EVENT, onPreview)
    return () => window.removeEventListener(ZOOM_PREVIEW_EVENT, onPreview)
  }, [nodeCount])

  const drawRef = useRef<{ x1: number; y1: number; x2: number; y2: number; shift: boolean } | null>(
    null,
  )
  const [drawPreview, setDrawPreview] = useState<DrawRect | null>(null)

  useEffect(() => {
    if (!drawMode) {
      drawRef.current = null
      setDrawPreview(null)
      return
    }
    const onKey = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') {
        drawRef.current = null
        setDrawPreview(null)
        onDrawCancel?.()
        return
      }
      if (ev.key === 'Shift') {
        const d = drawRef.current
        if (!d) return
        d.shift = ev.type === 'keydown'
        setDrawPreview(resolveDrawRect(drawMode.kind, d.x1, d.y1, d.x2, d.y2, d.shift))
      }
    }
    window.addEventListener('keydown', onKey)
    window.addEventListener('keyup', onKey)
    return () => {
      window.removeEventListener('keydown', onKey)
      window.removeEventListener('keyup', onKey)
    }
  }, [drawMode, onDrawCancel])

  const [shiftHeld, setShiftHeld] = useState(false)
  const [ctrlHeld, setCtrlHeld] = useState(false)
  useEffect(() => {
    const setSnaps = (fine: boolean) => {
      const tr = trRef.current
      if (!tr) return
      tr.rotationSnaps(fine ? Array.from({ length: 24 }, (_, i) => i * 15) : ROTATION_SNAPS)
      tr.rotationSnapTolerance(fine ? 7.5 : ROTATION_SNAP_TOLERANCE)
    }
    const onKey = (e: KeyboardEvent) => {
      setSnaps(e.shiftKey)
      setShiftHeld(e.shiftKey)
      setCtrlHeld(e.ctrlKey)
    }
    const onBlur = () => {
      setSnaps(false)
      setShiftHeld(false)
      setCtrlHeld(false)
    }
    window.addEventListener('keydown', onKey)
    window.addEventListener('keyup', onKey)
    window.addEventListener('blur', onBlur)
    return () => {
      window.removeEventListener('keydown', onKey)
      window.removeEventListener('keyup', onKey)
      window.removeEventListener('blur', onBlur)
    }
  }, [])

  const gestureCancelRef = useRef(false)
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'Escape') return
      const stage = stageRef.current
      const tr = trRef.current
      if (!stage) return
      if (marqueeRef.current) {
        e.preventDefault()
        e.stopPropagation()
        marqueeCleanupRef.current?.()
        marqueeRef.current = null
        setMarquee(null)
        return
      }
      const dragging = stage.find((n: Konva.Node) => n.isDragging())
      const transforming = !!tr && (tr as unknown as { _transforming?: boolean })._transforming
      if (!dragging.length && !transforming) return
      e.preventDefault()
      e.stopPropagation()
      gestureCancelRef.current = true
      if (transforming) tr!.stopTransform()
      dragging[0]?.stopDrag()
      queueMicrotask(() => {
        gestureCancelRef.current = false
      })
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])

  type GestureItem = Parameters<NonNullable<Props['onTransformMulti']>>[0][number]
  const gestureBatchRef = useRef<{
    items: GestureItem[]
    dup: { ids: string[]; dx: number; dy: number } | null
    scheduled: boolean
  }>({ items: [], dup: null, scheduled: false })
  const scheduleGestureFlush = () => {
    const b = gestureBatchRef.current
    if (b.scheduled) return
    b.scheduled = true
    queueMicrotask(() => {
      const { items, dup } = b
      b.items = []
      b.dup = null
      b.scheduled = false
      if (dup && onDuplicateTo) onDuplicateTo(dup.ids, dup.dx, dup.dy)
      if (items.length > 1 && onTransformMulti) onTransformMulti(items)
      else for (const it of items) onTransform(it.sourceId, it.box, undefined, it.groupId)
    })
  }
  const commitGesture: Props['onTransform'] = (sourceId, box, preview, groupId) => {
    if (preview) {
      onTransform(sourceId, box, preview, groupId)
      return
    }
    gestureBatchRef.current.items.push({ sourceId, box, ...(groupId ? { groupId } : {}) })
    scheduleGestureFlush()
  }
  const requestDuplicate = (sourceId: string, dx: number, dy: number) => {
    const b = gestureBatchRef.current
    if (b.dup) b.dup.ids.push(sourceId)
    else b.dup = { ids: [sourceId], dx, dy }
    scheduleGestureFlush()
  }

  useEffect(() => {
    const tr = trRef.current
    const layer = layerRef.current
    if (!tr || !layer) return
    const nodes = selectedIds
      .filter((id) => {
        const n = findNodeDeep(slide.nodes, id)

        return n && (selectedIds.length > 1 || !isConnectorNode(n)) && id !== editPoints?.sourceId
      })
      .map((id) => layer.findOne(`#node_${id}`))
      .filter((n): n is Konva.Node => !!n)
    tr.nodes(nodes)
    tr.getLayer()?.batchDraw()
  }, [selectedIds, slide, enteredGroupId, editPoints?.sourceId])

  const snapTargets = (excludeIds: string[]): SnapTarget[] => {
    const list: SnapTarget[] = [
      { v: [slide.widthPx / 2], h: [slide.heightPx / 2] },
      { v: [0, slide.widthPx], h: [0, slide.heightPx] },
    ]
    for (const n of slide.nodes) {
      if (excludeIds.includes(n.sourceId) || n.decoration || n.background) continue
      const b = n.box
      list.push({ v: [b.x, b.x + b.w / 2, b.x + b.w], h: [b.y, b.y + b.h / 2, b.y + b.h] })
    }
    return list
  }

  const spacingBoxes = (excludeIds: string[]) =>
    slide.nodes
      .filter((n) => !excludeIds.includes(n.sourceId) && !n.decoration && !n.background)
      .map((n) => ({ x: n.box.x, y: n.box.y, w: n.box.w, h: n.box.h }))

  const selBBox = useMemo(() => {
    if (selectedIds.length < 2) return null
    const boxes = selectedIds
      .map((id) => slide.nodes.find((n) => n.sourceId === id))
      .filter((n): n is RenderNode => !!n)
      .map((n) => n.box)
    if (boxes.length !== selectedIds.length) return null
    const x = Math.min(...boxes.map((b) => b.x))
    const y = Math.min(...boxes.map((b) => b.y))
    return {
      x,
      y,
      w: Math.max(...boxes.map((b) => b.x + b.w)) - x,
      h: Math.max(...boxes.map((b) => b.y + b.h)) - y,
    }
  }, [selectedIds, slide])

  const ratioLocked =
    shiftHeld ||
    (selectedIds.length > 0 &&
      selectedIds.every((id) => findNodeDeep(slide.nodes, id)?.type === 'picture'))

  const resizeGuideKeyRef = useRef('')
  const snapResizeEdges = (
    old: { x: number; y: number; width: number; height: number; rotation: number },
    next: { x: number; y: number; width: number; height: number; rotation: number },
    sized: { w: boolean; h: boolean } | null,
  ) => {
    const out = { ...next }
    const guides: Guide[] = []

    const off = trRef.current?.getParent()?.getAbsoluteTransform().point({ x: 0, y: 0 }) ?? {
      x: 0,
      y: 0,
    }
    if (next.rotation === 0 && !editPoints) {
      const thr = 3 / Math.max(zoom, 0.1)
      const targets = snapTargets(selectedIds)
      const nearest = (val: number, axis: 'v' | 'h') => {
        let best: number | null = null
        for (const t of targets)
          for (const v of t[axis])
            if (
              Math.abs(v - val) <= thr &&
              (best == null || Math.abs(v - val) < Math.abs(best - val))
            )
              best = v
        return best
      }
      const eps = 1e-6
      const leftMoved = Math.abs(next.x - old.x) > eps
      const rightMoved = Math.abs(next.x + next.width - (old.x + old.width)) > eps
      const topMoved = Math.abs(next.y - old.y) > eps
      const bottomMoved = Math.abs(next.y + next.height - (old.y + old.height)) > eps
      if (!sized?.w && leftMoved !== rightMoved) {
        const edge = (leftMoved ? next.x : next.x + next.width) - off.x
        const v = nearest(edge, 'v')
        if (v != null) {
          if (leftMoved) {
            out.width = next.x + next.width - (v + off.x)
            out.x = v + off.x
          } else out.width = v + off.x - next.x
          guides.push({ axis: 'v', pos: v })
        }
      }
      if (!sized?.h && topMoved !== bottomMoved) {
        const edge = (topMoved ? next.y : next.y + next.height) - off.y
        const h = nearest(edge, 'h')
        if (h != null) {
          if (topMoved) {
            out.height = next.y + next.height - (h + off.y)
            out.y = h + off.y
          } else out.height = h + off.y - next.y
          guides.push({ axis: 'h', pos: h })
        }
      }
    }
    const key = guides.map((g) => `${g.axis}${g.pos}`).join(',')
    if (key !== resizeGuideKeyRef.current) {
      resizeGuideKeyRef.current = key
      setGuides(guides)
    }
    return out
  }

  const slideKey = slide.partPath ?? '__active_slide__'
  const [streamState, setStreamState] = useState<SlidesStreamPreviewState | null>(() =>
    getSlidesStreamState(),
  )
  useEffect(() => subscribeSlidesStreamState(setStreamState), [])

  const prevSlideNodesRef = useRef<{ partPath: string | undefined; ids: Set<string> }>({
    partPath: slide.partPath,
    ids: new Set(slide.nodes.map((n) => n.id)),
  })
  const entranceNodeIds = new Set<string>()
  const prevWasProgressive = Array.from(prevSlideNodesRef.current.ids).some((id) => id.startsWith('prog-'))
  const nextHasProgressive = slide.nodes.some((n) => n.id.startsWith('prog-'))
  if (prevSlideNodesRef.current.partPath === slide.partPath) {

    const skipBulkCompiledSwap = prevWasProgressive && !nextHasProgressive
    if (!skipBulkCompiledSwap) {
      for (const n of slide.nodes) {
        if (!prevSlideNodesRef.current.ids.has(n.id)) entranceNodeIds.add(n.id)
      }
    }
  } else if ((generationActivity?.active || streamState) && nextHasProgressive) {

    for (const n of slide.nodes) {
      entranceNodeIds.add(n.id)
    }
  }

  const pendingPictureEntranceRef = useRef<Set<string>>(new Set())
  const pictureReady = (n: RenderNode) => {
    const url = n.type === 'picture' ? (n as { dataUrl?: string }).dataUrl : undefined
    return !url || images.has(url)
  }
  for (const n of slide.nodes) {
    if (entranceNodeIds.has(n.id) && !pictureReady(n)) {
      entranceNodeIds.delete(n.id)
      pendingPictureEntranceRef.current.add(n.id)
    }
  }
  for (const id of [...pendingPictureEntranceRef.current]) {
    const n = slide.nodes.find((node) => node.id === id)
    if (!n) pendingPictureEntranceRef.current.delete(id)
    else if (pictureReady(n)) {
      pendingPictureEntranceRef.current.delete(id)
      entranceNodeIds.add(id)
    }
  }

  const entranceTargetsRef = useRef<Map<string, { group: Konva.Group; node: RenderNode }>>(new Map())
  const prevSlideKeyRef = useRef(slideKey)
  const registerEntranceTarget = useCallback((node: RenderNode, group: Konva.Group | null) => {
    if (group) {
      entranceTargetsRef.current.set(node.id, { group, node })
    } else {
      entranceTargetsRef.current.delete(node.id)
    }
  }, [])
  const interruptChoreography = useCallback(() => {
    slideChoreography.cancelChoreographyForSlide(slideKey, true)
  }, [slideKey])

  useLayoutEffect(() => {
    setChoreographyKonvaRuntime({
      Tween: Konva.Tween,
      Blur: Konva.Filters?.Blur,
    })
    if (prevSlideKeyRef.current !== slideKey) {
      slideChoreography.cancelChoreographyForSlide(prevSlideKeyRef.current, true)
      prevSlideKeyRef.current = slideKey
    }
    if (entranceNodeIds.size === 0) return
    const batch: EntranceTargetInput[] = []
    for (const id of entranceNodeIds) {
      const target = entranceTargetsRef.current.get(id)
      if (target) batch.push({ group: target.group, renderNode: target.node })
    }
    if (batch.length > 0) {
      slideChoreography.scheduleEntrance(slideKey, batch, {
        slideSize: { widthPx: slide.widthPx, heightPx: slide.heightPx },
      })
    }

  }, [slide, slideKey, images])

  useEffect(() => {
    if (selectedIds.length > 0) {
      slideChoreography.cancelChoreographyForSlide(slideKey, true)
    }
  }, [selectedIds, slideKey])

  useEffect(() => {
    slideChoreography.cancelChoreographyForSlide(slideKey, true)
  }, [zoom, slideKey])

  useEffect(() => () => slideChoreography.cancelChoreographyForAll(true), [])

  useEffect(() => {
    prevSlideNodesRef.current = {
      partPath: slide.partPath,
      ids: new Set(slide.nodes.map((n) => n.id)),
    }
  }, [slide])

  const isRouteBReveal = Boolean(
    (generationActivity?.active && generationActivity.route === 'image-guided') ||
      streamState?.route === 'image-guided' ||
      streamState?.isImageReveal,
  )
  const showRouteBReveal = Boolean(
    isRouteBReveal && (generationActivity?.active || streamState || nextHasProgressive),
  )
  const showLightSheen = Boolean(
    !showRouteBReveal && (generationActivity?.active || streamState || nextHasProgressive),
  )

  return (
    <>
    <Stage
      ref={stageRef}
      width={slide.widthPx + CANVAS_BLEED * 2}
      height={slide.heightPx + CANVAS_BLEED * 2}
      onWheel={interruptChoreography}
      onTouchStart={interruptChoreography}
      onMouseDown={(e) => {
        interruptChoreography()

        if (drawMode) {
          if (e.evt.button !== 0) return
          const raw = e.target.getStage()?.getPointerPosition()
          if (!raw) return
          const x = raw.x - CANVAS_BLEED
          const y = raw.y - CANVAS_BLEED
          drawRef.current = { x1: x, y1: y, x2: x, y2: y, shift: e.evt.shiftKey }
          return
        }
        suppressClickRef.current = false

        const isBlank =
          e.target === e.target.getStage() ||
          (typeof e.target.name === 'function' && e.target.name() === 'slide-bg')
        const hitId = isBlank ? null : nodeIdFromTarget(e.target)
        const onBackground =
          hitId != null && backgroundIds.has(hitId) && !selectedIds.includes(hitId)
        if (!isBlank && !onBackground) return

        const additive = isToggleModifier(e.evt)
        if (isBlank && !additive) onSelect(null)

        if (e.evt.button !== 0) return
        const raw = e.target.getStage()?.getPointerPosition()
        if (!raw || !onMarqueeSelect) return
        const start = { x: raw.x - CANVAS_BLEED, y: raw.y - CANVAS_BLEED }
        beginMarquee(e.target.getStage()!, start, additive ? selectedIds : null)
      }}
      onMouseMove={(e) => {
        if (drawMode) {
          const d = drawRef.current
          if (!d) return
          const raw = e.target.getStage()?.getPointerPosition()
          if (!raw) return
          d.x2 = raw.x - CANVAS_BLEED
          d.y2 = raw.y - CANVAS_BLEED
          d.shift = e.evt.shiftKey

          if (Math.hypot(d.x2 - d.x1, d.y2 - d.y1) * zoom > 3)
            setDrawPreview(resolveDrawRect(drawMode.kind, d.x1, d.y1, d.x2, d.y2, d.shift))
          return
        }
      }}
      onMouseUp={() => {
        if (drawMode) {
          const d = drawRef.current
          drawRef.current = null
          setDrawPreview(null)
          if (!d || !onDrawCommit) return

          const rect =
            Math.hypot(d.x2 - d.x1, d.y2 - d.y1) * zoom <= 3
              ? { x: d.x1, y: d.y1, ...defaultDrawSize(drawMode.kind), click: true }
              : resolveDrawRect(drawMode.kind, d.x1, d.y1, d.x2, d.y2, d.shift)
          onDrawCommit(rect)
          return
        }
      }}
      onContextMenu={(e) => {
        e.evt.preventDefault()

        let t: Konva.Node | null = e.target
        let sourceId: string | null = null
        while (t && t !== t.getStage()) {
          const id = typeof t.id === 'function' ? t.id() : ''
          if (id && id.startsWith('node_')) {
            sourceId = id.slice('node_'.length)
            break
          }
          t = t.getParent()
        }
        let cell: { row: number; col: number } | undefined
        if (sourceId) {
          const n = slide.nodes.find((x) => x.sourceId === sourceId)
          const raw = e.target.getStage()?.getPointerPosition()

          const pos = raw ? { x: raw.x - CANVAS_BLEED, y: raw.y - CANVAS_BLEED } : null
          if (n && n.type === 'table' && pos) {
            const local = tableLocalPointFromStage(pos, n.box)
            const hit = tableCellAtPoint(n, local)
            if (hit) cell = { row: hit.row, col: hit.col }
          }
        }
        onContextMenu(sourceId, e.evt.clientX, e.evt.clientY, cell)
      }}
      style={{
        position: 'absolute',
        left: -CANVAS_BLEED,
        top: -CANVAS_BLEED,
        cursor: drawMode ? (drawMode.kind === 'textbox' ? 'text' : 'crosshair') : undefined,
      }}
    >
      {/* Draw mode disables node hit-testing: the crosshair gesture must not select/drag elements underneath */}
      <Layer ref={layerRef} x={CANVAS_BLEED} y={CANVAS_BLEED} listening={!drawMode}>
        {/* Slide base: white background + shadow (used to be the Stage's CSS background; the bleed area must show the gray workspace behind).
            Dense slides drop the decorative blur: a canvas shadow re-rasterizes on every full-layer
            redraw and is pure GPU pressure on exactly the pages where the freeze bites. */}
        <Rect
          name="slide-bg"
          x={0}
          y={0}
          width={slide.widthPx}
          height={slide.heightPx}
          fill={CANVAS_COLORS.slidePageFill}
          {...(dense
            ? { stroke: CANVAS_COLORS.slidePageShadow, strokeWidth: 1 }
            : { shadowColor: CANVAS_COLORS.slidePageShadow, shadowBlur: 16, shadowOffsetY: 2 })}
        />
        <Rect
          name="slide-bg"
          x={0}
          y={0}
          width={slide.widthPx}
          height={slide.heightPx}
          {...bgFill(slide, images)}
        />
        {slide.nodes.map((n) => (
          <NodeView
            key={n.id}
            node={n}
            animateEntrance={entranceNodeIds.has(n.id)}
            onEntranceMount={registerEntranceTarget}
            onInterruptChoreography={interruptChoreography}
            onSelect={onSelect}
            onEditText={onEditText}
            onTransform={commitGesture}
            gestureCancelRef={gestureCancelRef}
            onTransformCancel={onTransformCancel}
            onEditTableCell={onEditTableCell}
            onPlayMedia={onPlayMedia}
            onOpenContextTab={onOpenContextTab}
            onDragGuides={(g, sp) => {
              setGuides(g)
              setSpacing(sp ?? [])
            }}
            snapTargets={snapTargets}
            images={images}
            editingText={editingText}
            livePreview={selectedIds.length === 1}
            zoom={zoom}
            multiDrag={selectedIds.length > 1 && selectedIds.includes(n.sourceId)}
            onDuplicateTo={onDuplicateTo ? requestDuplicate : undefined}
            entered={n.sourceId === enteredGroupId}
            onEnterGroup={onEnterGroup}
            selectedIds={selectedIds}
            selBBox={selBBox}
            spacingBoxes={spacingBoxes}
            suppressClickRef={suppressClickRef}
            selStroke={selStroke}
            selHairline={hairline}
          />
        ))}
        {guides.map((g, i) =>
          g.axis === 'v' ? (
            <Line
              key={`v${i}`}
              points={[g.pos, 0, g.pos, slide.heightPx]}
              stroke={CANVAS_COLORS.snapGuide}
              strokeWidth={1}
              dash={[4, 4]}
            />
          ) : (
            <Line
              key={`h${i}`}
              points={[0, g.pos, slide.widthPx, g.pos]}
              stroke={CANVAS_COLORS.snapGuide}
              strokeWidth={1}
              dash={[4, 4]}
            />
          ),
        )}
        {/* Equal-spacing double-headed arrows (axis=x horizontal spacing, axis=y vertical) */}
        {spacing.map((s, i) => (
          <Arrow
            key={`sp${i}`}
            points={s.axis === 'x' ? [s.from, s.at, s.to, s.at] : [s.at, s.from, s.at, s.to]}
            stroke={CANVAS_COLORS.snapGuide}
            fill={CANVAS_COLORS.snapGuide}
            strokeWidth={1 / Math.max(zoom, 0.1)}
            pointerAtBeginning
            pointerAtEnding
            pointerLength={5 / Math.max(zoom, 0.1)}
            pointerWidth={4 / Math.max(zoom, 0.1)}
            listening={false}
          />
        ))}
        {/* Same-size match: matched elements highlighted with a dashed outline */}
        {sizeMatch &&
          [...new Set([...sizeMatch.w, ...sizeMatch.h])].map((id) => {
            const n = slide.nodes.find((x) => x.sourceId === id)
            if (!n) return null
            return (
              <Rect
                key={`sz_${id}`}
                x={n.box.x + n.box.w / 2}
                y={n.box.y + n.box.h / 2}
                offsetX={n.box.w / 2 + 2}
                offsetY={n.box.h / 2 + 2}
                width={n.box.w + 4}
                height={n.box.h + 4}
                rotation={n.box.rotationDeg}
                stroke={CANVAS_COLORS.snapGuide}
                strokeWidth={1 / Math.max(zoom, 0.1)}
                dash={[4, 3]}
                listening={false}
              />
            )
          })}
        {/* Shape-draw preview: live ghost of the actual shape being drawn (PowerPoint drag behavior) */}
        {drawMode &&
          drawPreview &&
          (() => {
            const p = drawPreview

            const sx = p.flipH ? p.x + p.w : p.x
            const sy = p.flipV ? p.y + p.h : p.y
            const ex = p.flipH ? p.x : p.x + p.w
            const ey = p.flipV ? p.y : p.y + p.h
            const lineW = 1.33
            if (isStraightLineKind(drawMode.kind)) {
              return drawMode.kind === 'line' ? (
                <Line
                  points={[sx, sy, ex, ey]}
                  stroke={CANVAS_COLORS.drawLineStroke}
                  strokeWidth={lineW}
                  listening={false}
                />
              ) : (
                <Arrow
                  points={[sx, sy, ex, ey]}
                  stroke={CANVAS_COLORS.drawLineStroke}
                  fill={CANVAS_COLORS.drawLineStroke}
                  strokeWidth={lineW}
                  pointerAtEnding
                  pointerAtBeginning={drawMode.kind === 'lineArrowDouble'}
                  pointerLength={8}
                  pointerWidth={6}
                  listening={false}
                />
              )
            }
            if (isLineDrawKind(drawMode.kind)) {
              const mx = (sx + ex) / 2
              const d =
                drawMode.kind === 'lineBent'
                  ? `M ${sx} ${sy} L ${mx} ${sy} L ${mx} ${ey} L ${ex} ${ey}`
                  : `M ${sx} ${sy} C ${sx + (ex - sx) * 0.6} ${sy} ${sx + (ex - sx) * 0.4} ${ey} ${ex} ${ey}`
              return (
                <Path
                  data={d}
                  stroke={CANVAS_COLORS.drawLineStroke}
                  strokeWidth={lineW}
                  listening={false}
                />
              )
            }
            const d = shapePreviewPath(drawMode.kind, Math.max(p.w, 1), Math.max(p.h, 1))
            if (d)
              return (
                <Path
                  x={p.x}
                  y={p.y}
                  data={d}
                  fill={CANVAS_COLORS.drawShapeFill}
                  stroke={CANVAS_COLORS.drawShapeStroke}
                  strokeWidth={1 / Math.max(zoom, 0.1)}
                  listening={false}
                />
              )

            return (
              <Rect
                x={p.x}
                y={p.y}
                width={p.w}
                height={p.h}
                stroke={CANVAS_COLORS.drawBoxFallbackStroke}
                strokeWidth={1 / Math.max(zoom, 0.1)}
                dash={[4, 4]}
                listening={false}
              />
            )
          })()}
        {(() => {
          if (selectedIds.length !== 1) return null
          const n = slide.nodes.find((x) => x.sourceId === selectedIds[0])
          if (!n || n.type !== 'table' || n.decoration || n.box.rotationDeg) return null
          const tbl = n as TableRenderNode

          const spansX = (b: number) => tbl.cells.some((c) => c.x < b - 0.5 && c.x + c.w > b + 0.5)
          const spansY = (b: number) => tbl.cells.some((c) => c.y < b - 0.5 && c.y + c.h > b + 0.5)

          const tblGridW = tbl.gridX[tbl.gridX.length - 1] ?? n.box.w
          const visX = (i: number) => (tbl.rtl ? tblGridW - tbl.gridX[i]! : tbl.gridX[i]!)
          return [
            ...tbl.gridX.slice(1).flatMap((_, col) =>
              spansX(visX(col + 1))
                ? []
                : [
                    <Rect
                      key={`colgrip_${col}`}
                      x={n.box.x + visX(col + 1) - 3}
                      y={n.box.y}
                      width={6}
                      height={n.box.h}
                      fill="transparent"
                      draggable
                      dragBoundFunc={(pos) => ({ x: pos.x, y: n.box.y + CANVAS_BLEED })}
                      onMouseEnter={(e) => {
                        const st = e.target.getStage()
                        if (st) st.container().style.cursor = 'col-resize'
                      }}
                      onMouseLeave={(e) => {
                        const st = e.target.getStage()
                        if (st) st.container().style.cursor = 'default'
                      }}
                      onDragEnd={(e) => {

                        const newW = Math.max(
                          12,
                          tbl.rtl
                            ? n.box.x + visX(col) - (e.target.x() + 3)
                            : e.target.x() + 3 - (n.box.x + tbl.gridX[col]!),
                        )
                        onTableColResize(n.sourceId, col, newW)
                      }}
                    />,
                  ],
            ),
            ...(onTableRowResize
              ? tbl.gridY.slice(1).flatMap((b, row) =>
                  spansY(b)
                    ? []
                    : [
                        <Rect
                          key={`rowgrip_${row}`}
                          x={n.box.x}
                          y={n.box.y + b - 3}
                          width={n.box.w}
                          height={6}
                          fill="transparent"
                          draggable
                          dragBoundFunc={(pos) => ({ x: n.box.x + CANVAS_BLEED, y: pos.y })}
                          onMouseEnter={(e) => {
                            const st = e.target.getStage()
                            if (st) st.container().style.cursor = 'row-resize'
                          }}
                          onMouseLeave={(e) => {
                            const st = e.target.getStage()
                            if (st) st.container().style.cursor = 'default'
                          }}
                          onDragEnd={(e) => {
                            const newH = Math.max(
                              10,
                              e.target.y() + 3 - (n.box.y + tbl.gridY[row]!),
                            )
                            onTableRowResize(n.sourceId, row, newH)
                          }}
                        />,
                      ],
                )
              : []),
          ]
        })()}
        {/* Connector selection highlight: dashed bounding box (no transform handles) */}
        {selectedIds.flatMap((id) => {
          const n = slide.nodes.find((x) => x.sourceId === id)
          if (!n || !isConnectorNode(n)) return []
          const b = n.box
          return [
            <Rect
              key={`cxn_sel_${id}`}
              x={b.x + b.w / 2}
              y={b.y + b.h / 2}
              offsetX={b.w / 2 + 3}
              offsetY={b.h / 2 + 3}
              width={b.w + 6}
              height={b.h + 6}
              rotation={b.rotationDeg}
              stroke={selStroke}
              strokeWidth={hairline}
              dash={[4, 3]}
              fill="transparent"
              listening={false}
            />,
          ]
        })}
        {/* Connector endpoint handles: drag an end to reposition it; near a shape's side midpoint it snaps and attaches (stCxn/endCxn) */}
        {onEditConnectorEndpoints &&
          selectedIds.length === 1 &&
          (() => {
            const n = slide.nodes.find((x) => x.sourceId === selectedIds[0])
            if (!n || !isConnectorNode(n) || n.decoration || n.box.rotationDeg) return null
            const line = (n as ShapeRenderNode).line
            if (!line || line.points.length < 4) return null
            return (
              <ConnectorEndpointHandles
                node={n as ShapeRenderNode}
                slide={slide}
                zoom={zoom}
                stroke={selStroke}
                hairline={hairline}
                onCommit={onEditConnectorEndpoints}
              />
            )
          })()}
      </Layer>
      {/* Selection chrome on its own layer: counter-scaling it during a zoom gesture then
          only redraws these few nodes — redrawing the content layer per frame is what
          made the gesture stutter. The Transformer tracks nodes across layers fine.
          Mirrors the content layer's draw-mode listening switch so the crosshair
          gesture isn't swallowed by the transformer handles. */}
      <Layer x={CANVAS_BLEED} y={CANVAS_BLEED} listening={!drawMode}>
        <Transformer
          ref={trRef}
          rotateEnabled

          rotationSnaps={ROTATION_SNAPS}
          rotationSnapTolerance={ROTATION_SNAP_TOLERANCE}

          keepRatio={ratioLocked}
          centeredScaling={ctrlHeld && !isMac}
          borderStroke={selStroke}
          anchorStroke={selStroke}
          anchorFill={CANVAS_COLORS.handleFill}

          borderStrokeWidth={hairline}
          anchorStrokeWidth={hairline}
          anchorSize={(8 * chromeScale) / Math.max(zoom, 0.1)}
          rotateAnchorOffset={(50 * chromeScale) / Math.max(zoom, 0.1)}
          anchorStyleFunc={(a) =>
            styleRotaterAnchor(a, (ROTATER_SIZE * chromeScale) / Math.max(zoom, 0.1))
          }
          rotateAnchorCursor={rotateCursor}
          boundBoxFunc={(old, next) => {

            if (
              ratioLocked ||
              next.rotation !== old.rotation ||
              Math.abs(next.width - old.width) + Math.abs(next.height - old.height) < 1e-6
            )
              return next
            if (selectedIds.length !== 1) return snapResizeEdges(old, next, null)

            const sel = slide.nodes.find((n) => n.sourceId === selectedIds[0])
            if (!sel || sel.box.rotationDeg || sel.type === 'picture' || isConnectorNode(sel))
              return snapResizeEdges(old, next, null)
            const thr = 6 / Math.max(zoom, 0.1)
            const cands = slide.nodes.filter((n) => !n.decoration && n.sourceId !== sel.sourceId)
            const nearest = (val: number, dim: 'w' | 'h') => {
              let best: number | null = null
              for (const c of cands) {
                const v = c.box[dim]
                if (
                  Math.abs(v - val) <= thr &&
                  (best == null || Math.abs(v - val) < Math.abs(best - val))
                )
                  best = v
              }
              return best
            }
            const out = { ...next }
            const match = { w: [] as string[], h: [] as string[] }
            const w = nearest(next.width, 'w')
            if (w != null) {

              if (Math.abs(next.x - old.x) > 1e-6) out.x = next.x + next.width - w
              out.width = w
              match.w = cands.filter((c) => Math.abs(c.box.w - w) < 0.5).map((c) => c.sourceId)
            }
            const h = nearest(next.height, 'h')
            if (h != null) {
              if (Math.abs(next.y - old.y) > 1e-6) out.y = next.y + next.height - h
              out.height = h
              match.h = cands.filter((c) => Math.abs(c.box.h - h) < 0.5).map((c) => c.sourceId)
            }
            const key = `${match.w.join(',')}|${match.h.join(',')}`
            if (key !== sizeMatchKeyRef.current) {
              sizeMatchKeyRef.current = key
              setSizeMatch(w != null || h != null ? match : null)
            }
            return snapResizeEdges(old, out, { w: w != null, h: h != null })
          }}
          onTransformEnd={() => {
            sizeMatchKeyRef.current = ''
            setSizeMatch(null)
            resizeGuideKeyRef.current = ''
            setGuides([])
          }}
        />
        {editPoints &&
          onEditPoints &&
          !editingText &&
          (() => {
            const n = slide.nodes.find((x) => x.sourceId === editPoints.sourceId)
            if (!n || (n.type !== 'shape' && n.type !== 'text')) return null
            const id = n.sourceId
            return (
              <EditPointsHandles
                node={n as ShapeRenderNode}
                zoom={zoom}
                chromeScale={chromeScale}
                chrome={selStroke}
                selected={editPoints.vertex}
                onSelectVertex={(v) => onEditPointsVertex?.(v)}
                onChange={(path, preview) => onEditPoints(id, path, preview)}
                onDragging={(dragging) => onEditPointsDragging?.(dragging)}
              />
            )
          })()}
        {onAdjust &&
          !editPoints &&
          selectedIds.length === 1 &&
          !editingText &&
          (() => {

            const n = slide.nodes.find((x) => x.sourceId === selectedIds[0])
            if (!n || (n.type !== 'shape' && n.type !== 'text') || isConnectorNode(n)) return null
            const id = n.sourceId
            return (
              <AdjustHandles
                node={n as ShapeRenderNode}
                zoom={zoom}
                chromeScale={chromeScale}
                onAdjust={(adjust, preview) => onAdjust(id, adjust, preview)}
              />
            )
          })()}
        {marquee && (
          <Rect
            x={Math.min(marquee.x1, marquee.x2)}
            y={Math.min(marquee.y1, marquee.y2)}
            width={Math.abs(marquee.x2 - marquee.x1)}
            height={Math.abs(marquee.y2 - marquee.y1)}
            fill={CANVAS_COLORS.marqueeFill}
            stroke={CANVAS_COLORS.marqueeStroke}
            strokeWidth={1 / Math.max(zoom, 0.1)}
            dash={[4, 4]}
            listening={false}
          />
        )}
      </Layer>
    </Stage>
    {showLightSheen && <div className="slides-canvas-sheen" aria-hidden="true" />}
    {showRouteBReveal && <div className="slides-route-b-reveal" aria-hidden="true" />}
    </>
  )
}

export { computeSnap }

interface AnchorPt {
  targetId: string
  idx: number
  x: number
  y: number
}

function connectorAnchors(slide: RenderSlide, excludeId: string): AnchorPt[] {
  const out: AnchorPt[] = []
  for (const n of slide.nodes) {
    if (n.decoration || n.sourceId === excludeId) continue
    if (n.type === 'placeholder-chip' || isConnectorNode(n)) continue
    const b = n.box
    out.push(
      { targetId: n.sourceId, idx: 0, x: b.x + b.w / 2, y: b.y },
      { targetId: n.sourceId, idx: 1, x: b.x, y: b.y + b.h / 2 },
      { targetId: n.sourceId, idx: 2, x: b.x + b.w / 2, y: b.y + b.h },
      { targetId: n.sourceId, idx: 3, x: b.x + b.w, y: b.y + b.h / 2 },
    )
  }
  return out
}

function ConnectorEndpointHandles({
  node,
  slide,
  zoom,
  stroke,
  hairline,
  onCommit,
}: {
  node: ShapeRenderNode
  slide: RenderSlide
  zoom: number

  stroke: string

  hairline: number
  onCommit: NonNullable<Props['onEditConnectorEndpoints']>
}) {
  const [drag, setDrag] = useState<{
    which: 'start' | 'end'
    x: number
    y: number
    snap: AnchorPt | null
  } | null>(null)
  const z = Math.max(zoom, 0.1)
  const pts = node.line!.points
  const start = { x: node.box.x + pts[0]!, y: node.box.y + pts[1]! }
  const end = { x: node.box.x + pts[pts.length - 2]!, y: node.box.y + pts[pts.length - 1]! }
  const anchors = useMemo(() => connectorAnchors(slide, node.sourceId), [slide, node.sourceId])
  const thr = 8 / z
  const nearestAnchor = (x: number, y: number): AnchorPt | null => {
    let best: AnchorPt | null = null
    let bestD = thr
    for (const a of anchors) {
      const d = Math.hypot(a.x - x, a.y - y)
      if (d <= bestD) {
        bestD = d
        best = a
      }
    }
    return best
  }
  const handle = (which: 'start' | 'end', p: { x: number; y: number }) => (
    <Circle
      key={which}
      x={p.x}
      y={p.y}
      radius={4.5 / z}
      fill={CANVAS_COLORS.handleFill}
      stroke={stroke}
      strokeWidth={1.5 * hairline}
      hitStrokeWidth={12 / z}
      draggable
      onMouseEnter={(e) => setStageCursor(e, 'crosshair')}
      onMouseLeave={(e) => setStageCursor(e, 'default')}
      onDragMove={(e) => {
        const t = e.target
        const snap = nearestAnchor(t.x(), t.y())
        if (snap) t.position({ x: snap.x, y: snap.y })
        setDrag({ which, x: t.x(), y: t.y(), snap })
      }}
      onDragEnd={(e) => {
        const t = e.target
        const x = t.x()
        const y = t.y()
        const snap = nearestAnchor(x, y)

        t.position(p)
        setDrag(null)
        const att = snap ? { targetId: snap.targetId, idx: snap.idx } : null
        onCommit(
          node.sourceId,
          which === 'start'
            ? { x1: x, y1: y, x2: end.x, y2: end.y, start: att }
            : { x1: start.x, y1: start.y, x2: x, y2: y, end: att },
        )
      }}
    />
  )
  const fixed = drag?.which === 'start' ? end : start
  return (
    <>
      {/* While dragging: show all attachable anchor dots, highlight the snapped one, and preview the new run as a dashed line */}
      {drag &&
        anchors.map((a) => {
          const active = drag.snap && a.targetId === drag.snap.targetId && a.idx === drag.snap.idx
          return (
            <Circle
              key={`anchor_${a.targetId}_${a.idx}`}
              x={a.x}
              y={a.y}
              radius={(active ? 4 : 2.5) / z}
              fill={
                active ? CANVAS_COLORS.connectorActiveAnchor : CANVAS_COLORS.connectorIdleAnchor
              }
              listening={false}
            />
          )
        })}
      {drag && (
        <Line
          points={[fixed.x, fixed.y, drag.x, drag.y]}
          stroke={stroke}
          strokeWidth={hairline}
          dash={[4, 3]}
          listening={false}
        />
      )}
      {handle('start', start)}
      {handle('end', end)}
    </>
  )
}

function bgFill(slide: RenderSlide, images: Map<string, HTMLImageElement>) {
  const f = fillToKonva(slide.background, slide.widthPx, slide.heightPx, images)
  return Object.keys(f).length ? f : { fill: '#ffffff' }
}

interface NodeProps {
  node: RenderNode
  onSelect: (id: string | null, additive?: boolean) => void
  onEditText: (id: string, caret?: EditCaret) => void
  onTransform: Props['onTransform']
  onEditTableCell: Props['onEditTableCell']
  onPlayMedia?: Props['onPlayMedia']
  onOpenContextTab?: Props['onOpenContextTab']
  onDragGuides: (g: Guide[], spacing?: SpacingIndicator[]) => void

  gestureCancelRef?: React.MutableRefObject<boolean>
  onTransformCancel?: Props['onTransformCancel']
  snapTargets: (excludeIds: string[]) => SnapTarget[]

  spacingBoxes?: (excludeIds: string[]) => Array<{ x: number; y: number; w: number; h: number }>

  selBBox?: { x: number; y: number; w: number; h: number } | null
  images: Map<string, HTMLImageElement>
  editingText?: Props['editingText']

  livePreview: boolean
  zoom: number

  multiDrag?: boolean

  onDuplicateTo?: (sourceId: string, dxPx: number, dyPx: number) => void

  entered?: boolean
  onEnterGroup?: Props['onEnterGroup']

  insideGroupId?: string

  allowChildTextEdit?: boolean

  selectedIds?: string[]

  suppressClickRef?: React.MutableRefObject<boolean>

  selStroke?: string

  selHairline?: number

  animateEntrance?: boolean

  onEntranceMount?: (node: RenderNode, group: Konva.Group | null) => void

  onInterruptChoreography?: () => void
}

const PREVIEW_THROTTLE_MS = 50

function NodeView({
  node,
  onSelect,
  onEditText,
  onTransform,
  onEditTableCell,
  onPlayMedia,
  onOpenContextTab,
  onDragGuides,
  gestureCancelRef,
  onTransformCancel,
  snapTargets,
  spacingBoxes,
  selBBox,
  images,
  editingText,
  livePreview,
  zoom,
  multiDrag,
  onDuplicateTo,
  entered,
  onEnterGroup,
  insideGroupId,
  allowChildTextEdit,
  selectedIds,
  suppressClickRef,
  selStroke = CANVAS_COLORS.selection.lightBg,
  selHairline,
  animateEntrance,
  onEntranceMount,
  onInterruptChoreography,
}: NodeProps) {
  const { t } = useI18n()

  const hidePhPrompts = useSyncExternalStore(subscribeHidePhPrompts, getHidePhPrompts)
  const { box } = node
  const groupRef = useRef<Konva.Group>(null)

  useLayoutEffect(() => {
    if (!animateEntrance || !onEntranceMount) return
    const g = groupRef.current
    if (!g) return
    onEntranceMount(node, g)
    return () => {
      onEntranceMount(node, null)
    }
  }, [animateEntrance, node, onEntranceMount])

  const boxRef = useRef({ w: box.w, h: box.h })
  const transformingRef = useRef(false)
  const lastPreviewRef = useRef(0)
  const previewSentRef = useRef(false)

  const startBoxRef = useRef(box)

  const gesturePosRef = useRef<{ x: number; y: number } | null>(null)

  const [dupDragging, setDupDragging] = useState(false)
  const dupDraggingRef = useRef(false)
  const setDupDrag = (on: boolean) => {
    if (dupDraggingRef.current === on) return
    dupDraggingRef.current = on
    setDupDragging(on)
  }

  const dupKeyCleanupRef = useRef<(() => void) | null>(null)

  const dragPosRef = useRef<{ x: number; y: number } | null>(null)
  useLayoutEffect(() => {
    const g = groupRef.current
    if (g && dragPosRef.current && g.isDragging()) g.position(dragPosRef.current)
  })
  useEffect(() => () => dupKeyCleanupRef.current?.(), [])

  const suppressNextTweenRef = useRef(false)
  const layoutTweenRef = useRef<Konva.Tween | null>(null)
  const prevBoxRef = useRef({
    id: node.id,
    ...boxPivotProps(box),
    w: box.w,
    h: box.h,
  })
  useLayoutEffect(() => {
    const g = groupRef.current
    const target = { id: node.id, ...boxPivotProps(box), w: box.w, h: box.h }
    const prev = prevBoxRef.current
    prevBoxRef.current = target
    if (!g) return
    if (prev.id !== target.id || suppressNextTweenRef.current || transformingRef.current || dragPosRef.current || g.isDragging()) {
      suppressNextTweenRef.current = false
      return
    }
    if (typeof window !== 'undefined' && window.matchMedia?.('(prefers-reduced-motion: reduce)').matches) {
      return
    }
    const moved =
      Math.abs(prev.x - target.x) > 0.5 ||
      Math.abs(prev.y - target.y) > 0.5 ||
      Math.abs(prev.w - target.w) > 0.5 ||
      Math.abs(prev.h - target.h) > 0.5 ||
      Math.abs(prev.rotation - target.rotation) > 0.2
    if (!moved) return
    const ratioX = prev.w / Math.max(1, target.w)
    const ratioY = prev.h / Math.max(1, target.h)
    if (ratioX < 0.25 || ratioX > 4 || ratioY < 0.25 || ratioY > 4) return
    layoutTweenRef.current?.destroy()
    g.setAttrs({
      x: prev.x,
      y: prev.y,
      rotation: prev.rotation,
      scaleX: target.scaleX * ratioX,
      scaleY: target.scaleY * ratioY,
    })
    const tween = new Konva.Tween({
      node: g,
      x: target.x,
      y: target.y,
      rotation: target.rotation,
      scaleX: target.scaleX,
      scaleY: target.scaleY,
      duration: 0.3,
      easing: Konva.Easings.EaseOut,
    })
    layoutTweenRef.current = tween
    tween.play()
    return () => {
      tween.destroy()
      if (layoutTweenRef.current === tween) layoutTweenRef.current = null
    }
  }, [node.id, box.x, box.y, box.w, box.h, box.rotationDeg, box.flipH, box.flipV])

  useEffect(() => {
    const g = groupRef.current
    if (!g) return
    g.getClientRect = (config?: { skipTransform?: boolean; relativeTo?: Konva.Node }) => {
      const { w, h } = boxRef.current
      const local = { x: 0, y: 0, width: w, height: h }
      if (config?.skipTransform) return local
      const t = g.getAbsoluteTransform(config?.relativeTo)
      const pts = [
        t.point({ x: 0, y: 0 }),
        t.point({ x: w, y: 0 }),
        t.point({ x: w, y: h }),
        t.point({ x: 0, y: h }),
      ]
      const xs = pts.map((p) => p.x)
      const ys = pts.map((p) => p.y)
      const minX = Math.min(...xs)
      const minY = Math.min(...ys)
      return { x: minX, y: minY, width: Math.max(...xs) - minX, height: Math.max(...ys) - minY }
    }
  }, [])

  useLayoutEffect(() => {
    const g = groupRef.current
    const prev = boxRef.current
    if (g && transformingRef.current && (prev.w !== box.w || prev.h !== box.h)) {
      if (box.w > 0) g.scaleX(g.scaleX() * (prev.w / box.w))
      if (box.h > 0) g.scaleY(g.scaleY() * (prev.h / box.h))
      if (gesturePosRef.current) g.position(gesturePosRef.current)
    }
    boxRef.current = { w: box.w, h: box.h }
  })

  if (node.decoration) return <StaticNode node={node} images={images} />

  const selected = !!selectedIds?.includes(node.sourceId)
  const draggable = node.type !== 'placeholder-chip' && (!node.background || selected)

  const common = {
    id: `node_${node.sourceId}`,
    ...boxPivotProps(box),
    draggable,

    dragDistance: 6 / Math.max(zoom, 0.1),

    onMouseMove: (e: Konva.KonvaEventObject<MouseEvent>) =>
      setStageCursor(e, !draggable ? '' : editable && clickOnText() ? 'text' : 'move'),
    onMouseLeave: (e: Konva.KonvaEventObject<MouseEvent>) => setStageCursor(e, ''),
    onClick: (e: Konva.KonvaEventObject<MouseEvent>) => {
      onInterruptChoreography?.()
      if (suppressClickRef?.current) {
        suppressClickRef.current = false
        return
      }

      if (e.evt.button !== 0) return
      const additive = isToggleModifier(e.evt)
      onSelect(node.sourceId, additive)

      if (!additive && editable && clickOnText())
        onEditText(node.sourceId, { x: e.evt.clientX, y: e.evt.clientY })
    },
    onTap: () => {
      onInterruptChoreography?.()
      onSelect(node.sourceId)
    },
    onDragStart: (e: Konva.KonvaEventObject<DragEvent>) => {
      onInterruptChoreography?.()
      dragPosRef.current = null

      setStageCursor(e, 'move')
      if (!(onDuplicateTo && !insideGroupId)) return
      const onKey = (ev: KeyboardEvent) => setDupDrag(isDuplicateDragModifier(ev))
      window.addEventListener('keydown', onKey)
      window.addEventListener('keyup', onKey)
      dupKeyCleanupRef.current = () => {
        window.removeEventListener('keydown', onKey)
        window.removeEventListener('keyup', onKey)
        dupKeyCleanupRef.current = null
      }
    },
    onDragMove: (e: Konva.KonvaEventObject<DragEvent>) => {

      setDupDrag(!!(e.evt && isDuplicateDragModifier(e.evt) && onDuplicateTo && !insideGroupId))
      const t = e.target
      const free = { x: t.x() - box.w / 2, y: t.y() - box.h / 2 }

      const lock = e.evt?.shiftKey ? constrainAxis(free.x - box.x, free.y - box.y) : null
      const raw = lock ? { x: box.x + lock.dx, y: box.y + lock.dy } : free
      if (lock) t.position({ x: raw.x + box.w / 2, y: raw.y + box.h / 2 })
      dragPosRef.current = { x: t.x(), y: t.y() }

      if (insideGroupId) {
        onDragGuides([])
        return
      }

      const thr = 3 / Math.max(zoom, 0.1)

      const bb = multiDrag
        ? selBBox && {
            x: selBBox.x + raw.x - box.x,
            y: selBBox.y + raw.y - box.y,
            w: selBBox.w,
            h: selBBox.h,
          }
        : { ...raw, w: box.w, h: box.h }
      if (!bb) {
        onDragGuides([])
        return
      }
      const exclude = multiDrag ? selectedIds! : [node.sourceId]
      const snap = computeSnap(bb, snapTargets(exclude), thr)

      const snapX = !lock || lock.dx !== 0
      const snapY = !lock || lock.dy !== 0
      let fx = snapX ? snap.x : null
      let fy = snapY ? snap.y : null

      const indicators: SpacingIndicator[] = []
      if (spacingBoxes && ((snapX && fx == null) || (snapY && fy == null))) {
        const sp = computeSpacingSnap(
          { x: fx ?? bb.x, y: fy ?? bb.y, w: bb.w, h: bb.h },
          spacingBoxes(exclude),
          thr,
        )
        if (snapX && fx == null && sp.x != null) {
          fx = sp.x
          indicators.push(...sp.indicators.filter((i) => i.axis === 'x'))
        }
        if (snapY && fy == null && sp.y != null) {
          fy = sp.y
          indicators.push(...sp.indicators.filter((i) => i.axis === 'y'))
        }
      }
      if (fx != null) t.x(raw.x + (fx - bb.x) + box.w / 2)
      if (fy != null) t.y(raw.y + (fy - bb.y) + box.h / 2)
      dragPosRef.current = { x: t.x(), y: t.y() }
      onDragGuides(
        snap.guides.filter((g) => (g.axis === 'v' ? snapX : snapY)),
        indicators,
      )
    },
    onDragEnd: (e: Konva.KonvaEventObject<DragEvent>) => {
      suppressNextTweenRef.current = true
      dupKeyCleanupRef.current?.()
      dragPosRef.current = null
      setDupDrag(false)
      onDragGuides([])
      if (gestureCancelRef?.current) {
        e.target.position({ x: box.x + box.w / 2, y: box.y + box.h / 2 })
        return
      }
      let dropX = e.target.x() - box.w / 2
      let dropY = e.target.y() - box.h / 2

      if (e.evt?.shiftKey) {
        const lock = constrainAxis(dropX - box.x, dropY - box.y)
        dropX = box.x + lock.dx
        dropY = box.y + lock.dy
      }

      if (e.evt && isDuplicateDragModifier(e.evt) && onDuplicateTo && !insideGroupId) {
        e.target.position({ x: box.x + box.w / 2, y: box.y + box.h / 2 })
        onDuplicateTo(node.sourceId, dropX - box.x, dropY - box.y)
        return
      }
      onTransform(
        node.sourceId,
        {
          x: dropX,
          y: dropY,
          w: box.w,
          h: box.h,
          rotationDeg: box.rotationDeg,
        },
        undefined,
        insideGroupId,
      )
    },
    onTransformStart: () => {
      onInterruptChoreography?.()
      suppressNextTweenRef.current = true
      transformingRef.current = true
      lastPreviewRef.current = 0
      previewSentRef.current = false
      startBoxRef.current = box
      gesturePosRef.current = null
    },
    onTransform: (e: Konva.KonvaEventObject<Event>) => {

      gesturePosRef.current = { x: e.target.x(), y: e.target.y() }

      if (!livePreview || box.flipH || box.flipV) return
      const t = e.target
      const sx = Math.abs(t.scaleX())
      const sy = Math.abs(t.scaleY())
      if (Math.abs(sx - 1) < 1e-3 && Math.abs(sy - 1) < 1e-3) return
      const now = performance.now()
      if (now - lastPreviewRef.current < PREVIEW_THROTTLE_MS) return
      lastPreviewRef.current = now
      previewSentRef.current = true
      onTransform(
        node.sourceId,
        {
          x: box.x,
          y: box.y,
          w: boxRef.current.w * sx,
          h: boxRef.current.h * sy,
          rotationDeg: box.rotationDeg,
        },
        true,
      )
    },
    onTransformEnd: (e: Konva.KonvaEventObject<Event>) => {
      suppressNextTweenRef.current = true
      transformingRef.current = false
      gesturePosRef.current = null
      const t = e.target
      if (gestureCancelRef?.current) {

        const start = startBoxRef.current
        if (previewSentRef.current) onTransformCancel?.(node.sourceId, start, insideGroupId)
        previewSentRef.current = false
        t.setAttrs({ ...boxPivotProps(start), scaleX: 1, scaleY: 1 })
        t.getLayer()?.batchDraw()
        return
      }
      const sx = Math.abs(t.scaleX())
      const sy = Math.abs(t.scaleY())
      onTransform(
        node.sourceId,
        {

          x: t.x() - (box.w * sx) / 2,
          y: t.y() - (box.h * sy) / 2,
          w: box.w * sx,
          h: box.h * sy,
          rotationDeg: t.rotation(),
        },
        undefined,
        insideGroupId,
      )
      t.scaleX(t.scaleX() < 0 ? -1 : 1)
      t.scaleY(t.scaleY() < 0 ? -1 : 1)
    },
  }

  if (node.type === 'group' && entered) {
    const g = node as GroupRenderNode

    const plain = !box.rotationDeg && !box.flipH && !box.flipV
    return (
      <Group id={`node_${node.sourceId}`} {...boxPivotProps(box)}>
        {/* In-group boundary indicator (dashed frame while editing a group) */}
        <Rect
          width={box.w}
          height={box.h}
          stroke={CANVAS_COLORS.groupDashStroke}
          strokeWidth={1 / Math.max(zoom, 0.1)}
          dash={[3, 3]}
          listening={false}
        />
        <Group>
          {g.children.map((c) => (
            <NodeView
              key={c.id}
              node={c}
              onSelect={onSelect}
              onEditText={onEditText}
              onTransform={onTransform}
              onEditTableCell={onEditTableCell}
              onPlayMedia={onPlayMedia}
              onOpenContextTab={onOpenContextTab}
              onDragGuides={onDragGuides}
              gestureCancelRef={gestureCancelRef}
              onTransformCancel={onTransformCancel}
              snapTargets={snapTargets}
              images={images}
              editingText={editingText}
              livePreview={false}
              zoom={zoom}
              multiDrag={(selectedIds?.length ?? 0) > 1 && !!selectedIds?.includes(c.sourceId)}
              selectedIds={selectedIds}
              insideGroupId={node.sourceId}
              allowChildTextEdit={plain}
              suppressClickRef={suppressClickRef}
              selStroke={selStroke}
              selHairline={selHairline}
            />
          ))}
        </Group>
      </Group>
    )
  }

  const editable = isEditableText(node) && (!insideGroupId || !!allowChildTextEdit)
  const clickOnText = (): boolean => {
    const g = groupRef.current
    const pos = g?.getStage()?.getPointerPosition()
    if (!g || !pos) return false
    const local = g.getAbsoluteTransform().copy().invert().point(pos)

    const p = { x: box.flipH ? box.w - local.x : local.x, y: box.flipV ? box.h - local.y : local.y }
    const z = Math.max(zoom, 0.1)
    return textHitAtPoint(node as ShapeRenderNode, box, p, 4 / z, EDGE_GRIP_PX / z)
  }

  const onGroupDblClick = (e: Konva.KonvaEventObject<Event>) => {
    if (!onEnterGroup) return
    const g = node as GroupRenderNode
    const p = e.target.getStage()?.getPointerPosition()
    let childId: string | null = null
    if (p && groupRef.current) {

      const local = groupRef.current.getAbsoluteTransform().copy().invert().point(p)
      const lx = local.x
      const ly = local.y
      const hit = [...g.children]
        .reverse()
        .find(
          (c) =>
            lx >= c.box.x && lx <= c.box.x + c.box.w && ly >= c.box.y && ly <= c.box.y + c.box.h,
        )
      childId = hit?.sourceId ?? null
    }
    onEnterGroup(node.sourceId, childId)
  }

  const tableCellHit = (e: Konva.KonvaEventObject<Event>) => {
    if (node.type !== 'table') return null
    const pos = e.target.getStage()?.getPointerPosition()
    return pos ? tableCellAtPoint(node, tableLocalPointFromStage(pos, box, CANVAS_BLEED)) : null
  }

  const onNodeDblClick = (e: Konva.KonvaEventObject<Event>, caret?: EditCaret) => {
    const cell = tableCellHit(e)
    const action = dblClickActionFor(node, {
      editable,
      insideGroup: !!insideGroupId,
      canEnterGroup: !!onEnterGroup,
      canPlayMedia: !!onPlayMedia,
      hitCell: !!cell,
    })
    if (!action) return
    if (action.kind === 'editText') onEditText(node.sourceId, caret)
    else if (action.kind === 'enterGroup') onGroupDblClick(e)
    else if (action.kind === 'editCell') onEditTableCell(node.sourceId, cell!.row, cell!.col)
    else if (action.kind === 'playMedia') onPlayMedia!(node.sourceId)
    else onOpenContextTab?.(action.tab)
  }

  const phPrompt = (() => {
    if (hidePhPrompts) return null
    if (node.type !== 'shape' && node.type !== 'text') return null
    const sh = node as ShapeRenderNode
    if (!isPromptPlaceholder(sh)) return null
    if (editingText && editingText.sourceId === node.sourceId) return null
    const kind = sh.placeholder
    return t(
      kind === 'subTitle'
        ? 'appPhPromptSubtitle'
        : kind === 'body'
          ? 'appPhPromptBody'
          : 'appPhPromptTitle',
    )
  })()
  return (
    <>
      {/* Duplicate drag: the original stays rendered at the source position while the dragged ghost travels */}
      {dupDragging && <StaticNode key="ghost-src" node={node} images={images} />}
      <Group
        key="node"
        ref={groupRef}
        opacity={dupDragging ? 0.5 : 1}
        {...common}
        onDblClick={(e: Konva.KonvaEventObject<MouseEvent>) =>
          onNodeDblClick(e, { x: e.evt.clientX, y: e.evt.clientY, select: 'word' })
        }
        onDblTap={onNodeDblClick}
      >
        {/* The selection frame is grabbable a few screen px around the box: half of the hairline border
            lies outside the shape, so a pointer on it would otherwise miss and fall back to the arrow */}
        {selected && draggable && !isConnectorNode(node) && (
          <Rect
            width={box.w}
            height={box.h}
            stroke="transparent"
            strokeWidth={0}
            hitStrokeWidth={(2 * EDGE_GRIP_PX) / Math.max(zoom, 0.1)}
          />
        )}
        {/* group children don't take hits (listening=false); add a transparent hit area so the whole group can be selected/dragged */}
        {node.type === 'group' && <Rect width={box.w} height={box.h} fill="transparent" />}
        <NodeBody
          node={node}
          images={images}
          hideText={!!editingText && editingText.sourceId === node.sourceId && !editingText.cell}
          hideCellText={
            editingText && editingText.sourceId === node.sourceId ? editingText.cell : undefined
          }
        />
        {/* Multi-select: PowerPoint-style per-element border so every selected element is visibly selected
          (the shared Transformer only draws one combined box). Lives inside the node group so it follows drags/transforms. */}
        {multiDrag && !isConnectorNode(node) && (
          <Rect
            width={box.w}
            height={box.h}
            stroke={selStroke}
            strokeWidth={selHairline ?? chromeHairline(zoom)}
            strokeScaleEnabled={false}
            listening={false}
          />
        )}
        {/* Duplicate-drag ghost: dashed frame marks the travelling copy */}
        {dupDragging && (
          <Rect
            width={box.w}
            height={box.h}
            stroke={selStroke}
            strokeWidth={selHairline ?? chromeHairline(zoom)}
            strokeScaleEnabled={false}
            dash={[4, 4]}
            listening={false}
          />
        )}
        {phPrompt &&
          (() => {
            const sh = node as ShapeRenderNode
            const ins = sh.text?.insets ?? { l: 8, t: 4, r: 8, b: 4 }
            return (
              <Text
                text={phPrompt}
                x={ins.l}
                y={ins.t}
                width={Math.max(box.w - ins.l - ins.r, 20)}
                height={Math.max(box.h - ins.t - ins.b, 16)}
                align={sh.placeholder === 'body' ? 'left' : 'center'}
                verticalAlign={sh.text?.anchor ?? (sh.placeholder === 'body' ? 'top' : 'middle')}
                fontSize={Math.min(28, Math.max(14, box.h * 0.22))}
                fill={CANVAS_COLORS.placeholderHint}
              />
            )
          })()}
      </Group>
    </>
  )
}

export type { ShapeRenderNode }
