import type { GroupRenderNode, RenderNode, RenderSlide } from '@neuprose/pptx-render'
import type { ReorderDirection } from '../shared/ipc'
import type { ActionCtx, UngroupedSet } from './action-context'
import { FIT_WIDTH } from './app-constants'
import { inkNodesOf, rasterizeStroke, type InkStroke } from './ink'
import { t } from './i18n/locale'

const GROUPABLE = new Set(['text', 'shape', 'picture'])

export async function groupSelected(ctx: ActionCtx): Promise<void> {
  const { slide, selectedIds, current } = ctx
  if (!slide || selectedIds.length < 2) return
  const nodes = selectedIds
    .map((id) => slide.nodes.find((n) => n.sourceId === id))
    .filter(Boolean) as RenderNode[]
  if (nodes.some((n) => !GROUPABLE.has(n.type))) return
  const result = await window.slidesApi.groupElements({
    slideIndex: current,
    sourceIds: selectedIds,
  })
  if (result) {
    ctx.applySlide(current, result.slide)
    ctx.setSelectedIds([result.groupId])
    ctx.setDirty(true)
    ctx.setStatus(t('appStatusGrouped'))
  }
}

export async function ungroupSelected(ctx: ActionCtx): Promise<void> {
  const { slide, selectedIds, current } = ctx
  if (!slide || selectedIds.length !== 1) return
  const id = selectedIds[0]!
  const node = slide.nodes.find((n) => n.sourceId === id)
  if (!node || node.type !== 'group') return
  const groupNode = node as GroupRenderNode
  const childIds = groupNode.children.map((c) => c.sourceId)
  const updated = await window.slidesApi.ungroupElement({
    slideIndex: current,
    sourceId: id,
  })
  if (updated) {
    ctx.applySlide(current, updated)
    const newIds = childIds.filter((cid) => updated.nodes.some((n) => n.sourceId === cid))
    ctx.setSelectedIds(newIds.length > 0 ? newIds : [])
    const slidePath = updated.partPath
    if (slidePath && newIds.length >= 2) {
      ctx.setUngroupedSets((sets) => [
        ...sets.filter(
          (s) => s.slidePath !== slidePath || !s.sourceIds.some((id) => newIds.includes(id)),
        ),
        { slidePath, sourceIds: newIds },
      ])
    }
    ctx.setDirty(true)
    ctx.setStatus(t('appStatusUngrouped'))
  }
}

export function regroupCandidates(
  sets: UngroupedSet[],
  slide: Pick<RenderSlide, 'partPath' | 'nodes'>,
  selectedIds: string[],
): string[] | null {
  if (!slide.partPath) return null
  const set = sets.find(
    (s) => s.slidePath === slide.partPath && s.sourceIds.some((id) => selectedIds.includes(id)),
  )
  if (!set) return null
  const memberIds = set.sourceIds.filter((id) => {
    const n = slide.nodes.find((nn) => nn.sourceId === id)
    return n && GROUPABLE.has(n.type)
  })
  return memberIds.length >= 2 ? memberIds : null
}

export async function regroupSelected(ctx: ActionCtx): Promise<void> {
  const { slide, selectedIds, current } = ctx
  if (!slide) return
  const memberIds = regroupCandidates(ctx.ungroupedSets, slide, selectedIds)
  if (!memberIds) return
  const result = await window.slidesApi.groupElements({
    slideIndex: current,
    sourceIds: memberIds,
  })
  if (result) {
    ctx.applySlide(current, result.slide)
    ctx.setSelectedIds([result.groupId])

    ctx.setDirty(true)
    ctx.setStatus(t('appStatusGrouped'))
  }
}

export type AlignOp =
  'left' | 'center-h' | 'right' | 'top' | 'center-v' | 'bottom' | 'distribute-h' | 'distribute-v'

export async function alignSelected(ctx: ActionCtx, op: AlignOp): Promise<void> {
  const { slide, selectedIds, current } = ctx
  if (!slide || selectedIds.length === 0) return
  const nodes = selectedIds
    .map((id) => slide.nodes.find((n) => n.sourceId === id))
    .filter(Boolean) as RenderNode[]
  if (nodes.length === 0) return

  const bbox = (rs: Array<{ x: number; y: number; w: number; h: number }>) => {
    let minX = Infinity,
      minY = Infinity,
      maxX = -Infinity,
      maxY = -Infinity
    for (const r of rs) {
      minX = Math.min(minX, r.x)
      minY = Math.min(minY, r.y)
      maxX = Math.max(maxX, r.x + r.w)
      maxY = Math.max(maxY, r.y + r.h)
    }
    return { x: minX, y: minY, w: maxX - minX, h: maxY - minY }
  }

  const rects = nodes.map((n) => ({ x: n.box.x, y: n.box.y, w: n.box.w, h: n.box.h }))

  const container =
    nodes.length === 1 ? { x: 0, y: 0, w: slide.widthPx, h: slide.heightPx } : bbox(rects)

  let newPositions: Array<{ x: number; y: number }>

  if (op === 'distribute-h' || op === 'distribute-v') {
    if (nodes.length < 3) return

    const kind = op === 'distribute-h' ? 'horizontal' : 'vertical'
    if (kind === 'horizontal') {
      const indexed = rects.map((r, i) => ({ r, i })).sort((a, b) => a.r.x - b.r.x)
      const first = indexed[0]!,
        last = indexed[indexed.length - 1]!
      const totalSpan = last.r.x + last.r.w - first.r.x
      const totalWidth = indexed.reduce((s, { r }) => s + r.w, 0)
      const gap = (totalSpan - totalWidth) / (rects.length - 1)
      newPositions = rects.map((r) => ({ x: r.x, y: r.y }))
      let cursor = first.r.x
      for (const { r, i } of indexed) {
        newPositions[i] = { x: cursor, y: rects[i]!.y }
        cursor += r.w + gap
      }
    } else {
      const indexed = rects.map((r, i) => ({ r, i })).sort((a, b) => a.r.y - b.r.y)
      const first = indexed[0]!,
        last = indexed[indexed.length - 1]!
      const totalSpan = last.r.y + last.r.h - first.r.y
      const totalHeight = indexed.reduce((s, { r }) => s + r.h, 0)
      const gap = (totalSpan - totalHeight) / (rects.length - 1)
      newPositions = rects.map((r) => ({ x: r.x, y: r.y }))
      let cursor = first.r.y
      for (const { r, i } of indexed) {
        newPositions[i] = { x: rects[i]!.x, y: cursor }
        cursor += r.h + gap
      }
    }
  } else {

    newPositions = rects.map((r) => {
      let x = r.x,
        y = r.y
      if (op === 'left') x = container.x
      else if (op === 'center-h') x = container.x + (container.w - r.w) / 2
      else if (op === 'right') x = container.x + container.w - r.w
      else if (op === 'top') y = container.y
      else if (op === 'center-v') y = container.y + (container.h - r.h) / 2
      else if (op === 'bottom') y = container.y + container.h - r.h
      return { x, y }
    })
  }

  const items = nodes.map((n, i) => ({
    sourceId: n.sourceId,
    xPx: newPositions[i]!.x,
    yPx: newPositions[i]!.y,
    wPx: n.box.w,
    hPx: n.box.h,
    rotationDeg: n.box.rotationDeg,
  }))

  const updated = await window.slidesApi.batchEditTransform({
    slideIndex: current,
    fitWidthPx: FIT_WIDTH,
    items,
  })
  if (updated) {
    ctx.applySlide(current, updated)
    ctx.setDirty(true)
  }
}

export async function reorderSelected(
  ctx: ActionCtx,
  sourceId: string,
  dir: ReorderDirection,
): Promise<void> {
  const updated = await window.slidesApi.reorderElement({
    slideIndex: ctx.current,
    sourceId,
    dir,
  })
  if (updated) ctx.applySlide(ctx.current, updated)
}

export async function commitInk(ctx: ActionCtx, stroke: InkStroke): Promise<void> {
  if (!ctx.slide) return
  const raster = rasterizeStroke(stroke)
  const r = await window.slidesApi.addInk({
    slideIndex: ctx.current,
    base64: raster.base64,
    xPx: raster.xPx,
    yPx: raster.yPx,
    wPx: raster.wPx,
    hPx: raster.hPx,
    fitWidthPx: FIT_WIDTH,
    payload: raster.payload,
  })
  if (r) ctx.applySlide(ctx.current, r.slide)
}

export async function flipSelected(ctx: ActionCtx, axis: 'h' | 'v'): Promise<void> {
  if (ctx.selectedIds.length === 0) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  const updated = await window.slidesApi.flipElements({
    slideIndex: ctx.current,
    sourceIds: ctx.selectedIds,
    axis,
    ...(groupId ? { groupId } : {}),
  })
  if (updated) {
    ctx.applySlide(ctx.current, updated)
    ctx.setDirty(true)
  }
}

export async function rotateSelected(ctx: ActionCtx, deltaDeg: number): Promise<void> {
  const items: Array<{
    sourceId: string
    box: { x: number; y: number; w: number; h: number; rotationDeg: number }
    groupId?: string
  }> = []
  for (const id of ctx.selectedIds) {
    const found = ctx.findNodeCtx(id)
    if (!found) continue
    const { node, groupId } = found
    const isConnector =
      (node.type === 'shape' || node.type === 'text') && !!(node as { line?: unknown }).line
    if (isConnector) continue
    const b = node.box
    const deg = b.rotationDeg ?? 0

    const vx = (b.flipH ? -1 : 1) * (b.w / 2)
    const vy = (b.flipV ? -1 : 1) * (b.h / 2)
    const orbit = (angleDeg: number) => {
      const t = (angleDeg * Math.PI) / 180
      return { x: vx * Math.cos(t) - vy * Math.sin(t), y: vx * Math.sin(t) + vy * Math.cos(t) }
    }
    const p0 = orbit(deg)
    const p1 = orbit(deg + deltaDeg)
    items.push({
      sourceId: id,
      box: {
        x: b.x + p0.x - p1.x,
        y: b.y + p0.y - p1.y,
        w: b.w,
        h: b.h,
        rotationDeg: (((deg + deltaDeg) % 360) + 360) % 360,
      },
      ...(groupId ? { groupId } : {}),
    })
  }
  if (!items.length) return

  const updated = items.every((it) => !it.groupId)
    ? await window.slidesApi.batchEditTransform({
        slideIndex: ctx.current,
        fitWidthPx: FIT_WIDTH,
        items: items.map((it) => ({
          sourceId: it.sourceId,
          xPx: it.box.x,
          yPx: it.box.y,
          wPx: it.box.w,
          hPx: it.box.h,
          rotationDeg: it.box.rotationDeg,
        })),
      })
    : await window.slidesApi.editTransformMulti({
        slideIndex: ctx.current,
        fitWidthPx: FIT_WIDTH,
        items: items.map((it) => ({
          sourceId: it.sourceId,
          xPx: it.box.x,
          yPx: it.box.y,
          wPx: it.box.w,
          hPx: it.box.h,
          rotationDeg: it.box.rotationDeg,
          ...(it.groupId ? { groupId: it.groupId } : {}),
        })),
      })
  if (updated) {
    ctx.applySlide(ctx.current, updated)
    ctx.setDirty(true)
  }
}

export async function eraseInk(ctx: ActionCtx, sourceIds: string[]): Promise<void> {
  if (!sourceIds.length) return
  const updated = await window.slidesApi.deleteElements({ slideIndex: ctx.current, sourceIds })
  if (updated) ctx.applySlide(ctx.current, updated)
}

export async function clearInk(ctx: ActionCtx): Promise<void> {
  if (!ctx.slide) return
  await eraseInk(
    ctx,
    inkNodesOf(ctx.slide).map((e) => e.node.sourceId),
  )
  ctx.setStatus(t('appStatusInkCleared'))
}
