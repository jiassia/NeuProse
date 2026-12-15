import type { RenderNode, RenderSlide } from '@neuprose/pptx-render'
import { renderSlidesToImageBase64 } from './export-render'
import { collectSlideImageUrls, setImageSource } from './image-loader'
import { redactionCount } from './ai/redact-view'

export interface AnnotatedCaptureElement {

  index: number

  tag: string

  id: string

  sourceId: string

  type: RenderNode['type']

  groupId?: string

  boxPx: { x: number; y: number; w: number; h: number }

  boxPt: { x: number; y: number; w: number; h: number }

  rotationDeg: number

  textSummary?: string
}

export interface AnnotatedCaptureOptions {

  showGrid?: boolean

  showBoxes?: boolean

  includeDecorations?: boolean

  pixelRatio?: number
}

export interface AnnotatedCaptureOutput {
  pngBase64: string
  widthPx: number
  heightPx: number
  canvasPt: { width: number; height: number }
  annotations: AnnotatedCaptureElement[]
}

const TYPE_COLORS: Record<RenderNode['type'], { stroke: string; fill: string; badge: string }> = {
  shape: { stroke: '#2563EB', fill: 'rgba(37, 99, 235, 0.08)', badge: '#1D4ED8' },
  text: { stroke: '#059669', fill: 'rgba(5, 150, 105, 0.08)', badge: '#047857' },
  picture: { stroke: '#EA580C', fill: 'rgba(234, 88, 12, 0.08)', badge: '#C2410C' },
  table: { stroke: '#7C3AED', fill: 'rgba(124, 58, 237, 0.08)', badge: '#6D28D9' },
  chart: { stroke: '#9333EA', fill: 'rgba(147, 51, 234, 0.08)', badge: '#7E22CE' },
  group: { stroke: '#0891B2', fill: 'rgba(8, 145, 178, 0.06)', badge: '#0E7490' },
  'placeholder-chip': { stroke: '#64748B', fill: 'rgba(100, 116, 139, 0.08)', badge: '#475569' },
}

function extractNodeTextSummary(node: RenderNode): string | undefined {
  if (node.type === 'shape' || node.type === 'text') {
    const raw = (node.text?.lines ?? [])
      .map((line) => line.runs.map((run) => run.text).join(''))
      .join(' ')
      .replace(/\s+/g, ' ')
      .trim()
    return raw ? (raw.length > 80 ? `${raw.slice(0, 77)}...` : raw) : undefined
  }
  if (node.type === 'table') {
    const raw = node.cells
      .map((cell) =>
        (cell.text?.lines ?? [])
          .map((line) => line.runs.map((run) => run.text).join(''))
          .join(' '),
      )
      .join(' | ')
      .replace(/\s+/g, ' ')
      .trim()
    return raw ? (raw.length > 80 ? `${raw.slice(0, 77)}...` : raw) : undefined
  }
  if (node.type === 'chart' && node.styleInfo?.title) {
    return node.styleInfo.title.slice(0, 80)
  }
  return undefined
}

async function ensureSlideImagesLoaded(
  slide: RenderSlide,
  existing: Map<string, HTMLImageElement>,
): Promise<Map<string, HTMLImageElement>> {
  const merged = new Map(existing)
  const urls = [...collectSlideImageUrls([slide])].filter((url) => {
    const cached = merged.get(url)
    return !cached || !cached.complete || cached.naturalWidth <= 0
  })
  if (urls.length === 0) return merged

  await Promise.all(
    urls.map(
      (url) =>
        new Promise<void>((resolve) => {
          const img = new Image()
          const timer = window.setTimeout(() => resolve(), 8000)
          img.onload = () => {
            window.clearTimeout(timer)
            if (img.naturalWidth > 0) merged.set(url, img)
            resolve()
          }
          img.onerror = () => {
            window.clearTimeout(timer)
            resolve()
          }
          setImageSource(img, url)
        }),
    ),
  )
  return merged
}

export function collectAnnotatedItems(
  slide: RenderSlide,
  includeDecorations: boolean,
): Array<{ node: RenderNode; groupId?: string }> {
  const items: Array<{ node: RenderNode; groupId?: string }> = []
  const visit = (nodes: readonly RenderNode[], parentGroupId?: string) => {
    for (const node of nodes) {
      if (!includeDecorations && node.decoration) continue
      if (node.background) continue
      if (node.box.w < 2 || node.box.h < 2) continue
      if (node.type === 'group') {
        items.push({ node, ...(parentGroupId ? { groupId: parentGroupId } : {}) })
        visit(node.children, node.durableId ?? node.sourceId)
      } else {
        items.push({ node, ...(parentGroupId ? { groupId: parentGroupId } : {}) })
      }
    }
  }
  visit(slide.nodes)
  return items
}

function drawCoordinateGrid(
  ctx: CanvasRenderingContext2D,
  widthPx: number,
  heightPx: number,
  canvasPt: { width: number; height: number },
): void {
  const stepPt = canvasPt.width > 900 ? 120 : 100
  const pxPerPtX = widthPx / Math.max(1, canvasPt.width)
  const pxPerPtY = heightPx / Math.max(1, canvasPt.height)

  ctx.save()
  ctx.font = '600 11px -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif'
  ctx.textBaseline = 'top'

  for (let pt = stepPt; pt < canvasPt.width; pt += stepPt) {
    const x = Math.round(pt * pxPerPtX)
    ctx.strokeStyle = 'rgba(15, 23, 42, 0.14)'
    ctx.lineWidth = 1
    ctx.setLineDash([4, 4])
    ctx.beginPath()
    ctx.moveTo(x, 0)
    ctx.lineTo(x, heightPx)
    ctx.stroke()

    ctx.setLineDash([])
    const label = `${pt}`
    const tw = ctx.measureText(label).width
    ctx.fillStyle = 'rgba(15, 23, 42, 0.72)'
    ctx.fillRect(x - tw / 2 - 4, 2, tw + 8, 16)
    ctx.fillStyle = '#FFFFFF'
    ctx.fillText(label, x - tw / 2, 4)
  }

  for (let pt = stepPt; pt < canvasPt.height; pt += stepPt) {
    const y = Math.round(pt * pxPerPtY)
    ctx.strokeStyle = 'rgba(15, 23, 42, 0.14)'
    ctx.lineWidth = 1
    ctx.setLineDash([4, 4])
    ctx.beginPath()
    ctx.moveTo(0, y)
    ctx.lineTo(widthPx, y)
    ctx.stroke()

    ctx.setLineDash([])
    const label = `${pt}`
    const tw = ctx.measureText(label).width
    ctx.fillStyle = 'rgba(15, 23, 42, 0.72)'
    ctx.fillRect(2, y - 8, tw + 8, 16)
    ctx.fillStyle = '#FFFFFF'
    ctx.fillText(label, 6, y - 6)
  }
  ctx.restore()
}

function hasAnyRedaction(slide: RenderSlide): boolean {
  if (redactionCount(slide) > 0) return true
  const walk = (nodes: readonly RenderNode[]): boolean =>
    nodes.some((n) => Boolean(n.redact) || (n.type === 'group' && walk(n.children)))
  return walk(slide.nodes)
}

export async function captureAnnotatedSlidePng(
  slide: RenderSlide,
  existingImages: Map<string, HTMLImageElement>,
  options: AnnotatedCaptureOptions = {},
): Promise<AnnotatedCaptureOutput> {
  if (hasAnyRedaction(slide)) {
    throw new Error('CAPABILITY_DENIED: 当前幻灯片包含受保护隐藏内容，禁止生成页面截图')
  }

  const showGrid = options.showGrid !== false
  const showBoxes = options.showBoxes !== false
  const includeDecorations = options.includeDecorations === true
  const pixelRatio = Math.max(1, Math.min(2, options.pixelRatio ?? 1.5))

  const mergedImages = await ensureSlideImagesLoaded(slide, existingImages)
  const [rawPngBase64] = await renderSlidesToImageBase64([slide], mergedImages, {
    format: 'png',
    pixelRatio,
  })
  if (!rawPngBase64) throw new Error('幻灯片离屏渲染未能输出图像')

  const baseImg = await new Promise<HTMLImageElement>((resolve, reject) => {
    const img = new Image()
    img.onload = () => resolve(img)
    img.onerror = () => reject(new Error('无法解码幻灯片渲染图像'))
    img.src = `data:image/png;base64,${rawPngBase64}`
  })

  const widthPx = baseImg.naturalWidth || Math.round(slide.widthPx * pixelRatio)
  const heightPx = baseImg.naturalHeight || Math.round(slide.heightPx * pixelRatio)
  const scaleFactor = slide.scale > 0 ? slide.scale : 1
  const canvasPt = {
    width: Math.round(((slide.widthPx / scaleFactor) * 72) / 96),
    height: Math.round(((slide.heightPx / scaleFactor) * 72) / 96),
  }

  const canvas = document.createElement('canvas')
  canvas.width = widthPx
  canvas.height = heightPx
  const ctx = canvas.getContext('2d')
  if (!ctx) throw new Error('无法创建 2D 标注画布上下文')

  ctx.drawImage(baseImg, 0, 0, widthPx, heightPx)

  if (showGrid) {
    drawCoordinateGrid(ctx, widthPx, heightPx, canvasPt)
  }

  const rawItems = collectAnnotatedItems(slide, includeDecorations)
  const drawScaleX = widthPx / Math.max(1, slide.widthPx)
  const drawScaleY = heightPx / Math.max(1, slide.heightPx)
  const pxToPt = (px: number) => Math.round((((px / scaleFactor) * 72) / 96) * 10) / 10

  const placedBadges: Array<{ x: number; y: number; w: number; h: number }> = []
  const annotations: AnnotatedCaptureElement[] = []

  ctx.save()
  ctx.font = '700 13px -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif'
  ctx.textBaseline = 'middle'

  rawItems.forEach(({ node, groupId }, idx) => {
    const index = idx + 1
    const tag = `#${index}`
    const palette = TYPE_COLORS[node.type] ?? TYPE_COLORS.shape
    const bx = node.box.x * drawScaleX
    const by = node.box.y * drawScaleY
    const bw = node.box.w * drawScaleX
    const bh = node.box.h * drawScaleY

    const textSummary = extractNodeTextSummary(node)
    annotations.push({
      index,
      tag,
      id: node.durableId ?? node.sourceId,
      sourceId: node.sourceId,
      type: node.type,
      ...(groupId ? { groupId } : {}),
      boxPx: {
        x: Math.round(node.box.x),
        y: Math.round(node.box.y),
        w: Math.round(node.box.w),
        h: Math.round(node.box.h),
      },
      boxPt: {
        x: pxToPt(node.box.x),
        y: pxToPt(node.box.y),
        w: pxToPt(node.box.w),
        h: pxToPt(node.box.h),
      },
      rotationDeg: Math.round((node.box.rotationDeg ?? 0) * 10) / 10,
      ...(textSummary ? { textSummary } : {}),
    })

    if (!showBoxes) return

    ctx.save()
    ctx.strokeStyle = palette.stroke
    ctx.fillStyle = palette.fill
    ctx.lineWidth = node.type === 'group' ? 1.5 : 2
    if (node.type === 'group') ctx.setLineDash([6, 4])
    ctx.fillRect(bx, by, bw, bh)
    ctx.strokeRect(bx, by, bw, bh)
    ctx.restore()

    const labelText = tag
    const textW = ctx.measureText(labelText).width
    const badgeW = Math.max(26, Math.ceil(textW + 12))
    const badgeH = 20
    const badgeX = Math.max(2, Math.min(widthPx - badgeW - 2, Math.round(bx)))
    let badgeY = Math.max(2, Math.min(heightPx - badgeH - 2, Math.round(by)))

    for (let step = 0; step < 8; step++) {
      const collides = placedBadges.some(
        (b) =>
          badgeX < b.x + b.w + 2 &&
          badgeX + badgeW + 2 > b.x &&
          badgeY < b.y + b.h + 2 &&
          badgeY + badgeH + 2 > b.y,
      )
      if (!collides) break
      badgeY = Math.min(heightPx - badgeH - 2, badgeY + badgeH + 3)
    }
    placedBadges.push({ x: badgeX, y: badgeY, w: badgeW, h: badgeH })

    ctx.save()
    ctx.fillStyle = palette.badge
    ctx.beginPath()
    ctx.roundRect(badgeX, badgeY, badgeW, badgeH, 5)
    ctx.fill()
    ctx.strokeStyle = '#FFFFFF'
    ctx.lineWidth = 1.5
    ctx.stroke()

    ctx.fillStyle = '#FFFFFF'
    ctx.fillText(labelText, badgeX + 6, badgeY + badgeH / 2 + 0.5)
    ctx.restore()
  })

  ctx.restore()

  const dataUrl = canvas.toDataURL('image/png')
  const pngBase64 = dataUrl.replace(/^data:image\/png;base64,/, '')
  return { pngBase64, widthPx, heightPx, canvasPt, annotations }
}
