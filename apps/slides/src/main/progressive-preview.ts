import { readFile } from 'node:fs/promises'
import { extname } from 'node:path'
import type {
  GlyphRun,
  PictureRenderNode,
  PlacedBox,
  RenderFill,
  RenderNode,
  RenderSlide,
  RenderTextLayout,
  ShapeRenderNode,
  TextLine,
} from '@neuprose/pptx-render'
import { EMU_PER_PX_96 } from '@neuprose/pptx-render'
import {
  broadcastProgressiveSlidesPreview,
  buildAllRenderSlides,
  openAndBuildProgressiveSlides,
  type Session,
} from './session-state'

interface ProgressiveDeckState {
  pageOrder: string[]
  slidesByPageId: Map<string, RenderSlide>
  baseSlides: RenderSlide[]
  size: { cx: number; cy: number }
}

const progressiveDecks = new Map<string, ProgressiveDeckState>()

function ensureProgressiveState(
  runId: string,
  pageOrder: readonly string[],
  session: Session,
): ProgressiveDeckState {
  let state = progressiveDecks.get(runId)
  if (!state) {
    state = {
      pageOrder: [...pageOrder],
      slidesByPageId: new Map(),
      baseSlides: buildAllRenderSlides(session.opened, session.fitWidthPx),
      size: { cx: session.opened.deck.size.cx, cy: session.opened.deck.size.cy },
    }
    progressiveDecks.set(runId, state)
  } else if (pageOrder.length > 0 && state.pageOrder.join('\0') !== pageOrder.join('\0')) {
    state.pageOrder = [...pageOrder]
  }
  return state
}

function mergeProgressiveSlides(state: ProgressiveDeckState): RenderSlide[] {
  const count = Math.max(state.pageOrder.length, state.baseSlides.length)
  const out: RenderSlide[] = []
  for (let i = 0; i < count; i += 1) {
    const pageId = state.pageOrder[i]
    const projected = pageId ? state.slidesByPageId.get(pageId) : undefined
    const fallback = state.baseSlides[i]
    const stablePartPath = fallback?.partPath ?? `ppt/slides/slide${i + 1}.xml`
    if (projected) {
      out.push(
        projected.partPath === stablePartPath ? projected : { ...projected, partPath: stablePartPath },
      )
    } else if (fallback) {
      out.push(fallback)
    }
  }
  return out
}

function normalizeColorHex(raw: unknown, fallback = '#1F2937'): string {
  if (typeof raw !== 'string') return fallback
  const trimmed = raw.trim()
  if (!trimmed) return fallback
  if (trimmed.startsWith('#')) {
    if (/^#[0-9a-fA-F]{6}([0-9a-fA-F]{2})?$/.test(trimmed)) return trimmed
    if (/^#[0-9a-fA-F]{3}$/.test(trimmed)) {
      const r = trimmed[1]!, g = trimmed[2]!, b = trimmed[3]!
      return `#${r}${r}${g}${g}${b}${b}`
    }
    return fallback
  }
  if (/^[0-9a-fA-F]{6}$/.test(trimmed)) return `#${trimmed}`
  return fallback
}

function makeBox(x: number, y: number, w: number, h: number): PlacedBox {
  const safeW = Math.max(1, w)
  const safeH = Math.max(1, h)
  return {
    x,
    y,
    w: safeW,
    h: safeH,
    rotationDeg: 0,
    flipH: false,
    flipV: false,
    centerX: x + safeW / 2,
    centerY: y + safeH / 2,
  }
}

function parseColorFill(raw: unknown): RenderFill {
  if (!raw) return { kind: 'none' }
  if (typeof raw === 'string') return { kind: 'solid', color: normalizeColorHex(raw) }
  if (typeof raw === 'object') {
    const obj = raw as Record<string, unknown>
    if (typeof obj.color === 'string') return { kind: 'solid', color: normalizeColorHex(obj.color) }
  }
  return { kind: 'none' }
}

function guessMime(path: string): string {
  const ext = extname(path).toLowerCase()
  if (ext === '.jpg' || ext === '.jpeg') return 'image/jpeg'
  if (ext === '.webp') return 'image/webp'
  if (ext === '.gif') return 'image/gif'
  if (ext === '.svg') return 'image/svg+xml'
  return 'image/png'
}

export async function projectImage2PptStagedParts(input: {
  runId: string
  pageId: string
  pageOrder: readonly string[]
  parts: readonly { partId: string; role: string; payload: Record<string, unknown> }[]
  assets: ReadonlyMap<string, { path: string }>
  canvasPx: { width: number; height: number }
  session: Session
}): Promise<void> {
  const { runId, pageId, pageOrder, parts, assets, canvasPx, session } = input
  const state = ensureProgressiveState(runId, pageOrder, session)
  const deckWpx = state.size.cx / EMU_PER_PX_96
  const deckHpx = state.size.cy / EMU_PER_PX_96
  const scale = session.fitWidthPx / Math.max(1, deckWpx)
  const targetWidthPx = deckWpx * scale
  const targetHeightPx = deckHpx * scale
  const mapX = targetWidthPx / Math.max(1, canvasPx.width)
  const mapY = targetHeightPx / Math.max(1, canvasPx.height)

  const orderedParts = [...parts].sort((a, b) => {
    const rank: Record<string, number> = { geometry: 0, assets: 1, typography: 2, region: 3 }
    return (rank[a.role] ?? 9) - (rank[b.role] ?? 9)
  })

  const nodes: RenderNode[] = []
  let backgroundFill: RenderFill = { kind: 'solid', color: '#FFFFFF' }

  for (const part of orderedParts) {
    const p = part.payload
    if (typeof p.background === 'string' && p.background.trim()) {
      backgroundFill = { kind: 'solid', color: normalizeColorHex(p.background, '#FFFFFF') }
    }

    if (Array.isArray(p.shapes)) {
      for (let idx = 0; idx < p.shapes.length; idx += 1) {
        const s = p.shapes[idx]
        if (!s || typeof s !== 'object') continue
        const shape = s as Record<string, unknown>
        if (shape.id === 'background' && shape.fill) {
          backgroundFill = parseColorFill(shape.fill)
          continue
        }
        const rawKind = String(shape.shape_type ?? shape.kind ?? 'rect').toLowerCase()
        if (Array.isArray(shape.points_px) && shape.points_px.length === 4) {
          const pts = shape.points_px as number[]
          const x1 = pts[0]! * mapX
          const y1 = pts[1]! * mapY
          const x2 = pts[2]! * mapX
          const y2 = pts[3]! * mapY
          const minX = Math.min(x1, x2)
          const minY = Math.min(y1, y2)
          const w = Math.max(2, Math.abs(x2 - x1))
          const h = Math.max(2, Math.abs(y2 - y1))
          const id = `prog-${pageId}-${part.partId}-line-${idx}`
          const node: ShapeRenderNode = {
            id,
            sourceId: id,
            type: 'shape',
            box: makeBox(minX, minY, w, h),
            fill: { kind: 'none' },
            line: { points: [x1 - minX, y1 - minY, x2 - minX, y2 - minY] },
            stroke: {
              color: normalizeColorHex(shape.color ?? shape.stroke, '#3B82F6'),
              widthPx: Math.max(1, Number(shape.width_px ?? 2) * scale),
              widthPt: Math.max(0.75, (Math.max(1, Number(shape.width_px ?? 2) * scale) * 72) / 96),
            },
          }
          nodes.push(node)
          continue
        }
        if (!Array.isArray(shape.box_px) || shape.box_px.length !== 4) continue
        const [bx, by, bw, bh] = shape.box_px as number[]
        const x = bx! * mapX
        const y = by! * mapY
        const w = bw! * mapX
        const h = bh! * mapY
        const id = `prog-${pageId}-${part.partId}-shape-${String(shape.id ?? idx)}`
        const strokeColor =
          typeof shape.stroke === 'string'
            ? shape.stroke
            : shape.border && typeof shape.border === 'object' && typeof (shape.border as Record<string, unknown>).color === 'string'
              ? String((shape.border as Record<string, unknown>).color)
              : undefined
        const node: ShapeRenderNode = {
          id,
          sourceId: id,
          type: 'shape',
          presetGeometry: rawKind.includes('ellipse') ? 'ellipse' : rawKind.includes('round') ? 'roundRect' : 'rect',
          ...(rawKind.includes('round')
            ? { cornerRadiusPx: Math.min(w, h) * 0.14 }
            : {}),
          box: makeBox(x, y, w, h),
          fill: parseColorFill(shape.fill ?? '#E8EEF5'),
          ...(strokeColor
            ? { stroke: { color: normalizeColorHex(strokeColor), widthPx: 1, widthPt: 0.75 } }
            : {}),
        }
        nodes.push(node)
      }
    }

    if (Array.isArray(p.images)) {
      for (let idx = 0; idx < p.images.length; idx += 1) {
        const img = p.images[idx]
        if (!img || typeof img !== 'object') continue
        const rec = img as Record<string, unknown>
        if (!Array.isArray(rec.box_px) || rec.box_px.length !== 4) continue
        const [bx, by, bw, bh] = rec.box_px as number[]
        const assetToken = typeof rec.path === 'string' ? rec.path : ''
        const resolved = assets.get(assetToken)
        let dataUrl: string | undefined
        if (resolved?.path) {
          try {
            const buf = await readFile(resolved.path)
            dataUrl = `data:${guessMime(resolved.path)};base64,${buf.toString('base64')}`
          } catch {

          }
        }
        const id = `prog-${pageId}-${part.partId}-img-${String(rec.id ?? idx)}`
        const picNode: PictureRenderNode = {
          id,
          sourceId: id,
          type: 'picture',
          box: makeBox(bx! * mapX, by! * mapY, bw! * mapX, bh! * mapY),
          ...(dataUrl ? { dataUrl } : {}),
        }
        nodes.push(picNode)
      }
    }

    if (Array.isArray(p.text_boxes)) {
      for (let idx = 0; idx < p.text_boxes.length; idx += 1) {
        const tb = p.text_boxes[idx]
        if (!tb || typeof tb !== 'object') continue
        const rec = tb as Record<string, unknown>
        if (!Array.isArray(rec.box_px) || rec.box_px.length !== 4) continue
        const [bx, by, bw, bh] = rec.box_px as number[]
        const x = bx! * mapX
        const y = by! * mapY
        const w = bw! * mapX
        const h = bh! * mapY
        const fontPt = Number(rec.font_size_pt ?? rec.fontSizePt ?? 14)
        const fontSizePx = ((fontPt * 96) / 72) * scale
        const lineHeight = fontSizePx * 1.25
        const color = normalizeColorHex(rec.color, '#111827')
        const rawText =
          typeof rec.text === 'string'
            ? rec.text
            : Array.isArray(rec.runs)
              ? (rec.runs as Array<{ text?: unknown }>).map((r) => String(r?.text ?? '')).join('')
              : ''
        const alignRaw = String(rec.align ?? 'left').toLowerCase()
        const align: TextLine['align'] =
          alignRaw === 'center' || alignRaw === 'right' || alignRaw === 'justify' ? alignRaw : 'left'
        const lines: TextLine[] = rawText
          .split(/\r?\n/)
          .filter((_, lineIdx, arr) => !(lineIdx === arr.length - 1 && arr[lineIdx] === '' && arr.length > 1))
          .map((lineText, lineIdx) => {
            const run: GlyphRun = {
              text: lineText,
              x: 0,
              baselineY: lineIdx * lineHeight + fontSizePx * 0.8,
              fontSizePx,
              fontFamily: 'Microsoft YaHei, Segoe UI, sans-serif',
              color,
              bold: rec.bold === true,
              italic: rec.italic === true,
              underline: false,
              widthPx: Math.max(20, w - 4),
            }
            return {
              runs: [run],
              top: lineIdx * lineHeight,
              height: lineHeight,
              paraStart: true,
              align,
            }
          })
        const layout: RenderTextLayout = {
          lines,
          insets: { l: 2, t: 2, r: 2, b: 2 },
          anchor: 'top',
          fontScale: 1,
          contentHeight: lines.length * lineHeight,
          wrap: true,
        }
        const id = `prog-${pageId}-${part.partId}-text-${String(rec.id ?? idx)}`
        const textNode: ShapeRenderNode = {
          id,
          sourceId: id,
          type: 'text',
          txBox: true,
          box: makeBox(x, y, w, h),
          fill: { kind: 'none' },
          text: layout,
        }
        nodes.push(textNode)
      }
    }
  }

  const pageIndex = Math.max(0, state.pageOrder.indexOf(pageId))
  const baseSlide = state.baseSlides[pageIndex]
  const slide: RenderSlide = {
    widthPx: targetWidthPx,
    heightPx: targetHeightPx,
    scale,
    background: backgroundFill,
    nodes,
    ...(baseSlide?.partPath ? { partPath: baseSlide.partPath } : {}),
  }
  state.slidesByPageId.set(pageId, slide)
  broadcastProgressiveSlidesPreview(session, mergeProgressiveSlides(state), state.size)
}

export async function projectImage2PptBuiltPage(input: {
  runId: string
  pageId: string
  pageOrder: readonly string[]
  pagePptxPath: string
  session: Session
}): Promise<void> {
  const { runId, pageId, pageOrder, pagePptxPath, session } = input
  const state = ensureProgressiveState(runId, pageOrder, session)
  const bytes = new Uint8Array(await readFile(pagePptxPath))
  const built = await openAndBuildProgressiveSlides(bytes, session.fitWidthPx)
  const builtSlide = built.slides[0]
  if (!builtSlide) return
  state.slidesByPageId.set(pageId, builtSlide)
  broadcastProgressiveSlidesPreview(session, mergeProgressiveSlides(state), built.size)
}

export async function projectCompiledArtifactToSession(input: {
  artifactPath: string
  session: Session
}): Promise<void> {
  const bytes = new Uint8Array(await readFile(input.artifactPath))
  const built = await openAndBuildProgressiveSlides(bytes, input.session.fitWidthPx)
  broadcastProgressiveSlidesPreview(input.session, built.slides, built.size)
}

export function clearProgressiveDeck(runId: string): void {
  progressiveDecks.delete(runId)
}
