import type { RenderNode, RenderSlide, ShapeRenderNode } from '@neuprose/pptx-render'
import type { ExportPdfLink, LinkTargetOp } from '../shared/ipc'
import { safeExternalUrl } from '@neuprose/electron-utils/safe-external-url'
import { DECK_LINK_PROTOCOLS } from '../shared/run-link'

interface TargetRect {
  x: number
  y: number
  w: number
  h: number
  target: LinkTargetOp
}

interface Bounds {
  x: number
  y: number
  w: number
  h: number
}

function clipRect(r: Bounds, b: Bounds): Bounds | null {
  const x1 = Math.max(r.x, b.x)
  const y1 = Math.max(r.y, b.y)
  const x2 = Math.min(r.x + r.w, b.x + b.w)
  const y2 = Math.min(r.y + r.h, b.y + b.h)
  if (!(x2 - x1 > 0) || !(y2 - y1 > 0)) return null
  return { x: x1, y: y1, w: x2 - x1, h: y2 - y1 }
}

export function collectSlideLinkRects(
  slide: RenderSlide,
  links: ReadonlyMap<string, LinkTargetOp>,
  runLinks: ReadonlyMap<string, LinkTargetOp>,
): TargetRect[] {
  const out: TargetRect[] = []

  const walk = (nodes: readonly RenderNode[], dx: number, dy: number, clip: Bounds): void => {
    for (const n of nodes) {
      const { box } = n
      const push = (r: Bounds, target: LinkTargetOp): void => {
        const c = clipRect(r, clip)
        if (c) out.push({ ...c, target })
      }
      const target = links.get(n.sourceId)
      if (target) push({ x: dx + box.x, y: dy + box.y, w: box.w, h: box.h }, target)
      const text = (n as ShapeRenderNode).text

      const nodeClip =
        text && runLinks.size
          ? clipRect({ x: dx + box.x, y: dy + box.y, w: box.w, h: box.h }, clip)
          : null
      if (text && nodeClip) {
        let para = -1
        for (const ln of text.lines) {
          if (ln.paraStart !== false) para++
          for (const r of ln.runs) {
            if (r.srcRunIdx == null) continue
            const runTarget = runLinks.get(`${n.sourceId}:${para}:${r.srcRunIdx}`)
            if (!runTarget) continue
            const c = clipRect(
              {
                x: dx + box.x + text.insets.l + r.x,
                y: dy + box.y + text.insets.t + ln.top,
                w: r.widthPx,
                h: ln.height,
              },
              nodeClip,
            )
            if (c) out.push({ ...c, target: runTarget })
          }
        }
      }
      if (n.type === 'group') {
        const inner = clipRect({ x: dx + box.x, y: dy + box.y, w: box.w, h: box.h }, clip)
        if (inner) walk(n.children, dx + box.x, dy + box.y, inner)
      }
    }
  }
  walk(slide.nodes, 0, 0, { x: 0, y: 0, w: slide.widthPx, h: slide.heightPx })
  return out
}

export function exportLinkHref(
  target: LinkTargetOp,
  page: number,
  pageOfModelIndex: ReadonlyMap<number, number>,
  pageCount: number,
): string | null {
  const anchor = (p: number): string | null => (p >= 0 && p < pageCount ? `#pg${p + 1}` : null)
  if (target.kind === 'url')
    return safeExternalUrl(target.url, { allowedProtocols: DECK_LINK_PROTOCOLS })
  if (target.kind === 'slide') {
    const p = pageOfModelIndex.get(target.slideIndex)
    return p == null ? null : anchor(p)
  }
  switch (target.action) {
    case 'nextslide':
      return anchor(page + 1)
    case 'previousslide':
      return anchor(page - 1)
    case 'firstslide':
      return anchor(0)
    case 'lastslide':
      return anchor(pageCount - 1)
    default:
      return null
  }
}

export function collectExportPdfLinks(
  visible: readonly RenderSlide[],
  linkLists: ReadonlyArray<ReadonlyArray<{ sourceId: string; target: LinkTargetOp }>>,
  runLinkLists: ReadonlyArray<
    ReadonlyArray<{ sourceId: string; paraIndex: number; runIndex: number; target: LinkTargetOp }>
  >,
  pageOfModelIndex: ReadonlyMap<number, number>,
): ExportPdfLink[][] {
  return visible.map((slide, page) => {
    const links = new Map((linkLists[page] ?? []).map((l) => [l.sourceId, l.target] as const))
    const runLinks = new Map(
      (runLinkLists[page] ?? []).map(
        (l) => [`${l.sourceId}:${l.paraIndex}:${l.runIndex}`, l.target] as const,
      ),
    )
    if (!links.size && !runLinks.size) return []
    const out: ExportPdfLink[] = []
    for (const r of collectSlideLinkRects(slide, links, runLinks)) {
      const href = exportLinkHref(r.target, page, pageOfModelIndex, visible.length)
      if (!href) continue
      if (!(slide.widthPx > 0) || !(slide.heightPx > 0)) continue
      out.push({
        x: r.x / slide.widthPx,
        y: r.y / slide.heightPx,
        w: r.w / slide.widthPx,
        h: r.h / slide.heightPx,
        href,
      })
    }
    return out
  })
}
