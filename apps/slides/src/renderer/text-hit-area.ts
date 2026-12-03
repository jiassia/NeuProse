import type { ShapeRenderNode } from '@neuprose/pptx-render'

export function needsTextFrameHitArea(shape: ShapeRenderNode): boolean {
  return !!shape.text
}

const PROMPT_PLACEHOLDERS = new Set(['title', 'ctrTitle', 'subTitle', 'body'])

export function isPromptPlaceholder(shape: ShapeRenderNode): boolean {
  if (!shape.placeholder || !PROMPT_PLACEHOLDERS.has(shape.placeholder)) return false
  return !shape.text?.lines.some((l) => l.runs.some((r) => !r.isBullet && r.text.trim()))
}

export const EDGE_GRIP_PX = 6

export function textHitAtPoint(
  shape: ShapeRenderNode,
  box: { w: number; h: number },
  p: { x: number; y: number },
  padPx = 4,
  edgePx = EDGE_GRIP_PX,
): boolean {
  const ex = Math.min(edgePx, box.w / 4)
  const ey = Math.min(edgePx, box.h / 4)
  if (p.x < ex || p.y < ey || p.x > box.w - ex || p.y > box.h - ey) return false

  if (isPromptPlaceholder(shape)) return true
  const text = shape.text
  if (!text || text.txWarp) return false

  if (text.vert === 'vert' || text.vert === 'vert270') return false
  for (const line of text.lines) {
    const top = text.insets.t + line.top
    if (p.y < top - padPx || p.y > top + line.height + padPx) continue
    let x0 = Infinity
    let x1 = -Infinity
    for (const r of line.runs) {
      if (!r.text) continue

      x0 = Math.min(x0, r.rotate90 ? r.x - r.fontSizePx : r.x)
      x1 = Math.max(x1, r.rotate90 ? r.x : r.x + r.widthPx)
    }
    if (x0 === Infinity) continue
    if (p.x >= text.insets.l + x0 - padPx && p.x <= text.insets.l + x1 + padPx) return true
  }
  return false
}
