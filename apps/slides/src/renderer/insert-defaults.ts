import { PX_PER_INCH } from './app-constants'

const PX_PER_PT = PX_PER_INCH / 72

export interface InsertFrame {
  x: number
  y: number
  w: number
  h: number
}

export const EQUATION_BOX_PX = Math.round(72 * PX_PER_PT)
export const EQUATION_FONT_PT = 18
export const EQUATION_FONT_FAMILY = 'Cambria Math'
export const EQUATION_BODY_PR = { wrap: 'none', autoFit: 'resize' } as const

type SlideSize = { widthPx: number; heightPx: number; scale: number }

function centered(slide: SlideSize, w: number, h: number): InsertFrame {
  return {
    x: Math.round((slide.widthPx - w) / 2),
    y: Math.round((slide.heightPx - h) / 2),
    w,
    h,
  }
}

export function equationInsertFrame(slide: SlideSize): InsertFrame {
  const box = Math.round(EQUATION_BOX_PX * slide.scale)
  return centered(slide, box, box)
}

export function graphicFrameInsertFrame(slide: SlideSize): InsertFrame {
  const w = Math.round((slide.widthPx * 2) / 3)
  return centered(slide, w, Math.round((w * 2) / 3))
}

export function zoomInsertFrame(slide: SlideSize): InsertFrame {
  return centered(slide, Math.round(slide.widthPx / 4), Math.round(slide.heightPx / 4))
}

export const ZOOM_CASCADE_STEP_PT = 12

export function zoomCascadeFrames(slide: SlideSize, n: number): InsertFrame[] {
  const base = zoomInsertFrame(slide)
  const step = ZOOM_CASCADE_STEP_PT * PX_PER_PT * slide.scale
  return Array.from({ length: n }, (_, i) => {
    const d = (i - (n - 1) / 2) * step
    return { x: Math.round(base.x + d), y: Math.round(base.y + d), w: base.w, h: base.h }
  })
}

export function summaryZoomLayout(n: number, box: InsertFrame, aspect: number): InsertFrame[] {
  if (n <= 0) return []
  let best = { cols: 1, rows: n, tileW: 0 }
  for (let cols = 1; cols <= n; cols++) {
    const rows = Math.ceil(n / cols)
    const tileW = Math.min((0.9 * box.w) / cols, ((0.9 * box.h) / rows) * aspect)
    if (tileW > best.tileW) best = { cols, rows, tileW }
  }
  const { cols, rows, tileW } = best
  const tileH = tileW / aspect
  const gap = tileH / 15
  const x0 = box.x + (box.w - (cols * tileW + (cols - 1) * gap)) / 2
  const y0 = box.y + (box.h - (rows * tileH + (rows - 1) * gap)) / 2
  return Array.from({ length: n }, (_, i) => ({
    x: Math.round(x0 + (i % cols) * (tileW + gap)),
    y: Math.round(y0 + Math.floor(i / cols) * (tileH + gap)),
    w: Math.round(tileW),
    h: Math.round(tileH),
  }))
}
