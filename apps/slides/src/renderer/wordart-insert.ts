import { PX_PER_INCH } from './app-constants'

const PX_PER_PT = PX_PER_INCH / 72
export const WORDART_W_PX = Math.round(354.6 * PX_PER_PT)
export const WORDART_H_PX = Math.round(72.7 * PX_PER_PT)
export const WORDART_FONT_PT = 54
export const WORDART_BODY_PR = { wrap: 'none', autoFit: 'resize' } as const

export function wordArtInsertSpec(
  slide: { widthPx: number; heightPx: number; scale?: number },
  placeholder?: string,
  bold = false,
  italic = false,
) {
  const scale = slide.scale ?? 1
  let w = WORDART_W_PX
  if (placeholder && typeof OffscreenCanvas !== 'undefined') {
    const ctx = new OffscreenCanvas(1, 1).getContext('2d')
    if (ctx) {
      ctx.font = `${italic ? 'italic ' : ''}${bold ? 'bold ' : ''}${WORDART_FONT_PT}pt sans-serif`
      // Reserve both text insets and half an em for differences between
      // canvas metrics and the editor's localized fallback font.
      const padding = PX_PER_INCH * 0.2 + WORDART_FONT_PT * PX_PER_PT / 2
      w = Math.max(w, Math.ceil(ctx.measureText(placeholder).width + padding))
    }
  }
  w = Math.min(slide.widthPx, Math.round(w * scale))
  const h = Math.round(WORDART_H_PX * scale)
  return {
    x: Math.round((slide.widthPx - w) / 2),
    y: Math.round((slide.heightPx - h) / 2),
    w,
    h,
    bodyPr: WORDART_BODY_PR,
  }
}
