import type { ImageDpi } from '@neuprose/pptx-render'
import type { Size } from './video-size'

export const DEFAULT_PICTURE_DPI = process.platform === 'darwin' ? 144 : 96

const EMU_PER_PT = 12700

const OVERSIZE_FIT_WIDTH_EMU = 612 * EMU_PER_PT

export interface Frame {
  x: number
  y: number
  cx: number
  cy: number
}

export interface PictureFrameOptions {

  center?: { x: number; y: number }

  minEmu?: number
}

export function pictureFrame(
  slide: Size,
  naturalPx: Size | null,
  dpi: ImageDpi | undefined,
  fallbackDpi = DEFAULT_PICTURE_DPI,
  { center, minEmu = 0 }: PictureFrameOptions = {},
): Frame {
  const boxW = Math.min(slide.width, OVERSIZE_FIT_WIDTH_EMU)
  const known = naturalPx !== null && naturalPx.width > 0 && naturalPx.height > 0
  const w = known ? (naturalPx.width / (dpi?.x ?? fallbackDpi)) * 72 * EMU_PER_PT : boxW
  const h = known ? (naturalPx.height / (dpi?.y ?? fallbackDpi)) * 72 * EMU_PER_PT : (boxW * 3) / 4
  const fit = Math.min(boxW / w, slide.height / h)
  let scale = Math.min(1, fit)
  const smaller = Math.min(w, h) * scale
  if (smaller < minEmu) scale = Math.min(fit, (scale * minEmu) / smaller)
  const cx = Math.round(w * scale)
  const cy = Math.round(h * scale)
  const c = center ?? { x: slide.width / 2, y: slide.height / 2 }
  return { x: Math.round(c.x - cx / 2), y: Math.round(c.y - cy / 2), cx, cy }
}
