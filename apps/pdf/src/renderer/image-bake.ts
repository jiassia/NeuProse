import type { PixelImage } from './cutout'

type Rect = readonly [number, number, number, number]

export interface CropFractions {
  l: number
  t: number
  r: number
  b: number
}

export const DEFAULT_CUTOUT_TOLERANCE = 30

export type ImageBakeOp =
  | { kind: 'flip'; axis: 'h' | 'v' }
  | { kind: 'opacity'; alpha: number }
  | { kind: 'crop'; crop: CropFractions }
  | { kind: 'cutout'; tolerance: number }

export function flipPixels(img: PixelImage, axis: 'h' | 'v'): Uint8ClampedArray<ArrayBuffer> {
  const { data, width: w, height: h } = img
  const out = new Uint8ClampedArray(data.length)
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const src = (y * w + x) * 4
      const dst = axis === 'h' ? (y * w + (w - 1 - x)) * 4 : ((h - 1 - y) * w + x) * 4
      out[dst] = data[src]!
      out[dst + 1] = data[src + 1]!
      out[dst + 2] = data[src + 2]!
      out[dst + 3] = data[src + 3]!
    }
  }
  return out
}

export function multiplyAlpha(img: PixelImage, factor: number): Uint8ClampedArray<ArrayBuffer> {
  const f = Math.min(1, Math.max(0, factor))
  const out = new Uint8ClampedArray(img.data)
  for (let i = 3; i < out.length; i += 4) out[i] = Math.round(out[i]! * f)
  return out
}

export function cropRect(rect: Rect, crop: CropFractions): [number, number, number, number] {
  const w = rect[2] - rect[0]
  const h = rect[3] - rect[1]
  return [rect[0] + crop.l * w, rect[3] - crop.b * h, rect[0] + crop.r * w, rect[3] - crop.t * h]
}
