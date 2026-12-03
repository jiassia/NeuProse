import UTIF from 'utif2'

const TIFF_MIMES = new Set(['image/tiff', 'image/tif', 'image/x-tiff'])

export function isTiffMime(mime: string | undefined): mime is string {
  return mime !== undefined && TIFF_MIMES.has(mime)
}

interface CanvasLike {
  width: number
  height: number
  getContext(id: '2d'): { putImageData(data: unknown, x: number, y: number): void } | null
  toDataURL(type: string): string
}
interface OffscreenCanvasLike {
  getContext(id: '2d'): { putImageData(data: unknown, x: number, y: number): void } | null
  convertToBlob(options: { type: string }): Promise<{ arrayBuffer(): Promise<ArrayBuffer> }>
}
interface DomGlobals {
  document?: { createElement(tag: 'canvas'): CanvasLike }
  ImageData?: new (data: Uint8ClampedArray, w: number, h: number) => unknown
  OffscreenCanvas?: new (w: number, h: number) => OffscreenCanvasLike
}

const MAX_TIFF_PIXELS = 150_000_000
const MAX_TIFF_DIM = 16384

export function tiffDimsOk(width: unknown, height: unknown): width is number {
  return (
    typeof width === 'number' &&
    typeof height === 'number' &&
    Number.isInteger(width) &&
    Number.isInteger(height) &&
    width > 0 &&
    height > 0 &&
    width <= MAX_TIFF_DIM &&
    height <= MAX_TIFF_DIM &&
    width * height <= MAX_TIFF_PIXELS
  )
}

function decodeTiff(
  bytes: ArrayBuffer | Uint8Array,
): { width: number; height: number; pixels: Uint8ClampedArray } | null {

  const buf = bytes instanceof Uint8Array ? new Uint8Array(bytes).buffer : bytes
  const ifds = UTIF.decode(buf)
  if (!ifds.length) return null

  const headerDims = (ifd: Record<string, unknown>): { width: unknown; height: unknown } => ({
    width: Array.isArray(ifd.t256) ? ifd.t256[0] : (ifd as { width?: unknown }).width,
    height: Array.isArray(ifd.t257) ? ifd.t257[0] : (ifd as { height?: unknown }).height,
  })
  let page: (typeof ifds)[number] | undefined
  let pagePixels = 0
  for (const ifd of ifds) {
    const dims = headerDims(ifd)
    if (!tiffDimsOk(dims.width, dims.height)) continue
    const pixels = dims.width * (dims.height as number)
    if (!page || pixels > pagePixels) {
      page = ifd
      pagePixels = pixels
    }
  }
  if (!page) return null
  UTIF.decodeImage(buf, page)
  const width = page.width as number
  const height = page.height as number
  if (!tiffDimsOk(width, height)) return null
  const rgba = UTIF.toRGBA8(page)
  return {
    width,
    height,
    pixels: new Uint8ClampedArray(rgba.buffer, rgba.byteOffset, width * height * 4),
  }
}

export function tiffToDataUrl(bytes: ArrayBuffer | Uint8Array): string | null {
  const dom = globalThis as DomGlobals
  if (!dom.document || !dom.ImageData) return null
  try {
    const decoded = decodeTiff(bytes)
    if (!decoded) return null
    const { width, height, pixels } = decoded
    const canvas = dom.document.createElement('canvas')
    canvas.width = width
    canvas.height = height
    const ctx2d = canvas.getContext('2d')
    if (!ctx2d) return null
    ctx2d.putImageData(new dom.ImageData(pixels, width, height), 0, 0)
    return canvas.toDataURL('image/png')
  } catch {
    return null
  }
}

export async function tiffToDataUrlAsync(bytes: ArrayBuffer | Uint8Array): Promise<string | null> {
  const dom = globalThis as DomGlobals
  if (dom.document) return tiffToDataUrl(bytes)
  if (!dom.OffscreenCanvas || !dom.ImageData) return null
  try {
    const decoded = decodeTiff(bytes)
    if (!decoded) return null
    const { width, height, pixels } = decoded
    const canvas = new dom.OffscreenCanvas(width, height)
    const ctx2d = canvas.getContext('2d')
    if (!ctx2d) return null
    ctx2d.putImageData(new dom.ImageData(pixels, width, height), 0, 0)
    const png = new Uint8Array(
      await (await canvas.convertToBlob({ type: 'image/png' })).arrayBuffer(),
    )
    let binary = ''
    for (let i = 0; i < png.length; i += 0x8000) {
      binary += String.fromCharCode(...png.subarray(i, i + 0x8000))
    }
    return `data:image/png;base64,${btoa(binary)}`
  } catch {
    return null
  }
}
