export type SourceImageMime = 'image/png' | 'image/jpeg' | 'image/gif' | 'image/bmp' | 'image/webp'
export interface SourceImageMetadata {
  readonly mime: SourceImageMime
  readonly width: number
  readonly height: number
}
export class SourceAssetError extends Error {
  constructor(
    readonly code:
      | 'UNSUPPORTED_SOURCE_IMAGE'
      | 'INVALID_SOURCE_IMAGE'
      | 'SOURCE_ASSET_MISMATCH'
      | 'SOURCE_ASSET_LIMIT'
      | 'INVALID_SOURCE_ASSET',
    message: string,
    readonly format?: string,
  ) {
    super(`${code}: ${message}`)
    this.name = 'SourceAssetError'
  }
}
const MAX_BYTES = 64 * 1024 * 1024,
  MAX_PIXELS = 100_000_000
function imageError(message: string): never {
  throw new SourceAssetError('INVALID_SOURCE_IMAGE', message)
}
const ascii = (bytes: Uint8Array, start: number, length: number) =>
  String.fromCharCode(...bytes.subarray(start, start + length))
const u16le = (b: Uint8Array, n: number) => b[n] + b[n + 1] * 256
const u16be = (b: Uint8Array, n: number) => b[n] * 256 + b[n + 1]
const u24le = (b: Uint8Array, n: number) => b[n] + b[n + 1] * 256 + b[n + 2] * 65536
const u32le = (b: Uint8Array, n: number) =>
  (b[n] + b[n + 1] * 256 + b[n + 2] * 65536 + b[n + 3] * 16777216) >>> 0
const i32le = (b: Uint8Array, n: number) => u32le(b, n) | 0
const u32be = (b: Uint8Array, n: number) =>
  (b[n] * 16777216 + b[n + 1] * 65536 + b[n + 2] * 256 + b[n + 3]) >>> 0
function dimensions(mime: SourceImageMime, width: number, height: number): SourceImageMetadata {
  if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width < 1 || height < 1)
    imageError('Image dimensions must be positive integers')
  if (width > 100000 || height > 100000 || width * height > MAX_PIXELS)
    throw new SourceAssetError(
      'SOURCE_ASSET_LIMIT',
      'Declared image dimensions exceed the pixel budget',
      mime,
    )
  return { mime, width, height }
}

export function inspectSourceImage(bytes: Uint8Array): SourceImageMetadata {
  if (!(bytes instanceof Uint8Array) || bytes.byteLength < 4)
    imageError('Image data is missing or truncated')
  if (bytes.byteLength > MAX_BYTES)
    throw new SourceAssetError('SOURCE_ASSET_LIMIT', 'Image exceeds the 64 MiB source budget')
  if (bytes[0] === 0x89 && ascii(bytes, 1, 7) === 'PNG\r\n\x1a\n') {
    if (bytes.length < 33 || u32be(bytes, 8) !== 13 || ascii(bytes, 12, 4) !== 'IHDR')
      imageError('PNG is missing a complete IHDR')
    return dimensions('image/png', u32be(bytes, 16), u32be(bytes, 20))
  }
  if (ascii(bytes, 0, 6) === 'GIF87a' || ascii(bytes, 0, 6) === 'GIF89a') {
    if (bytes.length < 13) imageError('GIF logical screen descriptor is truncated')
    return dimensions('image/gif', u16le(bytes, 6), u16le(bytes, 8))
  }
  if (bytes[0] === 0xff && bytes[1] === 0xd8) {
    let n = 2
    while (n < bytes.length) {
      if (bytes[n++] !== 0xff) imageError('JPEG marker stream is malformed')
      while (n < bytes.length && bytes[n] === 0xff) n++
      if (n >= bytes.length) break
      const marker = bytes[n++]
      if (marker === 0xd9 || marker === 0xda) break
      if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd8)) continue
      if (n + 2 > bytes.length) imageError('JPEG segment length is truncated')
      const length = u16be(bytes, n)
      if (length < 2 || n + length > bytes.length) imageError('JPEG segment is truncated')
      if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
        if (length < 8) imageError('JPEG frame header is truncated')
        return dimensions('image/jpeg', u16be(bytes, n + 5), u16be(bytes, n + 3))
      }
      n += length
    }
    return imageError('JPEG has no supported frame dimension record')
  }
  if (ascii(bytes, 0, 2) === 'BM') {
    if (bytes.length < 26) imageError('BMP information header is truncated')
    const size = u32le(bytes, 14),
      declared = u32le(bytes, 2),
      pixelStart = u32le(bytes, 10)
    if ((declared && declared > bytes.length) || pixelStart > bytes.length)
      imageError('BMP file length is inconsistent')
    if (size === 12) return dimensions('image/bmp', u16le(bytes, 18), u16le(bytes, 20))
    if (size >= 40 && bytes.length >= 14 + size)
      return dimensions('image/bmp', i32le(bytes, 18), Math.abs(i32le(bytes, 22)))
    return imageError('BMP DIB header is unsupported or truncated')
  }
  if (ascii(bytes, 0, 4) === 'RIFF' && ascii(bytes, 8, 4) === 'WEBP') {
    if (bytes.length < 20 || u32le(bytes, 4) + 8 > bytes.length)
      imageError('WebP RIFF container is truncated')
    const end = u32le(bytes, 4) + 8
    for (let n = 12; n + 8 <= end;) {
      const type = ascii(bytes, n, 4),
        length = u32le(bytes, n + 4),
        data = n + 8
      if (data + length > end) imageError('WebP chunk is truncated')
      if (type === 'VP8X') {
        if (length < 10) imageError('WebP VP8X header is truncated')
        return dimensions('image/webp', u24le(bytes, data + 4) + 1, u24le(bytes, data + 7) + 1)
      }
      if (type === 'VP8 ') {
        if (
          length < 10 ||
          bytes[data + 3] !== 0x9d ||
          bytes[data + 4] !== 0x01 ||
          bytes[data + 5] !== 0x2a
        )
          imageError('WebP VP8 frame header is invalid')
        return dimensions(
          'image/webp',
          u16le(bytes, data + 6) & 0x3fff,
          u16le(bytes, data + 8) & 0x3fff,
        )
      }
      if (type === 'VP8L') {
        if (length < 5 || bytes[data] !== 0x2f) imageError('WebP VP8L frame header is invalid')
        const bits = u32le(bytes, data + 1)
        return dimensions('image/webp', (bits & 0x3fff) + 1, ((bits >>> 14) & 0x3fff) + 1)
      }
      n = data + length + (length & 1)
    }
    return imageError('WebP has no supported frame dimension record')
  }
  let format: string | undefined
  if (
    (ascii(bytes, 0, 2) === 'II' && bytes[2] === 42 && bytes[3] === 0) ||
    (ascii(bytes, 0, 2) === 'MM' && bytes[2] === 0 && bytes[3] === 42)
  )
    format = 'image/tiff'
  else if (bytes.length >= 44 && u32le(bytes, 0) === 1 && u32le(bytes, 40) === 0x464d4520)
    format = 'image/emf'
  else if (
    u32le(bytes, 0) === 0x9ac6cdd7 ||
    (bytes.length >= 18 && [1, 2].includes(u16le(bytes, 0)) && u16le(bytes, 2) === 9)
  )
    format = 'image/wmf'
  else if (
    /^(?:\uFEFF)?\s*(?:<\?xml[^>]*>\s*)?<svg[\s>]/i.test(
      new TextDecoder().decode(bytes.subarray(0, 4096)),
    )
  )
    format = 'image/svg+xml'
  throw new SourceAssetError(
    'UNSUPPORTED_SOURCE_IMAGE',
    'The source image format has no validated metadata/decoder route',
    format ?? 'unknown',
  )
}
