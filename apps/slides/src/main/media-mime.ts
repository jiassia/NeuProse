const EXT_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  tif: 'image/tiff',
  tiff: 'image/tiff',

  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
}

function startsWith(bytes: Uint8Array, sig: number[], offset = 0): boolean {
  if (bytes.length < offset + sig.length) return false
  for (let i = 0; i < sig.length; i++) if (bytes[offset + i] !== sig[i]) return false
  return true
}

export function sniffImageMime(bytes: Uint8Array): string | null {
  if (startsWith(bytes, [0x89, 0x50, 0x4e, 0x47])) return 'image/png'
  if (startsWith(bytes, [0xff, 0xd8, 0xff])) return 'image/jpeg'
  if (startsWith(bytes, [0x47, 0x49, 0x46, 0x38])) return 'image/gif'
  if (startsWith(bytes, [0x42, 0x4d])) return 'image/bmp'
  if (startsWith(bytes, [0x52, 0x49, 0x46, 0x46]) && startsWith(bytes, [0x57, 0x45, 0x42, 0x50], 8))
    return 'image/webp'
  if (startsWith(bytes, [0x49, 0x49, 0x2a, 0x00]) || startsWith(bytes, [0x4d, 0x4d, 0x00, 0x2a]))
    return 'image/tiff'

  if (
    startsWith(bytes, [0x01, 0x00, 0x00, 0x00]) &&
    startsWith(bytes, [0x20, 0x45, 0x4d, 0x46], 40)
  )
    return 'image/x-emf'

  if (startsWith(bytes, [0xd7, 0xcd, 0xc6, 0x9a])) return 'image/x-wmf'
  return null
}

export function rasterImageExt(bytes: Uint8Array): 'png' | 'jpg' | 'gif' | null {
  switch (sniffImageMime(bytes)) {
    case 'image/png':
      return 'png'
    case 'image/jpeg':
      return 'jpg'
    case 'image/gif':
      return 'gif'
    default:
      return null
  }
}

export function displayMime(mediaRef: string, bytes: Uint8Array): string {
  const sniffed = sniffImageMime(bytes)
  if (sniffed) return sniffed
  const ext = mediaRef.split('.').pop()?.toLowerCase() ?? ''
  return EXT_MIME[ext] ?? 'image/png'
}
