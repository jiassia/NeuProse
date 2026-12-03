import { deflateSync, inflateSync } from 'node:zlib'
import { PDFDict, PDFDocument, PDFName, PDFNumber, PDFRawStream, PDFRef } from 'pdf-lib'

export interface ShrinkResult {
  streamsRecompressed: number
  imagesDownsampled: number
}

export const DEFAULT_MAX_DIMENSION = 2480

interface DownsampleCandidate {
  width: number
  height: number
  channels: number
}

function downsampleCandidate(
  doc: PDFDocument,
  dict: PDFDict,
  maxDimension: number,
): DownsampleCandidate | null {
  if (Math.max(asInt(dict.get(PDFName.of('Width'))), asInt(dict.get(PDFName.of('Height')))) === 0)
    return null
  if (
    Math.max(asInt(dict.get(PDFName.of('Width'))), asInt(dict.get(PDFName.of('Height')))) <=
    maxDimension
  )
    return null
  if (asInt(dict.get(PDFName.of('BitsPerComponent')) ?? 8) !== 8) return null

  const cs = doc.context.lookup(dict.get(PDFName.of('ColorSpace')))
  const channels = cs instanceof PDFName ? channelCount(cs) : 0
  if (channels === 0) return null
  if (String(dict.get(PDFName.of('Filter'))) !== '/FlateDecode') return null
  if (dict.get(PDFName.of('Matte')) !== undefined) return null
  return {
    width: asInt(dict.get(PDFName.of('Width'))),
    height: asInt(dict.get(PDFName.of('Height'))),
    channels,
  }
}

export function resamplePixels(
  pixels: Uint8Array,
  width: number,
  height: number,
  channels: number,
  newWidth: number,
  newHeight: number,
): Uint8Array {
  const out = new Uint8Array(newWidth * newHeight * channels)
  for (let y = 0; y < newHeight; y++) {
    const sy = Math.min(height - 1, Math.floor(((y + 0.5) * height) / newHeight))
    for (let x = 0; x < newWidth; x++) {
      const sx = Math.min(width - 1, Math.floor(((x + 0.5) * width) / newWidth))
      const src = (sy * width + sx) * channels
      const dst = (y * newWidth + x) * channels
      for (let c = 0; c < channels; c++) out[dst + c] = pixels[src + c]!
    }
  }
  return out
}

function asInt(value: unknown): number {
  const n = Number(String(value ?? '').replace(/^\//, ''))
  return Number.isFinite(n) ? n : 0
}

function decodeFlate(contents: Uint8Array, dict: PDFDict): Uint8Array | null {

  if (dict.get(PDFName.of('DecodeParms')) !== undefined) return null
  try {
    return new Uint8Array(inflateSync(Buffer.from(contents)))
  } catch {
    return null
  }
}

function channelCount(name: PDFName | undefined): 1 | 3 | 4 | 0 {

  switch (name?.asString()) {
    case '/DeviceGray':
      return 1
    case '/DeviceRGB':
      return 3
    case '/DeviceCMYK':
      return 4
    default:
      return 0
  }
}

export function shrinkDocument(
  doc: PDFDocument,
  maxDimension = DEFAULT_MAX_DIMENSION,
): ShrinkResult {
  let streamsRecompressed = 0
  let imagesDownsampled = 0

  const refKey = (ref: PDFRef): string => `${ref.objectNumber}:${ref.generationNumber}`
  const baseOfMask = new Map<string, PDFRawStream>()
  for (const [, obj] of doc.context.enumerateIndirectObjects()) {
    if (!(obj instanceof PDFRawStream)) continue
    if (String(obj.dict.get(PDFName.of('Subtype')) ?? '') !== '/Image') continue
    const mask = obj.dict.get(PDFName.of('SMask'))
    if (mask instanceof PDFRef) {
      const resolved = doc.context.lookup(mask)
      if (resolved instanceof PDFRawStream) baseOfMask.set(refKey(mask), obj)
    }
  }

  const pairShrinksToo = (other: PDFRawStream, mine: DownsampleCandidate): boolean => {
    const cand = downsampleCandidate(doc, other.dict, maxDimension)
    return cand !== null && cand.width === mine.width && cand.height === mine.height
  }

  for (const [ref, obj] of doc.context.enumerateIndirectObjects()) {
    if (!(obj instanceof PDFRawStream)) continue
    const dict: PDFDict = obj.dict
    const filter = String(dict.get(PDFName.of('Filter')) ?? '')
    const isImage = String(dict.get(PDFName.of('Subtype')) ?? '') === '/Image'

    if (isImage) {
      const cand = downsampleCandidate(doc, dict, maxDimension)
      if (!cand) continue

      const mask = dict.get(PDFName.of('SMask'))
      if (mask !== undefined) {
        const resolved = mask instanceof PDFRef ? doc.context.lookup(mask) : null
        if (!(resolved instanceof PDFRawStream) || !pairShrinksToo(resolved, cand)) continue
      }
      const base = baseOfMask.get(refKey(ref))
      if (base && !pairShrinksToo(base, cand)) continue
      const decoded = decodeFlate(obj.contents, dict)
      if (!decoded || decoded.length < cand.width * cand.height * cand.channels) continue
      const scale = maxDimension / Math.max(cand.width, cand.height)
      const newWidth = Math.max(1, Math.floor(cand.width * scale))
      const newHeight = Math.max(1, Math.floor(cand.height * scale))
      const pixels = resamplePixels(
        decoded,
        cand.width,
        cand.height,
        cand.channels,
        newWidth,
        newHeight,
      )

      const freshDict = dict.clone()
      freshDict.set(PDFName.of('Width'), PDFNumber.of(newWidth))
      freshDict.set(PDFName.of('Height'), PDFNumber.of(newHeight))
      const packed = deflateSync(pixels, { level: 9 })
      freshDict.set(PDFName.of('Length'), PDFNumber.of(packed.length))
      doc.context.assign(ref, PDFRawStream.of(freshDict, packed))
      imagesDownsampled++
      continue
    }

    if (filter === '/FlateDecode') {
      const decoded = decodeFlate(obj.contents, dict)
      if (!decoded) continue
      const packed = deflateSync(decoded, { level: 9 })
      if (packed.length >= obj.contents.length) continue
      doc.context.assign(ref, PDFRawStream.of(dict, packed))
      streamsRecompressed++
    }
  }
  return { streamsRecompressed, imagesDownsampled }
}
