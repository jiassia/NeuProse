import { createHash } from 'node:crypto'
import { inflate } from 'node:zlib'
import {
  addPicture,
  createBlankPptx,
  elementDurableId,
  getSlideNotes,
  insertBlankSlide,
  openPptx,
  savePptx,
  setSlideBackground,
  setSlideNotes,
  setSlideSize,
  slideDurableId,
} from '@neuprose/pptx-engine'
import { inspectSourceImage } from './source-image-metadata'

export type ImagePreviewMime = 'image/png' | 'image/jpeg'

export interface ImagePreviewPage {

  readonly slideId: string

  readonly resourceId: string
  readonly mime: ImagePreviewMime
  readonly bytes: Uint8Array
  readonly notes?: string
}

export interface ImagePreviewInput {

  readonly canvas: { readonly width: number; readonly height: number; readonly unit: 'pt' }

  readonly fit?: 'strict' | 'contain'

  readonly pages: readonly ImagePreviewPage[]
}

export interface ImagePreviewPageBinding {
  readonly slideId: string
  readonly resourceId: string

  readonly index: number
  readonly pptxSlideId: string
  readonly pptxPictureId: string
  readonly imageSha256: string
  readonly mime: ImagePreviewMime
  readonly widthPx: number
  readonly heightPx: number

  readonly box: {
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height: number
    readonly unit: 'pt'
  }
}

export interface ImagePreviewResult {
  readonly kind: 'image-preview'
  readonly qa: 'not-performed'
  readonly bytes: Uint8Array

  readonly sha256: string
  readonly canvas: ImagePreviewInput['canvas']
  readonly fit: 'strict' | 'contain'
  readonly background: '#FFFFFF'
  readonly pages: readonly ImagePreviewPageBinding[]
}

export class ImagePreviewError extends Error {
  constructor(
    readonly code:
      | 'INVALID_INPUT'
      | 'INVALID_IMAGE'
      | 'MIME_MISMATCH'
      | 'ASPECT_MISMATCH'
      | 'BUILD_FAILED'
      | 'CANCELLED',
    message: string,
  ) {
    super(`${code}: ${message}`)
    this.name = 'ImagePreviewError'
  }
}

const MAX_PAGES = 60
const MAX_IMAGE_BYTES = 32 * 1024 * 1024
const MAX_TOTAL_BYTES = 128 * 1024 * 1024
const MAX_INFLATED_PNG_BYTES = 128 * 1024 * 1024
const EMU_PER_PT = 12700
const PREVIEW_NOTES = '图片预览稿，待确认；尚未转换为可编辑内容。'
const sha = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex')
const invalidImage = (message: string): never => {
  throw new ImagePreviewError('INVALID_IMAGE', message)
}
const abort = (signal?: AbortSignal): void => {
  if (signal?.aborted)
    throw new ImagePreviewError('CANCELLED', 'Preview construction was cancelled.')
}
const u16be = (b: Uint8Array, n: number): number => b[n]! * 256 + b[n + 1]!
const u32be = (b: Uint8Array, n: number): number =>
  (b[n]! * 0x1000000 + b[n + 1]! * 0x10000 + b[n + 2]! * 0x100 + b[n + 3]!) >>> 0
const ascii = (b: Uint8Array, n: number, size: number): string =>
  String.fromCharCode(...b.subarray(n, n + size))

function containedBox(width: number, height: number, cx: number, cy: number) {
  let a = width,
    b = height
  while (b !== 0) [a, b] = [b, a % b]
  const aspectWidth = width / a,
    aspectHeight = height / a
  const scale = Math.floor(Math.min(cx / aspectWidth, cy / aspectHeight))
  const boxWidth = aspectWidth * scale,
    boxHeight = aspectHeight * scale
  return {
    x: Math.floor((cx - boxWidth) / 2),
    y: Math.floor((cy - boxHeight) / 2),
    cx: boxWidth,
    cy: boxHeight,
  }
}

function validText(value: unknown, max: number, required: boolean): value is string {
  return (
    typeof value === 'string' &&
    value.length <= max &&
    (!required || (value.length > 0 && value.trim() === value)) &&
    // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
    !/[^\u0009\u000a\u000d\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/u.test(value)
  )
}

function validateExifOrientation(tiff: Uint8Array): void {
  if (tiff.length < 8) invalidImage('EXIF metadata is truncated.')
  const little = ascii(tiff, 0, 2) === 'II'
  if (!little && ascii(tiff, 0, 2) !== 'MM') invalidImage('EXIF byte order is invalid.')
  const view = new DataView(tiff.buffer, tiff.byteOffset, tiff.byteLength)
  if (view.getUint16(2, little) !== 42) invalidImage('EXIF TIFF header is invalid.')
  const ifd = view.getUint32(4, little)
  if (ifd + 2 > tiff.length) invalidImage('EXIF directory is truncated.')
  const count = view.getUint16(ifd, little)
  if (ifd + 2 + count * 12 + 4 > tiff.length) invalidImage('EXIF entries are truncated.')
  for (let i = 0; i < count; i++) {
    const entry = ifd + 2 + i * 12
    if (view.getUint16(entry, little) !== 0x0112) continue
    if (
      view.getUint16(entry + 2, little) !== 3 ||
      view.getUint32(entry + 4, little) !== 1 ||
      view.getUint16(entry + 8, little) !== 1
    )
      invalidImage('Only images without EXIF rotation or mirroring are supported.')
  }
}

const crcTable = (() => {
  const table = new Uint32Array(256)
  for (let i = 0; i < 256; i++) {
    let n = i
    for (let bit = 0; bit < 8; bit++) n = n & 1 ? (n >>> 1) ^ 0xedb88320 : n >>> 1
    table[i] = n >>> 0
  }
  return table
})()
function crc32(b: Uint8Array, start: number, end: number): number {
  let crc = 0xffffffff
  for (let i = start; i < end; i++) crc = (crc >>> 8) ^ crcTable[(crc ^ b[i]!) & 0xff]!
  return (crc ^ 0xffffffff) >>> 0
}

async function validatePng(bytes: Uint8Array, width: number, height: number): Promise<void> {
  const depth = bytes[24]!,
    color = bytes[25]!,
    interlace = bytes[28]!
  const channels: Record<number, number> = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 }
  const depths: Record<number, readonly number[]> = {
    0: [1, 2, 4, 8, 16],
    2: [8, 16],
    3: [1, 2, 4, 8],
    4: [8, 16],
    6: [8, 16],
  }
  if (
    !depths[color]?.includes(depth) ||
    bytes[26] !== 0 ||
    bytes[27] !== 0 ||
    (interlace !== 0 && interlace !== 1)
  )
    invalidImage('PNG encoding is invalid or unsupported.')
  let pos = 8,
    sawHeader = false,
    sawPalette = false,
    sawData = false,
    endedData = false,
    sawEnd = false
  const chunks: Uint8Array[] = []
  while (pos + 12 <= bytes.length) {
    const length = u32be(bytes, pos),
      end = pos + 12 + length
    if (end > bytes.length) invalidImage('PNG chunk is truncated.')
    const type = ascii(bytes, pos + 4, 4)
    if (!/^[A-Za-z]{4}$/.test(type) || crc32(bytes, pos + 4, end - 4) !== u32be(bytes, end - 4))
      invalidImage('PNG chunk type or checksum is invalid.')
    if (!sawHeader && (type !== 'IHDR' || length !== 13)) invalidImage('PNG IHDR is missing.')
    if (type === 'IHDR') {
      if (sawHeader || pos !== 8 || length !== 13) invalidImage('PNG has an invalid IHDR.')
      sawHeader = true
    } else if (type === 'PLTE') {
      if (
        sawPalette ||
        sawData ||
        length < 3 ||
        length > 768 ||
        length % 3 !== 0 ||
        color === 0 ||
        color === 4 ||
        (color === 3 && length / 3 > 2 ** depth)
      )
        invalidImage('PNG palette is invalid.')
      sawPalette = true
    } else if (type === 'IDAT') {
      if (endedData || (color === 3 && !sawPalette)) invalidImage('PNG image data is out of order.')
      sawData = true
      chunks.push(bytes.subarray(pos + 8, end - 4))
    } else if (type === 'IEND') {
      if (!sawData || length !== 0 || end !== bytes.length)
        invalidImage('PNG end marker is invalid.')
      sawEnd = true
      break
    } else {
      if (sawData) endedData = true
      if (type === 'acTL' || type === 'fcTL' || type === 'fdAT')
        invalidImage('Animated PNG is unsupported.')
      if (type === 'eXIf') validateExifOrientation(bytes.subarray(pos + 8, end - 4))
      if (type[0] === type[0]!.toUpperCase())
        invalidImage('PNG contains an unknown critical chunk.')
    }
    pos = end
  }
  if (!sawHeader || !sawData || !sawEnd) invalidImage('PNG image data is incomplete.')
  const passes =
    interlace === 0
      ? [[0, 0, 1, 1]]
      : [
          [0, 0, 8, 8],
          [4, 0, 8, 8],
          [0, 4, 4, 8],
          [2, 0, 4, 4],
          [0, 2, 2, 4],
          [1, 0, 2, 2],
          [0, 1, 1, 2],
        ]
  const scanlines: { rowBytes: number; rows: number }[] = []
  let expected = 0
  for (const [x, y, dx, dy] of passes as [number, number, number, number][]) {
    const w = Math.max(0, Math.ceil((width - x) / dx)),
      h = Math.max(0, Math.ceil((height - y) / dy))
    if (!w || !h) continue
    const rowBytes = Math.ceil((w * channels[color]! * depth) / 8)
    expected += (rowBytes + 1) * h
    scanlines.push({ rowBytes, rows: h })
  }
  if (expected > MAX_INFLATED_PNG_BYTES) invalidImage('PNG exceeds the decompressed image budget.')
  const data = await new Promise<Buffer>((resolve, reject) => {
    inflate(Buffer.concat(chunks), { maxOutputLength: expected + 1 }, (err, out) =>
      err ? reject(err) : resolve(out),
    )
  }).catch(() => invalidImage('PNG compressed image data is invalid.'))
  if (data.length !== expected) invalidImage('PNG scanline data has an incorrect length.')
  let row = 0
  for (const pass of scanlines)
    for (let i = 0; i < pass.rows; i++) {
      if (data[row]! > 4) invalidImage('PNG scanline filter is invalid.')
      row += pass.rowBytes + 1
    }
}

function validateJpeg(bytes: Uint8Array): void {
  let pos = 2,
    inScan = false,
    scanBytes = 0,
    sawFrame = false,
    sawScan = false,
    sawEnd = false
  while (pos < bytes.length) {
    if (inScan) {
      while (pos < bytes.length && bytes[pos] !== 0xff) {
        pos++
        scanBytes++
      }
      if (pos >= bytes.length) break
    } else if (bytes[pos] !== 0xff) invalidImage('JPEG marker stream is invalid.')
    while (pos < bytes.length && bytes[pos] === 0xff) pos++
    if (pos >= bytes.length) break
    const marker = bytes[pos++]!
    if (inScan && marker === 0x00) {
      scanBytes++
      continue
    }
    if (inScan && marker >= 0xd0 && marker <= 0xd7) continue
    if (inScan && scanBytes === 0) invalidImage('JPEG scan has no image data.')
    inScan = false
    if (marker === 0xd9) {
      if (pos !== bytes.length || !sawFrame || !sawScan) invalidImage('JPEG end marker is invalid.')
      sawEnd = true
      break
    }
    if (marker === 0xd8 || marker === 0x00 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7))
      invalidImage('JPEG has an unexpected marker.')
    if (pos + 2 > bytes.length) invalidImage('JPEG segment length is truncated.')
    const length = u16be(bytes, pos),
      end = pos + length
    if (length < 2 || end > bytes.length) invalidImage('JPEG segment is truncated.')
    if (marker === 0xe1 && length >= 8 && ascii(bytes, pos + 2, 6) === 'Exif\0\0')
      validateExifOrientation(bytes.subarray(pos + 8, end))
    if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
      if (
        ![0xc0, 0xc1, 0xc2].includes(marker) ||
        sawFrame ||
        length < 11 ||
        length !== 8 + 3 * bytes[pos + 7]!
      )
        invalidImage('JPEG frame is invalid or unsupported.')
      sawFrame = true
    }
    if (marker === 0xda) {
      if (!sawFrame || length < 8 || length !== 6 + 2 * bytes[pos + 2]!)
        invalidImage('JPEG scan header is invalid.')
      sawScan = true
      inScan = true
      scanBytes = 0
    }
    pos = end
  }
  if (!sawEnd) invalidImage('JPEG image data is incomplete.')
}

export async function buildImagePreviewPptx(
  input: ImagePreviewInput,
  options: { readonly signal?: AbortSignal } = {},
): Promise<ImagePreviewResult> {
  const { signal } = options
  abort(signal)
  if (
    !input ||
    !input.canvas ||
    input.canvas.unit !== 'pt' ||
    !Number.isFinite(input.canvas.width) ||
    !Number.isFinite(input.canvas.height) ||
    input.canvas.width < 72 ||
    input.canvas.width > 4032 ||
    input.canvas.height < 72 ||
    input.canvas.height > 4032
  )
    throw new ImagePreviewError('INVALID_INPUT', 'Canvas dimensions must be 72–4032 points.')
  if (!Array.isArray(input.pages) || input.pages.length < 1 || input.pages.length > MAX_PAGES)
    throw new ImagePreviewError('INVALID_INPUT', `Provide 1–${MAX_PAGES} ordered pages.`)
  if (input.fit !== undefined && input.fit !== 'strict' && input.fit !== 'contain')
    throw new ImagePreviewError('INVALID_INPUT', 'Fit must be strict or contain.')
  const fit = input.fit ?? 'strict'
  const cx = Math.round(input.canvas.width * EMU_PER_PT),
    cy = Math.round(input.canvas.height * EMU_PER_PT)
  const canvas = { width: cx / EMU_PER_PT, height: cy / EMU_PER_PT, unit: 'pt' as const }
  const slideIds = new Set<string>(),
    resources = new Map<string, string>()
  let total = 0

  const pages = Array.from(input.pages, (page) => {
    if (
      !page ||
      !validText(page.slideId, 128, true) ||
      !validText(page.resourceId, 256, true) ||
      /[\r\n\t]/.test(page.slideId) ||
      /[\r\n\t]/.test(page.resourceId) ||
      slideIds.has(page.slideId) ||
      (page.notes !== undefined && !validText(page.notes, 50000, false))
    )
      throw new ImagePreviewError(
        'INVALID_INPUT',
        'Page IDs must be unique and IDs/notes must be valid bounded text.',
      )
    if (
      !(page.bytes instanceof Uint8Array) ||
      page.bytes.byteLength === 0 ||
      page.bytes.byteLength > MAX_IMAGE_BYTES
    )
      throw new ImagePreviewError(
        'INVALID_IMAGE',
        'Image bytes are missing or exceed the per-image budget.',
      )
    if (page.mime !== 'image/png' && page.mime !== 'image/jpeg')
      throw new ImagePreviewError('INVALID_INPUT', 'Only PNG and JPEG are supported.')
    total += page.bytes.byteLength
    if (total > MAX_TOTAL_BYTES)
      throw new ImagePreviewError('INVALID_INPUT', 'Images exceed the total byte budget.')
    slideIds.add(page.slideId)
    const bytes = Uint8Array.from(page.bytes),
      imageSha256 = sha(bytes)
    const old = resources.get(page.resourceId),
      binding = `${page.mime}:${imageSha256}`
    if (old && old !== binding)
      throw new ImagePreviewError('INVALID_INPUT', 'One resource ID refers to different images.')
    resources.set(page.resourceId, binding)
    const notes = (page.notes ?? '').replace(/\r\n?/g, '\n').replace(/\n+$/, '')
    return {
      slideId: page.slideId,
      resourceId: page.resourceId,
      mime: page.mime,
      bytes,
      imageSha256,
      notes,
    }
  })
  const validated: Array<
    (typeof pages)[number] & {
      offset: { x: number; y: number; cx: number; cy: number }
    }
  > = []
  for (const page of pages) {
    abort(signal)
    const meta = (() => {
      try {
        return inspectSourceImage(page.bytes)
      } catch {
        return invalidImage('Image container or dimensions are invalid.')
      }
    })()
    if (meta.mime !== page.mime)
      throw new ImagePreviewError('MIME_MISMATCH', 'Declared MIME does not match image bytes.')
    if (fit === 'strict' && meta.width * cy !== meta.height * cx)
      throw new ImagePreviewError(
        'ASPECT_MISMATCH',
        'Image dimensions must exactly match the canvas aspect ratio.',
      )
    if (page.mime === 'image/png') await validatePng(page.bytes, meta.width, meta.height)
    else validateJpeg(page.bytes)
    const offset =
      fit === 'contain' ? containedBox(meta.width, meta.height, cx, cy) : { x: 0, y: 0, cx, cy }
    if (offset.cx <= 0 || offset.cy <= 0)
      throw new ImagePreviewError('INVALID_IMAGE', 'Image aspect cannot fit this canvas.')
    validated.push({ ...page, offset })

    await new Promise<void>((resolve) => setImmediate(resolve))
    abort(signal)
  }
  try {
    const opened = await openPptx(await createBlankPptx())
    abort(signal)
    setSlideSize(opened, cx, cy)
    if (opened.deck.size.cx !== cx || opened.deck.size.cy !== cy)
      throw new Error('Cannot set slide size.')
    while (opened.deck.slides.length < pages.length) {
      if (!insertBlankSlide(opened, opened.deck.slides.length - 1))
        throw new Error('Cannot add slide.')
    }
    for (const [index, page] of validated.entries()) {
      abort(signal)
      const slide = opened.deck.slides[index]!
      setSlideBackground(opened, slide, '#FFFFFF')
      const pic = addPicture(opened, slide, {
        bytes: page.bytes,
        ext: page.mime === 'image/png' ? 'png' : 'jpg',
        offset: page.offset,
        name: `图片预览稿 ${index + 1}`,
        descr: `image-preview:${page.slideId}`,
      })
      if (
        !pic ||
        !setSlideNotes(opened, index, `${PREVIEW_NOTES}${page.notes ? `\n${page.notes}` : ''}`)
      )
        throw new Error('Cannot add a preview picture or notes.')
    }
    const bytes = await savePptx(opened)
    abort(signal)
    const saved = await openPptx(bytes)
    abort(signal)
    if (
      saved.deck.slides.length !== pages.length ||
      saved.deck.size.cx !== cx ||
      saved.deck.size.cy !== cy
    )
      throw new Error('Saved slide count or canvas did not round-trip.')
    const bindings: ImagePreviewPageBinding[] = validated.map((page, index) => {
      const slide = saved.deck.slides[index]!,
        pic = slide.elements[0]
      if (
        slide.elements.length !== 1 ||
        !pic ||
        pic.type !== 'picture' ||
        pic.transform.offset.x !== page.offset.x ||
        pic.transform.offset.y !== page.offset.y ||
        pic.transform.offset.cx !== page.offset.cx ||
        pic.transform.offset.cy !== page.offset.cy ||
        !slide.bgOwn ||
        slide.background?.type !== 'solid' ||
        slide.background.color.toUpperCase() !== '#FFFFFF' ||
        pic.srcRect ||
        pic.tile ||
        getSlideNotes(saved.archive, slide.path) !==
          `${PREVIEW_NOTES}${page.notes ? `\n${page.notes}` : ''}`
      )
        throw new Error(`Saved preview page ${index + 1} did not round-trip.`)
      const pictureId = elementDurableId(pic),
        image = saved.archive.readBytes(pic.mediaRef)
      if (!pictureId || !image || sha(image) !== page.imageSha256)
        throw new Error('Saved image identity did not round-trip.')
      const metadata = inspectSourceImage(image)
      return {
        slideId: page.slideId,
        resourceId: page.resourceId,
        index,
        pptxSlideId: slideDurableId(slide),
        pptxPictureId: pictureId,
        imageSha256: page.imageSha256,
        mime: page.mime,
        widthPx: metadata.width,
        heightPx: metadata.height,
        box: {
          x: pic.transform.offset.x / EMU_PER_PT,
          y: pic.transform.offset.y / EMU_PER_PT,
          width: pic.transform.offset.cx / EMU_PER_PT,
          height: pic.transform.offset.cy / EMU_PER_PT,
          unit: 'pt',
        },
      }
    })
    abort(signal)
    return {
      kind: 'image-preview',
      qa: 'not-performed',
      bytes,
      sha256: sha(bytes),
      canvas,
      fit,
      background: '#FFFFFF',
      pages: bindings,
    }
  } catch (error) {
    if (error instanceof ImagePreviewError) throw error
    throw new ImagePreviewError(
      'BUILD_FAILED',
      error instanceof Error ? error.message : 'Cannot build image preview.',
    )
  }
}
