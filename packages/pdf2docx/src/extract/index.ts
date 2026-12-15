import { detectVectorRegions } from '../analyze/vector'
import type { Rect } from '../geometry'
import {
  bboxOfPoints,
  coversBox,
  intersectArea,
  maxOf,
  minOf,
  overlapRatio,
  printContentBox,
  rectArea,
} from '../geometry'
import type { PdfChar, PageRender, RawPath, RawSubpath } from '../ir'
import { pageAnchorName } from '../ir'
import { isEastAsianScript, scriptOf } from '../script'
import type { PdfiumModule } from './pdfium'
import {
  BITMAP_FORMAT_BGR,
  BITMAP_FORMAT_BGRA,
  BITMAP_FORMAT_BGRX,
  BITMAP_FORMAT_GRAY,
  FPDF_ANNOT_WIDGET,
  FPDF_FORMFIELD_CHECKBOX,
  FPDF_FORMFIELD_RADIOBUTTON,
  FPDF_FORMFIELD_TEXT,
  FPDF_FORMFLAG_TEXT_MULTILINE,
  FPDF_FORMFLAG_TEXT_PASSWORD,
  FPDF_PAGEOBJ_FORM,
  FPDF_PAGEOBJ_IMAGE,
  FPDF_PAGEOBJ_PATH,
  FPDF_PAGEOBJ_SHADING,
  FPDF_PAGEOBJ_TEXT,
  FPDF_SEGMENT_BEZIERTO,
  FPDF_SEGMENT_MOVETO,
  PDFACTION_GOTO,
  PDFACTION_URI,
  withAlloc,
} from './pdfium'
import { familyFromPsName, italicFromPsName, SUBSET_PREFIX, weightFromPsName } from './fontname'
import type { PsNameWeight } from './fontname'
import { encodeRgbaPng } from './png'

export { withPdfDocument, withAlloc, PdfLoadError } from './pdfium'
export type { PdfiumModule, PdfLoadErrorCode } from './pdfium'
export { encodeRgbaPng } from './png'
export { familyFromPsName } from './fontname'

export interface ExtractedImage {

  box: Rect
  data: Uint8Array
  mime: 'image/png' | 'image/jpeg'
  pixelWidth: number
  pixelHeight: number

  z?: number

  synthetic?: true
}

export interface ExtractedPage {
  index: number
  widthPt: number
  heightPt: number
  rotation: number
  chars: PdfChar[]
  images: ExtractedImage[]

  paths: RawPath[]
  degraded: boolean
  degradedReason?: string
  scanned: boolean
  hasStructTree: boolean
  render?: PageRender

  vectorRegions: Rect[]

  ocrTextRecovered?: boolean

  ocrImageKept?: boolean

  textLost?: boolean

  rotatedDropped?: number

  cellData?: boolean

  badUnicodeRatio: number

  bgRender?: PageRender

  contentBox?: Rect

  decorImages?: ExtractedImage[]
}

export interface ExtractOptions {

  renderScale?: number

  rasterizeVectorRegions?: boolean
  /**
   * cell-data mode (xlsx): a vertical-text page ships its horizontal chars
   * (rotated map/floor-plan labels dropped — they cannot become cells) rather
   * than degrading wholesale; a fully rotated page still falls through to the
   * content-lost guard.
   */
  cellData?: boolean
}

const BAD_UNICODE_RATIO = 0.15

const BAD_UNICODE_MIN_CHARS = 10

const MOJIBAKE_MIN_CHARS = 40

const MOJIBAKE_SYMBOL_SHARE = 0.08

const MOJIBAKE_ACCENT_SHARE = 0.15

export function looksLikeMojibake(codes: readonly number[]): boolean {
  if (codes.length < MOJIBAKE_MIN_CHARS) return false
  let symbols = 0
  let accents = 0
  for (const code of codes) {
    if (code >= 0xa0 && code <= 0xbf) symbols++
    else if (code >= 0xc0 && code <= 0xff) accents++
  }
  return (
    symbols / codes.length >= MOJIBAKE_SYMBOL_SHARE &&
    accents / codes.length >= MOJIBAKE_ACCENT_SHARE
  )
}

const ANGLED_CHAR_RAD = 0.26

const ANGLED_RATIO = 0.3

const QUARTER_TURN_RATIO = 0.9

const SCANNED_IMAGE_COVER = 0.8

const SCANNED_MAX_CHARS = 2

const PAGE_CLIP_TOL_PT = 0.01

const utf8Decoder = new TextDecoder()

function toHexColor(r: number, g: number, b: number): string {
  const hex = (v: number) => v.toString(16).padStart(2, '0').toUpperCase()
  return hex(r) + hex(g) + hex(b)
}

const isWhitespaceCode = (code: number): boolean =>
  code === 0x20 || code === 0xa0 || code === 0x0d || code === 0x0a || code === 0x09

const isBadUnicode = (code: number): boolean =>
  code === 0xfffd || code === 0xfffe || (code >= 0xe000 && code <= 0xf8ff) || isControlCode(code)

const isControlCode = (code: number): boolean =>
  (code < 0x20 && code !== 0x09 && code !== 0x0a && code !== 0x0d) || (code >= 0x7f && code <= 0x9f)

interface FontInfo {
  family: string
  italic: boolean

  nameWeight: PsNameWeight
}

const FONT_FLAG_ITALIC = 1 << 6

function readFontFamilyName(m: PdfiumModule, textPage: number, index: number): string {
  const obj = m._FPDFText_GetTextObject(textPage, index)
  if (!obj) return ''
  const font = m._FPDFTextObj_GetFont(obj)
  if (!font) return ''
  const needed = m._FPDFFont_GetFamilyName(font, 0, 0)
  if (needed <= 1) return ''
  return withAlloc(m, needed, (buf) => {
    m._FPDFFont_GetFamilyName(font, buf, needed)
    return utf8Decoder
      .decode(m.HEAPU8.subarray(buf, buf + needed - 1))
      .replace(SUBSET_PREFIX, '')
      .trim()
  })
}

function readCharFontInfo(m: PdfiumModule, textPage: number, index: number): FontInfo | null {
  return withAlloc(m, 4, (flagsPtr) => {
    const needed = m._FPDFText_GetFontInfo(textPage, index, 0, 0, flagsPtr)
    if (needed <= 0) return null
    return withAlloc(m, needed, (buf) => {
      m._FPDFText_GetFontInfo(textPage, index, buf, needed, flagsPtr)

      const psName = utf8Decoder
        .decode(m.HEAPU8.subarray(buf, buf + needed - 1))
        .replace(SUBSET_PREFIX, '')
      const flags = m.HEAPU32[flagsPtr >> 2]! | 0
      const italic =
        (flags & FONT_FLAG_ITALIC) !== 0 ||
        /italic|oblique/i.test(psName) ||
        italicFromPsName(psName)
      const nameWeight = weightFromPsName(psName)

      const family = familyFromPsName(readFontFamilyName(m, textPage, index) || psName)
      return { family, italic, nameWeight }
    })
  })
}

const INKLESS_MAX_CLUSTERS = 12

const INKLESS_MAX_LUMINANCE = 0.5

const INKLESS_MAX_SIZE_RATIO = 0.7

const INK_CHANNEL_MAX = 120
const INKLESS_RENDER_SCALE = 3

function luminanceOfHex(hex: string): number {
  const v = parseInt(hex, 16)
  if (Number.isNaN(v)) return 0
  const r = (v >> 16) & 0xff
  const g = (v >> 8) & 0xff
  const b = v & 0xff
  return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255
}

function markInklessChars(m: PdfiumModule, page: number, chars: PdfChar[]): void {
  const sizes = chars
    .filter((c) => c.code > 0x20 && c.fontSize > 0)
    .map((c) => c.fontSize)
    .sort((a, b) => a - b)
  if (sizes.length === 0) return
  const medianSize = sizes[Math.floor(sizes.length / 2)]!
  const suspects = chars.filter(
    (c) =>
      c.code > 0x20 &&
      c.fontSize > 0 &&
      c.fontSize <= INKLESS_MAX_SIZE_RATIO * medianSize &&
      luminanceOfHex(c.color) <= INKLESS_MAX_LUMINANCE &&
      c.box.x1 > c.box.x0 &&
      c.box.y1 > c.box.y0,
  )
  if (suspects.length === 0) return

  suspects.sort((a, b) => b.originY - a.originY || a.box.x0 - b.box.x0)
  const clusters: PdfChar[][] = []
  for (const c of suspects) {
    const last = clusters[clusters.length - 1]
    const tail = last?.[last.length - 1]
    if (
      tail !== undefined &&
      Math.abs(tail.originY - c.originY) <= 2 &&
      c.box.x0 - tail.box.x1 <= 24
    ) {
      last!.push(c)
    } else {
      clusters.push([c])
    }
  }
  for (const cluster of clusters.slice(0, INKLESS_MAX_CLUSTERS)) {
    const region: Rect = {
      x0: Math.min(...cluster.map((c) => c.box.x0)) - 1,
      x1: Math.max(...cluster.map((c) => c.box.x1)) + 1,
      y0: Math.min(...cluster.map((c) => c.box.y0)) - 1,
      y1: Math.max(...cluster.map((c) => c.box.y1)) + 1,
    }
    if (regionHasDarkInk(m, page, region)) continue
    for (const c of cluster) c.invisible = true
  }
}

function regionHasDarkInk(m: PdfiumModule, page: number, region: Rect): boolean {
  const pageWidthPt = m._FPDF_GetPageWidthF(page)
  const pageHeightPt = m._FPDF_GetPageHeightF(page)
  const width = Math.max(1, Math.round((region.x1 - region.x0) * INKLESS_RENDER_SCALE))
  const height = Math.max(1, Math.round((region.y1 - region.y0) * INKLESS_RENDER_SCALE))
  const bitmap = m._FPDFBitmap_Create(width, height, 0)
  if (!bitmap) return true
  try {
    m._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)
    m._FPDF_RenderPageBitmap(
      bitmap,
      page,
      Math.round(-region.x0 * INKLESS_RENDER_SCALE),
      Math.round(-(pageHeightPt - region.y1) * INKLESS_RENDER_SCALE),
      Math.round(pageWidthPt * INKLESS_RENDER_SCALE),
      Math.round(pageHeightPt * INKLESS_RENDER_SCALE),
      0,
      0,
    )
    const px = bitmapToRgba(m, bitmap)
    if (!px) return true
    for (let i = 0; i < px.rgba.length; i += 4) {
      if (
        px.rgba[i]! <= INK_CHANNEL_MAX &&
        px.rgba[i + 1]! <= INK_CHANNEL_MAX &&
        px.rgba[i + 2]! <= INK_CHANNEL_MAX
      )
        return true
    }
    return false
  } finally {
    m._FPDFBitmap_Destroy(bitmap)
  }
}

function readChars(m: PdfiumModule, textPage: number): PdfChar[] {
  const count = m._FPDFText_CountChars(textPage)
  const chars: PdfChar[] = []
  if (count <= 0) return chars

  const d4 = m._malloc(4 * 8)
  const d2 = m._malloc(2 * 8)
  const u4 = m._malloc(4 * 4)
  const f4 = m._malloc(4 * 4)
  const f6 = m._malloc(6 * 4)

  const fontCache = new Map<number, FontInfo | null>()
  const objSerial = new Map<number, number>()

  const renderModeCache = new Map<number, number>()
  let lastFont: FontInfo = { family: '', italic: false, nameWeight: null }
  try {
    for (let i = 0; i < count; i++) {
      const code = m._FPDFText_GetUnicode(textPage, i)
      if (!m._FPDFText_GetCharBox(textPage, i, d4, d4 + 8, d4 + 16, d4 + 24)) continue
      const box: Rect = {
        x0: m.HEAPF64[d4 >> 3]!,
        x1: m.HEAPF64[(d4 >> 3) + 1]!,
        y0: m.HEAPF64[(d4 >> 3) + 2]!,
        y1: m.HEAPF64[(d4 >> 3) + 3]!,
      }

      let looseBox = box
      if (m._FPDFText_GetLooseCharBox(textPage, i, f4)) {
        looseBox = {
          x0: m.HEAPF32[f4 >> 2]!,
          y1: m.HEAPF32[(f4 >> 2) + 1]!,
          x1: m.HEAPF32[(f4 >> 2) + 2]!,
          y0: m.HEAPF32[(f4 >> 2) + 3]!,
        }
      }
      let originX = box.x0
      let originY = box.y0
      if (m._FPDFText_GetCharOrigin(textPage, i, d2, d2 + 8)) {
        originX = m.HEAPF64[d2 >> 3]!
        originY = m.HEAPF64[(d2 >> 3) + 1]!
      }
      const obj = m._FPDFText_GetTextObject(textPage, i)
      let serial = objSerial.get(obj)
      if (serial === undefined) {
        serial = objSerial.size
        objSerial.set(obj, serial)
      }
      let font = fontCache.get(obj)
      if (font === undefined) {
        font = readCharFontInfo(m, textPage, i)
        fontCache.set(obj, font)
      }
      if (font) lastFont = font
      let renderMode = renderModeCache.get(obj)
      if (renderMode === undefined) {
        renderMode = obj ? m._FPDFTextObj_GetTextRenderMode(obj) : -1
        renderModeCache.set(obj, renderMode)
      }

      const invisible = renderMode === 3 || renderMode === 7

      let color = '000000'
      if (m._FPDFText_GetFillColor(textPage, i, u4, u4 + 4, u4 + 8, u4 + 12)) {
        color = toHexColor(
          m.HEAPU32[u4 >> 2]!,
          m.HEAPU32[(u4 >> 2) + 1]!,
          m.HEAPU32[(u4 >> 2) + 2]!,
        )
      }

      let hscale = 1
      let vscale = 1
      if (m._FPDFText_GetMatrix(textPage, i, f6)) {
        const base = f6 >> 2
        const sx = Math.hypot(m.HEAPF32[base]!, m.HEAPF32[base + 1]!)
        const sy = Math.hypot(m.HEAPF32[base + 2]!, m.HEAPF32[base + 3]!)
        if (sx > 0 && sy > 0) {
          hscale = sx / sy
          vscale = sy
        }
      }

      const weight = m._FPDFText_GetFontWeight(textPage, i)
      const info = font ?? lastFont
      chars.push({
        code,
        text: code > 0 ? String.fromCodePoint(code) : '',
        box,
        looseBox,
        originX,
        originY,

        angle: normalizeAngle(m._FPDFText_GetCharAngle(textPage, i)),
        hscale,
        fontSize: m._FPDFText_GetFontSize(textPage, i) * vscale,

        fontWeight:
          info.nameWeight === 'bold'
            ? Math.max(weight, 700)
            : info.nameWeight === 'regular'
              ? 400
              : weight > 0
                ? weight
                : 400,
        fontFamily: info.family,
        italic: info.italic,
        color,
        isGenerated: m._FPDFText_IsGenerated(textPage, i) === 1,
        ...(invisible ? { invisible: true } : {}),
        isHyphen: m._FPDFText_IsHyphen(textPage, i) === 1,
        script: scriptOf(code),
        pdfCharIndex: i,
        textObjId: serial,
      })
    }
  } finally {
    for (const p of [d4, d2, u4, f4, f6]) m._free(p)
  }
  return chars
}

function bitmapToRgba(
  m: PdfiumModule,
  bitmap: number,
): { rgba: Uint8Array; width: number; height: number } | null {
  const width = m._FPDFBitmap_GetWidth(bitmap)
  const height = m._FPDFBitmap_GetHeight(bitmap)
  const stride = m._FPDFBitmap_GetStride(bitmap)
  const format = m._FPDFBitmap_GetFormat(bitmap)
  const buffer = m._FPDFBitmap_GetBuffer(bitmap)
  if (width <= 0 || height <= 0 || !buffer) return null

  const rgba = new Uint8Array(width * height * 4)
  const heap = m.HEAPU8
  for (let y = 0; y < height; y++) {
    const rowIn = buffer + y * stride
    const rowOut = y * width * 4
    if (format === BITMAP_FORMAT_BGRA || format === BITMAP_FORMAT_BGRX) {
      for (let x = 0; x < width; x++) {
        const src = rowIn + x * 4
        const dst = rowOut + x * 4
        rgba[dst] = heap[src + 2]!
        rgba[dst + 1] = heap[src + 1]!
        rgba[dst + 2] = heap[src]!
        rgba[dst + 3] = format === BITMAP_FORMAT_BGRA ? heap[src + 3]! : 255
      }
    } else if (format === BITMAP_FORMAT_BGR) {
      for (let x = 0; x < width; x++) {
        const src = rowIn + x * 3
        const dst = rowOut + x * 4
        rgba[dst] = heap[src + 2]!
        rgba[dst + 1] = heap[src + 1]!
        rgba[dst + 2] = heap[src]!
        rgba[dst + 3] = 255
      }
    } else if (format === BITMAP_FORMAT_GRAY) {
      for (let x = 0; x < width; x++) {
        const v = heap[rowIn + x]!
        const dst = rowOut + x * 4
        rgba[dst] = v
        rgba[dst + 1] = v
        rgba[dst + 2] = v
        rgba[dst + 3] = 255
      }
    } else {
      return null
    }
  }
  return { rgba, width, height }
}

function readImages(
  m: PdfiumModule,
  doc: number,
  page: number,

  skipBelowIndex = 0,

  skipBox?: (box: Rect) => boolean,

  rotation = 0,
): ExtractedImage[] {
  const images: ExtractedImage[] = []
  const count = m._FPDFPage_CountObjects(page)
  const f6 = m._malloc(6 * 4)
  const readMatrix = (obj: number): Matrix => {
    if (!m._FPDFPageObj_GetMatrix(obj, f6)) return IDENTITY
    const base = f6 >> 2
    return [
      m.HEAPF32[base]!,
      m.HEAPF32[base + 1]!,
      m.HEAPF32[base + 2]!,
      m.HEAPF32[base + 3]!,
      m.HEAPF32[base + 4]!,
      m.HEAPF32[base + 5]!,
    ]
  }

  const visit = (
    obj: number,
    parent: Matrix | null,
    depth: number,
    z: number,
    clip: Rect | null,
    gsAlpha: number,
  ): void => {
    const type = m._FPDFPageObj_GetType(obj)
    const ownClip = objectClipBox(m, obj)
    if (ownClip) {
      const mapped = mapRectByMatrix(parent ?? IDENTITY, ownClip)
      clip = clip === null ? mapped : intersectRects(clip, mapped)
      if (clip === null) return
    }
    if (type === FPDF_PAGEOBJ_FORM) {
      if (
        depth >= FORM_RECURSION_MAX ||
        typeof m._FPDFFormObj_CountObjects !== 'function' ||
        typeof m._FPDFFormObj_GetObject !== 'function'
      ) {
        return
      }
      const formMatrix = composeMatrix(parent ?? IDENTITY, readMatrix(obj))
      const alpha = objectFillAlpha(m, obj) ?? gsAlpha
      const children = m._FPDFFormObj_CountObjects(obj)
      for (let c = 0; c < children; c++) {
        const child = m._FPDFFormObj_GetObject!(obj, c)
        if (child) visit(child, formMatrix, depth + 1, z, clip, alpha)
      }
      return
    }
    if (type !== FPDF_PAGEOBJ_IMAGE) return
    const own = readMatrix(obj)
    const composed = parent === null ? own : composeMatrix(parent, own)

    const mirror = parent === null ? NO_MIRROR : mirrorBetweenFrames(own, composed)
    let box: Rect
    if (parent === null) {
      if (!m._FPDFPageObj_GetBounds(obj, f6, f6 + 4, f6 + 8, f6 + 12)) return
      box = {
        x0: m.HEAPF32[f6 >> 2]!,
        y0: m.HEAPF32[(f6 >> 2) + 1]!,
        x1: m.HEAPF32[(f6 >> 2) + 2]!,
        y1: m.HEAPF32[(f6 >> 2) + 3]!,
      }
    } else {
      const [a, b, c, d, e, f] = composed
      const xs = [e, a + e, c + e, a + c + e]
      const ys = [f, b + f, d + f, b + d + f]
      box = {
        x0: minOf(xs),
        y0: minOf(ys),
        x1: maxOf(xs),
        y1: maxOf(ys),
      }
    }
    if (rectArea(box) <= 0) return
    const alpha = objectFillAlpha(m, obj) ?? gsAlpha
    if (alpha <= IMAGE_MIN_ALPHA) return

    let cropBox: Rect | null = null
    if (clip !== null) {
      const visible = intersectRects(box, clip)
      if (visible === null) return
      const shrinks =
        visible.x0 - box.x0 > CLIP_SHRINK_MIN_PT ||
        visible.y0 - box.y0 > CLIP_SHRINK_MIN_PT ||
        box.x1 - visible.x1 > CLIP_SHRINK_MIN_PT ||
        box.y1 - visible.y1 > CLIP_SHRINK_MIN_PT

      const [ma, mb, mc, md] = composed
      const axisAligned = Math.abs(mb) + Math.abs(mc) < 1e-3 * (Math.abs(ma) + Math.abs(md))
      if (shrinks && axisAligned) cropBox = visible
    }
    if (skipBox !== undefined && skipBox(cropBox ?? box)) return
    const crop: CropWindow | null = cropBox
      ? {
          left: (cropBox.x0 - box.x0) / (box.x1 - box.x0),
          right: (box.x1 - cropBox.x1) / (box.x1 - box.x0),
          top: (box.y1 - cropBox.y1) / (box.y1 - box.y0),
          bottom: (cropBox.y0 - box.y0) / (box.y1 - box.y0),
        }
      : null
    const image = extractImagePayload(m, doc, page, obj, box, crop, alpha, rotation, mirror)
    if (image) images.push({ ...image, ...(cropBox ? { box: cropBox } : {}), z })
  }
  try {
    for (let i = skipBelowIndex; i < count; i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (obj) visit(obj, null, 0, i, null, 255)
    }
  } finally {
    m._free(f6)
  }
  return images
}

function imageFilters(m: PdfiumModule, obj: number): string[] {
  const count = m._FPDFImageObj_GetImageFilterCount(obj)
  const filters: string[] = []
  for (let i = 0; i < count; i++) {
    const needed = m._FPDFImageObj_GetImageFilter(obj, i, 0, 0)
    if (needed <= 0) continue
    withAlloc(m, needed, (buf) => {
      m._FPDFImageObj_GetImageFilter(obj, i, buf, needed)
      filters.push(utf8Decoder.decode(m.HEAPU8.subarray(buf, buf + needed - 1)))
    })
  }
  return filters
}

const ALPHA_OPAQUE_MIN = 250

function rgbaHasTransparency(rgba: Uint8Array): boolean {
  for (let i = 3; i < rgba.length; i += 4) {
    if (rgba[i]! < ALPHA_OPAQUE_MIN) return true
  }
  return false
}

const RERENDER_MAX_PX = 4096

const RERENDER_MIN_GAIN = 1.3

const RENDER_MAX_TOTAL_PX = 24_000_000

function renderImageObjRgba(
  m: PdfiumModule,
  doc: number,
  page: number,
  obj: number,
  scale: number,
): { rgba: Uint8Array; width: number; height: number } | null {

  const extents = withAlloc(m, 6 * 4, (f6) => {
    if (!m._FPDFPageObj_GetMatrix(obj, f6)) return null
    const v = m.HEAPF32.subarray(f6 >> 2, (f6 >> 2) + 6)
    return { w: Math.hypot(v[0]!, v[1]!), h: Math.hypot(v[2]!, v[3]!) }
  })
  if (extents !== null) {
    const outPx = extents.w * extents.h * scale * scale
    if (outPx > RENDER_MAX_TOTAL_PX) {
      scale = Math.sqrt(RENDER_MAX_TOTAL_PX / Math.max(1, extents.w * extents.h))
    }
  }
  const restore =
    scale !== 1
      ? withAlloc(m, 6 * 4, (f6) => {
          if (!m._FPDFPageObj_GetMatrix(obj, f6)) return null
          const base = f6 >> 2
          const orig = Array.from(m.HEAPF32.subarray(base, base + 6)) as number[]

          for (let i = 0; i < 4; i++) m.HEAPF32[base + i] = orig[i]! * scale
          m._FPDFPageObj_SetMatrix(obj, f6)
          return orig
        })
      : null
  try {
    const bitmap = m._FPDFImageObj_GetRenderedBitmap(doc, page, obj)
    if (!bitmap) return null
    try {
      return bitmapToRgba(m, bitmap)
    } finally {
      m._FPDFBitmap_Destroy(bitmap)
    }
  } finally {
    if (restore) {
      withAlloc(m, 6 * 4, (f6) => {
        const base = f6 >> 2
        for (let i = 0; i < 6; i++) m.HEAPF32[base + i] = restore[i]!
        m._FPDFPageObj_SetMatrix(obj, f6)
      })
    }
  }
}

export function jpegSofComponents(data: Uint8Array): number {
  if (data.length < 4 || data[0] !== 0xff || data[1] !== 0xd8) return 0
  let i = 2
  while (i + 3 < data.length) {
    if (data[i] !== 0xff) return 0
    const marker = data[i + 1]!
    if (marker === 0xd8 || (marker >= 0xd0 && marker <= 0xd7)) {
      i += 2
      continue
    }
    if (marker === 0xda || marker === 0xd9) return 0
    const len = (data[i + 2]! << 8) | data[i + 3]!
    if (len < 2) return 0
    const isSof =
      marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc
    if (isSof) return i + 9 < data.length ? data[i + 9]! : 0
    i += 2 + len
  }
  return 0
}

function tryRawJpeg(
  m: PdfiumModule,
  obj: number,
  box: Rect,
  naturalW: number,
  naturalH: number,
): ExtractedImage | null {
  const size = m._FPDFImageObj_GetImageDataRaw(obj, 0, 0)
  if (size <= 0 || naturalW <= 0 || naturalH <= 0) return null
  const data = withAlloc(m, size, (buf) => {
    m._FPDFImageObj_GetImageDataRaw(obj, buf, size)
    return Uint8Array.from(m.HEAPU8.subarray(buf, buf + size))
  })
  const components = jpegSofComponents(data)
  if (components !== 1 && components !== 3) return null
  return { box, data, mime: 'image/jpeg', pixelWidth: naturalW, pixelHeight: naturalH }
}

function extractImagePayload(
  m: PdfiumModule,
  doc: number,
  page: number,
  obj: number,
  box: Rect,
  crop: CropWindow | null = null,
  gsAlpha = 255,
  rotation = 0,
  mirror: Mirror = { x: false, y: false },
): ExtractedImage | null {
  const [naturalW, naturalH] = withAlloc(m, 8, (p) => {
    return m._FPDFImageObj_GetImagePixelSize(obj, p, p + 4)
      ? [m.HEAPU32[p >> 2]!, m.HEAPU32[(p >> 2) + 1]!]
      : [0, 0]
  })

  let px = renderImageObjRgba(m, doc, page, obj, 1)
  const transparent = px !== null && rgbaHasTransparency(px.rgba)

  const filters = imageFilters(m, obj)
  const needsSurgery =
    crop !== null || gsAlpha < IMAGE_OPAQUE_ALPHA || rotation !== 0 || mirror.x || mirror.y
  if (!transparent && !needsSurgery && filters.length === 1 && filters[0] === 'DCTDecode') {
    const raw = tryRawJpeg(m, obj, box, naturalW, naturalH)
    if (raw) return raw
  }

  if (!px) return null

  const gain = Math.max(naturalW / Math.max(1, px.width), naturalH / Math.max(1, px.height))
  if (gain > RERENDER_MIN_GAIN) {
    const scale = Math.min(
      gain,
      RERENDER_MAX_PX / Math.max(1, px.width),
      RERENDER_MAX_PX / Math.max(1, px.height),
    )
    if (scale > 1) px = renderImageObjRgba(m, doc, page, obj, scale) ?? px
  }
  if (mirror.x || mirror.y) px = mirrorRgba(px, mirror)
  if (crop !== null) {
    px = cropRgba(px, crop)
    if (!px) return null
  }
  if (gsAlpha < IMAGE_OPAQUE_ALPHA) {

    const rgba = px.rgba
    for (let i = 3; i < rgba.length; i += 4) rgba[i] = (rgba[i]! * gsAlpha + 127) >> 8
  }
  if (rotation !== 0) px = rotateRgbaQuarter(px, rotation)
  return {
    box,
    data: encodeRgbaPng(px.rgba, px.width, px.height),
    mime: 'image/png',
    pixelWidth: px.width,
    pixelHeight: px.height,
  }
}

type Matrix = [number, number, number, number, number, number]
const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0]

function composeMatrix(outer: Matrix, inner: Matrix): Matrix {
  const [oa, ob, oc, od, oe, of_] = outer
  const [ia, ib, ic, id, ie, if_] = inner
  return [
    oa * ia + oc * ib,
    ob * ia + od * ib,
    oa * ic + oc * id,
    ob * ic + od * id,
    oa * ie + oc * if_ + oe,
    ob * ie + od * if_ + of_,
  ]
}

function mapRectByMatrix(mat: Matrix, r: Rect): Rect {
  const [a, b, c, d, e, f] = mat
  const xs = [
    a * r.x0 + c * r.y0 + e,
    a * r.x1 + c * r.y0 + e,
    a * r.x0 + c * r.y1 + e,
    a * r.x1 + c * r.y1 + e,
  ]
  const ys = [
    b * r.x0 + d * r.y0 + f,
    b * r.x1 + d * r.y0 + f,
    b * r.x0 + d * r.y1 + f,
    b * r.x1 + d * r.y1 + f,
  ]
  return { x0: minOf(xs), y0: minOf(ys), x1: maxOf(xs), y1: maxOf(ys) }
}

function intersectRects(a: Rect, b: Rect): Rect | null {
  const x0 = Math.max(a.x0, b.x0)
  const y0 = Math.max(a.y0, b.y0)
  const x1 = Math.min(a.x1, b.x1)
  const y1 = Math.min(a.y1, b.y1)
  return x1 > x0 && y1 > y0 ? { x0, y0, x1, y1 } : null
}

function objectClipBox(m: PdfiumModule, obj: number): Rect | null {
  if (
    typeof m._FPDFPageObj_GetClipPath !== 'function' ||
    typeof m._FPDFClipPath_CountPaths !== 'function' ||
    typeof m._FPDFClipPath_CountPathSegments !== 'function' ||
    typeof m._FPDFClipPath_GetPathSegment !== 'function'
  ) {
    return null
  }
  const clip = m._FPDFPageObj_GetClipPath(obj)
  if (!clip) return null
  const paths = m._FPDFClipPath_CountPaths(clip)
  if (paths <= 0) return null
  return withAlloc(m, 2 * 4, (f2) => {
    let box: Rect | null = null
    for (let p = 0; p < paths; p++) {
      const segs = m._FPDFClipPath_CountPathSegments!(clip, p)
      if (segs <= 0) return null
      let x0 = Infinity
      let y0 = Infinity
      let x1 = -Infinity
      let y1 = -Infinity
      for (let s = 0; s < segs; s++) {
        const seg = m._FPDFClipPath_GetPathSegment!(clip, p, s)
        if (!seg || !m._FPDFPathSegment_GetPoint(seg, f2, f2 + 4)) continue
        const px = m.HEAPF32[f2 >> 2]!
        const py = m.HEAPF32[(f2 >> 2) + 1]!
        if (px < x0) x0 = px
        if (py < y0) y0 = py
        if (px > x1) x1 = px
        if (py > y1) y1 = py
      }
      if (x0 > x1) return null
      box = box === null ? { x0, y0, x1, y1 } : intersectRects(box, { x0, y0, x1, y1 })
      if (box === null) return { x0: 0, y0: 0, x1: 0, y1: 0 }
    }
    return box
  })
}

function objectFillAlpha(m: PdfiumModule, obj: number): number | null {
  return withAlloc(m, 4 * 4, (u4) =>
    m._FPDFPageObj_GetFillColor(obj, u4, u4 + 4, u4 + 8, u4 + 12)
      ? m.HEAPU32[(u4 >> 2) + 3]!
      : null,
  )
}

const IMAGE_MIN_ALPHA = 20

const IMAGE_OPAQUE_ALPHA = 250

const CLIP_SHRINK_MIN_PT = 1

interface CropWindow {
  left: number
  top: number
  right: number
  bottom: number
}

export function rotateRgbaQuarter(
  px: { rgba: Uint8Array; width: number; height: number },
  turns: number,
): { rgba: Uint8Array; width: number; height: number } {
  const t = ((turns % 4) + 4) % 4
  if (t === 0) return px
  const { width: w, height: h, rgba } = px
  const ow = t === 2 ? w : h
  const oh = t === 2 ? h : w
  const out = new Uint8Array(rgba.length)
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const ox = t === 1 ? h - 1 - y : t === 2 ? w - 1 - x : y
      const oy = t === 1 ? x : t === 2 ? h - 1 - y : w - 1 - x
      const si = (y * w + x) * 4
      const di = (oy * ow + ox) * 4
      out[di] = rgba[si]!
      out[di + 1] = rgba[si + 1]!
      out[di + 2] = rgba[si + 2]!
      out[di + 3] = rgba[si + 3]!
    }
  }
  return { rgba: out, width: ow, height: oh }
}

export interface Mirror {
  x: boolean
  y: boolean
}

const NO_MIRROR: Mirror = { x: false, y: false }

export function mirrorBetweenFrames(own: Matrix, composed: Matrix): Mirror {
  const aligned = (mt: Matrix) =>
    Math.abs(mt[1]) + Math.abs(mt[2]) < 1e-3 * (Math.abs(mt[0]) + Math.abs(mt[3]))
  if (!aligned(own) || !aligned(composed)) return NO_MIRROR
  return { x: own[0] * composed[0] < 0, y: own[3] * composed[3] < 0 }
}

export function mirrorRgba(
  px: { rgba: Uint8Array; width: number; height: number },
  mirror: Mirror,
): { rgba: Uint8Array; width: number; height: number } {
  if (!mirror.x && !mirror.y) return px
  const { width: w, height: h, rgba } = px
  const out = new Uint8Array(rgba.length)
  for (let y = 0; y < h; y++) {
    const sy = mirror.y ? h - 1 - y : y
    if (!mirror.x) {
      out.set(rgba.subarray(sy * w * 4, (sy + 1) * w * 4), y * w * 4)
      continue
    }
    for (let x = 0; x < w; x++) {
      const si = (sy * w + (w - 1 - x)) * 4
      const di = (y * w + x) * 4
      out[di] = rgba[si]!
      out[di + 1] = rgba[si + 1]!
      out[di + 2] = rgba[si + 2]!
      out[di + 3] = rgba[si + 3]!
    }
  }
  return { rgba: out, width: w, height: h }
}

export function cropRgba(
  px: { rgba: Uint8Array; width: number; height: number },
  crop: CropWindow,
): { rgba: Uint8Array; width: number; height: number } | null {
  const x0 = Math.max(0, Math.min(px.width, Math.round(crop.left * px.width)))
  const x1 = Math.max(0, Math.min(px.width, Math.round((1 - crop.right) * px.width)))
  const y0 = Math.max(0, Math.min(px.height, Math.round(crop.top * px.height)))
  const y1 = Math.max(0, Math.min(px.height, Math.round((1 - crop.bottom) * px.height)))
  const w = x1 - x0
  const h = y1 - y0
  if (w <= 0 || h <= 0) return null
  const rgba = new Uint8Array(w * h * 4)
  for (let y = 0; y < h; y++) {
    const src = ((y0 + y) * px.width + x0) * 4
    rgba.set(px.rgba.subarray(src, src + w * 4), y * w * 4)
  }
  return { rgba, width: w, height: h }
}

const FORM_RECURSION_MAX = 4

function readPaths(m: PdfiumModule, page: number, skipBelowIndex = 0): RawPath[] {
  const paths: RawPath[] = []
  const count = m._FPDFPage_CountObjects(page)

  const f6 = m._malloc(6 * 4)
  const u4 = m._malloc(4 * 4)

  const readMatrix = (obj: number): Matrix => {
    if (!m._FPDFPageObj_GetMatrix(obj, f6)) return IDENTITY
    const base = f6 >> 2
    return [
      m.HEAPF32[base]!,
      m.HEAPF32[base + 1]!,
      m.HEAPF32[base + 2]!,
      m.HEAPF32[base + 3]!,
      m.HEAPF32[base + 4]!,
      m.HEAPF32[base + 5]!,
    ]
  }

  const visit = (
    obj: number,
    parent: Matrix,
    depth: number,
    z: number,
    clip: Rect | null,
  ): void => {
    const type = m._FPDFPageObj_GetType(obj)

    const ownClip = objectClipBox(m, obj)
    if (ownClip) {
      const mapped = mapRectByMatrix(parent, ownClip)
      clip = clip === null ? mapped : intersectRects(clip, mapped)
      if (clip === null) return
    }
    if (type === FPDF_PAGEOBJ_FORM) {
      if (
        depth >= FORM_RECURSION_MAX ||
        typeof m._FPDFFormObj_CountObjects !== 'function' ||
        typeof m._FPDFFormObj_GetObject !== 'function'
      ) {
        return
      }

      const formMatrix = composeMatrix(parent, readMatrix(obj))
      const children = m._FPDFFormObj_CountObjects(obj)
      for (let i = 0; i < children; i++) {
        const child = m._FPDFFormObj_GetObject!(obj, i)
        if (child) visit(child, formMatrix, depth + 1, z, clip)
      }
      return
    }
    if (type !== FPDF_PAGEOBJ_PATH) return

    let filled = false
    let stroked = false
    if (m._FPDFPath_GetDrawMode(obj, u4, u4 + 4)) {
      filled = (m.HEAPU32[u4 >> 2]! | 0) !== 0
      stroked = m.HEAPU32[(u4 >> 2) + 1]! !== 0
    }
    if (!filled && !stroked) return

    const [ma, mb, mc, md, me, mf] = composeMatrix(parent, readMatrix(obj))

    const readColor = (fn: (o: number, r: number, g: number, b: number, a: number) => number) => {
      if (!fn(obj, u4, u4 + 4, u4 + 8, u4 + 12)) return '000000'
      return toHexColor(m.HEAPU32[u4 >> 2]!, m.HEAPU32[(u4 >> 2) + 1]!, m.HEAPU32[(u4 >> 2) + 2]!)
    }
    let fillAlpha = 255
    const fillColor = (() => {
      if (!m._FPDFPageObj_GetFillColor(obj, u4, u4 + 4, u4 + 8, u4 + 12)) return '000000'
      fillAlpha = m.HEAPU32[(u4 >> 2) + 3]!
      return toHexColor(m.HEAPU32[u4 >> 2]!, m.HEAPU32[(u4 >> 2) + 1]!, m.HEAPU32[(u4 >> 2) + 2]!)
    })()
    const strokeColor = readColor(m._FPDFPageObj_GetStrokeColor.bind(m))
    let strokeWidth = 1
    if (m._FPDFPageObj_GetStrokeWidth(obj, f6)) strokeWidth = m.HEAPF32[f6 >> 2]!

    strokeWidth *= Math.sqrt(Math.abs(ma * md - mb * mc)) || 1

    const subpaths: RawSubpath[] = []
    let current: RawSubpath | null = null
    const segCount = m._FPDFPath_CountSegments(obj)
    for (let s = 0; s < segCount; s++) {
      const seg = m._FPDFPath_GetPathSegment(obj, s)
      if (!seg) continue
      const type = m._FPDFPathSegment_GetType(seg)
      if (!m._FPDFPathSegment_GetPoint(seg, f6, f6 + 4)) continue
      const px = m.HEAPF32[f6 >> 2]!
      const py = m.HEAPF32[(f6 >> 2) + 1]!
      const point = { x: ma * px + mc * py + me, y: mb * px + md * py + mf }
      if (type === FPDF_SEGMENT_MOVETO || !current) {
        current = { points: [point], closed: false, hasCurves: false, lineTo: [false] }
        subpaths.push(current)
      } else {
        current.points.push(point)
        current.lineTo!.push(type !== FPDF_SEGMENT_BEZIERTO && type !== FPDF_SEGMENT_MOVETO)
        if (type === FPDF_SEGMENT_BEZIERTO) current.hasCurves = true
      }
      if (m._FPDFPathSegment_GetClose(seg)) current.closed = true
    }
    if (subpaths.length === 0) return
    paths.push({
      subpaths,
      filled,
      stroked,
      fillColor,
      strokeColor,
      strokeWidth,
      fillAlpha,
      z,
      ...(depth > 0 ? { fromForm: true } : {}),
      ...(clip !== null ? { clipBox: clip } : {}),
    })
  }

  try {
    for (let i = skipBelowIndex; i < count; i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (obj) visit(obj, IDENTITY, 0, i, null)
    }
  } finally {
    m._free(f6)
    m._free(u4)
  }
  return paths
}

const OCR_OVERLAY_MIN_CHARS = 20

const TEXT_LOST_MIN_CHARS = 10

const OCR_OVERLAY_MIN_SHARE = 0.8

const OCR_SCAN_IMAGE_COVER = 0.8

const OCR_BOX_MIN_H_RATIO = 0.3

const OCR_MIN_FONT_SIZE = 2

const OCR_BOX_EM_RATIO = 0.72

const OCR_GRAPHICS_MIN_TILES = 3

function pageCoveringImageStats(
  m: PdfiumModule,
  page: number,
  widthPt: number,
  heightPt: number,
): { count: number; topIndex: number } {
  const pageArea = widthPt * heightPt
  if (pageArea <= 0) return { count: 0, topIndex: -1 }
  return withAlloc(m, 16, (f4) => {
    const total = m._FPDFPage_CountObjects(page)
    let count = 0
    let topIndex = -1
    for (let i = 0; i < total; i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (m._FPDFPageObj_GetType(obj) !== FPDF_PAGEOBJ_IMAGE) continue
      if (!m._FPDFPageObj_GetBounds(obj, f4, f4 + 4, f4 + 8, f4 + 12)) continue
      const w = Math.min(m.HEAPF32[(f4 >> 2) + 2]!, widthPt) - Math.max(m.HEAPF32[f4 >> 2]!, 0)
      const h =
        Math.min(m.HEAPF32[(f4 >> 2) + 3]!, heightPt) - Math.max(m.HEAPF32[(f4 >> 2) + 1]!, 0)
      if (w > 0 && h > 0 && (w * h) / pageArea >= OCR_SCAN_IMAGE_COVER) {
        count++
        topIndex = i
      }
    }
    return { count, topIndex }
  })
}

function recoverOcrOverlay(
  m: PdfiumModule,
  page: number,
  chars: PdfChar[],
  widthPt: number,
  heightPt: number,
): boolean {
  const body = chars.filter((c) => !c.isGenerated && !isWhitespaceCode(c.code))
  if (body.length < OCR_OVERLAY_MIN_CHARS) return false
  const invisible = body.filter((c) => c.invisible).length
  if (invisible / body.length < OCR_OVERLAY_MIN_SHARE) return false
  if (pageCoveringImageStats(m, page, widthPt, heightPt).count === 0) return false

  for (const c of chars) {
    if (c.invisible) delete c.invisible
    if (isWhitespaceCode(c.code)) continue
    const boxH = c.box.y1 - c.box.y0
    if (c.fontSize < OCR_MIN_FONT_SIZE && boxH >= OCR_MIN_FONT_SIZE) {
      c.fontSize = boxH / OCR_BOX_EM_RATIO
    } else if (c.fontSize >= OCR_MIN_FONT_SIZE && boxH < OCR_BOX_MIN_H_RATIO * c.fontSize) {

      c.box = {
        x0: c.box.x0,
        x1: c.box.x1,
        y0: c.originY - 0.2 * c.fontSize,
        y1: c.originY + 0.8 * c.fontSize,
      }
      c.looseBox = c.box
    }
  }
  return true
}

const BG_LAYER_DIM_COVER = 0.9

const BG_EXT_DIM_COVER = 0.96

const BG_RENDER_SCALE = 1.5

const BG_FILL_MIN_ALPHA = 128

const BG_FILL_WHITE_MIN = 0xf2

const OVERLAY_TRANSPARENT_SHARE = 0.5

function imageTransparentShare(m: PdfiumModule, doc: number, page: number, obj: number): number {
  const px = renderImageObjRgba(m, doc, page, obj, 1)
  if (!px) return 0
  let transparent = 0
  let sampled = 0
  for (let i = 3; i < px.rgba.length; i += 16) {
    sampled++
    if (px.rgba[i]! < ALPHA_OPAQUE_MIN) transparent++
  }
  return sampled > 0 ? transparent / sampled : 0
}

const BG_FORM_MAX_TEXT_OBJS = 10

function formBgProfile(
  m: PdfiumModule,
  form: number,
  depth = 0,
): { paints: number; textHandles: number[] } | null {
  if (
    depth > 3 ||
    typeof m._FPDFFormObj_CountObjects !== 'function' ||
    typeof m._FPDFFormObj_GetObject !== 'function'
  ) {
    return null
  }
  const children = m._FPDFFormObj_CountObjects(form)
  if (children === 0 || children > 64) return null
  let paints = 0
  const textHandles: number[] = []
  for (let i = 0; i < children; i++) {
    const child = m._FPDFFormObj_GetObject(form, i)
    if (!child) return null
    const type = m._FPDFPageObj_GetType(child)
    if (type === FPDF_PAGEOBJ_TEXT) {
      textHandles.push(child)
      if (textHandles.length > BG_FORM_MAX_TEXT_OBJS) return null
    } else if (type === FPDF_PAGEOBJ_FORM) {
      const sub = formBgProfile(m, child, depth + 1)
      if (sub === null) return null
      paints += sub.paints
      textHandles.push(...sub.textHandles)
      if (textHandles.length > BG_FORM_MAX_TEXT_OBJS) return null
    } else {
      paints++
    }
  }
  return paints > 0 ? { paints, textHandles } : null
}

function detectBackgroundStack(
  m: PdfiumModule,
  doc: number,
  page: number,
  widthPt: number,
  heightPt: number,
  contentBox: Rect | null,
): {
  count: number
  rasterIndices: number[]
  formTextHandles: Set<number>

  suspectOnly: boolean
} {
  const total = m._FPDFPage_CountObjects(page)
  const pageBox: Rect = { x0: 0, y0: 0, x1: widthPt, y1: heightPt }
  const rasterIndices: number[] = []
  const formTextHandles = new Set<number>()
  let count = 0
  let sureCount = 0
  let inPrefix = true
  withAlloc(m, 4 * 4, (f4) => {
    for (let i = 0; i < total; i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      const type = m._FPDFPageObj_GetType(obj)

      if (type === FPDF_PAGEOBJ_PATH && !pathPaintsInk(m, obj, f4)) continue

      const formProfile = type === FPDF_PAGEOBJ_FORM && inPrefix ? formBgProfile(m, obj) : null
      const isPaint =
        type === FPDF_PAGEOBJ_PATH || type === FPDF_PAGEOBJ_IMAGE || type === FPDF_PAGEOBJ_SHADING
      if (
        (!isPaint && formProfile === null) ||
        !m._FPDFPageObj_GetBounds(obj, f4, f4 + 4, f4 + 8, f4 + 12)
      ) {
        inPrefix = false
        continue
      }
      const bounds: Rect = {
        x0: m.HEAPF32[f4 >> 2]!,
        y0: m.HEAPF32[(f4 >> 2) + 1]!,
        x1: m.HEAPF32[(f4 >> 2) + 2]!,
        y1: m.HEAPF32[(f4 >> 2) + 3]!,
      }
      const cover = inPrefix ? BG_LAYER_DIM_COVER : BG_EXT_DIM_COVER

      if (
        !coversBox(bounds, pageBox, cover) &&
        !(contentBox !== null && coversBox(bounds, contentBox, cover))
      ) {
        inPrefix = false
        continue
      }

      if (
        !inPrefix &&
        type === FPDF_PAGEOBJ_IMAGE &&
        imageTransparentShare(m, doc, page, obj) > OVERLAY_TRANSPARENT_SHARE
      ) {
        continue
      }
      const sureRaster = type !== FPDF_PAGEOBJ_PATH || pathIsColoredFill(m, obj, f4)

      const suspect = !sureRaster && inPrefix && pathIsOpaqueFill(m, obj, f4)
      const raster = sureRaster || suspect

      if (inPrefix || raster || rasterIndices.length > 0) count = i + 1
      if (raster) {
        rasterIndices.push(i)
        if (sureRaster) sureCount++
      }
      if (formProfile !== null && raster) {
        for (const h of formProfile.textHandles) formTextHandles.add(h)
      }
    }
  })
  return { count, rasterIndices, formTextHandles, suspectOnly: sureCount === 0 }
}

function pageContentBox(
  m: PdfiumModule,
  page: number,
  widthPt: number,
  heightPt: number,
): Rect | null {
  const total = m._FPDFPage_CountObjects(page)
  const boxes: Rect[] = []
  const fills: Rect[] = []
  withAlloc(m, 4 * 4, (f4) => {
    for (let i = 0; i < total; i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (!obj) continue
      const type = m._FPDFPageObj_GetType(obj)
      const isPath = type === FPDF_PAGEOBJ_PATH
      if (isPath && !pathPaintsInk(m, obj, f4)) continue
      if (!m._FPDFPageObj_GetBounds(obj, f4, f4 + 4, f4 + 8, f4 + 12)) continue
      const box: Rect = {
        x0: m.HEAPF32[f4 >> 2]!,
        y0: m.HEAPF32[(f4 >> 2) + 1]!,
        x1: m.HEAPF32[(f4 >> 2) + 2]!,
        y1: m.HEAPF32[(f4 >> 2) + 3]!,
      }
      if (box.x1 <= box.x0 || box.y1 <= box.y0) continue
      boxes.push(box)
      if (isPath && pathIsOpaqueFill(m, obj, f4)) fills.push(box)
    }
  })

  for (const f of fills) {
    const box = printContentBox(f, boxes, widthPt, heightPt)
    if (box) return box
  }
  return null
}

const PATTERN_FALLBACK_CHANNELS = new Set([0xff, 0xbf])

const PATTERN_MIN_AREA_PT2 = 400

const PATTERN_MIN_DIM_PT = 12

const PATTERN_PROBE_PX = 24

const PATTERN_COLOR_TOL = 24

const PATTERN_PROBE_MIN_ALPHA = 8

const PATTERN_PROBE_MIN_COVER = 0.05

const PATTERN_MAX_PROBES = 48
const PATTERN_RENDER_SCALE = 1.5
const PATTERN_RENDER_MAX_PX = 4_000_000

function renderObjectAloneRgba(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  index: number,
  region: Rect,
  scale: number,
): { rgba: Uint8Array; width: number; height: number } | null {
  const page = m._FPDF_LoadPage(doc, pageIndex)
  if (!page) return null
  try {
    const total = m._FPDFPage_CountObjects(page)
    for (let i = total - 1; i >= 0; i--) {
      if (i === index) continue
      const obj = m._FPDFPage_GetObject(page, i)
      if (obj && m._FPDFPage_RemoveObject(page, obj)) m._FPDFPageObj_Destroy(obj)
    }
    const pageWidthPt = m._FPDF_GetPageWidthF(page)
    const pageHeightPt = m._FPDF_GetPageHeightF(page)
    const width = Math.max(1, Math.round((region.x1 - region.x0) * scale))
    const height = Math.max(1, Math.round((region.y1 - region.y0) * scale))
    const bitmap = m._FPDFBitmap_Create(width, height, 1)
    if (!bitmap) return null
    try {
      m._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0x00000000)
      m._FPDF_RenderPageBitmap(
        bitmap,
        page,
        Math.round(-region.x0 * scale),
        Math.round(-(pageHeightPt - region.y1) * scale),
        Math.round(pageWidthPt * scale),
        Math.round(pageHeightPt * scale),
        0,
        0,
      )
      return bitmapToRgba(m, bitmap)
    } finally {
      m._FPDFBitmap_Destroy(bitmap)
    }
  } finally {
    m._FPDF_ClosePage(page)
  }
}

function probeVerdict(px: { rgba: Uint8Array }, channel: number): 'flat' | 'pattern' | 'invisible' {
  let covered = 0
  let sampled = 0
  let off = false
  for (let i = 0; i < px.rgba.length; i += 4) {
    sampled++

    if (px.rgba[i + 3]! < PATTERN_PROBE_MIN_ALPHA) continue
    covered++
    if (
      Math.abs(px.rgba[i]! - channel) > PATTERN_COLOR_TOL ||
      Math.abs(px.rgba[i + 1]! - channel) > PATTERN_COLOR_TOL ||
      Math.abs(px.rgba[i + 2]! - channel) > PATTERN_COLOR_TOL
    ) {
      off = true
    }
  }
  if (sampled === 0 || covered / sampled < PATTERN_PROBE_MIN_COVER) return 'invisible'
  return off ? 'pattern' : 'flat'
}

function readPatternFills(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  page: number,
  widthPt: number,
  heightPt: number,
  skipBelowIndex: number,
): { images: ExtractedImage[]; consumed: Set<number> } {
  const images: ExtractedImage[] = []
  const consumed = new Set<number>()
  const total = m._FPDFPage_CountObjects(page)
  const candidates: { index: number; box: Rect; channel: number }[] = []
  withAlloc(m, 4 * 4, (u4) => {
    for (let i = skipBelowIndex; i < total; i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (!obj || m._FPDFPageObj_GetType(obj) !== FPDF_PAGEOBJ_PATH) continue
      if (!m._FPDFPath_GetDrawMode(obj, u4, u4 + 4) || (m.HEAPU32[u4 >> 2]! | 0) === 0) continue
      if (!m._FPDFPageObj_GetFillColor(obj, u4, u4 + 4, u4 + 8, u4 + 12)) continue
      const r = m.HEAPU32[u4 >> 2]!
      const g = m.HEAPU32[(u4 >> 2) + 1]!
      const b = m.HEAPU32[(u4 >> 2) + 2]!
      const a = m.HEAPU32[(u4 >> 2) + 3]!
      if (r !== g || g !== b || !PATTERN_FALLBACK_CHANNELS.has(r) || a <= IMAGE_MIN_ALPHA) continue
      if (!m._FPDFPageObj_GetBounds(obj, u4, u4 + 4, u4 + 8, u4 + 12)) continue
      const box: Rect = {
        x0: Math.max(0, m.HEAPF32[u4 >> 2]!),
        y0: Math.max(0, m.HEAPF32[(u4 >> 2) + 1]!),
        x1: Math.min(widthPt, m.HEAPF32[(u4 >> 2) + 2]!),
        y1: Math.min(heightPt, m.HEAPF32[(u4 >> 2) + 3]!),
      }
      const w = box.x1 - box.x0
      const h = box.y1 - box.y0
      if (w < PATTERN_MIN_DIM_PT || h < PATTERN_MIN_DIM_PT || w * h < PATTERN_MIN_AREA_PT2) continue
      candidates.push({ index: i, box, channel: r })
    }
  })
  if (candidates.length === 0) return { images, consumed }
  candidates.sort((p, q) => rectArea(q.box) - rectArea(p.box))
  for (const c of candidates.slice(0, PATTERN_MAX_PROBES)) {
    const w = c.box.x1 - c.box.x0
    const h = c.box.y1 - c.box.y0
    const probe = renderObjectAloneRgba(
      m,
      doc,
      pageIndex,
      c.index,
      c.box,
      PATTERN_PROBE_PX / Math.max(w, h),
    )
    if (!probe) continue
    const verdict = probeVerdict(probe, c.channel)
    if (process.env['PDF2DOCX_DEBUG_PATTERN'] !== undefined) {
      console.error(
        `[pattern] page ${pageIndex + 1} obj ${c.index} box ${JSON.stringify(c.box)} ch ${c.channel} → ${verdict}`,
      )
    }
    if (verdict === 'invisible') {
      consumed.add(c.index)
      continue
    }

    if (verdict === 'flat' && c.channel !== 0xbf) continue
    const scale = Math.min(PATTERN_RENDER_SCALE, Math.sqrt(PATTERN_RENDER_MAX_PX / (w * h)))
    const px = renderObjectAloneRgba(m, doc, pageIndex, c.index, c.box, scale)
    if (!px) continue
    consumed.add(c.index)
    images.push({
      box: c.box,
      data: encodeRgbaPng(px.rgba, px.width, px.height),
      mime: 'image/png',
      pixelWidth: px.width,
      pixelHeight: px.height,
      z: c.index,
      synthetic: true,
    })
  }
  return { images, consumed }
}

function buriedTextObjects(m: PdfiumModule, page: number, stackCount: number): Set<number> {
  const handles = new Set<number>()
  for (let i = 0; i < stackCount; i++) {
    const obj = m._FPDFPage_GetObject(page, i)
    if (obj && m._FPDFPageObj_GetType(obj) === FPDF_PAGEOBJ_TEXT) handles.add(obj)
  }
  return handles
}

function pathIsColoredFill(m: PdfiumModule, obj: number, scratch16: number): boolean {
  if (!pathIsOpaqueFill(m, obj, scratch16)) return false
  const r = m.HEAPU32[scratch16 >> 2]!
  const g = m.HEAPU32[(scratch16 >> 2) + 1]!
  const b = m.HEAPU32[(scratch16 >> 2) + 2]!
  return r < BG_FILL_WHITE_MIN || g < BG_FILL_WHITE_MIN || b < BG_FILL_WHITE_MIN
}

function pathPaintsInk(m: PdfiumModule, obj: number, scratch16: number): boolean {
  if (!m._FPDFPath_GetDrawMode(obj, scratch16, scratch16 + 4)) return false
  const filled = (m.HEAPU32[scratch16 >> 2]! | 0) !== 0
  const stroked = (m.HEAPU32[(scratch16 >> 2) + 1]! | 0) !== 0
  if (
    filled &&
    m._FPDFPageObj_GetFillColor(obj, scratch16, scratch16 + 4, scratch16 + 8, scratch16 + 12) &&
    m.HEAPU32[(scratch16 >> 2) + 3]! > 0
  ) {
    return true
  }
  if (
    stroked &&
    m._FPDFPageObj_GetStrokeColor(obj, scratch16, scratch16 + 4, scratch16 + 8, scratch16 + 12) &&
    m.HEAPU32[(scratch16 >> 2) + 3]! > 0
  ) {
    return true
  }
  return false
}

function pathIsOpaqueFill(m: PdfiumModule, obj: number, scratch16: number): boolean {
  if (!m._FPDFPath_GetDrawMode(obj, scratch16, scratch16 + 4)) return false
  if ((m.HEAPU32[scratch16 >> 2]! | 0) === 0) return false
  if (!m._FPDFPageObj_GetFillColor(obj, scratch16, scratch16 + 4, scratch16 + 8, scratch16 + 12)) {
    return false
  }
  return m.HEAPU32[(scratch16 >> 2) + 3]! >= BG_FILL_MIN_ALPHA
}

const BG_RENDER_WHITE_MIN = 0xf2

function rgbaIsNearWhite(rgba: Uint8Array): boolean {
  for (let i = 0; i < rgba.length; i += 16) {
    if (
      rgba[i]! < BG_RENDER_WHITE_MIN ||
      rgba[i + 1]! < BG_RENDER_WHITE_MIN ||
      rgba[i + 2]! < BG_RENDER_WHITE_MIN
    ) {
      return false
    }
  }
  return true
}

function renderPageBackground(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  stackCount: number,
): PageRender | null {
  const page = m._FPDF_LoadPage(doc, pageIndex)
  if (!page) return null
  try {
    const total = m._FPDFPage_CountObjects(page)
    for (let i = total - 1; i >= stackCount; i--) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (obj && m._FPDFPage_RemoveObject(page, obj)) m._FPDFPageObj_Destroy(obj)
    }
    const width = Math.max(1, Math.round(m._FPDF_GetPageWidthF(page) * BG_RENDER_SCALE))
    const height = Math.max(1, Math.round(m._FPDF_GetPageHeightF(page) * BG_RENDER_SCALE))
    const bitmap = m._FPDFBitmap_Create(width, height, 0)
    if (!bitmap) return null
    try {
      m._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)
      m._FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, 0)
      const px = bitmapToRgba(m, bitmap)
      if (!px || rgbaIsNearWhite(px.rgba)) return null
      return {
        data: encodeRgbaPng(px.rgba, px.width, px.height),
        mime: 'image/png',
        pixelWidth: px.width,
        pixelHeight: px.height,
      }
    } finally {
      m._FPDFBitmap_Destroy(bitmap)
    }
  } finally {
    m._FPDF_ClosePage(page)
  }
}

export function renderPagePng(m: PdfiumModule, page: number, scale: number): PageRender | null {
  const width = Math.max(1, Math.round(m._FPDF_GetPageWidthF(page) * scale))
  const height = Math.max(1, Math.round(m._FPDF_GetPageHeightF(page) * scale))
  const bitmap = m._FPDFBitmap_Create(width, height, 0)
  if (!bitmap) return null
  try {
    m._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)
    m._FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, 0)
    const px = bitmapToRgba(m, bitmap)
    if (!px) return null
    return {
      data: encodeRgbaPng(px.rgba, px.width, px.height),
      mime: 'image/png',
      pixelWidth: px.width,
      pixelHeight: px.height,
    }
  } finally {
    m._FPDFBitmap_Destroy(bitmap)
  }
}

export function renderPageRegionPng(
  m: PdfiumModule,
  page: number,
  region: Rect,
  scale: number,
  dpi?: number,
): PageRender | null {
  const pageWidthPt = m._FPDF_GetPageWidthF(page)
  const pageHeightPt = m._FPDF_GetPageHeightF(page)
  const width = Math.max(1, Math.round((region.x1 - region.x0) * scale))
  const height = Math.max(1, Math.round((region.y1 - region.y0) * scale))
  const bitmap = m._FPDFBitmap_Create(width, height, 0)
  if (!bitmap) return null
  try {
    m._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)

    m._FPDF_RenderPageBitmap(
      bitmap,
      page,
      Math.round(-region.x0 * scale),
      Math.round(-(pageHeightPt - region.y1) * scale),
      Math.round(pageWidthPt * scale),
      Math.round(pageHeightPt * scale),
      0,
      0,
    )
    const px = bitmapToRgba(m, bitmap)
    if (!px) return null
    return {
      data: encodeRgbaPng(px.rgba, px.width, px.height, dpi),
      mime: 'image/png',
      pixelWidth: px.width,
      pixelHeight: px.height,
    }
  } finally {
    m._FPDFBitmap_Destroy(bitmap)
  }
}

const DECOR_SHADING_MAX_COVER = 0.85

const DECOR_SHADING_MIN_DIM_PT = 2
const DECOR_RENDER_SCALE = 2

function readShadingDecor(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  widthPt: number,
  heightPt: number,
  stackSkip: number,
  vectorRegions: readonly Rect[],
  rotation: number,
  dx: number,
  dy: number,
): ExtractedImage[] {
  const page = m._FPDF_LoadPage(doc, pageIndex)
  if (!page) return []
  try {
    const total = m._FPDFPage_CountObjects(page)
    const keep = new Map<number, Rect>()
    const toDisplay =
      rotation === 1 || rotation === 2 || rotation === 3
        ? rotateToDisplay(rotation, widthPt, heightPt)
        : null
    withAlloc(m, 4 * 4, (f4) => {
      for (let i = stackSkip; i < total; i++) {
        const obj = m._FPDFPage_GetObject(page, i)
        if (!obj || m._FPDFPageObj_GetType(obj) !== FPDF_PAGEOBJ_SHADING) continue
        if (!m._FPDFPageObj_GetBounds(obj, f4, f4 + 4, f4 + 8, f4 + 12)) continue
        const rawBox: Rect = {
          x0: m.HEAPF32[f4 >> 2]!,
          y0: m.HEAPF32[(f4 >> 2) + 1]!,
          x1: m.HEAPF32[(f4 >> 2) + 2]!,
          y1: m.HEAPF32[(f4 >> 2) + 3]!,
        }
        shiftRect(rawBox, dx, dy)
        toDisplay?.rect(rawBox)
        const box: Rect = {
          x0: Math.max(0, rawBox.x0),
          y0: Math.max(0, rawBox.y0),
          x1: Math.min(widthPt, rawBox.x1),
          y1: Math.min(heightPt, rawBox.y1),
        }
        const w = box.x1 - box.x0
        const h = box.y1 - box.y0
        if (w < DECOR_SHADING_MIN_DIM_PT || h < DECOR_SHADING_MIN_DIM_PT) continue
        if (w * h >= DECOR_SHADING_MAX_COVER * widthPt * heightPt) continue
        const cx = (box.x0 + box.x1) / 2
        const cy = (box.y0 + box.y1) / 2

        if (vectorRegions.some((v) => cx >= v.x0 && cx <= v.x1 && cy >= v.y0 && cy <= v.y1)) {
          continue
        }
        keep.set(i, box)
      }
    })
    if (keep.size === 0) return []

    for (let i = total - 1; i >= 0; i--) {
      if (keep.has(i)) continue
      const obj = m._FPDFPage_GetObject(page, i)
      if (obj && m._FPDFPage_RemoveObject(page, obj)) m._FPDFPageObj_Destroy(obj)
    }
    const bw = Math.max(1, Math.round(widthPt * DECOR_RENDER_SCALE))
    const bh = Math.max(1, Math.round(heightPt * DECOR_RENDER_SCALE))
    const bitmap = m._FPDFBitmap_Create(bw, bh, 1)
    if (!bitmap) return []
    try {
      m._FPDFBitmap_FillRect(bitmap, 0, 0, bw, bh, 0x00000000)
      m._FPDF_RenderPageBitmap(bitmap, page, 0, 0, bw, bh, 0, 0)
      const px = bitmapToRgba(m, bitmap)
      if (!px) return []
      const out: ExtractedImage[] = []
      for (const [z, box] of keep) {

        const cx0 = Math.max(0, Math.floor(box.x0 * DECOR_RENDER_SCALE))
        const cy0 = Math.max(0, Math.floor((heightPt - box.y1) * DECOR_RENDER_SCALE))
        const cw = Math.min(
          px.width - cx0,
          Math.max(1, Math.ceil((box.x1 - box.x0) * DECOR_RENDER_SCALE)),
        )
        const ch = Math.min(
          px.height - cy0,
          Math.max(1, Math.ceil((box.y1 - box.y0) * DECOR_RENDER_SCALE)),
        )
        if (cw <= 0 || ch <= 0) continue
        const rgba = new Uint8Array(cw * ch * 4)
        for (let y = 0; y < ch; y++) {
          const src = ((cy0 + y) * px.width + cx0) * 4
          rgba.set(px.rgba.subarray(src, src + cw * 4), y * cw * 4)
        }
        out.push({
          box,
          data: encodeRgbaPng(rgba, cw, ch),
          mime: 'image/png',
          pixelWidth: cw,
          pixelHeight: ch,
          z,
        })
      }
      return out
    } finally {
      m._FPDFBitmap_Destroy(bitmap)
    }
  } finally {
    m._FPDF_ClosePage(page)
  }
}

export function renderPageByIndexPng(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  scale: number,
): PageRender | null {
  const page = m._FPDF_LoadPage(doc, pageIndex)
  if (!page) return null
  try {
    return renderPagePng(m, page, scale)
  } finally {
    m._FPDF_ClosePage(page)
  }
}

type FormProfile = 'empty' | 'text' | 'paint' | 'mixed'

function formTextProfile(m: PdfiumModule, form: number, depth = 0): FormProfile {
  if (
    depth > 3 ||
    typeof m._FPDFFormObj_CountObjects !== 'function' ||
    typeof m._FPDFFormObj_GetObject !== 'function'
  ) {
    return 'mixed'
  }
  let text = false
  let paint = false
  const children = m._FPDFFormObj_CountObjects(form)
  for (let i = 0; i < children; i++) {
    const child = m._FPDFFormObj_GetObject(form, i)
    if (!child) continue
    const type = m._FPDFPageObj_GetType(child)
    if (type === FPDF_PAGEOBJ_TEXT) text = true
    else if (type === FPDF_PAGEOBJ_FORM) {
      const sub = formTextProfile(m, child, depth + 1)
      if (sub === 'mixed') return 'mixed'
      if (sub === 'text') text = true
      else if (sub === 'paint') paint = true
    } else if (type === FPDF_PAGEOBJ_PATH) {

      if (withAlloc(m, 16, (scratch) => pathPaintsInk(m, child, scratch))) paint = true
    } else paint = true
    if (text && paint) return 'mixed'
  }
  if (text) return 'text'
  return paint ? 'paint' : 'empty'
}

export function renderPageWithoutTextPng(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  scale: number,
): PageRender | null {
  const page = m._FPDF_LoadPage(doc, pageIndex)
  if (!page) return null
  try {
    const total = m._FPDFPage_CountObjects(page)
    for (let i = total - 1; i >= 0; i--) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (!obj) continue
      const type = m._FPDFPageObj_GetType(obj)
      let strip = type === FPDF_PAGEOBJ_TEXT
      if (type === FPDF_PAGEOBJ_FORM) {
        const profile = formTextProfile(m, obj)
        if (profile === 'mixed') return null
        strip = profile === 'text'
      }
      if (strip && m._FPDFPage_RemoveObject(page, obj)) m._FPDFPageObj_Destroy(obj)
    }
    return renderPagePng(m, page, scale)
  } finally {
    m._FPDF_ClosePage(page)
  }
}

function probeStructTree(m: PdfiumModule, page: number): boolean {
  const tree = m._FPDF_StructTree_GetForPage(page)
  if (!tree) return false
  const hasChildren = m._FPDF_StructTree_CountChildren(tree) > 0
  m._FPDF_StructTree_Close(tree)
  return hasChildren
}

function assessQuality(
  chars: PdfChar[],
  images: ExtractedImage[],
  pageRect: Rect,
  rotation: number,
): { degraded: boolean; reason?: string; scanned: boolean; badUnicodeRatio: number } {
  const textChars = chars.filter((c) => !c.isGenerated && !isWhitespaceCode(c.code))
  const badUnicodeRatio =
    textChars.length >= BAD_UNICODE_MIN_CHARS
      ? textChars.filter((c) => isBadUnicode(c.code)).length / textChars.length
      : 0

  if (textChars.length <= SCANNED_MAX_CHARS) {
    const pageArea = rectArea(pageRect)
    const covered = images.some(
      (img) => pageArea > 0 && intersectArea(img.box, pageRect) / pageArea > SCANNED_IMAGE_COVER,
    )
    if (covered) return { degraded: false, scanned: true, badUnicodeRatio }
  }

  void rotation

  if (textChars.length >= BAD_UNICODE_MIN_CHARS) {
    if (badUnicodeRatio > BAD_UNICODE_RATIO || looksLikeMojibake(textChars.map((c) => c.code))) {
      return { degraded: true, reason: 'bad-tounicode', scanned: false, badUnicodeRatio }
    }
    const angled = textChars.filter((c) => Math.abs(c.angle) > ANGLED_CHAR_RAD).length
    if (angled / textChars.length > ANGLED_RATIO) {
      return { degraded: true, reason: 'vertical-text', scanned: false, badUnicodeRatio }
    }
  }
  return { degraded: false, scanned: false, badUnicodeRatio }
}

export interface DocMetadata {
  producer?: string
  creator?: string
}

export function readMetaText(m: PdfiumModule, doc: number, tag: string): string | undefined {
  return withAlloc(m, tag.length + 1, (tagPtr) => {
    for (let i = 0; i < tag.length; i++) m.HEAPU8[tagPtr + i] = tag.charCodeAt(i)
    m.HEAPU8[tagPtr + tag.length] = 0
    const needed = m._FPDF_GetMetaText(doc, tagPtr, 0, 0)
    if (needed <= 2) return undefined
    return withAlloc(m, needed, (buf) => {
      m._FPDF_GetMetaText(doc, tagPtr, buf, needed)
      const text = new TextDecoder('utf-16le')
        .decode(m.HEAPU8.subarray(buf, buf + needed - 2))
        .trim()
      return text.length > 0 ? text : undefined
    })
  })
}

export function readDocMetadata(m: PdfiumModule, doc: number): DocMetadata {
  return {
    producer: readMetaText(m, doc, 'Producer'),
    creator: readMetaText(m, doc, 'Creator'),
  }
}

function pageOriginOffset(m: PdfiumModule, page: number): { dx: number; dy: number } {
  return withAlloc(m, 16, (ptr) => {

    const read = (fn: (p: number, l: number, b: number, r: number, t: number) => number) =>
      fn(page, ptr, ptr + 4, ptr + 8, ptr + 12)
        ? {
            l: Math.min(m.HEAPF32[ptr >> 2]!, m.HEAPF32[(ptr >> 2) + 2]!),
            b: Math.min(m.HEAPF32[(ptr >> 2) + 1]!, m.HEAPF32[(ptr >> 2) + 3]!),
          }
        : null
    const box = read(m._FPDFPage_GetCropBox.bind(m)) ?? read(m._FPDFPage_GetMediaBox.bind(m))
    return box ? { dx: -box.l, dy: -box.b } : { dx: 0, dy: 0 }
  })
}

const shiftRect = (r: Rect, dx: number, dy: number): void => {
  r.x0 += dx
  r.x1 += dx
  r.y0 += dy
  r.y1 += dy
}

const WIDGET_BOX_MIN_PT = 4

const MAX_LINK_ANNOTS = 2000
const MAX_LINK_URI_BYTES = 8192
const WIDGET_BOX_MAX_PT = 24

const WIDGET_SNAP_MAX_GAP_PT = 24

const WIDGET_TEXT_PAD_PT = 2
const WIDGET_TEXT_MIN_PT = 5
const WIDGET_TEXT_MAX_PT = 14
const WIDGET_TEXT_LEADING = 1.15

interface LinkAnnot {
  rect: Rect
  href: string
}

function readUriPath(m: PdfiumModule, doc: number, action: number): string {
  const len = m._FPDFAction_GetURIPath!(doc, action, 0, 0)
  if (len <= 1 || len > MAX_LINK_URI_BYTES) return ''
  return withAlloc(m, len, (buf) => {
    m._FPDFAction_GetURIPath!(doc, action, buf, len)
    return new TextDecoder().decode(m.HEAPU8.subarray(buf, buf + len - 1)).trim()
  })
}

function readLinkAnnots(m: PdfiumModule, doc: number, page: number): LinkAnnot[] {
  if (
    typeof m._FPDFLink_Enumerate !== 'function' ||
    typeof m._FPDFLink_GetAnnotRect !== 'function' ||
    typeof m._FPDFLink_GetAction !== 'function' ||
    typeof m._FPDFLink_GetDest !== 'function' ||
    typeof m._FPDFAction_GetType !== 'function' ||
    typeof m._FPDFAction_GetDest !== 'function' ||
    typeof m._FPDFAction_GetURIPath !== 'function' ||
    typeof m._FPDFDest_GetDestPageIndex !== 'function'
  ) {
    return []
  }
  const out: LinkAnnot[] = []
  withAlloc(m, 8 + 4 * 4, (scratch) => {
    const posPtr = scratch
    const linkPtr = scratch + 4
    const rectPtr = scratch + 8
    m.HEAPU32[posPtr >> 2] = 0
    while (out.length < MAX_LINK_ANNOTS && m._FPDFLink_Enumerate!(page, posPtr, linkPtr)) {
      const link = m.HEAPU32[linkPtr >> 2]!
      if (!link || !m._FPDFLink_GetAnnotRect!(link, rectPtr)) continue
      const v = m.HEAPF32.subarray(rectPtr >> 2, (rectPtr >> 2) + 4)
      const rect: Rect = {
        x0: Math.min(v[0]!, v[2]!),
        x1: Math.max(v[0]!, v[2]!),
        y0: Math.min(v[1]!, v[3]!),
        y1: Math.max(v[1]!, v[3]!),
      }
      if (!(rect.x1 > rect.x0 && rect.y1 > rect.y0)) continue
      let href = ''
      const action = m._FPDFLink_GetAction!(link)
      let dest = 0
      if (action) {
        const type = m._FPDFAction_GetType!(action)
        if (type === PDFACTION_URI) href = readUriPath(m, doc, action)
        else if (type === PDFACTION_GOTO) dest = m._FPDFAction_GetDest!(doc, action)
      } else {
        dest = m._FPDFLink_GetDest!(doc, link)
      }
      if (!href && dest) {
        const pageIndex = m._FPDFDest_GetDestPageIndex!(doc, dest)
        if (pageIndex >= 0) href = `#${pageAnchorName(pageIndex)}`
      }
      if (href && (href.startsWith('#') || isSafeLinkUri(href))) out.push({ rect, href })
    }
  })
  return out
}

function isSafeLinkUri(uri: string): boolean {
  for (const ch of uri) {
    const code = ch.codePointAt(0)!
    if (code < 0x20 || code === 0x7f || /\s/.test(ch)) return false
  }
  return /^(https?|ftp|mailto|tel):/i.test(uri)
}

function tagLinkChars(chars: PdfChar[], links: readonly LinkAnnot[]): void {
  if (links.length === 0) return
  for (const c of chars) {
    if (c.isGenerated) continue
    const cx = (c.box.x0 + c.box.x1) / 2
    const cy = (c.box.y0 + c.box.y1) / 2
    for (const link of links) {
      const r = link.rect
      if (cx >= r.x0 && cx <= r.x1 && cy >= r.y0 && cy <= r.y1) {
        c.href = link.href
        break
      }
    }
  }
}

function annotStringValue(m: PdfiumModule, annot: number, key: string): string {
  if (typeof m._FPDFAnnot_GetStringValue !== 'function') return ''
  return withAlloc(m, key.length + 1, (kb) => {
    for (let i = 0; i < key.length; i++) m.HEAPU8[kb + i] = key.charCodeAt(i)
    m.HEAPU8[kb + key.length] = 0
    const len = m._FPDFAnnot_GetStringValue!(annot, kb, 0, 0)
    if (len <= 2) return ''
    return withAlloc(m, len, (buf) => {
      m._FPDFAnnot_GetStringValue!(annot, kb, buf, len)
      return new TextDecoder('utf-16le').decode(m.HEAPU8.subarray(buf, buf + len - 2))
    })
  })
}

function widgetTextWeight(code: number): number {
  if (isEastAsianScript(scriptOf(code))) return 1
  const ch = String.fromCodePoint(code)
  if (ch === ' ') return 0.4
  if (/[0-9A-Z]/.test(ch)) return 0.6
  if (/[.,:;!'"|()[\]{}]/.test(ch)) return 0.3
  return 0.5
}

const WIDGET_TEXT_ASCENT = 0.72
const WIDGET_TEXT_DESCENT = 0.21

function wrapWidgetRow(glyphs: string[], fontSize: number, maxW: number): string[][] {
  const rows: string[][] = []
  let start = 0
  while (start < glyphs.length) {
    let w = 0
    let end = start
    let lastSpace = -1
    while (end < glyphs.length) {
      const gw = widgetTextWeight(glyphs[end]!.codePointAt(0) ?? 0) * fontSize
      if (w + gw > maxW && end > start) break
      if (glyphs[end] === ' ') lastSpace = end
      w += gw
      end++
    }
    if (end < glyphs.length && lastSpace > start) end = lastSpace + 1
    rows.push(glyphs.slice(start, end))
    start = end
  }
  return rows
}

interface TextFieldOptions {

  multiline?: boolean

  fontSize?: number
}

function textFieldChars(box: Rect, value: string, opts: TextFieldOptions = {}): PdfChar[] {
  const out: PdfChar[] = []
  const innerH = box.y1 - box.y0 - 2 * WIDGET_TEXT_PAD_PT
  const innerW = box.x1 - box.x0 - 2 * WIDGET_TEXT_PAD_PT
  if (innerH <= 0 || innerW <= 0) return out
  const rawRows = value.split(/\r\n|[\r\n]/).map((r) => [...r])
  const multiline = opts.multiline === true || rawRows.length > 1
  let fontSize =
    opts.fontSize && opts.fontSize > 0
      ? Math.min(opts.fontSize, Math.max(innerH, WIDGET_TEXT_MIN_PT))
      : Math.min(Math.max(innerH, WIDGET_TEXT_MIN_PT), WIDGET_TEXT_MAX_PT)
  const rowWidth = (glyphs: string[], fs: number): number =>
    glyphs.reduce((a, g) => a + widgetTextWeight(g.codePointAt(0) ?? 0) * fs, 0)
  let rows: string[][]
  if (multiline) {
    rows = rawRows.flatMap((r) => (r.length === 0 ? [r] : wrapWidgetRow(r, fontSize, innerW)))
  } else {
    rows = rawRows
    const natural = rowWidth(rows[0] ?? [], fontSize)
    if (natural > innerW) fontSize = Math.max(WIDGET_TEXT_MIN_PT, (fontSize * innerW) / natural)
  }
  const lineH = fontSize * WIDGET_TEXT_LEADING

  const firstTop = multiline
    ? box.y1 - WIDGET_TEXT_PAD_PT
    : (box.y0 + box.y1) / 2 + (fontSize * (WIDGET_TEXT_ASCENT + WIDGET_TEXT_DESCENT)) / 2
  for (let r = 0; r < rows.length; r++) {
    const glyphs = rows[r]!
    if (glyphs.length === 0) continue
    const baseline = firstTop - r * lineH - fontSize * WIDGET_TEXT_ASCENT
    if (baseline < box.y0) break
    let x = box.x0 + WIDGET_TEXT_PAD_PT
    const limit = box.x1 - WIDGET_TEXT_PAD_PT
    for (const g of glyphs) {
      const code = g.codePointAt(0) ?? 0
      const w = widgetTextWeight(code) * fontSize
      if (x + w > limit + 0.01) break
      out.push({
        code,
        text: g.trim() === '' ? ' ' : g,
        box: {
          x0: x,
          x1: x + w,
          y0: baseline - fontSize * WIDGET_TEXT_DESCENT,
          y1: baseline + fontSize * WIDGET_TEXT_ASCENT,
        },
        looseBox: {
          x0: x,
          x1: x + w,
          y0: baseline - fontSize * 0.25,
          y1: baseline + fontSize * 0.95,
        },
        originX: x,
        originY: baseline,
        angle: 0,
        fontSize,
        fontWeight: 400,
        fontFamily: 'Helvetica',
        italic: false,
        color: '000000',
        isGenerated: true,
        isHyphen: false,
        script: scriptOf(code),
      })
      x += w
    }
  }
  return out
}

function formFieldValue(m: PdfiumModule, form: number, annot: number): string {
  if (typeof m._FPDFAnnot_GetFormFieldValue === 'function') {
    const len = m._FPDFAnnot_GetFormFieldValue(form, annot, 0, 0)
    if (len > 2) {
      const v = withAlloc(m, len, (buf) => {
        m._FPDFAnnot_GetFormFieldValue!(form, annot, buf, len)
        return new TextDecoder('utf-16le').decode(m.HEAPU8.subarray(buf, buf + len - 2))
      })
      if (v !== '') return v
    }
  }
  return annotStringValue(m, annot, 'V')
}

function formFieldFontSize(m: PdfiumModule, form: number, annot: number): number {
  if (typeof m._FPDFAnnot_GetFontSize !== 'function') return 0
  return withAlloc(m, 4, (f) => {
    m.HEAPF32[f >> 2] = 0
    if (!m._FPDFAnnot_GetFontSize!(form, annot, f)) return 0
    const v = m.HEAPF32[f >> 2]!
    return Number.isFinite(v) && v > 0 ? v : 0
  })
}

interface WidgetChars {
  glyphs: PdfChar[]
  text: PdfChar[]
}

function readWidgetChars(m: PdfiumModule, doc: number, page: number): WidgetChars {
  if (
    typeof m._FPDFPage_GetAnnotCount !== 'function' ||
    typeof m._FPDFPage_GetAnnot !== 'function' ||
    typeof m._FPDFPage_CloseAnnot !== 'function' ||
    typeof m._FPDFAnnot_GetSubtype !== 'function' ||
    typeof m._FPDFAnnot_GetRect !== 'function' ||
    typeof m._FPDFAnnot_GetFormFieldType !== 'function' ||
    typeof m._FPDFAnnot_IsChecked !== 'function' ||
    typeof m._PDFiumExt_OpenFormFillInfo !== 'function' ||
    typeof m._PDFiumExt_InitFormFillEnvironment !== 'function' ||
    typeof m._PDFiumExt_ExitFormFillEnvironment !== 'function' ||
    typeof m._PDFiumExt_CloseFormFillInfo !== 'function'
  ) {
    return { glyphs: [], text: [] }
  }
  const total = m._FPDFPage_GetAnnotCount(page)
  if (total <= 0) return { glyphs: [], text: [] }
  const glyphs: PdfChar[] = []
  const text: PdfChar[] = []
  const formInfo = m._PDFiumExt_OpenFormFillInfo()
  if (!formInfo) return { glyphs: [], text: [] }
  let form = 0
  try {
    form = m._PDFiumExt_InitFormFillEnvironment(doc, formInfo)
    if (!form) return { glyphs: [], text: [] }

    if (typeof m._FORM_OnAfterLoadPage === 'function') m._FORM_OnAfterLoadPage(page, form)
    withAlloc(m, 4 * 4, (f4) => {
      for (let i = 0; i < total; i++) {
        const annot = m._FPDFPage_GetAnnot!(page, i)
        if (!annot) continue
        try {
          if (m._FPDFAnnot_GetSubtype!(annot) !== FPDF_ANNOT_WIDGET) continue
          const fieldType = m._FPDFAnnot_GetFormFieldType!(form, annot)
          const radio = fieldType === FPDF_FORMFIELD_RADIOBUTTON
          const isText = fieldType === FPDF_FORMFIELD_TEXT
          if (fieldType !== FPDF_FORMFIELD_CHECKBOX && !radio && !isText) continue
          if (!m._FPDFAnnot_GetRect!(annot, f4)) continue
          const v = m.HEAPF32.subarray(f4 >> 2, (f4 >> 2) + 4)
          const box: Rect = {
            x0: Math.min(v[0]!, v[2]!),
            x1: Math.max(v[0]!, v[2]!),
            y0: Math.min(v[1]!, v[3]!),
            y1: Math.max(v[1]!, v[3]!),
          }
          if (isText) {

            const flags =
              typeof m._FPDFAnnot_GetFormFieldFlags === 'function'
                ? m._FPDFAnnot_GetFormFieldFlags(form, annot)
                : 0

            if (flags & FPDF_FORMFLAG_TEXT_PASSWORD) continue
            text.push(
              ...textFieldChars(box, formFieldValue(m, form, annot), {
                multiline: (flags & FPDF_FORMFLAG_TEXT_MULTILINE) !== 0,
                fontSize: formFieldFontSize(m, form, annot),
              }),
            )
            continue
          }
          const side = Math.max(box.x1 - box.x0, box.y1 - box.y0)
          if (side < WIDGET_BOX_MIN_PT || side > WIDGET_BOX_MAX_PT) continue

          const appearanceState = annotStringValue(m, annot, 'AS')
          const checked =
            m._FPDFAnnot_IsChecked!(form, annot) === 1 ||
            (appearanceState !== '' && appearanceState !== 'Off')
          const code = radio ? (checked ? 0x25c9 : 0x25cb) : checked ? 0x2612 : 0x2610
          glyphs.push({
            code,
            text: String.fromCodePoint(code),
            box,
            looseBox: { ...box },
            originX: box.x0,
            originY: box.y0,
            angle: 0,
            fontSize: Math.min(Math.max(side, 6), 14),
            fontWeight: 400,
            fontFamily: 'Segoe UI Symbol',
            italic: false,
            color: '000000',
            isGenerated: true,
            isHyphen: false,
            script: scriptOf(code),
          })
        } finally {
          m._FPDFPage_CloseAnnot!(annot)
        }
      }
    })
  } finally {
    if (form && typeof m._FORM_OnBeforeClosePage === 'function') {
      m._FORM_OnBeforeClosePage(page, form)
    }
    if (form) m._PDFiumExt_ExitFormFillEnvironment(form)
    m._PDFiumExt_CloseFormFillInfo(formInfo)
  }
  return { glyphs, text }
}

function rotateToDisplay(
  rotation: number,
  widthPt: number,
  heightPt: number,
): {
  point: (x: number, y: number) => [number, number]
  rect: (r: Rect) => void
  angleDelta: number
} {
  const userW = rotation % 2 === 1 ? heightPt : widthPt
  const userH = rotation % 2 === 1 ? widthPt : heightPt
  const point: (x: number, y: number) => [number, number] =
    rotation === 1
      ? (x, y) => [y, userW - x]
      : rotation === 2
        ? (x, y) => [userW - x, userH - y]
        : (x, y) => [userH - y, x]
  const rect = (r: Rect): void => {
    const [ax, ay] = point(r.x0, r.y0)
    const [bx, by] = point(r.x1, r.y1)
    r.x0 = Math.min(ax, bx)
    r.x1 = Math.max(ax, bx)
    r.y0 = Math.min(ay, by)
    r.y1 = Math.max(ay, by)
  }

  return { point, rect, angleDelta: rotation * (Math.PI / 2) }
}

const normalizeAngle = (a: number): number => a - 2 * Math.PI * Math.round(a / (2 * Math.PI))

export function extractPage(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  options: ExtractOptions = {},
): ExtractedPage {
  const page = m._FPDF_LoadPage(doc, pageIndex)
  if (!page) throw new Error(`could not load page ${pageIndex + 1}`)
  try {
    const widthPt = m._FPDF_GetPageWidthF(page)
    const heightPt = m._FPDF_GetPageHeightF(page)
    const rotation = m._FPDFPage_GetRotation(page)
    const pageRect: Rect = { x0: 0, y0: 0, x1: widthPt, y1: heightPt }

    const { dx, dy } = pageOriginOffset(m, page)
    const shifted = dx !== 0 || dy !== 0

    const textPage = m._FPDFText_LoadPage(page)
    let chars: PdfChar[] = []
    try {
      if (textPage) {
        chars = readChars(m, textPage)

        tagLinkChars(chars, readLinkAnnots(m, doc, page))

        if (shifted) {
          for (const c of chars) {
            shiftRect(c.box, dx, dy)
            shiftRect(c.looseBox, dx, dy)
            c.originX += dx
            c.originY += dy
          }
        }

        if (rotation === 1 || rotation === 2 || rotation === 3) {
          const t = rotateToDisplay(rotation, widthPt, heightPt)
          for (const c of chars) {
            t.rect(c.box)
            t.rect(c.looseBox)
            const [ox, oy] = t.point(c.originX, c.originY)
            c.originX = ox
            c.originY = oy
            c.angle = normalizeAngle(c.angle + t.angleDelta)
          }
        }

        if (pageCoveringImageStats(m, page, widthPt, heightPt).count === 0) {
          markInklessChars(m, page, chars)
        }
      }
    } finally {
      if (textPage) m._FPDFText_ClosePage(textPage)
    }

    const widgetChars = readWidgetChars(m, doc, page)
    const allWidgetChars = [...widgetChars.text, ...widgetChars.glyphs]
    if (allWidgetChars.length > 0) {
      for (const c of allWidgetChars) {
        if (shifted) {
          shiftRect(c.box, dx, dy)
          shiftRect(c.looseBox, dx, dy)
          c.originX += dx
          c.originY += dy
        }
        if (rotation === 1 || rotation === 2 || rotation === 3) {
          const t = rotateToDisplay(rotation, widthPt, heightPt)
          t.rect(c.box)
          t.rect(c.looseBox)
          const [ox, oy] = t.point(c.originX, c.originY)
          c.originX = ox
          c.originY = oy
        }
      }
      chars.push(...widgetChars.text)
      for (const c of widgetChars.glyphs) {

        const cy = (c.box.y0 + c.box.y1) / 2
        const mates = chars.filter(
          (r) => !r.isGenerated && r.box.y0 <= cy && r.box.y1 >= cy && !isWhitespaceCode(r.code),
        )
        if (mates.length === 0) {
          chars.push(c)
          continue
        }

        const widgetCx = (c.box.x0 + c.box.x1) / 2
        let best = mates[0]!
        let bestGap = Infinity
        let bestKey = Infinity
        for (const r of mates) {
          const overlaps = r.box.x0 < c.box.x1 && r.box.x1 > c.box.x0
          const gap = overlaps
            ? 0
            : r.box.x0 >= c.box.x1
              ? r.box.x0 - c.box.x1
              : c.box.x0 - r.box.x1
          const key = gap + Math.abs((r.box.x0 + r.box.x1) / 2 - widgetCx) * 0.001
          if (key < bestKey) {
            bestKey = key
            bestGap = gap
            best = r
          }
        }
        c.originY = best.originY
        c.fontSize = best.fontSize
        c.fontFamily = best.fontFamily
        const side = c.fontSize
        let x0 = c.box.x0
        if (bestGap < WIDGET_SNAP_MAX_GAP_PT) {
          const bestCx = (best.box.x0 + best.box.x1) / 2
          x0 = bestCx >= widgetCx ? best.box.x0 - side - 2 : best.box.x1 + 2
        }
        c.box = { x0, x1: x0 + side, y0: c.originY, y1: c.originY + side }
        c.looseBox = { ...c.box }
        c.originX = x0

        const at = chars.indexOf(best)
        chars.splice(c.box.x0 <= best.box.x0 ? at : at + 1, 0, c)
      }
    }

    const ocrTextRecovered = recoverOcrOverlay(m, page, chars, widthPt, heightPt)

    const ocrImageDominant =
      ocrTextRecovered &&
      pageCoveringImageStats(m, page, widthPt, heightPt).count >= OCR_GRAPHICS_MIN_TILES
    const countVisibleBody = (list: PdfChar[]): number => {
      let n = 0
      for (const c of list) {
        if (!c.isGenerated && !c.invisible && !isWhitespaceCode(c.code)) n++
      }
      return n
    }
    const rawVisibleBody = countVisibleBody(chars)

    const contentBox = pageContentBox(m, page, widthPt, heightPt)
    const bgStack = detectBackgroundStack(m, doc, page, widthPt, heightPt, contentBox)
    const hasRealText =
      chars.filter((c) => !c.isGenerated && !isWhitespaceCode(c.code)).length > SCANNED_MAX_CHARS

    let bgActive = hasRealText && bgStack.rasterIndices.length > 0 && !ocrImageDominant

    let probedBg: PageRender | null | undefined
    if (bgActive && bgStack.suspectOnly) {
      probedBg = renderPageBackground(m, doc, pageIndex, bgStack.count)
      if (probedBg === null) bgActive = false
    }

    if (bgActive && bgStack.count > 0) {
      const buried = buriedTextObjects(m, page, bgStack.count)
      for (const h of bgStack.formTextHandles) buried.add(h)
      if (buried.size > 0) {
        const textPage2 = m._FPDFText_LoadPage(page)
        try {
          if (textPage2) {
            chars = chars.filter(
              (c) =>
                c.pdfCharIndex === undefined ||
                !buried.has(m._FPDFText_GetTextObject(textPage2, c.pdfCharIndex)),
            )
          }
        } finally {
          if (textPage2) m._FPDFText_ClosePage(textPage2)
        }
      }
    }

    const pageAreaRaw = widthPt * heightPt
    const coversPage = (box: Rect): boolean =>
      pageAreaRaw > 0 &&
      intersectArea(box, { x0: 0, y0: 0, x1: widthPt, y1: heightPt }) / pageAreaRaw >=
        OCR_SCAN_IMAGE_COVER
    const ocrSkip = ocrTextRecovered ? coversPage : undefined
    let images = readImages(m, doc, page, bgActive ? bgStack.count : 0, ocrSkip, rotation)
    const patternFills = readPatternFills(
      m,
      doc,
      pageIndex,
      page,
      widthPt,
      heightPt,
      bgActive ? bgStack.count : 0,
    )
    if (patternFills.images.length > 0) {
      images = [...images, ...patternFills.images].sort((p, q) => (p.z ?? 0) - (q.z ?? 0))
    }

    let paths = readPaths(m, page, bgActive ? bgStack.count : 0)
    if (shifted) {
      if (contentBox) shiftRect(contentBox, dx, dy)
      for (const img of images) shiftRect(img.box, dx, dy)
      for (const p of paths) {
        if (p.clipBox) shiftRect(p.clipBox, dx, dy)
        for (const sub of p.subpaths) {
          for (const pt of sub.points) {
            pt.x += dx
            pt.y += dy
          }
        }
      }
    }

    if (rotation === 1 || rotation === 2 || rotation === 3) {
      const t = rotateToDisplay(rotation, widthPt, heightPt)
      for (const img of images) t.rect(img.box)
      if (contentBox) t.rect(contentBox)
      for (const p of paths) {
        if (p.clipBox) t.rect(p.clipBox)
        for (const sub of p.subpaths) {
          for (const pt of sub.points) {
            const [px, py] = t.point(pt.x, pt.y)
            pt.x = px
            pt.y = py
          }
        }
      }
    }

    if (ocrTextRecovered && !ocrImageDominant) {
      const pageArea = rectArea(pageRect)
      images = images.filter(
        (img) =>
          pageArea <= 0 || intersectArea(img.box, pageRect) / pageArea < OCR_SCAN_IMAGE_COVER,
      )
    }

    const intersectsPage = (r: Rect): boolean =>
      r.x1 > -PAGE_CLIP_TOL_PT &&
      r.x0 < widthPt + PAGE_CLIP_TOL_PT &&
      r.y1 > -PAGE_CLIP_TOL_PT &&
      r.y0 < heightPt + PAGE_CLIP_TOL_PT
    chars = chars.filter((c) => intersectsPage(c.box))
    images = images.filter((img) => intersectsPage(img.box))
    paths = paths.filter((p) =>
      p.subpaths.some((sub) => {
        if (sub.points.length === 0) return false
        return intersectsPage(bboxOfPoints(sub.points))
      }),
    )

    if (options.cellData) {
      const textChars = chars.filter((c) => !c.isGenerated && !isWhitespaceCode(c.code))
      const upsideDown = textChars.filter(
        (c) => Math.abs(Math.abs(normalizeAngle(c.angle)) - Math.PI) < ANGLED_CHAR_RAD,
      ).length
      if (textChars.length >= BAD_UNICODE_MIN_CHARS && upsideDown / textChars.length > 0.5) {
        for (const c of chars) c.angle = normalizeAngle(c.angle - Math.PI)
      }
    }

    const quality = assessQuality(
      chars,
      images.filter((img) => !img.synthetic),
      pageRect,
      rotation,
    )
    if (ocrImageDominant) quality.scanned = true
    let rotatedDropped = 0
    let quarterTurned = false
    if (options.cellData && quality.degraded && quality.reason === 'vertical-text') {
      quality.degraded = false
      quality.reason = undefined

      const textChars = chars.filter((c) => !c.isGenerated && !isWhitespaceCode(c.code))
      const at = (target: number): number =>
        textChars.filter((c) => Math.abs(normalizeAngle(c.angle - target)) <= ANGLED_CHAR_RAD)
          .length
      const cw = at(Math.PI / 2)
      const ccw = at(-Math.PI / 2)
      if (
        textChars.length >= BAD_UNICODE_MIN_CHARS &&
        Math.max(cw, ccw) / textChars.length > QUARTER_TURN_RATIO
      ) {

        const t = rotateToDisplay(cw >= ccw ? 3 : 1, heightPt, widthPt)
        for (const c of chars) {
          t.rect(c.box)
          t.rect(c.looseBox)
          const [ox, oy] = t.point(c.originX, c.originY)
          c.originX = ox
          c.originY = oy
          c.angle = normalizeAngle(c.angle + t.angleDelta)
        }
        for (const img of images) t.rect(img.box)
        if (contentBox) t.rect(contentBox)
        for (const p of paths) {
          if (p.clipBox) t.rect(p.clipBox)
          for (const sub of p.subpaths) {
            for (const pt of sub.points) {
              const [px, py] = t.point(pt.x, pt.y)
              pt.x = px
              pt.y = py
            }
          }
        }
        quarterTurned = true
      }
      const before = chars.length
      chars = chars.filter((c) => c.isGenerated || Math.abs(c.angle) <= ANGLED_CHAR_RAD)
      rotatedDropped = before - chars.length
    }
    const needsRender = quality.scanned || quality.degraded
    const render = needsRender
      ? (renderPagePng(m, page, options.renderScale ?? 2) ?? undefined)
      : undefined

    if (!needsRender) chars = chars.filter((c) => c.isGenerated || !isControlCode(c.code))

    const bgRender =
      bgActive && !needsRender && !options.cellData
        ? (probedBg ?? renderPageBackground(m, doc, pageIndex, bgStack.count) ?? undefined)
        : undefined

    let outChars = chars
    let outPaths = paths
    let outImages = images
    const vectorRegions: Rect[] = []
    if (!needsRender && (options.rasterizeVectorRegions ?? true)) {
      const centerIn = (r: Rect, region: Rect): boolean => {
        const cx = (r.x0 + r.x1) / 2
        const cy = (r.y0 + r.y1) / 2
        return cx >= region.x0 && cx <= region.x1 && cy >= region.y0 && cy <= region.y1
      }
      const regionImages: ExtractedImage[] = []
      for (const region of detectVectorRegions(paths, chars, pageRect)) {
        const art = renderPageRegionPng(m, page, region, options.renderScale ?? 2)
        if (!art) continue
        vectorRegions.push(region)
        regionImages.push({
          box: region,
          data: art.data,
          mime: art.mime,
          pixelWidth: art.pixelWidth,
          pixelHeight: art.pixelHeight,
        })
      }
      if (vectorRegions.length > 0) {
        const covered = (r: Rect): boolean => vectorRegions.some((v) => centerIn(r, v))
        outChars = chars.filter((c) => !covered(c.box))
        outPaths = paths.filter(
          (p) =>
            !p.subpaths.every((sub) => {
              if (sub.points.length === 0) return true
              return covered(bboxOfPoints(sub.points))
            }),
        )
        outImages = [
          ...images.filter((img) => !vectorRegions.some((v) => overlapRatio(img.box, v) >= 0.8)),
          ...regionImages,
        ]
      }
    }

    if (patternFills.consumed.size > 0) {
      outPaths = outPaths.filter(
        (p) => p.fromForm || p.z === undefined || !patternFills.consumed.has(p.z),
      )
    }

    const textLost =
      !needsRender &&
      rawVisibleBody >= TEXT_LOST_MIN_CHARS &&
      countVisibleBody(outChars) === 0 &&
      vectorRegions.length === 0 &&
      bgRender === undefined

    const decorImages = needsRender
      ? []
      : readShadingDecor(
          m,
          doc,
          pageIndex,
          widthPt,
          heightPt,
          bgActive ? bgStack.count : 0,
          vectorRegions,
          rotation,
          dx,
          dy,
        )

    return {
      index: pageIndex,
      widthPt: quarterTurned ? heightPt : widthPt,
      heightPt: quarterTurned ? widthPt : heightPt,
      rotation,
      chars: outChars,
      images: outImages,
      paths: outPaths,
      degraded: quality.degraded,
      degradedReason: quality.reason,
      scanned: quality.scanned,
      hasStructTree: probeStructTree(m, page),
      render,
      vectorRegions,
      badUnicodeRatio: quality.badUnicodeRatio,
      ...(ocrTextRecovered ? { ocrTextRecovered } : {}),
      ...(ocrImageDominant ? { ocrImageKept: true } : {}),
      ...(textLost ? { textLost } : {}),
      ...(rotatedDropped > 0 ? { rotatedDropped } : {}),
      ...(options.cellData ? { cellData: true } : {}),
      ...(bgRender !== undefined ? { bgRender } : {}),
      ...(contentBox !== null ? { contentBox } : {}),
      ...(decorImages.length > 0 ? { decorImages } : {}),
    }
  } finally {
    m._FPDF_ClosePage(page)
  }
}
