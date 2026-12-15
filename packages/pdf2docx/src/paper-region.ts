import { createHash } from 'node:crypto'
import { renderPageRegionPng } from './extract'
import { withAlloc, withPdfDocument, type PdfiumModule } from './extract/pdfium'

/** Zero-based page; the box is relative to the displayed page, origin at its top left. */
export interface PaperRegion {
  pageIndex: number
  normalizedBBox: { x: number; y: number; w: number; h: number }
  dpi?: number
}

type ReviewedPaperRegion = Pick<PaperRegion, 'pageIndex' | 'dpi'> & {
  /** PDF user-space coordinates as persisted by the PDF review editor. */
  pdfRect: PaperPdfRect
}

export type PaperPdfRect = readonly [left: number, bottom: number, right: number, top: number]

export function normalizedPaperBBox(m: PdfiumModule, page: number, rect: PaperPdfRect) {
  return withAlloc(m, 16, ptr => {
    if (!m._FPDF_GetPageBoundingBox(page, ptr)) throw new Error('Could not measure the visible PDF page')
    // PDFium returns the MediaBox/CropBox intersection in unrotated PDF user space.
    const offset = ptr >> 2
    const left = m.HEAPF32[offset]!, top = m.HEAPF32[offset + 1]!
    const right = m.HEAPF32[offset + 2]!, bottom = m.HEAPF32[offset + 3]!
    const [x0, y0, x1, y1] = rect
    const width = right - left, height = top - bottom
    if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0)
      throw new Error('Invalid visible PDF page bounds')
    // The editor may save a point on an edge after a floating-point viewport round trip.
    const tolerance = 1e-4
    if (!rect.every(Number.isFinite) || x1 <= x0 || y1 <= y0 || x0 < left - tolerance ||
        y0 < bottom - tolerance || x1 > right + tolerance || y1 > top + tolerance)
      throw new RangeError('The reviewed region must be inside the visible PDF page')
    const clamp = (n: number) => Math.min(1, Math.max(0, n))
    const l = clamp((x0 - left) / width), r = clamp((x1 - left) / width)
    const b = clamp((y0 - bottom) / height), t = clamp((y1 - bottom) / height)
    switch (m._FPDFPage_GetRotation(page)) {
      case 1: return { x: b, y: l, w: t - b, h: r - l }
      case 2: return { x: 1 - r, y: b, w: r - l, h: t - b }
      case 3: return { x: 1 - t, y: 1 - r, w: t - b, h: r - l }
      default: return { x: l, y: 1 - t, w: r - l, h: t - b }
    }
  })
}

export function cropPaperRegion(m: PdfiumModule, bytes: Uint8Array, request: PaperRegion | ReviewedPaperRegion) {
  const { pageIndex, dpi = 288 } = request
  if (!Number.isSafeInteger(pageIndex) || pageIndex < 0) throw new RangeError('Invalid PDF page index')
  if (!Number.isInteger(dpi) || dpi < 220 || dpi > 600) throw new RangeError('Expected 220–600 DPI')
  return withPdfDocument(m, bytes, doc => {
    if (pageIndex >= m._FPDF_GetPageCount(doc)) throw new RangeError('PDF page does not exist')
    const page = m._FPDF_LoadPage(doc, pageIndex)
    if (!page) throw new Error('Could not read the selected PDF page')
    try {
      const bounds = 'pdfRect' in request ? normalizedPaperBBox(m, page, request.pdfRect) : request.normalizedBBox
      const { x, y, w, h } = bounds ?? {}
      if (typeof x !== 'number' || typeof y !== 'number' || typeof w !== 'number' || typeof h !== 'number' ||
          ![x, y, w, h].every(Number.isFinite) || x < 0 || y < 0 || w <= 0 || h <= 0 ||
          x + w > 1 || y + h > 1) throw new RangeError('Crop must be inside the displayed PDF page')
      const width = m._FPDF_GetPageWidthF(page), height = m._FPDF_GetPageHeightF(page)
      const scale = dpi / 72
      const pixelWidth = Math.round(width * w * scale), pixelHeight = Math.round(height * h * scale)
      if (![pixelWidth, pixelHeight].every(n => Number.isSafeInteger(n) && n > 0 && n <= 16384) ||
          pixelWidth * pixelHeight > 16_000_000) throw new RangeError('PDF crop exceeds image size limits')
      const region = { x0: x * width, x1: (x + w) * width, y0: (1 - y - h) * height, y1: (1 - y) * height }
      const rendered = renderPageRegionPng(m, page, region, scale, dpi)
      if (!rendered) throw new Error('PDFium could not render the selected region')
      const sourceSha256 = createHash('sha256').update(bytes).digest('hex')
      const assetId = 'source-asset:' + createHash('sha256')
        .update(JSON.stringify([sourceSha256, pageIndex, x, y, w, h, dpi]))
        .update(rendered.data).digest('hex').slice(0, 48)
      return { ...rendered, pageIndex, normalizedBBox: { x, y, w, h }, dpi, sourceSha256, assetId,
        aspectRatio: rendered.pixelWidth / rendered.pixelHeight }
    } finally {
      m._FPDF_ClosePage(page)
    }
  })
}
