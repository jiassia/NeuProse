import { pdfText, loadPdfium } from './formats/pdf'
import {
  cropPaperRegion,
  normalizedPaperBBox,
  type PaperPdfRect,
  type PaperRegion,
} from '../../pdf2docx/src/paper-region'
import {
  FPDF_PAGEOBJ_IMAGE,
  withAlloc,
  withPdfDocument,
  type PdfiumModule,
} from '../../pdf2docx/src/extract/pdfium'

const MAX_PAGES = 80
const MAX_FIGURES = 12
const MAX_CAPTION_CHARS = 100_000
const captionStart =
  /^\s*((?:Fig(?:ure)?\.?|Table)\s+[A-Z]?\d+[A-Z]?(?:[.-]\d+)?|[图圖表]\s*[A-Z]?\d+[A-Z]?(?:[.-]\d+)?)[.。:：]\s*\S/i
type Box = PaperRegion['normalizedBBox']

function renderedBox(m: PdfiumModule, page: number, native: PaperPdfRect): Box | undefined {
  try {
    return normalizedPaperBBox(m, page, native)
  } catch (error) {
    if (!(error instanceof RangeError)) throw error
  }
}

function pageCaptions(m: PdfiumModule, page: number): { label: string; text: string; box: Box }[] {
  const textPage = m._FPDFText_LoadPage(page)
  if (!textPage) return []
  try {
    const count = m._FPDFText_CountChars(textPage)
    if (count > MAX_CAPTION_CHARS) return []
    return withAlloc(m, 32, (ptr) => {
      const result: { label: string; text: string; box: Box }[] = []
      let line = ''
      let indexes: number[] = []
      function finishLine() {
        const matched = captionStart.exec(line)
        if (matched) {
          const bound = [Infinity, Infinity, -Infinity, -Infinity] as [
            number,
            number,
            number,
            number,
          ]
          for (const index of new Set(indexes.slice(0, matched[0].length))) {
            if (!m._FPDFText_GetCharBox(textPage, index, ptr, ptr + 8, ptr + 16, ptr + 24)) continue
            const offset = ptr >> 3
            bound[0] = Math.min(bound[0], m.HEAPF64[offset]!)
            bound[1] = Math.min(bound[1], m.HEAPF64[offset + 2]!)
            bound[2] = Math.max(bound[2], m.HEAPF64[offset + 1]!)
            bound[3] = Math.max(bound[3], m.HEAPF64[offset + 3]!)
          }
          const box = renderedBox(m, page, bound)
          if (box) result.push({ label: matched[1]!.trim(), text: line.trim(), box })
        }
        line = ''
        indexes = []
      }
      for (let i = 0; i < count; i++) {
        const code = m._FPDFText_GetUnicode(textPage, i)
        if (code === 10 || code === 13) finishLine()
        else if (code > 0 && code <= 0x10ffff) {
          const char = String.fromCodePoint(code)
          line += char
          indexes.push(i)
          if (char.length === 2) indexes.push(i)
        }
      }
      finishLine()
      return result
    })
  } finally {
    m._FPDFText_ClosePage(textPage)
  }
}

function pageImages(m: PdfiumModule, page: number) {
  return withAlloc(m, 16, (ptr) => {
    const images: Box[] = []
    const count = m._FPDFPage_CountObjects(page)
    if (count > 20_000) return images
    for (let i = 0; i < count; i++) {
      const object = m._FPDFPage_GetObject(page, i)
      if (
        !object ||
        m._FPDFPageObj_GetType(object) !== FPDF_PAGEOBJ_IMAGE ||
        !m._FPDFPageObj_GetBounds(object, ptr, ptr + 4, ptr + 8, ptr + 12)
      )
        continue
      const offset = ptr >> 2
      const box = renderedBox(m, page, [
        m.HEAPF32[offset]!,
        m.HEAPF32[offset + 1]!,
        m.HEAPF32[offset + 2]!,
        m.HEAPF32[offset + 3]!,
      ])
      if (box && box.w >= 0.12 && box.h >= 0.04 && box.w * box.h <= 0.7) images.push(box)
    }
    return images
  })
}

function adjacent(image: Box, caption: Box, table: boolean) {
  const below = caption.y - image.y - image.h
  const above = image.y - caption.y - caption.h
  const aligned = caption.x + caption.w > image.x && caption.x < image.x + image.w
  return (
    aligned && ((below >= -0.002 && below <= 0.045) || (table && above >= -0.002 && above <= 0.045))
  )
}

export async function readResearchPdf(bytes: Buffer) {
  const text = await pdfText(bytes, {
    select: (pageCount) => [1, Math.min(pageCount, MAX_PAGES)],
    maxChars: 12_000,
  })
  const engine = await loadPdfium()
  const warnings: string[] = []
  if (text.pages > text.pages_read.length)
    warnings.push(`Read the first ${MAX_PAGES} of ${text.pages} physical pages.`)
  const empty = text.pages_read.filter((page) => !page.text.trim()).map((page) => page.page)
  if (empty.length)
    warnings.push(
      `No confirmed readable text on physical page(s) ${empty.join(', ')}. Scanned pages need reviewed OCR.`,
    )
  const candidates = text.pages_read.filter((page) =>
    page.text.split('\n').some((line) => captionStart.test(line)),
  )
  const regions = withPdfDocument(engine, bytes, (document) =>
    candidates.flatMap((source) => {
      const pageIndex = source.page - 1
      const page = engine._FPDF_LoadPage(document, pageIndex)
      if (!page) return []
      try {
        const images = pageImages(engine, page)
        const found = pageCaptions(engine, page).map((caption) => ({
          caption,
          boxes: images.filter((image) =>
            adjacent(image, caption.box, /^(?:Table|表)/i.test(caption.label)),
          ),
        }))
        if (!found.length)
          warnings.push(`Could not measure the caption bounds on physical page ${source.page}.`)
        return found.flatMap(({ caption, boxes }) => {
          const box = boxes.length === 1 ? boxes[0] : undefined
          if (!box || found.filter((other) => other.boxes.includes(box)).length !== 1) {
            warnings.push(
              `No uniquely bounded image for ${caption.label} on physical page ${source.page}.`,
            )
            return []
          }
          return [{ pageIndex, normalizedBBox: box, label: caption.label, caption: caption.text }]
        })
      } finally {
        engine._FPDF_ClosePage(page)
      }
    }),
  )
  if (regions.length > MAX_FIGURES)
    warnings.push(`Imported up to ${MAX_FIGURES} verified image regions.`)
  const figures = regions.slice(0, MAX_FIGURES).flatMap((region) => {
    try {
      return [
        { ...cropPaperRegion(engine, bytes, region), label: region.label, caption: region.caption },
      ]
    } catch (error) {
      if (!(error instanceof Error)) throw error
      warnings.push(`${region.label} on physical page ${region.pageIndex + 1}: ${error.message}`)
      return []
    }
  })
  return { title: text.title, pages: text.pages_read, figures, warnings }
}
