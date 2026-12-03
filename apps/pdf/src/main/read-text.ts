import { chainPdfium, loadPdfium, withDocument, type Pdfium } from './text-edit'

export interface PdfPageText {

  page: number

  widthPt: number
  heightPt: number

  chars: number

  text: string
  hasTextLayer: boolean
}

export interface PdfTextDoc {
  pageCount: number

  info: { title?: string; author?: string }
  pages: PdfPageText[]

  truncated: boolean
}

export interface ReadPdfTextOptions {

  fromPage?: number

  toPage?: number

  pages?: readonly number[]

  charBudget?: number

  password?: string
}

function metaText(m: Pdfium, doc: number, tag: string): string {
  const tagBytes = Buffer.from(`${tag}\0`, 'latin1')
  const tagPtr = m._malloc(tagBytes.length)
  if (!tagPtr) return ''
  try {
    m.HEAPU8.set(tagBytes, tagPtr)
    const size = m._FPDF_GetMetaText(doc, tagPtr, 0, 0)
    if (size <= 2) return ''
    const buf = m._malloc(size)
    if (!buf) return ''
    try {
      const written = m._FPDF_GetMetaText(doc, tagPtr, buf, size)
      if (written <= 0) return ''
      return Buffer.from(m.HEAPU8.subarray(buf, buf + written))
        .toString('utf16le')
        .replace(/\0+$/, '')
    } finally {
      m._free(buf)
    }
  } finally {
    m._free(tagPtr)
  }
}

function pageText(m: Pdfium, textPage: number, count: number): string {
  if (count <= 0) return ''

  const buf = m._malloc((count + 1) * 2)
  if (!buf) return ''
  try {
    const written = m._FPDFText_GetText(textPage, 0, count, buf)
    if (written <= 0) return ''
    return Buffer.from(m.HEAPU8.subarray(buf, buf + written * 2))
      .toString('utf16le')
      .replace(/\0+$/, '')
      .replace(/\r\n/g, '\n')
      .replace(/\r/g, '\n')
      .trimEnd()
  } finally {
    m._free(buf)
  }
}

export function readPdfText(
  bytes: Uint8Array,
  options: ReadPdfTextOptions = {},
): Promise<PdfTextDoc> {
  return chainPdfium(async () => {
    const m = await loadPdfium()
    const extract = async (doc: number): Promise<PdfTextDoc> => {
      const pageCount = m._FPDF_GetPageCount(doc)
      const from = Math.max(1, Math.min(options.fromPage ?? 1, pageCount))
      const to = Math.max(from, Math.min(options.toPage ?? pageCount, pageCount))
      const wanted = options.pages
        ? [...new Set(options.pages.filter((p) => p >= 1 && p <= pageCount))].sort((a, b) => a - b)
        : Array.from({ length: to - from + 1 }, (_, i) => from + i)
      const budget = options.charBudget ?? Number.POSITIVE_INFINITY

      const info: { title?: string; author?: string } = {}
      const title = metaText(m, doc, 'Title')
      if (title) info.title = title
      const author = metaText(m, doc, 'Author')
      if (author) info.author = author

      const pages: PdfPageText[] = []
      let spent = 0
      let truncated = false
      for (const index of wanted) {
        if (truncated) break
        const page = m._FPDF_LoadPage(doc, index - 1)
        if (!page) {
          pages.push({
            page: index,
            widthPt: 0,
            heightPt: 0,
            chars: 0,
            text: '',
            hasTextLayer: false,
          })
          continue
        }
        try {
          const widthPt = m._FPDF_GetPageWidthF(page)
          const heightPt = m._FPDF_GetPageHeightF(page)
          const textPage = m._FPDFText_LoadPage(page)
          if (!textPage) {
            pages.push({
              page: index,
              widthPt,
              heightPt,
              chars: 0,
              text: '',
              hasTextLayer: false,
            })
            continue
          }
          try {
            const chars = m._FPDFText_CountChars(textPage)

            if (spent >= budget) {
              truncated = true
              break
            }
            let text = pageText(m, textPage, chars)
            if (spent + text.length > budget) {
              text = text.slice(0, Math.max(0, budget - spent))
              truncated = true
            }
            spent += text.length
            pages.push({ page: index, widthPt, heightPt, chars, text, hasTextLayer: chars > 0 })
          } finally {
            m._FPDFText_ClosePage(textPage)
          }
        } finally {
          m._FPDF_ClosePage(page)
        }
      }
      return { pageCount, info, pages, truncated }
    }
    return withDocument(m, bytes, extract, options.password)
  })
}
