import type { PDFDocumentProxy } from 'pdfjs-dist'
import { foldCase, isWordChar } from '@neuprose/ui'
import { orderPdfTextItems } from '../../../../packages/file-parse/src/pdf-reading-order'
import type { PdfReviewedRegion } from '../shared/ipc'

export interface SearchMatch {
  pageIndex: number
  rects: [number, number, number, number][]
}

interface IndexedItem {
  start: number
  end: number
  x: number
  y: number
  w: number
  h: number

  direction?: [number, number]

  font?: string
  region?: boolean
}

export interface PageEntry {
  /** Human transcription has a page anchor, not per-glyph positions. */
  pageOnly?: boolean

  text: string
  lower: string
  items: IndexedItem[]
}

export type SearchIndex = PageEntry[]

const MAX_MATCHES = 1000

export interface SearchOptions {

  matchCase?: boolean

  wholeWord?: boolean
}

const CJK_RE =
  /[\u1100-\u11FF\u2E80-\u318F\u31A0-\u31BF\u3400-\u4DBF\u4E00-\u9FFF\uA960-\uA97F\uAC00-\uD7AF\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFFEF\u{20000}-\u{2FA1F}]/u

function wordBoundaryOk(text: string, start: number, len: number): boolean {
  const wordChar = (ch: string | undefined): boolean => !!ch && !CJK_RE.test(ch) && isWordChar(ch)
  const left = !wordChar(text[start - 1]) || !wordChar(text[start])
  const right = !wordChar(text[start + len]) || !wordChar(text[start + len - 1])
  return left && right
}

export async function buildSearchIndex(doc: PDFDocumentProxy): Promise<SearchIndex> {
  const entries: PageEntry[] = []
  for (let n = 1; n <= doc.numPages; n++) {
    const page = await doc.getPage(n)
    const content = await page.getTextContent()
    let text = ''
    const items: IndexedItem[] = []
    for (const it of orderPdfTextItems(content.items.filter(item => 'str' in item))) {
      if (it.str.length > 0) {

        if (it.transform) {
          const h = it.height || Math.hypot(it.transform[2] ?? 0, it.transform[3] ?? 0)

          const dx = it.transform[0] ?? 0
          const dy = it.transform[1] ?? 0
          const baseline = Math.hypot(dx, dy)
          const rotated = dx < 0 || Math.abs(dy) > baseline * 1e-3
          items.push({
            start: text.length,
            end: text.length + it.str.length,
            x: it.transform[4] ?? 0,
            y: it.transform[5] ?? 0,
            w: it.width ?? 0,
            h,
            ...(rotated ? { direction: [dx / baseline, dy / baseline] as [number, number] } : {}),
            ...(typeof it.fontName === 'string' ? { font: it.fontName } : {}),
          })
        }
        text += it.str
      }
      if (it.hasEOL) text += '\n'
    }
    entries.push({ text, lower: foldCase(text), items })
  }
  return entries
}

export interface SearchIndexCache {

  get(doc: PDFDocumentProxy): Promise<SearchIndex>

  clear(): void
}

export function createSearchIndexCache(): SearchIndexCache {
  let entry: { doc: PDFDocumentProxy; promise: Promise<SearchIndex> } | null = null
  return {
    get(doc) {
      if (entry?.doc !== doc) entry = { doc, promise: buildSearchIndex(doc) }
      return entry.promise
    },
    clear() {
      entry = null
    },
  }
}

export function searchInIndex(
  index: SearchIndex,
  query: string,
  opts: SearchOptions = {},
): SearchMatch[] {
  const matchCase = opts.matchCase ?? false
  const wholeWord = opts.wholeWord ?? false
  const q = matchCase ? query : foldCase(query)
  if (!q) return []
  const matches: SearchMatch[] = []
  for (let pageIndex = 0; pageIndex < index.length; pageIndex++) {
    const { text, lower, items } = index[pageIndex]!

    const hay = matchCase ? text : lower
    let from = 0
    while (matches.length < MAX_MATCHES) {
      const s = hay.indexOf(q, from)
      if (s < 0) break
      if (wholeWord && !wordBoundaryOk(text, s, q.length)) {
        from = s + 1
        continue
      }
      const e = s + q.length
      from = e
      const rects: [number, number, number, number][] = []
      for (const it of items) {
        if (it.end <= s || it.start >= e) continue
        if (it.region) {
          rects.push([it.x, it.y, it.x + it.w, it.y + it.h])
          continue
        }
        const len = it.end - it.start
        const lo = (it.w * (Math.max(s, it.start) - it.start)) / len
        const hi = (it.w * (Math.min(e, it.end) - it.start)) / len
        if (hi - lo < 0.01) continue
        const [dx, dy] = it.direction ?? [1, 0]
        const x1 = it.x + dx * lo
        const y1 = it.y + dy * lo
        const x2 = it.x + dx * hi
        const y2 = it.y + dy * hi
        // The text height points perpendicular to the baseline in PDF coordinates.
        const riseX = -dy * it.h
        const riseY = dx * it.h
        rects.push([
          Math.min(x1, x2) + Math.min(0, riseX),
          Math.min(y1, y2) + Math.min(0, riseY),
          Math.max(x1, x2) + Math.max(0, riseX),
          Math.max(y1, y2) + Math.max(0, riseY),
        ])
      }
      if (rects.length > 0 || index[pageIndex]?.pageOnly) matches.push({ pageIndex, rects })
    }
    if (matches.length >= MAX_MATCHES) break
  }
  return matches
}

export function reviewedPageEntry(text: string): PageEntry {
  return { text, lower: foldCase(text), items: [], pageOnly: true }
}

export function withReviewedRegions(entry: PageEntry, regions: readonly PdfReviewedRegion[], replaceOcr = false): PageEntry {
  const readingRegions = regions.filter(region => region.text || region.feedback?.unreadable)
  if (!readingRegions.length) return entry
  const items: typeof entry.items = []
  let previous = 0, text = ''
  for (const item of entry.items) {
    const x = item.x + item.w / 2, y = item.y + item.h / 2
    if (replaceOcr && readingRegions.some(({ rect: [l, b, r, t] }) => x >= l && x <= r && y >= b && y <= t)) {
      text += entry.text.slice(previous, item.start) + ' '.repeat(item.end - item.start)
      previous = item.end
    } else items.push(item)
  }
  text += entry.text.slice(previous)
  for (const region of readingRegions) {
    if (region.feedback?.unreadable || !region.text) continue
    text += '\n\n'
    const start = text.length
    text += region.text
    const [x, y, r, t] = region.rect
    items.push({ start, end: text.length, x, y, w: r - x, h: t - y, region: true })
  }
  return { ...entry, text, lower: foldCase(text), items }
}
