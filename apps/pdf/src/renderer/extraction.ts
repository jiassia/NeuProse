import type { PDFPageProxy } from 'pdfjs-dist'
import type { PdfOcrLine, PdfReviewedRegion } from '../shared/ipc'
import { pdfRectToCss, viewToPdf, type PageGeom } from './annotations'
import type { OcrWord } from './ocr-layer'

export type PdfRect = [number, number, number, number]
export type Region = { pageIndex: number; rect: PdfRect }
export type ViewBox = { left: number; top: number; width: number; height: number }
export type TableCell = { rect: PdfRect; text: string; uncertain: boolean; confirmed: boolean }
export type TableDraft = { region: Region; cells: TableCell[][]; method: 'text' | 'ocr' | 'manual' }
type Fragment = { text: string; box: ViewBox }

export function extractionRect(geom: PageGeom, box: ViewBox): PdfRect {
  const [x1, y1] = viewToPdf(geom, box.left, box.top)
  const [x2, y2] = viewToPdf(geom, box.left + box.width, box.top + box.height)
  return [Math.min(x1, x2), Math.min(y1, y2), Math.max(x1, x2), Math.max(y1, y2)]
}

function inside(f: Fragment, box: ViewBox): boolean {
  const x = f.box.left + f.box.width / 2,
    y = f.box.top + f.box.height / 2
  return x >= box.left && x < box.left + box.width && y >= box.top && y < box.top + box.height
}

// Estimated gaps support irregular spacing and right-aligned values. Fall back to the
// specified grid when the text layer cannot identify every division (e.g. an empty column).
function breaks(start: number, size: number, count: number, intervals: [number, number][]) {
  intervals.sort((a, b) => a[0] - b[0])
  const gaps: { midpoint: number; size: number }[] = []
  let end = intervals[0]?.[1] ?? 0
  for (const [left, right] of intervals.slice(1)) {
    if (left - end > 1) gaps.push({ midpoint: (left + end) / 2, size: left - end })
    end = Math.max(end, right)
  }
  const inner =
    gaps.length >= count - 1
      ? gaps
          .sort((a, b) => b.size - a.size)
          .slice(0, count - 1)
          .map((gap) => gap.midpoint)
          .sort((a, b) => a - b)
      : Array.from({ length: count - 1 }, (_, i) => start + (size * (i + 1)) / count)
  return [start, ...inner, start + size]
}

export async function extractTable(
  page: PDFPageProxy,
  region: Region,
  geom: PageGeom,
  rows: number,
  columns: number,
  ocr: readonly OcrWord[],
): Promise<TableDraft> {
  const box = pdfRectToCss(geom, region.rect, 1)
  const toFragment = (text: string, rect: PdfRect): Fragment => ({
    text,
    box: pdfRectToCss(geom, rect, 1),
  })
  const text = await page.getTextContent()
  const native = text.items
    .flatMap((item) => {
      if (!('str' in item) || !item.str.trim() || item.width <= 0) return []
      const [a, b, c, d, x, y] = item.transform as [number, number, number, number, number, number]
      const advance = Math.hypot(a, b) || 1
      const endX = x + (item.width * a) / advance,
        endY = y + (item.width * b) / advance
      const xs = [x, endX, x + c, endX + c],
        ys = [y, endY, y + d, endY + d]
      return [
        toFragment(item.str.trim(), [
          Math.min(...xs),
          Math.min(...ys),
          Math.max(...xs),
          Math.max(...ys),
        ]),
      ]
    })
    .filter((fragment) => inside(fragment, box))
  const fragments = native.length
    ? native
    : ocr
        .map((word) => toFragment(word.text, word.rect))
        .filter((fragment) => inside(fragment, box))
  const method = native.length ? 'text' : fragments.length ? 'ocr' : 'manual'
  const xs = breaks(
    box.left,
    box.width,
    columns,
    fragments.map((f) => [f.box.left, f.box.left + f.box.width]),
  )
  const ys = breaks(
    box.top,
    box.height,
    rows,
    fragments.map((f) => [f.box.top, f.box.top + f.box.height]),
  )
  const cells = Array.from({ length: rows }, (_, row) =>
    Array.from({ length: columns }, (_, col) => {
      const cellBox = {
        left: xs[col]!,
        top: ys[row]!,
        width: xs[col + 1]! - xs[col]!,
        height: ys[row + 1]! - ys[row]!,
      }
      const hits = fragments
        .filter((fragment) => inside(fragment, cellBox))
        .sort((a, b) => a.box.top - b.box.top || a.box.left - b.box.left)
      const crosses = hits.some(
        ({ box: f }) =>
          f.left < cellBox.left ||
          f.top < cellBox.top ||
          f.left + f.width > cellBox.left + cellBox.width ||
          f.top + f.height > cellBox.top + cellBox.height,
      )
      return {
        rect: extractionRect(geom, cellBox),
        text: hits.map((f) => f.text).join(' '),
        uncertain: method !== 'text' || hits.length !== 1 || crosses,
        confirmed: false,
      }
    }),
  )
  return { cells, region, method }
}

// Conservative decimal parsing. Keep identifier-like values and unsupported locales as text.
export function numericValue(text: string): number | null {
  let value = text.trim().replace(/^−/, '-')
  if (/^\([^()+-]+\)$/.test(value)) value = '-' + value.slice(1, -1).trim()
  const percent = value.endsWith('%')
  if (percent) value = value.slice(0, -1).trimEnd()
  if (
    !/^[+-]?(?:(?:0|[1-9][0-9]*|[1-9][0-9]{0,2}(?:,[0-9]{3})+)(?:\.[0-9]+)?|\.[0-9]+)$/.test(value)
  )
    return null
  const number = Number(value.replaceAll(',', '') + (percent ? 'e-2' : ''))
  if (value.replace(/[^0-9]/g, '').replace(/^0+/, '').length > 15 || !Number.isFinite(number))
    return null
  return number
}

export function totalsWarning(cells: readonly TableCell[][]): string[] {
  const last = cells.at(-1)
  if (
    !last ||
    !last.some((c) => /^(?:total|grand total|合计|总计|合計|總計)\s*[:：]?$/i.test(c.text.trim()))
  )
    return []
  return last.flatMap((total, col) => {
    const stated = numericValue(total.text)
    if (stated === null) return []
    const values = cells
      .slice(0, -1)
      .map((row) => row[col]!.text.trim())
      .filter(Boolean)
      .map(numericValue)
    if (values[0] === null) values.shift()
    if (!values.length || values.some((value) => value === null)) return []
    const sum = values.reduce<number>((a, b) => a + b!, 0)
    return Math.abs(stated - sum) > 1e-10 * Math.max(1, Math.abs(stated), Math.abs(sum))
      ? [String(col + 1)]
      : []
  })
}

export function reviewedTableCsv(cells: readonly TableCell[][]): string {
  return (
    '\uFEFF' +
    cells
      .map((row) =>
        row
          .map((cell) => {
            const value = numericValue(cell.text)
            if (value !== null) return String(value)
            const safe = /^[\t\r\n]|^[\s\uFEFF]*[=+\-@]/u.test(cell.text)
              ? "'" + cell.text
              : cell.text
            return `"${safe.replaceAll('"', '""')}"`
          })
          .join(','),
      )
      .join('\r\n') +
    '\r\n'
  )
}

export async function feedbackImage(
  page: PDFPageProxy,
  region: Region,
  geom: PageGeom,
): Promise<string> {
  const box = pdfRectToCss(geom, region.rect, 1)
  const scale = Math.min(3, 1400 / Math.max(box.width, box.height))
  const viewport = page.getViewport({ scale, rotation: ((geom.rot % 360) + 360) % 360 })
  const canvas = document.createElement('canvas')
  canvas.width = Math.ceil(box.width * scale)
  canvas.height = Math.ceil(box.height * scale)
  try {
    await page.render({
      canvas,
      viewport,
      transform: [1, 0, 0, 1, -box.left * scale, -box.top * scale],
    }).promise
    return canvas.toDataURL('image/png')
  } finally {
    canvas.width = 0
    canvas.height = 0
  }
}

export function regionOcrResult(lines: PdfOcrLine[] | null, region: Region, geom: PageGeom): NonNullable<PdfReviewedRegion['recognition']> {
  if (lines === null) return { status: 'unavailable', lines: [] }
  const crop = pdfRectToCss(geom, region.rect, 1)
  const result: NonNullable<PdfReviewedRegion['recognition']>['lines'] = []
  for (const line of lines.slice(0, 100)) {
    const text = line.text.trim().slice(0, 400)
    if (!text || !line.box.every(Number.isFinite)) continue
    const [left, bottom, right, top] = line.box.map(value => Math.max(0, Math.min(1, value))) as PdfRect
    if (left >= right || bottom >= top) continue
    const rect = extractionRect(geom, { left: crop.left + left * crop.width, top: crop.top + (1 - top) * crop.height,
      width: (right - left) * crop.width, height: (top - bottom) * crop.height })
    result.push({ text, rect, uncertain: line.confidenceReliable !== true || !Number.isFinite(line.confidence) || line.confidence < 0.8 || text.includes('\uFFFD') })
  }
  return { status: result.length ? 'recognized' : 'empty', lines: result }
}
