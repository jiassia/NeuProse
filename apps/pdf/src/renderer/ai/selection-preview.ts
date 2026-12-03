import { pdfRectToCss } from '../annotations'
import type { PageGeom } from '../annotations'
import { isCurrentPageCanvas } from './page-canvas-identity'
import type { PdfFocusSelection } from './live-focus'
import { AGENT_SELECTION_QUOTE_MAX_CHARACTERS, prepareAgentSelectionQuote, type AgentSelectionQuote } from '../../../../../packages/agent-runtime/src/ui-contracts'

export interface PdfPreviewExcerpt { excerpt: string; truncated: boolean; notice: string; pageNotice?: string }

export function preparePdfPreviewExcerpt(quote: AgentSelectionQuote, pageCount = 0): PdfPreviewExcerpt {
  const excerpt = prepareAgentSelectionQuote(quote).excerpt ?? ''
  const normalized = (quote.excerpt ?? '').replaceAll('\0', '\uFFFD')
  const truncated = excerpt !== normalized
  const prefix = truncated ? Array.from(normalized).slice(0, AGENT_SELECTION_QUOTE_MAX_CHARACTERS).join('') : normalized
  return {
    excerpt,
    truncated,
    notice: excerpt.slice(prefix.length),
    ...(!truncated && pageCount > 2 ? { pageNotice: '仅预览前两页，文字引用包含完整选区' } : {}),
  }
}

export function isPdfPageCanvasPreviewSafe(pageIndex: number, state: {
  ready: boolean
  globalOverlay: boolean
  redactions: readonly { pageIndex: number }[]
  textEdits: readonly { input: { pageIndex: number } }[]
  textInserts: readonly { input: { pageIndex: number } }[]
  imageEdits: readonly { input: { pageIndex: number } }[]
  drawings: readonly { input: { pageIndex: number } }[]
  markups: readonly { pageIndex: number }[]
  livePreview: ReadonlyMap<number, unknown>
  savedNotes: ReadonlyMap<number, readonly unknown[]>
  formWidgets: ReadonlyMap<number, readonly unknown[]> | null
  noteDraftPage: number | null
  selectedMarkupPage: number | null
  searchMatchPages: readonly { pageIndex: number }[]
}): boolean {
  return state.ready && !state.globalOverlay &&
    !state.redactions.some((item) => item.pageIndex === pageIndex) &&
    !state.textEdits.some((item) => item.input.pageIndex === pageIndex) &&
    !state.textInserts.some((item) => item.input.pageIndex === pageIndex) &&
    !state.imageEdits.some((item) => item.input.pageIndex === pageIndex) &&
    !state.drawings.some((item) => item.input.pageIndex === pageIndex) &&
    !state.markups.some((item) => item.pageIndex === pageIndex) &&
    !state.livePreview.has(pageIndex) && !(state.savedNotes.get(pageIndex)?.length) &&
    !(state.formWidgets?.get(pageIndex)?.length) && state.noteDraftPage !== pageIndex &&
    state.selectedMarkupPage !== pageIndex && !state.searchMatchPages.some((item) => item.pageIndex === pageIndex)
}

interface PreviewPage {
  canvas: HTMLCanvasElement
  rects: Array<{ left: number; top: number; width: number; height: number }>
  bounds: { left: number; top: number; width: number; height: number }
  cssWidth: number
  cssHeight: number
}

function isCanvasTextRange(range: Range, scroll: HTMLElement): boolean {
  const root = range.commonAncestorContainer
  if (!scroll.contains(root)) return false
  let found = false
  const check = (text: Text): boolean => {
    if (!range.intersectsNode(text)) return true
    const start = text === range.startContainer ? range.startOffset : 0
    const end = text === range.endContainer ? range.endOffset : text.length
    if (!text.data.slice(start, end).trim()) return true
    const layer = text.parentElement?.closest('.pdf-page-content > .textLayer')
    if (!layer || !scroll.contains(layer)) return false
    found = true
    return true
  }
  try {
    if (root.nodeType === Node.TEXT_NODE && !check(root as Text)) return false
    const walker = scroll.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    for (let text = walker.nextNode(); text; text = walker.nextNode()) {
      if (!check(text as Text)) return false
    }
  } catch {
    return false
  }
  return found
}

export function capturePdfSelectionPreview(options: {
  scroll: HTMLElement
  range: Range
  document: object
  selection: PdfFocusSelection
  pageOrder: readonly number[]
  geometry: (pageIndex: number) => PageGeom
  rotationDelta: (pageIndex: number) => number
  scale: number
  pageIsSafe: (pageIndex: number) => boolean
}): string | undefined {
  const { scroll, range, document: pdfDocument, selection, pageOrder, geometry, rotationDelta, scale, pageIsSafe } = options
  if (!isCanvasTextRange(range, scroll) || !Number.isFinite(scale) || scale <= 0 || !selection.pages.length ||
      selection.pages.some((page) => !pageIsSafe(page.pageIndex) || !pageOrder.includes(page.pageIndex))) return undefined
  const pages: PreviewPage[] = []

  const visiblePages = [...selection.pages].sort((a, b) => pageOrder.indexOf(a.pageIndex) - pageOrder.indexOf(b.pageIndex)).slice(0, 2)
  if (visiblePages.reduce((count, page) => count + page.rects.length, 0) > 250) return undefined
  for (const page of visiblePages) {
    const element = scroll.querySelector<HTMLElement>(`.pdf-page[data-page="${page.pageIndex}"]`)
    const canvas = element?.querySelector<HTMLCanvasElement>('.pdf-page-content > canvas')
    if (!canvas || !isCurrentPageCanvas(canvas, { document: pdfDocument, pageNo: page.pageIndex + 1, scale, rotationDelta: rotationDelta(page.pageIndex) })) return undefined
    const cssWidth = parseFloat(canvas.style.width)
    const cssHeight = parseFloat(canvas.style.height)
    if (!(canvas.width > 0 && canvas.height > 0 && cssWidth > 0 && cssHeight > 0)) return undefined
    const rects = page.rects.map((rect) => pdfRectToCss(geometry(page.pageIndex), rect, scale))
    if (!rects.length || rects.some((rect) => !Object.values(rect).every(Number.isFinite) || rect.width <= 0 || rect.height <= 0 ||
      rect.left < 0 || rect.top < 0 || rect.left + rect.width > cssWidth + 1 || rect.top + rect.height > cssHeight + 1)) return undefined
    const left = Math.min(...rects.map((rect) => rect.left))
    const top = Math.min(...rects.map((rect) => rect.top))
    const right = Math.max(...rects.map((rect) => rect.left + rect.width))
    const bottom = Math.max(...rects.map((rect) => rect.top + rect.height))
    pages.push({ canvas, rects, bounds: { left, top, width: right - left, height: bottom - top }, cssWidth, cssHeight })
  }
  const output = scroll.ownerDocument.createElement('canvas')
  output.width = 352
  output.height = pages.length === 1 ? 112 : 216
  const ctx = output.getContext('2d')
  if (!ctx) return undefined
  ctx.fillStyle = '#fff'
  ctx.fillRect(0, 0, output.width, output.height)
  try {
    pages.forEach((page, index) => {
      const box = page.bounds
      const factor = Math.min(336 / box.width, 96 / box.height, 2)
      const x = 8
      const y = 8 + index * 104
      for (const rect of page.rects) {

        const sx = Math.ceil(rect.left * page.canvas.width / page.cssWidth)
        const sy = Math.ceil(rect.top * page.canvas.height / page.cssHeight)
        const ex = Math.floor((rect.left + rect.width) * page.canvas.width / page.cssWidth)
        const ey = Math.floor((rect.top + rect.height) * page.canvas.height / page.cssHeight)
        if (ex <= sx || ey <= sy) continue
        const sourceLeft = sx * page.cssWidth / page.canvas.width
        const sourceTop = sy * page.cssHeight / page.canvas.height
        ctx.drawImage(page.canvas, sx, sy, ex - sx, ey - sy,
          x + (sourceLeft - box.left) * factor, y + (sourceTop - box.top) * factor,
          (ex - sx) * page.cssWidth / page.canvas.width * factor,
          (ey - sy) * page.cssHeight / page.canvas.height * factor)
      }
    })
    return output.toDataURL('image/png')
  } catch {
    return undefined
  }
}
