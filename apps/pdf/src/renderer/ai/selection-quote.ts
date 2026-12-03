import type { AgentSelectionQuote } from '../../../../../packages/agent-runtime/src/ui-contracts'
import type { PdfFocusSelection } from './live-focus'

export function pdfSelectionQuote(
  selection: PdfFocusSelection | null,
  pageOrder: readonly number[],
  hasPendingRedaction: (pageIndex: number) => boolean,
): AgentSelectionQuote | undefined {
  if (!selection?.text.trim() || !selection.pages.length) return undefined
  const pageNumbers: number[] = []
  const seen = new Set<number>()
  for (const page of selection.pages) {
    const visibleIndex = pageOrder.indexOf(page.pageIndex)
    if (
      visibleIndex < 0 ||
      seen.has(page.pageIndex) ||
      hasPendingRedaction(page.pageIndex) ||
      !page.rects.length ||
      page.rects.some(
        (rect) =>
          rect.length !== 4 ||
          !rect.every(Number.isFinite) ||
          rect[0] >= rect[2] ||
          rect[1] >= rect[3],
      )
    )
      return undefined
    seen.add(page.pageIndex)
    pageNumbers.push(visibleIndex + 1)
  }
  const first = Math.min(...pageNumbers)
  const last = Math.max(...pageNumbers)
  return {
    label: first === last ? `PDF 第 ${first} 页选区` : `PDF 第 ${first}–${last} 页选区`,
    excerpt: selection.text,
  }
}

export function selectionTextHasPageGeometry(
  range: Range,
  scroll: HTMLElement,
  mappedPages: ReadonlySet<number>,
  bodyOnly = false,
): boolean {
  const root = range.commonAncestorContainer
  if (!scroll.contains(root)) return false
  const walker = scroll.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT)
  let found = false
  const check = (node: Text): boolean => {
    if (!range.intersectsNode(node)) return true
    const start = node === range.startContainer ? range.startOffset : 0
    const end = node === range.endContainer ? range.endOffset : node.length
    if (!node.data.slice(start, end).trim()) return true
    if (bodyOnly && !node.parentElement?.closest('.textLayer, .pdf-ocr-layer')) return false
    const page = node.parentElement?.closest<HTMLElement>('.pdf-page')
    const value = page?.dataset.page
    if (!page || !scroll.contains(page) || value === undefined || !/^\d+$/.test(value)) return false
    const pageIndex = Number(value)
    if (!Number.isSafeInteger(pageIndex) || !mappedPages.has(pageIndex)) return false
    found = true
    return true
  }
  try {
    if (root.nodeType === Node.TEXT_NODE && !check(root as Text)) return false
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (!check(node as Text)) return false
    }
  } catch {
    return false
  }
  return found
}
