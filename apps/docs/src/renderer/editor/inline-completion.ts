import type { Editor } from '@tiptap/core'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { TextSelection } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { pagePaperEdges, type PageCut } from '../pagination-cuts'

const protectedMarks = new Set([
  'link', 'comment', 'del', 'refField', 'instrField', 'docSym', 'ctrlCheckbox', 'revisionOriginal', 'rprChange',
])

export function canCompleteWordParagraph(editor: Editor): boolean {
  const { selection, storedMarks } = editor.state
  if (!(selection instanceof TextSelection) || !selection.empty) return false
  const { $from } = selection
  const paragraph = $from.parent
  if ($from.depth !== 1 || paragraph.type.name !== 'docParagraph' || !paragraph.textContent.trim()) return false
  const { bookmarks, hiddenBookmarks, commentStarts, commentEnds } = paragraph.attrs
  if (bookmarks?.length || hiddenBookmarks?.length || commentStarts?.length || commentEnds?.length) return false
  if (paragraph.children.some(node => !node.isText)) return false
  return ![...(storedMarks ?? []), ...($from.nodeBefore?.marks ?? []), ...($from.nodeAfter?.marks ?? [])]
    .some(mark => protectedMarks.has(mark.type.name))
}

export function wordCompletionTextBounds(
  view: EditorView,
  position: number,
  caret: { left: number; top: number; bottom: number },
  cuts: readonly PageCut[] | undefined,
): DOMRect | null {
  const paper = view.dom
  const zoomElement = paper.closest<HTMLElement>('.doc-zoom')
  const win = paper.ownerDocument.defaultView
  const paragraph = view.nodeDOM(view.state.doc.resolve(position).before(1))
  if (!win || !zoomElement || !(paragraph instanceof win.HTMLElement)) return null

  const middleY = (caret.top + caret.bottom) / 2
  // A paragraph can have separate rendered fragments in different columns.
  const fragment = Array.from(paragraph.getClientRects()).find(rect =>
    middleY >= rect.top && middleY <= rect.bottom && caret.left >= rect.left - 1 && caret.left <= rect.right + 1,
  )
  if (!fragment) return null

  const zoom = Number.parseFloat(win.getComputedStyle(zoomElement).zoom) || 1
  const blockStyle = win.getComputedStyle(paragraph)
  const px = (value: string) => Number.parseFloat(value) || 0
  const left = fragment.left + px(blockStyle.paddingLeft) * zoom
  const right = fragment.right - px(blockStyle.paddingRight) * zoom
  const pageRect = paper.getBoundingClientRect()
  const pageStyle = win.getComputedStyle(paper)
  const paddingTop = px(pageStyle.paddingTop)
  let top = pageRect.top + paddingTop * zoom
  let bottom = pageRect.bottom - px(pageStyle.paddingBottom) * zoom

  if (zoomElement.classList.contains('view-print')) {
    if (!cuts?.length) return null
    const edges = pagePaperEdges(cuts, paddingTop)
    const page = edges.reverse().find(edge => pageRect.top + edge.top * zoom <= middleY)
    const cut = cuts[page?.page ?? 0]
    if (!cut) return null
    top = pageRect.top + (page?.gapBottom ?? paddingTop) * zoom
    bottom = top + cut.capacityPx * zoom
  }
  if (right <= left || bottom <= top || caret.left < left - 1 || caret.left > right + 1 || middleY < top || middleY > bottom) return null
  return new win.DOMRect(left, top, right - left, bottom - top)
}

export function wordCompletionContext(editor: Editor): string {
  const { doc, selection, storedMarks } = editor.state
  const { $from } = selection
  const headingPath: string[] = []
  const start = $from.before()
  doc.nodesBetween(Math.max(0, start - 4000), start, node => {
    if (node.type.name === 'docHeading') {
      const level = Math.max(1, Math.min(9, Number(node.attrs.level) || 1))
      headingPath.length = level - 1
      headingPath.push(node.textContent.slice(0, 200))
    }
    return false
  })
  const format = (storedMarks ?? $from.marks()).map(mark => mark.type.name).join(', ')
  return [
    'Word main body, plain text in the current paragraph.',
    `Heading path: ${headingPath.filter(Boolean).join(' / ')}`,
    `Paragraph style: ${$from.parent.attrs.styleId ?? 'default'}`,
    `Character formatting: ${format || 'default'}`,
  ].join('\n')
}

function isWordDocumentReplay(insertion: string, document: ProseMirrorNode): boolean {
  const [firstLine = '', ...rest] = insertion.trimEnd().split('\n', 8).map(line => line.trim())
  const minimumParagraphLength = 24
  const standaloneParagraph = firstLine.length >= minimumParagraphLength && rest.every(line => !line || line === firstLine)
  const otherParagraphs = new Set(rest.filter(line => line !== firstLine && line.length >= minimumParagraphLength))
  if (!standaloneParagraph && (firstLine.length < 8 || !otherParagraphs.size)) return false

  // An exact match to a full local block avoids suppressing repeated words and phrases.
  // A short heading counts only when the model also copies another complete paragraph.
  let matchesFirst = false
  let matchesRest = standaloneParagraph
  for (const node of document.children) {
    if (!node.isTextblock) continue
    const text = node.textContent.trim()
    if (text === firstLine) matchesFirst = true
    if (otherParagraphs.has(text)) matchesRest = true
    if (matchesFirst && matchesRest) return true
  }
  return false
}

export function normalizeWordCompletion(raw: string, { prefix }: { prefix: string }, document?: ProseMirrorNode): string {
  const candidate = raw.trimStart()
  let insertion = raw
  // Some models return the manuscript text up to the cursor along with the insertion.
  // Require a substantial exact match so short, intentional repetitions remain available.
  const minimumEchoLength = 8
  if (prefix.trim().length >= minimumEchoLength && candidate.startsWith(prefix)) {
    insertion = candidate.slice(prefix.length)
  } else {
    const paragraphPrefix = prefix.slice(prefix.lastIndexOf('\n') + 1)
    const longestOverlap = Math.min(paragraphPrefix.length, candidate.length)
    for (let length = longestOverlap; length >= minimumEchoLength; length--) {
      if (!candidate.startsWith(paragraphPrefix.slice(-length))) continue
      insertion = candidate.slice(length)
      break
    }
  }
  const line = insertion.split('\n', 1)[0]!.trimEnd()
  if (/^\s*(?:#\s|[-*+]\s|\d+[.)]\s|>\s|`{3,})|<\/?[A-Za-z][^>]*>|\[[^\]]*\]\([^)]*\)/.test(line)) return ''
  if (line && document && isWordDocumentReplay(insertion, document)) return ''
  return line
}
