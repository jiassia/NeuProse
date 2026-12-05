import type { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'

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

export function normalizeWordCompletion(raw: string): string {
  const line = raw.split('\n', 1)[0]!.trimEnd()
  if (/^\s*(?:#\s|[-*+]\s|\d+[.)]\s|>\s|`{3,})|<\/?[A-Za-z][^>]*>|\[[^\]]*\]\([^)]*\)/.test(line)) return ''
  return line
}
