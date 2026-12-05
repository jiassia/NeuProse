import type { CommentInfo } from '@neuprose/docx-engine'
import type { Node as PmNode } from '@tiptap/pm/model'
import type { ReviewContext } from '../review-actions'
import { addCommentToRange, nextCommentId } from './comments'

const prefix = 'NPChapter_'

export function chapterCard(heading: PmNode, comments: readonly CommentInfo[]): CommentInfo | undefined {
  const keys = new Set<string>(heading.attrs.bookmarks ?? [])
  return comments.find(comment => comment.paraId && keys.has(prefix + comment.paraId) &&
    comment.author === 'Neuprose' && comment.initials === 'NPC')
}

// A Word bookmark stays on its paragraph when the title is replaced. Its key
// points to the native comment paragraph ID, independent of title and position.
export function writeChapterCard(ctx: ReviewContext, pos: number, expected: PmNode, text: string, done: boolean): void {
  const editor = ctx.editor
  if (!editor?.isEditable || editor.state.doc.nodeAt(pos) !== expected || !expected.textContent.trim()) return
  const previous = chapterCard(expected, ctx.comments)
  if (!previous && !text.trim()) return
  if (previous) {
    ctx.setComments(comments => comments.map(item => item.id === previous.id ? { ...item, text, done } : item))
  } else {
    const ids = new Set(ctx.comments.map(comment => comment.paraId))
    let paraId: string
    do { paraId = crypto.randomUUID().slice(0, 8).toUpperCase() } while (ids.has(paraId))
    const id = nextCommentId(ctx.comments)
    const bookmarks: string[] = expected.attrs.bookmarks ?? []
    const tr = editor.state.tr.setNodeMarkup(pos, undefined, { ...expected.attrs, bookmarks: [...bookmarks, prefix + paraId] })
    if (!addCommentToRange(editor, pos + 1, pos + expected.nodeSize - 1, id, tr)) return
    ctx.setComments(comments => [...comments, { id, paraId, author: 'Neuprose', initials: 'NPC', date: new Date().toISOString(), text, done }])
  }
  ctx.setCommentsDirty(true)
  ctx.dirtyRef.current = true
}
