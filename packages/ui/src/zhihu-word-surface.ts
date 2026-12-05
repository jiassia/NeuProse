import type { Editor } from '@tiptap/core'
import type { Node as DocumentNode } from '@tiptap/pm/model'
import type { WritingSurface } from './zhihu-writing'

/** A native edit replaces literal text in one body paragraph and retains the other Word objects and marks. */
export function wordWritingSurface(editor: Editor, canEdit: () => boolean): WritingSurface {
  function paragraphs() {
    const items: {
      text: string
      from: number
      to: number
      editable: boolean
      node: DocumentNode
    }[] = []
    editor.state.doc.descendants((node, pos) => {
      if (!node.isTextblock) return
      const text = node.textContent
      if (!text.trim() || !['docParagraph', 'docHeading', 'docListItem'].includes(node.type.name))
        return false
      const first = node.firstChild
      let editable = !!first && first.isText
      node.forEach((child) => {
        if (
          !child.isText ||
          !first ||
          child.marks.some((m) => /link|field|revision|comment|insert|delete/i.test(m.type.name))
        )
          editable = false
      })
      items.push({ text, from: pos + 1, to: pos + 1 + node.content.size, editable, node })
      return false
    })
    return items
  }
  return {
    read() {
      const items = paragraphs(),
        counts = new Map<string, number>()
      for (const p of items) counts.set(p.text, (counts.get(p.text) ?? 0) + 1)
      return {
        text: JSON.stringify(editor.state.doc.toJSON()),
        passages: items.filter((i) => i.editable && counts.get(i.text) === 1).map((i) => i.text),
      }
    },
    locate(quote) {
      const hits = paragraphs().filter((p) => p.text === quote)
      if (hits.length !== 1) return false
      const p = hits[0]!
      return editor
        .chain()
        .setTextSelection({ from: p.from, to: p.to })
        .scrollIntoView()
        .focus()
        .run()
    },
    replace(before, after) {
      const hits = paragraphs().filter((p) => p.text === before)
      if (
        !canEdit() ||
        !editor.isEditable ||
        hits.length !== 1 ||
        !hits[0]!.editable ||
        !after.trim() ||
        /[\r\n]/.test(after)
      )
        return false
      const p = hits[0]!,
        state = editor.state
      // Preserve each neighboring run, including its formatting. Only an unambiguous
      // replacement within one run is reversible without guessing new style boundaries.
      let commonStart = 0,
        commonEnd = 0
      const limit = Math.min(before.length, after.length)
      while (commonStart < limit && before[commonStart] === after[commonStart]) commonStart++
      while (
        commonEnd < limit &&
        before[before.length - commonEnd - 1] === after[after.length - commonEnd - 1]
      )
        commonEnd++
      const changes: { from: number; to: number; text: DocumentNode }[] = []
      p.node.forEach((run, start) => {
        const end = start + run.nodeSize,
          suffix = before.length - end
        if (start > commonStart || suffix > commonEnd || start + suffix >= after.length) return
        changes.push({
          from: p.from + start,
          to: p.from + end,
          text: state.schema.text(after.slice(start, after.length - suffix), run.marks),
        })
      })
      if (changes.length !== 1) return false
      const change = changes[0]!
      editor.view.dispatch(
        state.tr.replaceWith(change.from, change.to, change.text).scrollIntoView(),
      )
      return true
    },
  }
}
