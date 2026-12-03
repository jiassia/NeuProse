import type { Editor } from '@tiptap/core'
import { Selection, TextSelection } from '@tiptap/pm/state'

export const DOC_NAV_SCHEME = 'mdnav://'

export function parseDocNavHref(href: string): number | null {
  const m = /^mdnav:\/\/block\/(\d+)$/.exec(href)
  return m ? Number(m[1]) : null
}

export function navigateToBlock(editor: Editor, index: number): void {
  const doc = editor.state.doc
  const clamped = Math.min(Math.max(index, 0), doc.childCount - 1)
  let from = 0
  for (let i = 0; i < clamped; i++) from += doc.child(i).nodeSize
  const node = doc.child(clamped)

  const selection = node.isTextblock
    ? TextSelection.create(doc, from + 1, from + node.nodeSize - 1)
    : Selection.near(doc.resolve(from), 1)
  editor.view.dispatch(editor.state.tr.setSelection(selection).scrollIntoView())
  editor.view.focus()
}
