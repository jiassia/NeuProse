import type { Editor } from '@tiptap/core'
import { Selection, TextSelection } from '@tiptap/pm/state'
import { blockRangePositions } from './protocol'

export const DOC_NAV_SCHEME = 'docnav://'

export function parseDocNavHref(href: string): number | null {
  const m = /^docnav:\/\/block\/(\d+)$/.exec(href)
  return m ? Number(m[1]) : null
}

export function navigateToBlock(editor: Editor, index: number): void {
  const doc = editor.state.doc
  const clamped = Math.min(Math.max(index, 0), doc.childCount - 1)
  const node = doc.child(clamped)
  const { from, to } = blockRangePositions(editor, clamped, clamped)

  const selection = node.isTextblock
    ? TextSelection.create(doc, from + 1, to - 1)
    : Selection.near(doc.resolve(from), 1)
  editor.view.dispatch(editor.state.tr.setSelection(selection).scrollIntoView())
  editor.view.focus()
}
