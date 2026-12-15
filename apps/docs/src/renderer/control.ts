import type { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { navigateToBlock } from './ai/doc-nav'

export type ControlRequest =
  { cmd: 'goto'; target: { kind: string; block?: number; quote?: string } } | { cmd: 'selection' }

export type ControlReply =
  | { status: 'ok'; result: Record<string, unknown> }
  | { status: 'not_ready' }
  | {
      status: 'error'
      error: { reason: string; message: string; detail?: Record<string, unknown> }
    }

export function handleDocsControl(
  req: ControlRequest,
  editor: Editor | null,
  loaded: boolean,
): ControlReply {
  if (!editor || !loaded) return { status: 'not_ready' }
  const doc = editor.state.doc
  if (req.cmd === 'selection') {
    const { from, to, empty } = editor.state.selection
    const lastIndex = doc.childCount - 1

    const first = Math.min(doc.resolve(from).index(0), lastIndex)
    const last = empty ? first : Math.min(doc.resolve(Math.max(from, to - 1)).index(0), lastIndex)
    return {
      status: 'ok',
      result: {
        blocks: [first, Math.max(first, last)],
        text: empty ? '' : doc.textBetween(from, to, '\n'),
        collapsed: empty,
      },
    }
  }
  if (req.target.kind === 'quote') {
    const quote = req.target.quote
    const matches: number[] = []
    if (quote && quote.length <= 1000) doc.descendants((node, pos) => {
      if (!node.isTextblock) return
      // Inline atoms occupy one ProseMirror position. Count them when mapping
      // across formatting runs, including bookmarks and inline objects.
      const text = node.textBetween(0, node.content.size, '', '\uFFFC')
      const index = text.indexOf(quote)
      if (index >= 0) {
        matches.push(pos + 1 + index)
        const next = text.indexOf(quote, index + 1)
        if (next >= 0) matches.push(pos + 1 + next)
      }
      return false
    })
    const from = matches[0]
    if (!quote || matches.length !== 1 || from === undefined || doc.textBetween(from, from + quote.length, '', '\uFFFC') !== quote)
      return { status: 'error', error: {
      reason: 'out_of_range', message: 'The quoted passage no longer has a unique location in this document.' } }
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(doc, from, from + quote.length)).scrollIntoView())
    editor.view.focus()
    return { status: 'ok', result: { text: quote } }
  }
  const { block } = req.target
  let index = block ?? -1
  if (req.target.kind === 'source-block') {
    const matches: number[] = []
    doc.forEach((node, _pos, childIndex) => {
      if (node.attrs.docxIndex === block) matches.push(childIndex)
    })
    index = matches.length === 1 ? matches[0]! : -1
  }
  if (!Number.isInteger(block) || index < 0 || index >= doc.childCount) {
    return {
      status: 'error',
      error: {
        reason: 'out_of_range',
        message: `block ${block} is out of range (the document has ${doc.childCount} blocks)`,
        detail: { valid_range: `0-${doc.childCount - 1}` },
      },
    }
  }
  navigateToBlock(editor, index)
  return { status: 'ok', result: { block, type: doc.child(index).type.name } }
}
