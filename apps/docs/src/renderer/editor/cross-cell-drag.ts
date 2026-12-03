import { Extension } from '@tiptap/core'
import type { Node as PmNode, ResolvedPos } from '@tiptap/pm/model'
import {
  Plugin,
  PluginKey,
  TextSelection,
  type EditorState,
  type Transaction,
} from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { columnResizingPluginKey } from '@tiptap/pm/tables'

function cellAncestor($pos: ResolvedPos): PmNode | null {
  for (let depth = $pos.depth; depth > 0; depth--) {
    const node = $pos.node(depth)
    const role = node.type.spec.tableRole
    if (role === 'cell' || role === 'header_cell') return node
  }
  return null
}

export function selectionCrossesCellBoundary(doc: PmNode, from: number, to: number): boolean {
  if (from === to) return false
  const a = cellAncestor(doc.resolve(from))
  const b = cellAncestor(doc.resolve(to))

  return (a === null) !== (b === null) || (a !== null && b !== null && a !== b)
}

export function cellDeletionSpans(
  doc: PmNode,
  from: number,
  to: number,
): { from: number; to: number }[] {
  const spans: { from: number; to: number }[] = []
  doc.nodesBetween(from, to, (node, pos) => {
    if (node.isTextblock) {
      const lo = Math.max(from, pos + 1)
      const hi = Math.min(to, pos + node.nodeSize - 1)
      if (hi > lo) spans.push({ from: lo, to: hi })
      return false
    }
    return true
  })
  return spans
}

function clearSpansTr(state: EditorState, from: number, to: number, text: string): Transaction {
  const tr = state.tr
  const spans = cellDeletionSpans(state.doc, from, to)
  for (const span of [...spans].reverse()) tr.delete(span.from, span.to)
  const caret = spans.length ? spans[0].from : from
  if (text) tr.insertText(text, caret)
  tr.setSelection(TextSelection.create(tr.doc, caret + text.length))
  tr.scrollIntoView()
  return tr
}

export function deleteCrossCellSelection(view: EditorView): boolean {
  const { state } = view
  if (!(state.selection instanceof TextSelection) || state.selection.empty) return false
  const { from, to } = state.selection
  if (!selectionCrossesCellBoundary(state.doc, from, to)) return false
  view.dispatch(clearSpansTr(state, from, to, ''))
  return true
}

const dragKey = new PluginKey('crossCellDrag')

export const CrossCellDrag = Extension.create({
  name: 'crossCellDrag',

  addProseMirrorPlugins() {

    let drag: {
      anchorCell: Element
      anchorPos: number
      onMove: (event: MouseEvent) => void
      onUp: () => void
      root: Document
    } | null = null

    const cleanup = (): void => {
      if (!drag) return
      drag.root.removeEventListener('mousemove', drag.onMove, true)
      drag.root.removeEventListener('mouseup', drag.onUp, true)
      drag = null
    }

    const cellFromTarget = (view: EditorView, target: EventTarget | null): Element | null => {
      if (!(target instanceof Element)) return null
      if (!view.dom.contains(target)) return null
      return target.closest('td,th')
    }

    return [
      new Plugin({
        key: dragKey,
        props: {
          handleDOMEvents: {
            mousedown: (view, event) => {
              const mouse = event as MouseEvent

              if (mouse.button !== 0 || mouse.ctrlKey || mouse.metaKey || mouse.shiftKey) {
                return false
              }
              const anchorCell = cellFromTarget(view, mouse.target)
              if (!anchorCell) return false

              const resize = columnResizingPluginKey.getState(view.state) as
                { activeHandle?: number } | undefined
              if (resize && (resize.activeHandle ?? -1) !== -1) return false
              const coords = view.posAtCoords({ left: mouse.clientX, top: mouse.clientY })
              if (!coords) return false
              cleanup()
              const anchorPos = coords.pos
              const root = view.dom.ownerDocument ?? document
              const onMove = (move: MouseEvent): void => {
                if (!(move.buttons & 1)) return cleanup()

                if (cellFromTarget(view, move.target) === anchorCell) return
                move.stopImmediatePropagation()

                const coords = view.posAtCoords({ left: move.clientX, top: move.clientY })
                if (!coords || coords.pos === anchorPos) return
                if (anchorPos > view.state.doc.content.size) return
                const { anchor, head } =
                  coords.pos >= anchorPos
                    ? { anchor: anchorPos, head: coords.pos }
                    : { anchor: coords.pos, head: anchorPos }
                view.dispatch(
                  view.state.tr.setSelection(TextSelection.create(view.state.doc, anchor, head)),
                )
              }
              const onUp = (): void => cleanup()
              drag = { anchorCell, anchorPos, onMove, onUp, root }
              root.addEventListener('mousemove', onMove, true)
              root.addEventListener('mouseup', onUp, true)
              return false
            },
            compositionstart: (view) => {

              deleteCrossCellSelection(view)
              return false
            },
          },
          handleKeyDown: (view, event) => {
            if (event.key !== 'Backspace' && event.key !== 'Delete') return false
            return deleteCrossCellSelection(view)
          },
          handleTextInput: (view, from, to, text) => {
            const { state } = view
            if (from === to || !selectionCrossesCellBoundary(state.doc, from, to)) return false
            view.dispatch(clearSpansTr(state, from, to, text))
            return true
          },
        },
      }),
    ]
  },
})
