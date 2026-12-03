import type { Editor } from '@tiptap/core'

export function moveBlocks(editor: Editor, dir: -1 | 1): boolean {
  return editor
    .chain()
    .focus()
    .command(({ state, tr, dispatch }) => {
      const { doc, selection } = state
      const first = doc.resolve(selection.from).index(0)
      const $to = doc.resolve(selection.to)

      const last =
        $to.parentOffset === 0 && $to.depth > 0 && $to.index(0) > first
          ? $to.index(0) - 1
          : $to.index(0)
      const neighborIndex = dir < 0 ? first - 1 : last + 1
      if (neighborIndex < 0 || neighborIndex >= doc.childCount) return false
      const neighbor = doc.child(neighborIndex)
      let neighborStart = 0
      for (let i = 0; i < neighborIndex; i++) neighborStart += doc.child(i).nodeSize
      let rangeStart = 0
      for (let i = 0; i < first; i++) rangeStart += doc.child(i).nodeSize
      let rangeEnd = rangeStart
      for (let i = first; i <= last; i++) rangeEnd += doc.child(i).nodeSize
      if (!dispatch) return true
      tr.delete(neighborStart, neighborStart + neighbor.nodeSize)
      tr.insert(dir < 0 ? tr.mapping.map(rangeEnd) : tr.mapping.map(rangeStart), neighbor)
      dispatch(tr)
      return true
    })
    .run()
}
