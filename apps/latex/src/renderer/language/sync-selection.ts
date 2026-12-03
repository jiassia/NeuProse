import type { EditorState } from '@codemirror/state'

/** 按活动端、另一端、中间行采样。选区为半开区间，不误取下一行。 */
export function syncSelectionLines(state: EditorState): { line: number; column: number }[] {
  const { from, to, head, anchor, empty } = state.selection.main
  const first = state.doc.lineAt(from), last = state.doc.lineAt(empty ? to : to - 1)
  const end = Math.min(to, last.to)
  const middle = state.doc.line(Math.floor((first.number + last.number) / 2)).from
  const offsets = head < anchor ? [from, end, middle] : [end, from, middle]
  const points = new Map<number, number>()
  for (const offset of offsets) {
    const line = state.doc.lineAt(offset)
    if (!points.has(line.number)) points.set(line.number, offset - line.from + 1)
  }
  return [...points].map(([line, column]) => ({ line, column }))
}
