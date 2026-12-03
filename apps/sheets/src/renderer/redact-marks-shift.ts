import type { CellMark } from './ai/redact'
import { fileToScreen, type Axis } from './view-transform'
import type { StructuralJournalOp } from './edit-journal'

export function shiftMarksThroughOps(
  marks: readonly CellMark[],
  ops: readonly StructuralJournalOp[],
): CellMark[] {
  const relevant = ops.filter((op) => 'index' in op) as Extract<
    StructuralJournalOp,
    { index: number }
  >[]
  if (relevant.length === 0) return [...marks]
  const out: CellMark[] = []
  for (const mark of marks) {
    const startRow = fileToScreen(relevant, 'row' satisfies Axis, mark.startRow)
    const endRow = fileToScreen(relevant, 'row' satisfies Axis, mark.endRow)
    const startColumn = fileToScreen(relevant, 'column' satisfies Axis, mark.startColumn)
    const endColumn = fileToScreen(relevant, 'column' satisfies Axis, mark.endColumn)
    if (startRow === null || endRow === null) continue
    if (startColumn === null || endColumn === null) continue
    out.push({ ...mark, startRow, endRow, startColumn, endColumn })
  }
  return out
}

export function opsWouldMoveMarks(
  marks: readonly CellMark[],
  ops: readonly StructuralJournalOp[],
): boolean {
  const shifted = shiftMarksThroughOps(marks, ops)
  return (
    shifted.length !== marks.length ||
    shifted.some((m, i) => {
      const was = marks[i]
      return (
        was !== undefined &&
        (was.startRow !== m.startRow ||
          was.endRow !== m.endRow ||
          was.startColumn !== m.startColumn ||
          was.endColumn !== m.endColumn)
      )
    })
  )
}

export function statesOnScreen(
  states: readonly { sheetName: string; marks: readonly CellMark[] }[],
  opsFor: (sheetName: string) => readonly StructuralJournalOp[],
): { sheetName: string; marks: CellMark[] }[] {
  return states.map((state) => {
    const ops = opsFor(state.sheetName)
    return ops.length === 0
      ? { sheetName: state.sheetName, marks: [...state.marks] }
      : { sheetName: state.sheetName, marks: shiftMarksThroughOps(state.marks, ops) }
  })
}
