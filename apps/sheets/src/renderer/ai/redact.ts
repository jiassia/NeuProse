import type { SheetRedactionState } from '@neuprose/xlsx-gateway/gateway/xlsx-redaction'

import { parseAddressParts } from '../formula-values'
import type { CellScalar } from '@neuprose/xlsx-gateway/domain/workbook.types'
import {
  placeholderInstruction as buildInstruction,
  sanitizeLabel as coreSanitizeLabel,
  type PlaceholderSpec,
} from '@neuprose/agent-core/redact-core'

const OPEN = '{{'
const CLOSE = '}}'

export const sanitizeLabel = (raw: string): string => coreSanitizeLabel(raw, { forComment: true })

export function placeholderSource(label: string): string {
  return `${OPEN}${sanitizeLabel(label) || 'private'}${CLOSE}`
}

export interface CellMark {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
  readonly label: string
}

export interface RedactionIndex {

  labelAt(sheetId: string, row: number, column: number): string | null

  readonly isEmpty: boolean

  labelsFor(sheetId: string): readonly string[]

  marksFor(sheetId: string): readonly CellMark[]

  readonly sheetIds: readonly string[]
}

export interface SheetRefLike {
  readonly id: string
  readonly name: string
}

const EMPTY_INDEX: RedactionIndex = {
  labelAt: () => null,
  isEmpty: true,
  labelsFor: () => [],
  marksFor: () => [],
  sheetIds: [],
}

export function modelCellValue(
  index: RedactionIndex,
  sheetId: string,
  row: number,
  column: number,
  value: CellScalar,
): CellScalar {
  const label = index.labelAt(sheetId, row, column)
  return label === null ? value : placeholderSource(label)
}

export function modelCellValueAt(
  index: RedactionIndex,
  sheetId: string | undefined,
  address: string,
  value: CellScalar,
): CellScalar {
  if (!sheetId || index.isEmpty) return value
  const at = parseAddressParts(address)
  if (!at) return value
  return modelCellValue(index, sheetId, at.row, at.column, value)
}

export const NO_REDACTIONS: RedactionIndex = EMPTY_INDEX

function covers(mark: CellMark, row: number, column: number): boolean {
  return (
    row >= mark.startRow &&
    row <= mark.endRow &&
    column >= mark.startColumn &&
    column <= mark.endColumn
  )
}

export function buildRedactionIndex(
  states: readonly SheetRedactionState[],
  sheets: readonly SheetRefLike[],
): RedactionIndex {
  const idByName = new Map(sheets.map((sheet) => [sheet.name, sheet.id]))
  const bySheet = new Map<string, CellMark[]>()
  for (const state of states) {
    const sheetId = idByName.get(state.sheetName)
    if (sheetId === undefined) continue
    const marks = bySheet.get(sheetId) ?? []
    for (const mark of state.marks) {
      marks.push({
        startRow: mark.startRow,
        endRow: mark.endRow,
        startColumn: mark.startColumn,
        endColumn: mark.endColumn,
        label: sanitizeLabel(mark.label),
      })
    }
    bySheet.set(sheetId, marks)
  }
  if (bySheet.size === 0) return EMPTY_INDEX

  return {
    isEmpty: false,
    sheetIds: [...bySheet.keys()],
    labelAt(sheetId, row, column) {
      for (const mark of bySheet.get(sheetId) ?? []) {
        if (covers(mark, row, column)) return mark.label
      }
      return null
    },
    labelsFor(sheetId) {
      const labels = (bySheet.get(sheetId) ?? []).map((mark) => mark.label)
      return [...new Set(labels)]
    },
    marksFor(sheetId) {
      return bySheet.get(sheetId) ?? []
    },
  }
}

export function countWithheldIn(
  marks: readonly CellMark[],
  bounds: { startRow: number; endRow: number; startColumn: number; endColumn: number },
): number {
  let firstRow = Number.POSITIVE_INFINITY
  let lastRow = Number.NEGATIVE_INFINITY
  for (const mark of marks) {
    if (mark.endRow < bounds.startRow || mark.startRow > bounds.endRow) continue
    if (mark.endColumn < bounds.startColumn || mark.startColumn > bounds.endColumn) continue
    firstRow = Math.min(firstRow, Math.max(mark.startRow, bounds.startRow))
    lastRow = Math.max(lastRow, Math.min(mark.endRow, bounds.endRow))
  }
  if (firstRow > lastRow) return 0

  const intervals: [number, number][] = []
  let total = 0
  for (let row = firstRow; row <= lastRow; row += 1) {
    intervals.length = 0
    for (const mark of marks) {
      if (row < mark.startRow || row > mark.endRow) continue
      const start = Math.max(mark.startColumn, bounds.startColumn)
      const end = Math.min(mark.endColumn, bounds.endColumn)
      if (end >= start) intervals.push([start, end])
    }
    if (intervals.length === 0) continue
    intervals.sort((left, right) => left[0] - right[0])
    const [firstStart, firstEnd] = intervals[0]!
    let start = firstStart
    let end = firstEnd
    for (let i = 1; i < intervals.length; i += 1) {
      const [nextStart, nextEnd] = intervals[i]!
      if (nextStart <= end + 1) {
        end = Math.max(end, nextEnd)
      } else {
        total += end - start + 1
        start = nextStart
        end = nextEnd
      }
    }
    total += end - start + 1
  }
  return total
}

const SHEET_SPEC: PlaceholderSpec = {
  subject: 'workbook',
  opening:
    'Each stands in for something the reader has deliberately withheld from you; you cannot see what is inside, and that is the point.',

  boundary: 'a cell boundary',
  middle: [
    'Write text around them as if each stood for the value it replaces, so a row reading "call {{client phone}}" still means what it says.',
    'If a request needs what a placeholder hides, work around it rather than guessing.',
    'Two consequences you must respect, or you will recover what the reader hid:',
    '- Withheld cells are **left out of every statistic**. A sum, average, min, max, distinct count or top-value list over a range that contains one covers only the remaining cells, and `aggregate_range` reports how many were withheld. Never add the withheld values back in, and never treat a total as covering the whole range.',
    '- Withheld cells are **absent from `find_cells` results**. If a search returns nothing, that does not mean the value is not in the workbook — it may simply be withheld. Never conclude a value is missing from the file.',
  ],
}

export function placeholderInstruction(labels: readonly string[]): string {
  return buildInstruction(labels, SHEET_SPEC)
}

export {
  MAX_LABEL_LENGTH,
  checkPlaceholders,
  collectPlaceholders,
  isWholePlaceholder,
  readPlaceholderLabel,
  type PlaceholderIssue,
} from '@neuprose/agent-core/redact-core'
