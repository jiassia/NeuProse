import type { SheetRedactionState } from '@neuprose/xlsx-gateway/gateway/xlsx-redaction'

import { buildRedactionIndex, type RedactionIndex, type SheetRefLike } from './ai/redact'
import type { SelectionRequest } from './redact-menu'

export interface RedactDialogState {
  readonly sheetId: string
  readonly sheetName: string
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number

  readonly rangeLabel: string

  readonly seed: string
}

export type RedactIntent =
  | { readonly kind: 'ask'; readonly dialog: RedactDialogState }
  | { readonly kind: 'clear'; readonly sheetName: string; readonly mark: MarkKey }

  | { readonly kind: 'ignore' }

export interface MarkKey {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

const COLUMN_LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'

export function columnLabel(index: number): string {
  let n = index
  let out = ''
  for (;;) {
    out = COLUMN_LETTERS[n % 26] + out
    n = Math.floor(n / 26) - 1
    if (n < 0) break
  }
  return out
}

function address(row: number, column: number): string {
  return `${columnLabel(column)}${row + 1}`
}

export function rangeLabelOf(request: SelectionRequest): string {
  const start = address(request.startRow, request.startColumn)
  if (request.isSingleCell) return start
  return `${start}:${address(request.endRow, request.endColumn)}`
}

function sameArea(a: MarkKey, b: MarkKey): boolean {
  return (
    a.startRow === b.startRow &&
    a.endRow === b.endRow &&
    a.startColumn === b.startColumn &&
    a.endColumn === b.endColumn
  )
}

function covers(area: MarkKey, request: SelectionRequest): boolean {
  return (
    area.startRow <= request.startRow &&
    area.endRow >= request.endRow &&
    area.startColumn <= request.startColumn &&
    area.endColumn >= request.endColumn
  )
}

export function redactIntentFor(
  request: SelectionRequest,
  index: RedactionIndex,
  sheetNameOf: (sheetId: string) => string | undefined,
): RedactIntent {
  const sheetName = sheetNameOf(request.sheetId)
  if (sheetName === undefined) return { kind: 'ignore' }
  const mark = index.marksFor(request.sheetId).find((candidate) => covers(candidate, request))
  if (mark) {
    return {
      kind: 'clear',
      sheetName,
      mark: {
        startRow: mark.startRow,
        endRow: mark.endRow,
        startColumn: mark.startColumn,
        endColumn: mark.endColumn,
      },
    }
  }
  return {
    kind: 'ask',
    dialog: {
      sheetId: request.sheetId,
      sheetName,
      startRow: request.startRow,
      endRow: request.endRow,
      startColumn: request.startColumn,
      endColumn: request.endColumn,
      rangeLabel: rangeLabelOf(request),
      seed: '',
    },
  }
}

export function clearMark(
  states: readonly SheetRedactionState[],
  sheetName: string,
  target: MarkKey,
): SheetRedactionState[] {
  return states
    .map((state) =>
      state.sheetName === sheetName
        ? { sheetName, marks: state.marks.filter((mark) => !sameArea(mark, target)) }
        : state,
    )
    .filter((state) => state.marks.length > 0)
}

export function addMark(
  states: readonly SheetRedactionState[],
  sheetName: string,
  mark: MarkKey & { readonly label: string; readonly previousFill?: string | null },
): SheetRedactionState[] {
  const without = clearMark(states, sheetName, mark)
  const existing = without.find((state) => state.sheetName === sheetName)
  const next: SheetRedactionState = {
    sheetName,
    marks: [...(existing?.marks ?? []), mark],
  }
  return existing ? without.map((state) => (state === existing ? next : state)) : [...without, next]
}

export function indexFor(
  states: readonly SheetRedactionState[],
  sheets: readonly SheetRefLike[],
): RedactionIndex {
  return buildRedactionIndex(states, sheets)
}

export function hasPendingRedactionChange(
  current: readonly SheetRedactionState[],
  loaded: readonly SheetRedactionState[],
): boolean {
  return JSON.stringify(current) !== JSON.stringify(loaded)
}
