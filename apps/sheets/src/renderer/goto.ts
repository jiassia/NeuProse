import { columnIndex } from '@neuprose/xlsx-gateway/domain/cell-address'

export interface GoToNameEntry {
  readonly name: string
  readonly ref: string
}

const CELL_OR_RANGE = /^\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?$/
const COLUMN_SPAN = /^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$/
const ROW_SPAN = /^\$?\d+:\$?\d+$/

function splitSheetPrefix(ref: string): { readonly sheet: string; readonly body: string } {
  const bang = ref.lastIndexOf('!')
  if (bang === -1) return { sheet: '', body: ref }
  return { sheet: ref.slice(0, bang), body: ref.slice(bang + 1) }
}

const MAX_ROW_NUMBER = 1048576
const MAX_COLUMN_INDEX = 16383

const CELL_PART = /^\$?([A-Za-z]{1,3})\$?(\d+)$/

function columnInBounds(letters: string): boolean {
  try {
    return columnIndex(letters.toUpperCase()) <= MAX_COLUMN_INDEX
  } catch {
    return false
  }
}

function rowInBounds(digits: string): boolean {
  const row = Number(digits)
  return Number.isInteger(row) && row >= 1 && row <= MAX_ROW_NUMBER
}

function endpointsInBounds(body: string): boolean {
  return body.split(':').every((part) => {
    const cell = CELL_PART.exec(part)
    if (cell?.[1] !== undefined && cell[2] !== undefined) {
      return columnInBounds(cell[1]) && rowInBounds(cell[2])
    }
    const lettersOnly = /^\$?([A-Za-z]{1,3})$/.exec(part)
    if (lettersOnly?.[1] !== undefined) return columnInBounds(lettersOnly[1])
    const digitsOnly = /^\$?(\d+)$/.exec(part)
    if (digitsOnly?.[1] !== undefined) return rowInBounds(digitsOnly[1])
    return false
  })
}

export function isA1Reference(ref: string): boolean {
  const { sheet, body } = splitSheetPrefix(ref)
  if (ref.includes('!') && sheet === '') return false
  if (!CELL_OR_RANGE.test(body) && !COLUMN_SPAN.test(body) && !ROW_SPAN.test(body)) {
    return false
  }
  return endpointsInBounds(body)
}

export function resolveGoToRef(
  input: string,
  definedNames: readonly GoToNameEntry[],
): string | null {
  const trimmed = input.trim()
  if (trimmed === '') return null
  const lower = trimmed.toLowerCase()
  const named = definedNames.find((entry) => entry.name.toLowerCase() === lower)
  if (named) {
    const ref = named.ref.replace(/^=/, '').trim()
    return isA1Reference(ref) ? ref : null
  }
  return isA1Reference(trimmed) ? trimmed : null
}
