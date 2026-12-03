import { parseAddress } from '@neuprose/xlsx-gateway/domain/cell-address'
import type { CellScalar } from '@neuprose/xlsx-gateway/domain/workbook.types'
import { placeholderSource, type RedactionIndex } from './redact'
import { WITHHELD_UNKNOWN } from './redact-load'

export const UNKNOWN_LABEL = 'private'

export interface ModelViewCell {
  readonly value: CellScalar
}

export interface ModelViewSheet {

  readonly id: string
  readonly name: string
  readonly cells: Readonly<Record<string, ModelViewCell>>
}

export interface ModelViewWorkbook {
  readonly sheets: readonly ModelViewSheet[]
}

interface PlacedCell {
  readonly address: string
  readonly row: number
  readonly column: number
}

const UNPLACED = Number.MAX_SAFE_INTEGER

export interface ModelTextLimit {

  maxLines: number

  maxChars: number
}

export function modelTextOf(
  workbook: ModelViewWorkbook,
  redactions: RedactionIndex,
  limit?: ModelTextLimit,
): string {
  const index = usableIndex(redactions) ? redactions : WITHHELD_UNKNOWN
  const sheets = Array.isArray(workbook?.sheets) ? workbook.sheets : []
  const blocks: string[] = []
  const budget = limit ? { lines: limit.maxLines, chars: limit.maxChars } : null
  for (const sheet of sheets) {
    if (!sheet || typeof sheet !== 'object') continue
    const lines = sheetLines(sheet, index, budget)

    blocks.push(
      lines.length === 0
        ? `## ${sheetHeading(sheet)}`
        : `## ${sheetHeading(sheet)}\n${lines.join('\n')}`,
    )

    if (budget !== null && (budget.lines <= 0 || budget.chars <= 0)) break
  }
  return blocks.join('\n\n')
}

interface TextBudget {
  lines: number
  chars: number
}

function sheetLines(
  sheet: ModelViewSheet,
  index: RedactionIndex,
  budget?: TextBudget | null,
): string[] {
  const cells = sheet.cells
  if (!cells || typeof cells !== 'object') return []
  const sheetId = sheet.id
  const out: string[] = []
  for (const cell of placed(cells)) {
    const label = labelAt(index, sheetId, cell)

    const text = label === null ? displayedValue(cells[cell.address]) : placeholderSource(label)
    if (text === null) continue
    if (budget) {
      if (budget.lines <= 0 || budget.chars <= 0) break
      budget.lines -= 1
      budget.chars -= cell.address.length + text.length + 2
    }
    out.push(`${cell.address}: ${text}`)
  }
  return out
}

function placed(cells: Readonly<Record<string, unknown>>): PlacedCell[] {
  const out: PlacedCell[] = []
  for (const address of Object.keys(cells)) {
    try {
      const at = parseAddress(address)
      out.push({ address, row: at.row, column: at.column })
    } catch {
      out.push({ address, row: UNPLACED, column: UNPLACED })
    }
  }
  return out.sort((left, right) => left.row - right.row || left.column - right.column)
}

function labelAt(index: RedactionIndex, sheetId: unknown, cell: PlacedCell): string | null {
  if (typeof sheetId !== 'string' || sheetId === '') return UNKNOWN_LABEL
  if (cell.row === UNPLACED) return UNKNOWN_LABEL
  try {
    return index.labelAt(sheetId, cell.row, cell.column)
  } catch {
    return UNKNOWN_LABEL
  }
}

function displayedValue(cell: unknown): string | null {
  if (!cell || typeof cell !== 'object') return null
  const value = (cell as { value?: unknown }).value
  if (value === null || value === undefined) return null
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') {
    return oneLine(String(value))
  }

  return placeholderSource(UNKNOWN_LABEL)
}

function oneLine(value: string): string {
  return value.replace(/[\t\r\n]+/g, ' ')
}

function sheetHeading(sheet: ModelViewSheet): string {
  const name = typeof sheet.name === 'string' && sheet.name !== '' ? sheet.name : '(unnamed)'
  return typeof sheet.id === 'string' && sheet.id !== '' ? `${name} (id=${sheet.id})` : name
}

function usableIndex(index: RedactionIndex): boolean {
  return Boolean(index) && typeof index.labelAt === 'function'
}
