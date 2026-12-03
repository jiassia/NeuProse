import {
  parsePresentationSourceTables,
  sourceTableClaimMatchesRow,
} from './presentation-source-tables'

type ParsedSourceTable = ReturnType<typeof parsePresentationSourceTables>[number]

const MAX_CANONICAL_ROW_LENGTH = 16_000

export function canonicalizeSourceTableRowClaim(
  parsed: ParsedSourceTable | undefined,
  input: { sourceId: string; tableId: string; rowIndex: number; text: string },
): { text: string; corrected: boolean } | undefined {
  if (
    !parsed ||
    parsed.table.sourceId !== input.sourceId ||
    parsed.table.id !== input.tableId ||
    !Number.isSafeInteger(input.rowIndex) ||
    input.rowIndex < 0 ||
    input.rowIndex >= parsed.table.rows.length
  )
    return undefined

  const raw = parsed.rawRows[input.rowIndex]
  const cells = parsed.table.rows[input.rowIndex]
  if (typeof raw !== 'string' || raw.length > MAX_CANONICAL_ROW_LENGTH || !Array.isArray(cells))
    return undefined

  if (!sourceTableClaimMatchesRow(parsed, input.rowIndex, input.text)) {

    if (parsed.format !== 'markdown' || /[\r\n\\`]|<\/?(?:table|tr|td|th)\b/i.test(input.text))
      return undefined
    const value = input.text.trim().replace(/^\|/, '').replace(/\|$/, '')
    const proposedCells = value.split('|').map((cell) => cell.trim())
    if (proposedCells.length !== cells.length || proposedCells.some((cell, index) => cell !== cells[index]))
      return undefined
  }

  return { text: raw, corrected: input.text !== raw }
}
