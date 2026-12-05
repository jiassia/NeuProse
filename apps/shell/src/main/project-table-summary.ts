import { extname } from 'node:path'
import { parseRange, rangeCellCount, formatAddress } from '@neuprose/xlsx-gateway/domain/cell-address'
import type { CellState } from '@neuprose/xlsx-gateway/domain/workbook.types'
import { decodeCsvBuffer, parseCsv } from '@neuprose/xlsx-gateway/gateway/csv-import'
import { readBasicWorkbook } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'

const field = { type: 'string', minLength: 1, maxLength: 255 }
export const tableSummarySchema = {
  type: 'object', additionalProperties: false,
  required: ['path', 'range', 'idColumn', 'groupColumn', 'statusColumn', 'amountColumn', 'includeStatuses'],
  properties: {
    path: { type: 'string', minLength: 1, maxLength: 4096 }, sheet: field, range: field,
    idColumn: field, groupColumn: field, statusColumn: field, amountColumn: field,
    includeStatuses: { type: 'array', minItems: 1, maxItems: 100, items: field },
    previousTotal: { type: 'number' }, version: { type: 'string' },
    idMode: { type: 'string', enum: ['unique', 'repeatable'] },
    dateColumn: field, unitColumn: field, expectedUnit: field,
  },
}

function invalid(message: string): never { throw new RuntimeError('INVALID_ARGUMENT', message) }

// Parse signed decimal amounts as integer hundredths, including numeric-looking CSV fields.
function hundredths(value: unknown): bigint | undefined {
  if (typeof value !== 'string' && typeof value !== 'number') return
  const match = /^([+-]?)(\d{1,14})(?:\.(\d{1,2}))?$/.exec(String(value).trim())
  if (!match) return
  const cents = BigInt(match[2]!) * 100n + BigInt((match[3] ?? '').padEnd(2, '0'))
  return match[1] === '-' ? -cents : cents
}
function amount(cents: bigint) {
  if (cents > 4503599627370495n || cents < -4503599627370495n) invalid('Total exceeds the supported precision.')
  return Number(cents) / 100
}

export interface ProjectAmountRow {
  id: string; address: string; status: string; group: string | null; cents: bigint
}

type IssueReason = keyof typeof suggestions
const suggestions = {
  'unverified-formula': 'Recalculate and verify the cell, then use a saved values-only copy for the report.',
  'missing-record-id': 'Supply the original identifier as text.',
  'duplicate-record-id': 'Check the original rows. If this identifier can repeat, explicitly use repeatable IDs for totals or choose a unique transaction key for a comparison.',
  'numeric-identifier': 'Check the original identifier for leading zeros or digits lost to number precision. Restore the original text in a copy if needed.',
  'missing-status': 'Supply the recorded status before applying the filter.',
  'missing-group': 'Supply the recorded group label.',
  'invalid-amount': 'Confirm the amount and its unit. Enter a signed decimal with at most two fractional digits.',
  'missing-date': 'Supply the original observation date.',
  'invalid-date': 'Confirm the date and enter it as ISO text YYYY-MM-DD. Convert Excel serial dates in a copy first.',
  'missing-unit': 'Supply the confirmed unit before grouping amounts.',
  'unexpected-unit': 'Check the original unit and normalize comparable amounts in a separate copy.',
}

function isIsoDate(value: unknown) {
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return false
  const date = new Date(value + 'T00:00:00.000Z')
  return Number.isFinite(date.valueOf()) && date.toISOString().slice(0, 10) === value
}

export async function summarizeProjectTable(path: string, bytes: Buffer, input: Record<string, unknown>, onRow?: (row: ProjectAmountRow) => void) {
  if (typeof input.range !== 'string') invalid('Provide a range including its header row.')
  let bounds: ReturnType<typeof parseRange>
  try { bounds = parseRange(input.range.toUpperCase()) } catch { invalid('Provide a valid A1 range including its header row.') }
  if (bounds.endRow > 1048575 || bounds.endColumn > 16383 || rangeCellCount(bounds) > 50000 || bounds.endRow === bounds.startRow)
    invalid('Select a header and data range of up to 50,000 cells.')
  const statuses = input.includeStatuses
  if (!Array.isArray(statuses) || !statuses.length || statuses.length > 100 || statuses.some(s => typeof s !== 'string' || !s.trim()))
    invalid('Specify the status values to include.')
  const previous = input.previousTotal === undefined ? undefined : hundredths(input.previousTotal)
  if (input.previousTotal !== undefined && previous === undefined) invalid('Invalid previous-period total.')
  const idMode = input.idMode ?? 'unique'
  if (idMode !== 'unique' && idMode !== 'repeatable') invalid('Select unique or repeatable record IDs.')
  if (idMode === 'repeatable' && onRow) invalid('Row-by-row comparison requires a unique record key.')
  const expectedUnit = input.expectedUnit
  if (input.unitColumn !== undefined || expectedUnit !== undefined) {
    if (typeof input.unitColumn !== 'string' || typeof expectedUnit !== 'string' || !expectedUnit.trim())
      invalid('Specify both the unit column and its expected value.')
  }
  let cell: (row: number, col: number) => CellState | undefined
  const extension = extname(path).toLowerCase()
  if (extension === '.xlsx') {
    if (typeof input.sheet !== 'string') invalid('Specify the worksheet name for an XLSX source.')
    const book = await readBasicWorkbook(bytes)
    const sheet = book.snapshot.sheets.find(s => s.name === input.sheet)
    if (!sheet) invalid('Worksheet not found.')
    cell = (r, c) => sheet.cells[formatAddress(r, c)]
  } else if (extension === '.csv' || extension === '.tsv') {
    if (input.sheet !== undefined) invalid('CSV and TSV sources have no named worksheet.')
    if (bytes.length > 8 * 1024 * 1024) invalid('Select a CSV or TSV file up to 8 MB.')
    const rows = parseCsv(decodeCsvBuffer(bytes), extension === '.tsv' ? '\t' : undefined)
    cell = (r, c) => ({ value: rows[r]?.[c] ?? null })
  } else invalid('Select an XLSX, CSV or TSV source.')
  const headings = new Map<string, number[]>()
  for (let col = bounds.startColumn; col <= bounds.endColumn; col++) {
    const header = cell(bounds.startRow, col)
    if (header?.formula || typeof header?.value !== 'string') continue
    const name = header.value.trim()
    headings.set(name, [...headings.get(name) ?? [], col])
  }
  function column(key: string) {
    const name = input[key]
    const matches = typeof name === 'string' ? headings.get(name) : undefined
    if (matches?.length !== 1) invalid('Missing or ambiguous header: ' + String(name))
    return matches[0]!
  }
  const idCol = column('idColumn'), groupCol = column('groupColumn'), statusCol = column('statusColumn'), amountCol = column('amountColumn')
  const dateCol = input.dateColumn === undefined ? undefined : column('dateColumn')
  const unitCol = input.unitColumn === undefined ? undefined : column('unitColumn')
  const selected = [...new Set([idCol, groupCol, statusCol, amountCol, dateCol, unitCol])]
  const seen = new Map<string, string>(), totals = new Map<string, bigint>()
  const issues: { address: string; reason: IssueReason; first?: string; example?: string; severity: 'review' | 'warning' }[] = []
  const counts = new Map<IssueReason, { occurrences: number; suggestion: string }>()
  const affected = new Set<number>()
  let issueCount = 0, warningCount = 0, includedRows = 0, excludedRows = 0, populatedRows = 0, total = 0n
  function issue(row: number, col: number, reason: IssueReason, first?: string, example?: unknown, severity: 'review' | 'warning' = 'review') {
    if (severity === 'review') issueCount++
    else warningCount++
    affected.add(row)
    const count = counts.get(reason) ?? { occurrences: 0, suggestion: suggestions[reason] }
    count.occurrences++
    counts.set(reason, count)
    if (issues.length < 100) issues.push({ address: formatAddress(row, col), reason, severity, ...(first ? { first } : {}),
      ...(example === undefined ? {} : { example: String(example).slice(0, 120) }) })
  }
  for (let row = bounds.startRow + 1; row <= bounds.endRow; row++) {
    if (!selected.some(col => {
      if (col === undefined) return false
      const entry = cell(row, col)
      return entry?.formula || String(entry?.value ?? '').trim() !== ''
    })) continue
    populatedRows++
    function value(col: number) {
      const entry = cell(row, col)
      if (entry?.formula) {
        issue(row, col, 'unverified-formula')
        return null
      }
      return entry?.value
    }
    const idCell = value(idCol)
    const id = String(idCell ?? '').trim(), status = String(value(statusCol) ?? '').trim()
    const idAddress = formatAddress(row, idCol)
    if (!id) issue(row, idCol, 'missing-record-id')
    else if (seen.has(id)) issue(row, idCol, 'duplicate-record-id', seen.get(id), id, idMode === 'repeatable' ? 'warning' : 'review')
    else seen.set(id, idAddress)
    if (typeof idCell === 'number') issue(row, idCol, 'numeric-identifier', undefined, idCell,
      Number.isSafeInteger(idCell) && String(idCell).length < 16 ? 'warning' : 'review')
    if (!status) issue(row, statusCol, 'missing-status')
    if (!statuses.includes(status)) {
      onRow?.({ id, address: idAddress, status, group: null, cents: 0n })
      excludedRows++
      continue
    }
    const group = String((groupCol === idCol ? idCell : value(groupCol)) ?? '').trim(), amountCell = value(amountCol), cents = hundredths(amountCell)
    if (!group) issue(row, groupCol, 'missing-group')
    if (cents === undefined) issue(row, amountCol, 'invalid-amount', undefined, amountCell ?? '')
    if (dateCol !== undefined) {
      const date = value(dateCol)
      if (!String(date ?? '').trim()) issue(row, dateCol, 'missing-date')
      else if (!isIsoDate(date)) issue(row, dateCol, 'invalid-date', undefined, date)
    }
    if (unitCol !== undefined) {
      const unit = String(value(unitCol) ?? '').trim()
      if (!unit) issue(row, unitCol, 'missing-unit')
      else if (unit !== expectedUnit) issue(row, unitCol, 'unexpected-unit', undefined, unit)
    }
    if (cents === undefined || !group) continue
    onRow?.({ id, address: idAddress, status, group, cents })
    includedRows++
    totals.set(group, (totals.get(group) ?? 0n) + cents)
    total += cents
  }
  const criteria = { range: input.range, sheet: input.sheet ?? null, idColumn: input.idColumn, groupColumn: input.groupColumn,
    statusColumn: input.statusColumn, amountColumn: input.amountColumn, includeStatuses: statuses, previousTotal: input.previousTotal ?? null,
    idMode, dateColumn: input.dateColumn ?? null, unitColumn: input.unitColumn ?? null, expectedUnit: expectedUnit ?? null }
  const quality = { issueCount, warningCount, affectedRows: affected.size,
    findings: Array.from(counts, ([reason, details]) => ({ reason, ...details })), issues }
  if (issueCount) return { criteria, status: 'needs-review' as const, ...quality }
  if (!populatedRows) return { criteria, status: 'no-data' as const, ...quality }
  if (totals.size > 1000) invalid('Narrow the range to at most 1,000 groups.')
  return { criteria, status: 'calculated' as const, total: amount(total), groupCount: totals.size, includedRows, excludedRows, ...quality,
    groups: Array.from(totals, ([group, cents]) => ({ group, total: amount(cents), sharePercent: total === 0n ? null : (amount(cents) / amount(total)) * 100 })),
    changePercent: previous === undefined || previous === 0n ? null : (amount(total - previous) / amount(previous)) * 100 }
}

export function compareAmountRows(previous: Map<string, ProjectAmountRow>, current: Map<string, ProjectAmountRow>, offset: number) {
  const describe = (row: ProjectAmountRow | undefined) => row ? {
    address: row.address, status: row.status, group: row.group, included: row.group !== null,
    contribution: amount(row.cents),
  } : null
  const changes = []
  let changeCount = 0, difference = 0n
  for (const id of new Set([...previous.keys(), ...current.keys()])) {
    const old = previous.get(id), next = current.get(id)
    if (old && next && old.status === next.status && old.group === next.group && old.cents === next.cents) continue
    const delta = (next?.cents ?? 0n) - (old?.cents ?? 0n)
    difference += delta
    if (changeCount++ < offset || changes.length >= 40) continue
    const kind = !old ? 'added' : !next ? 'removed' : old.group === null && next.group !== null ? 'entered-filter'
      : old.group !== null && next.group === null ? 'left-filter' : 'changed'
    changes.push({ id, kind, previous: describe(old), current: describe(next), delta: amount(delta) })
  }
  if (offset > changeCount) invalid('The offset exceeds the number of record differences.')
  return { changeCount, difference: amount(difference), changes,
    ...(offset + changes.length < changeCount ? { nextOffset: offset + changes.length } : {}) }
}
