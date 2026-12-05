import { columnLabel, formatAddress } from '@neuprose/xlsx-gateway/domain/cell-address'
import { AgentWorkspaceAuthorityError } from '@neuprose/electron-utils/agent-workspace-wire'
import { z } from 'zod'

const column = z.number().int().min(0).max(16383)
export const analysisFieldSchema = z.discriminatedUnion('kind', [
  z.object({ column, kind: z.literal('id'), allowRepeated: z.boolean().optional() }).strict(),
  z.object({ column, kind: z.literal('number') }).strict(),
  z.object({ column, kind: z.literal('date') }).strict(),
  z.object({ column, kind: z.literal('unit'), expected: z.string().trim().min(1).max(80) }).strict(),
])
export const analysisColumnSchema = column
type AnalysisField = z.infer<typeof analysisFieldSchema>

export interface AnalysisCell {
  row: number
  column: number
  address: string
  raw: string | number | boolean | null
  formattedText: string
  numberFormat?: string
  formula?: string
  withheld: boolean
  mergedAnchor?: unknown
  spill: 'none' | 'array' | 'shared'
}

export interface AnalysisRange {
  rowStart: number
  rowEnd: number
  columnStart: number
  columnEnd: number
}

export function analysisError(message: string): never {
  throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', message)
}

const lookup = (cells: readonly AnalysisCell[]) => new Map(cells.map(cell => [cell.address, cell]))
const empty = (value: AnalysisCell['raw']) => value === null || (typeof value === 'string' && !value.trim())
const datePattern = (format: string) => /[dy]/i.test(format.replace(/"[^"]*"|\[[^\]]*\]|\\./g, ''))
const dateNumber = (cell: AnalysisCell): cell is AnalysisCell & { raw: number } =>
  typeof cell.raw === 'number' && cell.numberFormat !== undefined && datePattern(cell.numberFormat)
const unsafe = (cell: AnalysisCell) => cell.withheld || cell.mergedAnchor !== undefined || cell.spill !== 'none'
const protectedCell = (cell: AnalysisCell) => unsafe(cell) || cell.formula !== undefined

function isoDate(value: unknown) {
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return false
  const parsed = new Date(value + 'T00:00:00.000Z')
  return Number.isFinite(parsed.valueOf()) && parsed.toISOString().startsWith(value + 'T')
}

function unambiguousDecimal(value: unknown) {
  if (typeof value !== 'string' || !/^[+-]?\d{1,12}(?:\.\d{1,3})?$/.test(value.trim())) return undefined
  return Number(value)
}

const qualityAdvice = {
  'missing-value': 'Fill in the original value or confirm whether the field may be missing.',
  'duplicate-id': 'Check both addresses. Allow repeatable IDs only for a field that can occur on multiple records.',
  'numeric-id': 'Confirm and restore the full original ID as text, including any leading zeros. Numeric display cannot recover lost digits.',
  'invalid-id-type': 'Use the original identifier stored as text.',
  'id-variants': 'Confirm whether the ID variants identify the same entity. The workbook keeps them separate.',
  'text-number': 'Confirm that this field is an amount or count before converting the text to a number.',
  'invalid-number': 'Check the original number, separator, precision, or date formatting before using the value.',
  'invalid-date': 'Use a valid Excel date cell or ISO text YYYY-MM-DD after confirming the original date.',
  'unexpected-unit': 'Confirm that amounts use the requested unit before combining them.',
  'unverified-formula': 'Check the actual formula and result before using it as source data.',
  'withheld-cell': 'This cell is withheld from the Agent. Inspect it directly in Sheets.',
  'unsupported-cell': 'Inspect merged and spill cells directly in Sheets before using them as input.',
}
type QualityReason = keyof typeof qualityAdvice
type Correction = { row: number; column: number; address: string; before: string; after: number }

export function validateAnalysisColumns(bounds: AnalysisRange, columns: readonly number[], hasHeader: boolean) {
  if (new Set(columns).size !== columns.length || columns.some(column => column < bounds.columnStart || column >= bounds.columnEnd))
    analysisError('Select distinct fields inside the inspected range.')
  if (bounds.rowEnd - bounds.rowStart <= Number(hasHeader)) analysisError('Select a range with at least one data row.')
}

function spellingKey(value: string) {
  return value.trim().toLowerCase().replace(/^0+(?=\d+$)/, '')
}

export function inspectAnalysisQuality(bounds: AnalysisRange, cells: readonly AnalysisCell[], fields: readonly AnalysisField[], hasHeader: boolean) {
  validateAnalysisColumns(bounds, fields.map(field => field.column), hasHeader)
  const grid = lookup(cells)
  const issues: { address: string; reason: QualityReason; severity: 'review' | 'warning'; example?: unknown; first?: string }[] = []
  const counts = new Map<QualityReason, number>(), affected = new Set<number>(), corrections: Correction[] = []
  const seen = new Map<number, Map<string, string>>(), variantIds = new Map<number, Map<string, AnalysisCell>>()
  let populatedRows = 0
  function issue(cell: AnalysisCell, reason: QualityReason, severity: 'review' | 'warning' = 'review', first?: string) {
    counts.set(reason, (counts.get(reason) ?? 0) + 1)
    affected.add(cell.row)
    if (issues.length >= 100) return
    const example = cell.withheld ? undefined : typeof cell.raw === 'string' ? cell.raw.slice(0, 120) : cell.raw
    issues.push({ address: cell.address, reason, severity, ...(first ? { first } : {}), ...(example === undefined ? {} : { example }) })
  }
  for (let row = bounds.rowStart + Number(hasHeader); row < bounds.rowEnd; row++) {
    const inputs = fields.map(field => ({ field, cell: grid.get(formatAddress(row, field.column)) }))
    if (inputs.every(({ cell }) => !cell || (empty(cell.raw) && !protectedCell(cell)))) continue
    populatedRows++
    for (const { cell, field } of inputs) {
      if (!cell) analysisError('The worksheet did not return complete field data.')
      if (cell.withheld) { issue(cell, 'withheld-cell'); continue }
      if (unsafe(cell)) { issue(cell, 'unsupported-cell'); continue }
      if (cell.formula) { issue(cell, 'unverified-formula'); continue }
      if (empty(cell.raw)) { issue(cell, 'missing-value'); continue }
      if (field.kind === 'id') {
        if (typeof cell.raw === 'number') { issue(cell, 'numeric-id'); continue }
        if (typeof cell.raw !== 'string') { issue(cell, 'invalid-id-type'); continue }
        const exact = seen.get(field.column) ?? new Map<string, string>()
        const variants = variantIds.get(field.column) ?? new Map<string, AnalysisCell>()
        const first = exact.get(cell.raw)
        const key = spellingKey(cell.raw)
        const other = variants.get(key)
        if (first) issue(cell, 'duplicate-id', field.allowRepeated ? 'warning' : 'review', first)
        else {
          exact.set(cell.raw, cell.address)
          if (other && other.raw !== cell.raw) issue(cell, 'id-variants', 'warning', other.address)
          else variants.set(key, cell)
        }
        seen.set(field.column, exact)
        variantIds.set(field.column, variants)
      } else if (field.kind === 'number') {
        if (typeof cell.raw === 'number' && Number.isFinite(cell.raw) && !dateNumber(cell)) continue
        const converted = unambiguousDecimal(cell.raw)
        if (converted === undefined || typeof cell.raw !== 'string') issue(cell, 'invalid-number')
        else {
          issue(cell, 'text-number')
          if (corrections.length < 100) corrections.push({ row, column: cell.column, address: cell.address, before: cell.raw, after: converted })
        }
      } else if (field.kind === 'date') {
        if (!isoDate(cell.raw) && !(dateNumber(cell) && cell.raw >= 0 && cell.raw <= 2_958_465)) issue(cell, 'invalid-date')
      } else if (typeof cell.raw !== 'string' || cell.raw.trim() !== field.expected) issue(cell, 'unexpected-unit')
    }
  }
  return { populatedRows, affectedRows: affected.size, issues, corrections,
    findings: Array.from(counts, ([reason, count]) => ({ reason, count, suggestion: qualityAdvice[reason] })) }
}

export function assertEmptyAnalysisCells(cells: readonly AnalysisCell[]) {
  for (const cell of cells) {
    if (cell.raw !== null || protectedCell(cell))
      throw new AgentWorkspaceAuthorityError('CONFLICT', 'The analysis output intersects occupied, withheld, merged or spill cells at ' + cell.address)
  }
}

export function planGroupedTotals(bounds: AnalysisRange, cells: readonly AnalysisCell[], idColumn: number, amountColumn: number, hasHeader: boolean,
  checks: readonly AnalysisField[] = []) {
  const fields: AnalysisField[] = [{ kind: 'id', column: idColumn, allowRepeated: true }, { kind: 'number', column: amountColumn }, ...checks]
  const quality = inspectAnalysisQuality(bounds, cells, fields, hasHeader)
  if (quality.findings.some(item => item.reason !== 'duplicate-id' && item.reason !== 'id-variants'))
    return { status: 'needs-review' as const, quality }
  const grid = lookup(cells)
  const groups = new Map<string, { id: string; amountAddresses: string[]; total: number }>()
  for (let row = bounds.rowStart + Number(hasHeader); row < bounds.rowEnd; row++) {
    const id = grid.get(formatAddress(row, idColumn))?.raw
    const amount = grid.get(formatAddress(row, amountColumn))?.raw
    if (typeof id !== 'string' || typeof amount !== 'number') continue
    const group = groups.get(id) ?? { id, amountAddresses: [], total: 0 }
    group.amountAddresses.push(`$${columnLabel(amountColumn)}$${row + 1}`)
    group.total += amount
    groups.set(id, group)
  }
  if (!groups.size) return { status: 'no-data' as const, quality }
  if (groups.size > 100 || [...groups.values()].some(group => group.amountAddresses.length > 250 || group.id.length > 255 || !Number.isFinite(group.total)))
    analysisError('Select at most 100 groups, 250 amounts per group and IDs up to 255 characters within the numeric range.')
  const label = (column: number, fallback: string) => {
    const value = hasHeader ? grid.get(formatAddress(bounds.rowStart, column)) : undefined
    return !value?.withheld && typeof value?.raw === 'string' && value.raw.trim() ? value.raw.slice(0, 255) : fallback
  }
  return { status: 'planned' as const, quality, headers: [label(idColumn, 'ID'), label(amountColumn, 'Total')],
    groups: [...groups.values()].map(group => ({ ...group, formula: '=SUM(' + group.amountAddresses.join(',') + ')' })) }
}
