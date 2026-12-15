import { createHash } from 'node:crypto'
import { parseRange, formatAddress, rangeAddresses, type RangeBounds } from '@neuprose/xlsx-gateway/domain/cell-address'
import { createBufferEntrySource, readBasicWorkbook } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import { decodeCsvBuffer, parseCsv } from '@neuprose/xlsx-gateway/gateway/csv-import'
import { resolveRelTarget } from '@neuprose/xlsx-gateway/gateway/xlsx-drawing-add'
import { decodeXmlText } from '@neuprose/xlsx-gateway/gateway/xlsx-escapes'
import { parseRelationships, parseSheetElements } from '@neuprose/xlsx-gateway/gateway/xlsx-sheets'
import { inferWorksheetAddresses } from '@neuprose/xlsx-gateway/gateway/xlsx-structure'
import type { CellState } from '@neuprose/xlsx-gateway/domain/workbook.types'
import type { SceneDataset } from '@neuprose/pipelines/slides'

const decimal = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i

// Compare decimal spellings without first rounding the source through Number.
function decimalKey(text: string) {
  const [mantissa, exponent = '0'] = text.trim().toLowerCase().split('e')
  const [whole, fraction = ''] = mantissa!.replace(/^[-+]/, '').split('.')
  const digits = (whole + fraction).replace(/^0+/, '')
  if (!digits) return '0'
  let significantLength = digits.length
  while (digits[significantLength - 1] === '0') significantLength--
  const significant = digits.slice(0, significantLength)
  return (mantissa!.startsWith('-') ? '-' : '') + significant + 'e' +
    (Number(exponent) - fraction.length + digits.length - significant.length)
}

function assertRoundTrip(value: number, address: string, sourceText?: string) {
  if ((Number.isInteger(value) && !Number.isSafeInteger(value)) ||
      (sourceText !== undefined && decimalKey(sourceText) !== decimalKey(String(value))))
    throw new Error('Value cannot round-trip at ' + address)
}

async function readStoredCells(bytes: Buffer, sheetName: string, bounds: RangeBounds) {
  // The workbook snapshot has already converted numeric cells to JS numbers.
  const zip = await createBufferEntrySource(bytes)
  const workbook = 'xl/workbook.xml'
  const sheet = parseSheetElements(await zip.readText(workbook)).find(item => item.name === sheetName)
  const relationship = parseRelationships(await zip.readText('xl/_rels/workbook.xml.rels'))
    .find(item => item.id && item.id === sheet?.relationshipId)
  if (!relationship || relationship.external || !relationship.type.endsWith('/worksheet'))
    throw new Error('Worksheet part not found')
  const path = resolveRelTarget(workbook, relationship.target.replace(/^\/?xl\//, ''))
  const xml = inferWorksheetAddresses(await zip.readText(path))
  const selected = new Set(rangeAddresses(bounds))
  const cells = new Map<string, { formula: boolean; numericText?: string }>()
  for (const [, attributes, body = ''] of xml.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
    const address = /(?:^|\s)r="([^"]+)"/.exec(attributes ?? '')?.[1]
    if (!address || !selected.has(address)) continue
    if (cells.has(address)) throw new Error('Duplicate worksheet cell at ' + address)
    const type = /(?:^|\s)t="([^"]+)"/.exec(attributes ?? '')?.[1]
    const rawValue = type === undefined || type === 'n' ? /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(body)?.[1] : undefined
    cells.set(address, { formula: /<f(?=[\s/>])/.test(body),
      ...(rawValue === undefined ? {} : { numericText: decodeXmlText(rawValue).trim() }) })
  }
  return cells
}

async function readResearchRange(bytes: Buffer, path: string, range: string, sheetName?: string) {
  const bounds = parseRange(range)
  if (!bounds || !/^[A-Z]{1,3}[1-9]\d{0,6}:[A-Z]{1,3}[1-9]\d{0,6}$/.test(range) ||
      bounds.endRow <= bounds.startRow || bounds.endColumn <= bounds.startColumn ||
      bounds.endRow - bounds.startRow > 1000 || bounds.endColumn - bounds.startColumn > 12)
    throw new Error('Select a header, category column, and up to 12 numeric series and 1000 data rows')
  let cell: (r: number, c: number) => CellState | undefined
  let storedCells: Awaited<ReturnType<typeof readStoredCells>> | undefined
  let anchor: string
  if (/\.xlsx$/i.test(path)) {
    const { snapshot } = await readBasicWorkbook(bytes)
    const sheet = snapshot.sheets.find(s => s.name === sheetName)
    if (!sheet) throw new Error('Worksheet not found')
    storedCells = await readStoredCells(bytes, sheet.name, bounds)
    cell = (r, c) => sheet.cells[formatAddress(r, c)]
    anchor = sheet.name + '!' + range
  } else if (/\.csv$/i.test(path)) {
    if (sheetName || bytes.length > 8 * 1024 * 1024) throw new Error('Select a CSV up to 8 MB without a worksheet name')
    const rows = parseCsv(decodeCsvBuffer(bytes))
    cell = (r, c) => ({ value: rows[r]?.[c] ?? null })
    anchor = 'range: ' + range
  } else throw new Error('Expected XLSX or CSV')
  const value = (r: number, c: number) => {
    const v = cell(r, c)
    const address = formatAddress(r, c)
    const stored = storedCells?.get(address)
    if (v?.formula || stored?.formula) throw new Error('Formula-backed data must be verified and saved as values: ' + address)
    if (stored?.numericText !== undefined) {
      const parsed = v?.value
      const n = typeof parsed === 'number' ? parsed :
        typeof parsed === 'string' && parsed.trim() === stored.numericText ? Number(parsed) : NaN
      if (!decimal.test(stored.numericText) || !Number.isFinite(n)) throw new Error('Non-numeric result at ' + address)
      assertRoundTrip(n, address, stored.numericText)
      return n
    }
    if (storedCells && typeof v?.value === 'number') throw new Error('Missing stored numeric value at ' + address)
    return v?.value ?? null
  }
  const sha256 = createHash('sha256').update(bytes).digest('hex')
  return { bounds, value, research: { sourcePath: path, sha256, anchor, label: range } }
}

/** Preserve stored numeric values. Never guess date formats, units, formula results, or blanks. */
export async function readResearchDataset(bytes: Buffer, path: string, range: string, sheetName?: string) {
  const { bounds, value, research } = await readResearchRange(bytes, path, range, sheetName)
  const { sha256 } = research
  const data: SceneDataset = { id: 'dataset:' + createHash('sha256').update(JSON.stringify([path, sha256, sheetName, range])).digest('hex').slice(0, 40),
    unit: '', sourceIds: [], categories: [], series: [] }
  for (let c = bounds.startColumn + 1; c <= bounds.endColumn; c++) {
    const name = value(bounds.startRow, c)
    if (typeof name !== 'string' || !name.trim() || data.series.some(s => s.name === name)) throw new Error('Missing or ambiguous series heading')
    data.series.push({ name, values: [] })
  }
  for (let r = bounds.startRow + 1; r <= bounds.endRow; r++) {
    const category = value(r, bounds.startColumn)
    if (category === null || !String(category).trim()) throw new Error('Missing category at ' + formatAddress(r, bounds.startColumn))
    data.categories.push(String(category))
    for (const [i, series] of data.series.entries()) {
      const c = bounds.startColumn + i + 1, v = value(r, c)
      if (v === null || v === '') { series.values.push(null); continue }
      const address = formatAddress(r, c)
      const n = typeof v === 'number' ? v : typeof v === 'string' && decimal.test(v.trim()) ? Number(v) : NaN
      if (!Number.isFinite(n)) throw new Error('Non-numeric result at ' + address)
      assertRoundTrip(n, address, typeof v === 'string' ? v : undefined)
      series.values.push(n)
    }
  }
  return { data, research }
}

/** Read the same verified cells as an editable text grid when no numeric series can be bound. */
export async function readResearchTableGrid(bytes: Buffer, path: string, range: string, sheetName?: string) {
  const { bounds, value, research } = await readResearchRange(bytes, path, range, sheetName)
  if (bounds.endRow - bounds.startRow >= 60) throw new Error('Select up to 60 rows for an editable table')
  const rows = Array.from({ length: bounds.endRow - bounds.startRow + 1 }, (_, row) =>
    Array.from({ length: bounds.endColumn - bounds.startColumn + 1 }, (_, column) =>
      String(value(bounds.startRow + row, bounds.startColumn + column) ?? '')))
  return { research, headers: rows[0]!, rows: rows.slice(1) }
}
