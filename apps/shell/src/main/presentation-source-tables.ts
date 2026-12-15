import { createHash } from 'node:crypto'
import { sourceTableHash, type SceneSourceTable } from '@neuprose/pipelines/slides'

export interface ParsedSourceTable {
  table: SceneSourceTable
  rawRows: string[]
  format: 'markdown' | 'csv' | 'tsv' | 'word'
}

const sha = (value: string) => createHash('sha256').update(value).digest('hex')
const normalize = (value: string) => value.replace(/\s+/g, ' ').trim()

function csvRow(line: string): string[] | undefined {
  const cells: string[] = []
  let index = 0
  while (index <= line.length) {
    let value = ''
    if (line[index] === '"') {
      index++
      let closed = false
      while (index < line.length) {
        if (line[index] !== '"') value += line[index++]
        else if (line[index + 1] === '"') {
          value += '"'
          index += 2
        } else {
          index++
          closed = true
          break
        }
      }
      if (!closed || (index < line.length && line[index] !== ',')) return undefined
    } else {
      while (index < line.length && line[index] !== ',') {
        if (line[index] === '"') return undefined
        value += line[index++]
      }
    }
    cells.push(value)
    if (index >= line.length) return cells
    index++
    if (index === line.length) {
      cells.push('')
      return cells
    }
  }
  return cells
}

function markdownRow(line: string): string[] | undefined {

  if (/\\|`|<\/?(?:table|tr|td|th)\b/i.test(line)) return undefined
  const value = line.trim().replace(/^\|/, '').replace(/\|$/, '')
  return value.split('|').map((cell) => cell.trim())
}

export function parsePresentationSourceTables(text: string, sourceId: string): ParsedSourceTable[] {
  const sourceHash = sha(text)
  const lines = text.replace(/\r\n?/g, '\n').split('\n')
  const tables: ParsedSourceTable[] = []
  for (let start = 0; start < lines.length; start++) {
    const headerLine = start
    const first = lines[start]
    const format = first.includes('|')
      ? 'markdown'
      : first.includes('\t')
        ? 'tsv'
        : first.includes(',')
          ? 'csv'
          : undefined
    if (!format) continue
    const delimiter = format === 'markdown' ? '|' : format === 'tsv' ? '\t' : ','
    const parse =
      format === 'markdown'
        ? markdownRow
        : format === 'tsv'
          ? (line: string) => line.split('\t')
          : csvRow
    const header = parse(first)
    if (!header || header.length < 2 || header.length > 12 || header.some((cell) => !cell.trim()))
      continue
    let cursor = start + 1
    if (format === 'markdown') {
      const separator = lines[cursor] === undefined ? undefined : markdownRow(lines[cursor])
      if (
        !separator ||
        separator.length !== header.length ||
        !separator.every((cell) => /^:?-{3,}:?$/.test(cell))
      )
        continue
      cursor++
    }
    const rows = [header]
    const rawRows = [first]
    let valid = true
    for (; cursor < lines.length; cursor++) {
      const line = lines[cursor]
      if (!line.trim()) break
      if (!line.includes(delimiter)) {

        valid = false
        break
      }
      const cells = parse(line)
      if (!cells || cells.length !== header.length || rows.length >= 2000) valid = false
      else {
        rows.push(cells)
        rawRows.push(line)
      }
    }
    const end = cursor - 1
    start = Math.max(start, end)
    if (!valid || rows.length < 2) continue
    const tableHash = sourceTableHash(rows, 1)
    const locator = { startLine: headerLine + 1, endLine: end + 1 }
    const table: SceneSourceTable = {
      id: `source-table:${sha(JSON.stringify([sourceId, sourceHash, locator.startLine, locator.endLine, tableHash])).slice(0, 24)}`,
      sourceId,
      sourceHash,
      tableHash,
      headerRows: 1,
      rows,
      locator,
    }
    tables.push({ table, rawRows, format })
  }
  return tables
}

export function sourceTableClaimMatchesRow(
  parsed: ParsedSourceTable,
  rowIndex: number,
  text: string,
): boolean {
  const raw = parsed.rawRows[rowIndex]
  if (raw === undefined) return false
  if (parsed.format === 'word') {
    try {
      const cells: unknown = JSON.parse(text)
      return Array.isArray(cells) && JSON.stringify(cells) === raw
    } catch {
      return false
    }
  }
  const variants = [raw]
  if (parsed.format === 'markdown')
    variants.push(raw.trim().replace(/^\|/, '').replace(/\|$/, '').trim())
  return variants.some((value) => normalize(value) === normalize(text))
}
