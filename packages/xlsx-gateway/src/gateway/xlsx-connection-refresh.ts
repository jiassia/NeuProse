import { listWorkbookQueries, parseConnections, type PartReader } from './xlsx-connections'

export type { PartReader }

export interface RefreshableQuery {
  readonly id: string
  readonly name: string

  readonly kind: 'web'

  readonly source: string
  readonly sheetName: string

  readonly range: string

  readonly headerRows: number

  readonly totalsRows: number

  readonly hasTable: boolean
}

export interface RefreshTarget {
  readonly sheetName: string

  readonly startRow: number

  readonly startColumn: number
  readonly width: number
  readonly height: number
}

export interface RefreshedTable {
  readonly headers: readonly string[]
  readonly rows: readonly (readonly string[])[]
}

export type RefreshCell = string | number | null

export interface TableRefreshShape {

  readonly headerRows: number

  readonly totalsRows: number

  readonly hasTable: boolean
}

export interface TableRefreshPlan {

  readonly startRow: number

  readonly values: readonly (readonly RefreshCell[])[]

  readonly droppedRows: number

  readonly droppedColumns: number
}

export async function refreshableQueriesOf(read: PartReader): Promise<RefreshableQuery[]> {
  const queries = await listWorkbookQueries(read)
  if (queries.length === 0) return []
  const connectionsXml = await read('xl/connections.xml')
  const ids = connectionsXml === undefined ? [] : parseConnections(connectionsXml).map((c) => c.id)
  const out: RefreshableQuery[] = []
  for (const [index, query] of queries.entries()) {
    const id = ids[index]
    if (id === undefined || query.kind !== 'web' || !query.source || !query.destination) continue
    out.push({
      id,
      name: query.name,
      kind: 'web',
      source: query.source,
      sheetName: query.destination.sheet,
      range: query.destination.range,
      headerRows: query.destination.headerRows,
      totalsRows: query.destination.totalsRows,
      hasTable: query.destination.hasTable,
    })
  }
  return out
}

export async function connectionSourceOf(
  read: PartReader,
  connectionId: string,
): Promise<string | null> {
  const connectionsXml = await read('xl/connections.xml')
  if (connectionsXml === undefined) return null
  const connection = parseConnections(connectionsXml).find((c) => c.id === connectionId)
  const query = connection?.query

  return query?.kind === 'web' && query.source ? query.source : null
}

function columnOf(letters: string): number {
  let index = 0
  for (const ch of letters) index = index * 26 + (ch.charCodeAt(0) - 64)
  return index - 1
}

const A1_CELL = /^([A-Za-z]{1,3})([1-9][0-9]{0,6})$/

const MAX_GRID_ROWS = 1_048_576
const MAX_GRID_COLUMNS = 16_384

const MAX_TARGET_CELLS = 1_000_000

export function a1RangeToTarget(range: string, sheetName: string): RefreshTarget | null {
  const parts = range.split(':')
  const first = A1_CELL.exec(parts[0]?.trim() ?? '')
  if (!first) return null
  const last = parts.length > 1 ? A1_CELL.exec(parts[1]?.trim() ?? '') : null
  const startRow = Number(first[2]) - 1
  const startColumn = columnOf(first[1]!.toUpperCase())
  const endRow = last ? Number(last[2]) - 1 : startRow
  const endColumn = last ? columnOf(last[1]!.toUpperCase()) : startColumn
  if (startRow < 0 || startColumn < 0) return null
  if (endRow < startRow || endColumn < startColumn) return null
  if (endRow >= MAX_GRID_ROWS || endColumn >= MAX_GRID_COLUMNS) return null
  const width = endColumn - startColumn + 1
  const height = endRow - startRow + 1
  if (width * height > MAX_TARGET_CELLS) return null
  return { sheetName, startRow, startColumn, width, height }
}

const PLAIN_NUMBER = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/

function refreshCellValue(text: string | undefined): RefreshCell {
  if (text === undefined || text === '') return null
  const trimmed = text.trim()
  if (!PLAIN_NUMBER.test(trimmed)) return text
  const value = Number(trimmed)
  return Number.isFinite(value) ? value : text
}

export function planTableRefresh(
  target: RefreshTarget,
  table: RefreshedTable,
  shape: TableRefreshShape,
): TableRefreshPlan {
  const headerRows = Math.max(0, shape.headerRows)

  const preserveHeader = shape.hasTable && headerRows > 0
  const top = preserveHeader ? Math.min(headerRows, target.height) : 0
  const bottom = Math.max(top, target.height - Math.max(0, shape.totalsRows))
  const sourceRows: readonly (readonly string[])[] = preserveHeader
    ? table.rows
    : [table.headers, ...table.rows]
  const capacity = bottom - top
  const values: RefreshCell[][] = []
  for (let row = 0; row < capacity; row++) {
    const source = sourceRows[row]
    const cells: RefreshCell[] = []
    for (let column = 0; column < target.width; column++) {
      cells.push(refreshCellValue(source?.[column]))
    }
    values.push(cells)
  }

  let sourceWidth = 0
  for (const row of [table.headers, ...table.rows]) {
    sourceWidth = Math.max(sourceWidth, row.length)
  }
  return {
    startRow: target.startRow + top,
    values,
    droppedRows: Math.max(0, sourceRows.length - capacity),
    droppedColumns: Math.max(0, sourceWidth - target.width),
  }
}
