import { columnLabel } from './cell-address'
import type { PivotDefinition, PivotLayoutLine } from '../gateway/xlsx-pivot'

const MAX_PIVOT_CHART_ROWS = 500
const MAX_PIVOT_CHART_SERIES = 20

export interface PivotChartBounds {
  readonly startRow: number
  readonly startColumn: number
  readonly endRow: number
  readonly endColumn: number
}

export interface PivotChartSeries {
  readonly name: string
  readonly categories: readonly string[]
  readonly values: readonly number[]
  readonly valuesRef?: string | undefined
  readonly categoriesRef?: string | undefined
}

export interface PivotChartData {
  readonly title: string
  readonly series: readonly PivotChartSeries[]

  readonly truncated: boolean
}

type OutputCell = string | number | boolean | null | undefined

function memberCaption(definition: PivotDefinition, field: number, member: number): string {
  const item = definition.fieldItems[field]?.[member]
  if (!item || item.x === null) return ''
  return String(definition.fields[field]?.sharedItems[item.x] ?? '')
}

function dataLineLabel(
  definition: PivotDefinition,
  axisFields: readonly number[],
  line: PivotLayoutLine,
): string {
  const parts: string[] = []
  for (let level = 0; level < axisFields.length; level += 1) {
    const field = axisFields[level]
    const member = line.members[level]
    if (field === undefined || member === null || member === undefined) continue
    parts.push(
      field === -2
        ? (definition.dataFields[member]?.name ?? '')
        : memberCaption(definition, field, member),
    )
  }
  return parts.filter((part) => part !== '').join(' - ')
}

function toNumber(value: OutputCell): number {
  if (typeof value === 'number' && Number.isFinite(value)) return value
  const numeric = Number(String(value ?? '').trim())
  return String(value ?? '').trim() !== '' && Number.isFinite(numeric) ? numeric : 0
}

function columnRef(sheetName: string, column: number, fromRow: number, toRow: number): string {
  const col = columnLabel(column)
  const name = sheetName.replace(/'/g, "''")
  return `'${name}'!$${col}$${fromRow + 1}:$${col}$${toRow + 1}`
}

export function buildPivotChartData(
  definition: PivotDefinition,
  sheetName: string,
  bounds: PivotChartBounds,
  outputValues: readonly (readonly OutputCell[])[],
): PivotChartData {

  const allDataRows = definition.rowLines.flatMap((line, index) =>
    line.t === 'data' ? [index] : [],
  )
  const allDataCols = definition.colLines.flatMap((line, index) =>
    line.t === 'data' ? [index] : [],
  )
  const truncated =
    allDataRows.length > MAX_PIVOT_CHART_ROWS || allDataCols.length > MAX_PIVOT_CHART_SERIES
  const dataRows = allDataRows.slice(0, MAX_PIVOT_CHART_ROWS)
  const dataCols = allDataCols.slice(0, MAX_PIVOT_CHART_SERIES)

  if (dataRows.length === 0 || dataCols.length === 0) {
    return { title: definition.dataFields[0]?.name ?? 'PivotChart', series: [], truncated }
  }

  const rowsContiguous = dataRows.every((rowIndex, i) => rowIndex === dataRows[0]! + i)
  const firstOutRow = bounds.startRow + definition.firstDataRow + (dataRows[0] ?? 0)
  const lastOutRow =
    bounds.startRow + definition.firstDataRow + (dataRows[dataRows.length - 1] ?? 0)

  const categories = dataRows.map((rowIndex) => {
    const label = dataLineLabel(definition, definition.rowFields, definition.rowLines[rowIndex]!)
    return label === '' ? 'Total' : label
  })

  const categoriesRef =
    rowsContiguous && definition.firstDataCol === 1
      ? columnRef(sheetName, bounds.startColumn, firstOutRow, lastOutRow)
      : undefined

  const series: PivotChartSeries[] = dataCols.map((colIndex, seriesIndex) => {
    const line = definition.colLines[colIndex]!
    const label = dataLineLabel(definition, definition.colFields, line)
    const name =
      label !== ''
        ? label
        : (definition.dataFields[line.dataField]?.name ?? `Series ${seriesIndex + 1}`)
    const outColumn = bounds.startColumn + definition.firstDataCol + colIndex
    const values = dataRows.map((rowIndex) =>
      toNumber(
        outputValues[definition.firstDataRow + rowIndex]?.[definition.firstDataCol + colIndex],
      ),
    )
    return {
      name,
      categories,
      values,
      ...(rowsContiguous
        ? { valuesRef: columnRef(sheetName, outColumn, firstOutRow, lastOutRow) }
        : {}),
      ...(categoriesRef !== undefined ? { categoriesRef } : {}),
    }
  })

  const title = definition.dataFields.length === 1 ? definition.dataFields[0]!.name : 'PivotChart'
  return { title, series, truncated }
}
