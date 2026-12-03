type Cell = string | number | boolean | null | undefined

export type SeriesOrientation = 'row' | 'column'

export function chartCategoryVector(
  grid: readonly (readonly Cell[])[],
  cachedCount: number,
  orientation?: SeriesOrientation,
): Cell[] {
  const rows = grid.length
  const columns = grid[0]?.length ?? 0
  if (rows <= 1 || columns <= 1 || cachedCount === rows * columns) return grid.flat()
  const lastRow = [...(grid[rows - 1] ?? [])]
  const lastColumn = grid.map((line) => line[line.length - 1])
  if (orientation === 'row') return lastRow
  if (orientation === 'column') return lastColumn
  if (cachedCount === columns && cachedCount !== rows) return lastRow
  if (cachedCount === rows && cachedCount !== columns) return lastColumn
  return columns >= rows ? lastRow : lastColumn
}

export function seriesOrientation(bounds: {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}): SeriesOrientation | undefined {
  if (bounds.startRow === bounds.endRow && bounds.startColumn !== bounds.endColumn) return 'row'
  if (bounds.startColumn === bounds.endColumn && bounds.startRow !== bounds.endRow) return 'column'
  return undefined
}
