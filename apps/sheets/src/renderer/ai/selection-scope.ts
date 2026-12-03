import { columnLabel, type RangeBounds } from '@neuprose/xlsx-gateway/domain/cell-address'
import type { FrozenSelection } from './tools'

export interface ScopeChip {

  readonly range: string | null

  readonly locked: boolean

  readonly columns?: readonly string[]
}

export function resolveScopeChip(
  runScope: FrozenSelection | null | undefined,
  liveScope: FrozenSelection | null,
  dismissed: boolean,
): ScopeChip {
  const scope = runScope !== undefined ? runScope : dismissed ? null : liveScope
  return {
    range: scope?.a1 ?? null,
    locked: runScope !== undefined,
    ...(scope?.columns ? { columns: scope.columns } : {}),
  }
}

export interface DataExtent {
  readonly lastRow: number
  readonly lastColumn: number
}

export interface SheetSize {
  readonly rowCount: number
  readonly columnCount: number
}

const MAX_HEADER_CHARS = 24

const MAX_NAMED_COLUMNS = 3

export function clampBoundsToExtent(
  bounds: RangeBounds,
  extent: DataExtent,
  size: SheetSize,
): RangeBounds {
  const cap = (start: number, end: number, last: number, axisEnd: number): number =>
    end >= axisEnd - 1 && start <= last ? Math.min(end, last) : end
  return {
    startRow: bounds.startRow,
    startColumn: bounds.startColumn,
    endRow: cap(bounds.startRow, bounds.endRow, extent.lastRow, size.rowCount),
    endColumn: cap(bounds.startColumn, bounds.endColumn, extent.lastColumn, size.columnCount),
  }
}

export function boundsToA1(bounds: RangeBounds): string {
  const start = `${columnLabel(bounds.startColumn)}${bounds.startRow + 1}`
  if (bounds.startRow === bounds.endRow && bounds.startColumn === bounds.endColumn) return start
  return `${start}:${columnLabel(bounds.endColumn)}${bounds.endRow + 1}`
}

export function columnScopeHeaders(
  bounds: RangeBounds,
  extent: DataExtent,
  headerAt: (column: number) => string,
): readonly string[] | null {
  if (extent.lastRow < 0) return null
  if (bounds.startRow !== 0 || bounds.endRow < extent.lastRow) return null
  if (bounds.endColumn - bounds.startColumn + 1 > MAX_NAMED_COLUMNS) return null
  const headers: string[] = []
  for (let column = bounds.startColumn; column <= bounds.endColumn; column += 1) {
    const header = headerAt(column).trim()

    if (!header) return null
    headers.push(
      header.length > MAX_HEADER_CHARS ? `${header.slice(0, MAX_HEADER_CHARS)}…` : header,
    )
  }
  return headers
}
