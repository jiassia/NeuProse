import type { LazyWorkbookState } from './univer-state'

export type ProjectionValue = string | number | boolean | null

export interface ColumnProjection {

  readonly startRow: number
  readonly values: ProjectionValue[]
  readonly styleIndex: (number | undefined)[]
}

export interface LargeFilterSheet {
  readonly projections: Map<number, ColumnProjection>

  opsStamp: number

  readonly hiddenByColumn: Map<number, Set<number>>

  active: boolean

  pending: Promise<void> | null

  generation: number
}

const sheets = new WeakMap<LazyWorkbookState, Map<string, LargeFilterSheet>>()

export function largeFilterSheet(state: LazyWorkbookState, sheetId: string): LargeFilterSheet {
  let perSheet = sheets.get(state)
  if (!perSheet) {
    perSheet = new Map()
    sheets.set(state, perSheet)
  }
  let entry = perSheet.get(sheetId)
  if (!entry) {
    entry = {
      projections: new Map(),
      opsStamp: state.editJournal.structuralOps.get(sheetId)?.length ?? 0,
      hiddenByColumn: new Map(),
      active: false,
      pending: null,
      generation: 0,
    }
    perSheet.set(sheetId, entry)
  }
  return entry
}

export function resetLargeFilter(state: LazyWorkbookState, sheetId: string): void {
  const entry = sheets.get(state)?.get(sheetId)
  if (!entry) return
  entry.active = false
  entry.hiddenByColumn.clear()
  entry.generation += 1
}

export function largeFilterOwnsSpan(state: LazyWorkbookState, sheetId: string): boolean {
  return sheets.get(state)?.get(sheetId)?.active === true
}

export function largeFilterHiddenRows(
  state: LazyWorkbookState,
  sheetId: string,
): ReadonlySet<number> | undefined {
  const entry = sheets.get(state)?.get(sheetId)
  if (!entry?.active) return undefined
  const union = new Set<number>()
  for (const rows of entry.hiddenByColumn.values()) for (const row of rows) union.add(row)
  return union
}
