export const PIVOT_AGGREGATIONS = [
  'sum',
  'count',
  'average',
  'max',
  'min',
  'product',
  'countNums',
  'stdDev',
  'stdDevp',
  'var',
  'varp',
] as const
export type PivotAggregation = (typeof PIVOT_AGGREGATIONS)[number]

export const PIVOT_SHOW_DATA_AS = [
  'percentOfTotal',
  'percentOfRow',
  'percentOfCol',
  'percentOfParentRow',
  'percentOfParentCol',
  'index',
  'percentOf',
  'percentOfParent',
  'difference',
  'percentDiff',
  'runTotal',
  'percentOfRunningTotal',
  'rankAscending',
  'rankDescending',
] as const
export type PivotShowDataAs = (typeof PIVOT_SHOW_DATA_AS)[number]

export const PIVOT_SHOW_DATA_AS_BASE_FIELD: readonly PivotShowDataAs[] = [
  'percentOf',
  'percentOfParent',
  'difference',
  'percentDiff',
  'runTotal',
  'percentOfRunningTotal',
  'rankAscending',
  'rankDescending',
]

export const PIVOT_SHOW_DATA_AS_BASE_ITEM: readonly PivotShowDataAs[] = [
  'percentOf',
  'difference',
  'percentDiff',
]

export function showDataAsNeedsBaseField(mode: PivotShowDataAs): boolean {
  return PIVOT_SHOW_DATA_AS_BASE_FIELD.includes(mode)
}

export function showDataAsNeedsBaseItem(mode: PivotShowDataAs): boolean {
  return PIVOT_SHOW_DATA_AS_BASE_ITEM.includes(mode)
}

export function showDataAsToOoxml(mode: PivotShowDataAs): string {
  return mode === 'percentOf' ? 'percent' : mode
}

export function showDataAsFromOoxml(value: string): PivotShowDataAs | null {
  if (value === 'percent') return 'percentOf'
  return isPivotShowDataAs(value) ? value : null
}

export const PIVOT_BASE_ITEM_PREVIOUS = 1048828
export const PIVOT_BASE_ITEM_NEXT = 1048829

export const AGG_CAPTIONS: Record<PivotAggregation, string> = {
  sum: 'Sum',
  count: 'Count',
  average: 'Average',
  max: 'Max',
  min: 'Min',
  product: 'Product',
  countNums: 'Count',
  stdDev: 'StdDev',
  stdDevp: 'StdDevp',
  var: 'Var',
  varp: 'Varp',
}

export function defaultDataFieldCaption(agg: PivotAggregation, field: string): string {
  return `${AGG_CAPTIONS[agg]} of ${field}`
}

const NON_PERCENT_MODES: readonly string[] = [
  'difference',
  'runTotal',
  'rankAscending',
  'rankDescending',
  'index',
]

export function showDataAsIsPercent(mode: PivotShowDataAs | undefined): boolean {
  return mode !== undefined && !NON_PERCENT_MODES.includes(mode)
}

export function isPivotAggregation(value: string): value is PivotAggregation {
  return (PIVOT_AGGREGATIONS as readonly string[]).includes(value)
}

export function isPivotShowDataAs(value: string): value is PivotShowDataAs {
  return (PIVOT_SHOW_DATA_AS as readonly string[]).includes(value)
}

export interface PivotPageFieldSpec {
  readonly field: string
  readonly item?: string | undefined
}

export function normalizePivotPageFields(
  pageFields: readonly (string | PivotPageFieldSpec)[] | undefined,
): PivotPageFieldSpec[] {
  return (pageFields ?? []).map((entry) =>
    typeof entry === 'string' ? { field: entry } : { field: entry.field, item: entry.item },
  )
}
