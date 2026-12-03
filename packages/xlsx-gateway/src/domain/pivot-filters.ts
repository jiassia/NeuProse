export interface PivotLabelFilter {
  readonly kind: 'label'

  readonly field: number
  readonly op: 'equal' | 'contains' | 'beginsWith'
  readonly value: string
}

export interface PivotValueFilter {
  readonly kind: 'value'

  readonly field: number

  readonly dataField: number
  readonly op: 'top' | 'greaterThan' | 'between'

  readonly count?: number | undefined

  readonly from?: number | undefined
  readonly to?: number | undefined
}

export type PivotFilterDef = PivotLabelFilter | PivotValueFilter

export function matchesLabelFilter(filter: PivotLabelFilter, memberLabel: string): boolean {
  const member = memberLabel.toLowerCase()
  const value = filter.value.toLowerCase()
  switch (filter.op) {
    case 'equal':
      return member === value
    case 'contains':
      return member.includes(value)
    case 'beginsWith':
      return member.startsWith(value)
  }
}

export function allowedByValueFilter<Key>(
  filter: PivotValueFilter,
  totals: readonly { readonly key: Key; readonly total: number | null }[],
): Set<Key> {
  const allowed = new Set<Key>()
  if (filter.op === 'top') {
    const ranked = totals
      .filter((entry): entry is { key: Key; total: number } => entry.total !== null)
      .map((entry, order) => ({ ...entry, order }))
      .sort((a, b) => b.total - a.total || a.order - b.order)
      .slice(0, Math.max(1, filter.count ?? 10))
    for (const entry of ranked) allowed.add(entry.key)
    return allowed
  }
  for (const entry of totals) {
    if (entry.total === null) continue
    if (filter.op === 'greaterThan') {
      if (entry.total > (filter.from ?? 0)) allowed.add(entry.key)
    } else if (
      entry.total >= (filter.from ?? Number.NEGATIVE_INFINITY) &&
      entry.total <= (filter.to ?? Number.POSITIVE_INFINITY)
    ) {
      allowed.add(entry.key)
    }
  }
  return allowed
}

export function isValidPivotFilter(filter: unknown): filter is PivotFilterDef {
  if (typeof filter !== 'object' || filter === null) return false
  const candidate = filter as Record<string, unknown>
  if (typeof candidate.field !== 'number') return false
  if (candidate.kind === 'label') {
    return (
      (candidate.op === 'equal' || candidate.op === 'contains' || candidate.op === 'beginsWith') &&
      typeof candidate.value === 'string'
    )
  }
  if (candidate.kind === 'value') {
    if (typeof candidate.dataField !== 'number') return false
    if (candidate.op === 'top') {
      return typeof candidate.count === 'number' && candidate.count >= 1
    }
    if (candidate.op === 'greaterThan') return typeof candidate.from === 'number'
    if (candidate.op === 'between') {
      return typeof candidate.from === 'number' && typeof candidate.to === 'number'
    }
    return false
  }
  return false
}
