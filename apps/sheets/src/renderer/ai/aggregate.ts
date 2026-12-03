import type { CellScalar } from '@neuprose/xlsx-gateway/domain/workbook.types'

const MAX_DISTINCT_TRACKED = 200_000

export interface RangeAggregate {
  readonly cells: number
  readonly nonEmpty: number

  readonly distinct: number | null
  readonly numericCount: number
  readonly sum: number
  readonly min: number | null
  readonly max: number | null
  readonly average: number | null

  readonly topValues: readonly { value: string; count: number }[]

  readonly withheld: number
}

export interface RangeAggregator {
  add(value: CellScalar): void
  addRepeated(value: CellScalar, count: number): void
  addEmpty(count: number): void

  addWithheld(count: number): void
  finish(topValueCount: number): RangeAggregate
}

export function createRangeAggregator(): RangeAggregator {
  let cells = 0
  let nonEmpty = 0
  let numericCount = 0
  let sum = 0
  let min: number | null = null
  let max: number | null = null
  let overflowed = false
  let withheld = 0
  const counts = new Map<string, number>()

  const addRepeated = (value: CellScalar, count: number): void => {
    if (count <= 0) return
    cells += count
    if (value === null || value === '') return
    nonEmpty += count
    if (typeof value === 'number') {
      numericCount += count
      sum += value * count
      min = min === null ? value : Math.min(min, value)
      max = max === null ? value : Math.max(max, value)
    }
    if (overflowed) return
    const key = `${typeof value}:${String(value)}`
    const existing = counts.get(key)
    if (existing !== undefined) {
      counts.set(key, existing + count)
    } else if (counts.size >= MAX_DISTINCT_TRACKED) {
      overflowed = true
      counts.clear()
    } else {
      counts.set(key, count)
    }
  }

  return {
    add(value: CellScalar): void {
      addRepeated(value, 1)
    },
    addRepeated,
    addEmpty(count: number): void {
      if (count <= 0) return
      cells += count
    },
    addWithheld(count: number): void {
      if (count <= 0) return

      cells += count
      withheld += count
    },
    finish(topValueCount: number): RangeAggregate {
      const topValues = overflowed
        ? []
        : [...counts.entries()]
            .sort((left, right) => right[1] - left[1])
            .slice(0, Math.max(0, topValueCount))
            .map(([key, count]) => ({ value: key.slice(key.indexOf(':') + 1), count }))
      return {
        cells,
        nonEmpty,
        distinct: overflowed ? null : counts.size,
        numericCount,
        sum,
        min,
        max,
        average: numericCount > 0 ? sum / numericCount : null,
        topValues,
        withheld,
      }
    },
  }
}

const formatNumber = (value: number): string =>
  Number.isInteger(value)
    ? value.toLocaleString('en-US')
    : value.toLocaleString('en-US', { maximumFractionDigits: 4 })

export function formatRangeAggregate(
  rangeLabel: string,
  aggregate: RangeAggregate,
  topValueCount: number,
): string {
  const lines = [
    `Statistics for ${rangeLabel}:`,
    `- cells: ${formatNumber(aggregate.cells)}, non-empty: ${formatNumber(aggregate.nonEmpty)}`,
    aggregate.distinct === null
      ? `- distinct values: more than ${formatNumber(MAX_DISTINCT_TRACKED)} (tracking stopped)`
      : `- distinct values: ${formatNumber(aggregate.distinct)}`,
  ]
  if (aggregate.withheld > 0) {

    lines.push(
      `- withheld: ${formatNumber(aggregate.withheld)} cell(s) hidden from the model; ` +
        'every statistic below covers the remaining cells only',
    )
  }
  if (aggregate.numericCount > 0) {
    lines.push(
      `- numeric cells: ${formatNumber(aggregate.numericCount)}, sum: ${formatNumber(aggregate.sum)}, ` +
        `average: ${formatNumber(aggregate.average ?? 0)}, min: ${formatNumber(aggregate.min ?? 0)}, max: ${formatNumber(aggregate.max ?? 0)}`,
    )
  }
  const shown = aggregate.topValues.slice(0, Math.max(0, topValueCount))
  if (shown.length > 0) {
    lines.push('- top values by frequency:')
    for (const { value, count } of shown) {
      lines.push(
        `  ${value.length > 80 ? `${value.slice(0, 80)}…` : value}: ${formatNumber(count)}`,
      )
    }
  }
  return lines.join('\n')
}
