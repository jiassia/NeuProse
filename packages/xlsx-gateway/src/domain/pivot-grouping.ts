export type PivotDateUnit = 'year' | 'quarter' | 'month'

export type PivotFieldGrouping =
  | { readonly kind: 'date'; readonly dateUnit: PivotDateUnit }
  | {
      readonly kind: 'range'

      readonly rangeStep: number

      readonly rangeStart?: number | undefined
    }

export type PivotGroupSourceValue = string | number | boolean | null | undefined

const MONTH_LABELS = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
]

export interface PivotGroupValue {
  readonly label: string
  readonly sort: number | null
}

const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30)
const DAY_MS = 86_400_000

const EXCEL_PHANTOM_LEAP_SERIAL = 60

export function parseDateParts(value: string | number): { year: number; month: number } | null {
  if (typeof value === 'number') {
    if (!Number.isFinite(value) || value < 0 || value > 2_958_465) return null
    const serial = Math.floor(value)
    if (serial === EXCEL_PHANTOM_LEAP_SERIAL) return { year: 1900, month: 2 }
    const shift = serial < EXCEL_PHANTOM_LEAP_SERIAL ? 1 : 0
    const date = new Date(EXCEL_EPOCH_UTC + (serial + shift) * DAY_MS)
    return { year: date.getUTCFullYear(), month: date.getUTCMonth() + 1 }
  }
  const direct = /^\s*(\d{4})[-/](\d{1,2})(?:[-/](\d{1,2}))?/.exec(value)
  if (direct) {
    const year = Number(direct[1])
    const month = Number(direct[2])
    if (month >= 1 && month <= 12) return { year, month }
    return null
  }
  const parsed = Date.parse(value)
  if (!Number.isFinite(parsed)) return null
  const date = new Date(parsed)
  return { year: date.getFullYear(), month: date.getMonth() + 1 }
}

function formatBoundary(value: number): string {
  return String(Number(value.toFixed(10)))
}

export function groupValue(
  grouping: PivotFieldGrouping,
  value: PivotGroupSourceValue,
): PivotGroupValue {
  if (value === null || value === undefined || value === '') {
    return { label: '', sort: null }
  }
  if (grouping.kind === 'date') {
    if (typeof value === 'boolean') return { label: String(value), sort: null }
    const parts = parseDateParts(value)
    if (!parts) return { label: String(value), sort: null }
    if (grouping.dateUnit === 'year') {
      return { label: String(parts.year), sort: parts.year }
    }
    if (grouping.dateUnit === 'quarter') {

      const quarter = Math.floor((parts.month - 1) / 3) + 1
      return { label: `Q${quarter}`, sort: quarter }
    }
    return { label: MONTH_LABELS[parts.month - 1]!, sort: parts.month }
  }
  const numeric = typeof value === 'number' ? value : Number(String(value).trim())
  if (!Number.isFinite(numeric)) return { label: String(value), sort: null }
  const start = grouping.rangeStart ?? 0
  const step = grouping.rangeStep
  const bucketStart =
    start +
    rangeBucketIndex((numeric - start) / step, (Math.abs(numeric) + Math.abs(start)) / step) * step

  return {
    label: `${formatBoundary(bucketStart)}-${formatBoundary(bucketStart + step)}`,
    sort: bucketStart,
  }
}

function rangeBucketIndex(quotient: number, magnitude: number): number {
  const nearest = Math.round(quotient)
  if (Math.abs(quotient - nearest) <= magnitude * 4 * Number.EPSILON) return nearest
  return Math.floor(quotient)
}

export function groupLabel(grouping: PivotFieldGrouping, value: PivotGroupSourceValue): string {
  return groupValue(grouping, value).label
}

export function isValidGrouping(grouping: unknown): grouping is PivotFieldGrouping {
  if (typeof grouping !== 'object' || grouping === null) return false
  const candidate = grouping as {
    kind?: unknown
    dateUnit?: unknown
    rangeStep?: unknown
    rangeStart?: unknown
  }
  if (candidate.kind === 'date') {
    return (
      candidate.dateUnit === 'year' ||
      candidate.dateUnit === 'quarter' ||
      candidate.dateUnit === 'month'
    )
  }
  if (candidate.kind === 'range') {
    return (
      typeof candidate.rangeStep === 'number' &&
      Number.isFinite(candidate.rangeStep) &&
      candidate.rangeStep > 0 &&
      (candidate.rangeStart === undefined ||
        (typeof candidate.rangeStart === 'number' && Number.isFinite(candidate.rangeStart)))
    )
  }
  return false
}
