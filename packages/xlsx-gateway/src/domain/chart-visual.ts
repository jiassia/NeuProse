import * as numfmt from 'numfmt'

import { columnLabel, parseAddress, parseRange, rangeCellCount } from './cell-address'

export interface SheetVisualAnchor {
  fromRow: number
  fromColumn: number
  fromRowOffset: number
  fromColumnOffset: number
  toRow: number
  toColumn: number
  toRowOffset: number
  toColumnOffset: number
}

export type ChartSeriesState = ChartSeriesVisualState

export interface SheetVisual {
  id: string
  sheetId: string
  kind: 'chart'
  anchor: SheetVisualAnchor
  chart: ChartVisualState
}

export type ChartGridValue = string | number | boolean | null | undefined

export interface ChartSeriesVisualState {
  name: string

  nameRef?: string | undefined
  categories: string[]
  values: number[]

  blanks?: number[] | undefined
  numberFormat?: string | undefined

  categoryFormat?: string | undefined
  color?: string | undefined
  trendline?: string | undefined
  valuesRef?: string | undefined
  categoriesRef?: string | undefined
  pointColors?: { index: number; color: string }[] | undefined

  explosionPct?: number | undefined

  pointExplosions?: { index: number; pct: number }[] | undefined

  lineColor?: string | undefined

  lineWidth?: number | undefined
  smooth?: boolean | undefined

  marker?: string | undefined

  categoryGroups?: { label: string; start: number; end: number }[] | undefined

  plot?: string | undefined

  secondaryAxis?: boolean | undefined
}

export interface ChartAxisInfoState {
  title?: string | undefined
  min?: number | undefined
  max?: number | undefined
  majorUnit?: number | undefined
  numFmt?: string | undefined
  majorGridlines: boolean

  hidden: boolean

  reversed: boolean

  position?: 'l' | 'r' | 't' | 'b' | undefined

  labelSize?: number | undefined
  labelColor?: string | undefined
  titleSize?: number | undefined
  titleColor?: string | undefined

  displayUnit?: number | undefined

  displayUnitLabel?: string | undefined
}

export interface ChartVisualState {
  chartTypes: string[]
  barDirection?: string | undefined
  title: string
  series: ChartSeriesVisualState[]
  legend?: 'none' | 'right' | 'bottom' | 'top' | 'left' | undefined
  axisTitles?:
    { category?: string | null | undefined; value?: string | null | undefined } | undefined

  dataLabels?:
    'none' | 'value' | 'percent' | 'category-percent' | 'category-value-percent' | undefined
  dataLabelPosition?: 'center' | 'inside-end' | 'outside-end' | undefined
  dataLabelFormat?: string | undefined
  grouping?: 'clustered' | 'stacked' | 'percentStacked' | 'standard' | undefined

  gridlines?: boolean | undefined

  valueAxis?: { min?: number | undefined; max?: number | undefined } | undefined

  categoryAxisFormat?: string | undefined

  gapWidthPct?: number | undefined

  holeSizePct?: number | undefined
  xAxis?: ChartAxisInfoState | undefined
  yAxis?: ChartAxisInfoState | undefined

  secondaryYAxis?: ChartAxisInfoState | undefined

  scatterStyle?: string | undefined

  lineMarkers?: boolean | undefined

  dispBlanksAs?: 'gap' | 'zero' | 'span' | undefined

  titleStyle?: ChartTextStyleState | undefined

  dataLabelStyle?: ChartTextStyleState | undefined

  chartAreaFill?: string | undefined

  plotAreaFill?: string | undefined
}

export interface ChartTextStyleState {
  size?: number | undefined
  bold?: boolean | undefined
  color?: string | undefined
}

export function formatCategoryLabel(raw: string, format: string | undefined): string {
  if (format === undefined || format === 'General' || raw.trim() === '') return raw
  const value = Number(raw)
  if (!Number.isFinite(value)) return raw
  try {
    return numfmt.format(format, value, { throws: false })
  } catch {
    return raw
  }
}

export function chartCategoryFormat(
  chart: Pick<ChartVisualState, 'categoryAxisFormat' | 'series'>,
): string | undefined {
  const axis = chart.categoryAxisFormat
  if (axis !== undefined && axis !== 'General') return axis
  const series = chart.series[0]?.categoryFormat
  return series !== undefined && series !== 'General' ? series : undefined
}

export interface ScatterAxis {
  min: number
  max: number
  ticks: number[]
}

export function scatterAxisBounds(
  values: readonly number[],
  explicit?: { min?: number | undefined; max?: number | undefined; majorUnit?: number | undefined },
): ScatterAxis {
  const finite = values.filter((value) => Number.isFinite(value))
  const dataMin = finite.length > 0 ? finite.reduce((min, value) => (value < min ? value : min)) : 0
  const dataMax = finite.length > 0 ? finite.reduce((max, value) => (value > max ? value : max)) : 1
  const min = explicit?.min ?? (dataMin >= 0 ? 0 : -niceCeiling(-dataMin))
  let max = explicit?.max ?? (dataMax <= 0 ? 0 : niceCeiling(dataMax))
  if (!(max > min)) max = min + 1
  const ticks = explicit?.majorUnit
    ? unitTicks(min, max, explicit.majorUnit)
    : [0, 0.25, 0.5, 0.75, 1].map((fraction) => min + fraction * (max - min))
  return { min, max, ticks }
}

export function valueAxisScale(
  dataMax: number,
  explicit?: { min?: number | undefined; max?: number | undefined; majorUnit?: number | undefined },
  dataMin = 0,
): { min: number; max: number; ticks: number[] } {

  const floor = Math.min(Number.isFinite(dataMin) ? dataMin : 0, dataMax)

  const autoMin =
    floor >= 0
      ? 0
      : explicit?.majorUnit
        ? -Math.ceil((-floor * 1.05) / explicit.majorUnit) * explicit.majorUnit
        : -niceCeiling(-floor * 1.05)
  const min = explicit?.min ?? autoMin

  const zeroTop = explicit?.max === undefined && dataMax <= 0
  const target = explicit?.max ?? (zeroTop ? 0 : Math.max(dataMax, min))
  const span = target - min

  if (!(span > 0)) {
    return { min, max: min + 1, ticks: unitTicks(min, min + 1, 0.2) }
  }
  const bumped = explicit?.max === undefined && !zeroTop ? span * 1.05 : span
  const unit = explicit?.majorUnit ?? autoAxisUnit(bumped)
  const max = explicit?.max ?? min + Math.ceil(bumped / unit - 1e-9) * unit
  return { min, max: max > min ? max : min + unit, ticks: unitTicks(min, max, unit) }
}

function autoAxisUnit(span: number): number {
  let exponent = Math.floor(Math.log10(span)) - 1
  for (let guard = 0; guard < 6; guard += 1) {
    for (const base of [1, 2, 5]) {
      const unit = base * 10 ** exponent

      if (span / unit <= 10 + 1e-9) return unit
    }
    exponent += 1
  }
  return 10 ** Math.ceil(Math.log10(span))
}

const MAX_AXIS_TICKS = 10_000

function unitTicks(min: number, max: number, unit: number): number[] {

  if (!Number.isFinite(unit) || !(unit > 0)) return [min, max]
  const ticks: number[] = []

  const count = Math.min(Math.floor((max - min) / unit + 1e-6) + 1, MAX_AXIS_TICKS)
  for (let index = 0; index < count; index += 1) {
    const tick = min + index * unit
    if (tick > max + unit * 1e-6) break
    ticks.push(Number(tick.toPrecision(12)))
  }
  return ticks.length >= 2 ? ticks : [min, max]
}

function niceCeiling(value: number): number {
  let exponent = Math.floor(Math.log10(value)) - 1
  for (let guard = 0; guard < 8; guard += 1) {
    for (const base of [1, 2, 2.5, 5]) {
      const step = base * 10 ** exponent
      const intervals = Math.ceil(value / step - 1e-9)
      if (intervals <= 9) return intervals * step
    }
    exponent += 1
  }
  return value
}

export function withDefaultBarLabels(chart: ChartVisualState): ChartVisualState {
  const upgradable =
    chart.chartTypes.length === 1 &&
    chart.chartTypes[0] === 'barChart' &&
    chart.series.length === 1 &&
    chart.grouping !== 'stacked' &&
    chart.grouping !== 'percentStacked' &&

    chart.dataLabels === undefined
  return upgradable ? { ...chart, dataLabels: 'value' } : chart
}

export interface ChartStateEdit {
  title?: string | undefined
  chartType?: 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | undefined
  seriesColors?: Record<string, string> | undefined
  pointColors?: Record<string, Record<string, string>> | undefined
  legend?: ChartVisualState['legend']
  dataLabels?: ChartVisualState['dataLabels']
  dataLabelPosition?: ChartVisualState['dataLabelPosition']
  dataLabelFormat?: ChartVisualState['dataLabelFormat']
  axisTitles?: ChartVisualState['axisTitles']

  grouping?: 'clustered' | 'stacked' | 'percentStacked' | undefined
  gridlines?: boolean | undefined

  valueAxis?: { min?: number | null | undefined; max?: number | null | undefined } | undefined
  gapWidthPct?: number | undefined
  holeSizePct?: number | undefined

  explosionPct?: number | undefined

  pointExplosions?: Record<string, number> | undefined
  series?:
    | {
        index: number
        name?: string | undefined
        values?: number[] | undefined
        categories?: string[] | undefined
        valuesRef?: string | undefined
        categoriesRef?: string | undefined
      }[]
    | undefined

  seriesSet?:
    | {
        name: string
        values: number[]
        categories?: string[] | undefined
        valuesRef?: string | undefined
        categoriesRef?: string | undefined
        color?: string | undefined

        plot?: ComboPlotFamily | undefined

        secondaryAxis?: boolean | undefined
      }[]
    | undefined
}

export type ComboPlotFamily = 'barChart' | 'lineChart'

const COMBO_PLOT_ORDER: readonly ComboPlotFamily[] = ['barChart', 'lineChart']

export function transposeChartSeries(
  series: readonly ChartSeriesVisualState[],
  seriesLabel: (n: number) => string,
): NonNullable<ChartStateEdit['seriesSet']> | null {
  const seriesNames = series.map((entry, index) => entry.name || seriesLabel(index + 1))
  const categories = series[0]?.categories ?? []
  if (categories.length === 0) return null
  return categories.slice(0, 24).map((category, index) => ({
    name: (category || seriesLabel(index + 1)).slice(0, 255),
    values: series.map((entry) => entry.values[index] ?? 0),
    categories: seriesNames,
  }))
}

export function comboSeriesSetDefaults(
  entries: NonNullable<ChartStateEdit['seriesSet']>,
): NonNullable<ChartStateEdit['seriesSet']> {
  return entries.map((entry, index) => {
    const line = entries.length >= 2 && index === entries.length - 1
    return {
      ...entry,
      plot: (line ? 'lineChart' : 'barChart') as ComboPlotFamily,
      secondaryAxis: line,
    }
  })
}

const LABELABLE_PLOTS = new Set(['barChart', 'lineChart', 'areaChart', 'pieChart', 'doughnutChart'])

export function chartSupportsDataLabels(chartTypes: readonly string[]): boolean {
  return chartTypes.some((type) => LABELABLE_PLOTS.has(type))
}

const SERIES_REPLACEABLE_PLOTS = new Set([
  'barChart',
  'lineChart',
  'areaChart',
  'pieChart',
  'doughnutChart',
  'radarChart',
  'scatterChart',
])

export function isComboChartTypes(chartTypes: readonly string[]): boolean {
  return (
    chartTypes.length === 2 && chartTypes.includes('barChart') && chartTypes.includes('lineChart')
  )
}

export function chartSupportsSeriesReplace(chartTypes: readonly string[]): boolean {
  if (chartTypes.length === 1) return SERIES_REPLACEABLE_PLOTS.has(chartTypes[0] ?? '')
  return isComboChartTypes(chartTypes)
}

export const CHART_EDIT_TYPES: Record<
  string,
  Pick<ChartVisualState, 'chartTypes' | 'barDirection'>
> = {
  column: { chartTypes: ['barChart'], barDirection: 'col' },
  bar: { chartTypes: ['barChart'], barDirection: 'bar' },
  line: { chartTypes: ['lineChart'] },
  area: { chartTypes: ['areaChart'] },
  pie: { chartTypes: ['pieChart'] },
  doughnut: { chartTypes: ['doughnutChart'] },
}

function mergePointColors(
  existing: { index: number; color: string }[] | undefined,
  patch: Record<string, string> | undefined,
): { index: number; color: string }[] | undefined {
  if (!patch) return existing
  const byIndex = new Map((existing ?? []).map((point) => [point.index, point.color]))
  for (const [key, color] of Object.entries(patch)) byIndex.set(Number(key), color)
  return [...byIndex].map(([index, color]) => ({ index, color })).sort((a, b) => a.index - b.index)
}

function mergePointExplosions(
  existing: { index: number; pct: number }[] | undefined,
  patch: Record<string, number> | undefined,
): { index: number; pct: number }[] | undefined {
  if (!patch) return existing
  const byIndex = new Map((existing ?? []).map((point) => [point.index, point.pct]))
  for (const [key, pct] of Object.entries(patch)) byIndex.set(Number(key), pct)
  return [...byIndex].map(([index, pct]) => ({ index, pct })).sort((a, b) => a.index - b.index)
}

function mergeValueAxis(
  existing: ChartVisualState['valueAxis'],
  patch: ChartStateEdit['valueAxis'],
): ChartVisualState['valueAxis'] {
  if (!patch) return existing
  const merged: { min?: number; max?: number } = {}
  const min = patch.min === undefined ? existing?.min : patch.min
  const max = patch.max === undefined ? existing?.max : patch.max
  if (typeof min === 'number') merged.min = min
  if (typeof max === 'number') merged.max = max
  return Object.keys(merged).length === 0 ? undefined : merged
}

export function applyChartStateEdit(
  chart: ChartVisualState,
  edit: ChartStateEdit | undefined,
): ChartVisualState {
  if (!edit) return chart
  const typeOverride: Partial<Pick<ChartVisualState, 'chartTypes' | 'barDirection'>> =
    edit.chartType === undefined ? {} : (CHART_EDIT_TYPES[edit.chartType] ?? {})

  const effectiveTypes = typeOverride.chartTypes ?? chart.chartTypes
  const grouping =
    edit.grouping === 'clustered' && !effectiveTypes.includes('barChart')
      ? 'standard'
      : edit.grouping
  const fallbackCategories = chart.series[0]?.categories ?? []

  const taggedPlots = edit.seriesSet?.map((entry) => entry.plot)
  const derivedTypes =
    taggedPlots !== undefined && taggedPlots.every((plot) => plot !== undefined)
      ? COMBO_PLOT_ORDER.filter((family) => taggedPlots.includes(family))
      : undefined

  const baseSeries: ChartSeriesVisualState[] = edit.seriesSet
    ? edit.seriesSet.map((entry) => ({
        name: entry.name,
        categories: entry.categories ?? fallbackCategories.slice(0, entry.values.length),
        values: entry.values,
        ...(entry.valuesRef === undefined ? {} : { valuesRef: entry.valuesRef }),
        ...(entry.categoriesRef === undefined ? {} : { categoriesRef: entry.categoriesRef }),
        ...(entry.color === undefined ? {} : { color: entry.color }),
        ...(entry.plot === undefined ? {} : { plot: entry.plot }),
        ...(entry.secondaryAxis === undefined ? {} : { secondaryAxis: entry.secondaryAxis }),
      }))
    : chart.series
  const valueAxis = mergeValueAxis(chart.valueAxis, edit.valueAxis)
  return {
    ...chart,
    ...(derivedTypes === undefined ? {} : { chartTypes: derivedTypes }),
    ...(edit.title === undefined ? {} : { title: edit.title }),
    ...(edit.legend === undefined ? {} : { legend: edit.legend }),
    ...(edit.dataLabels === undefined ? {} : { dataLabels: edit.dataLabels }),
    ...(edit.dataLabelPosition === undefined ? {} : { dataLabelPosition: edit.dataLabelPosition }),
    ...(edit.dataLabelFormat === undefined ? {} : { dataLabelFormat: edit.dataLabelFormat }),
    ...(edit.axisTitles === undefined
      ? {}
      : { axisTitles: { ...chart.axisTitles, ...edit.axisTitles } }),
    ...(grouping === undefined ? {} : { grouping }),
    ...(edit.gridlines === undefined ? {} : { gridlines: edit.gridlines }),
    ...(edit.valueAxis === undefined ? {} : { valueAxis }),
    ...(edit.gapWidthPct === undefined ? {} : { gapWidthPct: edit.gapWidthPct }),
    ...(edit.holeSizePct === undefined ? {} : { holeSizePct: edit.holeSizePct }),
    ...typeOverride,
    series: baseSeries.map((series, index) => {
      const color = edit.seriesColors?.[String(index)]
      const pointColors = mergePointColors(series.pointColors, edit.pointColors?.[String(index)])
      const pointExplosions =
        index === 0
          ? mergePointExplosions(series.pointExplosions, edit.pointExplosions)
          : series.pointExplosions
      const data = edit.series?.find((entry) => entry.index === index)
      return {
        ...series,

        ...(typeOverride.chartTypes === undefined
          ? {}
          : { plot: undefined, secondaryAxis: undefined }),
        ...(color === undefined ? {} : { color }),
        ...(pointColors === undefined ? {} : { pointColors }),
        ...(pointExplosions === undefined ? {} : { pointExplosions }),
        ...(index === 0 && edit.explosionPct !== undefined
          ? { explosionPct: edit.explosionPct }
          : {}),
        ...(data?.name === undefined ? {} : { name: data.name }),

        ...(data?.values === undefined ? {} : { values: data.values, blanks: undefined }),

        ...(data?.categories === undefined
          ? {}
          : { categories: data.categories, categoryGroups: undefined }),
        ...(data?.valuesRef === undefined ? {} : { valuesRef: data.valuesRef }),
        ...(data?.categoriesRef === undefined ? {} : { categoriesRef: data.categoriesRef }),
      }
    }),
  }
}

export interface ParsedChartData {

  readonly byRow: boolean
  readonly hasHeaderRow: boolean
  readonly hasCategoryColumn: boolean
  readonly categories: string[]

  readonly series: { name: string; values: number[]; column: number }[]

  readonly categoryColumnOffset?: number
}

const MAX_CHART_ROWS = 500
const MAX_CHART_SERIES = 12

export function chartDataFromValues(
  source: readonly (readonly ChartGridValue[])[],
  options?: {

    numericCategoryColumn?: boolean
  },
): ParsedChartData | null {
  const sourceFirstRow = source[0]
  if (!sourceFirstRow || sourceFirstRow.length === 0) return null
  const byRow = sourceFirstRow.length > 1 && source.length <= sourceFirstRow.length
  const grid = byRow
    ? sourceFirstRow.map((_, column) => source.map((row) => row[column] ?? null))
    : source
  const firstRow = grid[0]
  if (!firstRow || firstRow.length === 0) return null
  const isBlank = (v: unknown): boolean => v === null || v === undefined || v === ''
  const isNumeric = (v: unknown): boolean =>
    typeof v === 'number' ||
    (typeof v === 'string' && v.trim() !== '' && Number.isFinite(Number(v)))
  const toNumber = (v: unknown): number =>
    typeof v === 'number' ? v : isNumeric(v) ? Number(String(v).trim()) : 0
  const width = firstRow.length

  const hasLabelHeader =
    grid.length > 1 &&
    firstRow.some((v, i) => (width === 1 || i > 0) && !isBlank(v) && !isNumeric(v))
  const hasCrossTabHeader =
    grid.length > 1 &&
    width > 1 &&
    isBlank(firstRow[0]) &&
    firstRow.every((v, i) => i === 0 || !isBlank(v))
  const hasHeaderRow = hasLabelHeader || hasCrossTabHeader
  const body = (hasHeaderRow ? grid.slice(1) : grid).slice(0, MAX_CHART_ROWS)
  if (body.length === 0) return null

  const hasCategoryColumn =
    width > 1 &&
    (hasCrossTabHeader ||
      body.some((row) => !isBlank(row[0]) && !isNumeric(row[0])) ||
      (options?.numericCategoryColumn === true && body.some((row) => isNumeric(row[0]))))
  const categories = body.map((row, i) =>
    hasCategoryColumn ? String(row[0] ?? '') : String(i + 1),
  )
  const series: ParsedChartData['series'] = []
  for (let column = hasCategoryColumn ? 1 : 0; column < width; column++) {
    if (!body.some((row) => isNumeric(row[column]))) continue
    const header = hasHeaderRow ? firstRow[column] : null
    series.push({
      name: isBlank(header) ? `Series ${series.length + 1}` : String(header),
      values: body.map((row) => toNumber(row[column])),
      column,
    })
    if (series.length >= MAX_CHART_SERIES) break
  }

  if (series.length === 0 && hasCategoryColumn && body.some((row) => isNumeric(row[0]))) {
    const header = hasHeaderRow ? firstRow[0] : null
    return {
      byRow,
      hasHeaderRow,
      hasCategoryColumn: false,
      categories: body.map((_, i) => String(i + 1)),
      series: [
        {
          name: isBlank(header) ? 'Series 1' : String(header),
          values: body.map((row) => toNumber(row[0])),
          column: 0,
        },
      ],
    }
  }
  return series.length > 0 ? { byRow, hasHeaderRow, hasCategoryColumn, categories, series } : null
}

export function chartDataFromColumns(
  source: readonly (readonly ChartGridValue[])[],
  columns: readonly string[],
  bounds: { startColumn: number; endColumn: number },
): ParsedChartData {
  if (columns.length < 2) {
    throw new Error('add_chart columns needs a label column and at least one series column.')
  }
  const offsets = columns.map((letter) => {
    const address = parseAddress(`${letter.toUpperCase()}1`)
    const offset = address.column - bounds.startColumn
    if (offset < 0 || bounds.startColumn + offset > bounds.endColumn) {
      throw new Error(`add_chart column ${letter.toUpperCase()} lies outside the dataRange.`)
    }
    return offset
  })
  const label = offsets[0]!
  if (new Set(offsets).size !== offsets.length) {
    throw new Error('add_chart columns must name distinct columns of the dataRange.')
  }
  const firstRow = source[0]
  if (!firstRow || firstRow.length === 0) {
    throw new Error('The chart dataRange needs at least one numeric column.')
  }
  const isNumeric = (v: ChartGridValue): boolean =>
    typeof v === 'number' ||
    (typeof v === 'string' && v.trim() !== '' && Number.isFinite(Number(v)))
  const toNumber = (v: ChartGridValue): number =>
    typeof v === 'number' ? v : isNumeric(v) ? Number(String(v).trim()) : 0
  const body = source.slice(1, MAX_CHART_ROWS + 1)
  if (body.length === 0) {
    throw new Error('The chart dataRange needs at least one numeric column.')
  }
  const series: ParsedChartData['series'] = []
  for (let at = 1; at < offsets.length; at++) {
    const offset = offsets[at]!
    if (!body.some((row) => isNumeric(row[offset]))) {
      throw new Error(`add_chart column ${columns[at]!.toUpperCase()} has no numbers to chart.`)
    }
    const header = firstRow[offset]
    series.push({
      name:
        header === null || header === undefined || header === ''
          ? `Series ${series.length + 1}`
          : String(header),
      values: body.map((row) => toNumber(row[offset])),
      column: offset,
    })
    if (series.length >= MAX_CHART_SERIES) break
  }
  return {
    byRow: false,
    hasHeaderRow: true,
    hasCategoryColumn: true,
    categoryColumnOffset: label,
    categories: body.map((row) => String(row[label] ?? '')),
    series,
  }
}

export function splitSheetRef(ref: string): { sheetName: string; range: string } | null {
  const match =
    /^'?((?:[^'!]|'')+?)'?!(\$?[A-Z]{1,3}\$?[0-9]+(?::\$?[A-Z]{1,3}\$?[0-9]+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[0-9]+:\$?[0-9]+)$/i.exec(
      ref.trim(),
    )
  if (!match?.[1] || !match[2]) return null
  return {
    sheetName: match[1].replace(/''/g, "'"),
    range: match[2].toUpperCase().replace(/\$/g, ''),
  }
}

export function renameRefSheet(ref: string, oldName: string, newName: string): string {
  const split = splitSheetRef(ref)
  if (!split || split.sheetName !== oldName) return ref
  return `'${newName.replace(/'/g, "''")}'!${ref.slice(ref.indexOf('!') + 1)}`
}

export interface CellBounds {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export function refIntersects(ref: string, sheetName: string, bounds: CellBounds): boolean {
  const split = splitSheetRef(ref)
  if (!split || split.sheetName !== sheetName) return false
  try {
    const area = parseRange(split.range)
    return (
      area.startRow <= bounds.endRow &&
      bounds.startRow <= area.endRow &&
      area.startColumn <= bounds.endColumn &&
      bounds.startColumn <= area.endColumn
    )
  } catch {
    return false
  }
}

function a1RangeRef(sheetName: string, column: number, fromRow: number, toRow: number): string {
  const col = columnLabel(column)
  const name = sheetName.replace(/'/g, "''")
  return `'${name}'!$${col}$${fromRow + 1}:$${col}$${toRow + 1}`
}

function a1RowRangeRef(
  sheetName: string,
  row: number,
  fromColumn: number,
  toColumn: number,
): string {
  const name = sheetName.replace(/'/g, "''")
  return `'${name}'!$${columnLabel(fromColumn)}$${row + 1}:$${columnLabel(toColumn)}$${row + 1}`
}

export interface BuildChartVisualInput {
  readonly id: string
  readonly sheetId: string
  readonly sheetName: string
  readonly chartType:
    'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'radar' | 'combo'
  readonly dataRange: string
  readonly title?: string | undefined
  readonly anchorCell?: string | undefined

  readonly columns?: readonly string[] | undefined
  readonly values: readonly (readonly ChartGridValue[])[]
}

const CHART_KIND_TO_TYPES: Record<BuildChartVisualInput['chartType'], string[]> = {
  column: ['barChart'],
  bar: ['barChart'],
  line: ['lineChart'],
  area: ['areaChart'],
  pie: ['pieChart'],
  doughnut: ['doughnutChart'],
  scatter: ['scatterChart'],
  radar: ['radarChart'],

  combo: ['barChart', 'lineChart'],
}

export function buildChartVisual(input: BuildChartVisualInput): SheetVisual {
  const bounds = parseRange(input.dataRange)
  if (rangeCellCount(bounds) > 2000) {
    throw new Error('add_chart dataRange covers more than 2000 cells.')
  }
  const parsed = input.columns
    ? chartDataFromColumns(input.values, input.columns, bounds)
    : chartDataFromValues(input.values)
  if (!parsed) throw new Error('The chart dataRange needs at least one numeric column.')
  const anchorBase = input.anchorCell === undefined ? null : parseAddress(input.anchorCell)
  const anchor: SheetVisualAnchor =
    anchorBase === null
      ? {
          fromRow: bounds.startRow,
          fromColumn: bounds.endColumn + 2,
          fromRowOffset: 0,
          fromColumnOffset: 0,
          toRow: bounds.startRow + 15,
          toColumn: bounds.endColumn + 9,
          toRowOffset: 0,
          toColumnOffset: 0,
        }
      : {
          fromRow: anchorBase.row,
          fromColumn: anchorBase.column,
          fromRowOffset: 0,
          fromColumnOffset: 0,
          toRow: anchorBase.row + 15,
          toColumn: anchorBase.column + 7,
          toRowOffset: 0,
          toColumnOffset: 0,
        }
  const dataStartRow = bounds.startRow + (parsed.hasHeaderRow && !parsed.byRow ? 1 : 0)

  const dataStartColumn = bounds.startColumn + (parsed.hasHeaderRow && parsed.byRow ? 1 : 0)
  return {
    id: input.id,
    sheetId: input.sheetId,
    kind: 'chart',
    anchor,
    chart: {
      chartTypes: [...CHART_KIND_TO_TYPES[input.chartType]],
      ...(input.chartType === 'column' || input.chartType === 'bar' || input.chartType === 'combo'
        ? {
            barDirection: input.chartType === 'bar' ? 'bar' : 'col',

            ...(input.chartType === 'combo' ? {} : { dataLabels: 'value' as const }),
          }
        : {}),
      title:
        input.title ??
        (parsed.series.length === 1 && parsed.series[0] ? parsed.series[0].name : 'Chart Title'),
      series: parsed.series.map((series) => ({
        name: series.name,
        categories: parsed.categories,
        values: series.values,
        ...(parsed.byRow
          ? {
              valuesRef: a1RowRangeRef(
                input.sheetName,
                bounds.startRow + series.column,
                dataStartColumn,
                bounds.endColumn,
              ),
              ...(parsed.hasCategoryColumn
                ? {
                    categoriesRef: a1RowRangeRef(
                      input.sheetName,
                      bounds.startRow,
                      dataStartColumn,
                      bounds.endColumn,
                    ),
                  }
                : {}),
            }
          : {
              valuesRef: a1RangeRef(
                input.sheetName,
                series.column + bounds.startColumn,
                dataStartRow,
                bounds.endRow,
              ),
              ...(parsed.hasCategoryColumn
                ? {
                    categoriesRef: a1RangeRef(
                      input.sheetName,
                      (parsed.categoryColumnOffset ?? 0) + bounds.startColumn,
                      dataStartRow,
                      bounds.endRow,
                    ),
                  }
                : {}),
            }),
      })),
    },
  }
}
