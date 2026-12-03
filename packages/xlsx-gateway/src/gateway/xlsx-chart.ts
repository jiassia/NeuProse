import type { WorkbookChartEdit } from '../shared/edit-schemas'

export class ChartEditError extends Error {}

const CONVERTIBLE_PLOTS = [
  'barChart',
  'lineChart',
  'areaChart',
  'pieChart',
  'doughnutChart',
] as const
type PlotElement = (typeof CONVERTIBLE_PLOTS)[number]

const TARGET_PLOTS: Record<NonNullable<WorkbookChartEdit['chartType']>, PlotElement> = {
  column: 'barChart',
  bar: 'barChart',
  line: 'lineChart',
  area: 'areaChart',
  pie: 'pieChart',
  doughnut: 'doughnutChart',
}

const SYNTH_CAT_AXIS_ID = '900000001'
const SYNTH_VAL_AXIS_ID = '900000002'

interface PlotMatch {
  readonly family: string
  readonly inner: string
  readonly whole: string
  readonly index: number
}

const PLOT_FAMILIES =
  'barChart|lineChart|areaChart|bar3DChart|line3DChart|area3DChart|pieChart|pie3DChart|doughnutChart|scatterChart|radarChart'

function matchPlots(chartXml: string): PlotMatch[] {
  const pattern = new RegExp(`<c:(${PLOT_FAMILIES})>([\\s\\S]*?)</c:\\1>`, 'g')
  return [...chartXml.matchAll(pattern)].map((match) => ({
    family: match[1] ?? '',
    inner: match[2] ?? '',
    whole: match[0],
    index: match.index ?? 0,
  }))
}

interface AxisMatch {
  readonly kind: 'cat' | 'val'
  readonly xml: string
  readonly id: string | undefined
  readonly crossAx: string | undefined

  readonly hidden: boolean

  readonly right: boolean
}

function matchAxes(scopedXml: string): AxisMatch[] {
  const pattern = /<c:(catAx|dateAx|valAx)>([\s\S]*?)<\/c:\1>/g
  return [...scopedXml.matchAll(pattern)].map((match) => {
    const tag = match[1] ?? ''
    const inner = match[2] ?? ''
    return {
      kind: tag === 'valAx' ? ('val' as const) : ('cat' as const),
      xml: match[0],
      id: /<c:axId val="([0-9]+)"\/>/.exec(inner)?.[1],
      crossAx: /<c:crossAx val="([0-9]+)"\/>/.exec(inner)?.[1],
      hidden: /<c:delete val="1"\/>/.test(inner),
      right:
        tag === 'valAx' &&
        (/<c:axPos val="r"\/>/.test(inner) || /<c:crosses val="max"\/>/.test(inner)),
    }
  })
}

interface AxisPairSelection {
  readonly primaryCat: AxisMatch | undefined
  readonly primaryVal: AxisMatch | undefined
  readonly secondaryVal: AxisMatch | undefined
  readonly secondaryCat: AxisMatch | undefined

  readonly leftovers: readonly AxisMatch[]
}

function classifyAxes(axes: readonly AxisMatch[]): AxisPairSelection {
  const vals = axes.filter((axis) => axis.kind === 'val')
  const cats = axes.filter((axis) => axis.kind === 'cat')
  const primaryVal = vals.find((axis) => !axis.right && axis.id !== undefined) ?? vals[0]
  const primaryCat =
    primaryVal === undefined
      ? undefined
      : (cats.find((axis) => axis.crossAx === primaryVal.id) ?? cats[0])
  const rest = axes.filter((axis) => axis !== primaryCat && axis !== primaryVal)
  const secondaryVal = rest.find((axis) => axis.kind === 'val' && axis.right)
  const secondaryCat =
    secondaryVal === undefined
      ? undefined
      : (rest.find((axis) => axis.kind === 'cat' && axis.crossAx === secondaryVal.id) ??
        rest.find((axis) => axis.kind === 'cat'))
  const leftovers = rest.filter((axis) => axis !== secondaryVal && axis !== secondaryCat)
  return { primaryCat, primaryVal, secondaryVal, secondaryCat, leftovers }
}

function retagCrossAx(axisXml: string, partnerId: string): string {
  return axisXml.replace(/<c:crossAx val="[0-9]+"\/>/, () => `<c:crossAx val="${partnerId}"/>`)
}

function nextAxisIds(plotAreaInner: string, count: number): string[] {
  let max = 0
  for (const found of plotAreaInner.matchAll(/<c:axId val="([0-9]+)"\/>/g)) {
    const value = Number(found[1])
    if (Number.isFinite(value) && value > max) max = value
  }
  return Array.from({ length: count }, (_, index) => String(max + 1 + index))
}

function hiddenCatAxisXml(catId: string, valId: string): string {
  return (
    `<c:catAx><c:axId val="${catId}"/>` +
    '<c:scaling><c:orientation val="minMax"/></c:scaling>' +
    `<c:delete val="1"/><c:axPos val="b"/><c:crossAx val="${valId}"/></c:catAx>`
  )
}

function rightValAxisXml(valId: string, catId: string): string {
  return (
    `<c:valAx><c:axId val="${valId}"/>` +
    '<c:scaling><c:orientation val="minMax"/></c:scaling>' +
    `<c:delete val="0"/><c:axPos val="r"/><c:crossAx val="${catId}"/><c:crosses val="max"/></c:valAx>`
  )
}

function plotAreaRemainder(
  plotAreaInner: string,
  plots: readonly PlotMatch[],
  axes: readonly AxisMatch[],
): { readonly layout: string; readonly rest: string } {
  let rest = plotAreaInner
  for (const plot of plots) rest = rest.replace(plot.whole, '')
  for (const axis of axes) rest = rest.replace(axis.xml, '')
  rest = rest.replace(/<c:(?:catAx|dateAx|valAx|serAx)\/>/g, '')
  const layout = /<c:layout\/>|<c:layout>[\s\S]*?<\/c:layout>/.exec(rest)?.[0] ?? ''
  return { layout, rest: layout === '' ? rest : rest.replace(layout, '') }
}

function replacePlots(chartXml: string, plots: readonly PlotMatch[], replacement: string): string {
  let xml = chartXml
  for (const plot of [...plots].sort((a, b) => b.index - a.index)) {
    xml = xml.slice(0, plot.index) + xml.slice(plot.index + plot.whole.length)
  }
  const first = Math.min(...plots.map((plot) => plot.index))
  return xml.slice(0, first) + replacement + xml.slice(first)
}

export function applyChartEdit(chartXml: string, edit: WorkbookChartEdit): string {
  let xml = chartXml

  if (edit.seriesSet !== undefined) xml = replaceSeries(xml, edit.seriesSet)
  if (edit.chartType !== undefined) xml = convertChartType(xml, edit.chartType)
  if (edit.title !== undefined) xml = setChartTitle(xml, edit.title)
  if (edit.seriesColors !== undefined) {
    for (const [index, color] of Object.entries(edit.seriesColors)) {
      xml = setSeriesColor(xml, Number(index), color)
    }
  }
  if (edit.pointColors !== undefined) {
    for (const [index, points] of Object.entries(edit.pointColors)) {
      xml = setPointColors(xml, Number(index), points)
    }
  }
  if (edit.legend !== undefined) xml = setLegend(xml, edit.legend)
  if (edit.dataLabels !== undefined) xml = setDataLabels(xml, edit.dataLabels)

  if (
    edit.dataLabels !== 'none' &&
    (edit.dataLabelPosition !== undefined || edit.dataLabelFormat !== undefined)
  ) {
    xml = setDataLabelDetail(xml, edit.dataLabelPosition, edit.dataLabelFormat)
  }
  if (edit.axisTitles !== undefined) {
    if (edit.axisTitles.category !== undefined) {
      xml = setAxisTitle(xml, 'catAx', edit.axisTitles.category)
    }
    if (edit.axisTitles.value !== undefined) {
      xml = setAxisTitle(xml, 'valAx', edit.axisTitles.value)
    }
  }
  if (edit.grouping !== undefined) xml = setGrouping(xml, edit.grouping)
  if (edit.gridlines !== undefined) xml = setGridlines(xml, edit.gridlines)
  if (edit.valueAxis !== undefined) xml = setValueAxisBounds(xml, edit.valueAxis)
  if (edit.gapWidthPct !== undefined) xml = setGapWidth(xml, edit.gapWidthPct)
  if (edit.holeSizePct !== undefined) xml = setHoleSize(xml, edit.holeSizePct)
  if (edit.explosionPct !== undefined) xml = setSeriesExplosion(xml, edit.explosionPct)
  if (edit.pointExplosions !== undefined) xml = setPointExplosions(xml, edit.pointExplosions)
  if (edit.series !== undefined) {
    for (const entry of edit.series) {
      xml = setSeriesData(xml, entry)
    }
  }
  return xml
}

function spliceMatch(xml: string, match: RegExpExecArray, replacement: string): string {
  return xml.slice(0, match.index) + replacement + xml.slice(match.index + match[0].length)
}

const GRIDLINES_PATTERN = /<c:majorGridlines\/>|<c:majorGridlines>[\s\S]*?<\/c:majorGridlines>/

const VAL_AXIS_PATTERN = /<c:valAx>([\s\S]*?)<\/c:valAx>/

function setGridlines(chartXml: string, on: boolean): string {
  const axisMatch = VAL_AXIS_PATTERN.exec(chartXml)
  if (!axisMatch || axisMatch[1] === undefined) {
    throw new ChartEditError('Chart has no value axis.')
  }
  const inner = axisMatch[1]
  if (!on) {
    return spliceMatch(
      chartXml,
      axisMatch,
      `<c:valAx>${inner.replace(GRIDLINES_PATTERN, '')}</c:valAx>`,
    )
  }
  if (GRIDLINES_PATTERN.test(inner)) return chartXml
  const anchor = /<c:axPos val="[^"]*"\/>/.exec(inner) ?? /<c:delete val="[^"]*"\/>/.exec(inner)
  if (!anchor) throw new ChartEditError('Chart axis is missing its position element.')
  const at = anchor.index + anchor[0].length
  return spliceMatch(
    chartXml,
    axisMatch,
    `<c:valAx>${inner.slice(0, at)}<c:majorGridlines/>${inner.slice(at)}</c:valAx>`,
  )
}

function setGrouping(
  chartXml: string,
  grouping: NonNullable<WorkbookChartEdit['grouping']>,
): string {
  const plotMatch = /<c:(barChart|lineChart|areaChart)>([\s\S]*?)<\/c:\1>/.exec(chartXml)
  if (!plotMatch?.[1] || plotMatch[2] === undefined) {
    throw new ChartEditError('Only bar, line, and area charts support stacking.')
  }
  const plot = plotMatch[1]
  const value = grouping === 'clustered' && plot !== 'barChart' ? 'standard' : grouping
  let inner = plotMatch[2]
  if (/<c:grouping val="[^"]*"\/>/.test(inner)) {
    inner = inner.replace(/<c:grouping val="[^"]*"\/>/, () => `<c:grouping val="${value}"/>`)
  } else {

    const barDir = /<c:barDir val="[^"]*"\/>/.exec(inner)
    const at = barDir ? barDir.index + barDir[0].length : 0
    inner = inner.slice(0, at) + `<c:grouping val="${value}"/>` + inner.slice(at)
  }
  if (plot === 'barChart') {
    const overlap = grouping === 'clustered' ? '-27' : '100'
    if (/<c:overlap val="[^"]*"\/>/.test(inner)) {
      inner = inner.replace(/<c:overlap val="[^"]*"\/>/, () => `<c:overlap val="${overlap}"/>`)
    } else {

      const axId = /<c:axId val="[0-9]+"\/>/.exec(inner)
      if (!axId) throw new ChartEditError('Chart has no axes for a stacking edit.')
      inner = inner.slice(0, axId.index) + `<c:overlap val="${overlap}"/>` + inner.slice(axId.index)
    }
  }
  return chartXml.replace(plotMatch[0], () => `<c:${plot}>${inner}</c:${plot}>`)
}

function setValueAxisBounds(
  chartXml: string,
  bounds: NonNullable<WorkbookChartEdit['valueAxis']>,
): string {
  const axisMatch = VAL_AXIS_PATTERN.exec(chartXml)
  if (!axisMatch || axisMatch[1] === undefined) {
    throw new ChartEditError('Chart has no value axis.')
  }
  const scalingMatch = /<c:scaling>([\s\S]*?)<\/c:scaling>/.exec(axisMatch[1])
  if (!scalingMatch || scalingMatch[1] === undefined) {
    throw new ChartEditError('Chart value axis has no scaling element.')
  }
  let scaling = scalingMatch[1]
  if (bounds.max !== undefined) scaling = patchScalingBound(scaling, 'max', bounds.max)
  if (bounds.min !== undefined) scaling = patchScalingBound(scaling, 'min', bounds.min)
  const inner = spliceMatch(axisMatch[1], scalingMatch, `<c:scaling>${scaling}</c:scaling>`)
  return spliceMatch(chartXml, axisMatch, `<c:valAx>${inner}</c:valAx>`)
}

function patchScalingBound(
  scalingInner: string,
  bound: 'max' | 'min',
  value: number | null,
): string {
  const pattern = new RegExp(`<c:${bound} val="[^"]*"/>`)
  if (value === null) return scalingInner.replace(pattern, '')
  const element = `<c:${bound} val="${value}"/>`
  if (pattern.test(scalingInner)) return scalingInner.replace(pattern, () => element)
  const anchors =
    bound === 'max'
      ? /<c:logBase val="[^"]*"\/>|<c:orientation val="[^"]*"\/>/g
      : /<c:logBase val="[^"]*"\/>|<c:orientation val="[^"]*"\/>|<c:max val="[^"]*"\/>/g
  let insertAt = 0
  for (const found of scalingInner.matchAll(anchors)) {
    insertAt = found.index + found[0].length
  }
  return scalingInner.slice(0, insertAt) + element + scalingInner.slice(insertAt)
}

function setGapWidth(chartXml: string, pct: number): string {
  const plotPattern = /<c:barChart>([\s\S]*?)<\/c:barChart>/
  const plotMatch = plotPattern.exec(chartXml)
  if (!plotMatch || plotMatch[1] === undefined) {
    throw new ChartEditError('Only bar charts have a gap width.')
  }
  const inner = plotMatch[1]
  const element = `<c:gapWidth val="${pct}"/>`
  const existing = /<c:gapWidth val="[^"]*"\/>/
  if (existing.test(inner)) {
    return spliceMatch(
      chartXml,
      plotMatch,
      `<c:barChart>${inner.replace(existing, () => element)}</c:barChart>`,
    )
  }
  let insertAt = -1
  for (const found of inner.matchAll(/<\/c:ser>|<\/c:dLbls>/g)) {
    insertAt = found.index + found[0].length
  }
  if (insertAt === -1) throw new ChartEditError('This chart has no series.')
  return spliceMatch(
    chartXml,
    plotMatch,
    `<c:barChart>${inner.slice(0, insertAt)}${element}${inner.slice(insertAt)}</c:barChart>`,
  )
}

function setHoleSize(chartXml: string, pct: number): string {
  const plotPattern = /<c:doughnutChart>([\s\S]*?)<\/c:doughnutChart>/
  const plotMatch = plotPattern.exec(chartXml)
  if (!plotMatch || plotMatch[1] === undefined) {
    throw new ChartEditError('Only doughnut charts have a hole size.')
  }
  const inner = plotMatch[1]
  const element = `<c:holeSize val="${pct}"/>`
  const existing = /<c:holeSize val="[^"]*"\/>/
  let next: string
  if (existing.test(inner)) {
    next = inner.replace(existing, () => element)
  } else {
    const extLst = /<c:extLst[\s/>]/.exec(inner)
    const at = extLst ? extLst.index : inner.length
    next = inner.slice(0, at) + element + inner.slice(at)
  }
  return spliceMatch(chartXml, plotMatch, `<c:doughnutChart>${next}</c:doughnutChart>`)
}

function withFirstPieSeries(
  chartXml: string,
  what: string,
  patch: (serXml: string) => string,
): string {
  const plotPattern = /<c:(pieChart|doughnutChart)>([\s\S]*?)<\/c:\1>/
  const plotMatch = plotPattern.exec(chartXml)
  if (!plotMatch?.[1] || plotMatch[2] === undefined) {
    throw new ChartEditError(`Only pie and doughnut charts support ${what}.`)
  }
  const serMatch = /<c:ser>[\s\S]*?<\/c:ser>/.exec(plotMatch[2])
  if (!serMatch) throw new ChartEditError('This chart has no series.')
  const inner = spliceMatch(plotMatch[2], serMatch, patch(serMatch[0]))
  return spliceMatch(chartXml, plotMatch, `<c:${plotMatch[1]}>${inner}</c:${plotMatch[1]}>`)
}

function setSeriesExplosion(chartXml: string, pct: number): string {
  return withFirstPieSeries(chartXml, 'explosion', (serXml) => {
    const element = `<c:explosion val="${pct}"/>`
    const dPtAt = serXml.search(/<c:dPt[>/]/)
    const scope = dPtAt === -1 ? serXml : serXml.slice(0, dPtAt)
    const tail = dPtAt === -1 ? '' : serXml.slice(dPtAt)
    const pattern = /<c:explosion val="[^"]*"\/>/
    if (pattern.test(scope)) return scope.replace(pattern, () => element) + tail
    if (dPtAt !== -1) return scope + element + tail
    const anchor = /<c:dLbls[>/]|<c:cat[>/]|<c:val[>/]/.exec(serXml)
    const at = anchor ? anchor.index : serXml.lastIndexOf('</c:ser>')
    return serXml.slice(0, at) + element + serXml.slice(at)
  })
}

function setPointExplosions(chartXml: string, points: Record<string, number>): string {
  return withFirstPieSeries(chartXml, 'per-slice explosion', (serXml) => {
    let next = serXml
    const entries = Object.entries(points)
      .map(([point, pct]) => [Number(point), pct] as const)
      .sort((a, b) => a[0] - b[0])
    for (const [point, pct] of entries) {
      next = upsertPointExplosion(next, point, pct)
    }
    return next
  })
}

function upsertPointExplosion(serXml: string, pointIndex: number, pct: number): string {
  const element = `<c:explosion val="${pct}"/>`
  const dPts = [...serXml.matchAll(/<c:dPt>[\s\S]*?<\/c:dPt>/g)]
  for (const dPt of dPts) {
    const idx = Number(/<c:idx val="([0-9]+)"\/>/.exec(dPt[0])?.[1])
    if (idx !== pointIndex) continue
    const pattern = /<c:explosion val="[^"]*"\/>/
    let patched: string
    if (pattern.test(dPt[0])) {
      patched = dPt[0].replace(pattern, () => element)
    } else {

      const anchor = /<c:spPr[\s/>]|<c:pictureOptions[\s/>]|<c:extLst[\s/>]/.exec(dPt[0])
      const at = anchor ? anchor.index : dPt[0].lastIndexOf('</c:dPt>')
      patched = dPt[0].slice(0, at) + element + dPt[0].slice(at)
    }
    return serXml.slice(0, dPt.index) + patched + serXml.slice(dPt.index + dPt[0].length)
  }
  const created = `<c:dPt><c:idx val="${pointIndex}"/><c:bubble3D val="0"/>${element}</c:dPt>`
  const insertAt = dPtInsertionIndex(serXml, dPts, pointIndex)
  return serXml.slice(0, insertAt) + created + serXml.slice(insertAt)
}

const REPLACEABLE_PLOTS: readonly string[] = [
  'barChart',
  'lineChart',
  'areaChart',
  'pieChart',
  'doughnutChart',
  'radarChart',
  'scatterChart',
]

function replaceSeries(
  chartXml: string,
  entries: NonNullable<WorkbookChartEdit['seriesSet']>,
): string {
  const plots = matchPlots(chartXml)
  const plotMatch = plots[0]
  if (!plotMatch) {
    throw new ChartEditError('This chart type does not support series replacement.')
  }
  if (plots.length > 1 || entries.some((entry) => entry.plot !== undefined)) {
    return replaceComboSeries(chartXml, plots, entries)
  }
  const plot = plotMatch.family
  if (!REPLACEABLE_PLOTS.includes(plot)) {
    throw new ChartEditError(`Replacing series on a ${plot} is not supported.`)
  }
  const inner = plotMatch.inner
  const firstSer = inner.search(/<c:ser>/)
  if (firstSer === -1) throw new ChartEditError('This chart has no series.')
  const built = entries
    .map((entry, index) =>
      plot === 'scatterChart'
        ? buildScatterSeriesReplacement(entry, index)
        : buildSeriesReplacement(entry, index),
    )
    .join('')
  const nextInner =
    inner.slice(0, firstSer) +
    built +
    inner.slice(firstSer).replace(/<c:ser>[\s\S]*?<\/c:ser>/g, '')
  return (
    chartXml.slice(0, plotMatch.index) +
    `<c:${plot}>${nextInner}</c:${plot}>` +
    chartXml.slice(plotMatch.index + plotMatch.whole.length)
  )
}

function replaceComboSeries(
  chartXml: string,
  plots: readonly PlotMatch[],
  entries: NonNullable<WorkbookChartEdit['seriesSet']>,
): string {
  for (const plot of plots) {
    if (plot.family !== 'barChart' && plot.family !== 'lineChart') {
      throw new ChartEditError('Only bar + line combos support series replacement.')
    }
  }
  const plotAreaMatch = /<c:plotArea>([\s\S]*?)<\/c:plotArea>/.exec(chartXml)
  if (!plotAreaMatch || plotAreaMatch[1] === undefined) {
    throw new ChartEditError('Chart part has no plot area.')
  }
  const plotAreaInner = plotAreaMatch[1]

  if (/<c:serAx[>/]/.test(plotAreaInner)) {
    throw new ChartEditError('This chart has series axes this edit cannot rebuild.')
  }
  const axes = matchAxes(plotAreaInner)
  const { primaryCat, primaryVal, secondaryVal, secondaryCat, leftovers } = classifyAxes(axes)
  if (!primaryCat || !primaryVal || primaryCat.id === undefined || primaryVal.id === undefined) {
    throw new ChartEditError('Combo chart is missing its primary axes.')
  }
  if (leftovers.length > 0) {
    throw new ChartEditError('This chart has more axes than this edit can rebuild.')
  }

  const defaultFamily: 'barChart' | 'lineChart' =
    plots[0]?.family === 'lineChart' ? 'lineChart' : 'barChart'
  const wantsSecondary = entries.some((entry) => entry.secondaryAxis === true)
  let secondaryValId: string | undefined
  let secondaryCatId: string | undefined
  let secondaryValXml = ''
  let secondaryCatXml = ''
  if (wantsSecondary) {
    if (
      secondaryVal &&
      secondaryCat &&
      secondaryVal.id !== undefined &&
      secondaryCat.id !== undefined
    ) {
      secondaryValId = secondaryVal.id
      secondaryCatId = secondaryCat.id
      secondaryValXml = secondaryVal.xml
      secondaryCatXml = secondaryCat.xml
    } else {
      ;[secondaryCatId, secondaryValId] = nextAxisIds(plotAreaInner, 2) as [string, string]
      secondaryCatXml = hiddenCatAxisXml(secondaryCatId, secondaryValId)
      secondaryValXml = rightValAxisXml(secondaryValId, secondaryCatId)
    }
  }

  const groupKeys: { family: 'barChart' | 'lineChart'; secondary: boolean }[] = []
  for (const secondary of [false, true]) {
    for (const family of ['barChart', 'lineChart'] as const) {
      if (
        entries.some(
          (entry) =>
            (entry.plot ?? defaultFamily) === family &&
            (entry.secondaryAxis === true) === secondary,
        )
      ) {
        groupKeys.push({ family, secondary })
      }
    }
  }

  const familyInner = (family: string): string => {
    let inner = ''
    for (const plot of plots) if (plot.family === family) inner = plot.inner
    return inner
  }
  const builtGroups = groupKeys
    .map((group) => {
      const sers = entries
        .map((entry, index) => ({ entry, index }))
        .filter(
          ({ entry }) =>
            (entry.plot ?? defaultFamily) === group.family &&
            (entry.secondaryAxis === true) === group.secondary,
        )
        .map(({ entry, index }) => buildSeriesReplacement(entry, index))
        .join('')
      const inner = familyInner(group.family)
      const labels = /<\/c:ser>(<c:dLbls>[\s\S]*?<\/c:dLbls>)/.exec(inner)?.[1] ?? ''
      const grouping =
        /<c:grouping val="([^"]*)"\/>/.exec(inner)?.[1] ??
        (group.family === 'barChart' ? 'clustered' : 'standard')
      const catId = group.secondary ? secondaryCatId : primaryCat.id
      const valId = group.secondary ? secondaryValId : primaryVal.id
      if (group.family === 'barChart') {
        const barDir = /<c:barDir val="([^"]*)"\/>/.exec(inner)?.[1] ?? 'col'
        const gapWidth = /<c:gapWidth val="[^"]*"\/>/.exec(inner)?.[0] ?? ''
        const overlap = /<c:overlap val="[^"]*"\/>/.exec(inner)?.[0] ?? ''
        return (
          `<c:barChart><c:barDir val="${barDir}"/><c:grouping val="${grouping}"/>` +
          `<c:varyColors val="0"/>${sers}${labels}${gapWidth}${overlap}` +
          `<c:axId val="${catId}"/><c:axId val="${valId}"/></c:barChart>`
        )
      }
      const marker = /<c:marker val="[^"]*"\/>/.exec(inner)?.[0] ?? '<c:marker val="1"/>'
      return (
        `<c:lineChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>` +
        `${sers}${labels}${marker}<c:axId val="${catId}"/><c:axId val="${valId}"/></c:lineChart>`
      )
    })
    .join('')
  const { layout, rest } = plotAreaRemainder(plotAreaInner, plots, axes)
  const axesXml =
    primaryCat.xml + primaryVal.xml + (wantsSecondary ? `${secondaryValXml}${secondaryCatXml}` : '')
  return (
    chartXml.slice(0, plotAreaMatch.index) +
    `<c:plotArea>${layout}${builtGroups}${axesXml}${rest}</c:plotArea>` +
    chartXml.slice(plotAreaMatch.index + plotAreaMatch[0].length)
  )
}

function buildSeriesReplacement(
  entry: NonNullable<WorkbookChartEdit['seriesSet']>[number],
  index: number,
): string {
  const spPr =
    entry.color === undefined
      ? ''
      : `<c:spPr><a:solidFill><a:srgbClr val="${entry.color.slice(1).toUpperCase()}"/></a:solidFill></c:spPr>`
  const categories = entry.categories?.slice(0, entry.values.length)
  const catPoints = (categories ?? [])
    .map((value, idx) => `<c:pt idx="${idx}"><c:v>${escapeXmlText(value)}</c:v></c:pt>`)
    .join('')
  const cat =
    categories === undefined || categories.length === 0
      ? ''
      : '<c:cat>' +
        (entry.categoriesRef !== undefined
          ? `<c:strRef><c:f>${escapeXmlText(entry.categoriesRef)}</c:f>` +
            `<c:strCache><c:ptCount val="${categories.length}"/>${catPoints}</c:strCache></c:strRef>`
          : `<c:strLit><c:ptCount val="${categories.length}"/>${catPoints}</c:strLit>`) +
        '</c:cat>'
  const val = `<c:val>${numDataXml(entry.valuesRef, entry.values)}</c:val>`
  return (
    `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>` +
    `<c:tx><c:v>${escapeXmlText(entry.name)}</c:v></c:tx>${spPr}${cat}${val}</c:ser>`
  )
}

function numDataXml(ref: string | undefined, values: readonly number[]): string {
  const points =
    `<c:ptCount val="${values.length}"/>` +
    values.map((value, idx) => `<c:pt idx="${idx}"><c:v>${value}</c:v></c:pt>`).join('')
  return ref !== undefined
    ? `<c:numRef><c:f>${escapeXmlText(ref)}</c:f>` +
        `<c:numCache><c:formatCode>General</c:formatCode>${points}</c:numCache></c:numRef>`
    : `<c:numLit>${points}</c:numLit>`
}

function buildScatterSeriesReplacement(
  entry: NonNullable<WorkbookChartEdit['seriesSet']>[number],
  index: number,
): string {
  const spPr =
    entry.color === undefined
      ? ''
      : '<c:spPr><a:ln><a:solidFill>' +
        `<a:srgbClr val="${entry.color.slice(1).toUpperCase()}"/></a:solidFill></a:ln></c:spPr>`
  const categories = entry.categories?.slice(0, entry.values.length) ?? []
  const numericCategories = categories.map((value) => Number(value))
  const categoriesAreNumeric =
    categories.length === entry.values.length &&
    categories.length > 0 &&
    numericCategories.every((value) => Number.isFinite(value))
  const xValues = categoriesAreNumeric ? numericCategories : entry.values.map((_, idx) => idx)
  const xVal = `<c:xVal>${numDataXml(categoriesAreNumeric ? entry.categoriesRef : undefined, xValues)}</c:xVal>`
  const yVal = `<c:yVal>${numDataXml(entry.valuesRef, entry.values)}</c:yVal>`
  return (
    `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>` +
    `<c:tx><c:v>${escapeXmlText(entry.name)}</c:v></c:tx>${spPr}${xVal}${yVal}` +
    '<c:smooth val="0"/></c:ser>'
  )
}

const LEGEND_POSITIONS: Record<string, string> = {
  right: 'r',
  bottom: 'b',
  top: 't',
  left: 'l',
}

function setLegend(chartXml: string, legend: NonNullable<WorkbookChartEdit['legend']>): string {
  const withoutLegend = chartXml.replace(/<c:legend>[\s\S]*?<\/c:legend>/, '')
  if (legend === 'none') return withoutLegend
  const position = LEGEND_POSITIONS[legend]
  const element = `<c:legend><c:legendPos val="${position}"/><c:overlay val="0"/></c:legend>`
  const plotAreaEnd = /<\/c:plotArea>/.exec(withoutLegend)
  if (!plotAreaEnd) throw new ChartEditError('Chart part has no plot area.')
  const insertAt = plotAreaEnd.index + plotAreaEnd[0].length
  return withoutLegend.slice(0, insertAt) + element + withoutLegend.slice(insertAt)
}

function setDataLabels(
  chartXml: string,
  mode: NonNullable<WorkbookChartEdit['dataLabels']>,
): string {
  const plotPattern =
    /<c:(barChart|lineChart|areaChart|pieChart|doughnutChart)>([\s\S]*?)(<\/c:\1>)/
  const plotMatch = plotPattern.exec(chartXml)
  if (!plotMatch?.[1] || plotMatch[2] === undefined) {
    throw new ChartEditError('This chart type does not support data labels.')
  }
  const inner = plotMatch[2]

  const withoutLabels = inner.replace(/(<\/c:ser>)<c:dLbls>[\s\S]*?<\/c:dLbls>/, '$1')
  let next = withoutLabels
  if (mode !== 'none') {
    const showValue = mode === 'value'
    const showCategory = mode === 'category-percent'
    const showPercent = mode === 'percent' || mode === 'category-percent'
    const labels =
      '<c:dLbls><c:showLegendKey val="0"/>' +
      `<c:showVal val="${showValue ? '1' : '0'}"/>` +
      `<c:showCatName val="${showCategory ? '1' : '0'}"/>` +
      '<c:showSerName val="0"/>' +
      `<c:showPercent val="${showPercent ? '1' : '0'}"/>` +
      '<c:showBubbleSize val="0"/></c:dLbls>'
    const lastSeriesEnd = withoutLabels.lastIndexOf('</c:ser>')
    if (lastSeriesEnd === -1) throw new ChartEditError('This chart has no series to label.')
    const insertAt = lastSeriesEnd + '</c:ser>'.length
    next = withoutLabels.slice(0, insertAt) + labels + withoutLabels.slice(insertAt)
  }
  return chartXml.replace(
    plotPattern,
    (_full, plot: string, _inner, close: string) => `<c:${plot}>${next}${close}`,
  )
}

const DLBL_POSITIONS: Record<NonNullable<WorkbookChartEdit['dataLabelPosition']>, string> = {
  center: 'ctr',
  'inside-end': 'inEnd',
  'outside-end': 'outEnd',
}

function setDataLabelDetail(
  chartXml: string,
  position: WorkbookChartEdit['dataLabelPosition'],
  format: WorkbookChartEdit['dataLabelFormat'],
): string {
  const plotPattern =
    /<c:(barChart|lineChart|areaChart|pieChart|doughnutChart)>([\s\S]*?)(<\/c:\1>)/
  const plotMatch = plotPattern.exec(chartXml)
  if (!plotMatch?.[1] || plotMatch[2] === undefined) {
    throw new ChartEditError('This chart type does not support data labels.')
  }
  const inner = plotMatch[2]
  const numFmt =
    format === undefined
      ? ''
      : `<c:numFmt formatCode="${escapeXmlAttribute(format)}" sourceLinked="0"/>`
  const dLblPos = position === undefined ? '' : `<c:dLblPos val="${DLBL_POSITIONS[position]}"/>`
  const existing = /<\/c:ser><c:dLbls>([\s\S]*?)<\/c:dLbls>/.exec(inner)
  let next: string
  if (existing && existing[1] !== undefined) {
    let labels = existing[1]
    if (numFmt !== '') {
      const pattern = /<c:numFmt [^>]*\/>/
      labels = pattern.test(labels) ? labels.replace(pattern, () => numFmt) : numFmt + labels
    }
    if (dLblPos !== '') {
      const pattern = /<c:dLblPos val="[^"]*"\/>/
      if (pattern.test(labels)) {
        labels = labels.replace(pattern, () => dLblPos)
      } else {
        const anchor = /<c:show|<c:separator[>/]/.exec(labels)
        const at = anchor ? anchor.index : labels.length
        labels = labels.slice(0, at) + dLblPos + labels.slice(at)
      }
    }
    next = spliceMatch(inner, existing, `</c:ser><c:dLbls>${labels}</c:dLbls>`)
  } else {
    const lastSeriesEnd = inner.lastIndexOf('</c:ser>')
    if (lastSeriesEnd === -1) throw new ChartEditError('This chart has no series to label.')
    const at = lastSeriesEnd + '</c:ser>'.length
    const created =
      `<c:dLbls>${numFmt}${dLblPos}<c:showLegendKey val="0"/><c:showVal val="1"/>` +
      '<c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/>' +
      '<c:showBubbleSize val="0"/></c:dLbls>'
    next = inner.slice(0, at) + created + inner.slice(at)
  }
  return spliceMatch(chartXml, plotMatch, `<c:${plotMatch[1]}>${next}${plotMatch[3]}`)
}

function setAxisTitle(chartXml: string, axis: 'catAx' | 'valAx', title: string | null): string {
  const axisPattern = new RegExp(`<c:${axis}>([\\s\\S]*?)</c:${axis}>`)
  const axisMatch = axisPattern.exec(chartXml)
  if (!axisMatch || axisMatch[1] === undefined) {

    if (axis === 'catAx' && /<c:dateAx>/.test(chartXml)) {
      return setDateAxisTitle(chartXml, title)
    }
    throw new ChartEditError(`Chart has no ${axis === 'catAx' ? 'category' : 'value'} axis.`)
  }
  return chartXml.replace(
    axisPattern,
    (_full, inner: string) => `<c:${axis}>${patchAxisInnerTitle(inner, title)}</c:${axis}>`,
  )
}

function setDateAxisTitle(chartXml: string, title: string | null): string {
  return chartXml.replace(
    /<c:dateAx>([\s\S]*?)<\/c:dateAx>/,
    (_full, inner: string) => `<c:dateAx>${patchAxisInnerTitle(inner, title)}</c:dateAx>`,
  )
}

function patchAxisInnerTitle(axisInner: string, title: string | null): string {
  const stripped = axisInner.replace(/<c:title>[\s\S]*?<\/c:title>/, '')
  if (title === null) return stripped
  const anchor =
    /<c:minorGridlines\/>|<c:minorGridlines>[\s\S]*?<\/c:minorGridlines>|<c:majorGridlines\/>|<c:majorGridlines>[\s\S]*?<\/c:majorGridlines>|<c:axPos val="[^"]*"\/>/g
  let insertAt = -1
  for (const found of stripped.matchAll(anchor)) {
    insertAt = found.index + found[0].length
  }
  if (insertAt === -1) throw new ChartEditError('Chart axis is missing its position element.')
  return stripped.slice(0, insertAt) + builtTitle(escapeXmlText(title)) + stripped.slice(insertAt)
}

function setSeriesData(
  chartXml: string,
  entry: NonNullable<WorkbookChartEdit['series']>[number],
): string {
  const isScatter = /<c:scatterChart[\s>]/.test(chartXml)
  const seriesPattern = /<c:ser>[\s\S]*?<\/c:ser>/g
  let found = false
  let position = -1
  const result = chartXml.replace(seriesPattern, (serXml) => {
    position += 1
    if (position !== entry.index) return serXml
    found = true
    let next = serXml
    if (entry.name !== undefined) {
      const tx = `<c:tx><c:v>${escapeXmlText(entry.name)}</c:v></c:tx>`
      if (/<c:tx>[\s\S]*?<\/c:tx>/.test(next)) {
        next = next.replace(/<c:tx>[\s\S]*?<\/c:tx>/, () => tx)
      } else {
        const anchor = /<c:order val="[0-9]+"\/>/.exec(next)
        if (!anchor) throw new ChartEditError('Chart series is missing idx/order structure.')
        next =
          next.slice(0, anchor.index + anchor[0].length) +
          tx +
          next.slice(anchor.index + anchor[0].length)
      }
    }
    if (entry.categories !== undefined) {
      if (isScatter) {
        next = setScatterXValues(next, entry.categories, entry.categoriesRef)
      } else {
        const catPattern = /<c:cat\/>|<c:cat>[\s\S]*?<\/c:cat>/
        const previousCat = catPattern.exec(next)?.[0] ?? ''

        const numeric = entry.categories.map((value) => Number(value))
        const keepNumeric =
          /<c:num(?:Ref|Lit)[\s>]/.test(previousCat) &&
          entry.categories.length > 0 &&
          entry.categories.every(
            (value, idx) => value.trim() !== '' && Number.isFinite(numeric[idx]),
          )

        const catRefXml =
          entry.categoriesRef !== undefined
            ? escapeXmlText(entry.categoriesRef)
            : /<c:f>([\s\S]*?)<\/c:f>/.exec(previousCat)?.[1]
        let cat: string
        if (keepNumeric) {
          const formatCode =
            /<c:formatCode>([^<]*)<\/c:formatCode>/.exec(previousCat)?.[1] ?? 'General'
          const data =
            `<c:formatCode>${formatCode}</c:formatCode>` +
            `<c:ptCount val="${entry.categories.length}"/>` +
            numeric.map((value, idx) => `<c:pt idx="${idx}"><c:v>${value}</c:v></c:pt>`).join('')

          cat =
            catRefXml === undefined
              ? `<c:cat><c:numLit>${data}</c:numLit></c:cat>`
              : `<c:cat><c:numRef><c:f>${catRefXml}</c:f>` +
                `<c:numCache>${data}</c:numCache></c:numRef></c:cat>`
        } else {
          const points =
            `<c:ptCount val="${entry.categories.length}"/>` +
            entry.categories
              .map((value, idx) => `<c:pt idx="${idx}"><c:v>${escapeXmlText(value)}</c:v></c:pt>`)
              .join('')

          cat =
            catRefXml === undefined
              ? `<c:cat><c:strLit>${points}</c:strLit></c:cat>`
              : `<c:cat><c:strRef><c:f>${catRefXml}</c:f>` +
                `<c:strCache>${points}</c:strCache></c:strRef></c:cat>`
        }
        if (previousCat !== '') {
          next = next.replace(catPattern, () => cat)
        } else {
          const valElement = /<c:val\/>|<c:val>/.exec(next)
          if (!valElement) throw new ChartEditError('Chart series has no value element.')
          next = next.slice(0, valElement.index) + cat + next.slice(valElement.index)
        }
      }
    }
    if (entry.values !== undefined) {
      const tag = isScatter ? 'yVal' : 'val'
      const points = entry.values
        .map((value, idx) => `<c:pt idx="${idx}"><c:v>${value}</c:v></c:pt>`)
        .join('')

      const valPattern = new RegExp(`<c:${tag}/>|<c:${tag}>[\\s\\S]*?</c:${tag}>`)
      const previousVal = valPattern.exec(next)?.[0] ?? ''
      const formatCode = /<c:formatCode>([^<]*)<\/c:formatCode>/.exec(previousVal)?.[1] ?? 'General'
      const data =
        `<c:formatCode>${formatCode}</c:formatCode>` +
        `<c:ptCount val="${entry.values.length}"/>${points}`

      const valRefXml =
        entry.valuesRef !== undefined
          ? escapeXmlText(entry.valuesRef)
          : /<c:f>([\s\S]*?)<\/c:f>/.exec(previousVal)?.[1]
      const val =
        valRefXml === undefined
          ? `<c:${tag}><c:numLit>${data}</c:numLit></c:${tag}>`
          : `<c:${tag}><c:numRef><c:f>${valRefXml}</c:f>` +
            `<c:numCache>${data}</c:numCache></c:numRef></c:${tag}>`
      if (!valPattern.test(next)) throw new ChartEditError('Chart series has no value element.')
      next = next.replace(valPattern, () => val)
    }
    return next
  })
  if (!found) throw new ChartEditError(`Chart has no series with index ${entry.index}.`)
  return result
}

function setScatterXValues(
  serXml: string,
  categories: readonly string[],
  categoriesRef: string | undefined,
): string {
  const points =
    `<c:formatCode>General</c:formatCode><c:ptCount val="${categories.length}"/>` +
    categories
      .map((value, idx) => {
        const numeric = Number(value)
        const x = value.trim() !== '' && Number.isFinite(numeric) ? numeric : idx
        return `<c:pt idx="${idx}"><c:v>${x}</c:v></c:pt>`
      })
      .join('')
  const xValPattern = /<c:xVal\/>|<c:xVal>[\s\S]*?<\/c:xVal>/

  const refXml =
    categoriesRef !== undefined
      ? escapeXmlText(categoriesRef)
      : /<c:f>([\s\S]*?)<\/c:f>/.exec(xValPattern.exec(serXml)?.[0] ?? '')?.[1]
  const xVal =
    refXml === undefined
      ? `<c:xVal><c:numLit>${points}</c:numLit></c:xVal>`
      : `<c:xVal><c:numRef><c:f>${refXml}</c:f>` +
        `<c:numCache>${points}</c:numCache></c:numRef></c:xVal>`
  if (xValPattern.test(serXml)) return serXml.replace(xValPattern, () => xVal)

  const anchor = /<c:yVal[>/]|<c:smooth[\s/>]/.exec(serXml)
  const at = anchor ? anchor.index : serXml.lastIndexOf('</c:ser>')
  return serXml.slice(0, at) + xVal + serXml.slice(at)
}

function setChartTitle(chartXml: string, title: string): string {
  const escaped = escapeXmlText(title)
  const xml = chartXml.replace(/<c:autoTitleDeleted val="1"\/>/, '<c:autoTitleDeleted val="0"/>')
  const plotAreaAt = xml.search(/<c:plotArea[\s>]/)
  const scope = plotAreaAt === -1 ? xml : xml.slice(0, plotAreaAt)
  const titleElement = /<c:title>[\s\S]*?<\/c:title>/.exec(scope)
  if (titleElement) {
    let isFirstRun = true
    const rewritten = titleElement[0].replace(
      /(<a:t>)[\s\S]*?(<\/a:t>)|<a:t\/>/g,
      (_full, open: string | undefined, close: string | undefined) => {
        const text = isFirstRun ? escaped : ''
        isFirstRun = false
        return `${open ?? '<a:t>'}${text}${close ?? '</a:t>'}`
      },
    )
    if (isFirstRun) {

      return xml.replace(/<c:title>[\s\S]*?<\/c:title>/, () => builtTitle(escaped))
    }
    return xml.replace(/<c:title>[\s\S]*?<\/c:title>/, () => rewritten)
  }
  const chartOpen = /<c:chart>/.exec(xml)
  if (!chartOpen) throw new ChartEditError('Chart part has no c:chart element.')
  const insertAt = chartOpen.index + chartOpen[0].length
  const autoTitle = /<c:autoTitleDeleted /.test(xml) ? '' : '<c:autoTitleDeleted val="0"/>'
  return xml.slice(0, insertAt) + `${builtTitle(escaped)}${autoTitle}` + xml.slice(insertAt)
}

function builtTitle(escapedText: string): string {
  return (
    '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r>' +
    `<a:t>${escapedText}</a:t>` +
    '</a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
  )
}

function convertChartType(
  chartXml: string,
  target: NonNullable<WorkbookChartEdit['chartType']>,
): string {
  const plots = matchPlots(chartXml)
  const plotMatch = plots[0]
  if (!plotMatch) {
    throw new ChartEditError('This chart type cannot be converted.')
  }
  const combo = plots.length > 1
  if (combo) {
    for (const plot of plots) {
      if (
        plot.family !== 'barChart' &&
        plot.family !== 'lineChart' &&
        plot.family !== 'areaChart'
      ) {
        throw new ChartEditError('Only bar, line, and area combos can be converted.')
      }
    }
  } else if (!(CONVERTIBLE_PLOTS as readonly string[]).includes(plotMatch.family)) {
    throw new ChartEditError(`Converting a ${plotMatch.family} is not supported.`)
  }
  const current = plotMatch.family
  const inner = combo ? plots.map((plot) => plot.inner).join('') : plotMatch.inner
  const targetElement = TARGET_PLOTS[target]
  const currentIsPie = !combo && (current === 'pieChart' || current === 'doughnutChart')
  const targetIsPie = targetElement === 'pieChart' || targetElement === 'doughnutChart'

  if (!combo) {
    if (current === 'barChart' && targetElement === 'barChart') {
      const direction = target === 'column' ? 'col' : 'bar'
      return chartXml.replace(/<c:barDir val="[^"]*"\/>/, () => `<c:barDir val="${direction}"/>`)
    }
    if (targetElement === current) return chartXml
  }

  const series = [...inner.matchAll(/<c:ser>[\s\S]*?<\/c:ser>/g)].map((match) =>
    sanitizeSeries(match[0], targetIsPie),
  )
  if (series.length === 0) {
    throw new ChartEditError('This chart has no series to convert.')
  }
  const parts: string[] = []
  if (targetElement === 'barChart') {
    parts.push(`<c:barDir val="${target === 'bar' ? 'bar' : 'col'}"/>`)
  }
  if (!targetIsPie) {
    const grouping = /<c:grouping val="(stacked|percentStacked)"\/>/.exec(inner)?.[1]
    parts.push(
      `<c:grouping val="${grouping ?? (targetElement === 'barChart' ? 'clustered' : 'standard')}"/>`,
    )
  }
  parts.push(`<c:varyColors val="${targetIsPie ? '1' : '0'}"/>`, ...series)

  const plotLabels = /<\/c:ser>(<c:dLbls>[\s\S]*?<\/c:dLbls>)/.exec(inner)?.[1]
  if (plotLabels) parts.push(plotLabels.replace(/<c:dLblPos val="[^"]*"\/>/, ''))
  if (targetElement === 'barChart') parts.push('<c:gapWidth val="150"/>')
  if (targetElement === 'lineChart') parts.push('<c:marker val="1"/>')
  if (targetIsPie) {
    parts.push('<c:firstSliceAng val="0"/>')
    if (targetElement === 'doughnutChart') parts.push('<c:holeSize val="50"/>')
    const plotReplaced = replacePlots(
      chartXml,
      plots,
      `<c:${targetElement}>${parts.join('')}</c:${targetElement}>`,
    )
    return plotReplaced.replace(
      /<c:(catAx|valAx|dateAx|serAx)>[\s\S]*?<\/c:\1>|<c:(?:catAx|valAx|dateAx|serAx)\/>/g,
      '',
    )
  }
  if (!currentIsPie && !combo) {
    const axisIds = [...inner.matchAll(/<c:axId val="[0-9]+"\/>/g)].map((match) => match[0])
    if (axisIds.length === 0) {
      throw new ChartEditError('This chart has no axes to convert.')
    }
    parts.push(...axisIds)
    return replacePlots(
      chartXml,
      plots,
      `<c:${targetElement}>${parts.join('')}</c:${targetElement}>`,
    )
  }
  if (combo) {

    const plotAreaMatch = /<c:plotArea>([\s\S]*?)<\/c:plotArea>/.exec(chartXml)
    if (!plotAreaMatch || plotAreaMatch[1] === undefined) {
      throw new ChartEditError('Chart part has no plot area.')
    }
    const axes = matchAxes(plotAreaMatch[1])
    if (/<c:serAx[>/]/.test(plotAreaMatch[1])) {
      throw new ChartEditError('This combo has series axes this conversion cannot keep.')
    }
    const { primaryCat, primaryVal, leftovers } = classifyAxes(axes)
    if (
      !primaryCat ||
      !primaryVal ||
      primaryCat.id === undefined ||
      primaryVal.id === undefined ||
      leftovers.length > 0
    ) {
      throw new ChartEditError('This combo has axes this conversion cannot keep.')
    }
    parts.push(`<c:axId val="${primaryCat.id}"/>`, `<c:axId val="${primaryVal.id}"/>`)
    const { layout, rest } = plotAreaRemainder(plotAreaMatch[1], plots, axes)
    const keptAxes =
      retagCrossAx(primaryCat.xml, primaryVal.id) + retagCrossAx(primaryVal.xml, primaryCat.id)
    return (
      chartXml.slice(0, plotAreaMatch.index) +
      `<c:plotArea>${layout}<c:${targetElement}>${parts.join('')}</c:${targetElement}>` +
      `${keptAxes}${rest}</c:plotArea>` +
      chartXml.slice(plotAreaMatch.index + plotAreaMatch[0].length)
    )
  }

  parts.push(`<c:axId val="${SYNTH_CAT_AXIS_ID}"/>`, `<c:axId val="${SYNTH_VAL_AXIS_ID}"/>`)
  const catPos = target === 'bar' ? 'l' : 'b'
  const valPos = target === 'bar' ? 'b' : 'l'
  const axes =
    `<c:catAx><c:axId val="${SYNTH_CAT_AXIS_ID}"/>` +
    '<c:scaling><c:orientation val="minMax"/></c:scaling>' +
    `<c:delete val="0"/><c:axPos val="${catPos}"/>` +
    `<c:crossAx val="${SYNTH_VAL_AXIS_ID}"/></c:catAx>` +
    `<c:valAx><c:axId val="${SYNTH_VAL_AXIS_ID}"/>` +
    '<c:scaling><c:orientation val="minMax"/></c:scaling>' +
    `<c:delete val="0"/><c:axPos val="${valPos}"/><c:majorGridlines/>` +
    `<c:crossAx val="${SYNTH_CAT_AXIS_ID}"/></c:valAx>`
  return chartXml.replace(
    plotMatch.whole,
    () => `<c:${targetElement}>${parts.join('')}</c:${targetElement}>${axes}`,
  )
}

function sanitizeSeries(serXml: string, forPie: boolean): string {
  const cleaned = serXml
    .replace(/<c:invertIfNegative val="[^"]*"\/>/g, '')
    .replace(/<c:marker>[\s\S]*?<\/c:marker>/g, '')
    .replace(/<c:smooth val="[^"]*"\/>/g, '')
    .replace(/<c:shape val="[^"]*"\/>/g, '')
    .replace(/<c:explosion val="[^"]*"\/>/g, '')

  return forPie ? cleaned.replace(/<c:trendline>[\s\S]*?<\/c:trendline>/g, '') : cleaned
}

function setSeriesColor(chartXml: string, seriesIndex: number, color: string): string {
  const argb = color.slice(1).toUpperCase()
  const spPr =
    `<c:spPr><a:solidFill><a:srgbClr val="${argb}"/></a:solidFill>` +
    `<a:ln><a:solidFill><a:srgbClr val="${argb}"/></a:solidFill></a:ln></c:spPr>`
  const seriesPattern = /<c:ser>[\s\S]*?<\/c:ser>/g
  let found = false

  let position = -1
  const result = chartXml.replace(seriesPattern, (serXml) => {
    position += 1
    if (position !== seriesIndex) return serXml
    found = true

    const dPtAt = serXml.indexOf('<c:dPt>')
    const scope = dPtAt === -1 ? serXml : serXml.slice(0, dPtAt)
    const replaced = scope.replace(/<c:spPr>[\s\S]*?<\/c:spPr>/, () => spPr)
    if (replaced !== scope) return replaced + (dPtAt === -1 ? '' : serXml.slice(dPtAt))

    const anchor = /<c:tx>[\s\S]*?<\/c:tx>/.exec(serXml) ?? /<c:order val="[0-9]+"\/>/.exec(serXml)
    if (!anchor) throw new ChartEditError('Chart series is missing idx/order structure.')
    const insertAt = anchor.index + anchor[0].length
    return serXml.slice(0, insertAt) + spPr + serXml.slice(insertAt)
  })
  if (!found) throw new ChartEditError(`Chart has no series with index ${seriesIndex}.`)
  return result
}

function setPointColors(
  chartXml: string,
  seriesIndex: number,
  points: Record<string, string>,
): string {
  const seriesPattern = /<c:ser>[\s\S]*?<\/c:ser>/g
  let found = false
  let position = -1
  const result = chartXml.replace(seriesPattern, (serXml) => {
    position += 1
    if (position !== seriesIndex) return serXml
    found = true
    let next = serXml
    const entries = Object.entries(points)
      .map(([point, color]) => [Number(point), color] as const)
      .sort((a, b) => a[0] - b[0])
    for (const [point, color] of entries) {
      next = upsertPointColor(next, point, color)
    }
    return next
  })
  if (!found) throw new ChartEditError(`Chart has no series with index ${seriesIndex}.`)
  return result
}

function upsertPointColor(serXml: string, pointIndex: number, color: string): string {
  const fill = `<a:solidFill><a:srgbClr val="${color.slice(1).toUpperCase()}"/></a:solidFill>`
  const dPts = [...serXml.matchAll(/<c:dPt>[\s\S]*?<\/c:dPt>/g)]
  for (const dPt of dPts) {
    const idx = Number(/<c:idx val="([0-9]+)"\/>/.exec(dPt[0])?.[1])
    if (idx !== pointIndex) continue
    return (
      serXml.slice(0, dPt.index) +
      patchPointFill(dPt[0], fill) +
      serXml.slice(dPt.index + dPt[0].length)
    )
  }
  const element =
    `<c:dPt><c:idx val="${pointIndex}"/><c:bubble3D val="0"/>` + `<c:spPr>${fill}</c:spPr></c:dPt>`
  const insertAt = dPtInsertionIndex(serXml, dPts, pointIndex)
  return serXml.slice(0, insertAt) + element + serXml.slice(insertAt)
}

function dPtInsertionIndex(
  serXml: string,
  dPts: readonly RegExpExecArray[],
  pointIndex: number,
): number {
  let insertAt = -1
  for (const dPt of dPts) {
    const idx = Number(/<c:idx val="([0-9]+)"\/>/.exec(dPt[0])?.[1])
    if (idx > pointIndex) return dPt.index
    insertAt = dPt.index + dPt[0].length
  }
  if (insertAt !== -1) return insertAt
  const anchor = /<c:dLbls[>/]|<c:cat[>/]|<c:val[>/]|<c:xVal[>/]/.exec(serXml)
  if (!anchor) throw new ChartEditError('Chart series has no data element to anchor a point.')
  return anchor.index
}

function patchPointFill(dPtXml: string, fill: string): string {
  const spPrMatch = /<c:spPr>([\s\S]*?)<\/c:spPr>/.exec(dPtXml)
  if (!spPrMatch || spPrMatch[1] === undefined) {
    const anchor = /<c:pictureOptions[\s/>]|<c:extLst[\s/>]/.exec(dPtXml)
    const insertAt = anchor ? anchor.index : dPtXml.lastIndexOf('</c:dPt>')
    return dPtXml.slice(0, insertAt) + `<c:spPr>${fill}</c:spPr>` + dPtXml.slice(insertAt)
  }
  const inner = spPrMatch[1]

  const lnAt = inner.search(/<a:ln[\s>]/)
  const head = lnAt === -1 ? inner : inner.slice(0, lnAt)
  const tail = lnAt === -1 ? '' : inner.slice(lnAt)
  const fillPattern =
    /<a:noFill\/>|<a:solidFill>[\s\S]*?<\/a:solidFill>|<a:gradFill[\s\S]*?<\/a:gradFill>|<a:pattFill[\s\S]*?<\/a:pattFill>|<a:blipFill[\s\S]*?<\/a:blipFill>|<a:grpFill\/>/
  const nextHead = fillPattern.test(head) ? head.replace(fillPattern, () => fill) : head + fill
  return dPtXml.replace(spPrMatch[0], () => `<c:spPr>${nextHead}${tail}</c:spPr>`)
}

function escapeXmlText(input: string): string {
  return input.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
}

function escapeXmlAttribute(input: string): string {
  return escapeXmlText(input).replaceAll('"', '&quot;')
}
