import { XMLParser } from 'fast-xml-parser'
import { resolveFontRef, type Theme } from './theme'
import { applyColorMods, resolveColorNode, scaleLuminance } from './color'
import type { Fill } from './types'

const chartParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
  isArray: (name) => ['c:ser', 'c:pt', 'c:lvl', 'c:dPt'].includes(name),
})

export type ChartKind =
  'line' | 'bar' | 'pie' | 'area' | 'scatter' | 'radar' | 'funnel' | 'sunburst' | 'unknown'

export interface ChartSeries {
  name?: string

  noFill?: boolean

  color?: string
  values: Array<number | null>

  plotKind?: 'line' | 'bar' | 'area'

  xValues?: Array<number | null>

  bubbleSizes?: Array<number | null>

  pointLabels?: string[]

  smooth?: boolean

  paletteIdx?: number

  dataLabels?: boolean

  dLblOverrides?: Array<{
    idx: number
    hidden?: boolean
    val?: boolean
    cat?: boolean
    ser?: boolean
    pct?: boolean
    sizePt?: number
    color?: string

    text?: string
    bold?: boolean

    fill?: string | null
    border?: string | null
  }>

  dLblOnlyPoints?: boolean

  dataLabelFmt?: string

  dataLabelFill?: string
  dataLabelBorder?: string

  dash?: string

  lineWidthPt?: number

  marker?: boolean

  pointColors?: Array<string | undefined>

  pointFills?: Array<Fill | undefined>

  pointNoFill?: Array<boolean | undefined>

  pointLines?: Array<{ color: string | null; widthPt?: number } | undefined>

  explosionPct?: number

  pointExplosionPct?: Array<number | undefined>

  secondaryAxis?: boolean

  valFmt?: string

  fromStock?: boolean
}

export interface ChartAxisStyle {

  min?: number
  max?: number
  labelColor?: string
  labelSizePt?: number
  labelBold?: boolean

  titleSizePt?: number
  titleBold?: boolean
  titleItalic?: boolean
  titleColor?: string

  labelRotDeg?: number

  labelCaps?: boolean
  labelSpcPt?: number

  hidden?: boolean

  tickLblHidden?: boolean

  tickLblPos?: 'low' | 'high'

  tickLblGarbage?: boolean

  numFmt?: string
  lineColor?: string

  lineHidden?: boolean
  gridColor?: string

  gridColorAuto?: boolean
  gridDash?: boolean

  gridDashVal?: string

  gridWidthEmu?: number

  minorGridColor?: string
  minorGridWidthEmu?: number

  minorGridAuto?: boolean

  majorUnit?: number
  minorUnit?: number

  tickLblSkip?: number
  tickMarkSkip?: number
  title?: string

  titleOverlay?: boolean

  reversed?: boolean

  logBase?: number

  crosses?: 'autoZero' | 'min' | 'max'

  isDate?: boolean
}

export interface ChartDataTable {
  showKeys: boolean
  horzBorder: boolean
  vertBorder: boolean
  outline: boolean
  sizePt?: number
  textColor?: string
  lineColor?: string
}

export interface ChartModel {
  kind: ChartKind

  barDir?: 'col' | 'bar'
  grouping?: 'clustered' | 'stacked' | 'percentStacked' | 'standard'

  gapWidthPct?: number

  overlapPct?: number
  categories: string[]
  series: ChartSeries[]

  legendPos?: 't' | 'b' | 'l' | 'r' | 'tr'

  legendPt?: number
  legendBold?: boolean

  legendColor?: string

  legendOverlay?: boolean

  legendOrder?: number[]

  legendLayout?: {
    x?: number
    y?: number
    w?: number
    h?: number
    xMode?: 'edge' | 'factor'
    yMode?: 'edge' | 'factor'
  }

  legendRtl?: boolean

  hasStylePart?: boolean

  plotLayout?: { x: number; y: number; w: number; h: number }
  valAxis?: ChartAxisStyle

  dataTable?: ChartDataTable

  valAxis2?: ChartAxisStyle
  catAxis?: ChartAxisStyle

  holePct?: number

  firstSliceAngDeg?: number

  scatterStyle?: string

  radarStyle?: 'standard' | 'marker' | 'filled'

  categoryGroups?: Array<{ label: string; start: number }>

  dataLabels?: boolean

  dataLabelsPct?: boolean

  dataLabelsValPct?: boolean

  ofPie?: { splitPos: number; secondPieSize: number; gapWidth: number }

  pctBase?: number

  dataLabelSerName?: boolean
  dataLabelCatName?: boolean

  dataLabelNoValue?: boolean

  dataLabelFmt?: string

  dataLabelPt?: number
  dataLabelBold?: boolean

  dataLabelRotDeg?: number
  dataLabelCaps?: boolean
  dataLabelSpcPt?: number

  title?: string

  titlePt?: number

  titleOverlay?: boolean

  titleBold?: boolean
  titleItalic?: boolean
  titleColor?: string

  titleCaps?: boolean
  titleSpcPt?: number

  bgFill?: Fill

  plotFill?: Fill

  plotBorder?: { color: string; widthEmu: number }

  border?: { color: string; widthEmu: number }

  themePalette?: string[]

  varyColors?: boolean

  bubbleScale?: number

  bubbleSizeIsWidth?: boolean

  stock?: { hiLowLines: boolean; upDownBars: boolean; gapWidthPct?: number }

  sunburst?: {
    levels: string[][]
    sizes: Array<number | null>
    pointColors?: Array<string | undefined>
  }

  userLines?: Array<{
    x1: number
    y1: number
    x2: number
    y2: number
    color: string
    widthEmu: number
  }>

  defaultTextPt?: number

  fontFamily?: string

  defaultTextColor?: string

  pseudo3D?: boolean

  rotXDeg?: number

  bar3D?: {
    rotX: number
    rotY: number

    depthPct: number

    rAngAx: boolean

    gapDepthPct: number

    serAxLabels: boolean
  }

  area3D?: {
    rotX: number
    rotY: number

    gapDepthPct: number
    serAxLabels: boolean
  }
}

export function parseChartXml(
  xml: string,
  theme?: Theme,

  resolveFill?: (spPr: unknown) => Fill | undefined,
): ChartModel | null {
  let doc: any
  try {
    doc = chartParser.parse(xml)
  } catch {
    return null
  }
  tailPaddingLeft = MAX_TAIL_PADDING
  const date1904Node = doc['c:chartSpace']?.['c:date1904']
  const date1904Raw =
    typeof date1904Node === 'object' && date1904Node !== null
      ? String(date1904Node['@_val'] ?? '')
          .trim()
          .toLowerCase()
      : ''
  const date1904 =
    date1904Node != null &&
    (date1904Raw === '' || date1904Raw === '1' || date1904Raw === 'true' || date1904Raw === 'on')
  const chart = doc['c:chartSpace']?.['c:chart']
  const plotArea = chart?.['c:plotArea']
  if (!plotArea) return null

  const plots = (n: any): any[] => (Array.isArray(n) ? n : n ? [n] : [])
  const cartesian: Array<{ kind: 'bar' | 'area' | 'line'; plot: any; stock?: boolean }> = []

  const stockPlot = plotArea['c:stockChart']
  for (const p of plots(plotArea['c:barChart'] ?? plotArea['c:bar3DChart']))
    cartesian.push({ kind: 'bar', plot: p })
  for (const p of plots(plotArea['c:areaChart'] ?? plotArea['c:area3DChart']))
    cartesian.push({ kind: 'area', plot: p })
  for (const p of plots(plotArea['c:lineChart'] ?? plotArea['c:line3DChart']))
    cartesian.push({ kind: 'line', plot: p })
  for (const p of plots(stockPlot)) cartesian.push({ kind: 'line', plot: p, stock: true })

  const piePlot =
    plotArea['c:pieChart'] ??
    plotArea['c:pie3DChart'] ??
    plotArea['c:doughnutChart'] ??
    plotArea['c:ofPieChart']

  const is3D = !!(
    plotArea['c:bar3DChart'] ||
    plotArea['c:area3DChart'] ||
    plotArea['c:line3DChart'] ||
    plotArea['c:pie3DChart']
  )

  let kind: ChartKind
  let plot: any
  let ofPie: ChartModel['ofPie']
  if (cartesian.length) {

    kind = cartesian[0]!.kind
    plot = cartesian[0]!.plot
  } else if (piePlot) {
    kind = 'pie'
    plot = piePlot
    if (plotArea['c:ofPieChart']) {
      const num = (k: string, dflt: number) => {
        const v = parseInt(piePlot[k]?.['@_val'], 10)
        return Number.isFinite(v) && v > 0 ? v : dflt
      }
      ofPie = {
        splitPos: num('c:splitPos', 2),
        secondPieSize: num('c:secondPieSize', 75),
        gapWidth: num('c:gapWidth', 150),
      }
    }
  } else if (plotArea['c:scatterChart'] || plotArea['c:bubbleChart']) {

    kind = 'scatter'
    plot = plotArea['c:scatterChart'] ?? plotArea['c:bubbleChart']
  } else if (plotArea['c:radarChart']) {
    kind = 'radar'
    plot = plotArea['c:radarChart']
  } else {
    return null
  }

  const valAxRaw = plotArea['c:valAx']
  const valAxes: any[] = Array.isArray(valAxRaw) ? valAxRaw : valAxRaw ? [valAxRaw] : []
  const secValAxNode =
    kind !== 'scatter' && cartesian.length > 1
      ? valAxes.find((a) => a?.['c:axPos']?.['@_val'] === 'r' && a?.['c:delete']?.['@_val'] !== '1')
      : undefined
  const secAxId: string | undefined = secValAxNode?.['c:axId']?.['@_val']

  const plotAxIds = (plotNode: any): string[] => {
    const raw = plotNode?.['c:axId']
    const arr: any[] = Array.isArray(raw) ? raw : raw ? [raw] : []
    return arr.map((a) => a?.['@_val']).filter((v): v is string => v != null)
  }

  const series: ChartSeries[] = []
  const plotGroups: Array<{ start: number; end: number; stacked: boolean; hbar: boolean }> = []
  let categories: string[] = []
  let catSerials: number[] | undefined
  let categoryGroups: Array<{ label: string; start: number }> | undefined
  const parsePlotSeries = (
    plotNode: any,
    plotKind: ChartKind,
    tagPlotKind: boolean,
    secondary = false,
    fromStock = false,
  ) => {
    const groupStart = series.length
    const sersRaw = plotNode['c:ser']
    const sers: any[] = Array.isArray(sersRaw) ? sersRaw : sersRaw ? [sersRaw] : []
    const plotMarkerNode = plotNode['c:marker']
    const plotMarker = plotMarkerNode != null && plotMarkerNode?.['@_val'] !== '0'
    for (const ser of sers) {
      if (series.length >= MAX_CHART_SERIES) break

      const s: ChartSeries = {
        values: readNumPoints(plotKind === 'scatter' ? ser['c:yVal'] : ser['c:val']),
      }

      if (!s.values.length) continue
      const valFmt = cacheFormatCode(plotKind === 'scatter' ? ser['c:yVal'] : ser['c:val'])
      if (valFmt) s.valFmt = valFmt
      if (tagPlotKind) s.plotKind = plotKind as 'line' | 'bar' | 'area'

      const palIdx = parseInt(ser['c:idx']?.['@_val'], 10)
      if (Number.isFinite(palIdx)) s.paletteIdx = palIdx
      if (secondary) s.secondaryAxis = true
      if (plotKind === 'bar' && ser['c:spPr'] && 'a:noFill' in ser['c:spPr']) s.noFill = true
      if (fromStock) s.fromStock = true
      if (plotKind === 'scatter') {
        const xs = readNumPoints(ser['c:xVal'])
        if (xs.length) s.xValues = xs
        const sizes = readNumPoints(ser['c:bubbleSize'])
        if (sizes.length) s.bubbleSizes = sizes
      }
      const name = readStrPoints(ser['c:tx'])[0]
      if (name != null) s.name = name

      const color = serColor(
        ser,
        theme,
        !s.bubbleSizes && (plotKind === 'line' || plotKind === 'scatter' || plotKind === 'radar'),
      )
      if (color) s.color = color
      if (ser['c:smooth']?.['@_val'] === '1') s.smooth = true

      const serExtRaw = ser['c:extLst']?.['c:ext']
      const serExts: any[] = Array.isArray(serExtRaw) ? serExtRaw : serExtRaw ? [serExtRaw] : []
      const rangeCache = serExts
        .map((e) => e?.['c15:datalabelsRange']?.['c15:dlblRangeCache'])
        .find(Boolean)
      const dLblExtRaw = ser['c:dLbls']?.['c:extLst']?.['c:ext']
      const dLblExts: any[] = Array.isArray(dLblExtRaw)
        ? dLblExtRaw
        : dLblExtRaw
          ? [dLblExtRaw]
          : []
      const showRange = dLblExts.some((e) => e?.['c15:showDataLabelsRange']?.['@_val'] === '1')
      if (rangeCache && showRange) {
        const labs = readPoints(rangeCache).map((v) => v ?? '')
        if (labs.some((v) => v)) s.pointLabels = labs
      }
      const serLn = ser['c:spPr']?.['a:ln']
      const serDash = serLn?.['a:prstDash']?.['@_val']
      if (typeof serDash === 'string' && serDash !== 'solid') s.dash = serDash
      const serLnW = parseInt(serLn?.['@_w'], 10)
      if (Number.isFinite(serLnW) && serLnW > 0) s.lineWidthPt = serLnW / 12700

      const dlOn = (d: any) =>
        !!d &&
        typeof d === 'object' &&
        d['c:delete']?.['@_val'] !== '1' &&
        (d['c:showVal']?.['@_val'] === '1' || d['c:showPercent']?.['@_val'] === '1')
      const serDl = ser['c:dLbls']
      s.dataLabels = serDl && typeof serDl === 'object' ? dlOn(serDl) : dlOn(plotNode['c:dLbls'])
      if (serDl && typeof serDl === 'object') {
        const fmt = serDl['c:numFmt']?.['@_formatCode']
        if (typeof fmt === 'string' && fmt && fmt !== 'General') s.dataLabelFmt = fmt
        const box = labelBox(serDl['c:spPr'], theme)
        if (box.fill) s.dataLabelFill = box.fill
        if (box.border) s.dataLabelBorder = box.border
      }
      const dLblRaw = serDl?.['c:dLbl']
      const overrides = (Array.isArray(dLblRaw) ? dLblRaw : dLblRaw ? [dLblRaw] : [])
        .map((d: any): NonNullable<ChartSeries['dLblOverrides']>[number] | null => {
          const idx = parseInt(d?.['c:idx']?.['@_val'], 10)
          if (!Number.isFinite(idx)) return null
          if (d['c:delete']?.['@_val'] === '1') return { idx, hidden: true }
          const flag = (k: string) => d[k]?.['@_val'] === '1'

          const rich = d['c:tx']?.['c:rich']
          const richText = rich ? collectText(rich) : undefined
          if (
            richText == null &&
            !['c:showVal', 'c:showCatName', 'c:showSerName', 'c:showPercent'].some((k) => k in d)
          )
            return null
          const dP = d['c:txPr']?.['a:p']
          const rP = rich?.['a:p']
          const rP0 = Array.isArray(rP) ? rP[0] : rP
          const rR0 = Array.isArray(rP0?.['a:r']) ? rP0['a:r'][0] : rP0?.['a:r']
          const rPr =
            rR0?.['a:rPr'] ??
            rP0?.['a:pPr']?.['a:defRPr'] ??
            (Array.isArray(dP) ? dP[0] : dP)?.['a:pPr']?.['a:defRPr']
          const sz = parseInt(rPr?.['@_sz'], 10)
          const color = resolveColorNode(rPr?.['a:solidFill'], theme)
          const box = labelBox(d['c:spPr'], theme)
          return {
            idx,
            val: flag('c:showVal'),
            cat: flag('c:showCatName'),
            ser: flag('c:showSerName'),
            pct: flag('c:showPercent'),
            ...(richText != null ? { text: richText, bold: rPr?.['@_b'] === '1' } : {}),
            ...(Number.isFinite(sz) && sz > 0 ? { sizePt: sz / 100 } : {}),
            ...(color ? { color } : {}),
            ...box,
          }
        })
        .filter((o) => o != null)
      if (overrides.length) {
        s.dLblOverrides = overrides
        const serShowsAny =
          !!serDl &&
          typeof serDl === 'object' &&
          serDl['c:delete']?.['@_val'] !== '1' &&
          ['c:showVal', 'c:showPercent', 'c:showCatName', 'c:showSerName'].some(
            (k) => serDl[k]?.['@_val'] === '1',
          )
        if (
          overrides.some((o) => !o.hidden && (o.val || o.cat || o.ser || o.pct || o.text != null))
        ) {
          s.dataLabels = true
          if (!serShowsAny) s.dLblOnlyPoints = true
        }
      }
      const markerSym = ser['c:marker']?.['c:symbol']?.['@_val']
      if (plotKind === 'line')

        s.marker = fromStock
          ? markerSym !== 'none'
          : markerSym != null
            ? markerSym !== 'none'
            : plotMarker

      else if ((plotKind === 'scatter' || plotKind === 'radar') && markerSym != null)
        s.marker = markerSym !== 'none'
      const expl = parseInt(ser['c:explosion']?.['@_val'], 10)
      if (Number.isFinite(expl) && expl > 0) s.explosionPct = expl

      const dPts: any[] = ser['c:dPt'] ?? []
      if (dPts.length) {
        const pointColors: Array<string | undefined> = []
        const pointFills: Array<Fill | undefined> = []
        const pointNoFill: Array<boolean | undefined> = []
        const pointLines: Array<{ color: string | null; widthPt?: number } | undefined> = []
        const pointExpl: Array<number | undefined> = []
        for (const dPt of dPts) {
          const idx = parseInt(dPt['c:idx']?.['@_val'], 10)
          if (!Number.isFinite(idx) || idx < 0 || idx >= s.values.length) continue
          const dSp = dPt['c:spPr']
          const c = resolveColorNode(dSp?.['a:solidFill'], theme)
          if (c != null) pointColors[idx] = c
          if (dSp && 'a:noFill' in dSp) pointNoFill[idx] = true
          else if (dSp && c == null) {
            const f = resolveFill?.(dSp)
            if (f && f.type !== 'none') pointFills[idx] = f
          }
          const dLn = dSp?.['a:ln']
          if (dLn && typeof dLn === 'object') {
            const lnColor = 'a:noFill' in dLn ? null : resolveColorNode(dLn['a:solidFill'], theme)
            const lnW = parseInt(dLn['@_w'], 10)
            if (lnColor !== undefined)
              pointLines[idx] = {
                color: lnColor,
                ...(Number.isFinite(lnW) && lnW > 0 ? { widthPt: lnW / 12700 } : {}),
              }
          }
          const pe = parseInt(dPt['c:explosion']?.['@_val'], 10)
          if (Number.isFinite(pe)) pointExpl[idx] = pe
        }
        if (pointColors.length) s.pointColors = pointColors
        if (pointFills.length) s.pointFills = pointFills
        if (pointNoFill.length) s.pointNoFill = pointNoFill
        if (pointLines.length) s.pointLines = pointLines
        if (pointExpl.length) s.pointExplosionPct = pointExpl
      }
      series.push(s)

      if (!categories.length) {
        categories = readStrPoints(ser['c:cat'], date1904)
        catSerials = readDateSerials(ser['c:cat'])
      }

      if (!categoryGroups) {
        const multi = ser['c:cat']?.['c:multiLvlStrRef']?.['c:multiLvlStrCache']
        const lvlsRaw = multi?.['c:lvl']
        const lvls: any[] = Array.isArray(lvlsRaw) ? lvlsRaw : lvlsRaw ? [lvlsRaw] : []
        if (lvls.length > 1) {
          const ptsRaw = lvls[1]?.['c:pt']
          const pts: any[] = Array.isArray(ptsRaw) ? ptsRaw : ptsRaw ? [ptsRaw] : []
          const groups = pts
            .map((pt) => {
              const v = pt?.['c:v']
              return {
                label: typeof v === 'string' ? v : v != null ? String(v['#text'] ?? '') : '',
                start: parseInt(pt?.['@_idx'], 10) || 0,
              }
            })
            .sort((a, b) => a.start - b.start)
          if (groups.length) categoryGroups = groups
        }
      }
    }
    const grouping = plotNode['c:grouping']?.['@_val']
    plotGroups.push({
      start: groupStart,
      end: series.length,
      stacked:
        (plotKind === 'bar' || plotKind === 'area') &&
        (grouping === 'stacked' || grouping === 'percentStacked'),
      hbar: plotKind === 'bar' && plotNode['c:barDir']?.['@_val'] === 'bar',
    })
  }
  if (cartesian.length > 1) {
    for (const c of cartesian)
      parsePlotSeries(
        c.plot,
        c.kind,
        true,
        secAxId != null && plotAxIds(c.plot).includes(secAxId),
        !!c.stock,
      )
  } else parsePlotSeries(plot, kind, false, false, !!cartesian[0]?.stock)
  if (!series.length) return null
  if (!categories.length) {

    let n = 0
    for (const s of series) if (s.values.length > n) n = s.values.length
    categories = Array.from({ length: n }, () => '')
  }

  const model: ChartModel = { kind, categories, series }
  if (ofPie) model.ofPie = ofPie
  if (categoryGroups) model.categoryGroups = categoryGroups

  if (is3D) {
    model.pseudo3D = true
    const rotX = parseInt(chart['c:view3D']?.['c:rotX']?.['@_val'], 10)
    if (Number.isFinite(rotX)) model.rotXDeg = rotX
    const b3 = plotArea['c:bar3DChart']
    const a3 = plotArea['c:area3DChart']
    const v3 = chart['c:view3D']
    const num = (node: any, dflt: number) => {
      const v = parseInt(node?.['@_val'], 10)
      return Number.isFinite(v) ? v : dflt
    }
    const serAx = plotArea['c:serAx']
    const serAxLabels =
      serAx != null &&
      serAx['c:delete']?.['@_val'] !== '1' &&
      serAx['c:tickLblPos']?.['@_val'] !== 'none'
    if (b3) {
      model.bar3D = {
        rotX: num(v3?.['c:rotX'], 15),
        rotY: num(v3?.['c:rotY'], 20),
        depthPct: num(v3?.['c:depthPercent'], 100),
        rAngAx: v3?.['c:rAngAx']?.['@_val'] !== '0',
        gapDepthPct: num(b3['c:gapDepth'], 150),
        serAxLabels,
      }
    }
    if (a3) {
      model.area3D = {
        rotX: num(v3?.['c:rotX'], 15),
        rotY: num(v3?.['c:rotY'], 20),
        gapDepthPct: num(a3['c:gapDepth'], 150),
        serAxLabels,
      }
    }
  }

  if (kind === 'bar' || kind === 'area' || kind === 'line') {
    const grouping = plot['c:grouping']?.['@_val']
    if (grouping) model.grouping = grouping
  }
  if (kind === 'bar') {
    const dir = plot['c:barDir']?.['@_val']
    model.barDir = dir === 'bar' ? 'bar' : 'col'

    const gap = parseInt(plot['c:gapWidth']?.['@_val'], 10)
    model.gapWidthPct = Number.isFinite(gap) ? gap : 150
    const ov = plot['c:overlap']?.['@_val']
    if (ov != null) model.overlapPct = parseInt(ov, 10) || 0
  }

  if (kind === 'pie') {
    const hole = plot['c:holeSize']?.['@_val']
    model.holePct = hole != null ? parseInt(hole, 10) || 0 : plotArea['c:doughnutChart'] ? 50 : 0
    const first = plot['c:firstSliceAng']?.['@_val']
    if (first != null) model.firstSliceAngDeg = parseInt(first, 10) || 0
    const vary = plot['c:varyColors']?.['@_val']
    if (vary === '0' || vary === 'false') model.varyColors = false
  }

  if (kind === 'scatter') {
    const st = plot['c:scatterStyle']?.['@_val']
    if (st) model.scatterStyle = String(st)
    const bScale = parseInt(plot['c:bubbleScale']?.['@_val'], 10)
    if (Number.isFinite(bScale) && bScale > 0) model.bubbleScale = bScale
    if (plot['c:sizeRepresents']?.['@_val'] === 'w') model.bubbleSizeIsWidth = true
  }

  if (kind === 'radar') {
    const st = plot['c:radarStyle']?.['@_val']
    model.radarStyle = st === 'filled' ? 'filled' : st === 'marker' ? 'marker' : 'standard'
  }

  if (stockPlot) {

    const udb = stockPlot['c:upDownBars']
    const gw = parseInt(udb?.['c:gapWidth']?.['@_val'], 10)
    model.stock = {
      hiLowLines: stockPlot['c:hiLowLines'] !== undefined,
      upDownBars: udb !== undefined,
      ...(Number.isFinite(gw) && gw >= 0 ? { gapWidthPct: gw } : {}),
    }
  }

  const legendNode = chart['c:legend']
  const legendPos = legendNode?.['c:legendPos']?.['@_val']
  if (legendNode) {
    model.legendPos = (legendPos as ChartModel['legendPos']) ?? 'r'

    const overlay = legendNode['c:overlay']?.['@_val']
    if (overlay === '1' || (overlay === undefined && legendPos === undefined)) {
      model.legendOverlay = true
    }
    const man = legendNode['c:layout']?.['c:manualLayout']
    if (man) {
      const frac = (k: string) => {
        const v = Number(man[k]?.['@_val'])
        return Number.isFinite(v) ? v : undefined
      }
      const mode = (k: string): 'edge' | 'factor' =>
        man[k]?.['@_val'] === 'edge' ? 'edge' : 'factor'
      const [lx, ly, lw, lh] = [frac('c:x'), frac('c:y'), frac('c:w'), frac('c:h')]
      if (lx !== undefined || ly !== undefined) {
        model.legendLayout = {
          ...(lx !== undefined ? { x: lx, xMode: mode('c:xMode') } : {}),
          ...(ly !== undefined ? { y: ly, yMode: mode('c:yMode') } : {}),
          ...(lw !== undefined && lw > 0 ? { w: lw } : {}),
          ...(lh !== undefined && lh > 0 ? { h: lh } : {}),
        }
      }
    }
    const legP = chart['c:legend']?.['c:txPr']?.['a:p']
    const legRPr = (Array.isArray(legP) ? legP[0] : legP)?.['a:pPr']?.['a:defRPr']

    if (legRPr?.['@_baseline'] === '-2147483648') delete model.legendPos
    const legSz = parseInt(legRPr?.['@_sz'], 10)
    if (Number.isFinite(legSz) && legSz > 0) model.legendPt = legSz / 100
    if (legRPr?.['@_b'] === '1') model.legendBold = true
    const legColor = resolveColorNode(legRPr?.['a:solidFill'], theme)
    if (legColor) model.legendColor = legColor
    const legPPr = (Array.isArray(legP) ? legP[0] : legP)?.['a:pPr']
    if (legPPr?.['@_rtl'] === '1') model.legendRtl = true

    const sideLegend =
      model.legendPos === 'r' || model.legendPos === 'l' || model.legendPos === 'tr'

    const catAxes = [plotArea['c:catAx'], plotArea['c:dateAx']].flatMap((raw: any) =>
      Array.isArray(raw) ? raw : raw ? [raw] : [],
    )
    const catReversed = catAxes.some(
      (ax: any) =>
        ax?.['c:delete']?.['@_val'] !== '1' &&
        ax?.['c:scaling']?.['c:orientation']?.['@_val'] === 'maxMin',
    )
    const order = plotGroups.flatMap((g) => {
      const idx: number[] = []
      for (let i = g.start; i < g.end; i++) idx.push(i)

      return (g.hbar && !catReversed) || (g.stacked && sideLegend) ? idx.reverse() : idx
    })
    const entriesRaw = legendNode['c:legendEntry']
    const entries: any[] = Array.isArray(entriesRaw) ? entriesRaw : entriesRaw ? [entriesRaw] : []
    const deleted = new Set(
      entries
        .filter((e) => e?.['c:delete']?.['@_val'] === '1')
        .map((e) => parseInt(e?.['c:idx']?.['@_val'], 10)),
    )
    const shown = order.filter((_, pos) => !deleted.has(pos))
    if (shown.length !== series.length || shown.some((si, k) => si !== k)) model.legendOrder = shown
  }

  const mLay = plotArea['c:layout']?.['c:manualLayout']
  if (mLay?.['c:layoutTarget']?.['@_val'] === 'inner') {
    const frac = (k: string) => Number(mLay[k]?.['@_val'])
    const edgeMode = (k: string) => {
      const m = mLay[k]?.['@_val']
      return m == null || m === 'edge'
    }
    const [lx, ly, lw, lh] = [frac('c:x'), frac('c:y'), frac('c:w'), frac('c:h')]
    if (
      edgeMode('c:xMode') &&
      edgeMode('c:yMode') &&
      [lx, ly, lw, lh].every(Number.isFinite) &&
      lw > 0 &&
      lh > 0
    ) {
      model.plotLayout = { x: lx, y: ly, w: lw, h: lh }
    }
  }

  const paSpPr = plotArea['c:spPr']
  const paFill =
    resolveFill?.(paSpPr) ??
    (() => {
      const c = resolveColorNode(paSpPr?.['a:solidFill'], theme)
      return c ? ({ type: 'solid', color: c } as Fill) : undefined
    })()
  if (paFill && paFill.type !== 'none') model.plotFill = paFill
  const paLn = paSpPr?.['a:ln']
  const paBorderColor = paLn && !paLn['a:noFill'] && resolveColorNode(paLn['a:solidFill'], theme)
  if (paBorderColor) {
    const w = parseInt(paLn['@_w'], 10)
    model.plotBorder = { color: paBorderColor, widthEmu: Number.isFinite(w) && w > 0 ? w : 9525 }
  }

  const bgFill = resolveFill?.(doc['c:chartSpace']?.['c:spPr'])
  if (bgFill && bgFill.type !== 'none') model.bgFill = bgFill

  const spLn = doc['c:chartSpace']?.['c:spPr']?.['a:ln']
  const borderColor = spLn && !spLn['a:noFill'] && resolveColorNode(spLn['a:solidFill'], theme)
  if (borderColor) {
    const w = parseInt(spLn['@_w'], 10)
    model.border = { color: borderColor, widthEmu: Number.isFinite(w) && w > 0 ? w : 9525 }
  }

  if (theme) {
    const accents = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6']
      .map((k) => theme.colors?.[k])
      .filter((c): c is string => !!c)
    if (accents.length === 6) model.themePalette = accents
  }

  const styleVal = parseInt(doc['c:chartSpace']?.['c:style']?.['@_val'], 10)
  const styleCol = Number.isFinite(styleVal) ? (styleVal - 1) % 8 : -1
  if (styleCol >= 2 && model.themePalette && series.length && series.every((s) => !s.color)) {
    const base = model.themePalette[styleCol - 2]
    if (base) {
      const anchors = [0.77, 0.93, 1.44, 1.92]
      const lumAt = (p: number): number => {
        const x = p * (anchors.length - 1)
        const i = Math.min(Math.floor(x), anchors.length - 2)
        return anchors[i]! + (anchors[i + 1]! - anchors[i]!) * (x - i)
      }
      series.forEach((s, i) => {
        s.color = scaleLuminance(base, series.length === 1 ? 1 : lumAt(i / (series.length - 1)))
      })
    }
  }

  const txP = doc['c:chartSpace']?.['c:txPr']?.['a:p']
  const txDefRPr = (Array.isArray(txP) ? txP[0] : txP)?.['a:pPr']?.['a:defRPr']
  const defSz = parseInt(txDefRPr?.['@_sz'], 10)
  if (Number.isFinite(defSz) && defSz > 0) model.defaultTextPt = defSz / 100
  const defColor = resolveColorNode(txDefRPr?.['a:solidFill'], theme)
  if (defColor) model.defaultTextColor = defColor

  if (styleVal >= 41 && styleVal <= 48) {
    const csSpPr = doc['c:chartSpace']?.['c:spPr']
    const explicitFill =
      csSpPr &&
      ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill'].some((k) => k in csSpPr)
    const dk1 = theme?.colors?.dk1 ?? '#000000'
    if (!explicitFill) model.bgFill = { type: 'solid', color: dk1 }

    if (!paFill && !paSpPr?.['a:noFill']) {
      const mods = { 'a:lumMod': { '@_val': '75000' }, 'a:lumOff': { '@_val': '25000' } }
      model.plotFill = { type: 'solid', color: applyColorMods(dk1, mods) }
    }
    if (!model.defaultTextColor) model.defaultTextColor = theme?.colors?.lt1 ?? '#FFFFFF'
  }

  const chartTitle =
    collectText(chart['c:title']?.['c:tx']?.['c:rich'], '\n') ||
    readStrPoints(chart['c:title']?.['c:tx'])[0]
  if (chart['c:title']?.['c:overlay']?.['@_val'] === '1') model.titleOverlay = true
  if (chartTitle) model.title = chartTitle

  else if (
    chart['c:title'] &&
    !chart['c:title']?.['c:tx'] &&
    chart['c:autoTitleDeleted']?.['@_val'] !== '1'
  ) {
    model.title = (series.length === 1 && series[0]!.name) || 'Chart Title'
  }
  if (model.title) {
    const titP = chart['c:title']?.['c:txPr']?.['a:p']
    const titleSz = parseInt(
      (Array.isArray(titP) ? titP[0] : titP)?.['a:pPr']?.['a:defRPr']?.['@_sz'],
      10,
    )
    if (Number.isFinite(titleSz) && titleSz > 0) model.titlePt = titleSz / 100

    const rich = chart['c:title']?.['c:tx']?.['c:rich']
    const p0 = Array.isArray(rich?.['a:p']) ? rich['a:p'][0] : rich?.['a:p']
    const r0 = Array.isArray(p0?.['a:r']) ? p0['a:r'][0] : p0?.['a:r']
    const titleRPr = r0?.['a:rPr'] ?? p0?.['a:pPr']?.['a:defRPr']
    if (!model.titlePt) {
      const runSz = parseInt(titleRPr?.['@_sz'] ?? p0?.['a:pPr']?.['a:defRPr']?.['@_sz'], 10)
      if (Number.isFinite(runSz) && runSz > 0) model.titlePt = runSz / 100
    }

    const styleLayers = [
      r0?.['a:rPr'],
      p0?.['a:pPr']?.['a:defRPr'],
      (Array.isArray(titP) ? titP[0] : titP)?.['a:pPr']?.['a:defRPr'],
    ].filter(Boolean)
    const styleAttr = (k: string) => styleLayers.map((l) => l[k]).find((v) => v != null)
    const b = styleAttr('@_b')
    if (b != null) model.titleBold = b === '1'
    if (styleAttr('@_i') === '1') model.titleItalic = true
    const c = resolveColorNode(styleAttr('a:solidFill'), theme)
    if (c) model.titleColor = c
    if (styleAttr('@_cap') === 'all') model.titleCaps = true
    const spc = letterSpacingPt(styleAttr('@_spc'))
    if (spc) model.titleSpcPt = spc
  }

  const dLblsInfo = (
    owner: any,
  ): {
    on: boolean
    pct: boolean
    valPct?: boolean
    ser?: boolean
    cat?: boolean
    val?: boolean
    fmt?: string
    sizePt?: number
    bold?: boolean
    rotDeg?: number
    caps?: boolean
    spcPt?: number
  } => {
    const d = owner?.['c:dLbls']
    if (!d || typeof d !== 'object' || d['c:delete']?.['@_val'] === '1')
      return { on: false, pct: false }
    const showVal = d['c:showVal']?.['@_val'] === '1'
    const showPct = d['c:showPercent']?.['@_val'] === '1'
    const showSer = d['c:showSerName']?.['@_val'] === '1'
    const showCat = d['c:showCatName']?.['@_val'] === '1'
    const fmt = d['c:numFmt']?.['@_formatCode']
    const dP = d['c:txPr']?.['a:p']
    const dRPr = (Array.isArray(dP) ? dP[0] : dP)?.['a:pPr']?.['a:defRPr']
    const dSz = parseInt(dRPr?.['@_sz'], 10)
    const dRot = parseInt(d['c:txPr']?.['a:bodyPr']?.['@_rot'], 10)
    const dSpc = letterSpacingPt(dRPr?.['@_spc'])
    return {
      on: showVal || showPct || showSer || showCat,
      pct: showPct && !showVal,
      valPct: showPct && showVal,
      ser: showSer,
      cat: showCat,
      val: showVal || showPct,
      ...(typeof fmt === 'string' && fmt && fmt !== 'General' ? { fmt } : {}),
      ...(Number.isFinite(dSz) && dSz > 0 ? { sizePt: dSz / 100 } : {}),
      ...(dRPr?.['@_b'] === '1' ? { bold: true } : {}),
      ...(Number.isFinite(dRot) && dRot !== 0 && Math.abs(dRot) <= 5400000
        ? { rotDeg: dRot / 60000 }
        : {}),
      ...(dRPr?.['@_cap'] === 'all' ? { caps: true } : {}),
      ...(dSpc ? { spcPt: dSpc } : {}),
    }
  }

  const dLblOwners: any[] = (cartesian.length > 1 ? cartesian.map((c) => c.plot) : [plot]).flatMap(
    (p) => [
      ...((Array.isArray(p['c:ser']) ? p['c:ser'] : p['c:ser'] ? [p['c:ser']] : []) as any[]),
      p,
    ],
  )
  const dLblResults = dLblOwners.map(dLblsInfo)
  const latinOf = (txPr: any): string | undefined => {
    const p = txPr?.['a:p']
    const p0 = Array.isArray(p) ? p[0] : p
    const r = p0?.['a:r']
    const rPr = (Array.isArray(r) ? r[0] : r)?.['a:rPr']
    const face =
      rPr?.['a:latin']?.['@_typeface'] ?? p0?.['a:pPr']?.['a:defRPr']?.['a:latin']?.['@_typeface']
    return typeof face === 'string' && face ? resolveFontRef(face, theme) : undefined
  }
  const axisNodes = ['c:catAx', 'c:valAx', 'c:dateAx', 'c:serAx'].flatMap((k) => {
    const raw = plotArea[k]
    return Array.isArray(raw) ? raw : raw ? [raw] : []
  })

  const fontFamily =
    latinOf(doc['c:chartSpace']?.['c:txPr']) ??
    axisNodes.map((a) => latinOf(a?.['c:txPr'])).find(Boolean) ??
    latinOf(chart['c:legend']?.['c:txPr']) ??
    dLblOwners.map((o) => latinOf(o?.['c:dLbls']?.['c:txPr'])).find(Boolean) ??
    latinOf(chart['c:title']?.['c:tx']?.['c:rich']) ??
    latinOf(chart['c:title']?.['c:txPr'])
  if (fontFamily) model.fontFamily = fontFamily
  const found = dLblResults.find((r) => r.on)
  if (found) {
    model.dataLabels = true
    if (found.pct) model.dataLabelsPct = true
    if (found.valPct) model.dataLabelsValPct = true
    if (found.ser) model.dataLabelSerName = true
    if (found.cat) model.dataLabelCatName = true
    if (found.on && !found.val) model.dataLabelNoValue = true
    const fmt = found.fmt ?? dLblResults.find((r) => r.fmt)?.fmt
    if (fmt) model.dataLabelFmt = fmt
    const sizePt = found.sizePt ?? dLblResults.find((r) => r.sizePt)?.sizePt
    if (sizePt) model.dataLabelPt = sizePt
    if (found.bold ?? dLblResults.some((r) => r.bold)) model.dataLabelBold = true
    const rotDeg = found.rotDeg ?? dLblResults.find((r) => r.rotDeg)?.rotDeg
    if (rotDeg) model.dataLabelRotDeg = rotDeg
    if (found.caps ?? dLblResults.some((r) => r.caps)) model.dataLabelCaps = true
    const spcPt = found.spcPt ?? dLblResults.find((r) => r.spcPt)?.spcPt
    if (spcPt) model.dataLabelSpcPt = spcPt
  }

  if (kind === 'scatter' && valAxes.length >= 2) {
    const xAxNode = valAxes.find((a) => a?.['c:axPos']?.['@_val'] === 'b') ?? valAxes[0]
    const yAxNode = valAxes.find((a) => a !== xAxNode) ?? valAxes[1]
    const xAx = parseAxis(xAxNode, theme)
    if (xAx) model.catAxis = xAx
    const yAx = parseAxis(yAxNode, theme)
    if (yAx) model.valAxis = yAx
  } else {

    const valAxNode = valAxes.find((a) => a?.['c:axPos']?.['@_val'] === 'l') ?? valAxes[0]
    const valAx = parseAxis(valAxNode, theme)
    if (valAx) model.valAxis = valAx

    if (secValAxNode) {
      const valAx2 = parseAxis(secValAxNode, theme)
      if (valAx2) model.valAxis2 = valAx2
    }

    const toArr = (raw: any): any[] => (Array.isArray(raw) ? raw : raw ? [raw] : [])
    const catCands = [
      ...toArr(plotArea['c:catAx']).map((n) => ({ n, date: false })),
      ...toArr(plotArea['c:dateAx']).map((n) => ({ n, date: true })),
    ]
    const pick = catCands.find((c) => c.n?.['c:delete']?.['@_val'] !== '1') ?? catCands[0]
    const catAx = parseAxis(pick?.n, theme)
    if (catAx || pick?.date)
      model.catAxis = { ...(catAx ?? {}), ...(pick?.date ? { isDate: true } : {}) }

    if (pick?.date && catSerials && !categoryGroups) sortByDate(model, catSerials)
  }

  if (model.dataLabels && !model.dataLabelFmt && model.valAxis?.numFmt)
    model.dataLabelFmt = model.valAxis.numFmt

  const dTable = plotArea['c:dTable']
  if (dTable !== undefined && model.kind !== 'pie') model.dataTable = parseDataTable(dTable, theme)

  return model
}

function parseDataTable(node: any, theme?: Theme): ChartDataTable {
  const on = (k: string) => node?.[k]?.['@_val'] !== '0'
  const out: ChartDataTable = {
    showKeys: on('c:showKeys'),
    horzBorder: on('c:showHorzBorder'),
    vertBorder: on('c:showVertBorder'),
    outline: on('c:showOutline'),
  }
  const p = node?.['c:txPr']?.['a:p']
  const rPr = (Array.isArray(p) ? p[0] : p)?.['a:pPr']?.['a:defRPr']
  const sz = parseInt(rPr?.['@_sz'], 10)
  if (Number.isFinite(sz) && sz > 0) out.sizePt = sz / 100
  const tc = resolveColorNode(rPr?.['a:solidFill'], theme)
  if (tc) out.textColor = tc
  const lc = resolveColorNode(node?.['c:spPr']?.['a:ln']?.['a:solidFill'], theme)
  if (lc) out.lineColor = lc
  return out
}

function letterSpacingPt(raw: unknown): number | undefined {
  const v = parseInt(String(raw ?? ''), 10)
  return Number.isFinite(v) && v !== 0 ? v / 100 : undefined
}

function cacheFormatCode(node: any): string | undefined {
  const fmt = (node?.['c:numRef']?.['c:numCache'] ?? node?.['c:numLit'])?.['c:formatCode']
  const str = typeof fmt === 'string' ? fmt : fmt?.['#text'] != null ? String(fmt['#text']) : ''
  return str && str !== 'General' ? str : undefined
}

function readNumPoints(node: any): Array<number | null> {
  const cache = node?.['c:numRef']?.['c:numCache'] ?? node?.['c:numLit']
  if (!cache) return []
  return readPoints(cache).map((v) => {
    if (v == null || v === '') return null
    const n = Number(v)
    return Number.isFinite(n) ? n : null
  })
}

function readStrPoints(node: any, date1904 = false): string[] {
  const strCache = node?.['c:strRef']?.['c:strCache'] ?? node?.['c:strLit']
  if (strCache) return readPoints(strCache).map((v) => v ?? '')
  const lit = node?.['c:v']
  if (lit != null) return [typeof lit === 'string' ? lit : String(lit['#text'] ?? lit)]
  const multi = node?.['c:multiLvlStrRef']?.['c:multiLvlStrCache']
  if (multi) {
    const lvls: any[] = Array.isArray(multi['c:lvl'])
      ? multi['c:lvl']
      : multi['c:lvl']
        ? [multi['c:lvl']]
        : []

    if (lvls.length) return readPoints(lvls[0]).map((v) => v ?? '')
  }
  const numCache = node?.['c:numRef']?.['c:numCache']
  if (numCache) {

    const fmt = numCache['c:formatCode']
    const fmtStr = typeof fmt === 'string' ? fmt : String(fmt?.['#text'] ?? '')
    const isDate = /[ymd]/i.test(fmtStr) && !/[#0?]/.test(fmtStr)
    return readPoints(numCache).map((v) => {
      if (v == null) return ''
      if (!isDate) return v
      const serial = parseFloat(v)
      return Number.isFinite(serial) ? formatDateSerial(serial, fmtStr, date1904) : v
    })
  }
  return []
}

function readDateSerials(node: any): number[] | undefined {
  const numCache = node?.['c:numRef']?.['c:numCache']
  if (!numCache) return undefined
  const fmt = numCache['c:formatCode']
  const fmtStr = typeof fmt === 'string' ? fmt : String(fmt?.['#text'] ?? '')
  if (!/[ymd]/i.test(fmtStr) || /[#0?]/.test(fmtStr)) return undefined
  const serials = readPoints(numCache).map((v) => (v == null ? NaN : parseFloat(v)))
  return serials.every((v) => Number.isFinite(v)) ? serials : undefined
}

function sortByDate(model: ChartModel, serials: number[]): void {
  const n = model.categories.length
  if (serials.length !== n) return
  const order = serials.map((_, i) => i).sort((a, b) => serials[a]! - serials[b]!)
  if (order.every((i, k) => i === k)) return

  const permute = <T>(arr: T[]): T[] => [...order.map((i) => arr[i] as T), ...arr.slice(n)]
  const pick = <T>(arr: T[] | undefined): T[] | undefined => {
    if (!arr) return arr
    const out = permute(arr)
    let end = out.length
    while (end > 0 && out[end - 1] === undefined) end--
    return end ? out.slice(0, end) : undefined
  }
  model.categories = order.map((i) => model.categories[i]!)
  const newIdx = new Map(order.map((i, k) => [i, k]))
  for (const s of model.series) {
    s.values = permute(s.values).map((v) => v ?? null)
    if (s.pointLabels) s.pointLabels = permute(s.pointLabels)
    s.pointColors = pick(s.pointColors)
    s.pointFills = pick(s.pointFills)
    s.pointNoFill = pick(s.pointNoFill)
    s.pointLines = pick(s.pointLines)
    s.pointExplosionPct = pick(s.pointExplosionPct)
    if (s.dLblOverrides)
      s.dLblOverrides = s.dLblOverrides.map((d) => ({ ...d, idx: newIdx.get(d.idx) ?? d.idx }))
  }
}

function formatDateSerial(serial: number, fmt: string, date1904: boolean): string {
  const ms = (serial - (date1904 ? 24107 : 25569)) * 86400000
  const d = new Date(ms)
  const yyyy = d.getUTCFullYear()
  const mNum = d.getUTCMonth() + 1
  const dayNum = d.getUTCDate()
  const MONTHS = [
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
  return fmt
    .replace(/\\/g, '')
    .replace(/yyyy/gi, String(yyyy))
    .replace(/yy/gi, String(yyyy % 100).padStart(2, '0'))
    .replace(/mmm/gi, MONTHS[d.getUTCMonth()]!)
    .replace(/mm/gi, String(mNum).padStart(2, '0'))
    .replace(/(?<![a-z])m(?![a-z])/gi, String(mNum))
    .replace(/dd/gi, String(dayNum).padStart(2, '0'))
    .replace(/(?<![a-z])d(?![a-z])/gi, String(dayNum))
}

const MAX_CHART_POINTS = 1_048_576

const MAX_TAIL_PADDING = MAX_CHART_POINTS
let tailPaddingLeft = MAX_TAIL_PADDING

const MAX_CHART_SERIES = 256

function readPoints(cache: any): Array<string | null> {
  const ptsRaw = cache?.['c:pt']
  const pts: any[] = Array.isArray(ptsRaw) ? ptsRaw : ptsRaw ? [ptsRaw] : []
  const count = cache?.['c:ptCount']?.['@_val']

  const declaredRaw = count != null ? parseInt(count, 10) : pts.length
  const declared = Number.isFinite(declaredRaw) ? Math.max(0, declaredRaw) : pts.length
  const maxIdx = pts.reduce(
    (m: number, pt: any) => Math.max(m, parseInt(pt?.['@_idx'], 10) || 0),
    -1,
  )
  const n = Math.min(Math.max(declared, maxIdx + 1), maxIdx + 1 + tailPaddingLeft, MAX_CHART_POINTS)
  tailPaddingLeft -= Math.max(0, n - (maxIdx + 1))
  const out: Array<string | null> = new Array(n).fill(null)
  for (const pt of pts) {
    const idx = parseInt(pt['@_idx'], 10) || 0

    if (idx < 0 || idx >= n) continue
    const v = pt['c:v']
    out[idx] = typeof v === 'string' ? v : v != null ? String(v['#text'] ?? v) : null
  }
  return out
}

function serColor(ser: any, theme: Theme | undefined, preferLine: boolean): string | undefined {
  const spPr = ser['c:spPr']
  if (!spPr) return undefined
  const lnColor = resolveColorNode(spPr['a:ln']?.['a:solidFill'], theme)
  const fillColor = resolveColorNode(spPr['a:solidFill'], theme)
  return preferLine ? (lnColor ?? fillColor) : (fillColor ?? lnColor)
}

function labelBox(spPr: any, theme?: Theme): { fill?: string | null; border?: string | null } {
  if (!spPr || typeof spPr !== 'object') return {}
  const out: { fill?: string | null; border?: string | null } = {}

  if ('a:noFill' in spPr) out.fill = null
  else {
    const fill = resolveColorNode(spPr['a:solidFill'], theme)
    if (fill) out.fill = fill
  }
  const ln = spPr['a:ln']
  if (ln && typeof ln === 'object') {
    if ('a:noFill' in ln) out.border = null
    else {
      const border = resolveColorNode(ln['a:solidFill'], theme)
      if (border) out.border = border
    }
  }
  return out
}

function parseAxis(ax: any, theme?: Theme): ChartAxisStyle | undefined {
  if (!ax || typeof ax !== 'object') return undefined
  const out: ChartAxisStyle = {}
  if (ax['c:delete']?.['@_val'] === '1') out.hidden = true
  const scaling = ax['c:scaling']

  const min = Number(scaling?.['c:min']?.['@_val'])
  if (scaling?.['c:min']?.['@_val'] != null && Number.isFinite(min)) out.min = min
  const max = Number(scaling?.['c:max']?.['@_val'])
  if (scaling?.['c:max']?.['@_val'] != null && Number.isFinite(max)) out.max = max
  if (scaling?.['c:orientation']?.['@_val'] === 'maxMin') out.reversed = true
  const logBase = Number(scaling?.['c:logBase']?.['@_val'])
  if (Number.isFinite(logBase) && logBase >= 2 && logBase <= 1000) out.logBase = logBase
  const crosses = ax['c:crosses']?.['@_val']
  if (crosses === 'autoZero' || crosses === 'min' || crosses === 'max') out.crosses = crosses
  const tickLblPos = ax['c:tickLblPos']?.['@_val']
  if (tickLblPos === 'none') out.tickLblHidden = true
  else if (tickLblPos === 'low' || tickLblPos === 'high') out.tickLblPos = tickLblPos
  const defRPr =
    ax['c:txPr']?.['a:p']?.[0]?.['a:pPr']?.['a:defRPr'] ??
    ax['c:txPr']?.['a:p']?.['a:pPr']?.['a:defRPr']
  if (defRPr) {
    const c = resolveColorNode(defRPr['a:solidFill'], theme)
    if (c) out.labelColor = c

    const axSz = parseInt(defRPr['@_sz'], 10)
    if (Number.isFinite(axSz) && axSz > 0) out.labelSizePt = axSz / 100
    if (defRPr['@_b'] === '1') out.labelBold = true
    if (defRPr['@_cap'] === 'all') out.labelCaps = true
    const spc = letterSpacingPt(defRPr['@_spc'])
    if (spc) out.labelSpcPt = spc

    if (defRPr['@_baseline'] === '-2147483648') out.tickLblGarbage = true
  }

  const rot = parseInt(ax['c:txPr']?.['a:bodyPr']?.['@_rot'], 10)
  if (Number.isFinite(rot) && rot !== 0 && Math.abs(rot) <= 5400000) out.labelRotDeg = rot / 60000
  const numFmt = ax['c:numFmt']?.['@_formatCode']
  if (typeof numFmt === 'string' && numFmt && numFmt !== 'General') out.numFmt = numFmt
  const lineColor = resolveColorNode(ax['c:spPr']?.['a:ln']?.['a:solidFill'], theme)
  if (lineColor) out.lineColor = lineColor
  const axLn = ax['c:spPr']?.['a:ln']
  if (axLn && typeof axLn === 'object' && 'a:noFill' in axLn) out.lineHidden = true

  const grid = ax['c:majorGridlines']
  if (grid !== undefined) {
    const ln = typeof grid === 'object' ? grid['c:spPr']?.['a:ln'] : undefined
    const gc = resolveColorNode(ln?.['a:solidFill'], theme)
    out.gridColor = gc ?? '#E6E6E6'
    if (!gc) out.gridColorAuto = true
    const dash = ln?.['a:prstDash']?.['@_val']
    if (dash && dash !== 'solid') {
      out.gridDash = true
      out.gridDashVal = String(dash)
    }
    const w = parseInt(ln?.['@_w'], 10)
    if (Number.isFinite(w) && w > 0) out.gridWidthEmu = w
  }
  const minor = ax['c:minorGridlines']
  if (minor !== undefined) {
    const ln = typeof minor === 'object' ? minor['c:spPr']?.['a:ln'] : undefined
    const gc = resolveColorNode(ln?.['a:solidFill'], theme)
    if (gc) {
      out.minorGridColor = gc
      const w = parseInt(ln?.['@_w'], 10)
      if (Number.isFinite(w) && w > 0) out.minorGridWidthEmu = w
    } else {
      out.minorGridAuto = true
    }
  }
  const majorUnit = Number(ax['c:majorUnit']?.['@_val'])
  if (Number.isFinite(majorUnit) && majorUnit > 0) out.majorUnit = majorUnit
  const minorUnit = Number(ax['c:minorUnit']?.['@_val'])
  if (Number.isFinite(minorUnit) && minorUnit > 0) out.minorUnit = minorUnit
  const lblSkip = parseInt(ax['c:tickLblSkip']?.['@_val'], 10)
  if (Number.isFinite(lblSkip) && lblSkip > 1) out.tickLblSkip = lblSkip
  const markSkip = parseInt(ax['c:tickMarkSkip']?.['@_val'], 10)
  if (Number.isFinite(markSkip) && markSkip > 1) out.tickMarkSkip = markSkip

  const titleNode = ax['c:title']
  const title =
    collectText(titleNode?.['c:tx']?.['c:rich']) ??
    readStrPoints(titleNode?.['c:tx'])[0] ??
    (titleNode && !titleNode['c:tx'] ? 'Axis Title' : undefined)
  if (title) {
    out.title = title
    if (titleNode?.['c:overlay']?.['@_val'] === '1') out.titleOverlay = true
    const tp0raw = titleNode?.['c:tx']?.['c:rich']?.['a:p']
    const tp0 = Array.isArray(tp0raw) ? tp0raw[0] : tp0raw
    const tr0 = Array.isArray(tp0?.['a:r']) ? tp0['a:r'][0] : tp0?.['a:r']
    const txp = titleNode?.['c:txPr']?.['a:p']
    const rPr =
      tr0?.['a:rPr'] ??
      tp0?.['a:pPr']?.['a:defRPr'] ??
      (Array.isArray(txp) ? txp[0] : txp)?.['a:pPr']?.['a:defRPr']
    if (rPr) {
      const sz = parseInt(rPr['@_sz'], 10)
      if (Number.isFinite(sz) && sz > 0) out.titleSizePt = sz / 100
      if (rPr['@_b'] === '1') out.titleBold = true
      if (rPr['@_i'] === '1') out.titleItalic = true
      const c = resolveColorNode(rPr['a:solidFill'], theme)
      if (c) out.titleColor = c
    }
  }
  return Object.keys(out).length ? out : undefined
}

function collectText(rich: any, paraSep = ''): string | undefined {
  if (!rich) return undefined
  const paras: any[] = Array.isArray(rich['a:p']) ? rich['a:p'] : rich['a:p'] ? [rich['a:p']] : []
  const paraTexts: string[] = []
  for (const p of paras) {
    const runs: any[] = Array.isArray(p['a:r']) ? p['a:r'] : p['a:r'] ? [p['a:r']] : []
    const parts: string[] = []
    for (const r of runs) {
      const t = r['a:t']
      parts.push(typeof t === 'string' ? t : String(t?.['#text'] ?? ''))
    }
    paraTexts.push(parts.join(''))
  }
  const s = paraTexts.join(paraSep)
  return s.trim() ? s : undefined
}
