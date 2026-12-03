import type { ChartModel, Fill } from '@neuprose/pptx-engine'
import type { ChartRenderNode } from './render-tree'
import type { PlacedBox } from './coords'
import { emuToPx, ptToPx, type Viewport } from './coords'
import type { FontMetricsProvider, RunStyle } from './metrics'
import { resolveFill, type MediaResolver } from './fill'

const PALETTE = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47']

function arrayMax(values: readonly number[], initial = -Infinity): number {
  let result = initial
  for (const value of values) result = Math.max(result, value)
  return result
}

function arrayMin(values: readonly number[], initial = Infinity): number {
  let result = initial
  for (const value of values) result = Math.min(result, value)
  return result
}

const LABEL_FONT = 'Calibri'

function gridDefaults(model: ChartModel): { major: string; minor?: string } {
  return model.hasStylePart ? { major: '#E6E6E6' } : { major: '#868686', minor: '#B7B7B7' }
}

function majorGridColor(
  ax: { gridColor?: string; gridColorAuto?: boolean } | undefined,
  model: ChartModel,
): string | undefined {
  if (!ax?.gridColor) return undefined
  return ax.gridColorAuto ? gridDefaults(model).major : ax.gridColor
}

function minorGridColor(
  ax: { minorGridColor?: string; minorGridAuto?: boolean } | undefined,
  model: ChartModel,
): string | undefined {
  return ax?.minorGridColor ?? (ax?.minorGridAuto ? gridDefaults(model).minor : undefined)
}

function chartPalette(model: ChartModel): string[] {
  return model.themePalette?.length ? model.themePalette : PALETTE
}

function chartTextPt(model: ChartModel): number {
  return model.defaultTextPt ?? 10
}

function chartFont(model: ChartModel): string {
  return model.fontFamily ?? LABEL_FONT
}

function chartLabelDefault(model: ChartModel): string {
  return model.defaultTextColor ?? (model.hasStylePart ? '#666666' : '#000000')
}

function defaultLineWidthPx(model: ChartModel, scale: number): number {
  return Math.max(1.5, ptToPx(model.hasStylePart ? 1.5 : 2.25, scale))
}

function shade(color: string, f: number): string {
  const m = /^#([0-9a-f]{6})$/i.exec(color)
  if (!m) return color
  const ch = (i: number) =>
    Math.min(255, Math.round(parseInt(m[1]!.slice(i, i + 2), 16) * f))
      .toString(16)
      .padStart(2, '0')
  return `#${ch(0)}${ch(2)}${ch(4)}`
}

function barFaces(
  x: number,
  y: number,
  w: number,
  h: number,
  d: number,
  color: string,
): Array<{ d: string; fill: string }> {
  const top = `M ${x} ${y} L ${x + w} ${y} L ${x + w + d} ${y - d} L ${x + d} ${y - d} Z`
  const side = `M ${x + w} ${y} L ${x + w + d} ${y - d} L ${x + w + d} ${y + h - d} L ${x + w} ${y + h} Z`
  return [
    { d: top, fill: shade(color, 1.18) },
    { d: side, fill: shade(color, 0.78) },
  ]
}

function dashArray(val: string | undefined, widthPx: number): number[] {
  const u = Math.max(widthPx, 1)
  switch (val) {
    case 'dot':
      return [u, 3 * u]
    case 'sysDot':
      return [u, u]
    case 'sysDash':
      return [3 * u, u]
    case 'lgDash':
      return [8 * u, 3 * u]
    case 'dashDot':
      return [4 * u, 3 * u, u, 3 * u]
    case 'lgDashDot':
      return [8 * u, 3 * u, u, 3 * u]
    case 'lgDashDotDot':
      return [8 * u, 3 * u, u, 3 * u, u, 3 * u]
    case 'sysDashDot':
      return [3 * u, u, u, u]
    case 'sysDashDotDot':
      return [3 * u, u, u, u, u, u]
    default:
      return [4 * u, 3 * u]
  }
}

export function buildChartNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media?: MediaResolver,
): ChartRenderNode | null {
  const node = buildChartNodeTitled(id, sourceId, model, box, vp, metrics, media)
  if (node && model.fontFamily) for (const l of node.labels) l.fontFamily ??= model.fontFamily
  return node
}

function buildChartNodeTitled(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media?: MediaResolver,
): ChartRenderNode | null {
  if (!model.title) {
    const node = buildChartNodeInner(id, sourceId, model, box, vp, metrics, media)
    if (node) extrudeBars(node, model)
    return node
  }

  const titleSizePx = ptToPx(model.titlePt ?? 18, vp.scale)
  const titleBold = model.titleBold ?? true
  const titleSpcPx = model.titleSpcPt ? ptToPx(model.titleSpcPt, vp.scale) : 0
  const measureTitle = (t: string) =>
    metrics.measure(t, {
      fontFamily: chartFont(model),
      fontSizePx: titleSizePx,
      bold: titleBold,
      italic: !!model.titleItalic,
    }) +
    titleSpcPx * t.length

  const titleLines = applyCaps(model.title, model.titleCaps)
    .split('\n')
    .flatMap((para) => wrapToWidth(para.trim(), Math.max(box.w * 0.8, 40), measureTitle))
  const titleH = titleSizePx * (0.5 + 1.17 * titleLines.length) - 1

  const manual =
    (!!model.plotLayout &&
      (model.kind === 'line' ||
        model.kind === 'area' ||
        model.kind === 'bar' ||
        model.kind === 'pie')) ||

    !!model.titleOverlay

  const node = buildChartNodeInner(
    id,
    sourceId,
    model,
    manual ? box : { ...box, h: Math.max(box.h - titleH, 10) },
    vp,
    metrics,
    media,
    manual && !model.titleOverlay ? titleH : 0,
  )
  if (!node) return null
  if (!manual) shiftChartNode(node, titleH)
  extrudeBars(node, model)
  node.box = box
  titleLines.forEach((line, i) => {
    node.labels.push({
      text: line,
      x: Math.max((box.w - measureTitle(line)) / 2, 4),
      y: titleSizePx * 0.55 + i * titleSizePx * 1.17,
      fontSizePx: titleSizePx,
      color:
        model.titleColor ?? model.defaultTextColor ?? (model.hasStylePart ? '#333333' : '#000000'),
      bold: titleBold,
      ...(model.titleItalic ? { italic: true } : {}),
      ...(titleSpcPx ? { letterSpacingPx: titleSpcPx } : {}),
    })
  })
  return node
}

const ROT_BAND_MAX_FRAC = 0.4

const DT_HEADER_PITCH_EM = 1.6
const DT_HEADER_PAD_EM = 1.05
const DT_KEY_EM = 1.7

const DT_ROW_EM = 2

const DT_HBAR_ROW_EM = 1.375
const DT_HBAR_HEADER_EM = 1.44

export function rotatedLabelOrigin(
  cx: number,
  y: number,
  w: number,
  size: number,
  inside: boolean,
): { x: number; y: number } {
  return { x: cx - size * 0.55, y: inside ? y + size * 0.55 + w / 2 : y + size }
}

export function truncateToWidth(
  text: string,
  maxW: number,
  measure: (t: string) => number,
): string {
  if (!(maxW < Infinity) || measure(text) <= maxW) return text
  const chars = Array.from(text)
  let lo = 0
  let hi = chars.length - 1
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2)
    if (measure(chars.slice(0, mid).join('') + '\u2026') <= maxW) lo = mid
    else hi = mid - 1
  }
  return chars.slice(0, lo).join('').trimEnd() + '\u2026'
}

export function applyCaps(text: string, caps: boolean | undefined): string {
  return caps ? text.toUpperCase() : text
}

const CJK_CHAR_RE =
  /[\u3000-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\uff00-\uffef\uac00-\ud7af]/g
const CJK_RE = new RegExp(CJK_CHAR_RE.source)
const KINSOKU_NO_START =
  '\u3001\u3002\uff0c\uff0e\uff09\u300d\u300f\u3011\u3015\u3009\u300b\uff5d\uff3d\u30fc\u3041\u3043\u3045\u3047\u3049\u3063\u3083\u3085\u3087\u308e\u30a1\u30a3\u30a5\u30a7\u30a9\u30c3\u30e3\u30e5\u30e7\u30ee\u30f5\u30f6\u30fb\u3005\uff1f\uff01\uff1a\uff1b'
const KINSOKU_NO_END = '\uff08\u300c\u300e\u3010\u3014\u3008\u300a\uff5b\uff3b'

function wrapToWidth(text: string, maxW: number, measure: (t: string) => number): string[] {
  if (measure(text) <= maxW) return [text]
  const words = text.split(/\s+/).filter(Boolean)
  const lines: string[] = []
  let cur = ''
  const flush = () => {
    if (cur) lines.push(cur)
    cur = ''
  }
  for (const w of words) {
    const cand = cur ? `${cur} ${w}` : w
    if (cur && measure(cand) > maxW) {
      flush()
      cur = w
    } else {
      cur = cand
    }
    if (measure(cur) > maxW && CJK_RE.test(cur)) {

      const units = cur.match(/[\u30a0-\u30ff]+|[\s\S]/gu) ?? []
      cur = ''
      const place = (u: string): void => {
        if (cur && measure(cur + u) > maxW) {

          const canBreakAt = (i: number) =>
            !KINSOKU_NO_START.includes(i < cur.length ? cur[i]! : u[0]!) &&
            !KINSOKU_NO_END.includes(cur[i - 1]!)
          let k = cur.length
          while (k > 1 && !canBreakAt(k)) k--
          const carry = cur.slice(k)
          cur = cur.slice(0, k)
          flush()
          cur = carry
        }
        if (u.length > 1 && measure(cur + u) > maxW) Array.from(u).forEach(place)
        else cur += u
      }
      units.forEach(place)
    }
  }
  flush()
  return lines
}

function extrudeBars(node: ChartRenderNode, model: ChartModel): void {
  if (!model.pseudo3D || !node.bars.length) return
  const faces: NonNullable<ChartRenderNode['paths']> = []
  for (const b of node.bars) {
    const d = Math.min(Math.max(Math.min(b.w, b.h) * 0.35, 3), 14)
    faces.push(...barFaces(b.x, b.y, b.w, b.h, d, b.color))
  }
  node.paths = [...faces, ...(node.paths ?? [])]
}

function shiftChartNode(node: ChartRenderNode, dy: number): void {
  for (const g of node.gridLines) {
    g.y1 += dy
    g.y2 += dy
  }
  for (const a of node.axisLines) {
    a.y1 += dy
    a.y2 += dy
  }
  for (const l of node.labels) l.y += dy
  for (const b of node.bars) b.y += dy
  for (const p of node.polylines)
    for (let i = 1; i < p.points.length; i += 2) p.points[i] = p.points[i]! + dy
  for (const m of node.markers) m.y += dy
  for (const s of node.swatches) s.y += dy
  for (const w of node.wedges ?? []) w.cy += dy
  for (const p of node.paths ?? []) p.dy = (p.dy ?? 0) + dy
  if (node.plotRect) node.plotRect.y += dy
}

function pointFillResolver(vp: Viewport, media?: MediaResolver) {
  return (f: Fill | undefined) => {
    if (!f) return {}
    const rf = resolveFill(f, vp, media)
    return rf.kind === 'none' ? {} : { fill: rf }
  }
}

function buildChartNodeInner(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media?: MediaResolver,

  titleTopPx = 0,
): ChartRenderNode | null {
  if (model.kind === 'pie') return buildPieNode(id, sourceId, model, box, vp, metrics, titleTopPx)
  if (model.kind === 'scatter') return buildScatterNode(id, sourceId, model, box, vp, metrics)
  if (model.kind === 'radar') return buildRadarNode(id, sourceId, model, box, vp, metrics)
  if (model.kind === 'funnel') return buildFunnelNode(id, sourceId, model, box, vp, metrics)
  if (model.kind === 'sunburst') return buildSunburstNode(id, sourceId, model, box, vp, metrics)
  if (model.kind === 'bar' && model.barDir === 'bar') {
    return buildHBarNode(id, sourceId, model, box, vp, metrics, media)
  }

  if (
    model.kind === 'bar' &&
    model.bar3D &&
    ['standard', 'clustered'].includes(model.grouping ?? 'clustered') &&
    model.series.every((s) => !s.plotKind || s.plotKind === 'bar')
  ) {
    const b3 = buildBar3DNode(id, sourceId, model, box, vp, metrics)
    if (b3) return b3
  }
  if (
    model.kind === 'area' &&
    model.area3D &&
    model.series.every((s) => !s.plotKind || s.plotKind === 'area')
  ) {
    const a3 = buildArea3DNode(id, sourceId, model, box, vp, metrics)
    if (a3) return a3
  }
  if (model.kind !== 'line' && model.kind !== 'bar' && model.kind !== 'area') return null

  const grouping =
    model.kind === 'bar' ? (model.grouping ?? 'clustered') : (model.grouping ?? 'standard')
  const stacked = grouping === 'stacked' || grouping === 'percentStacked'

  const serKind = (ser: (typeof model.series)[number]) => ser.plotKind ?? model.kind
  const barSeriesIdx = model.series
    .map((s, i) => i)
    .filter((i) => serKind(model.series[i]!) === 'bar')

  const numVals = (s: (typeof model.series)[number]) =>
    s.values.filter((v): v is number => v != null)
  let secVals = model.series.filter((s) => s.secondaryAxis && serKind(s) !== 'bar').flatMap(numVals)
  let priVals = model.series
    .filter((s) => !(s.secondaryAxis && serKind(s) !== 'bar'))
    .flatMap(numVals)

  if (!priVals.length) {
    priVals = secVals
    secVals = []
  }
  const onSecAxis = (ser: (typeof model.series)[number]) =>
    secVals.length > 0 && !!ser.secondaryAxis && serKind(ser) !== 'bar'

  const node: ChartRenderNode = {
    id,
    type: 'chart',
    box,
    sourceId,
    gridLines: [],
    axisLines: [],
    labels: [],
    bars: [],
    polylines: [],
    markers: [],
    swatches: [],
  }

  const labelSizePx = ptToPx(model.valAxis?.labelSizePt ?? chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)

  const dt = model.dataTable
  const catLabelSizePx = ptToPx(
    dt?.sizePt ?? model.catAxis?.labelSizePt ?? model.valAxis?.labelSizePt ?? chartTextPt(model),
    vp.scale,
  )
  const catLabelColor = dt?.textColor ?? model.catAxis?.labelColor ?? labelColor
  const catLinePitch = catLabelSizePx * (dt ? DT_HEADER_PITCH_EM : 1.2)
  const style = (sizePx: number): RunStyle => ({
    fontFamily: chartFont(model),
    fontSizePx: sizePx,
    bold: false,
    italic: false,
  })
  const measure = (text: string, sizePx: number) => metrics.measure(text, style(sizePx))

  const catSpcPx = model.catAxis?.labelSpcPt ? ptToPx(model.catAxis.labelSpcPt, vp.scale) : 0
  const measureCat = (text: string) => {
    const cjk = text.match(CJK_CHAR_RE)?.length ?? 0
    const rest = cjk ? text.replace(CJK_CHAR_RE, '') : text
    return (
      (rest ? measure(rest, catLabelSizePx) : 0) + cjk * catLabelSizePx + catSpcPx * text.length
    )
  }
  const cats = displayCategories(model).map((c) => applyCaps(c, model.catAxis?.labelCaps))

  const palette = chartPalette(model)
  const seriesColor = (i: number) =>
    model.series[i]?.color ?? palette[(model.series[i]?.paletteIdx ?? i) % palette.length]!
  const pointFill = pointFillResolver(vp, media)

  if (!priVals.length) return null
  const catCount = arrayMax(
    model.series.map((s) => s.values.length),
    Math.max(model.categories.length, 1),
  )

  const isStackSer = (s: (typeof model.series)[number]) => {
    const k = serKind(s)
    return k === 'bar' || k === 'area' || (model.kind === 'line' && k === 'line')
  }
  const catAbsTotals = Array.from({ length: catCount }, (_, i) =>
    model.series.reduce((a, s) => a + (isStackSer(s) ? Math.abs(s.values[i] ?? 0) : 0), 0),
  )
  const valueAt = (si: number, i: number): number | null => {
    const v = model.series[si]?.values[i]
    if (v == null) return null
    if (grouping !== 'percentStacked' || !isStackSer(model.series[si]!)) return v
    const total = catAbsTotals[i] || 1
    return (v / total) * 100
  }

  let dataMax: number
  let dataMin: number
  if (stacked) {
    const stackIdx = model.series.map((s, i) => (isStackSer(s) ? i : -1)).filter((i) => i >= 0)
    const posSums = Array.from({ length: catCount }, (_, i) =>
      stackIdx.reduce((a, si) => a + Math.max(valueAt(si, i) ?? 0, 0), 0),
    )
    const negSums = Array.from({ length: catCount }, (_, i) =>
      stackIdx.reduce((a, si) => a + Math.min(valueAt(si, i) ?? 0, 0), 0),
    )

    const overlayVals = model.series.filter((s) => !isStackSer(s) && !onSecAxis(s)).flatMap(numVals)
    dataMax = arrayMax(overlayVals, arrayMax(posSums, 0))
    dataMin = arrayMin(overlayVals, arrayMin(negSums, 0))
  } else {
    dataMax = arrayMax(priVals, 0)
    dataMin = arrayMin(priVals, 0)
  }

  if (grouping === 'percentStacked') {
    dataMax = 100
    dataMin = dataMin < 0 ? -100 : 0
  }

  const maxIntervals = Math.max(3, Math.min(10, Math.floor(box.h / (labelSizePx * 1.75))))
  const logBase = model.valAxis?.logBase
  const { min, max, ticks } = logBase
    ? logTicks(
        arrayMin(priVals.filter((v) => v > 0)),
        dataMax,
        model.valAxis?.min,
        model.valAxis?.max,
        logBase,
      )
    : ppTicks(
        model.valAxis?.min ?? dataMin,
        model.valAxis?.max ?? dataMax,
        model.valAxis?.min == null && grouping !== 'percentStacked',
        model.valAxis?.max == null && grouping !== 'percentStacked',
        false,
        maxIntervals,
        false,
        model.valAxis?.majorUnit,
      )

  const sec = secVals.length
    ? ppTicks(
        model.valAxis2?.min ?? arrayMin(secVals, 0),
        model.valAxis2?.max ?? arrayMax(secVals, 0),
        model.valAxis2?.min == null,
        model.valAxis2?.max == null,
        false,
        maxIntervals,
        false,
        model.valAxis2?.majorUnit,
      )
    : undefined

  const pad = Math.max(4, box.w * 0.01)
  const legendPos = model.legendPos
  const legendSizePx = ptToPx(
    model.legendPt ?? model.valAxis?.labelSizePt ?? chartTextPt(model),
    vp.scale,
  )
  const legendBold = !!model.legendBold

  const lay0 = model.legendLayout
  const legendLeftBand =
    lay0?.yMode === 'edge' && lay0.y !== undefined && lay0.y > 0.5 !== (legendPos === 'b')
  const legendH =
    (legendPos === 't' || legendPos === 'b') && !model.legendOverlay && !legendLeftBand
      ? legendSizePx * 1.6
      : 0
  const legendItems = model.series.some((s) => s.name) ? model.series.map((s) => s.name ?? '') : []

  const legendColW =
    legendItems.length && (legendPos === 'r' || legendPos === 'l' || legendPos === 'tr')
      ? legendSizePx * 0.5 +
        4 +
        Math.max(
          ...legendItems.map((t) =>
            metrics.measure(t, {
              fontFamily: chartFont(model),
              fontSizePx: legendSizePx,
              bold: legendBold,
              italic: false,
            }),
          ),
          0,
        ) +
        8
      : 0
  const legendW = model.legendOverlay ? 0 : legendColW
  const valHidden = !!model.valAxis?.hidden

  const valLabelsOff =
    valHidden || !!model.valAxis?.tickLblHidden || !!model.valAxis?.tickLblGarbage
  const catLabelsOff =
    !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden || !!model.catAxis?.tickLblGarbage
  const valNoReserve = valHidden || !!model.valAxis?.tickLblHidden
  const catNoReserve = !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden

  const tickLabels = ticks.map((t) =>
    grouping === 'percentStacked'
      ? `${fmtNum(t)}%`
      : model.valAxis?.numFmt
        ? fmtDataLabel(t, model.valAxis.numFmt)
        : logBase
          ? String(t)
          : fmtNum(t),
  )

  const yLabelW = valNoReserve
    ? 0
    : model.valAxis?.tickLblGarbage
      ? measure(fmtDataLabel(0, model.valAxis?.numFmt), labelSizePx) * 1.2
      : arrayMax(
          tickLabels.map((t) => measure(t, labelSizePx)),
          0,
        )

  const titleSizePxOf = (a: { titleSizePt?: number } | undefined, dflt: number) =>
    a?.titleSizePt ? ptToPx(a.titleSizePt, vp.scale) : dflt
  const measureAxisTitle = (
    a: { title?: string; titleBold?: boolean; titleItalic?: boolean } | undefined,
    sizePx: number,
  ) =>
    metrics.measure(a?.title ?? '', {
      fontFamily: chartFont(model),
      fontSizePx: sizePx,
      bold: !!a?.titleBold,
      italic: !!a?.titleItalic,
    })
  const valTitleSizePx = titleSizePxOf(model.valAxis, labelSizePx)

  const axisTitleW =
    model.valAxis?.title && !model.valAxis.titleOverlay
      ? valTitleSizePx * 1.2 + labelSizePx * 0.7
      : 0

  const secLabelSizePx = ptToPx(
    model.valAxis2?.labelSizePt ?? model.valAxis?.labelSizePt ?? chartTextPt(model),
    vp.scale,
  )
  const secTickLabels = sec
    ? sec.ticks.map((t) =>
        model.valAxis2?.numFmt ? fmtDataLabel(t, model.valAxis2.numFmt) : fmtNum(t),
      )
    : []
  const y2LabelW = sec
    ? arrayMax(
        secTickLabels.map((t) => measure(t, secLabelSizePx)),
        0,
      )
    : 0
  const valTitle2SizePx = titleSizePxOf(model.valAxis2, secLabelSizePx)
  const axisTitle2W =
    sec && model.valAxis2?.title && !model.valAxis2.titleOverlay
      ? valTitle2SizePx * 1.2 + secLabelSizePx * 0.7
      : 0

  const valLabelGap = valNoReserve ? 6 : labelSizePx * 0.95

  const valRight =
    !model.pseudo3D && !sec && !!model.catAxis?.reversed !== (model.valAxis?.crosses === 'max')
  const valSideW = axisTitleW + yLabelW + valLabelGap

  const dtSizePx = dt ? ptToPx(dt.sizePt ?? chartTextPt(model), vp.scale) : 0
  const dtRowH = dtSizePx * DT_ROW_EM
  const dtRows = dt ? model.series.length : 0
  const dtKeyW = dt ? dataTableKeyW(model, dt, dtSizePx, measure) : 0
  const plotX = pad + Math.max(valRight ? labelSizePx * 0.7 : valSideW, dtKeyW)

  const plotY =
    (dt ? 0 : pad) + (legendPos === 't' ? legendH + 4 : 0) + (valNoReserve ? 0 : labelSizePx * 0.6)

  const plotR =
    box.w -
    pad -
    (sec ? y2LabelW + axisTitle2W + 10 : valRight ? valSideW : labelSizePx * 0.7) -
    legendW
  const nCats = Math.max(model.categories.length, 1)
  const maxCatW = arrayMax(
    cats.map((c) => measureCat(c)),
    1,
  )

  const lblSkip = model.catAxis?.tickLblSkip ?? 1
  const heuristicSlotW = (Math.max(plotR - plotX, 10) / nCats) * lblSkip
  const catRotDeg = model.catAxis?.labelRotDeg

  const catMaxLines = cats.some((c) => CJK_RE.test(c))
    ? Math.max(3, Math.floor((box.h * 0.35) / (catLabelSizePx * 1.2)))
    : 3
  const catWrapLines = (slotW: number): string[][] | null => {
    if (model.categories.length < 2 || maxCatW <= slotW * 1.05) return null
    const maxLineW = slotW * 0.95
    const wrapped = cats.map((c) => wrapToWidth(c, maxLineW, (t) => measureCat(t)))
    const fits = wrapped.every(
      (ls) => ls.length <= catMaxLines && ls.every((l) => measureCat(l) <= slotW * 1.05),
    )
    return fits && wrapped.some((ls) => ls.length > 1) ? wrapped : null
  }
  const heuristicWrap = catRotDeg == null ? catWrapLines(heuristicSlotW) : null

  const rotFactor = model.catAxis?.isDate ? 1 : 1.3
  const rotateCats =
    (catRotDeg != null && catRotDeg !== 0) ||
    (catRotDeg == null &&
      !heuristicWrap &&
      model.categories.length > 1 &&
      maxCatW > heuristicSlotW * rotFactor)
  const catRotUsed = catRotDeg != null && catRotDeg !== 0 ? catRotDeg : -45
  const rotReserve = Math.abs(Math.sin((catRotUsed * Math.PI) / 180))
  const rotReserveCos = Math.abs(Math.cos((catRotUsed * Math.PI) / 180))

  const rotBandMax = (box.h - (dtRows * dtRowH) / 2) * ROT_BAND_MAX_FRAC
  const catReserve = rotateCats
    ? Math.min(maxCatW * rotReserve + catLabelSizePx * rotReserveCos, rotBandMax) +
      catLabelSizePx * 0.2
    : catLinePitch * (heuristicWrap ? arrayMax(heuristicWrap.map((l) => l.length)) : 1) +

      catLabelSizePx * (dt ? DT_HEADER_PAD_EM : 0.9)

  const catAtZero =
    min < 0 &&
    max > 0 &&
    model.catAxis?.tickLblPos !== 'low' &&
    !catNoReserve &&
    !rotateCats &&
    !dt &&
    !model.categoryGroups &&
    !model.plotLayout &&
    !model.pseudo3D
  const catTitleSizePx = titleSizePxOf(model.catAxis, catLabelSizePx)
  const catTitleH =
    model.catAxis?.title && !model.catAxis.titleOverlay
      ? catTitleSizePx * 1.2 + catLabelSizePx * 0.4
      : 0
  const catGroupH = model.categoryGroups && !catNoReserve ? catLabelSizePx * 1.5 : 0

  const plotB =
    box.h -
    (dt ? 0 : pad) -
    (catNoReserve || catAtZero ? 0 : catReserve) -
    (catAtZero ? labelSizePx * 0.6 : 0) -
    catGroupH -
    catTitleH -
    dtRows * dtRowH -
    (legendPos === 'b' ? legendH : 0)

  const L = dt ? undefined : model.plotLayout

  const manualMinX = valRight || valNoReserve ? 0 : yLabelW + valLabelGap
  const manualX = L ? Math.max(L.x * box.w, manualMinX) : 0
  const plot = L
    ? {
        x: manualX,
        y: L.y * box.h,
        w: Math.max((L.x + L.w) * box.w - manualX, 10),
        h: Math.max(L.h * box.h, 10),
      }
    : {
        x: plotX,
        y: plotY,
        w: Math.max(plotR - plotX, 10),
        h: Math.max(plotB - plotY, 10),
      }

  let depth3d = 0
  if (model.pseudo3D && barSeriesIdx.length && model.kind === 'bar') {

    const barW0 =
      plot.w /
      Math.max(model.categories.length, 1) /
      ((stacked ? 1 : Math.max(barSeriesIdx.length, 1)) + (model.gapWidthPct ?? 150) / 100)
    depth3d = Math.min(barW0 * 0.8, plot.w * 0.06, plot.h * 0.15)

    plot.x += depth3d
    plot.y += depth3d
    plot.w -= depth3d * 3
    plot.h -= depth3d
  }

  const rev = !!model.valAxis?.reversed
  const yOf = (v: number) => {

    const f = logBase
      ? (Math.log(Math.max(v, min)) - Math.log(min)) / (Math.log(max) - Math.log(min) || 1)
      : (v - min) / (max - min || 1)
    return plot.y + plot.h * (rev ? f : 1 - f)
  }

  const rev2 = !!model.valAxis2?.reversed
  const yOf2 = (v: number) => {
    const f = (v - (sec?.min ?? 0)) / ((sec?.max ?? 1) - (sec?.min ?? 0) || 1)
    return plot.y + plot.h * (rev2 ? f : 1 - f)
  }

  if (model.plotFill || model.plotBorder) {
    node.plotRect = {
      x: plot.x + depth3d * 0.5,
      y: plot.y - depth3d,
      w: plot.w,
      h: plot.h,
      ...(model.plotBorder
        ? {
            borderColor: model.plotBorder.color,
            borderWidthPx: Math.max(emuToPx(model.plotBorder.widthEmu, vp.scale), 0.75),
          }
        : {}),
    }
  }
  const gridColor = majorGridColor(model.valAxis, model)
  const gridW = model.valAxis?.gridWidthEmu
    ? Math.max(emuToPx(model.valAxis.gridWidthEmu, vp.scale), 0.75)
    : undefined

  const minorColor = minorGridColor(model.valAxis, model)
  const minorW = model.valAxis?.minorGridWidthEmu
    ? Math.max(emuToPx(model.valAxis.minorGridWidthEmu, vp.scale), 0.75)
    : undefined
  const majorStep = ticks.length > 1 ? Math.abs(ticks[1]! - ticks[0]!) : 1

  const explicitMinor =
    model.valAxis?.minorUnit && (max - min) / model.valAxis.minorUnit <= 200
      ? model.valAxis.minorUnit
      : undefined
  const minorStep = explicitMinor ?? majorStep / 5
  const gxa = plot.x + depth3d * 0.5

  if (minorColor) {
    const onMajor = (v: number) => {
      const r = Math.abs(v - min) % majorStep
      return Math.min(r, majorStep - r) < minorStep * 1e-3
    }
    const minors: number[] = []
    if (logBase) minors.push(...logMinors(min, max, logBase))
    else
      for (let k = 1; min + k * minorStep <= max - minorStep * 1e-6; k++) {
        const v = min + k * minorStep
        if (!onMajor(v)) minors.push(v)
      }
    for (const v of minors) {
      const my = yOf(v) - depth3d
      node.gridLines.push({
        x1: gxa,
        y1: my,
        x2: gxa + plot.w,
        y2: my,
        color: minorColor,
        ...(minorW ? { widthPx: minorW } : {}),
      })
    }
  }

  for (let i = 0; i < ticks.length; i++) {
    const t = ticks[i]!
    const y = yOf(t) - depth3d
    if (gridColor) {
      node.gridLines.push({
        x1: gxa,
        y1: y,
        x2: gxa + plot.w,
        y2: y,
        color: gridColor,
        ...(model.valAxis?.gridDash
          ? { dash: dashArray(model.valAxis?.gridDashVal, gridW ?? 1) }
          : {}),
        ...(gridW ? { widthPx: gridW } : {}),
      })
    }
    if (valLabelsOff) continue
    const text = tickLabels[i]!
    node.labels.push({
      text,
      x: valRight
        ? plot.x + plot.w + valLabelGap
        : plot.x + depth3d * 0.5 - valLabelGap - measure(text, labelSizePx),
      y: y - labelSizePx * 0.55,
      fontSizePx: labelSizePx,
      color: labelColor,
      ...(model.valAxis?.labelBold ? { bold: true } : {}),
    })
  }
  const axisColor = model.valAxis?.lineColor ?? model.catAxis?.lineColor ?? '#888888'
  const axisW = Math.max(1, ptToPx(1, vp.scale))

  const crossY = depth3d ? plot.y + plot.h : yOf(Math.min(Math.max(0, min), max))
  if (!model.catAxis?.lineHidden)
    node.axisLines.push({
      x1: plot.x,
      y1: crossY,
      x2: plot.x + plot.w,
      y2: crossY,
      color: axisColor,
      widthPx: axisW,
    })
  const valAxisX = valRight ? plot.x + plot.w : plot.x + depth3d * 0.5
  if (!valHidden && !model.valAxis?.lineHidden)
    node.axisLines.push({
      x1: valAxisX,
      y1: plot.y - depth3d,
      x2: valAxisX,
      y2: plot.y - depth3d + plot.h,
      color: axisColor,
      widthPx: axisW,
    })

  if (sec) {
    const secLabelColor = model.valAxis2?.labelColor ?? labelColor
    if (!model.valAxis2?.lineHidden)
      node.axisLines.push({
        x1: plot.x + plot.w,
        y1: plot.y,
        x2: plot.x + plot.w,
        y2: plot.y + plot.h,
        color: model.valAxis2?.lineColor ?? axisColor,
        widthPx: axisW,
      })
    sec.ticks.forEach((t, i) => {
      node.labels.push({
        text: secTickLabels[i]!,
        x: plot.x + plot.w + 6,
        y: yOf2(t) - secLabelSizePx * 0.55,
        fontSizePx: secLabelSizePx,
        color: secLabelColor,
      })
    })

    if (model.valAxis2?.title) {
      const a = model.valAxis2
      const sz = valTitle2SizePx
      const tw = measureAxisTitle(a, sz)
      node.labels.push({
        text: a.title!,
        x: box.w - pad,
        y: plot.y + plot.h / 2 - tw / 2,
        fontSizePx: sz,
        color: a.titleColor ?? secLabelColor,
        ...(a.titleBold ? { bold: true } : {}),
        ...(a.titleItalic ? { italic: true } : {}),
        rotationDeg: 90,
      })
    }
  }

  if (model.catAxis?.title) {
    const a = model.catAxis
    const sz = catTitleSizePx
    const tw = measureAxisTitle(a, sz)
    node.labels.push({
      text: a.title!,
      x: plot.x + (plot.w - tw) / 2,

      y: box.h - pad - (legendPos === 'b' ? legendH : 0) - sz * 1.2,
      fontSizePx: sz,
      color: a.titleColor ?? a.labelColor ?? labelColor,
      ...(a.titleBold ? { bold: true } : {}),
      ...(a.titleItalic ? { italic: true } : {}),
    })
  }

  if (model.valAxis?.title) {
    const a = model.valAxis
    const sz = valTitleSizePx
    const tw = measureAxisTitle(a, sz)
    node.labels.push({
      text: a.title!,
      x: valRight ? box.w - pad - legendW - sz * 1.2 : pad,
      y: plot.y + plot.h / 2 + tw / 2,
      fontSizePx: sz,
      color: a.titleColor ?? labelColor,
      ...(a.titleBold ? { bold: true } : {}),
      ...(a.titleItalic ? { italic: true } : {}),
      rotationDeg: -90,
    })
  }

  const n = Math.max(model.categories.length, 1)
  const slotW = plot.w / n

  const catSlot = model.catAxis?.reversed ? (i: number) => n - 1 - i : (i: number) => i

  const catGrid = majorGridColor(model.catAxis, model)
  const catMinor = minorGridColor(model.catAxis, model)
  if (catGrid || catMinor) {
    const catW = model.catAxis?.gridWidthEmu
      ? Math.max(emuToPx(model.catAxis.gridWidthEmu, vp.scale), 0.75)
      : undefined
    const catMinorW = model.catAxis?.minorGridWidthEmu
      ? Math.max(emuToPx(model.catAxis.minorGridWidthEmu, vp.scale), 0.75)
      : undefined
    const gy = plot.y - depth3d

    const markSkip = model.catAxis?.tickMarkSkip ?? 1
    for (let i = 0; i <= n; i += markSkip) {
      const gx = plot.x + depth3d * 0.5 + i * slotW
      if (catGrid && i > 0) {
        node.gridLines.push({
          x1: gx,
          y1: gy,
          x2: gx,
          y2: gy + plot.h,
          color: catGrid,
          ...(model.catAxis?.gridDash
            ? { dash: dashArray(model.catAxis?.gridDashVal, catW ?? 1) }
            : {}),
          ...(catW ? { widthPx: catW } : {}),
        })
      }
      if (catMinor && i < n) {
        node.gridLines.push({
          x1: gx + slotW / 2,
          y1: gy,
          x2: gx + slotW / 2,
          y2: gy + plot.h,
          color: catMinor,
          ...(catMinorW ? { widthPx: catMinorW } : {}),
        })
      }
    }
  }
  const catBold = model.catAxis?.labelBold ? { bold: true as const } : {}

  const drawWrap = catRotDeg == null ? catWrapLines(slotW * lblSkip) : null
  const drawRotate =
    (catRotDeg != null && catRotDeg !== 0) ||
    (catRotDeg == null &&
      !drawWrap &&
      model.categories.length > 1 &&
      maxCatW > slotW * lblSkip * rotFactor)
  const rotCos = Math.cos((Math.abs(catRotUsed) * Math.PI) / 180)
  const rotSin = Math.sin((Math.abs(catRotUsed) * Math.PI) / 180)

  const catLabelBase = catAtZero ? crossY : plot.y + plot.h
  if (!catLabelsOff)
    cats.forEach((cat0, i) => {
      if (i % lblSkip) return
      const cx = plot.x + (catSlot(i) + 0.5) * slotW
      const catSpc = catSpcPx ? { letterSpacingPx: catSpcPx } : {}
      if (drawRotate) {

        const maxW = rotSin > 0.01 ? (rotBandMax - catLabelSizePx * rotCos) / rotSin : Infinity
        const cat = truncateToWidth(cat0, maxW, measureCat)
        const w = measureCat(cat)
        const neg = catRotUsed < 0
        node.labels.push({
          text: cat,
          x: neg ? cx - w * rotCos - catLabelSizePx * 0.5 : cx - catLabelSizePx * 0.5,
          y: plot.y + plot.h + catLabelSizePx * 0.15 + (neg ? w * rotSin : 0),
          fontSizePx: catLabelSizePx,
          color: catLabelColor,
          rotationDeg: catRotUsed,
          ...catBold,
          ...catSpc,
        })
        return
      }
      const lines = drawWrap?.[i] ?? [cat0]

      const topY = dt
        ? catLabelBase + (catReserve - catLinePitch * lines.length) / 2
        : catAtZero && rev
          ? catLabelBase - catLabelSizePx * (1.75 + 1.2 * (lines.length - 1))
          : catLabelBase + catLabelSizePx * 0.75
      lines.forEach((line, li) => {
        node.labels.push({
          text: line,
          x: cx - measureCat(line) / 2,
          y: topY + li * catLinePitch,
          fontSizePx: catLabelSizePx,
          color: catLabelColor,
          ...catBold,
          ...catSpc,
        })
      })
    })

  if (dt && dtRows)
    addDataTable(node, model, dt, {
      headerTop: plot.y + plot.h,
      rowsTop: plot.y + plot.h + (catNoReserve ? 0 : catReserve) + catGroupH,
      rowH: dtRowH,
      sizePx: dtSizePx,
      left: plot.x - Math.min(dtKeyW, plot.x - pad),
      plotX: plot.x,
      plotW: plot.w,
      nCols: n,
      colOf: catSlot,
      textColor: dt.textColor ?? catLabelColor,
      measure,
      seriesColor,
      lineWidthPx: Math.max(1.5, ptToPx(2.25, vp.scale)),
    })

  if (model.categoryGroups && !catLabelsOff) {
    const gy = plot.y + plot.h + catReserve + catLabelSizePx * 0.35
    const nCatsG = Math.max(model.categories.length, 1)
    const slotWG = plot.w / nCatsG
    const revG = !!model.catAxis?.reversed
    model.categoryGroups.forEach((g, gi) => {
      const end = model.categoryGroups![gi + 1]?.start ?? nCatsG

      const lo = revG ? nCatsG - end : g.start
      const hi = revG ? nCatsG - g.start : end
      const cxG = plot.x + ((lo + hi) / 2) * slotWG
      node.labels.push({
        text: g.label,
        x: cxG - measure(g.label, catLabelSizePx) / 2,
        y: gy,
        fontSizePx: catLabelSizePx,
        color: catLabelColor,
      })
      const bx = revG ? nCatsG - g.start : g.start
      if (g.start > 0)
        node.axisLines.push({
          x1: plot.x + bx * slotWG,
          y1: plot.y + plot.h,
          x2: plot.x + bx * slotWG,
          y2: plot.y + plot.h + catReserve + catLabelSizePx * 1.5,
          color: model.catAxis?.lineColor ?? '#888888',
          widthPx: 1,
        })
    })
  }

  const dlSize = model.dataLabelPt
    ? ptToPx(model.dataLabelPt, vp.scale)
    : model.defaultTextPt !== undefined
      ? ptToPx(model.defaultTextPt, vp.scale)
      : labelSizePx * 0.9
  const dlBold = !!model.dataLabelBold
  const dlSpcPx = model.dataLabelSpcPt ? ptToPx(model.dataLabelSpcPt, vp.scale) : 0
  const dlVertical = model.dataLabelRotDeg === -90

  const dLbl = (si: number, catIdx: number, cx: number, y: number, v: number, inside: boolean) => {
    if (!(model.series[si]?.dataLabels ?? model.dataLabels)) return
    const text = applyCaps(
      composeDataLabel(model, si, catIdx, fmtDataLabel(v, labelFmt(model, si))),
      model.dataLabelCaps,
    )
    if (!text) return

    const ov = pointLabelOverride(model, si, catIdx)
    const size = ov?.sizePt ? ptToPx(ov.sizePt, vp.scale) : dlSize
    const w = measure(text, size) + dlSpcPx * text.length

    const vert = dlVertical ? rotatedLabelOrigin(cx, y, w, size, inside) : null
    node.labels.push({
      text,
      x: vert ? vert.x : cx - w / 2,
      y: vert ? vert.y : y,
      ...(vert ? { rotationDeg: -90 } : {}),
      ...(dlSpcPx ? { letterSpacingPx: dlSpcPx } : {}),
      fontSizePx: size,
      color: inside
        ? '#FFFFFF'
        : (ov?.color ?? model.defaultTextColor ?? (dlBold ? '#000000' : '#404040')),
      ...((ov?.text != null ? ov.bold : dlBold) ? { bold: true } : {}),
      ...labelBoxOf(model, si, catIdx, w),
    })
  }
  if (barSeriesIdx.length && stacked) {

    const gap = (model.gapWidthPct ?? 150) / 100
    const barW = slotW / (1 + gap)
    for (let i = 0; i < n; i++) {
      const x = plot.x + catSlot(i) * slotW + (slotW - barW) / 2
      let posAcc = 0
      let negAcc = 0
      barSeriesIdx.forEach((si) => {
        const ser = model.series[si]!
        const v = valueAt(si, i)
        if (v == null || v === 0) return
        const color = ser.pointColors?.[i] ?? seriesColor(si)!
        const from = v > 0 ? posAcc : negAcc
        const to = from + v
        if (v > 0) posAcc = to
        else negAcc = to

        const yTop = Math.min(yOf(from), yOf(to))
        const yBot = Math.max(yOf(from), yOf(to))
        if (ser.noFill) return
        node.bars.push({
          x,
          y: yTop,
          w: barW,
          h: Math.max(yBot - yTop, 0.5),
          color,
          ...pointFill(ser.pointFills?.[i]),
        })
        dLbl(si, i, x + barW / 2, (yTop + yBot) / 2 - dlSize * 0.55, ser.values[i]!, true)
      })
    }
  } else if (barSeriesIdx.length) {

    const gap = (model.gapWidthPct ?? 150) / 100
    const sCount = Math.max(barSeriesIdx.length, 1)
    const ov = Math.max(-1, Math.min(1, (model.overlapPct ?? 0) / 100))
    const barW = slotW / (1 + (1 - ov) * (sCount - 1) + gap)
    const step = barW * (1 - ov)
    const groupW = barW + step * (sCount - 1)
    const base = Math.max(min, 0)
    barSeriesIdx.forEach((si, slot) => {
      const ser = model.series[si]!
      const color = seriesColor(si)
      ser.values.forEach((v, i) => {
        if (v == null || i >= n || ser.noFill) return
        const x = plot.x + catSlot(i) * slotW + (slotW - groupW) / 2 + slot * step
        const yTop = Math.min(yOf(v), yOf(base))
        const yBot = Math.max(yOf(v), yOf(base))

        node.bars.push({
          x,
          y: yTop,
          w: barW,
          h: Math.max(yBot - yTop, 0.5),
          color: ser.pointColors?.[i] ?? color,
          ...pointFill(ser.pointFills?.[i]),
        })

        const tipAbove = v >= 0 !== rev
        dLbl(
          si,
          i,
          x + barW / 2,
          tipAbove ? yTop - dlSize * 1.15 - depth3d : yBot + dlSize * 0.15 + depth3d,
          v,
          false,
        )
      })
    })
  }
  {
    const lineW = defaultLineWidthPx(model, vp.scale)
    const markerR = Math.max(2, ptToPx(3, vp.scale))

    const areaCum: number[] = new Array(n).fill(0)

    const lineCum: number[] = new Array(n).fill(0)
    const areaTotals: number[] = Array.from({ length: n }, (_, i) =>
      model.series.reduce(
        (a, s) => a + (serKind(s) === 'area' ? Math.abs(s.values[i] ?? 0) : 0),
        0,
      ),
    )
    model.series.forEach((ser, si) => {
      const k = serKind(ser)
      if (k === 'bar') return

      const secSer = onSecAxis(ser)
      const yOfSer = secSer ? yOf2 : yOf
      const color = seriesColor(si)

      if (k === 'area' && stacked && !secSer) {
        const top: number[] = []
        const bottom: number[] = []
        for (let i = 0; i < n; i++) {
          let v = ser.values[i] ?? 0
          if (grouping === 'percentStacked') v = (v / (areaTotals[i] || 1)) * 100
          const x = plot.x + (catSlot(i) + 0.5) * slotW
          const y0 = yOf(areaCum[i]!)
          bottom.push(x, y0)
          areaCum[i]! += v
          const y1 = yOf(areaCum[i]!)
          top.push(x, y1)
          if (ser.values[i] != null)
            dLbl(si, i, x, (y0 + y1) / 2 - dlSize * 0.55, ser.values[i]!, true)
        }
        for (let i = bottom.length - 2; i >= 0; i -= 2) top.push(bottom[i]!, bottom[i + 1]!)
        node.polylines.push({ points: top, color, widthPx: 1, closed: true, fill: color })
        return
      }
      const lineStack = k === 'line' && stacked && !secSer && model.kind === 'line'
      const pts: number[] = []
      ser.values.forEach((v, i) => {
        if (v == null || i >= n) return
        const x = plot.x + (catSlot(i) + 0.5) * slotW
        let vv = v
        if (lineStack) {
          vv = lineCum[i]! + (valueAt(si, i) ?? 0)
          lineCum[i] = vv
        }
        const y = yOfSer(vv)
        pts.push(x, y)
        if (k === 'line' && ser.marker) node.markers.push({ x, y, r: markerR, color })
        dLbl(si, i, x, y - dlSize * 1.3, v, false)
      })
      if (pts.length < 4) return

      if (ser.fromStock) return
      if (k === 'area') {

        const sMin = secSer ? sec!.min : min
        const sMax = secSer ? sec!.max : max
        const baseY = yOfSer(Math.min(Math.max(0, sMin), sMax))
        node.polylines.push({
          points: [pts[0]!, baseY, ...pts, pts[pts.length - 2]!, baseY],
          color,
          widthPx: 1,
          closed: true,
          fill: color,
        })
      } else {
        const w = ser.lineWidthPt ? Math.max(1, ptToPx(ser.lineWidthPt, vp.scale)) : lineW
        node.polylines.push({
          points: pts,
          color,
          widthPx: w,
          ...(ser.smooth ? { smooth: true } : {}),
          ...(ser.dash ? { dash: dashArray(ser.dash, w) } : {}),
        })
      }
    })
  }

  if (model.stock) {
    const stockSers = model.series.filter((s) => s.fromStock)

    const yOfS = stockSers[0] && onSecAxis(stockSers[0]) ? yOf2 : yOf

    const openSer = stockSers.length >= 4 ? stockSers[0] : undefined
    const closeSer = stockSers.length >= 3 ? stockSers[stockSers.length - 1] : undefined
    const lineWidth = Math.max(1, ptToPx(1, vp.scale))
    const barW = slotW / (1 + (model.stock.gapWidthPct ?? 150) / 100)
    for (let i = 0; i < n; i++) {
      const vals = stockSers.map((s) => s.values[i]).filter((v): v is number => v != null)
      if (vals.length < 2) continue
      const x = plot.x + (catSlot(i) + 0.5) * slotW
      if (model.stock.hiLowLines) {
        node.axisLines.push({
          x1: x,
          y1: yOfS(arrayMax(vals)),
          x2: x,
          y2: yOfS(arrayMin(vals)),
          color: '#000000',
          widthPx: lineWidth,
        })
      }
      const open = openSer?.values[i]
      const close = closeSer?.values[i]
      if (model.stock.upDownBars && open != null && close != null && open !== close) {
        const y1 = yOfS(Math.max(open, close))
        const y2 = yOfS(Math.min(open, close))
        node.polylines.push({
          points: [x - barW / 2, y1, x + barW / 2, y1, x + barW / 2, y2, x - barW / 2, y2],
          color: '#000000',
          widthPx: lineWidth,
          closed: true,
          fill: close >= open ? '#FFFFFF' : '#404040',
        })
      }
    }
  }

  if (legendPos && model.series.some((s) => s.name)) {

    const sw = legendSizePx * 0.5
    const legendTextStyle: RunStyle = {
      fontFamily: chartFont(model),
      fontSizePx: legendSizePx,
      bold: legendBold,
      italic: false,
    }
    const legendMeasure = (t: string) => metrics.measure(t, legendTextStyle)
    const items = (model.legendOrder ?? model.series.map((_, i) => i)).map((i) => ({
      label: model.series[i]?.name ?? '',
      color: seriesColor(i),
      line: !!model.series[i] && serKind(model.series[i]!) === 'line',
      marker: !!model.series[i]?.marker,
    }))

    const keyW = items.some((it) => it.line) ? legendSizePx * 2.25 : sw
    const itemWs = items.map((it) => keyW + 4 + legendMeasure(it.label) + legendSizePx * 0.5)
    const legendEntry = (x: number, y: number, it: (typeof items)[number]) => {
      if (it.line) {
        const cy = y + legendSizePx * 0.55
        node.polylines.push({
          points: [x, cy, x + keyW, cy],
          color: it.color,
          widthPx: Math.max(1.5, ptToPx(2.25, vp.scale)),
        })
        if (it.marker)
          node.markers.push({ x: x + keyW / 2, y: cy, r: legendSizePx * 0.28, color: it.color })
      } else {
        node.swatches.push({
          x,
          y: y + legendSizePx * 0.3,
          w: keyW,
          h: legendSizePx * 0.5,
          color: it.color,
        })
      }
      node.labels.push({
        text: it.label,
        x: x + keyW + 4,
        y,
        fontSizePx: legendSizePx,
        color: model.legendColor ?? labelColor,
        ...(legendBold ? { bold: true } : {}),
      })
    }

    const lay = model.legendLayout
    const applyLayout = (autoX: number, autoY: number, blockW: number, blockH: number) => {
      let x = autoX
      let y = autoY
      if (lay?.x !== undefined) x = lay.xMode === 'edge' ? lay.x * box.w : autoX + lay.x * box.w
      if (lay?.y !== undefined) y = lay.yMode === 'edge' ? lay.y * box.h : autoY + lay.y * box.h
      return {
        x: Math.min(Math.max(x, pad), Math.max(box.w - blockW - pad, pad)),
        y: Math.min(Math.max(y, pad), Math.max(box.h - blockH - pad, pad)),
      }
    }
    if (legendPos === 't' || legendPos === 'b') {
      const total = itemWs.reduce((a, b) => a + b, 0)
      const autoX = Math.max((box.w - total) / 2, pad)
      const autoY = legendPos === 't' ? pad + titleTopPx : box.h - pad - legendSizePx * 1.2
      const p = applyLayout(autoX, autoY, total, legendSizePx * 1.2)
      let x = p.x
      items.forEach((it, i) => {
        legendEntry(x, p.y, it)
        x += itemWs[i]!
      })
    } else {

      const colH = items.length * legendSizePx * 1.5
      const autoY = legendPos === 'tr' ? plot.y : Math.max(plot.y + (plot.h - colH) / 2, pad)

      const overlayX = sec
        ? box.w - pad - legendColW + 6
        : valRight
          ? box.w - pad - valSideW - legendColW + 8
          : box.w - pad - labelSizePx * 0.7 - legendColW + 8
      const autoX = model.legendOverlay
        ? Math.max(overlayX, plot.x + 4)
        : plot.x + plot.w + 8 + (sec ? y2LabelW + axisTitle2W + 8 : valRight ? valSideW : 0)
      const p = applyLayout(autoX, autoY, legendColW, colH)
      let y = p.y
      items.forEach((it) => {
        legendEntry(p.x, y, it)
        y += legendSizePx * 1.5
      })
    }
  }

  return node
}

function buildOfPieNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const ser = model.series[0]
  const of = model.ofPie
  if (!ser || !of) return null
  const n = ser.values.length
  const cut = n - Math.min(Math.max(of.splitPos, 1), Math.max(n - 1, 1))
  const palette = chartPalette(model)
  const colorOf = (i: number) => ser.pointColors?.[i] ?? palette[i % palette.length]!
  const pos = (v: number | null | undefined) => (v != null && v > 0 ? v : 0)
  const secVals = ser.values.slice(cut)
  const other = secVals.reduce<number>((a, v) => a + pos(v), 0)
  const mainVals = [...ser.values.slice(0, cut), other]
  const mainColors = [
    ...ser.values.slice(0, cut).map((_, i) => colorOf(i)),
    palette[n % palette.length]!,
  ]
  const secColors = secVals.map((_, k) => colorOf(cut + k))

  const node = emptyChartNode(id, sourceId, box)
  const labelSizePx = ptToPx(chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const style: RunStyle = {
    fontFamily: chartFont(model),
    fontSizePx: labelSizePx,
    bold: false,
    italic: false,
  }
  const measure = (t: string) => metrics.measure(t, style)
  const pad = Math.max(6, Math.min(box.w, box.h) * 0.03)
  const legendPos = model.legendPos
  const items = model.categories.map((label, i) => ({ label, color: colorOf(i) }))
  const sideLegend = legendPos === 'l' || legendPos === 'r' || legendPos === 'tr'
  const legendW = sideLegend
    ? Math.min(
        box.w * 0.4,
        arrayMax(
          items.map((it) => measure(it.label)),
          0,
        ) +
          labelSizePx * 2.2,
      )
    : 0
  const legendRowH = labelSizePx * 1.5
  let plotX = pad
  let plotY = pad
  let plotW = box.w - pad * 2
  let plotH = box.h - pad * 2
  if (legendPos === 'l') {
    plotX += legendW
    plotW -= legendW
  } else if (sideLegend) plotW -= legendW
  else if (legendPos === 't') {
    plotY += legendRowH
    plotH -= legendRowH
  } else if (legendPos === 'b') plotH -= legendRowH

  const k = of.secondPieSize / 100
  const gap = (of.gapWidth / 100) * 2 * k
  const r1 = Math.max(Math.min(plotH / 2, plotW / (2 + gap + 2 * k)), 5)
  const r2 = r1 * k
  const x0 = plotX + (plotW - (2 * r1 + gap * r1 + 2 * r2)) / 2
  const cy = plotY + plotH / 2
  const cx1 = x0 + r1
  const cx2 = x0 + 2 * r1 + gap * r1 + r2
  const { ofPie: _of, legendPos: _lp, plotLayout: _pl, pctBase: _pb, ...rest } = model
  const seriesTotal = ser.values.reduce<number>((a, v) => a + pos(v), 0)
  const {
    pointColors: _pc,
    pointNoFill: _pn,
    pointFills: _pf,
    pointLines: _pln,
    pointExplosionPct: _pe,
    explosionPct: _e,
    ...serRest
  } = ser
  const sub = (
    values: Array<number | null>,
    colors: string[],
    categories: string[],
    cx: number,
    r: number,
  ) =>
    buildPieNode(
      id,
      sourceId,
      {
        ...rest,
        categories,
        series: [{ ...serRest, values, pointColors: colors }],
        pctBase: seriesTotal,
        plotLayout: {
          x: (cx - r) / box.w,
          y: (cy - r) / box.h,
          w: (2 * r) / box.w,
          h: (2 * r) / box.h,
        },
      },
      box,
      vp,
      metrics,
    )
  const main = sub(mainVals, mainColors, [...model.categories.slice(0, cut), ''], cx1, r1)
  const sec = sub(secVals, secColors, model.categories.slice(cut), cx2, r2)
  for (const part of [main, sec]) {
    if (!part) continue
    if (part.wedges?.length) (node.wedges ??= []).push(...part.wedges)
    if (part.paths?.length) (node.paths ??= []).push(...part.paths)
    node.labels.push(...part.labels)
  }

  const mainTotal = mainVals.reduce<number>((a, v) => a + pos(v), 0)
  if (other > 0 && mainTotal > 0) {
    const start = -90 + (model.firstSliceAngDeg ?? 0) + ((mainTotal - other) / mainTotal) * 360
    const end = start + (other / mainTotal) * 360
    const at = (deg: number) => {
      const t = (deg * Math.PI) / 180
      return [cx1 + Math.cos(t) * r1, cy + Math.sin(t) * r1]
    }
    node.polylines.push(
      { points: [...at(start), cx2, cy - r2], color: '#A6A6A6', widthPx: 1 },
      { points: [...at(end), cx2, cy + r2], color: '#A6A6A6', widthPx: 1 },
    )
  }
  if (legendPos) {
    const sw = labelSizePx * 0.5
    const entry = (x: number, y: number, it: { label: string; color: string }) => {
      node.swatches.push({
        x,
        y: y + labelSizePx * 0.25,
        w: sw,
        h: labelSizePx * 0.5,
        color: it.color,
      })
      node.labels.push({
        text: it.label,
        x: x + sw + 4,
        y,
        fontSizePx: labelSizePx,
        color: model.legendColor ?? labelColor,
      })
    }
    if (legendPos === 't' || legendPos === 'b') {
      const itemWs = items.map((it) => sw + 4 + measure(it.label) + labelSizePx * 0.5)
      let x = Math.max((box.w - itemWs.reduce((a, b) => a + b, 0)) / 2, pad)
      const y = legendPos === 't' ? pad * 0.5 : box.h - pad * 0.5 - labelSizePx * 1.2
      items.forEach((it, i) => {
        entry(x, y, it)
        x += itemWs[i]!
      })
    } else {
      const x = legendPos === 'l' ? pad : box.w - legendW
      let y = Math.max(cy - (items.length * legendRowH) / 2, pad)
      for (const it of items) {
        entry(x, y, it)
        y += legendRowH
      }
    }
  }
  return node
}

function buildPieNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  titleTopPx = 0,
): ChartRenderNode | null {

  const ser = model.series[0]
  if (!ser) return null
  if (model.ofPie) return buildOfPieNode(id, sourceId, model, box, vp, metrics)
  const vals = ser.values.map((v) => (v != null && v > 0 ? v : 0))
  const total = vals.reduce((a, b) => a + b, 0)
  if (total <= 0) return null

  const pctTotal = model.pctBase ?? total

  const node: ChartRenderNode = {
    id,
    type: 'chart',
    box,
    sourceId,
    gridLines: [],
    axisLines: [],
    labels: [],
    bars: [],
    polylines: [],
    markers: [],
    swatches: [],
    wedges: [],
  }

  const labelSizePx = ptToPx(chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const style: RunStyle = {
    fontFamily: chartFont(model),
    fontSizePx: labelSizePx,
    bold: false,
    italic: false,
  }
  const measure = (text: string) => metrics.measure(text, style)
  const palette = chartPalette(model)
  const sliceColor = (i: number) =>
    ser.pointColors?.[i] ??
    (model.varyColors === false ? (ser.color ?? palette[0]!) : palette[i % palette.length]!)

  const swatchColor = (i: number) =>
    ser.pointNoFill?.[i] ? (ser.pointLines?.[i]?.color ?? sliceColor(i)) : sliceColor(i)
  const wedgeStroke = (i: number): { stroke?: string; strokeWidthPx?: number } => {
    const ln = ser.pointLines?.[i]
    if (!ln) return {}
    if (ln.color === null) return { strokeWidthPx: 0 }
    return {
      stroke: ln.color,
      ...(ln.widthPt != null ? { strokeWidthPx: ptToPx(ln.widthPt, vp.scale) } : {}),
    }
  }

  const faceProps = (i: number): { fill: string; stroke?: string; strokeWidthPx?: number } => {
    const st = wedgeStroke(i)
    const fill = ser.pointNoFill?.[i] ? 'transparent' : sliceColor(i)
    if (st.strokeWidthPx === 0) return { fill }
    return {
      fill,
      stroke: st.stroke ?? '#ffffff',
      ...(st.strokeWidthPx != null ? { strokeWidthPx: st.strokeWidthPx } : {}),
    }
  }
  const pad = Math.max(6, Math.min(box.w, box.h) * 0.03)

  const legendPos = model.legendPos
  const legendItems = model.categories.map((cat, i) => ({
    label: cat,
    color: swatchColor(i),
  }))

  const px96 = (n: number) => emuToPx(n * 9525, vp.scale)
  const legendRowH = labelSizePx * 1.2 + px96(8)
  const sw = labelSizePx * 0.55
  const swGap = labelSizePx * 0.25
  let plotW = box.w - pad * 2
  let plotH = box.h - pad * 2
  let plotX = pad
  let plotY = pad
  const sideLegendW =
    legendPos === 'l' || legendPos === 'r' || legendPos === 'tr'
      ? Math.min(
          box.w * 0.4,
          arrayMax(
            legendItems.map((it) => measure(it.label)),
            0,
          ) +
            sw +
            swGap +
            px96(16),
        )
      : 0
  if (legendPos === 'r' || legendPos === 'tr') plotW -= sideLegendW
  else if (legendPos === 'l') {
    plotW -= sideLegendW
    plotX += sideLegendW
  } else if (legendPos === 't') {
    plotY += legendRowH
    plotH -= legendRowH
  } else if (legendPos === 'b') plotH -= legendRowH

  const L = model.plotLayout
  if (L) {
    plotX = L.x * box.w
    plotY = L.y * box.h
    plotW = Math.max(L.w * box.w, 10)
    plotH = Math.max(L.h * box.h, 10)
  }

  const explAt = (i: number) =>
    Math.max(ser.pointExplosionPct?.[i] ?? ser.explosionPct ?? 0, 0) / 100
  const maxExpl = vals.reduce((m, v, i) => (v > 0 ? Math.max(m, explAt(i)) : m), 0)

  const pieReservePx = emuToPx(144000, vp.scale)
  let pieHalfPx = Math.min(plotW, plotH) / 2 + pad
  if (legendPos === 'l') pieHalfPx = Math.min(pieHalfPx, plotW / 2)
  if (legendPos === 't') pieHalfPx = Math.min(pieHalfPx, plotH / 2)

  const outerR = L
    ? Math.max(Math.min(plotW, plotH) / 2, 5) / (1 + 2 * maxExpl)
    : Math.max(pieHalfPx - pieReservePx, 5) / (1 + 2 * maxExpl)
  const cx = plotX + plotW / 2
  let cy = plotY + plotH / 2
  const innerR = (outerR * Math.min(Math.max(model.holePct ?? 0, 0), 90)) / 100

  const p3d = !!model.pseudo3D && innerR === 0
  const kY = p3d
    ? Math.min(Math.max(Math.sin(((model.rotXDeg ?? 30) * Math.PI) / 180), 0.35), 0.9)
    : 1
  const DEPTH_K = 0.38
  const rx = p3d
    ? Math.max(Math.min(plotW / 2, (plotH * 0.81) / (kY * (2 + DEPTH_K))), 5) / (1 + 2 * maxExpl)
    : outerR
  const ry = rx * kY
  const depth = p3d ? ry * DEPTH_K : 0

  if (p3d) cy = plotY + (plotH - ry * (2 + DEPTH_K)) / 2 + ry
  const explOffset = (startDeg: number, sweep: number, i: number) => {
    const mid = ((startDeg + sweep / 2) * Math.PI) / 180
    const off = explAt(i) * 2 * rx
    return { dx: Math.cos(mid) * off, dy: Math.sin(mid) * off * kY }
  }
  const ptAt = (deg: number, dx = 0, dy = 0) => {
    const t = (deg * Math.PI) / 180
    return { x: cx + dx + Math.cos(t) * rx, y: cy + dy + Math.sin(t) * ry }
  }
  if (p3d) {
    node.paths = node.paths ?? []

    let a = -90 + (model.firstSliceAngDeg ?? 0)
    vals.forEach((v, i) => {
      if (v <= 0) return
      const sweep = (v / total) * 360
      const { dx, dy } = explOffset(a, sweep, i)

      if (ser.pointNoFill?.[i]) {
        a += sweep
        return
      }

      for (const off of [-360, 0, 360]) {
        const b1 = Math.max(a + off, 0)
        const b2 = Math.min(a + off + sweep, 180)
        if (b2 <= b1) continue
        const p1 = ptAt(b1, dx, dy)
        const p2 = ptAt(b2, dx, dy)
        const large = b2 - b1 > 180 ? 1 : 0
        node.paths!.push({
          d:
            `M ${p1.x} ${p1.y} A ${rx} ${ry} 0 ${large} 1 ${p2.x} ${p2.y} ` +
            `L ${p2.x} ${p2.y + depth} A ${rx} ${ry} 0 ${large} 0 ${p1.x} ${p1.y + depth} Z`,
          fill: shade(sliceColor(i), 0.72),
        })
      }
      a += sweep
    })
  }

  let angle = -90 + (model.firstSliceAngDeg ?? 0)
  vals.forEach((v, i) => {
    if (v <= 0) return
    const sweep = (v / total) * 360
    const { dx, dy } = explOffset(angle, sweep, i)
    if (p3d) {
      const p1 = ptAt(angle, dx, dy)
      if (sweep >= 359.999) {

        const pm = ptAt(angle + 180, dx, dy)
        node.paths!.push({
          d:
            `M ${p1.x} ${p1.y} A ${rx} ${ry} 0 1 1 ${pm.x} ${pm.y} ` +
            `A ${rx} ${ry} 0 1 1 ${p1.x} ${p1.y} Z`,
          ...faceProps(i),
        })
      } else {
        const p2 = ptAt(angle + sweep, dx, dy)
        const large = sweep > 180 ? 1 : 0
        node.paths!.push({
          d: `M ${cx + dx} ${cy + dy} L ${p1.x} ${p1.y} A ${rx} ${ry} 0 ${large} 1 ${p2.x} ${p2.y} Z`,
          ...faceProps(i),
        })
      }
    } else {
      node.wedges!.push({
        cx: cx + dx,
        cy: cy + dy,
        outerR,
        innerR,
        startDeg: angle,
        sweepDeg: sweep,
        color: sliceColor(i),
        ...(ser.pointNoFill?.[i] ? { noFill: true } : {}),
        ...wedgeStroke(i),
      })
    }
    if (model.series[0]?.dataLabels ?? model.dataLabels) {

      const midRad = ((angle + sweep / 2) * Math.PI) / 180
      const r = innerR > 0 ? (innerR + outerR) / 2 : outerR * 0.66
      const pctText = `${Math.round((v / pctTotal) * 100)}%`
      const ov = pointLabelOverride(model, 0, i)
      const showPct = ov ? ov.pct : model.dataLabelsPct || model.dataLabelsValPct
      const showVal = ov ? ov.val : !model.dataLabelsPct
      const valueText = [showVal ? fmtNum(v) : '', showPct ? pctText : '']
        .filter(Boolean)
        .join(', ')
      const text = composeDataLabel(model, 0, i, valueText)
      const dlPt = ov?.sizePt ?? model.dataLabelPt ?? model.defaultTextPt
      const dlSize = dlPt ? ptToPx(dlPt, vp.scale) : labelSizePx * 0.9
      const dlBold = ov?.text != null ? !!ov.bold : !!model.dataLabelBold
      const dlW = metrics.measure(text, { ...style, fontSizePx: dlSize, bold: dlBold })
      if (text)
        node.labels.push({
          text,
          x: cx + dx + Math.cos(midRad) * (p3d ? rx * 0.66 : r) - dlW / 2,
          y: cy + dy + Math.sin(midRad) * (p3d ? ry * 0.66 : r) - dlSize * 0.55,
          fontSizePx: dlSize,
          color: ov?.color ?? '#FFFFFF',
          ...(dlBold ? { bold: true } : {}),
          ...labelBoxOf(model, 0, i, dlW),
        })
    }
    angle += sweep
  })

  if (legendPos) {
    const lay = model.legendLayout
    const rtl = !!model.legendRtl
    const entry = (
      x: number,
      y: number,
      it: { label: string; color: string },
      itemW: number,
      textW: number,
    ) => {

      const swX = rtl ? x + itemW - sw : x
      const txX = rtl ? x + itemW - sw - swGap - textW : x + sw + swGap
      node.swatches.push({
        x: swX,
        y: y + labelSizePx * 0.25,
        w: sw,
        h: labelSizePx * 0.5,
        color: it.color,
      })
      node.labels.push({
        text: it.label,
        x: txX,
        y,
        fontSizePx: labelSizePx,
        color: model.legendColor ?? labelColor,
      })
    }
    if (legendPos === 't' || legendPos === 'b') {
      const textWs = legendItems.map((it) => measure(it.label))
      const itemWs = textWs.map((w) => sw + swGap + w + labelSizePx * 0.5)
      const totalW = itemWs.reduce((a, b) => a + b, 0)
      const rect =
        lay?.w !== undefined && lay.x !== undefined && lay.xMode === 'edge'
          ? {
              x: lay.x * box.w,
              y: (lay.y ?? (legendPos === 't' ? 0 : 0.85)) * box.h,
              w: lay.w * box.w,
            }
          : null
      if (rect && totalW > rect.w) {

        const rowH = labelSizePx * 1.5
        legendItems.forEach((it, i) => {
          const w = itemWs[i]!

          const x = rtl ? Math.max(rect.x + rect.w - w, rect.x) : rect.x
          entry(x, rect.y + i * rowH, it, w, textWs[i]!)
        })
      } else {
        let x = rect
          ? rtl
            ? rect.x + rect.w - totalW
            : rect.x
          : Math.max((box.w - totalW) / 2, pad)
        const y = rect
          ? rect.y
          : legendPos === 't'
            ? pad * 0.5 + titleTopPx
            : box.h - pad * 0.5 - labelSizePx * 1.2
        const ordered = rtl ? [...legendItems.keys()].reverse() : [...legendItems.keys()]
        for (const i of ordered) {
          entry(x, y, legendItems[i]!, itemWs[i]!, textWs[i]!)
          x += itemWs[i]!
        }
      }
    } else {
      const x = legendPos === 'l' ? pad : box.w - sideLegendW
      let y = Math.max(cy - (legendItems.length * legendRowH) / 2, pad)
      for (const it of legendItems) {
        node.swatches.push({
          x,
          y: y + labelSizePx * 0.25,
          w: sw,
          h: sw,
          color: it.color,
        })
        node.labels.push({
          text: it.label,
          x: x + sw + swGap,
          y,
          fontSizePx: labelSizePx,
          color: model.legendColor ?? labelColor,
        })
        y += legendRowH
      }
    }
  }

  return node
}

function buildBar3DNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const b3 = model.bar3D!
  const node = emptyChartNode(id, sourceId, box)
  node.paths = []

  const labelSizePx = ptToPx(model.valAxis?.labelSizePt ?? chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const catLabelSizePx = ptToPx(
    model.catAxis?.labelSizePt ?? model.valAxis?.labelSizePt ?? chartTextPt(model),
    vp.scale,
  )
  const catLabelColor = model.catAxis?.labelColor ?? labelColor
  const style = (sizePx: number): RunStyle => ({
    fontFamily: chartFont(model),
    fontSizePx: sizePx,
    bold: false,
    italic: false,
  })
  const measure = (text: string, sizePx: number) => metrics.measure(text, style(sizePx))
  const palette = chartPalette(model)
  const seriesColor = (i: number) =>
    model.series[i]?.color ?? palette[(model.series[i]?.paletteIdx ?? i) % palette.length]!

  const allVals = model.series.flatMap((s) => s.values.filter((v): v is number => v != null))
  if (!allVals.length) return null
  const { min, max, ticks } = ppTicks(
    model.valAxis?.min ?? arrayMin(allVals, 0),
    model.valAxis?.max ?? arrayMax(allVals, 0),
    model.valAxis?.min == null,
    model.valAxis?.max == null,
    false,
    undefined,
    true,
  )

  const pad = Math.max(4, box.w * 0.01)
  const legendPos = model.legendPos
  const legendH = legendPos === 't' || legendPos === 'b' ? labelSizePx * 1.6 : 0

  const valLabelsOff =
    !!model.valAxis?.hidden || !!model.valAxis?.tickLblHidden || !!model.valAxis?.tickLblGarbage
  const valNoReserve = !!model.valAxis?.hidden || !!model.valAxis?.tickLblHidden
  const tickLabels = ticks.map((t) => fmtNum(t))
  const tickW = valNoReserve
    ? 0
    : arrayMax(
        tickLabels.map((t) => measure(t, labelSizePx)),
        0,
      )

  const legendW =
    legendPos === 'r' || legendPos === 'l'
      ? labelSizePx +
        arrayMax(
          model.series.map((s) => measure(s.name ?? '', labelSizePx)),
          0,
        ) +
        12
      : 0
  const nCats = arrayMax(
    model.series.map((s) => s.values.length),
    Math.max(model.categories.length, 1),
  )
  const nSer = Math.max(model.series.length, 1)

  const serAxW = b3.serAxLabels
    ? (arrayMax(
        model.series.map((s) => measure(s.name ?? '', catLabelSizePx)),
        0,
      ) +
        8) /
      2
    : 0
  const availX = pad + tickW + 8
  const availR = box.w - pad - legendW - serAxW
  const availY = pad + (legendPos === 't' ? legendH + 4 : 0) + labelSizePx * 0.6
  const availB = box.h - pad - catLabelSizePx * 1.6 - (legendPos === 'b' ? legendH : 0)
  const availW = Math.max(availR - availX, 20)
  const availH = Math.max(availB - availY, 20)

  const sa = Math.sin((b3.rotX * Math.PI) / 180)
  const ca = Math.cos((b3.rotX * Math.PI) / 180)
  const sb = Math.sin((b3.rotY * Math.PI) / 180)
  const cb = Math.cos((b3.rotY * Math.PI) / 180)
  const gapW = (model.gapWidthPct ?? 150) / 100

  const depthFactor = b3.depthPct / 100
  const depthPerWf = (1 / nCats / (1 + gapW)) * depthFactor * (1 + b3.gapDepthPct / 100) * nSer

  const Wf = (availW * 0.88) / (cb + depthPerWf * sb)
  const D = depthPerWf * Wf
  const Hf = Math.max((availH * 0.84 - Wf * sa * sb - D * sa * cb) / ca, 20)
  const projW = Wf * cb + D * sb
  const projH = Hf * ca + Wf * sa * sb + D * sa * cb

  const x0 = availX + (availW - projW) * 0.42
  const yTop = availY + (availH - projH) * 0.3 + D * sa * cb
  const px = (x: number, y: number, z: number): [number, number] => [
    x0 + x * cb + z * sb,
    yTop + y * ca + x * sa * sb - z * sa * cb,
  ]
  const P = (x: number, y: number, z: number) => {
    const [sx, sy] = px(x, y, z)
    return `${Math.round(sx * 100) / 100} ${Math.round(sy * 100) / 100}`
  }

  const yOf = (v: number) => Hf * (1 - (v - min) / (max - min || 1))

  const gridColor = model.valAxis?.gridColor ?? '#D9D9D9'
  const wall = (x1: number, y1: number, z1: number, x2: number, y2: number, z2: number) => {
    const [ax, ay] = px(x1, y1, z1)
    const [bx, by] = px(x2, y2, z2)
    node.gridLines.push({ x1: ax, y1: ay, x2: bx, y2: by, color: gridColor })
  }
  for (const t of ticks) {
    const y = yOf(t)
    wall(0, y, D, Wf, y, D)
    wall(0, y, 0, 0, y, D)
  }

  wall(0, Hf, 0, 0, Hf, D)
  wall(Wf, Hf, 0, Wf, Hf, D)
  wall(0, Hf, D, Wf, Hf, D)
  wall(0, 0, D, 0, Hf, D)
  const axisColor = model.valAxis?.lineColor ?? model.catAxis?.lineColor ?? '#888888'
  const axisW = Math.max(1, ptToPx(1, vp.scale))
  const [fblx, fbly] = px(0, Hf, 0)
  const [fbrx, fbry] = px(Wf, Hf, 0)
  if (!model.catAxis?.lineHidden)
    node.axisLines.push({
      x1: fblx,
      y1: fbly,
      x2: fbrx,
      y2: fbry,
      color: axisColor,
      widthPx: axisW,
    })

  if (!valLabelsOff)
    ticks.forEach((t, i) => {
      const [, sy] = px(0, yOf(t), 0)
      node.labels.push({
        text: tickLabels[i]!,
        x: x0 - 6 - measure(tickLabels[i]!, labelSizePx),
        y: sy - labelSizePx * 0.55,
        fontSizePx: labelSizePx,
        color: labelColor,
      })
    })

  const slotW = Wf / nCats
  const barW = slotW / (1 + gapW)
  const barD = barW * depthFactor
  const depthSlot = barD * (1 + b3.gapDepthPct / 100)
  const base = Math.max(min, 0)
  for (let si = nSer - 1; si >= 0; si--) {
    const ser = model.series[si]!
    const z0 = si * depthSlot + (depthSlot - barD) / 2
    const z1 = z0 + barD
    for (let i = 0; i < nCats; i++) {
      const v = ser.values[i]
      if (v == null) continue
      const bx = i * slotW + (slotW - barW) / 2
      const yT = yOf(Math.max(v, base))
      const yB = yOf(Math.min(v, base))
      if (yB - yT < 0.5) continue
      const color = ser.pointColors?.[i] ?? seriesColor(si)

      node.paths.push(
        {
          d: `M ${P(bx, yT, z1)} L ${P(bx + barW, yT, z1)} L ${P(bx + barW, yT, z0)} L ${P(bx, yT, z0)} Z`,
          fill: shade(color, 0.82),
        },
        {
          d: `M ${P(bx + barW, yT, z0)} L ${P(bx + barW, yT, z1)} L ${P(bx + barW, yB, z1)} L ${P(bx + barW, yB, z0)} Z`,
          fill: shade(color, 0.62),
        },
        {
          d: `M ${P(bx, yT, z0)} L ${P(bx + barW, yT, z0)} L ${P(bx + barW, yB, z0)} L ${P(bx, yB, z0)} Z`,
          fill: color,
        },
      )
    }
  }

  const catLabelsOff =
    !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden || !!model.catAxis?.tickLblGarbage
  if (!catLabelsOff)
    model.categories.forEach((cat, i) => {
      const [cxs, cys] = px((i + 0.5) * slotW, Hf, 0)
      node.labels.push({
        text: cat,
        x: cxs - measure(cat, catLabelSizePx) / 2,
        y: cys + catLabelSizePx * 0.4,
        fontSizePx: catLabelSizePx,
        color: catLabelColor,
      })
    })

  if (b3.serAxLabels)
    model.series.forEach((ser, si) => {
      if (!ser.name) return
      const [sx, sy] = px(Wf, Hf, si * depthSlot + depthSlot / 2)
      node.labels.push({
        text: ser.name,
        x: sx + 6,
        y: sy - catLabelSizePx * 0.35,
        fontSizePx: catLabelSizePx,
        color: catLabelColor,
      })
    })

  const legendYOff =
    legendPos === 'r' || legendPos === 'l'
      ? Math.max((availH - model.series.length * labelSizePx * 1.5) / 2, 0)
      : 0
  addSeriesLegend(
    node,
    model,
    box,
    { x: x0, y: availY + legendYOff, w: box.w - x0 - pad - legendW, h: availH },
    labelSizePx,
    measure,
    pad,
    seriesColor,
  )
  return node
}

function buildArea3DNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const a3 = model.area3D!
  const grouping = model.grouping ?? 'standard'
  const stacked = grouping === 'stacked' || grouping === 'percentStacked'
  const node = emptyChartNode(id, sourceId, box)
  node.paths = []

  const labelSizePx = ptToPx(model.valAxis?.labelSizePt ?? chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const catLabelSizePx = ptToPx(
    model.catAxis?.labelSizePt ?? model.valAxis?.labelSizePt ?? chartTextPt(model),
    vp.scale,
  )
  const catLabelColor = model.catAxis?.labelColor ?? labelColor
  const style = (sizePx: number): RunStyle => ({
    fontFamily: chartFont(model),
    fontSizePx: sizePx,
    bold: false,
    italic: false,
  })
  const measure = (text: string, sizePx: number) => metrics.measure(text, style(sizePx))
  const palette = chartPalette(model)
  const seriesColor = (i: number) =>
    model.series[i]?.color ?? palette[(model.series[i]?.paletteIdx ?? i) % palette.length]!

  const allVals = model.series.flatMap((s) => s.values.filter((v): v is number => v != null))
  if (!allVals.length) return null
  const nCats = arrayMax(
    model.series.map((s) => s.values.length),
    Math.max(model.categories.length, 1),
  )
  const nSer = Math.max(model.series.length, 1)
  const catAbsTotals = Array.from({ length: nCats }, (_, i) =>
    model.series.reduce((a, s) => a + Math.abs(s.values[i] ?? 0), 0),
  )
  const valueAt = (si: number, i: number): number => {
    const v = model.series[si]?.values[i] ?? 0
    if (grouping !== 'percentStacked') return v
    return (v / (catAbsTotals[i] || 1)) * 100
  }
  let dataMax: number
  let dataMin: number
  if (stacked) {
    const posSums = Array.from({ length: nCats }, (_, i) =>
      model.series.reduce((a, _s, si) => a + Math.max(valueAt(si, i), 0), 0),
    )
    const negSums = Array.from({ length: nCats }, (_, i) =>
      model.series.reduce((a, _s, si) => a + Math.min(valueAt(si, i), 0), 0),
    )
    dataMax = arrayMax(posSums, 0)
    dataMin = arrayMin(negSums, 0)
  } else {
    dataMax = arrayMax(allVals, 0)
    dataMin = arrayMin(allVals, 0)
  }
  if (grouping === 'percentStacked') {
    dataMax = 100
    dataMin = dataMin < 0 ? -100 : 0
  }
  const autoMin = model.valAxis?.min == null && grouping !== 'percentStacked'
  const autoMax = model.valAxis?.max == null && grouping !== 'percentStacked'
  const tickArgs = [model.valAxis?.min ?? dataMin, model.valAxis?.max ?? dataMax] as const

  const pad = Math.max(4, box.w * 0.01)
  const legendPos = model.legendPos
  const legendH = legendPos === 't' || legendPos === 'b' ? labelSizePx * 1.6 : 0
  const valLabelsOff =
    !!model.valAxis?.hidden || !!model.valAxis?.tickLblHidden || !!model.valAxis?.tickLblGarbage
  const valNoReserve = !!model.valAxis?.hidden || !!model.valAxis?.tickLblHidden
  const legendW =
    legendPos === 'r' || legendPos === 'l'
      ? labelSizePx +
        arrayMax(
          model.series.map((s) => measure(s.name ?? '', labelSizePx)),
          0,
        ) +
        12
      : 0
  const serAxW = a3.serAxLabels
    ? (arrayMax(
        model.series.map((s) => measure(s.name ?? '', catLabelSizePx)),
        0,
      ) +
        8) /
      2
    : 0
  const catLabelsOff =
    !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden || !!model.catAxis?.tickLblGarbage
  const hasCatLabels = !catLabelsOff && model.categories.some((c) => !!c)

  const nRows = stacked ? 1 : nSer
  const depthPerWf = 0.225 + 0.135 * (nRows - 1)
  const rowPerWf = depthPerWf / nRows
  const ribbonPerWf = rowPerWf * 0.62

  const sa = Math.sin((a3.rotX * Math.PI) / 180)
  const ca = Math.cos((a3.rotX * Math.PI) / 180)
  const sb = Math.sin((a3.rotY * Math.PI) / 180)
  const cb = Math.cos((a3.rotY * Math.PI) / 180)

  const layoutPass = (maxIntervals?: number) => {
    const t = ppTicks(tickArgs[0], tickArgs[1], autoMin, autoMax, false, maxIntervals, true)
    const tickLabels = t.ticks.map((v) =>
      grouping === 'percentStacked' ? `${fmtNum(v)}%` : fmtNum(v),
    )
    const tickW = valNoReserve
      ? 0
      : arrayMax(
          tickLabels.map((s) => measure(s, labelSizePx)),
          0,
        )
    const availX = pad + tickW + 8
    const availR = box.w - pad - legendW - serAxW
    const availY = pad + (legendPos === 't' ? legendH + 4 : 0) + labelSizePx * 0.6
    const availB =
      box.h - pad - (hasCatLabels ? catLabelSizePx * 1.6 : 0) - (legendPos === 'b' ? legendH : 0)
    const availW = Math.max(availR - availX, 20)
    const availH = Math.max(availB - availY, 20)

    const dd = depthPerWf - 0.225
    const wFill = 0.88 * (1 - 0.35 * dd)
    const hFill = 0.78 * (1 - 1.7 * dd)
    const Wf = (availW * wFill) / (cb + depthPerWf * sb)
    const D = depthPerWf * Wf
    const Hf = Math.max((availH * hFill - Wf * sa * sb - D * sa * cb) / ca, 20)
    const projW = Wf * cb + D * sb
    const projH = Hf * ca + Wf * sa * sb + D * sa * cb
    const x0 = availX + (availW - projW) * (0.42 + 1.5 * dd)
    const yTop = availY + (availH - projH) * 0.37 + D * sa * cb
    const cap = Math.max(2, Math.min(10, Math.floor(Hf / (labelSizePx * 1.75))))
    return { ...t, tickLabels, availY, availH, Wf, D, Hf, x0, yTop, cap }
  }
  const { ticks, min, max, tickLabels, availY, availH, Wf, D, Hf, x0, yTop } = layoutPass(
    layoutPass().cap,
  )

  const px = (x: number, y: number, z: number): [number, number] => [
    x0 + x * cb + z * sb,
    yTop + y * ca + x * sa * sb - z * sa * cb,
  ]
  const P = (x: number, y: number, z: number) => {
    const [sx, sy] = px(x, y, z)
    return `${Math.round(sx * 100) / 100} ${Math.round(sy * 100) / 100}`
  }
  const yOf = (v: number) => Hf * (1 - (v - min) / (max - min || 1))

  const gridColor = model.valAxis?.gridColor ?? '#D9D9D9'
  const wall = (x1: number, y1: number, z1: number, x2: number, y2: number, z2: number) => {
    const [ax, ay] = px(x1, y1, z1)
    const [bx, by] = px(x2, y2, z2)
    node.gridLines.push({ x1: ax, y1: ay, x2: bx, y2: by, color: gridColor })
  }
  for (const t of ticks) {
    const y = yOf(t)
    wall(0, y, D, Wf, y, D)
    wall(0, y, 0, 0, y, D)
  }
  wall(0, Hf, 0, 0, Hf, D)
  wall(Wf, Hf, 0, Wf, Hf, D)
  wall(0, Hf, D, Wf, Hf, D)
  wall(0, 0, D, 0, Hf, D)
  const axisColor = model.valAxis?.lineColor ?? model.catAxis?.lineColor ?? '#888888'
  const axisW = Math.max(1, ptToPx(1, vp.scale))
  const [fblx, fbly] = px(0, Hf, 0)
  const [fbrx, fbry] = px(Wf, Hf, 0)
  if (!model.catAxis?.lineHidden)
    node.axisLines.push({
      x1: fblx,
      y1: fbly,
      x2: fbrx,
      y2: fbry,
      color: axisColor,
      widthPx: axisW,
    })

  if (!valLabelsOff)
    ticks.forEach((t, i) => {
      const [, sy] = px(0, yOf(t), 0)
      node.labels.push({
        text: tickLabels[i]!,
        x: x0 - 6 - measure(tickLabels[i]!, labelSizePx),
        y: sy - labelSizePx * 0.55,
        fontSizePx: labelSizePx,
        color: labelColor,
      })
    })

  const xOf = (i: number) => (nCats > 1 ? (i / (nCats - 1)) * Wf : Wf / 2)
  const base = Math.min(Math.max(0, min), max)
  const yBase = yOf(base)
  const ribbonD = ribbonPerWf * Wf
  const rowSlot = rowPerWf * Wf
  const roof = (ys: number[], z0: number, z1: number, color: string) => {
    for (let i = 0; i + 1 < nCats; i++)
      node.paths!.push({
        d: `M ${P(xOf(i), ys[i]!, z0)} L ${P(xOf(i + 1), ys[i + 1]!, z0)} L ${P(xOf(i + 1), ys[i + 1]!, z1)} L ${P(xOf(i), ys[i]!, z1)} Z`,
        fill: shade(color, 0.82),
        stroke: shade(color, 0.62),
      })
  }
  const endCap = (yT: number, yB: number, z0: number, z1: number, color: string) => {
    if (yB - yT < 0.5) return
    node.paths!.push({
      d: `M ${P(Wf, yT, z0)} L ${P(Wf, yT, z1)} L ${P(Wf, yB, z1)} L ${P(Wf, yB, z0)} Z`,
      fill: shade(color, 0.72),
      stroke: shade(color, 0.62),
    })
  }
  if (stacked) {
    const z0 = 0
    const z1 = ribbonD
    const cum = new Array(nCats).fill(0) as number[]
    let topYs: number[] | null = null
    let topColor = ''
    for (let si = 0; si < nSer; si++) {
      const hasVals = model.series[si]!.values.some((v) => v != null)
      if (!hasVals) continue
      const y0s = cum.map((c) => yOf(c))
      for (let i = 0; i < nCats; i++) cum[i] = cum[i]! + Math.max(valueAt(si, i), 0)
      const y1s = cum.map((c) => yOf(c))
      const color = seriesColor(si)

      const up = y1s.map((y, i) => `${i ? 'L' : 'M'} ${P(xOf(i), y, z0)}`).join(' ')
      const down = [...y0s.keys()]
        .reverse()
        .map((i) => `L ${P(xOf(i), y0s[i]!, z0)}`)
        .join(' ')
      node.paths!.push({ d: `${up} ${down} Z`, fill: color, stroke: shade(color, 0.62) })
      endCap(y1s[nCats - 1]!, y0s[nCats - 1]!, z0, z1, color)
      topYs = y1s
      topColor = color
    }
    if (topYs) roof(topYs, z0, z1, topColor)
  } else {
    for (let si = nSer - 1; si >= 0; si--) {
      const ser = model.series[si]!
      if (!ser.values.some((v) => v != null)) continue
      const z0 = si * rowSlot
      const z1 = z0 + ribbonD
      const ys = Array.from({ length: nCats }, (_, i) => yOf(Math.max(valueAt(si, i), base)))
      const color = seriesColor(si)
      roof(ys, z0, z1, color)
      endCap(ys[nCats - 1]!, yBase, z0, z1, color)
      const up = ys.map((y, i) => `${i ? 'L' : 'M'} ${P(xOf(i), y, z0)}`).join(' ')
      node.paths!.push({
        d: `${up} L ${P(Wf, yBase, z0)} L ${P(0, yBase, z0)} Z`,
        fill: color,
        stroke: shade(color, 0.62),
      })
    }
  }

  if (hasCatLabels)
    model.categories.forEach((cat, i) => {
      if (!cat) return
      const [cxs, cys] = px(xOf(i), Hf, 0)
      node.labels.push({
        text: cat,
        x: cxs - measure(cat, catLabelSizePx) / 2,
        y: cys + catLabelSizePx * 0.4,
        fontSizePx: catLabelSizePx,
        color: catLabelColor,
      })
    })

  if (a3.serAxLabels && !stacked)
    model.series.forEach((ser, si) => {
      if (!ser.name) return
      const [sx, sy] = px(Wf, Hf, si * rowSlot + rowSlot / 2)
      node.labels.push({
        text: ser.name,
        x: sx + 6,
        y: sy - catLabelSizePx * 0.35,
        fontSizePx: catLabelSizePx,
        color: catLabelColor,
      })
    })

  const legendYOff =
    legendPos === 'r' || legendPos === 'l'
      ? Math.max((availH - model.series.length * labelSizePx * 1.5) / 2, 0)
      : 0
  addSeriesLegend(
    node,
    model,
    box,
    { x: x0, y: availY + legendYOff, w: box.w - x0 - pad - legendW, h: availH },
    labelSizePx,
    measure,
    pad,
    seriesColor,
  )
  return node
}

function displayCategories(model: ChartModel): string[] {
  const cats = model.categories
  return cats.length && cats.every((c) => c === '') ? cats.map((_, i) => String(i + 1)) : cats
}

interface DataTableLayout {

  headerTop: number

  rowsTop: number
  rowH: number
  sizePx: number
  left: number
  plotX: number
  plotW: number
  nCols: number

  colOf: (i: number) => number
  textColor: string
  measure: (text: string, sizePx: number) => number
  seriesColor: (i: number) => string
  lineWidthPx: number

  header?: string[]
}

function addDataTable(
  node: ChartRenderNode,
  model: ChartModel,
  dt: NonNullable<ChartModel['dataTable']>,
  L: DataTableLayout,
): void {
  const { rowH, sizePx, left, plotX, plotW, nCols, colOf, textColor, measure, seriesColor } = L
  const serKind = (ser: (typeof model.series)[number]) => ser.plotKind ?? model.kind
  const lineColor = dt.lineColor ?? gridDefaults(model).major
  const slotW = plotW / nCols
  const right = plotX + plotW
  const bottom = L.rowsTop + model.series.length * rowH
  const line = (x1: number, y1: number, x2: number, y2: number) =>
    node.gridLines.push({ x1, y1, x2, y2, color: lineColor, widthPx: 1 })
  if (dt.outline) {
    line(left, L.headerTop, right, L.headerTop)
    line(left, bottom, right, bottom)
    line(left, L.headerTop, left, bottom)
    line(right, L.headerTop, right, bottom)
  }
  if (dt.horzBorder)
    for (let r = 0; r < model.series.length; r++)
      line(left, L.rowsTop + r * rowH, right, L.rowsTop + r * rowH)
  if (dt.vertBorder) {
    line(plotX, L.headerTop, plotX, bottom)
    for (let i = 1; i < nCols; i++) line(plotX + i * slotW, L.headerTop, plotX + i * slotW, bottom)
  }
  const fitCell = (text: string, cx: number, y: number) => {
    const w = measure(text, sizePx)

    const size = w > slotW * 0.95 ? Math.max(sizePx * ((slotW * 0.95) / w), 4) : sizePx
    node.labels.push({
      text,
      x: cx - (w * size) / sizePx / 2,
      y: y + (sizePx - size) * 0.6,
      fontSizePx: size,
      color: textColor,
    })
  }
  L.header?.forEach((text, i) => {
    if (i >= nCols) return
    const hdrH = L.rowsTop - L.headerTop
    fitCell(text, plotX + (colOf(i) + 0.5) * slotW, L.headerTop + (hdrH - sizePx * 1.2) / 2)
  })
  model.series.forEach((ser, si) => {
    const rowY = L.rowsTop + si * rowH
    const textY = rowY + (rowH - sizePx * 1.2) / 2
    let kx = left + sizePx * 0.3
    if (dt.showKeys) {

      const keyW = sizePx * DT_KEY_EM
      if (serKind(ser) === 'line') {
        const cy = rowY + rowH / 2
        node.polylines.push({
          points: [kx, cy, kx + keyW, cy],
          color: seriesColor(si),
          widthPx: L.lineWidthPx,
        })
        if (ser.marker)
          node.markers.push({ x: kx + keyW / 2, y: cy, r: sizePx * 0.28, color: seriesColor(si) })
      } else {
        node.swatches.push({
          x: kx,
          y: rowY + rowH / 2 - sizePx * 0.25,
          w: keyW,
          h: sizePx * 0.5,
          color: seriesColor(si),
        })
      }
      kx += sizePx * (DT_KEY_EM + 0.1)
    }

    const name = ser.name ?? `Series${(ser.paletteIdx ?? si) + 1}`
    node.labels.push({ text: name, x: kx, y: textY, fontSizePx: sizePx, color: textColor })
    const fmt = ser.valFmt ?? (ser.secondaryAxis ? model.valAxis2?.numFmt : model.valAxis?.numFmt)
    ser.values.forEach((v, i) => {
      if (v == null || i >= nCols) return
      fitCell(fmtDataLabel(v, fmt), plotX + (colOf(i) + 0.5) * slotW, textY)
    })
  })
}

function dataTableKeyW(
  model: ChartModel,
  dt: NonNullable<ChartModel['dataTable']>,
  sizePx: number,
  measure: (text: string, sizePx: number) => number,
): number {
  return (
    (dt.showKeys ? sizePx * (DT_KEY_EM + 0.1) : 0) +
    arrayMax(
      model.series.map((sr, si) =>
        measure(sr.name ?? `Series${(sr.paletteIdx ?? si) + 1}`, sizePx),
      ),
      0,
    ) +
    sizePx * 1.2
  )
}

function buildHBarNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media?: MediaResolver,
): ChartRenderNode | null {
  const pointFill = pointFillResolver(vp, media)
  const grouping = model.grouping ?? 'clustered'
  const stacked = grouping === 'stacked' || grouping === 'percentStacked'
  const node = emptyChartNode(id, sourceId, box)
  const hCats = displayCategories(model)

  const labelSizePx = ptToPx(model.valAxis?.labelSizePt ?? chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const valLabelsOff =
    !!model.valAxis?.hidden || !!model.valAxis?.tickLblHidden || !!model.valAxis?.tickLblGarbage
  const valNoReserve = !!model.valAxis?.hidden || !!model.valAxis?.tickLblHidden
  const catLabelSizePx = ptToPx(
    model.catAxis?.labelSizePt ?? model.valAxis?.labelSizePt ?? chartTextPt(model),
    vp.scale,
  )
  const catLabelColor = model.catAxis?.labelColor ?? labelColor
  const legendSizePx = ptToPx(
    model.legendPt ?? model.valAxis?.labelSizePt ?? chartTextPt(model),
    vp.scale,
  )
  const style = (sizePx: number): RunStyle => ({
    fontFamily: chartFont(model),
    fontSizePx: sizePx,
    bold: false,
    italic: false,
  })
  const measure = (text: string, sizePx: number) => metrics.measure(text, style(sizePx))
  const palette = chartPalette(model)
  const seriesColor = (i: number) =>
    model.series[i]?.color ?? palette[(model.series[i]?.paletteIdx ?? i) % palette.length]!

  const allVals = model.series.flatMap((s) => s.values.filter((v): v is number => v != null))
  if (!allVals.length) return null
  const catCount = arrayMax(
    model.series.map((s) => s.values.length),
    Math.max(model.categories.length, 1),
  )
  const catAbsTotals = Array.from({ length: catCount }, (_, i) =>
    model.series.reduce((a, s) => a + Math.abs(s.values[i] ?? 0), 0),
  )
  const valueAt = (si: number, i: number): number | null => {
    const v = model.series[si]?.values[i]
    if (v == null) return null
    if (grouping !== 'percentStacked') return v
    return (v / (catAbsTotals[i] || 1)) * 100
  }
  let dataMax: number
  let dataMin: number
  if (stacked) {
    const posSums = Array.from({ length: catCount }, (_, i) =>
      model.series.reduce((a, _s, si) => a + Math.max(valueAt(si, i) ?? 0, 0), 0),
    )
    const negSums = Array.from({ length: catCount }, (_, i) =>
      model.series.reduce((a, _s, si) => a + Math.min(valueAt(si, i) ?? 0, 0), 0),
    )
    dataMax = arrayMax(posSums, 0)
    dataMin = arrayMin(negSums, 0)
  } else {
    dataMax = arrayMax(allVals, 0)
    dataMin = arrayMin(allVals, 0)
  }

  if (grouping === 'percentStacked') {
    dataMax = 100
    dataMin = dataMin < 0 ? -100 : 0
  }

  const maxIntervalsH = Math.max(2, Math.min(8, Math.floor(box.w / (labelSizePx * 4.5))))
  const { min, max, ticks } = ppTicks(
    model.valAxis?.min ?? dataMin,
    model.valAxis?.max ?? dataMax,
    model.valAxis?.min == null && grouping !== 'percentStacked',
    model.valAxis?.max == null && grouping !== 'percentStacked',
    true,
    maxIntervalsH,
    false,
    model.valAxis?.majorUnit,
  )

  const pad = Math.max(4, box.w * 0.01)
  const legendPos = model.legendPos
  const legendH = legendPos === 't' || legendPos === 'b' ? legendSizePx * 1.6 : 0
  const catLabelsOff =
    !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden || !!model.catAxis?.tickLblGarbage

  const catNoReserve = !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden
  const catLabelW = catNoReserve
    ? 0
    : arrayMax(
        hCats.map((c) => measure(c, catLabelSizePx)),
        0,
      )

  const axisTitleStyle = (a: ChartModel['valAxis'], dflt: number): RunStyle => ({
    fontFamily: chartFont(model),
    fontSizePx: a?.titleSizePt ? ptToPx(a.titleSizePt, vp.scale) : dflt,
    bold: !!a?.titleBold,
    italic: !!a?.titleItalic,
  })
  const catTitleStyle = axisTitleStyle(model.catAxis, catLabelSizePx)
  const valTitleStyle = axisTitleStyle(model.valAxis, labelSizePx)
  const catTitleW =
    model.catAxis?.title && !model.catAxis.titleOverlay ? catTitleStyle.fontSizePx * 1.2 + 8 : 0
  const valTitleH =
    model.valAxis?.title && !model.valAxis.titleOverlay
      ? valTitleStyle.fontSizePx * 1.2 + labelSizePx * 0.4
      : 0

  const dt = model.dataTable
  const dtSizePx = dt ? ptToPx(dt.sizePt ?? chartTextPt(model), vp.scale) : 0
  const dtRowH = dtSizePx * DT_HBAR_ROW_EM
  const dtHeaderH = dt ? dtSizePx * DT_HBAR_HEADER_EM : 0
  const dtRows = dt ? model.series.length : 0
  const dtKeyW = dt ? dataTableKeyW(model, dt, dtSizePx, measure) : 0
  const plotX = pad + catTitleW + Math.max(Math.min(catLabelW, box.w * 0.35) + 8, dtKeyW)

  const valueAxisOnTop = !!model.catAxis?.reversed !== (model.valAxis?.crosses === 'max')
  const valRowH = labelSizePx * (valNoReserve ? (dt ? 0 : 0.5) : 2.0)
  const plotY =
    pad +
    (legendPos === 't' ? legendH + 4 : 0) +
    labelSizePx * 0.6 +
    (valueAxisOnTop ? valTitleH + valRowH : 0)

  const legendW =
    (legendPos === 'r' || legendPos === 'l' || legendPos === 'tr') &&
    !model.legendOverlay &&
    model.series.some((s) => s.name)
      ? legendSizePx * 0.5 +
        4 +
        arrayMax(
          model.series.map((s) => measure(s.name ?? '', legendSizePx)),
          0,
        ) +
        8
      : 0
  const plotR = box.w - pad - labelSizePx * 0.7 - legendW
  const plotB =
    box.h -
    pad -
    (valueAxisOnTop ? 0 : valTitleH + valRowH) -
    dtHeaderH -
    dtRows * dtRowH -
    (legendPos === 'b' ? legendH : 0)

  const L = model.plotLayout
  const plot = L
    ? {
        x: L.x * box.w,
        y: L.y * box.h,
        w: Math.max(L.w * box.w, 10),
        h: Math.max(L.h * box.h, 10),
      }
    : {
        x: plotX,
        y: plotY,
        w: Math.max(plotR - plotX, 10),
        h: Math.max(plotB - plotY, 10),
      }

  const rev = !!model.valAxis?.reversed
  const xOf = (v: number) => {
    const f = (v - min) / (max - min || 1)
    return plot.x + plot.w * (rev ? 1 - f : f)
  }

  const valueAxisY = valueAxisOnTop ? plot.y : plot.y + plot.h

  const gridColor = majorGridColor(model.valAxis, model)
  const tickLabels = ticks.map((t) => (grouping === 'percentStacked' ? `${fmtNum(t)}%` : fmtNum(t)))
  ticks.forEach((t, i) => {
    const x = xOf(t)
    if (gridColor && t !== min) {
      node.gridLines.push({
        x1: x,
        y1: plot.y,
        x2: x,
        y2: plot.y + plot.h,
        color: gridColor,
        ...(model.valAxis?.gridDash ? { dash: [4, 4] } : {}),
      })
    }
    if (valLabelsOff) return
    const text = tickLabels[i]!
    node.labels.push({
      text,
      x: x - measure(text, labelSizePx) / 2,
      y: valueAxisOnTop ? valueAxisY - labelSizePx * 1.95 : valueAxisY + labelSizePx * 0.75,
      fontSizePx: labelSizePx,
      color: labelColor,
    })
  })
  const axisColor = model.valAxis?.lineColor ?? model.catAxis?.lineColor ?? '#888888'
  const axisW = Math.max(1, ptToPx(1, vp.scale))
  if (!model.valAxis?.lineHidden)
    node.axisLines.push({
      x1: plot.x,
      y1: valueAxisY,
      x2: plot.x + plot.w,
      y2: valueAxisY,
      color: axisColor,
      widthPx: axisW,
    })
  if (!model.catAxis?.lineHidden)
    node.axisLines.push({
      x1: plot.x,
      y1: plot.y,
      x2: plot.x,
      y2: plot.y + plot.h,
      color: axisColor,
      widthPx: axisW,
    })

  if (model.valAxis?.title) {
    const a = model.valAxis
    const tw = metrics.measure(a.title!, valTitleStyle)
    node.labels.push({
      text: a.title!,
      x: plot.x + (plot.w - tw) / 2,
      y: valueAxisOnTop
        ? plot.y - valRowH - valTitleH
        : box.h - pad - (legendPos === 'b' ? legendH : 0) - valTitleStyle.fontSizePx * 1.2,
      fontSizePx: valTitleStyle.fontSizePx,
      color: a.titleColor ?? labelColor,
      ...(a.titleBold ? { bold: true } : {}),
      ...(a.titleItalic ? { italic: true } : {}),
    })
  }
  if (model.catAxis?.title) {
    const a = model.catAxis
    const tw = metrics.measure(a.title!, catTitleStyle)
    node.labels.push({
      text: a.title!,
      x: pad,
      y: plot.y + plot.h / 2 + tw / 2,
      fontSizePx: catTitleStyle.fontSizePx,
      color: a.titleColor ?? catLabelColor,
      ...(a.titleBold ? { bold: true } : {}),
      ...(a.titleItalic ? { italic: true } : {}),
      rotationDeg: -90,
    })
  }

  const n = Math.max(model.categories.length, 1)
  const slotH = plot.h / n
  const rowY = (i: number) => {
    const pos = model.catAxis?.reversed ? i : n - 1 - i
    return plot.y + pos * slotH
  }
  if (!catLabelsOff)
    hCats.forEach((cat, i) => {
      node.labels.push({
        text: cat,
        x: plot.x - 8 - measure(cat, catLabelSizePx),
        y: rowY(i) + slotH / 2 - catLabelSizePx * 0.55,
        fontSizePx: catLabelSizePx,
        color: catLabelColor,
      })
    })

  const gap = (model.gapWidthPct ?? 150) / 100
  const dlSize = model.dataLabelPt
    ? ptToPx(model.dataLabelPt, vp.scale)
    : model.defaultTextPt !== undefined
      ? ptToPx(model.defaultTextPt, vp.scale)
      : labelSizePx * 0.9
  const dLbl = (
    si: number,
    catIdx: number,
    x: number,
    yMid: number,
    v: number,
    inside: boolean,
  ) => {
    if (!(model.series[si]?.dataLabels ?? model.dataLabels)) return
    const text = composeDataLabel(model, si, catIdx, fmtDataLabel(v, labelFmt(model, si)))
    if (!text) return
    const ov = pointLabelOverride(model, si, catIdx)
    const size = ov?.sizePt ? ptToPx(ov.sizePt, vp.scale) : dlSize
    node.labels.push({
      text,
      x: inside ? x - measure(text, size) / 2 : x,
      y: yMid - size * 0.55,
      fontSizePx: size,
      color: inside ? '#FFFFFF' : (ov?.color ?? model.defaultTextColor ?? '#404040'),
      ...((ov?.text != null ? ov.bold : model.dataLabelBold) ? { bold: true } : {}),
      ...labelBoxOf(model, si, catIdx, measure(text, size)),
    })
  }
  if (stacked) {
    const barH = slotH / (1 + gap)
    for (let i = 0; i < n; i++) {
      const y = rowY(i) + (slotH - barH) / 2
      let posAcc = 0
      let negAcc = 0
      model.series.forEach((ser, si) => {
        const v = valueAt(si, i)
        if (v == null || v === 0) return
        const from = v > 0 ? posAcc : negAcc
        const to = from + v
        if (v > 0) posAcc = to
        else negAcc = to
        if (ser.noFill) return

        const xL = Math.min(xOf(from), xOf(to))
        const xR = Math.max(xOf(from), xOf(to))
        node.bars.push({
          x: xL,
          y,
          w: Math.max(xR - xL, 0.5),
          h: barH,
          color: ser.pointColors?.[i] ?? seriesColor(si),
          ...pointFill(ser.pointFills?.[i]),
        })
        dLbl(si, i, (xL + xR) / 2, y + barH / 2, ser.values[i]!, true)
      })
    }
  } else {
    const sCount = Math.max(model.series.length, 1)
    const ov = Math.max(-1, Math.min(1, (model.overlapPct ?? 0) / 100))
    const barH = slotH / (1 + (1 - ov) * (sCount - 1) + gap)
    const step = barH * (1 - ov)
    const groupH = barH + step * (sCount - 1)
    const base = Math.max(min, 0)
    model.series.forEach((ser, si) => {
      const color = seriesColor(si)
      ser.values.forEach((v, i) => {
        if (v == null || i >= n || ser.noFill) return

        const slotIdx = model.catAxis?.reversed ? si : sCount - 1 - si
        const y = rowY(i) + (slotH - groupH) / 2 + slotIdx * step
        const xL = Math.min(xOf(v), xOf(base))
        const xR = Math.max(xOf(v), xOf(base))
        node.bars.push({
          x: xL,
          y,
          w: Math.max(xR - xL, 0.5),
          h: barH,
          color: ser.pointColors?.[i] ?? color,
          ...pointFill(ser.pointFills?.[i]),
        })
        const lblText = composeDataLabel(model, si, i, fmtDataLabel(v, labelFmt(model, si)))

        const tipRight = v >= 0 !== rev
        dLbl(si, i, tipRight ? xR + 4 : xL - 4 - measure(lblText, dlSize), y + barH / 2, v, false)
      })
    })
  }

  if (dt && dtRows) {
    const top = plot.y + plot.h + (valueAxisOnTop ? 0 : valRowH)
    addDataTable(node, model, dt, {
      headerTop: top,
      rowsTop: top + dtHeaderH,
      rowH: dtRowH,
      sizePx: dtSizePx,
      left: plot.x - Math.min(dtKeyW, plot.x - pad),
      plotX: plot.x,
      plotW: plot.w,
      nCols: n,
      colOf: (i) => i,
      textColor: dt.textColor ?? catLabelColor,
      measure,
      seriesColor,
      lineWidthPx: Math.max(1.5, ptToPx(2.25, vp.scale)),
      header: hCats,
    })
  }

  addSeriesLegend(
    node,
    model,
    box,
    plot,
    legendSizePx,
    measure,
    pad,
    seriesColor,
    !model.catAxis?.reversed,
  )
  return node
}

function buildScatterNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const node = emptyChartNode(id, sourceId, box)
  const labelSizePx = ptToPx(model.valAxis?.labelSizePt ?? chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const yLabelsOff =
    !!model.valAxis?.hidden || !!model.valAxis?.tickLblHidden || !!model.valAxis?.tickLblGarbage
  const xLabelsOff =
    !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden || !!model.catAxis?.tickLblGarbage
  const style = (sizePx: number): RunStyle => ({
    fontFamily: chartFont(model),
    fontSizePx: sizePx,
    bold: false,
    italic: false,
  })
  const measure = (text: string, sizePx: number) => metrics.measure(text, style(sizePx))
  const palette = chartPalette(model)
  const seriesColor = (i: number) =>
    model.series[i]?.color ?? palette[(model.series[i]?.paletteIdx ?? i) % palette.length]!

  const points = model.series.map((s) =>
    s.values
      .map((y, i) => ({ x: s.xValues?.[i] ?? i + 1, y, i }))
      .filter((p): p is { x: number; y: number; i: number } => p.x != null && p.y != null),
  )
  const allX = points.flat().map((p) => p.x)
  const allY = points.flat().map((p) => p.y)
  if (!allY.length) return null

  const hasBubbles = model.series.some((s) => s.bubbleSizes?.length)
  const bubblePad = (lo: number, hi: number) =>
    hasBubbles ? ((hi - lo) * 0.25 * ((model.bubbleScale ?? 100) / 100)) / 2 : 0
  const xMin = arrayMin(allX, 0)
  const xMax = arrayMax(allX, 0)
  const yMin = arrayMin(allY, 0)
  const yMax = arrayMax(allY, 0)
  const xPad = bubblePad(xMin, xMax)
  const yPad = bubblePad(yMin, yMax)

  const xTicksR = ppTicks(
    model.catAxis?.min ?? xMin - (xMin < 0 ? xPad : 0),
    model.catAxis?.max ?? xMax + xPad,
    model.catAxis?.min == null,
    model.catAxis?.max == null,
    true,
  )
  const yTicksR = ppTicks(
    model.valAxis?.min ?? yMin - (yMin < 0 ? yPad : 0),
    model.valAxis?.max ?? yMax + yPad,
    model.valAxis?.min == null,
    model.valAxis?.max == null,
    true,
  )

  const pad = Math.max(4, box.w * 0.01)
  const legendPos = model.legendPos
  const legendH = legendPos === 't' || legendPos === 'b' ? labelSizePx * 1.6 : 0
  const yLabelW = arrayMax(
    yTicksR.ticks.map((t) => measure(fmtNum(t), labelSizePx)),
    0,
  )
  const plotX = pad + yLabelW + 10
  const plotY = pad + (legendPos === 't' ? legendH + 4 : 0) + labelSizePx * 0.6
  const plotR = box.w - pad - labelSizePx * 0.7
  const plotB = box.h - pad - labelSizePx * 1.5 - (legendPos === 'b' ? legendH : 0)
  const plot = {
    x: plotX,
    y: plotY,
    w: Math.max(plotR - plotX, 10),
    h: Math.max(plotB - plotY, 10),
  }

  const xOf = (v: number) =>
    plot.x + plot.w * ((v - xTicksR.min) / (xTicksR.max - xTicksR.min || 1))
  const yOf = (v: number) =>
    plot.y + plot.h * (1 - (v - yTicksR.min) / (yTicksR.max - yTicksR.min || 1))

  const yGrid = model.valAxis?.gridColor
  yTicksR.ticks.forEach((t) => {
    const y = yOf(t)
    if (yGrid && t !== yTicksR.min) {
      node.gridLines.push({
        x1: plot.x,
        y1: y,
        x2: plot.x + plot.w,
        y2: y,
        color: yGrid,
        ...(model.valAxis?.gridDash ? { dash: [4, 4] } : {}),
      })
    }
    if (yLabelsOff) return
    const text = fmtNum(t)
    node.labels.push({
      text,
      x: plot.x - 6 - measure(text, labelSizePx),
      y: y - labelSizePx * 0.55,
      fontSizePx: labelSizePx,
      color: labelColor,
    })
  })
  const xGrid = model.catAxis?.gridColor
  xTicksR.ticks.forEach((t) => {
    const x = xOf(t)
    if (xGrid && t !== xTicksR.min) {
      node.gridLines.push({
        x1: x,
        y1: plot.y,
        x2: x,
        y2: plot.y + plot.h,
        color: xGrid,
        ...(model.catAxis?.gridDash ? { dash: [4, 4] } : {}),
      })
    }
    if (xLabelsOff) return
    const text = fmtNum(t)
    node.labels.push({
      text,
      x: x - measure(text, labelSizePx) / 2,
      y: plot.y + plot.h + labelSizePx * 0.35,
      fontSizePx: labelSizePx,
      color: model.catAxis?.labelColor ?? labelColor,
    })
  })
  const axisColor = model.valAxis?.lineColor ?? model.catAxis?.lineColor ?? '#888888'
  const axisW = Math.max(1, ptToPx(1, vp.scale))
  if (!model.catAxis?.lineHidden)
    node.axisLines.push({
      x1: plot.x,
      y1: plot.y + plot.h,
      x2: plot.x + plot.w,
      y2: plot.y + plot.h,
      color: axisColor,
      widthPx: axisW,
    })
  if (!model.valAxis?.lineHidden)
    node.axisLines.push({
      x1: plot.x,
      y1: plot.y,
      x2: plot.x,
      y2: plot.y + plot.h,
      color: axisColor,
      widthPx: axisW,
    })

  const st = model.scatterStyle ?? 'lineMarker'
  const hasLine = st.startsWith('line') || st.startsWith('smooth')
  const smooth = st.startsWith('smooth')
  const defaultMarker = st !== 'line' && st !== 'smooth' && st !== 'none'
  const lineW = defaultLineWidthPx(model, vp.scale)
  const markerR = Math.max(2, ptToPx(3, vp.scale))

  const maxBubbleSize = Math.max(
    ...model.series.flatMap((s) => (s.bubbleSizes ?? []).map((v) => Math.abs(v ?? 0))),
    0,
  )
  const maxBubbleR = (Math.min(plot.w, plot.h) * 0.25 * ((model.bubbleScale ?? 100) / 100)) / 2
  model.series.forEach((ser, si) => {
    const color = seriesColor(si)
    const pts = points[si]!
    const bubbles = ser.bubbleSizes
    const showMarker = ser.marker ?? defaultMarker
    const flat: number[] = []
    pts.forEach((p) => {
      const x = xOf(p.x)
      const y = yOf(p.y)
      flat.push(x, y)
      if (bubbles?.length && maxBubbleSize > 0) {
        const size = Math.abs(bubbles[p.i] ?? 0)
        if (size > 0)
          node.markers.push({
            x,
            y,
            r:
              maxBubbleR *
              (model.bubbleSizeIsWidth ? size / maxBubbleSize : Math.sqrt(size / maxBubbleSize)),
            color,
          })
      } else if (showMarker) node.markers.push({ x, y, r: markerR, color })
      const cellLab = ser.pointLabels?.[p.i]
      if (cellLab) {

        const size = Math.abs(bubbles?.[p.i] ?? 0)
        const r =
          bubbles?.length && maxBubbleSize > 0 && size > 0
            ? maxBubbleR *
              (model.bubbleSizeIsWidth ? size / maxBubbleSize : Math.sqrt(size / maxBubbleSize))
            : markerR
        node.labels.push({
          text: cellLab,
          x: x + r + 4,
          y: y - labelSizePx * 0.55,
          fontSizePx: labelSizePx * 0.9,
          color: model.defaultTextColor ?? '#404040',
        })
      }
      const text =
        (ser.dataLabels ?? model.dataLabels)
          ? composeDataLabel(model, si, p.i, fmtNum(round12(p.y)))
          : ''
      if (text) {
        node.labels.push({
          text,
          x: x - measure(text, labelSizePx * 0.9) / 2,
          y: y - labelSizePx * 1.3,
          fontSizePx: labelSizePx * 0.9,
          color: model.defaultTextColor ?? '#404040',
        })
      }
    })
    if (hasLine && !bubbles?.length && flat.length >= 4) {
      node.polylines.push({
        points: flat,
        color,
        widthPx: lineW,
        ...(smooth || ser.smooth ? { smooth: true } : {}),
      })
    }
  })

  addSeriesLegend(node, model, box, plot, labelSizePx, measure, pad, seriesColor)
  return node
}

function buildFunnelNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const vals = model.series[0]?.values
  if (!vals?.length) return null
  const maxVal = arrayMax(vals.map((v) => Math.abs(v ?? 0)))
  if (maxVal <= 0) return null
  const node = emptyChartNode(id, sourceId, box)

  const labelSizePx = ptToPx(chartTextPt(model), vp.scale) * 0.9
  const style: RunStyle = {
    fontFamily: chartFont(model),
    fontSizePx: labelSizePx,
    bold: false,
    italic: false,
  }
  const measure = (text: string) => metrics.measure(text, style)
  const color = model.series[0]!.color ?? chartPalette(model)[0]!
  const pad = Math.max(6, Math.min(box.w, box.h) * 0.03)

  const labelW = arrayMax(
    model.categories.map((c) => measure(c)),
    0,
  )
  const plotX = pad + labelW + labelSizePx
  const plotW = box.w - plotX - pad
  const plotH = box.h - pad * 2
  const n = vals.length
  const slotH = plotH / n
  const gapFrac = (model.gapWidthPct ?? 6) / 100
  const barH = slotH / (1 + gapFrac)
  vals.forEach((v, i) => {
    const y = pad + i * slotH + (slotH - barH) / 2
    const cat = model.categories[i] ?? ''
    if (cat) {
      node.labels.push({
        text: cat,
        x: pad + labelW - measure(cat),
        y: y + barH / 2 - labelSizePx * 0.6,
        fontSizePx: labelSizePx,
        color: '#595959',
      })
    }
    if (v == null || v <= 0) return
    const w = (plotW * v) / maxVal
    node.bars.push({ x: plotX + (plotW - w) / 2, y, w, h: barH, color })
  })
  return node
}

function buildSunburstNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const sb = model.sunburst
  if (!sb) return null
  const node = emptyChartNode(id, sourceId, box)
  node.wedges = []

  interface TNode {
    label: string
    depth: number
    value: number
    children: TNode[]
    point?: number
  }
  const root: TNode = { label: '', depth: 0, value: 0, children: [] }
  const depth = sb.levels.length
  const n = sb.sizes.length
  for (let i = 0; i < n; i++) {
    const size = Math.abs(sb.sizes[i] ?? 0)
    if (size <= 0) continue
    let cur = root
    for (let d = 0; d < depth; d++) {
      const label = sb.levels[depth - 1 - d]?.[i] ?? ''
      if (!label) break

      let child = cur.children.find((c) => c.label === label)
      if (!child) {
        child = { label, depth: d + 1, value: 0, children: [] }
        cur.children.push(child)
      }
      child.value += size
      cur = child
    }
    cur.point ??= i
    cur.value ||= size
  }
  if (root.children.length === 0) return null
  root.value = root.children.reduce((a, c) => a + c.value, 0)

  const sortRec = (t: TNode) => {
    t.children.sort((a, b) => b.value - a.value)
    t.children.forEach(sortRec)
  }
  sortRec(root)

  const labelSizePx = ptToPx(chartTextPt(model), vp.scale) * 0.8
  const style: RunStyle = {
    fontFamily: chartFont(model),
    fontSizePx: labelSizePx,
    bold: false,
    italic: false,
  }
  const measure = (text: string) => metrics.measure(text, style)
  const palette = chartPalette(model)

  const rootColors = new Map<string, string>()
  const rootLvl = sb.levels[depth - 1] ?? []
  for (const label of rootLvl) {
    if (label && !rootColors.has(label))
      rootColors.set(label, palette[rootColors.size % palette.length]!)
  }

  const pad = Math.max(4, Math.min(box.w, box.h) * 0.02)
  const R = Math.max(Math.min(box.w, box.h) / 2 - pad, 5)
  const cx = box.w / 2
  const cy = box.h / 2
  const maxDepth = (t: TNode): number => Math.max(t.depth, ...t.children.map(maxDepth))
  const rings = Math.max(maxDepth(root), 1)
  const holeR = R * 0.2
  const ringT = (R - holeR) / rings

  const drawNode = (t: TNode, startDeg: number, sweepDeg: number, color: string) => {
    const override = t.point != null ? sb.pointColors?.[t.point] : undefined
    const fill = override ?? color

    if (!(override != null && /^#[0-9A-F]{6}00$/i.test(override))) {
      node.wedges!.push({
        cx,
        cy,
        innerR: holeR + (t.depth - 1) * ringT,
        outerR: holeR + t.depth * ringT,
        startDeg,
        sweepDeg,
        color: fill,
      })
      const midR = holeR + (t.depth - 0.5) * ringT
      const midDeg = startDeg + sweepDeg / 2
      const w = measure(t.label)
      const arcLen = (Math.abs(sweepDeg) / 360) * 2 * Math.PI * midR
      if (t.label && w < arcLen * 0.9 && labelSizePx < ringT * 0.9) {

        let rot = midDeg + 90
        while (rot > 90) rot -= 180
        while (rot < -90) rot += 180
        const rad = (rot * Math.PI) / 180
        const px = cx + midR * Math.cos((midDeg * Math.PI) / 180)
        const py = cy + midR * Math.sin((midDeg * Math.PI) / 180)
        node.labels.push({
          text: t.label,
          x: px - (w / 2) * Math.cos(rad) + (labelSizePx / 2) * Math.sin(rad),
          y: py - (w / 2) * Math.sin(rad) - (labelSizePx / 2) * Math.cos(rad),
          fontSizePx: labelSizePx,
          color: '#FFFFFF',
          rotationDeg: rot,
        })
      }
    }
    let a = startDeg
    for (const c of t.children) {
      const s = (c.value / t.value) * sweepDeg
      drawNode(c, a, s, t.depth === 0 ? (rootColors.get(c.label) ?? palette[0]!) : fill)
      a += s
    }
  }
  let a = -90
  for (const c of root.children) {
    const s = (c.value / root.value) * 360
    drawNode(c, a, s, rootColors.get(c.label) ?? palette[0]!)
    a += s
  }
  return node
}

function buildRadarNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const n = arrayMax(
    model.series.map((s) => s.values.length),
    model.categories.length,
  )
  if (n < 3) return null
  const allVals = model.series.flatMap((s) => s.values.filter((v): v is number => v != null))
  if (!allVals.length) return null
  const node = emptyChartNode(id, sourceId, box)

  const labelSizePx = ptToPx(model.valAxis?.labelSizePt ?? chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const catLabelColor = model.catAxis?.labelColor ?? labelColor
  const style = (sizePx: number): RunStyle => ({
    fontFamily: chartFont(model),
    fontSizePx: sizePx,
    bold: false,
    italic: false,
  })
  const measure = (text: string, sizePx: number) => metrics.measure(text, style(sizePx))
  const palette = chartPalette(model)
  const seriesColor = (i: number) =>
    model.series[i]?.color ?? palette[(model.series[i]?.paletteIdx ?? i) % palette.length]!

  const { min, max, ticks } = ppTicks(
    model.valAxis?.min ?? arrayMin(allVals, 0),
    model.valAxis?.max ?? arrayMax(allVals, 0),
    model.valAxis?.min == null,
    model.valAxis?.max == null,
    true,
  )

  const pad = Math.max(6, Math.min(box.w, box.h) * 0.03)
  const legendPos = model.legendPos
  const legendH = legendPos === 't' || legendPos === 'b' ? labelSizePx * 1.6 : 0
  const maxCatW = arrayMax(
    model.categories.map((c) => measure(c, labelSizePx)),
    0,
  )
  const sideLegendW =
    legendPos === 'l' || legendPos === 'r' || legendPos === 'tr'
      ? arrayMax(
          model.series.map((s) => measure(s.name ?? '', labelSizePx)),
          0,
        ) +
        labelSizePx * 2.2
      : 0
  const plotW = box.w - pad * 2 - sideLegendW - maxCatW * 2
  const plotH = box.h - pad * 2 - legendH - labelSizePx * 2.4
  const R = Math.max(Math.min(plotW, plotH) / 2, 5)
  const cx = pad + maxCatW + plotW / 2 + (legendPos === 'l' ? sideLegendW : 0)
  const cy = pad + labelSizePx * 1.2 + (legendPos === 't' ? legendH : 0) + plotH / 2
  const plot = { x: cx - R, y: cy - R, w: R * 2, h: R * 2 }

  const angleOf = (i: number) => -Math.PI / 2 + (i / n) * Math.PI * 2
  const rOf = (v: number) => (R * (v - min)) / (max - min || 1)
  const ptAt = (i: number, v: number): [number, number] => {
    const a = angleOf(i)
    const r = rOf(v)
    return [cx + Math.cos(a) * r, cy + Math.sin(a) * r]
  }

  const gridColor = model.valAxis?.gridColor ?? '#D9D9D9'
  for (const t of ticks) {
    if (t === min) continue
    const ring: number[] = []
    for (let i = 0; i < n; i++) ring.push(...ptAt(i, t))
    node.polylines.push({ points: ring, color: gridColor, widthPx: 1, closed: true })
  }
  for (let i = 0; i < n; i++) {
    const [x, y] = ptAt(i, max)
    node.gridLines.push({ x1: cx, y1: cy, x2: x, y2: y, color: gridColor })
  }

  for (const t of ticks) {
    const [x, y] = ptAt(0, t)
    const text = fmtNum(t)
    node.labels.push({
      text,
      x: x - measure(text, labelSizePx) - 4,
      y: y - labelSizePx * 0.55,
      fontSizePx: labelSizePx * 0.9,
      color: labelColor,
    })
  }

  model.categories.forEach((cat, i) => {
    const a = angleOf(i)
    const lx = cx + Math.cos(a) * (R + labelSizePx * 0.5)
    const ly = cy + Math.sin(a) * (R + labelSizePx * 0.5)
    const w = measure(cat, labelSizePx)
    const alignX = Math.cos(a) > 0.3 ? lx : Math.cos(a) < -0.3 ? lx - w : lx - w / 2
    const alignY =
      Math.sin(a) > 0.3 ? ly : Math.sin(a) < -0.3 ? ly - labelSizePx : ly - labelSizePx * 0.55
    node.labels.push({
      text: cat,
      x: alignX,
      y: alignY,
      fontSizePx: labelSizePx,
      color: catLabelColor,
    })
  })

  const filled = model.radarStyle === 'filled'
  const markerDefault = model.radarStyle === 'marker'
  const lineW = Math.max(1.5, ptToPx(1.5, vp.scale))
  const markerR = Math.max(2, ptToPx(3, vp.scale))
  model.series.forEach((ser, si) => {
    const color = seriesColor(si)
    const flat: number[] = []
    for (let i = 0; i < n; i++) {
      const v = ser.values[i]
      if (v == null) continue
      const [x, y] = ptAt(i, v)
      flat.push(x, y)
      if (ser.marker ?? markerDefault) node.markers.push({ x, y, r: markerR, color })
    }
    if (flat.length >= 6) {
      node.polylines.push({
        points: flat,
        color,
        widthPx: lineW,
        closed: true,
        ...(filled ? { fill: withAlpha(color, 0.4) } : {}),
      })
    }
  })

  addSeriesLegend(node, model, box, plot, labelSizePx, measure, pad, seriesColor)
  return node
}

function emptyChartNode(id: string, sourceId: string, box: PlacedBox): ChartRenderNode {
  return {
    id,
    type: 'chart',
    box,
    sourceId,
    gridLines: [],
    axisLines: [],
    labels: [],
    bars: [],
    polylines: [],
    markers: [],
    swatches: [],
  }
}

function addSeriesLegend(
  node: ChartRenderNode,
  model: ChartModel,
  box: PlacedBox,
  plot: { x: number; y: number; w: number; h: number },
  labelSizePx: number,
  measure: (text: string, sizePx: number) => number,
  pad: number,
  seriesColor: (i: number) => string,
  reverse = false,
): void {
  const legendPos = model.legendPos
  if (!legendPos || !model.series.some((s) => s.name)) return
  const sw = labelSizePx * 0.5
  const items = (model.legendOrder ?? model.series.map((_, i) => i)).map((i) => ({
    label: model.series[i]?.name ?? '',
    color: seriesColor(i),
  }))
  if (reverse && !model.legendOrder) items.reverse()
  const itemWs = items.map((it) => sw + 4 + measure(it.label, labelSizePx) + labelSizePx * 0.5)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  if (legendPos === 't' || legendPos === 'b') {
    const total = itemWs.reduce((a, b) => a + b, 0)
    let x = Math.max((box.w - total) / 2, pad)
    const y = legendPos === 't' ? pad : box.h - pad - labelSizePx * 1.2
    items.forEach((it, i) => {
      node.swatches.push({
        x,
        y: y + labelSizePx * 0.3,
        w: sw,
        h: labelSizePx * 0.5,
        color: it.color,
      })
      node.labels.push({
        text: it.label,
        x: x + sw + 4,
        y,
        fontSizePx: labelSizePx,
        color: model.legendColor ?? labelColor,
      })
      x += itemWs[i]!
    })
  } else {
    let y = plot.y
    const x = plot.x + plot.w + 8
    items.forEach((it) => {
      node.swatches.push({
        x,
        y: y + labelSizePx * 0.3,
        w: sw,
        h: labelSizePx * 0.5,
        color: it.color,
      })
      node.labels.push({
        text: it.label,
        x: x + sw + 4,
        y,
        fontSizePx: labelSizePx,
        color: model.legendColor ?? labelColor,
      })
      y += labelSizePx * 1.5
    })
  }
}

function withAlpha(hex: string, alpha: number): string {
  const t = (hex ?? '').trim()
  const m = /^#([0-9a-fA-F]{6})/.exec(t)
  if (!m) return t
  const v = parseInt(m[1]!, 16)
  return `rgba(${(v >> 16) & 255}, ${(v >> 8) & 255}, ${v & 255}, ${alpha})`
}

function ppTicks(
  rawMin: number,
  rawMax: number,
  autoMin: boolean,
  autoMax: boolean,

  legacy = false,

  maxIntervals?: number,

  noHeadroom = false,

  majorUnit?: number,
): { min: number; max: number; ticks: number[] } {
  let lo = autoMin ? Math.min(rawMin, 0) : rawMin
  let hi = rawMax
  if (hi <= lo) hi = lo + 1

  const span0 = hi - lo
  const hiT = autoMax && hi > 0 && !noHeadroom ? hi + span0 * 0.05 : hi
  const loT = autoMin && lo < 0 ? lo - span0 * 0.05 : lo

  const unit = majorUnit && (hiT - loT) / majorUnit <= 200 ? majorUnit : undefined
  let step = unit ?? (legacy ? ppUnitLegacy((hiT - loT) / 8) : ppUnit(hiT - loT))
  if (maxIntervals && !unit) {
    while (Math.ceil((hiT - loT) / step) > maxIntervals) step = ppUnitUp(step)
  }
  if (autoMin) lo = Math.floor(loT / step) * step
  if (autoMax) hi = Math.ceil(hiT / step) * step
  const ticks: number[] = []
  for (let v = lo; v <= hi + step * 1e-6; v += step) ticks.push(round12(v))
  return { min: lo, max: hi, ticks }
}

export function logTicks(
  posDataMin: number,
  dataMax: number,
  explicitMin: number | undefined,
  explicitMax: number | undefined,
  base: number,
): { min: number; max: number; ticks: number[] } {

  const lg = (v: number) => Math.log(v) / Math.log(base)

  let lo =
    explicitMin && explicitMin > 0
      ? explicitMin
      : base **
        Math.floor(lg(Number.isFinite(posDataMin) && posDataMin > 0 ? posDataMin : 1) + 1e-9)
  if (!Number.isFinite(lo) || lo <= 0) lo = base
  let hi =
    explicitMax && explicitMax > lo && Number.isFinite(explicitMax)
      ? explicitMax
      : base ** Math.ceil(lg(Math.max(dataMax, lo * base)) - 1e-9)
  if (!Number.isFinite(hi) || hi <= lo) hi = Math.min(lo * base, Number.MAX_VALUE)
  if (!Number.isFinite(hi)) hi = Number.MAX_VALUE
  const ticks: number[] = []
  if (Math.abs(lg(lo) - Math.round(lg(lo))) > 1e-9) ticks.push(lo)

  const cap = Math.min(hi * (1 + 1e-9), Number.MAX_VALUE)
  for (let e = Math.ceil(lg(lo) - 1e-9); base ** e <= cap && ticks.length < MAX_LOG_TICKS; e++) {
    const v = base ** e

    if (!Number.isFinite(v)) break
    const tick = round12(v)
    if (!Number.isFinite(tick)) break
    ticks.push(tick)
  }

  if (!ticks.length) ticks.push(lo)
  return { min: lo, max: hi, ticks }
}

const MAX_LOG_TICKS = 200

export function logMinors(min: number, max: number, base: number): number[] {
  const out: number[] = []

  if (!Number.isFinite(min) || !Number.isFinite(max) || min <= 0 || max <= min) return out
  const e0 = Math.floor(Math.log(min) / Math.log(base) + 1e-9)
  for (let e = e0; base ** e < max && out.length < MAX_LOG_TICKS * base; e++)
    for (let k = 2; k < base; k++) {
      const v = k * base ** e
      if (v > min * (1 + 1e-9) && v < max * (1 - 1e-9)) out.push(round12(v))
    }
  return out
}

function ppUnitLegacy(x: number): number {
  const exp = Math.floor(Math.log10(Math.max(x, 1e-12)))
  const f = x / 10 ** exp
  const nf = f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10
  return nf * 10 ** exp
}

function ppUnit(range: number): number {
  const p = 10 ** Math.floor(Math.log10(Math.max(range, 1e-12)))
  const ratio = range / p
  return ratio >= 5 ? p : ratio >= 2 ? p / 2 : p / 5
}

function ppUnitUp(s: number): number {
  const exp = Math.floor(Math.log10(Math.max(s, 1e-12)))
  const f = s / 10 ** exp
  return (f < 1.5 ? 2 : f < 3.5 ? 5 : 10) * 10 ** exp
}

function round12(v: number): number {
  return Math.round(v * 1e12) / 1e12
}

function labelFmt(model: ChartModel, si: number): string | undefined {
  return model.series[si]?.dataLabelFmt ?? model.dataLabelFmt ?? model.series[si]?.valFmt
}

function labelBoxOf(
  model: ChartModel,
  si: number,
  catIdx: number,
  textW: number,
): { fill?: string; stroke?: string; w?: number } {
  const s = model.series[si]
  const ov = s?.dLblOverrides?.find((o) => o.idx === catIdx)

  const fill = ov && ov.fill !== undefined ? ov.fill : s?.dataLabelFill
  const stroke = ov && ov.border !== undefined ? ov.border : s?.dataLabelBorder
  if (!fill && !stroke) return {}
  return { ...(fill ? { fill } : {}), ...(stroke ? { stroke } : {}), w: textW }
}

function composeDataLabel(
  model: ChartModel,
  si: number,
  catIdx: number,
  valueText: string,
): string {
  const ov = pointLabelOverride(model, si, catIdx)
  if (ov?.hidden) return ''
  if (ov?.text != null) return ov.text
  const parts: string[] = []
  if (ov ? ov.ser : model.dataLabelSerName) parts.push(model.series[si]?.name ?? '')
  if (ov ? ov.cat : model.dataLabelCatName) parts.push(model.categories?.[catIdx] ?? '')
  if (ov ? ov.val || ov.pct : !model.dataLabelNoValue) parts.push(valueText)
  return parts.filter(Boolean).join(', ')
}

function pointLabelOverride(model: ChartModel, si: number, idx: number) {
  const ser = model.series[si]
  const ov = ser?.dLblOverrides?.find((o) => o.idx === idx)
  if (ov) return ov
  return ser?.dLblOnlyPoints ? { idx, hidden: true } : undefined
}

function fmtDataLabel(v: number, code: string | undefined): string {

  if (!code) return String(round12(v))
  const m = /^([#,0]*0)(?:\.(0+))?(%?)(?:;.*)?$/.exec(code.replace(/"[^"]*"/g, '').trim())
  if (!m) return fmtNum(round12(v))
  const dec = m[2]?.length ?? 0
  const pct = m[3] === '%'
  const scaled = pct ? v * 100 : v
  const text = m[1]!.includes(',')
    ? Number(scaled.toFixed(dec)).toLocaleString('en-US', {
        minimumFractionDigits: dec,
        maximumFractionDigits: dec,
      })
    : scaled.toFixed(dec)
  return pct ? `${text}%` : text
}

function fmtNum(v: number): string {
  if (v === 0) return '0'
  if (Number.isInteger(v)) return v.toLocaleString('en-US')
  return String(v)
}
