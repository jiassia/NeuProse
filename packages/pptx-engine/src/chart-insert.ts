import type { EmuRect, Slide } from './types'
import {
  creationIdXml,
  escapeXmlAttr,
  escapeXmlText,
  hasContentTypeOverride,
  maxRelationshipIdNumber,
} from './xml-utils'
import { relsPathFor, resolveTarget } from './zip'
import { appendRawElements, type OpenedPptx } from './index'
import { nextCNvPrId } from './insert'
import {
  CHART_WORKBOOK_REL_TYPE,
  XLSX_CONTENT_TYPE,
  chartWorkbookXlsx,
  colLetter,
} from './chart-workbook'
import { ensureDefaultContentType } from './media-insert'
import { appendRelationship } from './notes'
import { removeRelationshipAndCollectOwnedTarget } from './resource-cleanup'
import { szAttr } from './generate'

export type NewChartKind =
  | 'bar'
  | 'barStacked'

  | 'barPercentStacked'
  | 'line'
  | 'area'
  | 'pie'
  | 'doughnut'
  | 'scatter'
  | 'radar'

  | 'comboBarLine'

  | 'pie3D'

  | 'bar3D'

export interface ChartStyleOptions {

  textColor?: string

  fontSizePt?: number

  fontFamily?: string

  legendPos?: 'b' | 't' | 'r' | 'l' | 'none'

  dataLabels?: boolean

  gridlines?: boolean
  catAxisTitle?: string
  valAxisTitle?: string

  categoryAxisReversed?: boolean

  valueAxisCrosses?: 'autoZero' | 'min' | 'max'

  gapWidthPct?: number
}

export interface NewChartOptions extends ChartStyleOptions {
  kind: NewChartKind
  title?: string
  categories: string[]
  series: Array<{ name: string; values: number[] }>
  offset: EmuRect

  barDir?: 'col' | 'bar'

  pointColors?: Array<Array<string | undefined> | undefined>

  colorScheme?: string[]

  holeSizePct?: number

  valueAxisMin?: number
  valueAxisMax?: number
}

export function validateChartAxisBounds(
  opts: Pick<NewChartOptions, 'kind' | 'valueAxisMin' | 'valueAxisMax'>,
): void {
  for (const field of ['valueAxisMin', 'valueAxisMax'] as const) {
    const value = opts[field]
    if (value !== undefined && (typeof value !== 'number' || !Number.isFinite(value)))
      throw new RangeError(`Chart ${field} must be a finite number.`)
  }
  if (
    opts.valueAxisMin !== undefined &&
    opts.valueAxisMax !== undefined &&
    opts.valueAxisMin >= opts.valueAxisMax
  )
    throw new RangeError('Chart valueAxisMin must be below valueAxisMax.')
  if (
    (opts.valueAxisMin !== undefined || opts.valueAxisMax !== undefined) &&
    ['pie', 'doughnut', 'pie3D'].includes(opts.kind)
  )
    throw new RangeError(`Chart kind ${opts.kind} has no value axis for explicit bounds.`)
}

export function validateChartTextColor(opts: Pick<ChartStyleOptions, 'textColor'>): void {
  if (
    opts.textColor !== undefined &&
    (typeof opts.textColor !== 'string' ||
      !/^#[A-Fa-f0-9]{6}(?:[A-Fa-f0-9]{2})?$/.test(opts.textColor))
  )
    throw new RangeError('Chart textColor must be #RRGGBB or #RRGGBBAA.')
}

export function validateChartTextFont(
  opts: Pick<ChartStyleOptions, 'fontSizePt' | 'fontFamily'>,
): void {
  if (
    opts.fontSizePt !== undefined &&
    (typeof opts.fontSizePt !== 'number' ||
      !Number.isFinite(opts.fontSizePt) ||
      opts.fontSizePt < 1 ||
      opts.fontSizePt > 4000)
  )
    throw new RangeError('Chart fontSizePt must be a finite number between 1 and 4000.')
  const family = opts.fontFamily
  if (
    family !== undefined &&
    (typeof family !== 'string' ||
      family.length < 1 ||
      family.length > 256 ||
      !family.trim() ||
      [...family].some((character) => {
        const code = character.charCodeAt(0)
        return code <= 0x1f || (code >= 0x7f && code <= 0x9f)
      }))
  )
    throw new RangeError(
      'Chart fontFamily must be nonblank, at most 256 characters and contain no control characters.',
    )
}

export function validateChartAxisDirection(
  opts: Pick<NewChartOptions, 'kind' | 'categoryAxisReversed' | 'valueAxisCrosses'>,
): void {
  if (opts.categoryAxisReversed !== undefined && typeof opts.categoryAxisReversed !== 'boolean')
    throw new RangeError('Chart categoryAxisReversed must be a boolean.')
  if (
    opts.valueAxisCrosses !== undefined &&
    !['autoZero', 'min', 'max'].includes(opts.valueAxisCrosses)
  )
    throw new RangeError('Chart valueAxisCrosses must be autoZero, min or max.')
  const axisless = ['pie', 'doughnut', 'pie3D'].includes(opts.kind)
  if (opts.categoryAxisReversed !== undefined && (axisless || opts.kind === 'scatter'))
    throw new RangeError(`Chart kind ${opts.kind} has no category axis for an explicit direction.`)
  if (opts.valueAxisCrosses !== undefined && axisless)
    throw new RangeError(`Chart kind ${opts.kind} has no value axis for an explicit crossing.`)
}

function chartTextPropertiesXml({
  textColor,
  fontSizePt,
  fontFamily,
}: Pick<ChartStyleOptions, 'textColor' | 'fontSizePt' | 'fontFamily'>): string {
  if (textColor === undefined && fontSizePt === undefined && fontFamily === undefined) return ''
  const color = textColor?.slice(1, 7).toUpperCase()
  const alpha = textColor?.length === 9 ? Number.parseInt(textColor.slice(7), 16) : 255
  const alphaXml = alpha < 255 ? `<a:alpha val="${Math.round((alpha * 100000) / 255)}"/>` : ''
  const colorXml =
    textColor !== undefined
      ? `<a:solidFill><a:srgbClr val="${color}">${alphaXml}</a:srgbClr></a:solidFill>`
      : ''
  const familyXml =
    fontFamily !== undefined
      ? ['latin', 'ea', 'cs']
          .map((script) => `<a:${script} typeface="${escapeXmlAttr(fontFamily)}"/>`)
          .join('')
      : ''
  return (
    '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>' +
    `<a:defRPr${fontSizePt !== undefined ? ` sz="${szAttr(fontSizePt)}"` : ''}>${colorXml}${familyXml}` +
    '</a:defRPr></a:pPr></a:p></c:txPr>'
  )
}

const CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
const CHART_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart'
const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

function strCacheXml(values: string[], f: string): string {
  return (
    `<c:strRef><c:f>${escapeXmlText(f)}</c:f><c:strCache><c:ptCount val="${values.length}"/>` +
    values
      .map((v, i) => (v === '' ? '' : `<c:pt idx="${i}"><c:v>${escapeXmlText(v)}</c:v></c:pt>`))
      .join('') +
    '</c:strCache></c:strRef>'
  )
}

function numCacheXml(values: (number | null | undefined)[], f: string): string {
  return (
    `<c:numRef><c:f>${escapeXmlText(f)}</c:f><c:numCache><c:formatCode>General</c:formatCode>` +
    `<c:ptCount val="${values.length}"/>` +
    values
      .map((v, i) =>
        v == null || !Number.isFinite(v) ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`,
      )
      .join('') +
    '</c:numCache></c:numRef>'
  )
}

const DLBLS_XML =
  '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/>' +
  '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'

function axTitleXml(text: string, vertical: boolean): string {
  return (
    '<c:title><c:tx><c:rich>' +
    `<a:bodyPr${vertical ? ' rot="-5400000" vert="horz"' : ''}/><a:lstStyle/>` +
    `<a:p><a:r><a:t>${escapeXmlText(text)}</a:t></a:r></a:p>` +
    '</c:rich></c:tx><c:overlay val="0"/></c:title>'
  )
}

function scatterXValues(categories: string[]): number[] {
  return categories.map((c, i) => {
    const v = Number(c)
    return c.trim() !== '' && Number.isFinite(v) ? v : i + 1
  })
}

export function buildChartSpaceXml(opts: NewChartOptions, externalDataRId?: string): string {
  validateChartAxisBounds(opts)
  validateChartTextColor(opts)
  validateChartTextFont(opts)
  validateChartAxisDirection(opts)
  const categoryAxisScaling = `<c:scaling><c:orientation val="${opts.categoryAxisReversed ? 'maxMin' : 'minMax'}"/></c:scaling>`
  const valueAxisCrossing =
    opts.valueAxisCrosses !== undefined ? `<c:crosses val="${opts.valueAxisCrosses}"/>` : ''
  const valueAxisScaling =
    '<c:scaling><c:orientation val="minMax"/>' +
    (opts.valueAxisMax !== undefined ? `<c:max val="${opts.valueAxisMax}"/>` : '') +
    (opts.valueAxisMin !== undefined ? `<c:min val="${opts.valueAxisMin}"/>` : '') +
    '</c:scaling>'
  const rows = opts.categories.length
  const dLbls = opts.dataLabels ? DLBLS_XML : ''
  const grid = opts.gridlines ? '<c:majorGridlines/>' : ''
  const catTitle = opts.catAxisTitle ? axTitleXml(opts.catAxisTitle, false) : ''
  const valTitle = opts.valAxisTitle ? axTitleXml(opts.valAxisTitle, true) : ''
  const gapWidth =
    opts.gapWidthPct != null ? `<c:gapWidth val="${Math.round(opts.gapWidthPct)}"/>` : ''

  const txXml = (name: string, i: number) =>
    name === '' ? '' : `<c:tx>${strCacheXml([name], `Sheet1!$${colLetter(i)}$1`)}</c:tx>`
  const catXml = opts.categories.some((c) => c !== '')
    ? `<c:cat>${strCacheXml(opts.categories, `Sheet1!$A$2:$A$${rows + 1}`)}</c:cat>`
    : ''

  const dPtXml = (i: number): string => {
    const colors = opts.pointColors?.[i]
    if (!colors) return ''
    let out = ''
    colors.forEach((c, pi) => {
      if (!c) return
      const hex = c.replace('#', '').toUpperCase()
      out +=
        `<c:dPt><c:idx val="${pi}"/><c:bubble3D val="0"/>` +
        `<c:spPr><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></c:spPr></c:dPt>`
    })
    return out
  }

  const serXml = (ser: { name: string; values: number[] }, i: number): string => {
    const col = colLetter(i)
    return (
      `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>` +
      txXml(ser.name, i) +
      dPtXml(i) +
      catXml +
      `<c:val>${numCacheXml(ser.values.slice(0, rows), `Sheet1!$${col}$2:$${col}$${rows + 1}`)}</c:val>` +
      '</c:ser>'
    )
  }
  const sers = opts.series.map(serXml).join('')

  let plot: string
  if (opts.kind === 'comboBarLine') {

    const lineCount = opts.series.length >= 2 ? 1 : 0
    const barEnd = opts.series.length - lineCount
    const barSers = opts.series.slice(0, barEnd).map(serXml).join('')
    const lineSers = opts.series
      .slice(barEnd)
      .map((ser, k) => serXml(ser, barEnd + k))
      .join('')
    plot =
      '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
      `${barSers}${dLbls}${gapWidth}<c:axId val="111111111"/><c:axId val="222222222"/></c:barChart>` +
      (lineSers
        ? '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' +
          `${lineSers}${dLbls}<c:marker val="1"/><c:axId val="333333333"/><c:axId val="444444444"/></c:lineChart>`
        : '') +
      `<c:catAx><c:axId val="111111111"/>${categoryAxisScaling}` +
      `<c:delete val="0"/><c:axPos val="b"/>${catTitle}<c:crossAx val="222222222"/></c:catAx>` +
      `<c:valAx><c:axId val="222222222"/>${valueAxisScaling}` +
      `<c:delete val="0"/><c:axPos val="l"/>${grid}${valTitle}<c:crossAx val="111111111"/>${valueAxisCrossing}</c:valAx>` +
      (lineSers
        ? '<c:valAx><c:axId val="444444444"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
          '<c:delete val="0"/><c:axPos val="r"/><c:crossAx val="333333333"/><c:crosses val="max"/></c:valAx>' +
          '<c:catAx><c:axId val="333333333"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
          '<c:delete val="1"/><c:axPos val="b"/><c:crossAx val="444444444"/></c:catAx>'
        : '')
  } else if (opts.kind === 'pie') {
    plot = `<c:pieChart><c:varyColors val="1"/>${sers}${dLbls}<c:firstSliceAng val="0"/></c:pieChart>`
  } else if (opts.kind === 'pie3D') {
    plot = `<c:pie3DChart><c:varyColors val="1"/>${sers}${dLbls}</c:pie3DChart>`
  } else if (opts.kind === 'bar3D') {

    const horizontal = opts.barDir === 'bar'
    plot =
      `<c:bar3DChart><c:barDir val="${horizontal ? 'bar' : 'col'}"/><c:grouping val="clustered"/><c:varyColors val="0"/>` +
      `${sers}${dLbls}${gapWidth}<c:shape val="box"/>` +
      '<c:axId val="111111111"/><c:axId val="222222222"/><c:axId val="333333333"/></c:bar3DChart>' +
      `<c:catAx><c:axId val="111111111"/>${categoryAxisScaling}` +
      `<c:delete val="0"/><c:axPos val="${horizontal ? 'l' : 'b'}"/>${catTitle}<c:crossAx val="222222222"/></c:catAx>` +
      `<c:valAx><c:axId val="222222222"/>${valueAxisScaling}` +
      `<c:delete val="0"/><c:axPos val="${horizontal ? 'b' : 'l'}"/>${grid}${valTitle}<c:crossAx val="111111111"/>${valueAxisCrossing}</c:valAx>` +
      '<c:serAx><c:axId val="333333333"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      '<c:delete val="0"/><c:axPos val="b"/><c:crossAx val="222222222"/></c:serAx>'
  } else if (opts.kind === 'doughnut') {
    plot =
      `<c:doughnutChart><c:varyColors val="1"/>${sers}${dLbls}` +
      `<c:firstSliceAng val="0"/><c:holeSize val="${Math.min(90, Math.max(1, Math.round(opts.holeSizePct ?? 50)))}"/></c:doughnutChart>`
  } else if (opts.kind === 'scatter') {

    const xs = scatterXValues(opts.categories)
    const scatterSers = opts.series
      .map((ser, i) => {
        const col = colLetter(i)
        return (
          `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>` +
          txXml(ser.name, i) +
          `<c:xVal>${numCacheXml(xs, `Sheet1!$A$2:$A$${rows + 1}`)}</c:xVal>` +
          `<c:yVal>${numCacheXml(ser.values.slice(0, rows), `Sheet1!$${col}$2:$${col}$${rows + 1}`)}</c:yVal>` +
          '<c:smooth val="0"/></c:ser>'
        )
      })
      .join('')
    plot =
      '<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>' +
      `${scatterSers}${dLbls}<c:axId val="111111111"/><c:axId val="222222222"/></c:scatterChart>` +
      '<c:valAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `<c:delete val="0"/><c:axPos val="b"/>${catTitle}<c:crossAx val="222222222"/></c:valAx>` +
      `<c:valAx><c:axId val="222222222"/>${valueAxisScaling}` +
      `<c:delete val="0"/><c:axPos val="l"/>${grid}${valTitle}<c:crossAx val="111111111"/>${valueAxisCrossing}</c:valAx>`
  } else {

    const isBarKind =
      opts.kind === 'bar' || opts.kind === 'barStacked' || opts.kind === 'barPercentStacked'
    const horizontal = isBarKind && opts.barDir === 'bar'
    const axes =
      `<c:catAx><c:axId val="111111111"/>${categoryAxisScaling}` +
      `<c:delete val="0"/><c:axPos val="${horizontal ? 'l' : 'b'}"/>${catTitle}<c:crossAx val="222222222"/></c:catAx>` +
      `<c:valAx><c:axId val="222222222"/>${valueAxisScaling}` +
      `<c:delete val="0"/><c:axPos val="${horizontal ? 'b' : 'l'}"/>${grid}${valTitle}<c:crossAx val="111111111"/>${valueAxisCrossing}</c:valAx>`
    const axIds = '<c:axId val="111111111"/><c:axId val="222222222"/>'
    let inner: string
    if (opts.kind === 'radar') {

      inner = `<c:radarChart><c:radarStyle val="standard"/><c:varyColors val="0"/>${sers}${dLbls}${axIds}</c:radarChart>`
    } else if (opts.kind === 'line') {
      inner = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}${dLbls}<c:marker val="1"/>${axIds}</c:lineChart>`
    } else if (opts.kind === 'area') {
      inner = `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}${dLbls}${axIds}</c:areaChart>`
    } else {
      const grouping =
        opts.kind === 'barPercentStacked'
          ? 'percentStacked'
          : opts.kind === 'barStacked'
            ? 'stacked'
            : 'clustered'
      const overlap = grouping === 'clustered' ? '' : '<c:overlap val="100"/>'
      inner =
        `<c:barChart><c:barDir val="${horizontal ? 'bar' : 'col'}"/><c:grouping val="${grouping}"/><c:varyColors val="0"/>` +
        `${sers}${dLbls}${gapWidth}${overlap}${axIds}</c:barChart>`
    }
    plot = inner + axes
  }

  const title = opts.title
    ? '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r>' +
      `<a:t>${escapeXmlText(opts.title)}</a:t></a:r></a:p></c:rich></c:tx>` +
      '<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>'
    : '<c:autoTitleDeleted val="1"/>'

  const view3D =
    opts.kind === 'pie3D'
      ? '<c:view3D><c:rotX val="30"/><c:rotY val="0"/><c:rAngAx val="0"/><c:perspective val="30"/></c:view3D>'
      : opts.kind === 'bar3D'
        ? '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/><c:perspective val="30"/></c:view3D>'
        : ''

  const legendPos = opts.legendPos ?? 'b'
  const legend =
    legendPos === 'none'
      ? ''
      : `<c:legend><c:legendPos val="${legendPos}"/><c:overlay val="0"/></c:legend>`
  const xml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<c:chartSpace xmlns:c="${C_NS}" xmlns:a="${A_NS}" xmlns:r="${R_NS}">` +
    `<c:chart>${title}${view3D}<c:plotArea><c:layout/>${plot}</c:plotArea>` +
    legend +
    '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>' +
    chartTextPropertiesXml(opts) +
    (externalDataRId
      ? `<c:externalData r:id="${externalDataRId}"><c:autoUpdate val="0"/></c:externalData>`
      : '') +
    '</c:chartSpace>'
  return injectSeriesColors(xml, opts)
}

function injectSeriesColors(xml: string, opts: NewChartOptions): string {
  const scheme = opts.colorScheme
  if (!scheme?.length) return xml
  const lineFamily = opts.kind === 'line' || opts.kind === 'scatter' || opts.kind === 'radar'
  const comboLineIdx =
    opts.kind === 'comboBarLine' && opts.series.length >= 2 ? opts.series.length - 1 : -1
  return xml.replace(
    /<c:ser><c:idx val="(\d+)"\/><c:order val="\d+"\/>(?:<c:tx>.*?<\/c:tx>)?/gs,
    (head, idx: string) => {
      const i = Number(idx)
      const color = scheme[i % scheme.length]!.replace('#', '').slice(0, 6).toUpperCase()
      const fill = `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`
      const spPr =
        lineFamily || i === comboLineIdx
          ? `<c:spPr><a:ln w="28575">${fill}</a:ln></c:spPr>`
          : `<c:spPr>${fill}</c:spPr>`
      return head + spPr
    },
  )
}

export function writeChartWorkbook(
  opened: OpenedPptx,
  chartPath: string,
  opts: Pick<NewChartOptions, 'kind' | 'categories' | 'series'>,
): string {
  const { archive } = opened
  const bytes = chartWorkbookXlsx({
    categories: opts.categories,
    series: opts.series,
    ...(opts.kind === 'scatter' ? { xValues: scatterXValues(opts.categories) } : {}),
  })
  const current = archive.readText(chartPath) ?? ''
  const linkedId = /<c:externalData\b[^>]*\br:id="([^"]+)"/.exec(current)?.[1]
  const linked = linkedId ? archive.readRels(chartPath).get(linkedId) : undefined
  if (linked?.type === CHART_WORKBOOK_REL_TYPE && linked.targetMode !== 'External') {
    archive.entries.set(resolveTarget(chartPath, linked.target), bytes)
    return linked.id
  }
  if (linkedId) removeRelationshipAndCollectOwnedTarget(archive, chartPath, linkedId)

  let n = 1
  while (archive.entries.has(`ppt/embeddings/Microsoft_Excel_Worksheet${n}.xlsx`)) n++
  archive.entries.set(`ppt/embeddings/Microsoft_Excel_Worksheet${n}.xlsx`, bytes)
  ensureDefaultContentType(opened, 'xlsx', XLSX_CONTENT_TYPE)
  return appendRelationship(
    archive,
    chartPath,
    CHART_WORKBOOK_REL_TYPE,
    `../embeddings/Microsoft_Excel_Worksheet${n}.xlsx`,
  )
}

export function addChart(
  opened: OpenedPptx,
  slideIndex: number,
  opts: NewChartOptions,
): { slide: Slide; elementId: string } | null {
  validateChartAxisBounds(opts)
  validateChartTextColor(opts)
  validateChartTextFont(opts)
  validateChartAxisDirection(opts)
  const { archive } = opened
  const slide = opened.deck.slides[slideIndex]
  if (!slide || !opts.categories.length || !opts.series.length) return null

  let maxNum = 0
  for (const path of archive.entries.keys()) {
    const m = /^ppt\/charts\/chart(\d+)\.xml$/.exec(path)
    if (m) maxNum = Math.max(maxNum, Number(m[1]))
  }
  const chartPath = `ppt/charts/chart${maxNum + 1}.xml`
  const workbookRId = writeChartWorkbook(opened, chartPath, opts)
  archive.entries.set(chartPath, Buffer.from(buildChartSpaceXml(opts, workbookRId), 'utf8'))

  const ctPath = '[Content_Types].xml'
  const ct = archive.readText(ctPath)
  if (ct && !hasContentTypeOverride(ct, chartPath)) {
    const override = `<Override PartName="/${chartPath}" ContentType="${CHART_CONTENT_TYPE}"/>`
    archive.entries.set(
      ctPath,
      Buffer.from(
        ct.replace('</Types>', () => `${override}</Types>`),
        'utf8',
      ),
    )
  }

  const relsPath = relsPathFor(slide.path)
  const rels =
    archive.readText(relsPath) ??
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  const maxRid = maxRelationshipIdNumber(rels)
  const rid = `rId${maxRid + 1}`
  const relXml = `<Relationship Id="${rid}" Type="${CHART_REL_TYPE}" Target="../charts/chart${maxNum + 1}.xml"/>`
  archive.entries.set(
    relsPath,
    Buffer.from(
      rels.replace('</Relationships>', () => `${relXml}</Relationships>`),
      'utf8',
    ),
  )

  const id = nextCNvPrId(slide)
  const o = opts.offset
  const name = opts.title ? `Chart ${id} - ${opts.title}` : `Chart ${id}`

  const frameXml =
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${escapeXmlAttr(name)}" descr="aislides-chart">${creationIdXml()}</p:cNvPr>` +
    '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
    `<p:xfrm><a:off x="${o.x}" y="${o.y}"/><a:ext cx="${o.cx}" cy="${o.cy}"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="${C_NS}">` +
    `<c:chart xmlns:c="${C_NS}" xmlns:r="${R_NS}" r:id="${rid}"/>` +
    '</a:graphicData></a:graphic></p:graphicFrame>'

  const r = appendRawElements(opened, slideIndex, [frameXml])
  return r ? { slide: r.slide, elementId: r.elementIds[r.elementIds.length - 1]! } : null
}
