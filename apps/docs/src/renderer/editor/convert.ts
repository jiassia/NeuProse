import {
  mergePPrFormat,
  mergeParagraphLayout,
  rawPPrOf,
  parseLazyMediaUrl,
  setPPrChange,
  stripPPrChange,
  paraMarkRevisionXml,
  setParaMarkRevision,
  stripParaMarkRevision,
  resolveParaMarkRPrChange,
  paraMarkColor,
  stripParaMarkColor,
  ommlToLatex,
  patchFieldParagraphXml,
  applyImageWrap,
  applyImageZOrder,
  applyShapeWrapAt,
  applyShapeZOrderAt,
  patchImageParagraphXml,
  patchMathTokens,
  patchTableCellTexts,
  type CellParaPatch,
  type CellTextsPatch,
  patchDrawingExtent,
  patchTextboxSizes,
  patchShapeStyles,
  type ShapeStylePatch,
  type TextboxSizePatch,
  patchTextboxParas,
  generateTableModelXml,
  resolvePropChangeXml,
  inlinePictureDrawingXml,
  patchRunPictureXml,
  type RunPictureGeometry,
  NEW_PICTURE_TOKEN_PREFIX,
  symbolGlyph,
  symbolPuaChar,
  type Block,
  type ChartDisplay,
  type ChartPatch,
  type ChartSeriesPatch,
  type FieldDisplay,
  type FieldTextPatch,
  type FormulaDisplay,
  type GeneratedBlock,
  type ImageWrap,
  type NewChart,
  type NewImage,
  type ParaFormat,
  type PropChangeInfo,
  type Run,
  type SaveBlock,
  type SdtShell,
  type SectionInfo,
  type TableCell,
  type TableModel,
  type TableParagraph,
  type TextboxDisplay,
  type TextboxParaPatch,
  type TextboxParasPatchSet,
  type AutoSpace,
  type EffectivePPr,
  type EffectiveRPr,
} from '@neuprose/docx-engine'
import { t } from '../i18n/locale'
import { symbolFontCovers } from '../font-check'
import {
  canvasMetrics,
  charScaleEm,
  maxLineWidthPx,
  maxWordWidthPx,
  textHasComplexScript,
  type FontMetricsProvider,
  wordKerns,
} from '../line-metrics'
import { inferredBidi } from './direction'
import { splitCellBoxGroup } from './protected-render'
import { inlineMathML } from './equation'
import { isStraightLineKind } from './shape-svg'
import { borderDrawnPx, borderTotalPt, collapsedEdgePx } from './border-metrics'
import { parseRunBorderAttr } from './run-border'
import { parseTextOutlineAttr } from './text-outline'
import { charScaleXAttr, parseGlowAttr, parseTextEffectAttr } from './text-effects'
import { SHAPE_INLINE_WRAP, shapeWrapOf } from './floating-z-order'
import { holdsDeclaredWidth, resolveTableWidth } from './table-geometry'
import type { PictureLayer } from './image-rotation'
import { tableFloatSideRoom } from './anchor-geometry'

export { holdsDeclaredWidth }

export interface PmMark {
  type: string
  attrs?: Record<string, unknown>
}
export interface PmNode {
  type: string
  attrs?: Record<string, unknown>
  content?: PmNode[]
  text?: string
  marks?: PmMark[]
}

export interface PmDocOptions {

  legacyTableIndent?: boolean

  defaultRun?: RunDefaults
}

export interface RunDefaults {
  sizeHalfPoints?: number
  font?: string
}

export function pmDocOptions(parsed: {
  compatibilityMode?: number
  docDefaults?: { sizeHalfPoints?: number; asciiFont?: string }
}): PmDocOptions {
  const { sizeHalfPoints, asciiFont } = parsed.docDefaults ?? {}
  return {
    legacyTableIndent: (parsed.compatibilityMode ?? 0) < 15,
    defaultRun: {
      ...(sizeHalfPoints ? { sizeHalfPoints } : {}),
      ...(asciiFont ? { font: asciiFont } : {}),
    },
  }
}

const REDACT_RPR_RE = /<go:redact\b/
function redactLabelIn(rawRPr: string): string {
  const tag = /<go:redact\b(?:[^'"<>]|"[^"]*"|'[^']*')*>/.exec(rawRPr)?.[0] ?? ''
  const found = /\bw:label\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(tag)
  const label = found?.[1] ?? found?.[2] ?? 'private'
  return label
    .replace(/&quot;/g, '"')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')
    .trim() || 'private'
}

export function blocksToPmDoc(
  blocks: Block[],
  sections?: SectionInfo[],
  options: PmDocOptions = {},
): PmNode {
  const content: PmNode[] = []
  for (const [i, block] of blocks.entries()) {
    if (block.hidden) continue
    content.push(
      blockToPmNode(
        block,
        sectionRowCapTwips(sections, block.docxIndex),
        sectionWidthBudget(sections, block.docxIndex),
        options,
        block.type === 'table' ? blocks.slice(i + 1) : [],
      ),
    )
  }

  const trailingChange = blocks.find((b) => b.hidden && b.sectPrChange)?.sectPrChange
  const host = trailingChange
    ? [...content].reverse().find((n) => n.type !== 'docTable' && n.attrs && !n.attrs.sectPrChange)
    : undefined
  if (host)
    host.attrs = {
      ...host.attrs,
      sectPrChange: JSON.stringify({ ...trailingChange, trailing: true }),
    }
  if (content.length === 0) {
    content.push({
      type: 'docParagraph',
      attrs: { docxIndex: null, styleId: null, aiChanged: false },
    })
  }
  return { type: 'doc', content }
}

function tableStyleParaAttr(eff: EffectivePPr | undefined): string | null {
  if (!eff) return null
  const by = (k: string) => eff.source[k] === 'tableStyle'
  const t: Record<string, unknown> = {}
  if (by('align') && eff.align) t.align = eff.align
  if (by('spaceBefore')) t.spaceBefore = eff.spacing.before
  if (by('spaceAfter')) t.spaceAfter = eff.spacing.after
  if (by('line') && eff.spacing.line) t.line = eff.spacing.line
  return Object.keys(t).length > 0 ? JSON.stringify(t) : null
}

function tableStyleRunAttr(eff: EffectiveRPr | undefined): string | null {
  if (!eff) return null
  const by = (k: string) => eff.source[k] === 'tableStyle'
  const t: Record<string, unknown> = {}
  if (by('sizeHalfPoints')) t.sizeHalfPoints = eff.sizeHalfPoints
  if (by('ascii') && eff.fonts.ascii) t.fontAscii = eff.fonts.ascii
  if (by('caps')) t.caps = eff.caps
  if (by('charSpacingTwips')) t.charSpacingTwips = eff.charSpacingTwips
  return Object.keys(t).length > 0 ? JSON.stringify(t) : null
}

function formatAttrs(format: ParaFormat | undefined, runs?: Run[]): Record<string, unknown> {
  return {
    tblPara: tableStyleParaAttr(format?.effective),
    align: format?.align ?? null,
    lineSpacing: format?.lineSpacing ?? null,
    lineRule: format?.lineRule ?? null,
    lineRawTwips: format?.lineRawTwips ?? null,
    indentLeft: format?.indentLeft ?? null,
    indentRight: format?.indentRight ?? null,
    indentFirstLine: format?.indentFirstLine ?? null,

    indentFirstLineChars: format?.directCharIndents?.firstLine ?? null,
    spaceBefore: format?.spaceBefore ?? null,
    spaceAfter: format?.spaceAfter ?? null,
    spaceBeforeAuto: format?.spaceBeforeAuto ?? null,
    spaceAfterAuto: format?.spaceAfterAuto ?? null,
    contextualSpacing: format?.contextualSpacing ?? null,
    keepNext: format?.keepNext ?? null,
    keepLines: format?.keepLines ?? null,
    widowControl: format?.widowControl ?? null,
    suppressLineNumbers: format?.suppressLineNumbers ?? null,
    pageBreakBefore: format?.pageBreakBefore ?? false,
    shadingFill: format?.shadingFill ?? null,
    shadingDisplay: format?.shadingDisplay ?? null,
    shadingClear: format?.shadingClear ?? null,
    borderReset: format?.borderReset ?? null,
    borders: format?.borders ?? null,
    borderLines: format?.borderLines ? JSON.stringify(format.borderLines) : null,
    borderPad: format?.borderPad ? JSON.stringify(format.borderPad) : null,
    tabStops: format?.tabStops ? JSON.stringify(format.tabStops) : null,
    dropCap: format?.dropCap ? JSON.stringify(format.dropCap) : null,
    frame: format?.frame ? JSON.stringify(format.frame) : null,
    frameBox: format?.frameBox ? JSON.stringify(format.frameBox) : null,
    textDirection: format?.textDirection ?? null,
    bidi: format?.bidi ?? false,
    bidiInherited: format?.bidiInherited ?? false,
    bidiInferred: inferredBidi(format, runs) || format?.bidiInherited === true,
    autoSpace: format?.autoSpace ?? null,
    wordWrap: format?.wordWrap ?? null,
    overflowPunct: format?.overflowPunct ?? null,
    eaLang: format?.eastAsiaLang ?? null,
    snapToGrid: format?.snapToGrid ?? null,
    emptyRunSize: format?.emptyRunSizeHalfPoints ?? null,
    emptyRunFont: format?.emptyRunFontFamily ?? null,
    markSize: format?.markSizeHalfPoints ?? null,
  }
}

function sectionRowCapTwips(
  sections: SectionInfo[] | undefined,
  docxIndex: number | null,
): number | null {
  if (!sections?.length || docxIndex == null) return null
  const sec =
    sections.find((s) => docxIndex >= s.firstBlockIndex && docxIndex <= s.lastBlockIndex) ??
    sections[sections.length - 1]
  const cap = sec.settings.pageHeight - sec.settings.marginTop - sec.settings.marginBottom
  return cap > 0 ? cap : null
}

export interface TableWidthBudget {
  avail: number
  fit: number
  paper: number
}
function sectionWidthBudget(
  sections: SectionInfo[] | undefined,
  docxIndex: number | null,
): TableWidthBudget | null {
  if (!sections?.length || docxIndex == null) return null
  const sec =
    sections.find((s) => docxIndex >= s.firstBlockIndex && docxIndex <= s.lastBlockIndex) ??
    sections[sections.length - 1]
  const paper = sec.settings.pageWidth
  const avail = paper - sec.settings.marginLeft
  if (avail <= 0) return null
  const fit = avail - sec.settings.marginRight
  return { avail, fit: fit > 0 ? fit : avail, paper }
}

export function budgetAvail(model: TableModel, budget: TableWidthBudget): number {
  return model.align === 'center' || model.floatPos?.xSpec === 'center'
    ? budget.paper
    : budget.avail
}

export function capTableRowHeights(model: TableModel, capTwips: number): TableModel {
  let changed = false
  const rowHeightsTwips = model.rowHeightsTwips?.map((h) => {
    if (h != null && h > capTwips) {
      changed = true
      return capTwips
    }
    return h
  })
  const rows = model.rows.map((row) =>
    row.map((cell) => {
      if (!cell.nestedTables?.length) return cell
      const nested = cell.nestedTables.map((nt) => capTableRowHeights(nt, capTwips))
      if (nested.every((nt, i) => nt === cell.nestedTables![i])) return cell
      changed = true
      return { ...cell, nestedTables: nested }
    }),
  )
  return changed ? { ...model, rows, rowHeightsTwips } : model
}

const DEFAULT_CELL_MAR = 108

const MIN_COL_TWIPS = 360

function tableIndentTwips(model: TableModel): number {
  return model.align !== 'center' && model.align !== 'right' && (model.indentTwips ?? 0) > 0
    ? model.indentTwips!
    : 0
}

function mapNestedTables(
  model: TableModel,
  widths: number[] | undefined,
  budget: number,
  transform: (nt: TableModel, availTwips: number) => TableModel,
): { rows: TableModel['rows']; changed: boolean } {
  let changed = false
  const rows = model.rows.map((row) => {
    let column = 0
    let cellChanged = false
    const cells = row.map((cell) => {
      const start = column
      const span = cell.colSpan ?? 1
      column += span
      if (!cell.nestedTables?.length) return cell
      const cols = widths?.slice(start, start + span) ?? []
      const mar = cell.cellMarTwips ?? model.cellMarTwips
      const pad = (mar?.left ?? DEFAULT_CELL_MAR) + (mar?.right ?? DEFAULT_CELL_MAR)
      const cellWidth = cols.length === span ? cols.reduce((a, b) => a + b, 0) - pad : budget
      if (cellWidth <= 0) return cell
      const nested = cell.nestedTables.map((nt) => transform(nt, cellWidth))
      if (nested.every((nt, i) => nt === cell.nestedTables![i])) return cell
      cellChanged = true
      return { ...cell, nestedTables: nested }
    })
    if (!cellChanged) return row
    changed = true
    return cells
  })
  return { rows, changed }
}

function withColWidths(
  model: TableModel,
  rows: TableModel['rows'],
  widths: number[] | undefined,
): TableModel {
  if (!widths) return { ...model, rows }
  const total = widths.reduce((a, b) => a + b, 0)
  return {
    ...model,
    rows,
    colWidthsTwips: widths,
    ...(total > 0 ? { colWidthsPct: widths.map((w) => (w / total) * 100) } : {}),
  }
}

export function clampTableColWidths(
  model: TableModel,
  capTwips: number,
  metrics: FontMetricsProvider | null = canvasMetrics(),
): TableModel {
  const budget = capTwips - tableIndentTwips(model)
  let widths = model.colWidthsTwips
  let widthsChanged = false
  if (widths && budget > 0 && widths.reduce((a, b) => a + b, 0) > budget) {
    const mins = minContentColTwips(model, widths.length, metrics).map((m, i) =>
      Math.min(Math.max(m, MIN_COL_TWIPS), budget, widths![i]),
    )
    const overflow = widths.reduce((a, b) => a + b, 0) - budget
    const surplus = widths.map((w, i) => w - mins[i])
    const totalSurplus = surplus.reduce((a, b) => a + b, 0)
    if (totalSurplus > 0) {
      const take = Math.min(overflow, totalSurplus)
      widths = widths.map((w, i) => w - Math.round((surplus[i] / totalSurplus) * take))
    }

    const sum = widths.reduce((a, b) => a + b, 0)
    if (sum > budget) {
      const scale = budget / sum
      widths = widths.map((w) => Math.max(1, Math.round(w * scale)))
    }
    widthsChanged = true
  }
  const { rows, changed: rowsChanged } = mapNestedTables(model, widths, budget, (nt, cap) =>
    clampTableColWidths(nt, cap, metrics),
  )
  if (!widthsChanged && !rowsChanged) return model
  return withColWidths(model, rows, widthsChanged ? widths : undefined)
}

const MIN_CONTENT_SLACK = 1.08
const MEASURED_SLACK = 1.02

const MEASURED_EDGE_PX = 2

function minContentColTwips(
  model: TableModel,
  colCount: number,
  metrics: FontMetricsProvider | null,
  bare = false,
  defaults?: RunDefaults,
): number[] {
  const slack = bare ? 1 : metrics ? MEASURED_SLACK : MIN_CONTENT_SLACK
  const mins = new Array<number>(colCount).fill(0)
  for (const row of model.rows) {
    let column = 0
    for (const cell of row) {
      const start = column
      column += cell.colSpan ?? 1
      if ((cell.colSpan ?? 1) !== 1 || start >= colCount) continue

      if (cell.vMerge === 'continue' || cell.textDirection) continue
      const mar = cell.cellMarTwips ?? model.cellMarTwips
      const pad = (mar?.left ?? DEFAULT_CELL_MAR) + (mar?.right ?? DEFAULT_CELL_MAR)
      for (const nt of cell.nestedTables ?? []) {
        const ntMin = nestedTableMinTwips(nt, metrics, defaults)
        if (ntMin > 0) mins[start] = Math.max(mins[start], ntMin + pad)
      }
      let wordPx = cellMaxWordPx(cell, metrics, defaults)
      if (wordPx <= 0) continue
      if (metrics && !bare) wordPx += MEASURED_EDGE_PX
      mins[start] = Math.max(mins[start], Math.ceil(wordPx * slack * 15) + pad)
    }
  }
  return mins
}

function reclaimFloorTwips(width: number, minContent: number): number {
  return Math.max(minContent, Math.min(width, MIN_COL_TWIPS))
}

export function cellSpacingGridSharesTwips(colCount: number, spacingTwips: number): number[] {
  const n = Math.max(1, colCount)
  return Array.from(
    { length: n },
    (_, i) => 2 * spacingTwips + (i === 0 ? spacingTwips : 0) + (i === n - 1 ? spacingTwips : 0),
  )
}

export function cellSpacingBorderPx(colCount: number, borders: TableModel['borders']): number[] {
  const n = Math.max(1, colCount)
  const inside = borderDrawnPx(borders?.insideV)
  return Array.from(
    { length: n },
    (_, i) =>
      (i === 0 ? borderDrawnPx(borders?.left) : inside) +
      (i === n - 1 ? borderDrawnPx(borders?.right) : inside),
  )
}

function sideMarginTwips(model: TableModel): number {
  const mar = model.cellMarTwips
  return (mar?.left ?? DEFAULT_CELL_MAR) + (mar?.right ?? DEFAULT_CELL_MAR)
}

function nestedTableMinTwips(
  nt: TableModel,
  metrics: FontMetricsProvider | null,
  defaults?: RunDefaults,
): number {
  const widths = nt.colWidthsTwips
  if (!widths?.length || nt.widthPct) return 0
  const indent = tableIndentTwips(nt)
  const border = ((borderTotalPt(nt.borders?.left) + borderTotalPt(nt.borders?.right)) / 2) * 20

  if (nt.fixedLayout || nt.dxaWidth) return widths.reduce((a, b) => a + b, 0) + indent + border
  const mins = minContentColTwips(nt, widths.length, metrics, false, defaults)
  return (
    mins.reduce((sum, m, i) => sum + nestedFloorTwips(widths[i], m, sideMarginTwips(nt)), 0) +
    indent +
    border
  )
}

function nestedFloorTwips(width: number, minContent: number, sideMar: number): number {
  return Math.max(minContent, Math.min(width, sideMar))
}

function paraIndentPx(para: TableParagraph): number {
  const leftTw = para.indentLeft ?? (para.list ? 792 + 432 * (para.list.ilvl || 0) : 0)
  const firstTw = Math.max(para.indentFirstLine ?? 0, 0)
  return Math.max(leftTw + firstTw, 0) / 15
}

type CellRuns = Parameters<typeof maxWordWidthPx>[0]

function cellMeasurePx(
  cell: TableCell,
  mode: 'word' | 'line',
  metrics: FontMetricsProvider | null,
  defaults?: RunDefaults,
): number {
  const measureText = (runs: CellRuns) =>
    mode === 'word'
      ? metrics
        ? maxWordWidthPx(runs, metrics)
        : maxWordWidthPx(runs)
      : metrics
        ? maxLineWidthPx(runs, metrics)
        : maxLineWidthPx(runs)
  let max = 0
  if (cell.richParas?.length) {
    for (const para of cell.richParas) {
      const runs: CellRuns = []
      let imgMax = 0
      let imgSum = 0
      for (const r of para.runs) {
        if (r.image && !r.image.wrap && (r.image.widthPx ?? 0) > 0) {
          imgMax = Math.max(imgMax, r.image.widthPx!)
          imgSum += r.image.widthPx!
        }
        if (!r.text) continue

        const family = r.fontAscii ?? r.font ?? defaults?.font
        const size = r.sizeHalfPoints ?? defaults?.sizeHalfPoints
        runs.push({
          text: r.text,
          ...(family ? { fontFamily: family } : {}),
          ...(size ? { sizeHalfPoints: size } : {}),
          ...(r.bold ? { bold: true } : {}),
          ...(r.italic ? { italic: true } : {}),
        })
      }
      const textPx = runs.length ? measureText(runs) : 0
      const px = mode === 'word' ? Math.max(textPx, imgMax) : textPx + imgSum
      if (px <= 0) continue
      max = Math.max(max, px + paraIndentPx(para))
    }
  } else {
    for (const text of cell.paras) {
      if (!text) continue
      max = Math.max(
        max,
        measureText([
          {
            text,
            ...(cell.bold ? { bold: true } : {}),
            ...(defaults?.font ? { fontFamily: defaults.font } : {}),
            ...(defaults?.sizeHalfPoints ? { sizeHalfPoints: defaults.sizeHalfPoints } : {}),
          },
        ]),
      )
    }
  }
  return max
}

function cellMaxWordPx(
  cell: TableCell,
  metrics: FontMetricsProvider | null,
  defaults?: RunDefaults,
): number {
  return cellMeasurePx(cell, 'word', metrics, defaults)
}

function nestedTablePreferredTwips(nt: TableModel): number {
  const widths = nt.colWidthsTwips
  if (!widths?.length || nt.widthPct) return 0
  const border = ((borderTotalPt(nt.borders?.left) + borderTotalPt(nt.borders?.right)) / 2) * 20
  return widths.reduce((a, b) => a + b, 0) + tableIndentTwips(nt) + border
}

function maxContentColTwips(
  model: TableModel,
  colCount: number,
  metrics: FontMetricsProvider | null,
  defaults?: RunDefaults,
): number[] {
  const slack = metrics ? MEASURED_SLACK : MIN_CONTENT_SLACK
  const maxes = new Array<number>(colCount).fill(0)
  for (const row of model.rows) {
    let column = 0
    for (const cell of row) {
      const start = column
      column += cell.colSpan ?? 1
      if ((cell.colSpan ?? 1) !== 1 || start >= colCount) continue
      if (cell.vMerge === 'continue' || cell.textDirection) continue
      const mar = cell.cellMarTwips ?? model.cellMarTwips
      const pad = (mar?.left ?? DEFAULT_CELL_MAR) + (mar?.right ?? DEFAULT_CELL_MAR)
      for (const nt of cell.nestedTables ?? []) {
        const ntMax = Math.max(
          nestedTablePreferredTwips(nt),
          nestedTableMinTwips(nt, metrics, defaults),
        )
        if (ntMax > 0) maxes[start] = Math.max(maxes[start], ntMax + pad)
      }
      let linePx = cellMeasurePx(cell, 'line', metrics, defaults)
      if (linePx <= 0) continue
      if (metrics) linePx += MEASURED_EDGE_PX
      maxes[start] = Math.max(maxes[start], Math.ceil(linePx * slack * 15) + pad)
    }
  }
  return maxes
}

export function distributeContentAutofit(
  tableTwips: number,
  mins: number[],
  maxes: number[],
): number[] {
  const n = mins.length
  const lo = mins.map((m) => Math.max(1, m))
  const hi = maxes.map((m, i) => Math.max(m, lo[i]))
  const sumLo = lo.reduce((a, b) => a + b, 0)
  const sumHi = hi.reduce((a, b) => a + b, 0)
  let widths: number[]
  if (tableTwips >= sumHi) {
    const extra = tableTwips - sumHi
    widths = hi.map((h) => h + (sumHi > 0 ? (extra * h) / sumHi : extra / n))
  } else if (tableTwips > sumLo) {
    const room = tableTwips - sumLo
    const slack = hi.map((h, i) => h - lo[i])
    const sumSlack = slack.reduce((a, b) => a + b, 0)
    widths = lo.map((l, i) => l + (sumSlack > 0 ? (room * slack[i]) / sumSlack : room / n))
  } else {
    const scale = sumLo > 0 ? tableTwips / sumLo : 1
    widths = lo.map((l) => l * scale)
  }
  const rounded = widths.map((w) => Math.max(1, Math.round(w)))
  const drift = tableTwips - rounded.reduce((a, b) => a + b, 0)
  if (drift !== 0 && rounded.length) {
    let widest = 0
    rounded.forEach((w, i) => {
      if (w > rounded[widest]) widest = i
    })
    rounded[widest] = Math.max(1, rounded[widest] + drift)
  }
  return rounded
}

export function expandAutofitColWidths(
  model: TableModel,
  availTwips: number,
  fitTwips: number = availTwips,
  metrics: FontMetricsProvider | null = canvasMetrics(),
  nested = false,
  legacy = false,
  defaults?: RunDefaults,
): TableModel {
  const indent = tableIndentTwips(model)
  const budget = availTwips - indent
  let widths = model.colWidthsTwips
  let widthsChanged = false

  const autofit = model.autoLayout || (!model.fixedLayout && !model.widthPct)

  let resolvedPct = false
  if (autofit && model.widthPct && model.colWidthsPct?.length && budget > 0) {
    const tableW = (Math.min(fitTwips, availTwips) * model.widthPct) / 100
    if (tableW > 0) {
      widths = model.colWidthsPct.map((p) => Math.round((p / 100) * tableW))
      resolvedPct = true
      if (model.contentAutofit) {
        const n = widths.length
        const mins = minContentColTwips(model, n, metrics, false, defaults)
        const maxes = maxContentColTwips(model, n, metrics, defaults)
        if (maxes.some((m) => m > 0)) {
          const sideMar = sideMarginTwips(model)

          widths = distributeContentAutofit(
            Math.round(tableW),
            mins.map((m) => Math.max(m, Math.min(sideMar, Math.round(tableW) / n))),
            maxes.map((m, i) => Math.max(m, mins[i])),
          )
          widthsChanged = true
        }
      }
    }
  }
  if (autofit && (resolvedPct || !model.widthPct) && widths?.length && budget > 0) {
    const mins = minContentColTwips(
      model,
      widths.length,
      metrics,
      !!model.layoutGrid,
      defaults,
    ).map((m) => Math.min(m, budget))
    const declared = widths.reduce((a, b) => a + b, 0)
    const fit = Math.min(fitTwips, availTwips)
    const target = fit - indent

    const sideMar = sideMarginTwips(model)
    const leftAligned = model.align !== 'center' && model.align !== 'right'
    const legacyHang = !legacy
      ? 0
      : leftAligned && !model.floatSide
        ? (model.cellMarTwips?.right ?? DEFAULT_CELL_MAR)
        : sideMar
    const box = fit - (leftAligned ? (model.indentTwips ?? 0) : 0) + legacyHang
    const hang = leftAligned ? Math.min(model.indentTwips ?? 0, 0) : 0

    const explicitDxa =
      !model.autoLayout &&
      !nested &&
      ((model.dxaWidth && !model.floatSide) || declared + hang <= budget)
    const kept =
      resolvedPct || nested
        ? target
        : Math.max(target, explicitDxa ? declared : Math.min(declared, box))
    if (mins.some((m, i) => m > widths![i]) || (!resolvedPct && declared > kept)) {
      const grown = widths.map((w, i) => Math.max(w, mins[i]))
      const overflow = grown.reduce((a, b) => a + b, 0) - kept
      if (overflow > 0) {
        const floors = grown.map((w, i) =>
          nested ? nestedFloorTwips(w, mins[i], sideMar) : reclaimFloorTwips(w, mins[i]),
        )
        const surplus = grown.map((w, i) => Math.max(0, w - floors[i]))
        const totalSurplus = surplus.reduce((a, b) => a + b, 0)
        if (totalSurplus > 0) {
          const take = Math.min(overflow, totalSurplus)
          for (let i = 0; i < grown.length; i++)
            grown[i] -= Math.round((surplus[i] / totalSurplus) * take)
        }

        const sum = grown.reduce((a, b) => a + b, 0)
        if (sum > kept) {
          const scale = kept / sum
          for (let i = 0; i < grown.length; i++)
            grown[i] = Math.max(1, Math.round(grown[i] * scale))
        }
      }
      widths = grown
      widthsChanged = true
    }
  }
  const { rows, changed: rowsChanged } = mapNestedTables(model, widths, budget, (nt, avail) =>
    expandAutofitColWidths(nt, avail, avail, metrics, true, false, defaults),
  )
  if (!widthsChanged && !rowsChanged) return model
  const result = withColWidths(model, rows, widthsChanged ? widths : undefined)
  if (widthsChanged && resolvedPct) delete result.widthPct
  return result
}

function marginHungFloat(model: TableModel): boolean {
  const pos = model.floatPos
  return model.floatSide === 'left' && pos?.horzAnchor === 'margin' && !pos.xSpec && !pos.xTwips
}

export function legacyIndentTable(model: TableModel): TableModel {
  if (model.align === 'center' || model.align === 'right') return model
  if (model.floatSide && !marginHungFloat(model)) return model

  const first = model.rows[0]?.[0]
  const spacing = model.cellSpacingTwips ?? 0
  const shift =
    (first?.cellMarTwips?.left ?? model.cellMarTwips?.left ?? DEFAULT_CELL_MAR) +
    (spacing > 0
      ? 2 * spacing + borderDrawnPx(first?.borders?.left ?? model.borders?.left) * 15
      : 0)
  if (shift <= 0) return model

  return { ...model, indentTwips: (model.floatSide ? 0 : (model.indentTwips ?? 0)) - shift }
}

function displayTable(
  table: TableModel | null,
  rowCapTwips: number | null,
  budget: TableWidthBudget | null,
  options: PmDocOptions = {},
): TableModel | null {
  if (!table) return null
  let t = table
  if (rowCapTwips != null) t = capTableRowHeights(t, rowCapTwips)
  return resolveTableWidth(t, budget, {
    legacyIndent: options.legacyTableIndent ?? false,
    defaults: options.defaultRun,
  }).model
}

function blockToPmNode(
  block: Block,
  rowCapTwips: number | null = null,
  budget: TableWidthBudget | null = null,
  options: PmDocOptions = {},
  followers: Block[] = [],
): PmNode {
  if (block.altChunk && options.legacyTableIndent)
    options = { ...options, legacyTableIndent: false }
  switch (block.type) {
    case 'heading':
      return {
        type: 'docHeading',
        attrs: {
          docxIndex: block.docxIndex,
          styleId: block.styleId ?? null,
          aiChanged: false,
          level: block.level ?? 1,
          outlineOnly: block.outlineOnly ?? null,
          bookmarks: block.bookmarks ?? null,
          hiddenBookmarks: block.hiddenBookmarks ?? null,
          commentStarts: block.commentStarts ?? null,
          commentEnds: block.commentEnds ?? null,
          pPrChange: block.pPrChangeInfo ? JSON.stringify(block.pPrChangeInfo) : null,
          paraMarkDel: block.paraMarkDel ? JSON.stringify(block.paraMarkDel) : null,
          paraMarkIns: block.paraMarkIns ? JSON.stringify(block.paraMarkIns) : null,
          paraMarkRPrChange: block.paraMarkRPrChange
            ? JSON.stringify(block.paraMarkRPrChange)
            : null,
          numberingChange: block.numberingChange ? JSON.stringify(block.numberingChange) : null,
          sectPrChange: block.sectPrChange ? JSON.stringify(block.sectPrChange) : null,
          blockRevision: block.blockRevision ?? null,
          ...formatAttrs(block.format, block.runs),
        },
        content: runsToInline(block.runs ?? []),
      }
    case 'listItem':
      return {
        type: 'docListItem',
        attrs: {
          docxIndex: block.docxIndex,
          styleId: block.styleId ?? null,
          aiChanged: false,
          kind: block.list?.kind ?? 'bullet',
          numId: block.list?.numId ?? null,
          ilvl: block.list?.ilvl ?? 0,
          bookmarks: block.bookmarks ?? null,
          hiddenBookmarks: block.hiddenBookmarks ?? null,
          commentStarts: block.commentStarts ?? null,
          commentEnds: block.commentEnds ?? null,
          pPrChange: block.pPrChangeInfo ? JSON.stringify(block.pPrChangeInfo) : null,
          paraMarkDel: block.paraMarkDel ? JSON.stringify(block.paraMarkDel) : null,
          paraMarkIns: block.paraMarkIns ? JSON.stringify(block.paraMarkIns) : null,
          paraMarkRPrChange: block.paraMarkRPrChange
            ? JSON.stringify(block.paraMarkRPrChange)
            : null,
          numberingChange: block.numberingChange ? JSON.stringify(block.numberingChange) : null,
          sectPrChange: block.sectPrChange ? JSON.stringify(block.sectPrChange) : null,
          blockRevision: block.blockRevision ?? null,
          ...formatAttrs(block.format, block.runs),
        },
        content: runsToInline(block.runs ?? []),
      }
    case 'paragraph':
      return {
        type: 'docParagraph',
        attrs: {
          docxIndex: block.docxIndex,
          styleId: block.styleId ?? null,
          aiChanged: false,
          bookmarks: block.bookmarks ?? null,
          hiddenBookmarks: block.hiddenBookmarks ?? null,
          commentStarts: block.commentStarts ?? null,
          commentEnds: block.commentEnds ?? null,
          sdtShell: block.sdtShell ? JSON.stringify(block.sdtShell) : null,
          moveRevision: block.moveRevision ?? null,
          pPrChange: block.pPrChangeInfo ? JSON.stringify(block.pPrChangeInfo) : null,
          paraMarkDel: block.paraMarkDel ? JSON.stringify(block.paraMarkDel) : null,
          paraMarkIns: block.paraMarkIns ? JSON.stringify(block.paraMarkIns) : null,
          paraMarkRPrChange: block.paraMarkRPrChange
            ? JSON.stringify(block.paraMarkRPrChange)
            : null,
          numberingChange: block.numberingChange ? JSON.stringify(block.numberingChange) : null,
          sectPrChange: block.sectPrChange ? JSON.stringify(block.sectPrChange) : null,
          blockRevision: block.blockRevision ?? null,
          ruleOverlays: block.ruleOverlays ?? null,
          ...formatAttrs(block.format, block.runs),
        },
        content: runsToInline(block.runs ?? []),
      }
    case 'table': {
      const table = block.table ?? { rows: [[{ paras: [''] }]] }
      const node = tableModelToPmNode(
        table,
        block.docxIndex,
        block.blockRevision ?? null,
        rowCapTwips,
        budget ? budgetAvail(table, budget) : null,
        budget?.fit ?? null,
        budget?.paper ?? null,
        options.legacyTableIndent ?? false,
        options.defaultRun,
        followers,
      )

      if (block.sdtShell) node.attrs = { ...node.attrs, sdtShell: JSON.stringify(block.sdtShell) }
      return node
    }
    default: {
      const pictureKeepNext = inlinePictureKeepNext(block)
      return {
        type: 'docProtected',
        attrs: {
          docxIndex: block.docxIndex,
          blockRevision: block.blockRevision ?? null,
          sectPrChange: block.sectPrChange ? JSON.stringify(block.sectPrChange) : null,
          blockType: block.type,

          redact: (block.type === 'image' || block.brokenImage) &&
            typeof block.originalXml === 'string' && REDACT_RPR_RE.test(block.originalXml)
            ? redactLabelIn(block.originalXml)
            : null,
          styleId: block.styleId ?? null,
          pageBreakBefore: block.format?.pageBreakBefore ?? false,
          formatInlinePicture: pictureKeepNext !== undefined,
          keepNext: pictureKeepNext ?? null,
          label: block.label ?? block.type,
          previewText: block.previewText ?? '',
          imageDataUrl: block.imageDataUrl ?? null,
          oleProgId: block.oleProgId ?? null,
          imageWidthPx: block.imageWidthPx ?? null,
          imageHeightPx: block.imageHeightPx ?? null,
          imageCrop: block.imageCrop ?? null,
          imageEffects: block.imageEffects ?? null,
          imageFillRect: block.imageFillRect ?? null,
          imageLeadingText: block.imageLeadingText ?? null,
          imageLeadingFont: block.imageLeadingFont ?? null,
          imageLeadingExplicitSpaceWidthPx: block.imageLeadingExplicitSpaceWidthPx ?? null,
          imageLeadingImplicitSpaceCount: block.imageLeadingImplicitSpaceCount ?? null,
          imageParagraphIndentLeft: block.imageParagraphIndentLeft ?? null,
          imageParagraphIndentRight: block.imageParagraphIndentRight ?? null,
          imageParagraphIndentFirstLine: block.imageParagraphIndentFirstLine ?? null,
          imageParagraphSpaceBefore: block.imageParagraphSpaceBefore ?? null,
          imageParagraphSpaceAfter: block.imageParagraphSpaceAfter ?? null,
          imageParagraphSpaceBeforeAuto: block.imageParagraphSpaceBeforeAuto ?? null,
          imageParagraphSpaceAfterAuto: block.imageParagraphSpaceAfterAuto ?? null,
          imageParagraphAdditiveSpacing: block.imageParagraphAdditiveSpacing ?? null,
          imageParagraphLineTwips: block.imageParagraphLineTwips ?? null,
          imageParagraphLineRule: block.imageParagraphLineRule ?? null,
          imageMarkFont: block.imageMarkFont ?? null,
          imageMarkFontEastAsia: block.imageMarkFontEastAsia ?? null,
          imageMarkSizeHalfPoints: block.imageMarkSizeHalfPoints ?? null,
          imageEffectExtentTopPx: block.imageEffectExtentTopPx ?? null,
          imageEffectExtentBottomPx: block.imageEffectExtentBottomPx ?? null,
          imageAlign: block.imageAlign ?? null,
          imageIndentLeftTwips: block.imageIndentLeftTwips ?? null,
          imageWrap: block.imageWrap ?? null,
          imageBand: block.imageBand ?? false,
          imageWrapDistTopEmu: block.imageWrapDistTopEmu ?? null,
          imageWrapDistBottomEmu: block.imageWrapDistBottomEmu ?? null,
          imageWrapDistLeftEmu: block.imageWrapDistLeftEmu ?? null,
          imageWrapDistRightEmu: block.imageWrapDistRightEmu ?? null,
          imageZOrder: block.imageZOrder ?? null,
          imageOffsetXEmu: block.imageOffsetXEmu ?? null,
          imageOffsetYEmu: block.imageOffsetYEmu ?? null,
          imageRelV: block.imageRelV ?? null,
          imageRelH: block.imageRelH ?? null,
          imageAnchorLocked: block.imageAnchorLocked ?? false,
          imagePosH: block.imagePosH ?? null,
          imagePosV: block.imagePosV ?? null,
          imageRotDeg: block.imageRotDeg ?? null,
          imageFlipH: block.imageFlipH ?? false,
          imageFlipV: block.imageFlipV ?? false,
          imageBorder: block.imageBorder ?? null,
          table: displayTable(block.table ?? null, rowCapTwips, budget, options),
          fieldDisplay: block.fieldDisplay ?? null,
          diagramDisplay: block.diagramDisplay ?? null,
          decorative: block.decorative ?? false,
          ruleColorHex: block.ruleColorHex ?? null,
          ruleThicknessPx: block.ruleThicknessPx ?? null,
          ruleWidthPx: block.ruleWidthPx ?? null,
          brokenImage: block.brokenImage ?? false,
          invisibleMarker: block.invisibleMarker ?? false,
          anchorLine: block.anchorLine
            ? {
                styleId: block.anchorLine.styleId ?? null,
                ...formatAttrs(block.anchorLine.format),
                ...(block.anchorLine.clear ? { clear: block.anchorLine.clear } : {}),
              }
            : null,
          textboxes: block.textboxes ?? null,
          anchorSnapToGrid: block.anchorSnapToGrid ?? null,
          strayRuns: block.strayRuns ?? null,
          strayStyleId: block.strayStyleId ?? null,
          strayIndent: block.strayIndent ?? null,
          strayAlign: block.strayAlign ?? null,
          strayList: block.strayList ?? null,
          formulaDisplay: block.formulaDisplay ?? null,
          chartDisplay: block.chartDisplay ?? null,
        },
      }
    }
  }
}

function cellRowSpan(model: TableModel, row: number, cell: number, positions: number[][]): number {
  const current = model.rows[row][cell]
  if (current.vMerge !== 'restart') return 1
  const gridColumn = positions[row][cell]
  let span = 1
  for (let r = row + 1; r < model.rows.length; r++) {
    const index = positions[r].indexOf(gridColumn)
    if (index === -1 || model.rows[r][index].vMerge !== 'continue') break
    span++
  }
  return span
}

const cellBorderPx = borderDrawnPx

export function collapsedCellBw(
  row: TableModel['rows'][number],
  index: number,
): { l?: number; r?: number } | null {
  const cell = row[index]
  const l = collapsedEdgePx(cell.borders?.left, row[index - 1]?.borders?.right)
  const r = collapsedEdgePx(cell.borders?.right, row[index + 1]?.borders?.left)
  if (l === undefined && r === undefined) return null
  return { ...(l !== undefined ? { l } : {}), ...(r !== undefined ? { r } : {}) }
}

export function cellClipTwips(
  model: TableModel,
  rowIndex: number,
  cell: TableCell,
  rowSpan: number,
): number | null {
  if (rowSpan > 1 || model.rowHeightRules?.[rowIndex] !== 'exact') return null
  const h = model.rowHeightsTwips?.[rowIndex]
  if (!h) return null

  const padTop = cell.cellMarTwips?.top ?? model.cellMarTwips?.top ?? 0

  const bTop = cell.borders?.top ?? (rowIndex === 0 ? model.borders?.top : model.borders?.insideH)
  const bBottom =
    cell.borders?.bottom ??
    (rowIndex === model.rows.length - 1 ? model.borders?.bottom : model.borders?.insideH)
  const borderTwips = Math.round(((cellBorderPx(bTop) + cellBorderPx(bBottom)) / 2) * 15)
  return Math.max(0, h - padTop - borderTwips)
}

const FLOAT_SIDE_MIN_TWIPS = 1440

function floatSideWordless(followers: Block[], roomTwips: number): boolean {
  const fits = (widthPx: number | undefined) => (widthPx ?? Infinity) * 15 <= roomTwips
  let picture = false
  for (const b of followers) {
    if (b.hidden) continue
    if (b.type === 'table') {

      if (b.table?.floatPos) continue
      return picture
    }
    if (b.type === 'image') {
      if (!fits(b.imageWidthPx)) return false
      picture = true
      continue
    }
    if (b.type === 'passthrough') return false
    for (const r of b.runs ?? []) {
      if (r.text.trim() !== '') return false
      if (r.image && !r.image.rule) {
        if (!fits(r.image.widthPx)) return false
        picture = true
      }
    }
  }
  return picture
}

export function tableModelToPmNode(
  model: TableModel,
  docxIndex: number | null = null,
  blockRevision: Block['blockRevision'] | null = null,
  rowCapTwips: number | null = null,
  availTwips: number | null = null,
  fitTwips: number | null = null,
  paperTwips: number | null = null,
  legacyIndent = false,
  defaults?: RunDefaults,
  followers: Block[] = [],
): PmNode {
  if (rowCapTwips != null) model = capTableRowHeights(model, rowCapTwips)
  const resolved = resolveTableWidth(
    model,
    availTwips != null
      ? { avail: availTwips, fit: fitTwips ?? availTwips, paper: paperTwips ?? availTwips }
      : null,
    { legacyIndent, defaults },
  )
  model = resolved.model
  const positions = model.rows.map((row) => {
    let column = 0
    return row.map((cell) => {
      const at = column
      column += cell.colSpan ?? 1
      return at
    })
  })

  const rowSpans = model.rows.map((row, rowIndex) =>
    row.map((_, cellIndex) => cellRowSpan(model, rowIndex, cellIndex, positions)),
  )
  const rowspanCovered = model.rows.map(() => new Set<number>())
  model.rows.forEach((row, rowIndex) => {
    row.forEach((cell, cellIndex) => {
      const span = rowSpans[rowIndex]![cellIndex]!
      if (span <= 1) return
      const start = positions[rowIndex]![cellIndex]!
      const width = cell.colSpan ?? 1
      for (let below = rowIndex + 1; below < rowIndex + span; below++) {
        for (let column = start; column < start + width; column++) {
          rowspanCovered[below]?.add(column)
        }
      }
    })
  })

  const continuationRecords: Array<{ row: number; column: number; cell: TableCell }> = []

  const widthPx = model.colWidthsTwips
    ? model.colWidthsTwips.map((width) => Math.max(1, Math.round(width / 15)))
    : model.colWidthsPct?.map((width) => Math.max(24, Math.round(width * 6.24)))
  const hasHeaderRow =
    model.rows.length > 1 && model.rows[0].every((cell) => cell.bold || cell.fill !== undefined)

  const minHeightTwips = model.rows.reduce(
    (sum, _row, i) => sum + Math.max(model.rowHeightsTwips?.[i] ?? 0, 240),
    0,
  )
  const tblFloatSource = model.floatSide ?? null

  const sideRoom = tableFloatSideRoom(
    model.floatPos,
    model.colWidthsTwips?.reduce((a, b) => a + b, 0) ?? 0,
    fitTwips,
  )

  const bandFloat = (model.floatPos?.yTwips ?? 0) > 0 && minHeightTwips <= 6480
  const floatNoSideRoom =
    (model.floatPos?.vertAnchor ?? 'text') === 'text' &&
    sideRoom != null &&
    sideRoom.leftEdge &&
    sideRoom.roomTwips < FLOAT_SIDE_MIN_TWIPS &&
    !bandFloat &&
    !floatSideWordless(followers, sideRoom.roomTwips)
  const tblFloatSuppressed = tblFloatSource !== null && (minHeightTwips > 12960 || floatNoSideRoom)
  const tblFloat = tblFloatSuppressed ? null : tblFloatSource
  const table: PmNode = {
    type: 'docTable',
    attrs: {
      docxIndex,
      blockRevision,
      colWidthsPct: model.colWidthsPct ?? null,

      widthPx:
        !model.widthPct && model.colWidthsTwips && widthPx
          ? Math.max(
              widthPx.length,
              Math.ceil(model.colWidthsTwips.reduce((sum, width) => sum + width, 0) / 15 - 1e-6),
            )
          : null,
      widthPct: model.widthPct ?? null,
      cellMar: model.cellMarTwips ?? null,
      cellSpacingTwips: model.cellSpacingTwips ?? null,
      tblFill: model.fill ?? null,
      cellMarEdited: false,
      borders: model.borders ?? null,
      tblAlign: model.align ?? null,
      tblFloat,
      tblFloatSource,
      tblFloatSuppressed,
      tblFloatXTwips: model.floatPos?.xTwips ?? null,
      tblFloatYTwips: model.floatPos?.yTwips ?? null,
      tblFloatHorzAnchor: model.floatPos?.horzAnchor ?? null,
      tblFloatVertAnchor: model.floatPos?.vertAnchor ?? null,
      tblFloatXSpec: model.floatPos?.xSpec ?? null,
      tblFloatYSpec: model.floatPos?.ySpec ?? null,
      tblFloatDistance: model.floatPos?.distanceTwips ?? null,
      tblFloatWidthPx:
        tblFloatSource && widthPx ? widthPx.reduce((sum, width) => sum + width, 0) : null,
      tblFloatEdited: false,
      tblAutoFit: model.autoFit ?? (model.autoLayout ? 'contents' : 'fixed'),
      tblAutoFitEdited: false,
      tblFixedLayout: model.fixedLayout ?? false,
      tblDxaWidth: model.dxaWidth ?? false,
      tblOverWide: resolved.overWide,

      indentTwips:
        tblFloat && !(legacyIndent && marginHungFloat(model)) ? null : (model.indentTwips ?? null),
      tblStyleId: model.tblStyleId ?? null,
      tblLook: model.tableLook ?? null,
      tblLookEdited: false,
      bidiVisual: model.bidiVisual ?? false,
      tblCaption: model.caption ?? null,
      tblDescription: model.description ?? null,
      tblAltEdited: false,
      tblPrChange: model.tblPrChange ?? null,
      tblGridChange: model.tblGridChange ?? null,
      originalStructure: null,
      originalFormatting: null,

      continuationCells: null,
    },
    content: model.rows.map((row, rowIndex) => ({
      type: 'docTableRow',
      attrs: {
        heightTwips: model.rowHeightsTwips?.[rowIndex] ?? null,
        heightRule: model.rowHeightRules?.[rowIndex] ?? null,
        repeatHeader: model.repeatHeaderRows?.[rowIndex] ?? false,
        repeatHeaderEdited: false,
        cantSplit: model.rowCantSplit?.[rowIndex] ?? false,
        cantSplitEdited: false,
        rawTrPr: model.rawTrPrs?.[rowIndex] ?? null,
        rowRevision: model.rowRevisions?.[rowIndex] ?? null,
        trPrChange: model.rowPrChanges?.[rowIndex] ?? null,
        rawTblPrEx: model.rawTblPrExs?.[rowIndex] ?? null,
        tblPrExChange: model.rowTblPrExChanges?.[rowIndex] ?? null,
      },
      content: row.flatMap((cell, cellIndex): PmNode[] => {
        const start = positions[rowIndex][cellIndex]
        if (cell.vMerge === 'continue') {
          continuationRecords.push({ row: rowIndex, column: start, cell })

          if (rowspanCovered[rowIndex]?.has(start)) return []

          return [
            {
              type: hasHeaderRow && rowIndex === 0 ? 'docTableHeader' : 'docTableCell',
              attrs: {
                colspan: cell.colSpan ?? 1,
                rowspan: 1,

                colwidth: widthPx ? widthPx.slice(start, start + (cell.colSpan ?? 1)) : null,
                mergeGap: true,
                gridGap: true,
              },
              content: cellContentNodes({ ...cell, paras: [''], richParas: undefined }),
            },
          ]
        }
        const colspan = cell.colSpan ?? 1
        const rowspan = cellRowSpan(model, rowIndex, cellIndex, positions)
        return [
          {
            type: hasHeaderRow && rowIndex === 0 ? 'docTableHeader' : 'docTableCell',
            attrs: {
              colspan,
              rowspan,
              clipHeightTwips: cellClipTwips(model, rowIndex, cell, rowspan),
              colwidth: widthPx ? widthPx.slice(start, start + colspan) : null,
              gridGap: cell.gridGap ?? false,
              cellMar: cell.cellMarTwips ?? null,
              textDirection: cell.textDirection ?? null,
              noWrap: cell.noWrap ?? null,
              hideMark: cell.hideMark ?? false,
              tcPrEdited: false,
              fill: cell.fill ?? null,
              color: cell.styleColor ?? null,
              bold: cell.styleBold ?? false,
              align: cell.align ?? null,
              vAlign: cell.vAlign ?? null,
              borders: cell.borders ?? null,
              collapsedBw: collapsedCellBw(row, cellIndex),
              rawTcPr: cell.rawTcPr ?? null,
              cellRevision: cell.cellRevision ?? null,
              tcPrChange: cell.tcPrChange ?? null,

              cellMerge: cell.cellMerge ?? mergedAwayRecord(model, rowIndex, cellIndex, positions),
            },
            content: cellContentNodes(cell),
          },
        ]
      }),
    })),
  }
  table.attrs!.continuationCells =
    continuationRecords.length > 0 ? JSON.stringify(continuationRecords) : null
  table.attrs!.originalStructure = tableStructureSignature(table)
  table.attrs!.originalFormatting = tableFormattingSignature(table)
  return table
}

function cellContentNodes(cell: TableCell): PmNode[] {
  const paraNodes: PmNode[] = (
    cell.richParas?.length
      ? cell.richParas
      : (cell.paras.length > 0 ? cell.paras : ['']).map((text) => ({
          align: cell.align,
          runs: text === '' ? [] : [{ text, bold: cell.bold, color: cell.color }],
        }))
  ).map((paragraph) => {
    const list = 'list' in paragraph ? paragraph.list : undefined
    const styleId = ('styleId' in paragraph ? paragraph.styleId : undefined) ?? null
    return list
      ? {
          type: 'docListItem',
          attrs: {
            ...formatAttrs(paragraph, paragraph.runs),
            styleId,
            kind: list.kind,
            numId: list.numId,
            ilvl: list.ilvl,
          },
          content: runsToInline(paragraph.runs),
        }
      : {
          type: 'docParagraph',
          attrs: { ...formatAttrs(paragraph, paragraph.runs), styleId },
          content: runsToInline(paragraph.runs),
        }
  })

  const inserts: Array<{ at: number; node: PmNode }> = []
  const nested = cell.nestedTables ?? []
  for (let i = 0; i < nested.length; i++) {
    inserts.push({
      at: Math.min(cell.nestedTableAnchors?.[i] ?? paraNodes.length, paraNodes.length),
      node: { type: 'docNestedTable', attrs: { model: nested[i] } },
    })
  }

  const boxes = cell.anchoredBoxes ?? []
  const boxGroups = new Map<number, TextboxDisplay[]>()
  for (let i = 0; i < boxes.length; i++) {
    const at = Math.min(cell.anchoredBoxAnchors?.[i] ?? 0, paraNodes.length)
    const group = boxGroups.get(at)
    if (group) group.push(boxes[i])
    else boxGroups.set(at, [boxes[i]])
  }
  for (const [at, group] of boxGroups) {
    for (const boxes of splitCellBoxGroup(group)) {
      inserts.push({ at, node: { type: 'docCellBoxes', attrs: { boxes } } })
    }
  }
  const content = [...paraNodes]
  inserts.sort((a, b) => a.at - b.at)
  for (let i = inserts.length - 1; i >= 0; i--) {
    content.splice(inserts[i].at, 0, inserts[i].node)
  }
  return content
}

export function tableStructureSignature(table: PmNode): string {
  return JSON.stringify({
    widths: table.attrs?.colWidthsPct ?? null,
    widthPx: table.attrs?.widthPx ?? null,
    widthPct: table.attrs?.widthPct ?? null,
    autoFit: table.attrs?.tblAutoFit ?? null,
    autoFitEdited: table.attrs?.tblAutoFitEdited ?? false,
    cellMar: table.attrs?.cellMar ?? null,
    cellMarEdited: table.attrs?.cellMarEdited ?? false,
    tblStyle: table.attrs?.tblStyleId ?? null,
    tblAlign: table.attrs?.tblAlign ?? null,
    tblFloat: table.attrs?.tblFloat ?? null,
    tblFloatXTwips: table.attrs?.tblFloatXTwips ?? null,
    tblFloatYTwips: table.attrs?.tblFloatYTwips ?? null,
    tblFloatHorzAnchor: table.attrs?.tblFloatHorzAnchor ?? null,
    tblFloatVertAnchor: table.attrs?.tblFloatVertAnchor ?? null,
    tblFloatDistance: table.attrs?.tblFloatDistance ?? null,
    tblFloatEdited: table.attrs?.tblFloatEdited ?? false,
    tblLook: table.attrs?.tblLook ?? null,
    tblLookEdited: table.attrs?.tblLookEdited ?? false,
    tblCaption: table.attrs?.tblCaption ?? null,
    tblDescription: table.attrs?.tblDescription ?? null,
    tblAltEdited: table.attrs?.tblAltEdited ?? false,
    tblPrChange: table.attrs?.tblPrChange ?? null,
    tblGridChange: table.attrs?.tblGridChange ?? null,
    rows: (table.content ?? []).map((row) => [
      row.attrs?.heightTwips ?? null,
      row.attrs?.heightRule ?? null,
      row.attrs?.repeatHeader ?? false,
      row.attrs?.repeatHeaderEdited ?? false,
      row.attrs?.cantSplit ?? false,
      row.attrs?.cantSplitEdited ?? false,

      row.attrs?.rawTrPr ?? null,
      row.attrs?.rowRevision ?? null,
      row.attrs?.trPrChange ?? null,
      row.attrs?.rawTblPrEx ?? null,
      row.attrs?.tblPrExChange ?? null,
      ...(row.content ?? []).map((cell) => [
        cell.type,
        cell.attrs?.colspan ?? 1,
        cell.attrs?.rowspan ?? 1,
        cell.attrs?.colwidth ?? null,
        cell.attrs?.fill ?? null,
        cell.attrs?.color ?? null,
        cell.attrs?.bold ?? false,
        cell.attrs?.align ?? null,
        cell.attrs?.vAlign ?? null,
        cell.attrs?.borders ?? null,
        cell.attrs?.rawTcPr ?? null,
        cell.attrs?.cellRevision ?? null,
        cell.attrs?.tcPrChange ?? null,
        cell.attrs?.cellMerge ?? null,
        cell.attrs?.textDirection ?? null,
        cell.attrs?.cellMar ?? null,
        cell.attrs?.noWrap ?? null,
        cell.attrs?.tcPrEdited ?? false,
      ]),
    ]),
  })
}

function inlineFormattingSignature(content: PmNode[] | undefined): string[] {
  const styles: string[] = []
  for (const node of content ?? []) {

    const atom = node.type === 'docInlineImage'
    const style =
      node.type === 'text'
        ? JSON.stringify(
            [...(node.marks ?? [])]
              .sort((a, b) => a.type.localeCompare(b.type))
              .map((mark) => [mark.type, mark.attrs ?? null]),
          )
        : atom
          ? JSON.stringify([node.type, node.attrs?.widthPx ?? null, node.attrs?.heightPx ?? null])
          : node.type
    if (atom || styles[styles.length - 1] !== style) styles.push(style)
  }
  return styles
}

export function tableFormattingSignature(table: PmNode): string {
  return JSON.stringify(
    (table.content ?? []).map((row) =>
      (row.content ?? []).map((cell) =>
        (cell.content ?? []).map((paragraph) => [
          normalizedFormat(nodeFormat(paragraph)),

          paragraph.type === 'docListItem'
            ? [paragraph.attrs?.kind, paragraph.attrs?.numId, paragraph.attrs?.ilvl]
            : null,
          inlineFormattingSignature(paragraph.content),
        ]),
      ),
    ),
  )
}

function paragraphText(node: PmNode): string {
  return inlineToRuns(node.content ?? [])
    .map((run) => run.text)
    .join('')
}

function unwrapBlockRevisionXml(xml: string): string {
  const match = /^<w:(ins|del)\b[^>]*>([\s\S]*)<\/w:\1>$/.exec(xml)
  return match ? match[2] : xml
}

export function pmTableToModel(table: PmNode): TableModel {
  type ActiveSpan = {
    remaining: number
    span: number
    cell: Omit<TableModel['rows'][number][number], 'paras'>

    trackedCellMerge: unknown
    trackedTcPrChange: unknown

    first: boolean
  }
  let active = new Map<number, ActiveSpan>()
  const rows: TableModel['rows'] = []
  let maximumColumns = 0

  const continuationCells = new Map<string, TableCell>()
  const serializedContinuations = table.attrs?.continuationCells
  if (typeof serializedContinuations === 'string') {
    try {
      const records = JSON.parse(serializedContinuations) as Array<{
        row?: unknown
        column?: unknown
        cell?: unknown
      }>
      for (const record of records) {
        if (
          typeof record?.row === 'number' &&
          typeof record.column === 'number' &&
          record.cell &&
          typeof record.cell === 'object'
        ) {
          continuationCells.set(record.row + ':' + record.column, record.cell as TableCell)
        }
      }
    } catch {

    }
  }

  const layoutUntouched =
    typeof table.attrs?.originalStructure !== 'string' ||
    table.attrs.originalStructure === tableStructureSignature(table)
  if (!layoutUntouched) continuationCells.clear()
  const rowHeightsTwips: Array<number | null> = []
  const rowHeightRules: NonNullable<TableModel['rowHeightRules']> = []
  const repeatHeaderRows: Array<boolean | null> = []
  const rowCantSplit: Array<boolean | null> = []
  const rawTrPrs: Array<string | null> = []
  const rowRevisions: TableModel['rowRevisions'] = []
  const rowPrChanges: Array<PropChangeInfo | null> = []
  const rawTblPrExs: Array<string | null> = []
  const rowTblPrExChanges: Array<PropChangeInfo | null> = []
  for (const [rowIndex, rowNode] of (table.content ?? []).entries()) {
    rowHeightsTwips.push((rowNode.attrs?.heightTwips as number | null) ?? null)
    rowHeightRules.push(
      (rowNode.attrs?.heightRule as NonNullable<TableModel['rowHeightRules']>[number]) ?? null,
    )
    repeatHeaderRows.push(
      rowNode.attrs?.repeatHeaderEdited || table.attrs?.docxIndex == null
        ? !!rowNode.attrs?.repeatHeader
        : null,
    )
    rowCantSplit.push(
      rowNode.attrs?.cantSplitEdited || table.attrs?.docxIndex == null
        ? !!rowNode.attrs?.cantSplit
        : null,
    )
    rawTrPrs.push((rowNode.attrs?.rawTrPr as string | null) ?? null)
    rowRevisions.push(
      (rowNode.attrs?.rowRevision as NonNullable<TableModel['rowRevisions']>[number]) ?? null,
    )
    rowPrChanges.push((rowNode.attrs?.trPrChange as PropChangeInfo | null) ?? null)
    rawTblPrExs.push((rowNode.attrs?.rawTblPrEx as string | null) ?? null)
    rowTblPrExChanges.push((rowNode.attrs?.tblPrExChange as PropChangeInfo | null) ?? null)
    const entries: Array<{ column: number; cell: TableModel['rows'][number][number] }> = []
    const occupied = new Set<number>()
    for (const [column, span] of active) {
      const original = continuationCells.get(rowIndex + ':' + column)
      const merged = original && (original.colSpan ?? 1) === span.span ? original : undefined

      const tracked = (value: unknown, fallback: unknown): unknown =>
        value === null ? null : value !== undefined ? value : fallback
      entries.push({
        column,
        cell: {
          ...(merged ?? span.cell),
          paras: merged?.paras?.length ? merged.paras : [''],
          ...(merged?.richParas?.length ? { richParas: merged.richParas } : {}),

          ...(merged
            ? {
                cellMerge: (span.first
                  ? tracked(span.trackedCellMerge, merged.cellMerge)
                  : null) as TableCell['cellMerge'],
                tcPrChange: tracked(
                  span.trackedTcPrChange,
                  merged.tcPrChange,
                ) as TableCell['tcPrChange'],
              }
            : {}),
          colSpan: span.span > 1 ? span.span : undefined,
          vMerge: 'continue',
        },
      })
      for (let i = 0; i < span.span; i++) occupied.add(column + i)
    }

    const added = new Map<number, ActiveSpan>()
    let cursor = 0
    for (const cellNode of rowNode.content ?? []) {
      if (cellNode.attrs?.mergeGap) {

        while (occupied.has(cursor)) cursor++
        const gap = Math.max(1, Number(cellNode.attrs?.colspan) || 1)
        const record = continuationCells.get(rowIndex + ':' + cursor)
        const merged = record && (record.colSpan ?? 1) === gap ? record : undefined
        entries.push({
          column: cursor,
          cell: {
            ...(merged ?? {}),
            paras: merged?.paras?.length ? merged.paras : [''],
            ...(merged?.richParas?.length ? { richParas: merged.richParas } : {}),
            colSpan: gap > 1 ? gap : undefined,
            vMerge: 'continue',
          },
        })
        for (let i = 0; i < gap; i++) occupied.add(cursor + i)
        cursor += gap
        continue
      }
      while (occupied.has(cursor)) cursor++
      const colspan = Math.max(1, Number(cellNode.attrs?.colspan) || 1)
      const rowspan = Math.max(1, Number(cellNode.attrs?.rowspan) || 1)
      const style = {
        fill: (cellNode.attrs?.fill as string | null) ?? undefined,
        color: (cellNode.attrs?.color as string | null) ?? undefined,
        bold: cellNode.attrs?.bold ? true : undefined,
        align: (cellNode.attrs?.align as TableModel['rows'][number][number]['align']) ?? undefined,
        vAlign: (cellNode.attrs?.vAlign as TableCell['vAlign'] | null) ?? undefined,
        borders: (cellNode.attrs?.borders as TableCell['borders'] | null) ?? undefined,
        rawTcPr: (cellNode.attrs?.rawTcPr as string | null) ?? undefined,

        tcPrChange: propChangeField(
          cellNode.attrs?.tcPrChange,
          cellNode.attrs?.rawTcPr,
          'w:tcPrChange',
        ),
        cellMerge: propChangeField(
          cellNode.attrs?.cellMerge,
          cellNode.attrs?.rawTcPr,
          'w:cellMerge',
        ),
        gridGap: cellNode.attrs?.gridGap ? true : undefined,

        ...(cellNode.attrs?.tcPrEdited || table.attrs?.docxIndex == null
          ? {
              tcPrEdited: true,
              textDirection:
                (cellNode.attrs?.textDirection as TableCell['textDirection']) ?? 'lrTb',
              cellMarTwips: (cellNode.attrs?.cellMar as TableCell['cellMarTwips']) ?? {},
              noWrap: !!cellNode.attrs?.noWrap,
            }
          : {}),
      }
      const cellParas = (cellNode.content ?? []).filter(
        (n) => n.type === 'docParagraph' || n.type === 'docListItem',
      )

      const nestedModels: TableModel[] = []
      const nestedAnchors: number[] = []
      let paraCount = 0
      const cellBoxes: TextboxDisplay[] = []
      const cellBoxAnchors: number[] = []
      for (const n of cellNode.content ?? []) {
        if (n.type === 'docParagraph' || n.type === 'docListItem') paraCount++
        else if (n.type === 'docNestedTable' && n.attrs?.model) {
          nestedModels.push(n.attrs.model as TableModel)
          nestedAnchors.push(paraCount)
        } else if (n.type === 'docCellBoxes' && Array.isArray(n.attrs?.boxes)) {
          for (const box of n.attrs.boxes as TextboxDisplay[]) {
            cellBoxes.push(box)
            cellBoxAnchors.push(paraCount)
          }
        }
      }
      entries.push({
        column: cursor,
        cell: {
          ...style,
          paras: cellParas.map(paragraphText),
          richParas: cellParas.map((paragraph) => ({
            ...nodeFormat(paragraph),
            ...(paragraph.type === 'docListItem' && paragraph.attrs?.numId
              ? {
                  list: {
                    kind: (paragraph.attrs.kind as 'bullet' | 'ordered') ?? 'bullet',
                    numId: String(paragraph.attrs.numId),
                    ilvl: Number(paragraph.attrs.ilvl) || 0,
                  },
                }
              : {}),
            runs: inlineToRuns(paragraph.content ?? []),
          })),
          ...(nestedModels.length > 0
            ? { nestedTables: nestedModels, nestedTableAnchors: nestedAnchors }
            : {}),
          ...(cellBoxes.length > 0
            ? { anchoredBoxes: cellBoxes, anchoredBoxAnchors: cellBoxAnchors }
            : {}),
          colSpan: colspan > 1 ? colspan : undefined,
          vMerge: rowspan > 1 ? 'restart' : undefined,
        },
      })
      if (rowspan > 1)
        added.set(cursor, {
          remaining: rowspan - 1,
          span: colspan,
          cell: style,
          trackedCellMerge: cellNode.attrs?.cellMerge,
          trackedTcPrChange: cellNode.attrs?.tcPrChange,
          first: true,
        })
      for (let i = 0; i < colspan; i++) occupied.add(cursor + i)
      cursor += colspan
    }

    for (const [key, cell] of continuationCells) {
      const [recordRow, recordColumn] = key.split(':').map(Number)
      if (recordRow !== rowIndex || recordColumn === undefined) continue
      if (entries.some((entry) => entry.column === recordColumn)) continue
      entries.push({
        column: recordColumn,
        cell: {
          ...cell,
          paras: cell.paras?.length ? cell.paras : [''],
          ...(cell.richParas?.length ? { richParas: cell.richParas } : {}),
          colSpan: (cell.colSpan ?? 1) > 1 ? cell.colSpan : undefined,
          vMerge: 'continue',
        },
      })
      for (let i = 0; i < (cell.colSpan ?? 1); i++) occupied.add(recordColumn + i)
    }
    maximumColumns = Math.max(maximumColumns, occupied.size)
    rows.push(entries.sort((a, b) => a.column - b.column).map((entry) => entry.cell))

    const next = new Map<number, ActiveSpan>()
    for (const [column, span] of active) {

      if (span.remaining > 1)
        next.set(column, {
          ...span,
          remaining: span.remaining - 1,
          cell: { ...span.cell, cellMerge: undefined },
          first: false,
        })
    }
    for (const [column, span] of added) next.set(column, span)
    active = next
  }

  let colWidthsPct = (table.attrs?.colWidthsPct as number[] | null) ?? undefined
  let colWidthsTwips: number[] | undefined
  const firstRow = table.content?.[0]?.content ?? []
  const explicit = firstRow.flatMap((cell) => (cell.attrs?.colwidth as number[] | null) ?? [])
  if (explicit.length === maximumColumns && explicit.every((width) => width > 0)) {
    const total = explicit.reduce((sum, width) => sum + width, 0)
    colWidthsPct = explicit.map((width) => (width / total) * 100)
    colWidthsTwips = explicit.map((width) => Math.round(width * 15))
  } else if (colWidthsPct?.length !== maximumColumns) {
    colWidthsPct = Array.from({ length: maximumColumns }, () => 100 / maximumColumns)
  }
  const tblStyleAttr = table.attrs?.tblStyleId as string | null | undefined
  const isNew = table.attrs?.docxIndex == null
  const tablePropsEdited = (name: string): boolean => isNew || table.attrs?.[name] === true
  const visibleFloat =
    table.attrs?.tblFloat === 'left' || table.attrs?.tblFloat === 'right'
      ? (table.attrs.tblFloat as 'left' | 'right')
      : null
  const suppressedFloat =
    table.attrs?.tblFloatSuppressed &&
    (table.attrs?.tblFloatSource === 'left' || table.attrs?.tblFloatSource === 'right')
      ? (table.attrs.tblFloatSource as 'left' | 'right')
      : null
  const floatSide = visibleFloat ?? suppressedFloat
  const floatPosition =
    floatSide && (table.attrs?.tblFloatXTwips != null || table.attrs?.tblFloatYTwips != null)
      ? {
          xTwips: Number(table.attrs?.tblFloatXTwips) || 0,
          yTwips: Number(table.attrs?.tblFloatYTwips) || 0,
          ...(table.attrs?.tblFloatHorzAnchor
            ? {
                horzAnchor: table.attrs.tblFloatHorzAnchor as NonNullable<
                  TableModel['floatPos']
                >['horzAnchor'],
              }
            : {}),
          ...(table.attrs?.tblFloatVertAnchor
            ? {
                vertAnchor: table.attrs.tblFloatVertAnchor as NonNullable<
                  TableModel['floatPos']
                >['vertAnchor'],
              }
            : {}),
          ...(table.attrs?.tblFloatDistance
            ? {
                distanceTwips: table.attrs.tblFloatDistance as NonNullable<
                  TableModel['floatPos']
                >['distanceTwips'],
              }
            : {}),
        }
      : undefined
  return {
    rows,
    ...(colWidthsPct ? { colWidthsPct } : {}),
    ...(colWidthsTwips ? { colWidthsTwips } : {}),
    ...(table.attrs?.cellSpacingTwips
      ? { cellSpacingTwips: Number(table.attrs.cellSpacingTwips) }
      : {}),
    ...(table.attrs?.tblFill ? { fill: String(table.attrs.tblFill) } : {}),
    ...(rowHeightsTwips.some((h) => h !== null) ? { rowHeightsTwips, rowHeightRules } : {}),
    ...(repeatHeaderRows.some((value) => value !== null) ? { repeatHeaderRows } : {}),
    ...(rowCantSplit.some((value) => value !== null) ? { rowCantSplit } : {}),
    ...(rawTrPrs.some((r) => r !== null) ? { rawTrPrs } : {}),
    ...(rowRevisions.some((revision) => revision !== null) ? { rowRevisions } : {}),

    ...(rowPrChanges.some(Boolean) || rawTrPrs.some((r) => r?.includes('<w:trPrChange'))
      ? { rowPrChanges }
      : {}),
    ...(rawTblPrExs.some((r) => r !== null) ? { rawTblPrExs } : {}),
    ...(rowTblPrExChanges.some(Boolean) || rawTblPrExs.some((r) => r?.includes('<w:tblPrExChange'))
      ? { rowTblPrExChanges }
      : {}),
    ...(table.attrs?.tblPrChange !== undefined
      ? { tblPrChange: table.attrs.tblPrChange as PropChangeInfo | null }
      : {}),
    ...(table.attrs?.tblGridChange !== undefined
      ? { tblGridChange: table.attrs.tblGridChange as PropChangeInfo | null }
      : {}),

    ...(tblStyleAttr !== undefined ? { tblStyleId: tblStyleAttr ?? '' } : {}),

    ...(table.attrs?.tblAlign ? { align: table.attrs.tblAlign as TableModel['align'] } : {}),
    ...(tablePropsEdited('tblAutoFitEdited')
      ? { autoFit: table.attrs?.tblAutoFit as NonNullable<TableModel['autoFit']> }
      : {}),
    ...(tablePropsEdited('cellMarEdited') && table.attrs?.cellMar
      ? { cellMarTwips: table.attrs.cellMar as NonNullable<TableModel['cellMarTwips']> }
      : {}),
    ...(tablePropsEdited('tblFloatEdited')
      ? { floatSide, ...(floatPosition ? { floatPos: floatPosition } : {}) }
      : {}),
    ...(tablePropsEdited('tblLookEdited') && table.attrs?.tblLook
      ? { tableLook: table.attrs.tblLook as NonNullable<TableModel['tableLook']> }
      : {}),

    ...(table.attrs?.tblAltEdited ||
    (isNew && (table.attrs?.tblCaption || table.attrs?.tblDescription))
      ? {
          caption: String(table.attrs?.tblCaption ?? ''),
          description: String(table.attrs?.tblDescription ?? ''),
        }
      : {}),
  }
}

export function runsToInline(runs: Run[]): PmNode[] {
  const nodes: PmNode[] = []
  for (const run of runs) {
    const marks = runMarks(run)
    const atomMarks = marks.length > 0 ? { marks } : {}
    if (run.math) {
      nodes.push({
        type: 'docInlineMath',
        ...atomMarks,
        attrs: {
          omml: run.math.omml,
          mathml: inlineMathML(run.math.omml, !!run.math.display),
          display: !!run.math.display,

          latex: ommlToLatex(run.math.omml),
          text: run.text,
          sizeHalfPoints: run.sizeHalfPoints ?? null,
        },
      })
      if (run.math.breakAfter) nodes.push({ type: 'hardBreak', attrs: { mathBreak: true } })
      continue
    }
    if (run.ruby) {
      nodes.push({
        type: 'docRuby',
        ...atomMarks,
        attrs: { base: run.text, rt: run.ruby.rt, xml: run.ruby.xml },
      })
      continue
    }
    if (run.noteRef) {
      nodes.push({
        type: 'docNoteRef',
        ...atomMarks,
        attrs: {
          kind: run.noteRef.kind,
          id: run.noteRef.id,
          num: parseInt(run.text, 10) || 1,
          rawRPr: run.rawRPr ?? null,
        },
      })
      continue
    }

    const breakMarks = marks.length > 0 ? { marks } : {}
    // eslint-disable-next-line no-control-regex
    for (const segment of symDisplayText(run).split(/([\n\f\v\u001e])/)) {
      if (segment === '\n') nodes.push({ type: 'hardBreak', ...breakMarks })
      else if (segment === '\f')
        nodes.push({ type: 'hardBreak', attrs: { pageBreak: true }, ...breakMarks })
      else if (segment === '\v')
        nodes.push({ type: 'hardBreak', attrs: { colBreak: true }, ...breakMarks })
      else if (segment === '\u001e')
        nodes.push({ type: 'hardBreak', attrs: { wrapBreak: true }, ...breakMarks })
      else if (segment !== '') {
        nodes.push({ type: 'text', text: segment, ...(marks.length > 0 ? { marks } : {}) })
      }
    }

    if (run.image) {
      nodes.push({
        type: 'docInlineImage',
        ...atomMarks,
        attrs: {
          dataUrl: run.image.dataUrl,
          widthPx: run.image.widthPx ?? null,
          heightPx: run.image.heightPx ?? null,
          xml: run.image.xml,
          wrap: run.image.wrap ?? null,
          offsetXEmu: run.image.offsetXEmu ?? null,
          offsetYEmu: run.image.offsetYEmu ?? null,
          relV: run.image.relV ?? null,
          relH: run.image.relH ?? null,
          posH: run.image.posH ?? null,
          posV: run.image.posV ?? null,
          wrapDistTopEmu: run.image.wrapDistTopEmu ?? null,
          wrapDistBottomEmu: run.image.wrapDistBottomEmu ?? null,
          wrapDistLeftEmu: run.image.wrapDistLeftEmu ?? null,
          wrapDistRightEmu: run.image.wrapDistRightEmu ?? null,
          border: run.image.border ?? null,
          lineCenterV: run.image.lineCenterV ?? false,
          rotDeg: run.image.rotDeg ?? null,
          flipH: run.image.flipH ?? false,
          flipV: run.image.flipV ?? false,
          layers: run.image.layers ?? null,
          rule: run.image.rule
            ? {
                ...run.image.rule,
                ...(run.sizeHalfPoints ? { sizeHalfPoints: run.sizeHalfPoints } : {}),
                ...((run.fontAscii ?? run.font) ? { fontAscii: run.fontAscii ?? run.font } : {}),
              }
            : null,
          rawRPr: run.rawRPr ?? null,
        },
      })
    }
    if (run.xeTerm !== undefined) {
      nodes.push({ type: 'docXeMark', ...atomMarks, attrs: { term: run.xeTerm } })
    }
  }
  markLeadRule(nodes)
  return nodes
}

const isRuleNode = (n: PmNode): boolean => n.type === 'docInlineImage' && !!n.attrs?.rule

const textSizeOf = (n: PmNode): number | null =>
  (n.marks?.find((m) => m.type === 'docTextStyle')?.attrs?.sizeHalfPoints as number | null) ?? null

function markLeadRule(nodes: PmNode[]): void {
  const first = nodes[0]
  if (!first || !isRuleNode(first)) return
  const rest = nodes.slice(1).filter((n) => !isRuleNode(n))
  if (rest.length === 0) return
  const ruleSize = (first.attrs?.rule as { sizeHalfPoints?: number } | null)?.sizeHalfPoints
  const textSize = rest.map(textSizeOf).find((v) => v != null) ?? null
  const compact = textSize != null && (ruleSize ?? 0) < textSize
  first.attrs = { ...first.attrs, ...(compact ? { leadRule: true } : { leadRuleFull: true }) }
}

let nextZoteroFieldId = 1

function styleXorValue(run: Run, key: 'bold' | 'italic'): boolean | null {
  const eff = run.effective
  return eff?.styleXor?.includes(key) ? eff[key] : null
}

function runMarks(run: Run): PmMark[] {
  const marks: PmMark[] = []
  const cs = run.effective?.cs ? run.effective : undefined
  if (run.bold) marks.push({ type: 'bold' })
  if (run.italic) marks.push({ type: 'italic' })
  if (run.underline) marks.push({ type: 'underline' })
  if (run.strike) marks.push({ type: 'strike' })
  if (run.link)
    marks.push({
      type: 'link',
      attrs: {
        href: run.link.href,
        rId: run.link.rId ?? null,
        tooltip: run.link.tooltip ?? null,
        plain: run.link.plain === true,
      },
    })
  if (run.refField !== undefined)
    marks.push({
      type: 'refField',
      attrs: { name: run.refField, instr: run.refInstr ?? null, dirty: run.fldDirty === true },
    })
  if (run.sym) marks.push({ type: 'docSym', attrs: { font: run.sym.font, char: run.sym.char } })
  if (run.instrField !== undefined) {
    const isZotero = /^\s*(?:ADDIN\s+)?(?:ZOTERO_|CSL_)/i.test(run.instrField)
    let fieldId: number | null = null
    if (isZotero) {
      if (Number.isSafeInteger(run.zoteroFieldId) && Number(run.zoteroFieldId) > 0) {
        fieldId = Number(run.zoteroFieldId)
        nextZoteroFieldId = Math.max(nextZoteroFieldId, fieldId + 1)
      } else {
        fieldId = nextZoteroFieldId++
      }
    }
    marks.push({
      type: 'instrField',
      attrs: {
        instr: run.instrField,
        beginXml: run.fldBeginXml ?? null,
        dirty: run.fldDirty === true,
        fieldId,
        fieldPart: run.zoteroFieldPart ?? null,
      },
    })
  }
  if (run.sdtCheckboxXml !== undefined)
    marks.push({ type: 'ctrlCheckbox', attrs: { sdtPr: run.sdtCheckboxXml } })
  if (run.commentIds?.length)
    marks.push({ type: 'comment', attrs: { ids: run.commentIds.join(' ') } })
  if (run.ins) {
    marks.push({
      type: 'ins',
      attrs: {
        author: run.ins.author,
        date: run.ins.date ?? null,
        dateUtc: run.ins.dateUtc ?? null,
        id: run.ins.id ?? null,
        move: run.ins.move ?? null,
      },
    })
  }
  if (run.del) {
    marks.push({
      type: 'del',
      attrs: {
        author: run.del.author,
        date: run.del.date ?? null,
        dateUtc: run.del.dateUtc ?? null,
        id: run.del.id ?? null,
        move: run.del.move ?? null,
      },
    })
  }
  if (run.rPrChange) {
    marks.push({
      type: 'rprChange',
      attrs: {
        author: run.rPrChange.author,
        date: run.rPrChange.date ?? null,
        dateUtc: run.rPrChange.dateUtc ?? null,
        id: run.rPrChange.id ?? null,
        old: run.rPrChange.old ?? null,
        oldRPr: run.rPrChange.oldRPr ?? null,
      },
    })
  }
  if (
    run.color ||
    run.sizeHalfPoints ||
    run.font ||
    run.fontAscii ||
    run.charSpacingTwips !== undefined ||
    run.charScalePct ||
    run.kernHalfPoints !== undefined ||
    run.highlight ||
    run.shading ||
    run.shadingDisplay ||
    run.textOutline ||
    run.textEffect ||
    run.dstrike ||
    run.glow ||
    run.positionHalfPoints ||
    run.bdr ||
    run.vertAlign ||
    run.em ||
    run.bold === false ||
    run.italic === false ||
    run.caps ||
    run.vanish ||
    run.eastAsiaLang ||
    run.cs ||
    run.rtl !== undefined ||
    run.styleId ||
    run.rawRPr ||
    run.effective?.styleXor?.length
  ) {

    const scaleX =
      run.charScalePct && !/\s/.test(run.text) && !run.underline && !run.strike && !run.link
        ? charScaleXAttr(run.text, run.charScalePct, charScaleEm(run.text, run.charScalePct))
        : null

    if (typeof run.rawRPr === 'string' && REDACT_RPR_RE.test(run.rawRPr)) {
      marks.push({
        type: 'redaction',

        attrs: { label: redactLabelIn(run.rawRPr), rawRPr: run.rawRPr },
      })
    }
    marks.push({
      type: 'docTextStyle',
      attrs: {
        color: run.color ?? null,
        sizeHalfPoints: run.sizeHalfPoints ?? null,
        font: run.font ?? null,
        eaSlotEmpty: run.eaSlotEmpty ?? null,
        fontAscii: run.fontAscii ?? null,
        eastAsiaFont: run.eastAsiaFont ?? null,

        csFont: run.csFont && (run.cs || textHasComplexScript(run.text)) ? run.csFont : null,
        charSpacingTwips: run.charSpacingTwips ?? null,
        charScaleEm: run.charScalePct && !scaleX ? charScaleEm(run.text, run.charScalePct) : null,
        charScaleX: scaleX,
        charScalePct: run.charScalePct ?? null,
        kern: wordKerns(run.kernHalfPoints, run.sizeHalfPoints) ?? null,
        kernHalfPoints: run.kernHalfPoints ?? null,
        highlight: run.highlight ?? null,
        shading: run.shading ?? null,
        shadingDisplay: run.shadingDisplay ?? null,
        textOutline: run.textOutline ? JSON.stringify(run.textOutline) : null,
        textEffect: run.textEffect ?? null,
        dstrike: run.dstrike ?? null,
        glow: run.glow ? JSON.stringify(run.glow) : null,
        positionHalfPoints: run.positionHalfPoints ?? null,
        bdr: run.bdr ? JSON.stringify(run.bdr) : null,
        vertAlign: run.vertAlign ?? null,
        em: run.em ?? null,
        boldOff: run.bold === false || null,
        italicOff: run.italic === false || null,
        caps: run.caps ?? null,
        vanish: run.vanish ?? null,
        vanishOwn: run.vanishOwn ?? null,
        eaLang: run.eastAsiaLang ?? null,
        cs: run.cs ?? null,
        rtl: run.rtl ?? null,
        styleId: run.styleId ?? null,
        rawRPr: run.rawRPr ?? null,
        themeRFonts: run.themeRFonts ? JSON.stringify(run.themeRFonts) : null,
        themeColor: run.themeColor ?? null,

        csSize: cs && run.sizeHalfPoints === undefined ? cs.sizeHalfPoints : null,

        csBold: run.bold === undefined ? (cs?.bold ?? styleXorValue(run, 'bold')) : null,
        csItalic: run.italic === undefined ? (cs?.italic ?? styleXorValue(run, 'italic')) : null,
        tblRun: tableStyleRunAttr(run.effective),
      },
    })
  }
  return marks
}

export interface SavePlan {
  saveBlocks: SaveBlock[]

  chartPatches: Array<{ partPath: string; patch: ChartPatch }>

  saveBlockIndexByDocx: Map<number, number>

  changedCount: number

  deletedCount: number
  totalOriginal: number

  newPictures: Record<string, { base64: string; mime: NewImage['mime'] }>

  trailingSectPrChange?: 'accept' | 'reject'
}

const ZOTERO_FIELD_INSTR_RE = /^\s*(?:ADDIN\s+)?(?:ZOTERO_|CSL_)/i
type ZoteroFieldPart = 'single' | 'begin' | 'inside' | 'end'
interface ZoteroTextRef {
  blockIndex: number

  leafIndex: number
  node: PmNode
  markIndex: number
  instr: string
  fieldId: number | null
  part: string | null
}

export function normalizeZoteroFieldParts(doc: PmNode): PmNode {
  const blocks = doc.content ?? []
  const refs: ZoteroTextRef[] = []
  const leafCounts: number[] = []
  const collect = (node: PmNode, blockIndex: number) => {
    if (node.content) {
      for (const child of node.content) collect(child, blockIndex)
      return
    }
    const leafIndex = leafCounts[blockIndex]++
    if (node.text === undefined) return
    const markIndex = (node.marks ?? []).findIndex(
      (m) => m.type === 'instrField' && ZOTERO_FIELD_INSTR_RE.test(String(m.attrs?.instr ?? '')),
    )
    if (markIndex < 0) return
    const attrs = node.marks![markIndex].attrs ?? {}
    const id = Number(attrs.fieldId)
    refs.push({
      blockIndex,
      leafIndex,
      node,
      markIndex,
      instr: String(attrs.instr ?? ''),
      fieldId: Number.isSafeInteger(id) && id > 0 ? id : null,
      part: typeof attrs.fieldPart === 'string' ? attrs.fieldPart : null,
    })
  }
  blocks.forEach((block, index) => {
    leafCounts[index] = 0
    collect(block, index)
  })
  if (refs.length === 0) return doc

  let nextId = Math.max(0, ...refs.map((ref) => ref.fieldId ?? 0)) + 1

  const touches = (prev: ZoteroTextRef, next: ZoteroTextRef) =>
    prev.blockIndex === next.blockIndex
      ? next.leafIndex === prev.leafIndex + 1
      : next.blockIndex === prev.blockIndex + 1 &&
        prev.leafIndex === leafCounts[prev.blockIndex] - 1 &&
        next.leafIndex === 0
  const lostId = new Set<ZoteroTextRef>()
  for (let i = 0; i < refs.length; i++) {
    const ref = refs[i]
    if (ref.fieldId !== null) continue
    const prev = refs[i - 1]
    const joins =
      prev !== undefined && lostId.has(prev) && prev.instr === ref.instr && touches(prev, ref)
    ref.fieldId = joins ? prev.fieldId : nextId++
    ref.part = null
    lostId.add(ref)
  }
  const groups = new Map<number, ZoteroTextRef[]>()
  const order = new Map<ZoteroTextRef, number>()
  refs.forEach((ref, index) => {
    order.set(ref, index)
    groups.set(ref.fieldId!, [...(groups.get(ref.fieldId!) ?? []), ref])
  })
  const isParagraphBlock = (index: number) => {
    const type = blocks[index]?.type
    return type === 'docParagraph' || type === 'docHeading' || type === 'docListItem'
  }
  const desired = new Map<PmNode, { markIndex: number; fieldId: number; part: ZoteroFieldPart }>()
  for (const [id, members] of groups) {
    const segments: ZoteroTextRef[][] = [[members[0]]]
    for (let i = 1; i < members.length; i++) {
      const prev = members[i - 1]
      const cur = members[i]

      let split = refs
        .slice(order.get(prev)! + 1, order.get(cur)!)
        .some((between) => between.fieldId !== id)
      for (let b = prev.blockIndex + 1; b < cur.blockIndex && !split; b++) {
        split = !isParagraphBlock(b)
      }
      if (split) segments.push([cur])
      else segments[segments.length - 1].push(cur)
    }
    segments.forEach((segment, si) => {
      const fieldId = si === 0 ? id : nextId++
      segment.forEach((ref, ri) => {
        const part: ZoteroFieldPart =
          segment.length === 1
            ? 'single'
            : ri === 0
              ? 'begin'
              : ri === segment.length - 1
                ? 'end'
                : 'inside'
        const idAttr = Number(ref.node.marks![ref.markIndex].attrs?.fieldId)
        if (idAttr !== fieldId || ref.part !== part)
          desired.set(ref.node, { markIndex: ref.markIndex, fieldId, part })
      })
    })
  }
  if (desired.size === 0) return doc

  const rebuild = (node: PmNode): PmNode => {
    const want = desired.get(node)
    if (want) {
      const marks = node.marks!.map((mark, i) =>
        i === want.markIndex
          ? { ...mark, attrs: { ...mark.attrs, fieldId: want.fieldId, fieldPart: want.part } }
          : mark,
      )
      return { ...node, marks }
    }
    if (!node.content) return node
    let changed = false
    const content = node.content.map((child) => {
      const next = rebuild(child)
      if (next !== child) changed = true
      return next
    })
    return changed ? { ...node, content } : node
  }
  return rebuild(doc)
}

export function pmDocToSavePlan(inputDoc: PmNode, originalBlocks: Block[]): SavePlan {
  newPictures.clear()
  newPictureSeq = 0
  newPictureTokenOf = new WeakMap()
  const doc = normalizeZoteroFieldParts(inputDoc)
  const originalByIndex = new Map<number, Block>()
  for (const block of originalBlocks) {
    if (!block.hidden && block.docxIndex !== null) originalByIndex.set(block.docxIndex, block)
  }

  const hasZOrderEdit = (nodes: PmNode[] | undefined): boolean => {
    for (const n of nodes ?? []) {
      if (n.type === 'docProtected' && n.attrs?.blockType === 'image') {
        const idx = n.attrs.docxIndex as number | null | undefined
        const orig = idx !== null && idx !== undefined ? originalByIndex.get(idx) : undefined
        if (orig) {
          const wrap = (n.attrs.imageWrap as ImageWrap | null) ?? null
          const z = n.attrs.imageZOrder != null ? Number(n.attrs.imageZOrder) : undefined
          if (wrap !== (orig.imageWrap ?? null) || (z !== undefined && z !== orig.imageZOrder))
            return true
        }
      }
      if (hasZOrderEdit(n.content)) return true
    }
    return false
  }
  const harmonizeZOrders =
    originalBlocks.some((b) => b.imageZOrderNormalized) && hasZOrderEdit(doc.content)

  const sdtGroupOf = new Map<number, number>()
  const sdtGroupShells = new Map<number, SdtShell>()

  const sdtGroupFirst = new Map<number, number>()
  const sdtGroupLast = new Map<number, number>()
  for (const block of originalBlocks) {
    const shell = block.sdtShell
    if (block.hidden || block.docxIndex === null || shell?.group === undefined) continue
    sdtGroupOf.set(block.docxIndex, shell.group)
    if (!sdtGroupFirst.has(shell.group)) sdtGroupFirst.set(shell.group, block.docxIndex)
    sdtGroupLast.set(shell.group, block.docxIndex)
    const agg = sdtGroupShells.get(shell.group)
    if (!agg) sdtGroupShells.set(shell.group, { ...shell })
    else {
      if (shell.openXml) agg.openXml = shell.openXml
      if (shell.closeXml) agg.closeXml = shell.closeXml
    }
  }
  const sdtGroupEmits = new Map<
    number,
    Array<{ at: number; idx: number; open: boolean; close: boolean }>
  >()

  const saveBlocks: SaveBlock[] = []
  const chartPatches: Array<{ partPath: string; patch: ChartPatch }> = []
  const saveBlockIndexByDocx = new Map<number, number>()
  let changedCount = 0
  const usedIndexes = new Set<number>()

  const mapAnchor = (idx: number) => saveBlockIndexByDocx.set(idx, saveBlocks.length)

  const recordSdtEmit = (node: PmNode, sb: SaveBlock, at: number) => {
    const idx = node.attrs?.docxIndex as number | null | undefined
    if (idx === null || idx === undefined) return
    if (saveBlockIndexByDocx.get(idx) !== at) return
    const group = sdtGroupOf.get(idx)
    if (group === undefined) return
    const shell = sdtGroupShells.get(group)!
    let open = false
    let close = false
    if (sb.kind === 'original') {
      const original = originalByIndex.get(idx)
      open = !!original?.sdtShell?.openXml
      close = !!original?.sdtShell?.closeXml
    } else if (sb.kind === 'generated') {
      open = !!sb.block.sdtShell?.openXml
      close = !!sb.block.sdtShell?.closeXml
    } else if (sb.kind === 'xml') {
      open = !!shell.openXml && sb.xml.startsWith(shell.openXml)
      close = !!shell.closeXml && sb.xml.endsWith(shell.closeXml)
    }

    open = open && sdtGroupFirst.get(group) === idx
    close = close && sdtGroupLast.get(group) === idx
    let emits = sdtGroupEmits.get(group)
    if (!emits) sdtGroupEmits.set(group, (emits = []))
    emits.push({ at, idx, open, close })
  }

  for (const node of doc.content ?? []) {
    const revision = node.attrs?.blockRevision as {
      kind: 'ins' | 'del'
      author: string
      date?: string
      id?: string
    } | null
    const pushBlock = (input: SaveBlock) => {
      let block = input
      const idx = node.attrs?.docxIndex as number | null | undefined
      if (node.type === 'docProtected' && node.attrs?.formatInlinePicture &&
          idx != null && saveBlockIndexByDocx.get(idx) === saveBlocks.length && !revision &&
          (input.kind === 'original' || input.kind === 'xml')) {
        const original = originalByIndex.get(idx)!
        const prior = inlinePictureKeepNext(original)
        const current = node.attrs.keepNext as boolean | null
        if (prior !== undefined && current !== prior) {
          const xml = input.kind === 'xml' ? input.xml : original.originalXml!
          const patched = patchParagraphLayoutXml(xml, rawPPrOf(xml),
            { keepNext: current ?? undefined }, { keepNext: prior ?? undefined })
          if (patched !== undefined) {
            if (input.kind === 'original') changedCount++
            block = { ...input, kind: 'xml', xml: patched, docxIndex: idx }
          }
        }
      }
      recordSdtEmit(node, block, saveBlocks.length)
      saveBlocks.push(revision ? { ...block, revision } : block)
    }
    if (node.type === 'docTable') {
      const idx = node.attrs?.docxIndex as number | null
      const original =
        idx !== null && idx !== undefined && !usedIndexes.has(idx)
          ? originalByIndex.get(idx)
          : undefined
      const model = pmTableToModel(node)
      if (original?.type === 'table') {
        usedIndexes.add(idx!)
        mapAnchor(idx!)
        const structurallyUnchanged =
          node.attrs?.originalStructure === tableStructureSignature(node)
        const formattingUnchanged =
          node.attrs?.originalFormatting === tableFormattingSignature(node)
        if (
          original.blockRevision &&
          !revision &&
          structurallyUnchanged &&
          formattingUnchanged &&
          original.originalXml
        ) {
          changedCount++
          pushBlock({ kind: 'xml', xml: unwrapBlockRevisionXml(original.originalXml) })
          continue
        }
        const tableTexts =
          structurallyUnchanged && formattingUnchanged
            ? tableTextsPatchFromModel(model, original)
            : null
        if (structurallyUnchanged && formattingUnchanged && tableTexts && original.originalXml) {
          changedCount++
          pushBlock({ kind: 'xml', xml: patchTableCellTexts(original.originalXml, tableTexts) })
        } else if (structurallyUnchanged && formattingUnchanged) {
          pushBlock({ kind: 'original', docxIndex: idx! })
        } else {
          changedCount++
          pushBlock({
            kind: 'xml',
            xml: generateTableModelXml(model, original.originalXml ?? undefined),
          })
        }
      } else {
        changedCount++
        pushBlock({ kind: 'xml', xml: generateTableModelXml(model) })
      }
      continue
    }
    if (node.type === 'docProtected') {
      const idx = node.attrs?.docxIndex as number | null
      if (idx !== null && idx !== undefined && originalByIndex.has(idx) && !usedIndexes.has(idx)) {
        usedIndexes.add(idx)
        mapAnchor(idx)
        const original = originalByIndex.get(idx)!
        if (original.blockRevision && !revision && original.originalXml) {
          changedCount++
          pushBlock({ kind: 'xml', xml: unwrapBlockRevisionXml(original.originalXml) })
          continue
        }
        const sectMode = original.sectPrChange
          ? sectPrChangeMode(node.attrs?.sectPrChange as string | null | undefined)
          : null
        if (sectMode && original.originalXml) {
          changedCount++
          pushBlock({
            kind: 'xml',
            xml: resolvePropChangeXml(original.originalXml, 'w:sectPrChange', sectMode),
          })
          continue
        }
        const imagePatch = imagePatchOf(node, original)
        const tableTexts = tableTextsPatch(node, original)
        const textboxTexts = textboxParasPatch(node, original)
        const textboxSizes = textboxSizesPatch(node, original)
        const textboxStyles = textboxStylesPatch(node, original)
        const shapeWrapChanges = shapeWrapPatchOf(node, original)
        const textboxOffsetX =
          node.attrs?.imageOffsetXEmu != null ? Number(node.attrs.imageOffsetXEmu) : undefined
        const textboxOffsetY =
          node.attrs?.imageOffsetYEmu != null ? Number(node.attrs.imageOffsetYEmu) : undefined
        const textboxPositionChanged =
          !!original.textboxes?.length &&
          textboxOffsetX !== undefined &&
          textboxOffsetY !== undefined &&
          (textboxOffsetX !== original.imageOffsetXEmu ||
            textboxOffsetY !== original.imageOffsetYEmu)
        const fieldText = fieldTextPatch(node, original)
        const formulaTokens = formulaTokensPatch(node, original)

        const chartPatch = chartPatchOf(node, original)
        if (chartPatch) {
          changedCount++
          chartPatches.push(chartPatch)
        }

        const chartDisplay = node.attrs?.chartDisplay as ChartDisplay | null
        const chartSize =
          chartDisplay?.widthPx &&
          chartDisplay.heightPx &&
          (chartDisplay.widthPx !== original.chartDisplay?.widthPx ||
            chartDisplay.heightPx !== original.chartDisplay?.heightPx)
            ? { w: chartDisplay.widthPx, h: chartDisplay.heightPx }
            : null
        const imageReplace =
          original.type === 'image'
            ? (node.attrs?.imageReplace as { base64: string; mime: string } | null)
            : null
        if ((imagePatch || imageReplace) && original.originalXml) {
          changedCount++
          let xml = imagePatch
            ? patchImageParagraphXml(original.originalXml, imagePatch)
            : original.originalXml
          if (imagePatch?.wrap !== undefined) {
            const posOffset =
              imagePatch.posOffsetX !== undefined && imagePatch.posOffsetY !== undefined
                ? { x: imagePatch.posOffsetX, y: imagePatch.posOffsetY }
                : undefined
            const marginAlign =
              posOffset === undefined && imagePatch.posH && imagePatch.posV
                ? { h: imagePatch.posH, v: imagePatch.posV }
                : undefined

            xml = applyImageWrap(
              xml,
              imagePatch.wrap,
              posOffset,
              marginAlign,
              imagePatch.zOrder ?? original.imageZOrder,
            )
          } else if (
            imagePatch?.zOrder !== undefined &&
            (node.attrs?.imageWrap as ImageWrap | null) != null
          ) {

            xml = applyImageZOrder(xml, imagePatch.zOrder)
          } else if (
            imagePatch &&
            (imagePatch.posOffsetX !== undefined || imagePatch.posOffsetY !== undefined)
          ) { /* Keep the authored stacking order for a position-only change. */ } else if (
            harmonizeZOrders &&
            original.type === 'image' &&
            original.imageZOrderNormalized &&
            (node.attrs?.imageWrap as ImageWrap | null) != null
          ) {

            xml = applyImageZOrder(xml, original.imageZOrder)
          }
          pushBlock({
            kind: 'xml',
            xml,
            ...(imageReplace
              ? {
                  replaceImage: {
                    base64: imageReplace.base64,
                    mime: imageReplace.mime as NewImage['mime'],
                  },
                }
              : {}),
          })
        } else if (tableTexts && original.originalXml) {
          changedCount++
          pushBlock({ kind: 'xml', xml: patchTableCellTexts(original.originalXml, tableTexts) })
        } else if (
          (textboxTexts ||
            textboxSizes ||
            textboxStyles ||
            textboxPositionChanged ||
            shapeWrapChanges.length > 0) &&
          original.originalXml
        ) {
          changedCount++
          let xml = original.originalXml
          if (textboxTexts) xml = patchTextboxParas(xml, textboxTexts)
          if (textboxSizes) xml = patchTextboxSizes(xml, textboxSizes)
          if (textboxStyles) xml = patchShapeStyles(xml, textboxStyles)
          for (const change of [...shapeWrapChanges].sort((a, b) => b.index - a.index)) {
            const location = { shapeId: change.shapeId, boxIndex: change.index }
            if (change.wrapChanged) {
              xml = applyShapeWrapAt(
                xml,
                location,
                change.wrap,
                change.zChanged ? change.z : undefined,
              )
            } else if (change.zChanged) {
              xml = applyShapeZOrderAt(xml, location, change.z ?? 0)
            }
          }
          const mirrored = node.attrs?.imageWrap as ImageWrap | typeof SHAPE_INLINE_WRAP | null

          if (textboxPositionChanged && mirrored !== SHAPE_INLINE_WRAP) {
            const firstBox = (node.attrs?.textboxes as TextboxDisplay[] | undefined)?.[0]
            const wrap =
              (firstBox ? shapeWrapOf(firstBox) : null) ??
              mirrored ??
              original.imageWrap ??
              'square-left'
            const rank =
              firstBox?.z !== undefined
                ? Number(firstBox.z)
                : node.attrs?.imageZOrder != null
                  ? Number(node.attrs.imageZOrder)
                  : undefined
            xml = applyImageWrap(
              xml,
              wrap,
              { x: textboxOffsetX!, y: textboxOffsetY! },
              undefined,
              rank,
            )
          }
          pushBlock({ kind: 'xml', xml })
        } else if (fieldText && original.originalXml) {
          changedCount++
          pushBlock({ kind: 'xml', xml: patchFieldParagraphXml(original.originalXml, fieldText) })
        } else if (formulaTokens && original.originalXml) {
          changedCount++
          pushBlock({ kind: 'xml', xml: patchMathTokens(original.originalXml, formulaTokens) })
        } else if (chartSize && original.originalXml) {
          changedCount++
          pushBlock({
            kind: 'xml',
            xml: patchDrawingExtent(original.originalXml, chartSize.w, chartSize.h),
          })
        } else if (
          harmonizeZOrders &&
          original.type === 'image' &&
          original.imageZOrderNormalized &&
          original.imageWrap &&
          original.originalXml
        ) {

          changedCount++
          pushBlock({
            kind: 'xml',
            xml: applyImageZOrder(original.originalXml, original.imageZOrder),
          })
        } else {
          pushBlock({ kind: 'original', docxIndex: idx })
        }
      } else if (idx !== null && idx !== undefined && originalByIndex.has(idx)) {

        const original = originalByIndex.get(idx)!
        const image = imageFromProtectedAttrs(node)
        if (image) {
          changedCount++
          pushBlock({ kind: 'image', image })
        } else if (original.originalXml) {
          changedCount++
          pushBlock({ kind: 'xml', xml: stripAnchorMarkers(original.originalXml) })
        } else {
          console.warn('dropping unclonable copy of protected block', node.attrs?.label)
        }
      } else if (node.attrs?.genXml) {

        changedCount++
        let xml = String(node.attrs.genXml)
        const table = node.attrs?.table as TableModel | null
        if (table && node.attrs?.blockType === 'table') {
          xml = patchTableCellTexts(
            xml,
            table.rows.map((row) => row.map((cell) => cell.paras)),
          )
        }

        const genField = node.attrs?.fieldDisplay as FieldDisplay | null
        if (genField?.kind === 'tocLine' && genField.right) {
          xml = patchFieldParagraphXml(xml, { right: genField.right })
        }

        const genTextboxes = node.attrs?.textboxes as TextboxDisplay[] | null
        const hasNonEmptyTextbox =
          genTextboxes != null &&
          genTextboxes.length > 0 &&
          genTextboxes.some((box) => box.paras.some((p) => p.runs.some((r) => r.text !== '')))
        if (hasNonEmptyTextbox) {

          xml = patchTextboxParas(xml, {
            byIndex: genTextboxes!.map((box) =>
              box.paras.map((p) => ({ runs: mergeRuns(p.runs), align: p.align ?? null })),
            ),
          })
        }

        const genBox = genTextboxes?.length === 1 ? genTextboxes[0] : null
        if (genBox && (genBox.widthPx || genBox.heightPx)) {
          xml = patchTextboxSizes(xml, [
            {
              wPx: genBox.widthPx ?? null,
              hPx: isStraightLineKind(genBox.prst) ? null : (genBox.heightPx ?? null),
            },
          ])
        }
        if (genBox) {
          xml = patchShapeStyles(xml, [
            {
              fillHex: genBox.fill ?? null,
              borderHex: genBox.borderColor ?? null,

              rotDeg: genBox.rotDeg ?? undefined,
              borderWidthPx: genBox.borderWidthPx ?? undefined,
            },
          ])
        }

        const genWrap = node.attrs?.imageWrap as ImageWrap | typeof SHAPE_INLINE_WRAP | null
        const genOffsetX =
          node.attrs?.imageOffsetXEmu != null ? Number(node.attrs.imageOffsetXEmu) : undefined
        const genOffsetY =
          node.attrs?.imageOffsetYEmu != null ? Number(node.attrs.imageOffsetYEmu) : undefined
        const genShape = {
          shapeId: (node.attrs?.textboxes as TextboxDisplay[] | undefined)?.[0]?.shapeId,
          boxIndex: 0,
        }
        if (genWrap === SHAPE_INLINE_WRAP) {
          xml = applyShapeWrapAt(xml, genShape, null)
        } else if (genWrap !== undefined && genWrap !== null) {
          const posOffset =
            genOffsetX !== undefined && genOffsetY !== undefined
              ? { x: genOffsetX, y: genOffsetY }
              : undefined

          xml = posOffset
            ? applyImageWrap(xml, genWrap, posOffset)
            : applyShapeWrapAt(xml, genShape, genWrap)
        }
        const genZ = node.attrs?.imageZOrder != null ? Number(node.attrs.imageZOrder) : undefined
        if (genZ !== undefined && genWrap !== SHAPE_INLINE_WRAP)
          xml = applyShapeZOrderAt(xml, genShape, genZ)
        pushBlock({ kind: 'xml', xml })
      } else if (node.attrs?.genImage) {
        changedCount++
        const image = { ...(node.attrs.genImage as NewImage) }
        if (node.attrs.imageWidthPx) image.widthPx = Number(node.attrs.imageWidthPx)
        if (node.attrs.imageHeightPx) image.heightPx = Number(node.attrs.imageHeightPx)
        const align = node.attrs.imageAlign as NewImage['align'] | null
        if (align) image.align = align

        applyImageFloatAttrs(image, node.attrs)
        if (node.attrs.imageZOrder != null) image.zOrder = Number(node.attrs.imageZOrder)
        if (node.attrs.imageRotDeg) image.rotDeg = Number(node.attrs.imageRotDeg)
        if (node.attrs.imageFlipH) image.flipH = true
        if (node.attrs.imageFlipV) image.flipV = true
        pushBlock({ kind: 'image', image })
      } else if (node.attrs?.genChart) {

        changedCount++
        const spec = { ...(node.attrs.genChart as NewChart) }
        const display = node.attrs.chartDisplay as ChartDisplay | null
        if (display) {
          if (display.title !== undefined) spec.title = display.title
          spec.categories = display.categories
          spec.series = display.series.map((s, i) => ({
            name: s.name ?? spec.series[i]?.name ?? t('editorChartSeries', { num: i + 1 }),
            values: s.values,
          }))
        }
        pushBlock({
          kind: 'chart',
          chart: spec,
          ...(display?.widthPx && display.heightPx
            ? { extentPx: { w: display.widthPx, h: display.heightPx } }
            : {}),
        })
      } else {

        const image = imageFromProtectedAttrs(node)
        if (image) {
          changedCount++
          pushBlock({ kind: 'image', image })
        }
      }

      continue
    }

    const generated = pmNodeToGeneratedBlock(node)
    const idx = node.attrs?.docxIndex as number | null
    const original = idx !== null && idx !== undefined ? originalByIndex.get(idx) : undefined
    if (
      original &&
      !usedIndexes.has(idx!) &&
      signatureOfBlock(original) === signatureOfGenerated(generated)
    ) {
      usedIndexes.add(idx!)
      mapAnchor(idx!)
      pushBlock({ kind: 'original', docxIndex: idx! })
    } else {
      changedCount++

      const replacesOriginal = original !== undefined && !usedIndexes.has(idx!)
      if (replacesOriginal) {
        usedIndexes.add(idx!)
        mapAnchor(idx!)
        const patched = patchParagraphLayoutOnly(generated, original!)
        if (patched !== undefined) {
          pushBlock({ kind: 'xml', xml: patched, docxIndex: idx! })
          continue
        }
        applyRawPPr(generated, original!)
      } else if (original) {

        delete generated.pPrChange
        delete generated.numberingChange
        delete generated.sectPrChange
        delete generated.bookmarks
        delete generated.hiddenBookmarks
        delete generated.commentStarts
        delete generated.commentEnds

        if (generated.sdtShell?.group !== undefined) delete generated.sdtShell
      }
      pushBlock({
        kind: 'generated',
        block: generated,
        ...(replacesOriginal ? { docxIndex: idx! } : {}),
      })
    }
  }

  const attachShell = (emit: { at: number; idx: number }, side: 'open' | 'close') => {
    const group = sdtGroupOf.get(emit.idx)!
    const shell = sdtGroupShells.get(group)!
    const add = side === 'open' ? shell.openXml : shell.closeXml
    const sb = saveBlocks[emit.at]
    if (sb.kind === 'original') {
      const xml = originalByIndex.get(emit.idx)?.originalXml
      if (xml === undefined) return
      saveBlocks[emit.at] = {
        kind: 'xml',
        xml: side === 'open' ? add + xml : xml + add,
        docxIndex: emit.idx,
        ...(sb.revision ? { revision: sb.revision } : {}),
      }
    } else if (sb.kind === 'generated') {
      const gShell = sb.block.sdtShell ?? { ...shell, openXml: '', closeXml: '' }

      if (side === 'open') gShell.openXml = add + (gShell.openXml ?? '')
      else gShell.closeXml = (gShell.closeXml ?? '') + add
      sb.block.sdtShell = gShell
    } else if (sb.kind === 'xml') {
      sb.xml = side === 'open' ? add + sb.xml : sb.xml + add
    }
  }

  const appendXml = (at: number, frag: string, before: boolean, group: number) => {
    const sb = saveBlocks[at]
    if (sb.kind === 'original') {
      const xml = originalByIndex.get(sb.docxIndex)?.originalXml
      if (xml === undefined) return
      saveBlocks[at] = {
        kind: 'xml',
        xml: before ? frag + xml : xml + frag,
        docxIndex: sb.docxIndex,
        ...(sb.revision ? { revision: sb.revision } : {}),
      }
    } else if (sb.kind === 'generated') {
      const shell = sb.block.sdtShell ?? {
        ...sdtGroupShells.get(group)!,
        openXml: '',
        closeXml: '',
      }
      if (before) shell.openXml = frag + (shell.openXml ?? '')
      else shell.closeXml = (shell.closeXml ?? '') + frag
      sb.block.sdtShell = shell
    } else if (sb.kind === 'xml') {
      sb.xml = before ? frag + sb.xml : sb.xml + frag
    }
  }
  for (const [group, emits] of sdtGroupEmits) {
    const members = [...sdtGroupOf.entries()]
      .filter(([, g]) => g === group)
      .map(([idx]) => idx)
      .sort((a, b) => a - b)
    const last = members[members.length - 1]
    const sorted = [...emits].sort((a, b) => a.at - b.at)

    const prefixFrags: string[] = []
    for (const idx of members) {
      if (idx === last || usedIndexes.has(idx)) continue
      const frag = originalByIndex.get(idx)?.sdtShell?.closeXml
      if (!frag) continue
      const prev = [...sorted].reverse().find((e) => e.idx < idx)
      if (prev) appendXml(prev.at, frag, false, group)
      else prefixFrags.push(frag)
    }
    if (prefixFrags.length > 0) appendXml(sorted[0].at, prefixFrags.join(''), true, group)
  }
  for (const [group, emits] of sdtGroupEmits) {
    const shell = sdtGroupShells.get(group)!
    if (shell.openXml && !emits.some((e) => e.open)) attachShell(emits[0], 'open')
    if (shell.closeXml && !emits.some((e) => e.close)) attachShell(emits[emits.length - 1], 'close')
  }

  const deletedCount = [...originalByIndex.keys()].filter((i) => !usedIndexes.has(i)).length

  let trailingSectPrChange: SavePlan['trailingSectPrChange']

  if (originalBlocks.some((b) => b.hidden && b.sectPrChange)) {
    for (const node of doc.content ?? []) {
      const raw = node.attrs?.sectPrChange as string | null | undefined
      if (!raw?.includes('"trailing":true')) continue
      if (raw.includes('"resolved":"reject"')) trailingSectPrChange = 'reject'
      else if (raw.includes('"resolved":"accept"')) trailingSectPrChange = 'accept'
    }
  }
  return {
    saveBlocks,
    chartPatches,
    saveBlockIndexByDocx,
    newPictures: Object.fromEntries(newPictures),
    changedCount,
    deletedCount,
    totalOriginal: originalByIndex.size,
    ...(trailingSectPrChange ? { trailingSectPrChange } : {}),
  }
}

function applyImageFloatAttrs(image: NewImage, attrs: Record<string, unknown>): void {
  const wrap = (attrs.imageWrap as ImageWrap | null) ?? null
  if (wrap) image.wrap = wrap
  else delete image.wrap
  const offX = attrs.imageOffsetXEmu != null ? Number(attrs.imageOffsetXEmu) : undefined
  const offY = attrs.imageOffsetYEmu != null ? Number(attrs.imageOffsetYEmu) : undefined
  if (wrap && offX !== undefined && offY !== undefined) {

    const relH = attrs.imageRelH as string | null | undefined
    const relV = attrs.imageRelV as string | null | undefined
    const relativeTo =
      relH === 'page' || relV === 'page'
        ? 'page'
        : relH === 'margin' || relV === 'margin'
          ? 'margin'
          : undefined
    image.posOffsetEmu = { x: offX, y: offY, ...(relativeTo ? { relativeTo } : {}) }
  } else {
    delete image.posOffsetEmu
  }
  const posH = attrs.imagePosH as NewImage['posH'] | null
  const posV = attrs.imagePosV as NewImage['posV'] | null
  if (wrap && image.posOffsetEmu === undefined && posH && posV) {

    image.posH = posH
    image.posV = posV
  } else {
    delete image.posH
    delete image.posV
  }
}

function imageFromProtectedAttrs(node: PmNode): NewImage | null {
  if (node.attrs?.blockType !== 'image') return null
  const src = String(node.attrs?.imageDataUrl ?? '')
  const lazy = parseLazyMediaUrl(src)
  const m = lazy ? null : /^data:(image\/(?:png|jpeg|gif));base64,(.+)$/.exec(src)
  const widthPx = Number(node.attrs?.imageWidthPx)
  const heightPx = Number(node.attrs?.imageHeightPx)
  if ((!m && !lazy) || !widthPx || !heightPx) return null
  const image: NewImage = lazy
    ? { base64: '', mime: 'image/png', sourcePart: lazy.partPath, widthPx, heightPx }
    : { base64: m![2], mime: m![1] as NewImage['mime'], widthPx, heightPx }
  const align = node.attrs?.imageAlign as NewImage['align'] | null
  if (align) image.align = align
  applyImageFloatAttrs(image, node.attrs)
  if (node.attrs?.imageZOrder != null) image.zOrder = Number(node.attrs.imageZOrder)
  if (node.attrs?.imageRotDeg) image.rotDeg = Number(node.attrs.imageRotDeg)
  if (node.attrs?.imageFlipH) image.flipH = true
  if (node.attrs?.imageFlipV) image.flipV = true
  return image
}

function stripAnchorMarkers(xml: string): string {
  return xml.replace(
    /<w:(?:bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|commentReference)\b[^>]*\/>/g,
    '',
  )
}

function chartPatchOf(
  node: PmNode,
  original: Block,
): { partPath: string; patch: ChartPatch } | null {
  const current = node.attrs?.chartDisplay as ChartDisplay | null
  const initial = original.chartDisplay
  if (!current || !initial || current.partPath !== initial.partPath) return null
  if (
    current.series.length !== initial.series.length ||
    current.categories.length !== initial.categories.length
  ) {
    return null
  }
  const patch: ChartPatch = {}
  if (initial.title !== undefined && (current.title ?? '') !== initial.title) {
    patch.title = current.title ?? ''
  }
  let catChanged = false
  const categories = current.categories.map((cat, i) => {
    if (cat === initial.categories[i]) return null
    catChanged = true
    return cat
  })
  if (catChanged) patch.categories = categories
  let serChanged = false
  const series = current.series.map((ser, i): ChartSeriesPatch | null => {
    const orig = initial.series[i]
    if (ser.values.length !== orig.values.length) return null
    const serPatch: ChartSeriesPatch = {}
    if (orig.name !== undefined && (ser.name ?? '') !== orig.name) serPatch.name = ser.name ?? ''
    let valChanged = false
    const values = ser.values.map((value, j) => {

      if (value === orig.values[j] || orig.values[j] === null) return null
      valChanged = true
      return value
    })
    if (valChanged) serPatch.values = values
    if (Object.keys(serPatch).length === 0) return null
    serChanged = true
    return serPatch
  })
  if (serChanged) patch.series = series
  if (Object.keys(patch).length === 0) return null
  return { partPath: initial.partPath, patch }
}

interface ImageBlockPatch {
  widthPx?: number
  heightPx?: number
  align?: 'left' | 'center' | 'right' | null

  wrap?: ImageWrap | null

  zOrder?: number

  posOffsetX?: number
  posOffsetY?: number

  posH?: 'left' | 'center' | 'right'
  posV?: 'top' | 'center' | 'bottom'

  rotDeg?: number
  flipH?: boolean
  flipV?: boolean
}

function imagePatchOf(node: PmNode, original: Block): ImageBlockPatch | null {
  if (original.type !== 'image' || node.attrs?.blockType !== 'image') return null
  const patch: ImageBlockPatch = {}
  const w = node.attrs?.imageWidthPx ? Number(node.attrs.imageWidthPx) : null
  const h = node.attrs?.imageHeightPx ? Number(node.attrs.imageHeightPx) : null
  if (w && h && (w !== (original.imageWidthPx ?? null) || h !== (original.imageHeightPx ?? null))) {
    patch.widthPx = w
    patch.heightPx = h
  }
  const align = (node.attrs?.imageAlign as 'left' | 'center' | 'right' | null) ?? null
  if (align !== (original.imageAlign ?? null)) {
    patch.align = align
  }
  const wrap = (node.attrs?.imageWrap as ImageWrap | null) ?? null
  if (wrap !== (original.imageWrap ?? null)) {
    patch.wrap = wrap
  }
  const zOrder = node.attrs?.imageZOrder != null ? Number(node.attrs.imageZOrder) : undefined
  if (zOrder !== undefined && zOrder !== (original.imageZOrder ?? undefined)) {
    patch.zOrder = zOrder
  }

  const posOffsetX =
    node.attrs?.imageOffsetXEmu != null ? Number(node.attrs.imageOffsetXEmu) : undefined
  const posOffsetY =
    node.attrs?.imageOffsetYEmu != null ? Number(node.attrs.imageOffsetYEmu) : undefined
  if (posOffsetX !== undefined && posOffsetX !== (original.imageOffsetXEmu ?? undefined)) {
    patch.posOffsetX = posOffsetX
  }
  if (posOffsetY !== undefined && posOffsetY !== (original.imageOffsetYEmu ?? undefined)) {
    patch.posOffsetY = posOffsetY
  }
  const rotDeg = node.attrs?.imageRotDeg != null ? Number(node.attrs.imageRotDeg) : 0
  if (rotDeg !== (original.imageRotDeg ?? 0)) patch.rotDeg = rotDeg
  const flipH = !!node.attrs?.imageFlipH
  const flipV = !!node.attrs?.imageFlipV
  if (flipH !== (original.imageFlipH ?? false)) patch.flipH = flipH
  if (flipV !== (original.imageFlipV ?? false)) patch.flipV = flipV
  const posH = (node.attrs?.imagePosH as ImageBlockPatch['posH'] | null) ?? null
  const posV = (node.attrs?.imagePosV as ImageBlockPatch['posV'] | null) ?? null
  if (
    posH &&
    posV &&
    (posH !== (original.imagePosH ?? null) || posV !== (original.imagePosV ?? null))
  ) {
    patch.posH = posH
    patch.posV = posV

    if (patch.wrap === undefined) patch.wrap = wrap
  }
  return Object.keys(patch).length > 0 ? patch : null
}

function patchableCells(row: TableCell[] | undefined): TableCell[] {
  return (row ?? []).filter((cell) => !cell.gridGap)
}

function tableTextsPatch(node: PmNode, original: Block): (string[] | null)[][] | null {
  if (original.type !== 'table' || node.attrs?.blockType !== 'table') return null
  const current = node.attrs?.table as TableModel | null
  const orig = original.table
  if (!current || !orig) return null
  let changed = false
  const texts = current.rows.map((row, r) => {
    const origRow = patchableCells(orig.rows[r])
    return patchableCells(row).map((cell, c) => {
      const originalCell = origRow[c]
      if (!originalCell || cell.vMerge === 'continue') return null
      if (cell.paras.join('\n') === originalCell.paras.join('\n')) return null
      changed = true
      return cell.paras
    })
  })
  return changed ? texts : null
}

function tableTextsPatchFromModel(
  current: TableModel,
  original: Block,
): (CellTextsPatch | null)[][] | null {
  if (original.type !== 'table' || !original.table) return null
  let changed = false
  const texts = current.rows.map((row, r) => {
    const origRow = patchableCells(original.table!.rows[r])
    return patchableCells(row).map((cell, c): CellTextsPatch | null => {
      const originalCell = origRow[c]

      if (!originalCell || cell.vMerge === 'continue') return null

      if (cell.nestedTables?.length && originalCell.nestedTables?.length) {
        const nested = cell.nestedTables.map((nt, i) => {
          const origNt = originalCell.nestedTables![i]
          if (!origNt) return null
          const grid = nestedTextsDiff(nt, origNt)
          return grid
        })
        if (nested.some((g) => g !== null)) {
          changed = true
          return { nested }
        }
        return null
      }
      const origTexts = parsedCellParaTexts(originalCell)
      if (cell.paras.join('\n') === origTexts.join('\n')) return null
      changed = true
      const rich = cell.richParas

      if (rich && rich.length === cell.paras.length) {
        if (rich.length === origTexts.length) {
          return rich.map((p, i): CellParaPatch =>
            p.runs.map((run) => run.text).join('') === origTexts[i] ? null : { runs: p.runs },
          )
        }
        return rich.map((p): CellParaPatch => ({ runs: p.runs }))
      }
      return cell.paras
    })
  })
  return changed ? texts : null
}

function parsedCellParaTexts(cell: TableCell): string[] {
  return cell.richParas?.length
    ? cell.richParas.map((p) => p.runs.map((run) => run.text).join(''))
    : cell.paras
}

function nestedTextsDiff(
  current: TableModel,
  original: TableModel,
): (CellParaPatch[] | null)[][] | null {
  if (current.rows.length !== original.rows.length) return null
  let changed = false
  const grid = current.rows.map((row, r) => {
    const origRow = patchableCells(original.rows[r])
    return patchableCells(row).map((cell, c): CellParaPatch[] | null => {
      const originalCell = origRow[c]
      if (!originalCell || cell.vMerge === 'continue') return null
      const text = cell.paras.join('\n')
      const richTexts = parsedCellParaTexts(originalCell)
      if (text === originalCell.paras.join('\n') || text === richTexts.join('\n')) return null
      changed = true
      if (cell.paras.length !== originalCell.paras.length) return cell.paras
      return cell.paras.map((p, i) =>
        p === originalCell.paras[i] || p === richTexts[i] ? null : p,
      )
    })
  })
  return changed ? grid : null
}

export function textboxParaSignature(para: TextboxDisplay['paras'][number]): string {
  const m = para.listMarker
  const list = m ? [m.numId ?? null, m.ilvl ?? null, m.kind ?? null] : null
  return JSON.stringify([
    para.align ?? null,
    para.indentLeft ?? null,
    normalizedRuns(para.runs),
    list,
  ])
}

function boxStillEmpty(paras: TextboxDisplay['paras']): boolean {
  return paras.every((p) => p.runs.every((r) => r.text === ''))
}

function textboxParasPatch(node: PmNode, original: Block): TextboxParasPatchSet | null {
  const current = node.attrs?.textboxes as TextboxDisplay[] | null
  const orig = original.textboxes
  if (!current || !orig || current.length !== orig.length) return null
  const byIndex: (TextboxParaPatch | null)[][] = []
  const inject: Array<{ shapeId: string; paras: TextboxParaPatch[] }> = []
  current.forEach((box, i) => {
    const origBox = orig[i]
    const origParas = origBox.paras
    const same =
      box.paras.length === origParas.length &&
      box.paras.every((p, j) => textboxParaSignature(p) === textboxParaSignature(origParas[j]))
    if (same || (origParas.length === 0 && boxStillEmpty(box.paras))) return
    if (origBox.txbxIndex !== undefined) {
      byIndex[origBox.txbxIndex] = box.paras.map((p, j) => {
        if (
          j < origParas.length &&
          textboxParaSignature(p) === textboxParaSignature(origParas[j])
        ) {
          return null
        }

        const m = p.listMarker

        const origIndent = origParas[j]?.indentLeft ?? null
        const indent = p.indentLeft ?? null
        return {
          runs: mergeRuns(p.runs),
          align: p.align ?? null,
          numPr: m?.numId != null ? { numId: m.numId, ilvl: m.ilvl ?? 0 } : null,
          ...(indent !== origIndent ? { indentLeft: indent } : {}),
        }
      })
    } else if (origBox.shapeId) {
      inject.push({
        shapeId: origBox.shapeId,
        paras: box.paras.map((p) => ({
          runs: mergeRuns(p.runs),
          align: p.align ?? null,
          numPr:
            p.listMarker?.numId != null
              ? { numId: p.listMarker.numId, ilvl: p.listMarker.ilvl ?? 0 }
              : null,
          ...(p.indentLeft != null ? { indentLeft: p.indentLeft } : {}),
        })),
      })
    }
  })
  if (byIndex.length === 0 && inject.length === 0) return null
  return {
    ...(byIndex.length > 0 ? { byIndex } : {}),
    ...(inject.length > 0 ? { inject } : {}),
  }
}

function textboxSizesPatch(node: PmNode, original: Block): (TextboxSizePatch | null)[] | null {
  const current = node.attrs?.textboxes as TextboxDisplay[] | null
  const initial = original.textboxes
  if (!current || !initial || current.length !== initial.length) return null
  let changed = false
  const sizes = current.map((box, index) => {

    const wPx = box.widthPx && box.widthPx !== initial[index].widthPx ? box.widthPx : null
    const hPx = box.heightPx && box.heightPx !== initial[index].heightPx ? box.heightPx : null
    if (wPx == null && hPx == null) return null
    changed = true
    return { wPx, hPx }
  })
  return changed ? sizes : null
}

function textboxStylesPatch(node: PmNode, original: Block): (ShapeStylePatch | null)[] | null {
  const current = node.attrs?.textboxes as TextboxDisplay[] | null
  const initial = original.textboxes
  if (!current || !initial || current.length !== initial.length) return null
  let changed = false
  const styles = current.map((box, index) => {
    const fillHex =
      (box.fill ?? null) !== (initial[index].fill ?? null) ? (box.fill ?? null) : undefined
    const borderHex =
      (box.borderColor ?? null) !== (initial[index].borderColor ?? null)
        ? (box.borderColor ?? null)
        : undefined

    const rotDeg =
      (box.rotDeg ?? 0) !== (initial[index].rotDeg ?? 0) ? (box.rotDeg ?? 0) : undefined
    const borderWidthPx =
      (box.borderWidthPx ?? null) !== (initial[index].borderWidthPx ?? null)
        ? (box.borderWidthPx ?? null)
        : undefined
    if (
      fillHex === undefined &&
      borderHex === undefined &&
      rotDeg === undefined &&
      borderWidthPx === undefined
    )
      return null
    changed = true
    return { fillHex, borderHex, rotDeg, borderWidthPx }
  })
  return changed ? styles : null
}

interface ShapeWrapChange {
  index: number
  shapeId?: string
  wrap: ImageWrap | null
  wrapChanged: boolean
  z?: number
  zChanged: boolean
}

function shapeWrapPatchOf(
  node: { attrs?: Record<string, unknown> } | null,
  original: Block,
): ShapeWrapChange[] {
  const boxes = node?.attrs?.textboxes as TextboxDisplay[] | undefined
  const originals = original.textboxes
  if (!Array.isArray(boxes) || !originals?.length) return []
  const out: ShapeWrapChange[] = []
  const count = Math.min(boxes.length, originals.length)
  for (let i = 0; i < count; i++) {
    const mode = shapeWrapOf(boxes[i])
    const origMode = shapeWrapOf(originals[i])
    const z = boxes[i].z ?? 0
    const origZ = originals[i].z ?? 0
    const wrapChanged = mode !== origMode
    const zChanged = z !== origZ
    if (wrapChanged || zChanged) {
      out.push({
        index: i,
        shapeId: boxes[i].shapeId,
        wrap: mode,
        wrapChanged,
        ...(zChanged ? { z } : {}),
        zChanged,
      })
    }
  }
  return out
}

function fieldTextPatch(node: PmNode, original: Block): FieldTextPatch | null {
  const current = node.attrs?.fieldDisplay as FieldDisplay | null
  const initial = original.fieldDisplay
  if (!current || !initial || current.kind !== initial.kind) return null
  const patch: FieldTextPatch = {}
  if ((current.left ?? '') !== (initial.left ?? '')) patch.left = current.left ?? ''
  if (current.kind === 'tocLine' && (current.right ?? '') !== (initial.right ?? '')) {
    patch.right = current.right ?? ''
  }
  return Object.keys(patch).length > 0 ? patch : null
}

function formulaTokensPatch(node: PmNode, original: Block): string[] | null {
  const current = node.attrs?.formulaDisplay as FormulaDisplay | null
  const initial = original.formulaDisplay
  if (!current || !initial || current.tokens.length !== initial.tokens.length) return null
  return current.tokens.some((token, i) => token !== initial.tokens[i]) ? current.tokens : null
}

function withoutPatchableLayout(format: ParaFormat | undefined): ParaFormat | undefined {
  if (!format) return undefined
  const {
    lineSpacing: _line, lineRule: _rule, lineRawTwips: _raw,
    spaceBefore: _before, spaceAfter: _after, spaceBeforeAuto: _beforeAuto,
    spaceAfterAuto: _afterAuto, keepNext: _keepNext, align: _align, ...rest
  } = format
  return rest
}

function patchParagraphLayoutOnly(generated: GeneratedBlock, original: Block): string | undefined {
  const xml = original.originalXml
  if (!xml || original.sdtShell || original.blockRevision || generated.blockRevision) return
  if (signatureOfBlock({ ...original, format: withoutPatchableLayout(original.format) }) !==
      signatureOfGenerated({ ...generated, format: withoutPatchableLayout(generated.format) })) return

  // Patch paragraph layout in the source XML so bookmark offsets, field
  // representation, revision markup and opaque inline content stay intact.
  return patchParagraphLayoutXml(xml, original.rawPPr ?? rawPPrOf(xml), generated.format, original.format)
}

function inlinePictureKeepNext(block: Block): boolean | null | undefined {
  const xml = block.originalXml
  if (block.type !== 'image' || !xml || !/^<w:p[\s>]/.test(xml) ||
      block.sdtShell || block.blockRevision || block.imageWrap || block.fieldDisplay ||
      block.imageLeadingText?.trim() || !/<wp:inline[\s>]/.test(xml) ||
      /<w:(?:sectPr|pPrChange|ins|del|moveFrom|moveTo|anchor)[\s/>]|<wp:anchor[\s>]/.test(xml) ||
      (xml.match(/<w:drawing[\s>]/g)?.length ?? 0) !== 1) return
  const flag = /<w:keepNext(?:\s[^>]*)?\/?\s*>/.exec(rawPPrOf(xml) ?? '')?.[0]
  return flag ? !/\bw:val=["'](?:false|off|0)["']/.test(flag) : null
}

function patchParagraphLayoutXml(
  xml: string,
  originalPPr: string | undefined,
  format: ParaFormat | undefined,
  original: ParaFormat | undefined,
): string | undefined {
  const open = /^<w:p(?:\s[^>]*)?>/.exec(xml)?.[0]
  if (!open) return
  const raw = originalPPr ?? ''
  const pPr = raw === '' || /^<w:pPr\s*\/>$/.test(raw) ? '<w:pPr></w:pPr>' : raw
  const next = mergeParagraphLayout(pPr, format, original)
  const tail = xml.slice(open.length)
  if (!raw) return open + next + tail
  const trivia = tail.match(/^\s*/)?.[0] ?? ''
  if (!tail.startsWith(raw, trivia.length)) return
  return open + trivia + next + tail.slice(trivia.length + raw.length)
}

function applyRawPPr(generated: GeneratedBlock, original: Block): void {
  const structureSame =
    original.type === generated.type &&
    (original.level ?? null) === (generated.level ?? null) &&
    (original.styleId ?? null) === (generated.styleId ?? null) &&
    JSON.stringify(original.list ?? null) === JSON.stringify(generated.list ?? null)
  if (original.rawPPr === undefined) {

    if (
      !original.format?.charIndents ||
      !structureSame ||
      generated.type !== 'paragraph' ||
      indentSame(original.format, generated.format)
    )
      return
    let built = mergePPrFormat('', generated.format, original.format)
    if (generated.pPrChange) built = setPPrChange(built, generated.pPrChange)
    generated.rawPPr = built
    return
  }
  if (!structureSame) return
  const formatSame =
    JSON.stringify(normalizedFormat(original.format)) ===
    JSON.stringify(normalizedFormat(generated.format))
  let rawPPr = formatSame
    ? original.rawPPr
    : mergePPrFormat(original.rawPPr, generated.format, original.format)

  if (generated.pPrChange === null && original.pPrChangeInfo !== undefined) {
    rawPPr = stripPPrChange(rawPPr)
  } else if (generated.pPrChange) {
    rawPPr = setPPrChange(rawPPr, generated.pPrChange)
  }
  if (generated.paraMarkDel === null && original.paraMarkDel)
    rawPPr = stripParaMarkRevision(rawPPr, 'del')
  else if (generated.paraMarkDel && !original.paraMarkDel)
    rawPPr = setParaMarkRevision(rawPPr, paraMarkRevisionXml('del', generated.paraMarkDel))
  if (generated.paraMarkIns === null && original.paraMarkIns)
    rawPPr = stripParaMarkRevision(rawPPr, 'ins')
  else if (generated.paraMarkIns && !original.paraMarkIns)
    rawPPr = setParaMarkRevision(rawPPr, paraMarkRevisionXml('ins', generated.paraMarkIns))
  if (original.paraMarkRPrChange) {
    if (generated.paraMarkRPrChange === null) rawPPr = resolveParaMarkRPrChange(rawPPr, 'accept')
    else if (generated.paraMarkRPrChange?.includes('"resolved":"reject"'))
      rawPPr = resolveParaMarkRPrChange(rawPPr, 'reject')
  }
  if (original.numberingChange && generated.numberingChange === null)
    rawPPr = resolvePropChangeXml(rawPPr, 'w:numberingChange', 'accept')
  if (original.sectPrChange) {
    const mode = sectPrChangeMode(generated.sectPrChange)
    if (mode) rawPPr = resolvePropChangeXml(rawPPr, 'w:sectPrChange', mode)
  }
  const markColor = paraMarkColor(rawPPr)
  if (markColor && generated.runs.some((r) => r.text)) {
    const hasColor = (runs: Run[] | undefined) =>
      (runs ?? []).some((r) => (r.color ?? '').toUpperCase() === markColor)
    if (hasColor(original.runs) && !hasColor(generated.runs)) rawPPr = stripParaMarkColor(rawPPr)
  }
  generated.rawPPr = rawPPr
}

const PAGINATION_FLAG_KEYS = [
  'keepNext',
  'keepLines',
  'widowControl',
  'suppressLineNumbers',
] as const

function nodeFormat(node: PmNode): ParaFormat | undefined {
  const format: ParaFormat = {}
  if (node.attrs?.align) format.align = node.attrs.align as ParaFormat['align']
  if (node.attrs?.lineSpacing) format.lineSpacing = Number(node.attrs.lineSpacing)
  if (node.attrs?.lineRule) format.lineRule = node.attrs.lineRule as ParaFormat['lineRule']
  if (node.attrs?.lineRawTwips) format.lineRawTwips = Number(node.attrs.lineRawTwips)

  if (node.attrs?.indentLeft != null) format.indentLeft = Number(node.attrs.indentLeft)
  if (node.attrs?.indentRight != null) format.indentRight = Number(node.attrs.indentRight)
  if (node.attrs?.indentFirstLine != null)
    format.indentFirstLine = Number(node.attrs.indentFirstLine)

  const firstLineChars = Number(node.attrs?.indentFirstLineChars)
  if (Number.isFinite(firstLineChars) && firstLineChars > 0) {
    format.charIndents = { ...format.charIndents, firstLine: firstLineChars }
    format.directCharIndents = { ...format.directCharIndents, firstLine: firstLineChars }
  }
  if (node.attrs?.spaceBefore != null) format.spaceBefore = Number(node.attrs.spaceBefore)
  if (node.attrs?.spaceAfter != null) format.spaceAfter = Number(node.attrs.spaceAfter)
  if (node.attrs?.spaceBeforeAuto != null)
    format.spaceBeforeAuto = node.attrs.spaceBeforeAuto as boolean
  if (node.attrs?.spaceAfterAuto != null)
    format.spaceAfterAuto = node.attrs.spaceAfterAuto as boolean
  if (node.attrs?.contextualSpacing != null)
    format.contextualSpacing = node.attrs.contextualSpacing as boolean
  for (const key of PAGINATION_FLAG_KEYS)
    if (node.attrs?.[key] != null) format[key] = node.attrs[key] as boolean
  if (node.attrs?.pageBreakBefore) format.pageBreakBefore = true
  if (node.attrs?.bidi) format.bidi = true
  else if (node.attrs?.bidiInherited) format.bidiInherited = true
  if (node.attrs?.autoSpace != null) format.autoSpace = node.attrs.autoSpace as AutoSpace
  if (node.attrs?.wordWrap != null) format.wordWrap = node.attrs.wordWrap as boolean
  if (node.attrs?.overflowPunct != null) {
    format.overflowPunct = node.attrs.overflowPunct as boolean
  }
  if (node.attrs?.eaLang) format.eastAsiaLang = String(node.attrs.eaLang)
  if (node.attrs?.shadingFill) format.shadingFill = String(node.attrs.shadingFill)
  if (node.attrs?.borders) format.borders = String(node.attrs.borders)
  if (node.attrs?.borderLines) {
    try {
      const parsed = JSON.parse(String(node.attrs.borderLines))
      if (parsed && typeof parsed === 'object' && Object.keys(parsed).length > 0) {
        format.borderLines = parsed
      }
    } catch {

    }
  }
  if (node.attrs?.tabStops) {
    try {
      const parsed = JSON.parse(String(node.attrs.tabStops))

      if (Array.isArray(parsed)) format.tabStops = parsed
    } catch {

    }
  }
  if (node.attrs?.dropCap) {
    try {
      const parsed = JSON.parse(String(node.attrs.dropCap))
      if (parsed && typeof parsed === 'object') format.dropCap = parsed
    } catch {

    }
  }
  if (node.attrs?.frame) {
    try {
      const parsed = JSON.parse(String(node.attrs.frame))
      if (parsed && typeof parsed === 'object' && parsed.wTwips > 0) format.frame = parsed
    } catch {

    }
  }
  if (node.attrs?.textDirection) {
    const dir = String(node.attrs.textDirection)
    if (dir === 'tbRl' || dir === 'tbRlV' || dir === 'btLr') format.textDirection = dir
  }
  if (node.attrs?.emptyRunSize) format.emptyRunSizeHalfPoints = Number(node.attrs.emptyRunSize)
  if (node.attrs?.emptyRunFont) format.emptyRunFontFamily = String(node.attrs.emptyRunFont)
  if (node.attrs?.markSize) format.markSizeHalfPoints = Number(node.attrs.markSize)
  return Object.keys(format).length > 0 ? format : undefined
}

export function pmNodeToGeneratedBlock(node: PmNode): GeneratedBlock {
  const runs = inlineToRuns(node.content ?? [])
  const format = nodeFormat(node)
  const bookmarks = nodeBookmarks(node, 'bookmarks')
  const hiddenBookmarks = nodeBookmarks(node, 'hiddenBookmarks')
  const commentStarts = nodeBookmarks(node, 'commentStarts')
  const commentEnds = nodeBookmarks(node, 'commentEnds')
  if (node.type === 'docHeading') {
    const pPrChange = node.attrs?.pPrChange as string | null | undefined
    const blockRevision = node.attrs?.blockRevision as GeneratedBlock['blockRevision']
    return {
      type: 'heading',
      level: Number(node.attrs?.level) || 1,
      ...(node.attrs?.outlineOnly ? { outlineOnly: true } : {}),
      styleId: (node.attrs?.styleId as string) ?? undefined,
      format,
      bookmarks,
      hiddenBookmarks,
      commentStarts,
      commentEnds,
      runs,
      ...(pPrChange !== undefined ? { pPrChange: pPrChange ?? null } : {}),
      ...(blockRevision !== undefined ? { blockRevision: blockRevision ?? null } : {}),
      ...paraMarkRevisions(node),
    }
  }
  if (node.type === 'docListItem') {
    const numId = node.attrs?.numId as string | null
    if (numId) {
      const pPrChange = node.attrs?.pPrChange as string | null | undefined
      const blockRevision = node.attrs?.blockRevision as GeneratedBlock['blockRevision']
      return {
        type: 'listItem',
        styleId: (node.attrs?.styleId as string) ?? undefined,
        list: {
          kind: (node.attrs?.kind as 'bullet' | 'ordered') ?? 'bullet',
          numId,
          ilvl: Number(node.attrs?.ilvl) || 0,
        },
        format,
        bookmarks,
        hiddenBookmarks,
        commentStarts,
        commentEnds,
        runs,
        ...(pPrChange !== undefined ? { pPrChange: pPrChange ?? null } : {}),
        ...(blockRevision !== undefined ? { blockRevision: blockRevision ?? null } : {}),
        ...paraMarkRevisions(node),
      }
    }

    return {
      type: 'paragraph',
      format,
      bookmarks,
      hiddenBookmarks,
      commentStarts,
      commentEnds,
      runs: [{ text: '• ' }, ...runs],
    }
  }

  const sdtShell = node.attrs?.sdtShell
    ? (() => {
        try {
          const parsed = JSON.parse(String(node.attrs.sdtShell))
          return parsed && typeof parsed === 'object' ? parsed : undefined
        } catch {
          return undefined
        }
      })()
    : undefined

  const pPrChange = node.attrs?.pPrChange as string | null | undefined
  const blockRevision = node.attrs?.blockRevision as GeneratedBlock['blockRevision']
  return {
    type: 'paragraph',
    styleId: (node.attrs?.styleId as string) ?? undefined,
    format,
    bookmarks,
    hiddenBookmarks,
    commentStarts,
    commentEnds,
    runs,
    ...(sdtShell ? { sdtShell } : {}),

    ...(pPrChange !== undefined ? { pPrChange: pPrChange ?? null } : {}),
    ...(blockRevision !== undefined ? { blockRevision: blockRevision ?? null } : {}),
    ...paraMarkRevisions(node),
  }
}

function paraMarkRevisions(
  node: PmNode,
): Pick<
  GeneratedBlock,
  'paraMarkDel' | 'paraMarkIns' | 'paraMarkRPrChange' | 'numberingChange' | 'sectPrChange'
> {
  return {
    paraMarkDel: (node.attrs?.paraMarkDel as string | null | undefined) ?? null,
    paraMarkIns: (node.attrs?.paraMarkIns as string | null | undefined) ?? null,
    paraMarkRPrChange: (node.attrs?.paraMarkRPrChange as string | null | undefined) ?? null,
    numberingChange: (node.attrs?.numberingChange as string | null | undefined) ?? null,

    sectPrChange: trailingRecord(node.attrs?.sectPrChange)
      ? null
      : ((node.attrs?.sectPrChange as string | null | undefined) ?? null),
  }
}

const trailingRecord = (raw: unknown): boolean =>
  typeof raw === 'string' && raw.includes('"trailing":true')

function propChangeField(
  attr: unknown,
  raw: unknown,
  tag: string,
): PropChangeInfo | null | undefined {
  if (attr && typeof attr === 'object') return attr as PropChangeInfo
  return typeof raw === 'string' && raw.includes(`<${tag}`) ? null : undefined
}

function sectPrChangeMode(attr: string | null | undefined): 'accept' | 'reject' | null {
  if (attr === null) return 'accept'
  return attr?.includes('"resolved":"reject"') ? 'reject' : null
}

function mergedAwayRecord(
  model: TableModel,
  rowIndex: number,
  cellIndex: number,
  positions: number[][],
): PropChangeInfo | null {
  const cell = model.rows[rowIndex][cellIndex]
  if (cell.vMerge !== 'restart') return null
  const column = positions[rowIndex][cellIndex]
  for (let r = rowIndex + 1; r < model.rows.length; r++) {
    const below = model.rows[r].find((_, i) => positions[r][i] === column)
    if (!below || below.vMerge !== 'continue') break
    if (below.cellMerge) return below.cellMerge
  }
  return null
}

function nodeBookmarks(
  node: PmNode,
  attr: 'bookmarks' | 'hiddenBookmarks' | 'commentStarts' | 'commentEnds',
): string[] | undefined {
  const value = node.attrs?.[attr] as string[] | null | undefined
  return Array.isArray(value) && value.length > 0 ? value : undefined
}

const newPictures = new Map<string, { base64: string; mime: NewImage['mime'] }>()
let newPictureSeq = 0

let newPictureTokenOf = new WeakMap<PmNode, string>()

function newPictureBytes(dataUrl: string): { base64: string; mime: NewImage['mime'] } | null {
  const m = /^data:(image\/(?:png|jpeg|gif));base64,(.+)$/s.exec(dataUrl)
  return m ? { base64: m[2], mime: m[1] as NewImage['mime'] } : null
}

function newPictureXml(node: PmNode): string {
  const widthPx = Number(node.attrs?.widthPx)
  const heightPx = Number(node.attrs?.heightPx)
  const bytes = newPictureBytes(String(node.attrs?.dataUrl ?? ''))
  if (!bytes || !(widthPx > 0) || !(heightPx > 0)) return ''
  let token = newPictureTokenOf.get(node)
  if (!token) {
    token = `${NEW_PICTURE_TOKEN_PREFIX}${++newPictureSeq}`
    newPictureTokenOf.set(node, token)
  }
  newPictures.set(token, bytes)
  return inlinePictureDrawingXml({
    rId: token,
    docPrId: token,
    widthPx,
    heightPx,
    rotDeg: node.attrs?.rotDeg ? Number(node.attrs.rotDeg) : undefined,
    flipH: !!node.attrs?.flipH,
    flipV: !!node.attrs?.flipV,
  })
}

export function inlineToRuns(content: PmNode[]): Run[] {
  const runs: Run[] = []
  for (const node of content) {
    if (node.type === 'hardBreak') {

      if (node.attrs?.mathBreak) continue
      const ch = node.attrs?.pageBreak
        ? '\f'
        : node.attrs?.colBreak
          ? '\v'
          : node.attrs?.wrapBreak
            ? '\u001e'
            : '\n'
      const prev = runs[runs.length - 1]
      const prevAtomic =
        prev &&
        (prev.noteRef ||
          prev.xeTerm !== undefined ||
          prev.math ||
          prev.sym ||
          prev.ruby ||
          prev.image)
      if (node.marks?.length) runs.push(runFromMarks(ch, node.marks))

      else if (prev && !prevAtomic && runStyleKey(prev) === PLAIN_RUN_KEY) prev.text += ch
      else runs.push({ text: ch })
      continue
    }
    if (node.type === 'docNoteRef') {
      const markerRawRPr = node.attrs?.rawRPr
      runs.push({
        ...atomBase(node),
        text: String(node.attrs?.num ?? 1),
        noteRef: {
          kind: (node.attrs?.kind as 'footnote' | 'endnote') ?? 'footnote',
          id: String(node.attrs?.id ?? ''),
        },
        ...(typeof markerRawRPr === 'string' && markerRawRPr ? { rawRPr: markerRawRPr } : {}),
      })
      continue
    }
    if (node.type === 'docXeMark') {
      runs.push({ ...atomBase(node), text: '', xeTerm: String(node.attrs?.term ?? '') })
      continue
    }
    if (node.type === 'docInlineMath') {
      const omml = String(node.attrs?.omml ?? '')
      if (omml)
        runs.push({
          ...atomBase(node),
          text: String(node.attrs?.text ?? ''),
          math: { omml, ...(node.attrs?.display ? { display: true } : {}) },
        })
      continue
    }
    if (node.type === 'docRuby') {
      const base = String(node.attrs?.base ?? '')
      const xml = String(node.attrs?.xml ?? '')
      if (base) {
        runs.push({
          ...atomBase(node),
          text: base,
          ...(xml ? { ruby: { rt: String(node.attrs?.rt ?? ''), xml } } : {}),
        })
      }
      continue
    }
    if (node.type === 'docInlineImage') {
      const dataUrl = String(node.attrs?.dataUrl ?? '')
      const rule = node.attrs?.rule as NonNullable<Run['image']>['rule'] | null | undefined
      const w = Number(node.attrs?.widthPx)
      const h = Number(node.attrs?.heightPx)
      let xml = String(node.attrs?.xml ?? '') || (rule ? '' : newPictureXml(node))

      if (xml && !rule) {
        const a = node.attrs ?? {}
        xml = patchRunPictureXml(xml, {
          widthPx: w > 0 ? w : null,
          heightPx: h > 0 ? h : null,
          wrap: (a.wrap as ImageWrap | null) ?? null,
          offsetXEmu: (a.offsetXEmu as number | null) ?? null,
          offsetYEmu: (a.offsetYEmu as number | null) ?? null,
          relH: (a.relH as RunPictureGeometry['relH']) ?? null,
          relV: (a.relV as RunPictureGeometry['relV']) ?? null,
          lineCenterV: !!a.lineCenterV,
        })
      }
      if ((dataUrl || rule) && xml) {
        runs.push({
          ...atomBase(node),
          text: '',
          ...(node.attrs?.rawRPr ? { rawRPr: String(node.attrs.rawRPr) } : {}),
          image: {
            dataUrl,
            xml,
            ...(rule ? { rule } : {}),
            ...(node.attrs?.widthPx ? { widthPx: Number(node.attrs.widthPx) } : {}),
            ...(node.attrs?.heightPx ? { heightPx: Number(node.attrs.heightPx) } : {}),
            ...(node.attrs?.rotDeg ? { rotDeg: Number(node.attrs.rotDeg) } : {}),
            ...(node.attrs?.flipH ? { flipH: true } : {}),
            ...(node.attrs?.flipV ? { flipV: true } : {}),
            ...(node.attrs?.layers ? { layers: node.attrs.layers as PictureLayer[] } : {}),
          },
        })
      }
      continue
    }
    if (node.type !== 'text' || !node.text) continue
    runs.push(...symRuns(runFromMarks(node.text, node.marks ?? [])))
  }
  return mergeRuns(runs)
}

function symDisplayText(run: Run): string {
  if (!run.sym) return run.text
  const pua = symbolPuaChar(run.sym.char)
  return pua && run.text !== pua && symbolFontCovers(run.sym.font, pua) ? pua : run.text
}

function symRuns(run: Run): Run[] {
  if (!run.sym) return [run]
  const glyph = symbolGlyph(run.sym.font, run.sym.char)
  if (run.text === glyph) return [run]
  const { sym, ...plain } = run
  return [...run.text].map((ch) => ({ ...plain, text: ch, ...(ch === glyph ? { sym } : {}) }))
}

function atomBase(node: PmNode): Partial<Run> {
  if (!node.marks?.length) return {}
  const { text: _text, ...rest } = runFromMarks('', node.marks)
  return rest
}

function runFromMarks(text: string, marks: PmMark[]): Run {
  const run: Run = { text }
  for (const mark of marks) {
    if (mark.type === 'redaction') {

      if (typeof mark.attrs?.rawRPr === 'string' && mark.attrs.rawRPr) {
        run.rawRPr = mark.attrs.rawRPr
      }
    } else if (mark.type === 'bold') run.bold = true
    else if (mark.type === 'italic') run.italic = true
    else if (mark.type === 'underline') run.underline = true
    else if (mark.type === 'strike') run.strike = true
    else if (mark.type === 'link') {
      run.link = {
        href: String(mark.attrs?.href ?? ''),
        rId: (mark.attrs?.rId as string) ?? undefined,
        tooltip: (mark.attrs?.tooltip as string) ?? undefined,
        ...(mark.attrs?.plain ? { plain: true } : {}),
      }
    } else if (mark.type === 'refField') {
      run.refField = String(mark.attrs?.name ?? '')
      if (mark.attrs?.instr) run.refInstr = String(mark.attrs.instr)
      if (mark.attrs?.dirty === true) run.fldDirty = true
    } else if (mark.type === 'docSym') {
      run.sym = { font: String(mark.attrs?.font ?? ''), char: String(mark.attrs?.char ?? '') }
      if (run.text === symbolPuaChar(run.sym.char))
        run.text = symbolGlyph(run.sym.font, run.sym.char) ?? run.text
    } else if (mark.type === 'instrField') {
      run.instrField = String(mark.attrs?.instr ?? '')
      if (mark.attrs?.beginXml) run.fldBeginXml = String(mark.attrs.beginXml)
      if (mark.attrs?.dirty === true) run.fldDirty = true
      if (/^\s*(?:ADDIN\s+)?(?:ZOTERO_|CSL_)/i.test(run.instrField)) {
        const fieldId = Number(mark.attrs?.fieldId)
        if (Number.isSafeInteger(fieldId) && fieldId > 0) run.zoteroFieldId = fieldId
        const fieldPart = mark.attrs?.fieldPart
        if (
          fieldPart === 'single' ||
          fieldPart === 'begin' ||
          fieldPart === 'inside' ||
          fieldPart === 'end'
        ) {
          run.zoteroFieldPart = fieldPart
        }
      }
    } else if (mark.type === 'ctrlCheckbox') {
      run.sdtCheckboxXml = String(mark.attrs?.sdtPr ?? '')
    } else if (mark.type === 'comment') {
      const ids = String(mark.attrs?.ids ?? '')
        .split(' ')
        .filter(Boolean)
      if (ids.length > 0) run.commentIds = ids
    } else if (mark.type === 'ins' || mark.type === 'del') {
      const info: NonNullable<Run['ins']> = { author: String(mark.attrs?.author ?? '') }
      if (mark.attrs?.date) info.date = String(mark.attrs.date)
      if (mark.attrs?.dateUtc) info.dateUtc = String(mark.attrs.dateUtc)
      if (mark.attrs?.id) info.id = String(mark.attrs.id)
      if (mark.attrs?.move) info.move = String(mark.attrs.move)
      if (mark.type === 'ins') run.ins = info
      else run.del = info
    } else if (mark.type === 'docTextStyle') {
      if (mark.attrs?.color) run.color = String(mark.attrs.color)
      if (mark.attrs?.sizeHalfPoints) run.sizeHalfPoints = Number(mark.attrs.sizeHalfPoints)
      if (mark.attrs?.font) run.font = String(mark.attrs.font)
      if (mark.attrs?.fontAscii) run.fontAscii = String(mark.attrs.fontAscii)
      if (mark.attrs?.eastAsiaFont) run.eastAsiaFont = String(mark.attrs.eastAsiaFont)
      if (mark.attrs?.csFont) run.csFont = String(mark.attrs.csFont)
      if (mark.attrs?.charSpacingTwips != null)
        run.charSpacingTwips = Number(mark.attrs.charSpacingTwips)
      if (mark.attrs?.charScalePct) run.charScalePct = Number(mark.attrs.charScalePct)
      if (mark.attrs?.kernHalfPoints != null) run.kernHalfPoints = Number(mark.attrs.kernHalfPoints)
      if (mark.attrs?.highlight) run.highlight = String(mark.attrs.highlight)
      if (mark.attrs?.shading) run.shading = String(mark.attrs.shading)
      if (mark.attrs?.textOutline) {
        const outline = parseTextOutlineAttr(String(mark.attrs.textOutline))
        if (outline) run.textOutline = outline
      }
      const effect = parseTextEffectAttr(mark.attrs?.textEffect)
      if (effect) run.textEffect = effect
      if (mark.attrs?.dstrike != null) run.dstrike = Boolean(mark.attrs.dstrike)
      if (mark.attrs?.glow) {
        const glow = parseGlowAttr(String(mark.attrs.glow))
        if (glow) run.glow = glow
      }
      if (mark.attrs?.positionHalfPoints)
        run.positionHalfPoints = Number(mark.attrs.positionHalfPoints)
      if (mark.attrs?.bdr) {
        const bdr = parseRunBorderAttr(String(mark.attrs.bdr))
        if (bdr) run.bdr = bdr
      }
      if (mark.attrs?.vertAlign === 'superscript' || mark.attrs?.vertAlign === 'subscript') {
        run.vertAlign = mark.attrs.vertAlign
      }
      if (mark.attrs?.em) run.em = mark.attrs.em as NonNullable<Run['em']>
      if (mark.attrs?.cs) run.cs = true
      if (mark.attrs?.vanish) run.vanish = true
      if (mark.attrs?.vanishOwn != null) run.vanishOwn = Boolean(mark.attrs.vanishOwn)
      if (mark.attrs?.caps) run.caps = mark.attrs.caps as Run['caps']
      if (mark.attrs?.eaLang) run.eastAsiaLang = String(mark.attrs.eaLang)
      if (mark.attrs?.rtl != null) run.rtl = Boolean(mark.attrs.rtl)
      if (mark.attrs?.styleId) run.styleId = String(mark.attrs.styleId)
      if (mark.attrs?.rawRPr) run.rawRPr = String(mark.attrs.rawRPr)
      if (mark.attrs?.themeRFonts) {
        run.themeRFonts = JSON.parse(String(mark.attrs.themeRFonts)) as Run['themeRFonts']
      }
      if (mark.attrs?.themeColor) run.themeColor = String(mark.attrs.themeColor)
    } else if (mark.type === 'rprChange') {
      run.rPrChange = {
        author: String(mark.attrs?.author ?? ''),
        ...(mark.attrs?.date ? { date: String(mark.attrs.date) } : {}),
        ...(mark.attrs?.dateUtc ? { dateUtc: String(mark.attrs.dateUtc) } : {}),
        ...(mark.attrs?.id ? { id: String(mark.attrs.id) } : {}),
        ...(mark.attrs?.old ? { old: mark.attrs.old as NonNullable<Run['rPrChange']>['old'] } : {}),
        ...(mark.attrs?.oldRPr != null ? { oldRPr: String(mark.attrs.oldRPr) } : {}),
      }
    }
  }
  return run
}

function mergeRuns(runs: Run[]): Run[] {
  const merged: Run[] = []
  for (const run of runs) {
    const prev = merged[merged.length - 1]

    const atomic =
      run.noteRef ||
      run.xeTerm !== undefined ||
      run.instrField !== undefined ||
      run.sdtCheckboxXml !== undefined ||
      run.math ||
      run.sym ||
      run.ruby ||
      run.image ||
      prev?.noteRef ||
      prev?.xeTerm !== undefined ||
      prev?.instrField !== undefined ||
      prev?.sdtCheckboxXml !== undefined ||
      prev?.math ||
      prev?.sym ||
      prev?.ruby ||
      prev?.image
    if (prev && !atomic && runStyleKey(prev) === runStyleKey(run)) prev.text += run.text
    else merged.push({ ...run })
  }
  return merged
}

function charFormatKey(run: Run): unknown[] {
  return [
    run.charSpacingTwips ?? null,
    run.charScalePct ?? null,
    run.kernHalfPoints ?? null,
    run.positionHalfPoints ?? null,
    run.caps ?? null,
    run.dstrike ?? null,
    run.vanishOwn ?? null,
  ]
}

function runStyleKey(run: Run): string {
  return JSON.stringify([
    run.rawRPr ?? null,
    run.styleId ?? null,
    !!run.bold,
    !!run.italic,
    !!run.underline,
    !!run.strike,
    run.color ?? null,
    run.sizeHalfPoints ?? null,
    run.font ?? null,
    run.fontAscii ?? null,
    run.eastAsiaFont ?? null,
    run.highlight ?? null,
    run.shading ?? null,
    ...charFormatKey(run),
    run.textOutline ? JSON.stringify(run.textOutline) : null,
    run.vertAlign ?? null,
    run.link?.href ?? null,
    run.link?.rId ?? null,
    run.commentIds?.join(' ') ?? null,
    revisionKey(run),
    run.noteRef ? [run.noteRef.kind, run.noteRef.id] : null,
    run.xeTerm ?? null,
    run.refField ?? null,
    run.instrField ?? null,
    run.fldBeginXml ?? null,
    run.fldDirty ?? null,
    run.sdtCheckboxXml ?? null,
    run.math?.omml ?? null,
    run.sym ? [run.sym.font, run.sym.char] : null,
    run.ruby?.xml ?? null,
  ])
}

const PLAIN_RUN_KEY = runStyleKey({ text: '' })

function revisionKey(run: Run): string | null {
  if (!run.ins && !run.del) return null
  return JSON.stringify([
    run.ins?.author ?? null,
    run.ins?.date ?? null,
    run.ins?.dateUtc ?? null,
    run.ins?.id ?? null,
    run.ins?.move ?? null,
    run.del?.author ?? null,
    run.del?.date ?? null,
    run.del?.dateUtc ?? null,
    run.del?.id ?? null,
    run.del?.move ?? null,
  ])
}

function normalizedRuns(runs: Run[]): unknown[] {
  return mergeRuns(runs).map((r) =>

    r.text === '' && r.image
      ? ['image', r.rawRPr ?? null, r.image.xml, r.link?.href ?? null, revisionKey(r)]
      : [
          r.text,
          r.rawRPr ?? null,
          r.styleId ?? null,
          !!r.bold,
          !!r.italic,
          !!r.underline,
          !!r.strike,
          r.color ?? null,
          r.sizeHalfPoints ?? null,
          r.font ?? null,
          r.fontAscii ?? null,
          r.eastAsiaFont ?? null,
          r.highlight ?? null,
          ...charFormatKey(r),
          r.vertAlign ?? null,
          r.link?.href ?? null,
          r.commentIds?.join(' ') ?? null,
          revisionKey(r),
          r.noteRef ? [r.noteRef.kind, r.noteRef.id] : null,
          r.xeTerm ?? null,
          r.refField ?? null,
          r.instrField ?? null,
          r.zoteroFieldPart ?? null,
          r.fldBeginXml ?? null,
          r.fldDirty ?? null,
          r.sdtCheckboxXml ?? null,
          r.math?.omml ?? null,
          r.sym ? [r.sym.font, r.sym.char] : null,
          r.ruby?.xml ?? null,
          r.image?.xml ?? null,
        ],
  )
}

function indentSame(a: ParaFormat | undefined, b: ParaFormat | undefined): boolean {
  const norm = (v: number | undefined) => (v !== undefined ? Math.round(v) : null)
  return (
    norm(a?.indentLeft) === norm(b?.indentLeft) &&
    norm(a?.indentRight) === norm(b?.indentRight) &&
    norm(a?.indentFirstLine) === norm(b?.indentFirstLine)
  )
}

function normalizedFormat(format: ParaFormat | undefined): unknown {
  if (!format) return null
  const fields = normalizedFormatFields(format)
  return JSON.stringify(fields) === EMPTY_FORMAT_SIGNATURE ? null : fields
}

function normalizedFormatFields(format: ParaFormat): unknown[] {
  return [
    format.align ?? null,
    format.lineSpacing ?? null,
    format.lineRule ?? null,
    format.lineRawTwips ?? null,
    format.bidi ?? false,
    format.indentLeft ?? null,
    format.indentRight ?? null,
    format.indentFirstLine ?? null,

    format.directCharIndents?.firstLine ?? null,
    format.spaceBefore ?? null,
    format.spaceAfter ?? null,
    format.spaceBeforeAuto ?? null,
    format.spaceAfterAuto ?? null,
    format.pageBreakBefore ?? false,
    format.keepNext ?? null,
    format.keepLines ?? null,
    format.widowControl ?? null,
    format.suppressLineNumbers ?? null,
    format.contextualSpacing ?? null,
    format.shadingFill ?? null,
    format.borders ?? null,
    format.borderLines ? JSON.stringify(format.borderLines) : null,
    format.tabStops ? JSON.stringify(format.tabStops) : null,
    format.dropCap ? JSON.stringify(format.dropCap) : null,
    format.autoSpace ?? null,
    format.wordWrap ?? null,
    format.overflowPunct ?? null,
    format.emptyRunSizeHalfPoints ?? null,
  ]
}

const EMPTY_FORMAT_SIGNATURE = JSON.stringify(normalizedFormatFields({}))

export function signatureOfBlock(block: Block): string {
  return JSON.stringify({
    type: block.type,
    level: block.level ?? null,
    styleId: block.styleId ?? null,
    list: block.list ? [block.list.kind, block.list.numId, block.list.ilvl] : null,
    format: normalizedFormat(block.format),
    bookmarks: block.bookmarks ?? null,
    hiddenBookmarks: block.hiddenBookmarks ?? null,
    commentStarts: block.commentStarts ?? null,
    commentEnds: block.commentEnds ?? null,
    runs: normalizedRuns(block.runs ?? []),

    pPrChange: block.pPrChangeInfo ? JSON.stringify(block.pPrChangeInfo) : null,
    paraMarkDel: block.paraMarkDel ? JSON.stringify(block.paraMarkDel) : null,
    paraMarkIns: block.paraMarkIns ? JSON.stringify(block.paraMarkIns) : null,
    paraMarkRPrChange: block.paraMarkRPrChange ? JSON.stringify(block.paraMarkRPrChange) : null,
    numberingChange: block.numberingChange ? JSON.stringify(block.numberingChange) : null,
    sectPrChange: block.sectPrChange ? JSON.stringify(block.sectPrChange) : null,
    blockRevision: block.blockRevision ?? null,
  })
}

export function signatureOfGenerated(block: GeneratedBlock): string {
  return JSON.stringify({
    type: block.type,
    level: block.level ?? null,
    styleId: block.styleId ?? null,
    list: block.list ? [block.list.kind, block.list.numId, block.list.ilvl] : null,
    format: normalizedFormat(block.format),
    bookmarks: block.bookmarks ?? null,
    hiddenBookmarks: block.hiddenBookmarks ?? null,
    commentStarts: block.commentStarts ?? null,
    commentEnds: block.commentEnds ?? null,
    runs: normalizedRuns(block.runs),

    pPrChange: block.pPrChange ?? null,
    paraMarkDel: block.paraMarkDel ?? null,
    paraMarkIns: block.paraMarkIns ?? null,
    paraMarkRPrChange: block.paraMarkRPrChange ?? null,
    numberingChange: block.numberingChange ?? null,
    sectPrChange: block.sectPrChange ?? null,
    blockRevision: block.blockRevision ?? null,
  })
}
