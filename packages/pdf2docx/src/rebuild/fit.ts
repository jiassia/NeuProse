import { advanceWidths } from '../../../font-metrics/src/index'
import type { Span, TextBlock } from '../ir'

const PT_TO_TWIPS = 20

const OVERFLOW_RATIO = 1.0
const OVERFLOW_ABS_PT = 0.25

const SPACING_CAP_EMS = 0.05

const SHRINK_STEP_PT = 0.5
const SHRINK_MAX_STEPS = 3
const SHRINK_FLOOR_PT = 6
const SHRINK_FLOOR_RATIO = 0.85

export type SpanMeasurer = (
  text: string,
  family: string,
  sizePt: number,
  bold: boolean,
  italic: boolean,
) => number | null

export const systemFontMeasurer: SpanMeasurer = (text, family, sizePt, bold, italic) => {
  const widths = advanceWidths(family, text, sizePt, { bold, italic })
  if (!widths) return null
  const total = widths.reduce((a, b) => a + b, 0)
  return Number.isNaN(total) ? null : total / 20
}

const isFullwidthCode = (code: number): boolean =>
  code === 0x2015 ||
  (code >= 0x1100 && code <= 0x115f) ||
  (code >= 0x2e80 && code <= 0x9fff) ||
  (code >= 0xa000 && code <= 0xa4cf) ||
  (code >= 0xac00 && code <= 0xd7a3) ||
  (code >= 0xf900 && code <= 0xfaff) ||
  (code >= 0xfe30 && code <= 0xfe4f) ||
  (code >= 0xff00 && code <= 0xff60) ||
  (code >= 0xffe0 && code <= 0xffe6) ||
  (code >= 0x20000 && code <= 0x3fffd)

const cjkSyntheticWidthPt = (text: string, sizePt: number): number => {
  let ems = 0
  for (const ch of text) ems += isFullwidthCode(ch.codePointAt(0)!) ? 1 : 0.5
  return ems * sizePt
}

const ARABIC_SHAPED_RATIO = 0.75

const ARABIC_FALLBACK_FAMILIES = ['Geeza Pro', 'Arial', 'Times New Roman']

const CJK_SCRIPTS = new Set(['cjk', 'kana', 'hangul'])
const MEASURABLE_SCRIPTS = new Set(['latin', 'common', 'arabic', ...CJK_SCRIPTS])

const DEFAULT_LATIN_STANDIN = 'Arial'
const CALIBRI_VS_ARIAL = 0.95

const spanWidthPt = (
  s: Span,
  text: string,
  sizePt: number,
  measure: SpanMeasurer,
): number | null => {
  if (CJK_SCRIPTS.has(s.script)) return cjkSyntheticWidthPt(text, sizePt)
  if (s.script === 'arabic') {
    let w = s.fontFamily === '' ? null : measure(text, s.fontFamily, sizePt, s.bold, s.italic)
    for (const fam of ARABIC_FALLBACK_FAMILIES) {
      if (w !== null) break
      w = measure(text, fam, sizePt, s.bold, s.italic)
    }
    return w === null ? null : w * ARABIC_SHAPED_RATIO
  }
  if (s.fontFamily === '') {
    const w = measure(text, DEFAULT_LATIN_STANDIN, sizePt, s.bold, s.italic)
    return w === null ? null : w * CALIBRI_VS_ARIAL
  }
  return measure(text, s.fontFamily, sizePt, s.bold, s.italic)
}

const measurable = (block: TextBlock): boolean =>
  (block.dir === 'ltr' || block.dir === 'rtl') &&
  block.lines.length >= 1 &&
  block.tocEntry === undefined &&
  block.list === undefined &&
  block.cardId === undefined &&
  block.lines.every((line) =>
    line.spans.every(
      (s) =>
        s.noteRef !== undefined ||
        s.invisible === true ||
        (MEASURABLE_SCRIPTS.has(s.script) && !s.text.includes('\t')),
    ),
  )

interface MeasuredLine {
  widthPt: number
  codepoints: number
}

const measureLine = (
  spans: readonly Span[],
  measure: SpanMeasurer,
  sizeScale: number,
): MeasuredLine | null => {
  let widthPt = 0
  let codepoints = 0
  for (const [i, s] of spans.entries()) {
    if (s.noteRef !== undefined || s.invisible) continue
    const text = i === spans.length - 1 ? s.text.replace(/ +$/, '') : s.text
    if (text.length === 0) continue
    const size = s.fontSize * sizeScale
    const w = spanWidthPt(s, text, size, measure)
    if (w === null) return null
    const cps = [...text].length
    widthPt += w * (s.charScale ?? 1) + (s.charSpacingPt ?? 0) * cps
    codepoints += cps
  }
  return codepoints > 0 ? { widthPt, codepoints } : null
}

export function preflightFitBlock(
  block: TextBlock,
  availWidthPt: number,
  measure: SpanMeasurer = systemFontMeasurer,
  opts: { strict?: boolean } = {},
): void {
  if (availWidthPt <= 0 || !measurable(block)) return
  const fontSize = Math.max(...block.lines.flatMap((l) => l.spans.map((s) => s.fontSize)), 1)
  const spacingCapPt = SPACING_CAP_EMS * fontSize
  const floorPt = Math.max(SHRINK_FLOOR_PT, SHRINK_FLOOR_RATIO * fontSize)

  const overflowRatio = opts.strict ? 1 : OVERFLOW_RATIO
  const overflowAbsPt = opts.strict ? 0.25 : OVERFLOW_ABS_PT

  const targetRatio = opts.strict ? 0.99 : 0.998

  const availOf = (i: number): number =>
    (availWidthPt - (i === 0 ? Math.max(0, block.firstLineIndentPt) : 0)) * targetRatio

  const requiredSpacing = (sizeScale: number): number | null => {
    let spacing = 0
    for (const [i, line] of block.lines.entries()) {
      const m = measureLine(line.spans, measure, sizeScale)
      if (!m) return null
      const avail = availOf(i)
      if (m.widthPt <= avail * overflowRatio + overflowAbsPt) continue
      spacing = Math.min(spacing, (avail - m.widthPt) / m.codepoints)
    }
    return spacing
  }

  let steps = 0
  let spacing = requiredSpacing(1)
  if (spacing === null || spacing === 0) return

  while (
    spacing < -spacingCapPt - 1 / PT_TO_TWIPS &&
    steps < SHRINK_MAX_STEPS &&
    fontSize - (steps + 1) * SHRINK_STEP_PT >= floorPt
  ) {
    steps++
    const next = requiredSpacing((fontSize - steps * SHRINK_STEP_PT) / fontSize)
    if (next === null) return
    spacing = next
  }
  spacing = Math.max(spacing, -spacingCapPt)

  spacing = Math.floor(spacing * PT_TO_TWIPS) / PT_TO_TWIPS

  const shrinkPt = steps * SHRINK_STEP_PT
  const scale = (fontSize - shrinkPt) / fontSize
  for (const line of block.lines) {
    for (const span of line.spans) {
      if (span.noteRef !== undefined) continue
      if (shrinkPt > 0) span.fontSize = Math.max(floorPt, span.fontSize * scale)
      if (spacing < -0.01) span.charSpacingPt = (span.charSpacingPt ?? 0) + spacing
    }
  }
}
