import type { Rect } from '../geometry'
import { overlapRatio, rectHeight, rectWidth, median } from '../geometry'
import type { PageShapes, PdfChar, Stroke } from '../ir'

const HIGHLIGHT_COVER_MIN = 0.6

const HIGHLIGHT_MAX_HEIGHT_EMS = 2.5

const HIGHLIGHT_MAX_FONT_PT = 36

const HIGHLIGHT_MAX_PAGE_RATIO = 0.5

const WHITE_FILL = /^F[EF]F[EF]F[EF]$/i

const STRIKE_BAND_LO_EMS = 0.15
const STRIKE_BAND_HI_EMS = 0.62
const UNDERLINE_BAND_LO_EMS = -0.35
const UNDERLINE_BAND_HI_EMS = 0.12

const LINE_COVER_MIN = 0.6

const LINE_MAX_WIDTH_EMS = 0.25

const LINE_EXTEND_MAX_EMS = 1.5

const TABLE_EXCLUDE_TOL = 2

export interface StyledChars {
  chars: PdfChar[]
  warnings: string[]

  consumedStrokes: Set<Stroke>
}

const insideAny = (x: number, y: number, boxes: readonly Rect[]): boolean =>
  boxes.some(
    (b) =>
      x >= b.x0 - TABLE_EXCLUDE_TOL &&
      x <= b.x1 + TABLE_EXCLUDE_TOL &&
      y >= b.y0 - TABLE_EXCLUDE_TOL &&
      y <= b.y1 + TABLE_EXCLUDE_TOL,
  )

const isStylableChar = (c: PdfChar): boolean =>
  !c.isGenerated && c.code > 0x20 && rectWidth(c.box) > 0

interface CharStyle {
  highlight?: string
  underline?: boolean
  strike?: boolean
  underlineColorMismatch?: boolean
}

function xCover(stroke: Stroke, c: PdfChar): number {
  const w = rectWidth(c.box)
  if (w <= 0) return 0
  const overlap = Math.min(stroke.box.x1, c.box.x1) - Math.max(stroke.box.x0, c.box.x0)
  return overlap > 0 ? overlap / w : 0
}

export function applyTextShapeStyles(
  chars: readonly PdfChar[],
  shapes: PageShapes,
  tableBoxes: readonly Rect[],
  pageArea: number,
): StyledChars {
  const styles = new Map<number, CharStyle>()
  const styleOf = (i: number): CharStyle => {
    let s = styles.get(i)
    if (!s) styles.set(i, (s = {}))
    return s
  }
  const candidates = chars.map((c, i) => ({ c, i })).filter(({ c }) => isStylableChar(c))

  for (const fill of shapes.fills) {
    if (WHITE_FILL.test(fill.color)) continue
    if (
      pageArea > 0 &&
      rectWidth(fill.box) * rectHeight(fill.box) > HIGHLIGHT_MAX_PAGE_RATIO * pageArea
    ) {
      continue
    }
    const cx = (fill.box.x0 + fill.box.x1) / 2
    const cy = (fill.box.y0 + fill.box.y1) / 2
    if (insideAny(cx, cy, tableBoxes)) continue
    for (const { c, i } of candidates) {
      if (c.fontSize > HIGHLIGHT_MAX_FONT_PT) continue
      if (rectHeight(fill.box) > HIGHLIGHT_MAX_HEIGHT_EMS * Math.max(c.fontSize, 1)) continue
      if (overlapRatio(c.box, fill.box) >= HIGHLIGHT_COVER_MIN) styleOf(i).highlight = fill.color
    }
  }

  const warnings: string[] = []
  const consumedStrokes = new Set<Stroke>()
  let colorMismatch = false
  for (const stroke of shapes.strokes) {
    if (stroke.orientation !== 'h') continue
    const strokeY = (stroke.box.y0 + stroke.box.y1) / 2
    const strokeX = (stroke.box.x0 + stroke.box.x1) / 2
    if (insideAny(strokeX, strokeY, tableBoxes)) continue

    const under: Array<{ c: PdfChar; i: number }> = []
    const strike: Array<{ c: PdfChar; i: number }> = []
    for (const entry of candidates) {
      const { c } = entry
      const fs = Math.max(c.fontSize, 1)
      if (stroke.widthPt > LINE_MAX_WIDTH_EMS * fs) continue
      if (xCover(stroke, c) < LINE_COVER_MIN) continue
      const rel = (strokeY - c.originY) / fs
      if (rel >= STRIKE_BAND_LO_EMS && rel <= STRIKE_BAND_HI_EMS) strike.push(entry)
      else if (rel >= UNDERLINE_BAND_LO_EMS && rel < UNDERLINE_BAND_HI_EMS) under.push(entry)
    }
    const matched = [...under, ...strike]
    if (matched.length === 0) continue

    const textX0 = Math.min(...matched.map(({ c }) => c.box.x0))
    const textX1 = Math.max(...matched.map(({ c }) => c.box.x1))
    const em = median(matched.map(({ c }) => c.fontSize)) || 12
    if (
      textX0 - stroke.box.x0 > LINE_EXTEND_MAX_EMS * em ||
      stroke.box.x1 - textX1 > LINE_EXTEND_MAX_EMS * em
    ) {
      continue
    }

    for (const { i } of under) styleOf(i).underline = true
    for (const { i } of strike) styleOf(i).strike = true
    consumedStrokes.add(stroke)
    if (matched.some(({ c }) => c.color !== stroke.color)) colorMismatch = true
  }
  if (colorMismatch) {
    warnings.push(
      'underline/strikethrough color differs from text color (not representable, ignored)',
    )
  }

  if (styles.size === 0) return { chars: [...chars], warnings, consumedStrokes }
  const out = chars.map((c, i) => {
    const s = styles.get(i)
    if (!s || (!s.highlight && !s.underline && !s.strike)) return c
    const styled: PdfChar = { ...c }
    if (s.highlight) styled.highlight = s.highlight
    if (s.underline) styled.underline = true
    if (s.strike) styled.strike = true
    return styled
  })
  return { chars: out, warnings, consumedStrokes }
}
