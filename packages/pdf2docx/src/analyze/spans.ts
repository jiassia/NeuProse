import type { Rect } from '../geometry'
import { approxEq, median, rectUnion } from '../geometry'
import type { Dir, PdfChar, Span } from '../ir'
import type { UnicodeScript } from '../script'
import { isEastAsianScript, isRtlScript } from '../script'
import type { Word } from './words'

const FONT_SIZE_TOL = 0.1

const CHAR_SCALE_TOL = 0.015

const CHAR_SPACING_MIN_PT = 0.05

const CHAR_SPACING_MAX_EMS = 2

const SPACE_INK_HEALTHY_EMS = 0.18

const ARTIFACT_TRACKING_MIN_EMS = 0.15

const EA_FULLWIDTH_MIN_EMS = 0.9

const BOLD_NAME = /bold|black|heavy|semibold|demibold|\bdemi\b/i

export const isBoldChar = (c: PdfChar): boolean =>
  c.fontWeight >= 600 || BOLD_NAME.test(c.fontFamily)

function sameStyle(a: PdfChar, b: PdfChar): boolean {
  return (
    a.fontFamily === b.fontFamily &&
    approxEq(a.fontSize, b.fontSize, FONT_SIZE_TOL) &&
    isBoldChar(a) === isBoldChar(b) &&
    a.italic === b.italic &&
    a.color === b.color &&
    a.highlight === b.highlight &&
    a.underline === b.underline &&
    a.strike === b.strike &&
    a.invisible === b.invisible &&
    a.href === b.href
  )
}

const dirOf = (script: UnicodeScript): Dir => (isRtlScript(script) ? 'rtl' : 'ltr')

interface OpenSpan {
  anchor: PdfChar
  lastChar: PdfChar
  text: string
  box: Rect
  script: UnicodeScript

  scales: number[]

  trackings: number[]

  eaAdvances: number[]

  spaceInkGaps: number[]

  intraInkGaps: number[]

  spaceAdvances: number[]
}

export function buildSpans(words: readonly Word[]): Span[] {
  const spans: Span[] = []
  let open: OpenSpan | null = null

  const flush = (): void => {
    if (!open) return
    const span: Span = {
      text: open.text,
      box: open.box,
      fontSize: open.anchor.fontSize,
      fontFamily: open.anchor.fontFamily,
      bold: isBoldChar(open.anchor),
      italic: open.anchor.italic,
      color: open.anchor.color,
      dir: dirOf(open.script),
      script: open.script,
    }
    if (open.anchor.highlight) span.highlight = open.anchor.highlight
    if (open.anchor.underline) span.underline = true
    if (open.anchor.strike) span.strike = true
    if (open.anchor.invisible) span.invisible = true
    if (open.anchor.href !== undefined) span.href = open.anchor.href

    const scale = median(open.scales)
    if (
      Number.isFinite(scale) &&
      scale >= 0.01 &&
      scale <= 6 &&
      Math.abs(scale - 1) >= CHAR_SCALE_TOL
    ) {
      span.charScale = scale
    }
    if (open.trackings.length >= 2) {
      const tracking = median(open.trackings)

      let metricsArtifact = false
      if (tracking < 0 && (open.spaceInkGaps.length > 0 || open.spaceAdvances.length > 0)) {
        const em = Math.max(open.anchor.fontSize, 1)
        const extreme = tracking <= -(ARTIFACT_TRACKING_MIN_EMS * em)
        const spaceGap = open.spaceInkGaps.length > 0 ? median(open.spaceInkGaps) : -Infinity

        const overhang = open.intraInkGaps.length > 0 ? Math.min(0, median(open.intraInkGaps)) : 0

        const healthyAdvance =
          open.spaceAdvances.length > 0 && median(open.spaceAdvances) >= SPACE_INK_HEALTHY_EMS * em
        metricsArtifact =
          spaceGap >= SPACE_INK_HEALTHY_EMS * em ||
          (extreme && (healthyAdvance || spaceGap - overhang >= SPACE_INK_HEALTHY_EMS * em))
      }

      if (tracking < 0 && !metricsArtifact && open.eaAdvances.length >= 2) {
        const em = Math.max(open.anchor.fontSize, 1)
        if (median(open.eaAdvances) >= EA_FULLWIDTH_MIN_EMS * em) metricsArtifact = true
      }
      if (
        !metricsArtifact &&
        Number.isFinite(tracking) &&
        Math.abs(tracking) >= CHAR_SPACING_MIN_PT &&
        Math.abs(tracking) <= 720
      ) {
        span.charSpacingPt = tracking
      }
    }
    spans.push(span)
    open = null
  }

  let prevTracked: PdfChar | null = null
  for (const word of words) {
    if (word.spaceBefore) {
      if (open) {
        open.text += ' '

        const first = word.chars.find((c) => c.text.length > 0)
        if (first !== undefined) {
          open.spaceInkGaps.push(first.box.x0 - open.lastChar.box.x1)
        }
        if (word.spaceAdvancePt !== undefined && word.spaceAdvancePt > 0) {
          open.spaceAdvances.push(word.spaceAdvancePt)
        }
      }
      prevTracked = null
    }
    for (const c of word.chars) {

      if (c.noteRef !== undefined) {
        flush()
        spans.push({
          text: c.text,
          box: c.box,
          fontSize: c.fontSize,
          fontFamily: c.fontFamily,
          bold: isBoldChar(c),
          italic: c.italic,
          color: c.color,
          dir: dirOf(c.script),
          script: c.script,
          noteRef: c.noteRef,
        })
        prevTracked = null
        continue
      }
      if (open) {
        const styleBreak = !sameStyle(open.lastChar, c)

        const scriptBreak =
          c.script !== 'common' && open.script !== 'common' && c.script !== open.script
        if (styleBreak || scriptBreak) {
          flush()
          prevTracked = null
        }
      }
      if (!open) {
        open = {
          anchor: c,
          lastChar: c,
          text: '',
          box: c.box,
          script: c.script,
          scales: [],
          trackings: [],
          eaAdvances: [],
          spaceInkGaps: [],
          intraInkGaps: [],
          spaceAdvances: [],
        }
      } else if (open.script === 'common' && c.script !== 'common') {
        open.script = c.script
      }
      open.text += c.text
      open.box = rectUnion(open.box, c.box)
      open.scales.push(c.hscale ?? 1)
      if (prevTracked) {

        const advance = c.originX - prevTracked.originX
        const nominal = prevTracked.looseBox.x1 - prevTracked.looseBox.x0
        if (advance > 0 && advance <= CHAR_SPACING_MAX_EMS * prevTracked.fontSize && nominal > 0) {
          open.trackings.push(advance - nominal)
          if (isEastAsianScript(prevTracked.script)) open.eaAdvances.push(advance)
          if (c.box.x1 > c.box.x0 && prevTracked.box.x1 > prevTracked.box.x0) {
            open.intraInkGaps.push(c.box.x0 - prevTracked.box.x1)
          }
        }
      }
      prevTracked = c
      open.lastChar = c
    }
  }
  flush()
  return spans
}
