import bidiFactory, { type Bidi } from 'bidi-js'
import type { Dir, Line, PdfChar } from '../ir'
import { rectCenterX } from '../geometry'
import { isRtlScript } from '../script'
import { isSpaceCode } from './lines'
import { medianCharGap, spaceGapThreshold } from './words'

let bidiSingleton: Bidi | null = null
const getBidi = (): Bidi => (bidiSingleton ??= bidiFactory())

const isArabicPresentationForm = (code: number): boolean =>
  (code >= 0xfb50 && code <= 0xfdff) || (code >= 0xfe70 && code <= 0xfeff)

export function normalizeArabicForms(chars: readonly PdfChar[]): PdfChar[] {
  return chars.map((c) => {
    if (!isArabicPresentationForm(c.code)) return c
    let text = c.text.normalize('NFKC')

    if (text.length > 1 && text.startsWith(' ')) text = text.slice(1)
    return text === c.text ? c : { ...c, text }
  })
}

export const lineHasRtl = (chars: readonly PdfChar[]): boolean =>
  chars.some((c) => isRtlScript(c.script))

export function repairArabicJunkLigatures(visual: PdfChar[], lineGap: number): void {
  for (let i = 0; i < visual.length; i++) {
    const c = visual[i]!
    if (c.text.length !== 1 || !/[A-Za-z]/.test(c.text)) continue
    const gapTo = (a: PdfChar, b: PdfChar): number => b.looseBox.x0 - a.looseBox.x1
    const threshold = spaceGapThreshold(Math.max(c.fontSize, 1), lineGap)
    const arabicNeighbor = (n: PdfChar | undefined, gap: number): boolean =>
      n !== undefined && n.script === 'arabic' && n.fontFamily === c.fontFamily && gap < threshold
    const left = visual[i - 1]
    const right = visual[i + 1]
    const leftArabic = arabicNeighbor(left, left ? gapTo(left, c) : Infinity)
    const rightArabic = arabicNeighbor(right, right ? gapTo(c, right) : Infinity)
    const leftBoundary = left === undefined || isSpaceCode(left.code) || gapTo(left, c) >= threshold
    const rightBoundary =
      right === undefined || isSpaceCode(right.code) || gapTo(c, right) >= threshold
    if (
      (leftArabic || rightArabic) &&
      (leftArabic || leftBoundary) &&
      (rightArabic || rightBoundary)
    ) {
      visual[i] = { ...c, text: 'لا', code: 0x0644, script: 'arabic' }
    }
  }
}

function syntheticSpace(at: number, template: PdfChar): PdfChar {
  return {
    ...template,
    code: 0x20,
    text: ' ',
    box: { x0: at, x1: at, y0: template.box.y0, y1: template.box.y1 },
    looseBox: { x0: at, x1: at, y0: template.looseBox.y0, y1: template.looseBox.y1 },
    originX: at,
    isGenerated: true,
    isHyphen: false,
    script: 'common',
  }
}

export function reorderVisualToLogical(chars: readonly PdfChar[]): PdfChar[] {

  const sameGlyphBox = (a: PdfChar, b: PdfChar): boolean =>
    Math.abs(a.box.x0 - b.box.x0) < 0.05 &&
    Math.abs(a.box.x1 - b.box.x1) < 0.05 &&
    Math.abs(a.box.y0 - b.box.y0) < 0.05 &&
    Math.abs(a.box.y1 - b.box.y1) < 0.05
  const clustered: PdfChar[] = []
  for (const c of chars) {
    const prev = clustered[clustered.length - 1]
    if (
      prev !== undefined &&
      !isSpaceCode(prev.code) &&
      !isSpaceCode(c.code) &&
      prev.script === c.script &&
      sameGlyphBox(prev, c)
    ) {
      clustered[clustered.length - 1] = { ...prev, text: prev.text + c.text }
      continue
    }
    clustered.push(c)
  }

  const visual = clustered.sort((a, b) => rectCenterX(a.looseBox) - rectCenterX(b.looseBox))

  const lineGap = medianCharGap(visual)
  repairArabicJunkLigatures(visual, lineGap)
  const hasRealSpace = visual.some((c) => isSpaceCode(c.code) && !c.isGenerated)
  const withSpaces: PdfChar[] = []
  for (const c of visual) {
    if (hasRealSpace && isSpaceCode(c.code) && c.isGenerated) continue
    const prev = withSpaces[withSpaces.length - 1]
    if (
      !hasRealSpace &&
      prev &&
      !isSpaceCode(prev.code) &&
      !isSpaceCode(c.code) &&
      c.looseBox.x0 - prev.looseBox.x1 >
        spaceGapThreshold(Math.max(Math.min(prev.fontSize, c.fontSize), 1), lineGap)
    ) {
      withSpaces.push(syntheticSpace(prev.looseBox.x1, prev))
    }
    withSpaces.push(c)
  }

  const unitToChar: number[] = []
  let text = ''
  for (const [i, c] of withSpaces.entries()) {
    const t = c.text || ' '
    for (let u = 0; u < t.length; u++) unitToChar.push(i)
    text += t
  }
  const bidi = getBidi()
  const levels = bidi.getEmbeddingLevels(text)
  const indices = bidi.getReorderedIndices(text, levels)

  const out: PdfChar[] = []
  const seen = new Set<number>()
  for (const unit of indices) {
    const charIdx = unitToChar[unit]!
    if (seen.has(charIdx)) continue
    seen.add(charIdx)
    let c = withSpaces[charIdx]!

    if (c.text.length === 1 && (levels.levels[unit]! & 1) === 1) {
      const mirror = bidi.getMirroredCharacter(c.text)
      if (mirror) c = { ...c, text: mirror }
    }
    out.push(c)
  }
  return out
}

export function firstStrongDir(lines: readonly Line[]): Dir {
  for (const line of lines) {
    for (const span of line.spans) {
      if (isRtlScript(span.script)) return 'rtl'
      if (span.script !== 'common') return 'ltr'
    }
  }
  return 'ltr'
}
