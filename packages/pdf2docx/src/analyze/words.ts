import type { Rect } from '../geometry'
import { median, rectUnion } from '../geometry'
import type { PdfChar } from '../ir'
import { isNoSpaceScript } from '../script'
import { isSpaceCode } from './lines'

export interface Word {
  chars: PdfChar[]
  text: string
  box: Rect

  spaceBefore: boolean

  spaceAdvancePt?: number
}

const HYPHEN_MARKER = 0x02

export function spaceGapThreshold(fontSize: number, medianCharGap: number): number {
  const base = 0.18 * fontSize
  if (medianCharGap > 0.06 * fontSize) return Math.max(base, medianCharGap + 0.1 * fontSize)
  return base
}

const TRACKING_MAX_EMS = 0.15

const GENERATED_BOUNDARY_KEEP_EMS = 0.75

const LETTER_SPACED_MIN_EMS = 0.5

const LETTER_SPACED_MAX_EMS = 2

const LETTER_SPACED_MIN_GAPS = 4

const LETTER_SPACED_UNIFORM_MIN = 0.75

const LETTER_SPACED_BAND_LO = 0.55
const LETTER_SPACED_BAND_HI = 1.6

export function isLetterSpacedLine(chars: readonly PdfChar[]): boolean {
  const sorted = [...chars].sort((a, b) => a.looseBox.x0 - b.looseBox.x0)
  const gaps: number[] = []
  const sizes: number[] = []
  let prev: PdfChar | null = null
  let sawSpace = false
  for (const c of sorted) {
    if (isSpaceCode(c.code)) {
      sawSpace = true
      continue
    }
    if (c.code <= 0x1f) continue
    sizes.push(c.fontSize)
    if (prev && !sawSpace) gaps.push(charGap(prev, c))
    prev = c
    sawSpace = false
  }
  if (gaps.length < LETTER_SPACED_MIN_GAPS) return false
  const fontSize = Math.max(median(sizes), 1)
  const med = median(gaps)
  if (med < LETTER_SPACED_MIN_EMS * fontSize || med > LETTER_SPACED_MAX_EMS * fontSize) return false
  const near = gaps.filter(
    (g) => g >= LETTER_SPACED_BAND_LO * med && g <= LETTER_SPACED_BAND_HI * med,
  ).length
  return near / gaps.length >= LETTER_SPACED_UNIFORM_MIN
}

export function medianCharGap(chars: readonly PdfChar[]): number {
  const gaps: number[] = []
  for (let i = 1; i < chars.length; i++) {
    const prev = chars[i - 1]!
    const cur = chars[i]!
    if (isSpaceCode(prev.code) || isSpaceCode(cur.code)) continue
    const gap = charGap(prev, cur)
    const fontSize = Math.max(Math.min(prev.fontSize, cur.fontSize), 1)
    if (gap > 0 && gap <= TRACKING_MAX_EMS * fontSize) gaps.push(gap)
  }
  return median(gaps)
}

function charGap(prev: PdfChar, cur: PdfChar): number {
  return cur.looseBox.x0 - prev.looseBox.x1
}

const TRACKED_PITCH_MIN_RATIO = 1.35

const TRACKED_PITCH_UNIFORM_MIN = 0.7

const TRACKED_PITCH_BAND = 0.25

const TRACKED_MIN_PAIRS = 6

const TRACKED_OVERLAP_MIN_EMS = 0.05

function trackedPitchOf(chars: readonly PdfChar[]): number | null {
  const pitches: number[] = []
  let negGaps = 0
  let prev: PdfChar | null = null
  for (const c of chars) {
    if (isSpaceCode(c.code) || c.code <= 0x1f) continue
    if (prev && !isNoSpaceScript(prev.script) && !isNoSpaceScript(c.script)) {
      const fontSize = Math.min(prev.fontSize, c.fontSize) || 1
      if (charGap(prev, c) < -TRACKED_OVERLAP_MIN_EMS * fontSize) negGaps++
      pitches.push(c.originX - prev.originX)
    }
    prev = c
  }
  if (pitches.length < TRACKED_MIN_PAIRS || negGaps < pitches.length / 2) return null
  const med = median(pitches)
  if (med <= 0) return null
  const near = pitches.filter((p) => Math.abs(p - med) <= TRACKED_PITCH_BAND * med).length
  return near / pitches.length >= TRACKED_PITCH_UNIFORM_MIN ? med : null
}

function shouldInsertSpace(prev: PdfChar, cur: PdfChar, lineGap: number): boolean {

  if (isNoSpaceScript(prev.script) || isNoSpaceScript(cur.script)) return false
  const fontSize = Math.min(prev.fontSize, cur.fontSize) || Math.max(prev.fontSize, cur.fontSize)
  return charGap(prev, cur) > spaceGapThreshold(Math.max(fontSize, 1), lineGap)
}

export interface WordOptions {

  inferSpaces?: boolean
}

const WORD_GAP_FLOOR_RATIO = 0.5

function realWordGapFloor(chars: readonly PdfChar[]): number | null {
  const gaps: number[] = []
  let prevVisible: PdfChar | null = null
  let realSpaceSeen = false
  for (const c of chars) {
    if (isSpaceCode(c.code)) {
      if (!c.isGenerated) realSpaceSeen = true
      continue
    }
    if (c.code <= 0x1f) continue
    if (
      realSpaceSeen &&
      prevVisible &&
      !isNoSpaceScript(c.script) &&
      !isNoSpaceScript(prevVisible.script)
    ) {
      gaps.push(charGap(prevVisible, c))
    }
    realSpaceSeen = false
    prevVisible = c
  }
  return gaps.length > 0 ? WORD_GAP_FLOOR_RATIO * median(gaps) : null
}

export function groupIntoWords(chars: readonly PdfChar[], options: WordOptions = {}): Word[] {

  const inferSpaces = (options.inferSpaces ?? true) && !isLetterSpacedLine(chars)
  const lineGap = medianCharGap(chars)
  const trackedPitch = inferSpaces ? trackedPitchOf(chars) : null
  const wordGapFloor = realWordGapFloor(chars)
  const words: Word[] = []
  let current: PdfChar[] = []
  let pendingSpace = false

  let pendingSpaceGenerated = true

  let pendingSpaceChar: PdfChar | null = null
  let pendingSpaceCount = 0
  let prevVisible: PdfChar | null = null

  const flush = (spaceBefore: boolean, spaceAdvancePt?: number): void => {
    if (current.length === 0) return
    const word: Word = {
      chars: current,
      text: current.map((c) => c.text).join(''),
      box: current.map((c) => c.box).reduce(rectUnion),
      spaceBefore,
    }
    if (spaceAdvancePt !== undefined) word.spaceAdvancePt = spaceAdvancePt
    words.push(word)
    current = []
  }

  let currentSpaceBefore = false
  let currentSpaceAdvance: number | undefined
  for (const c of chars) {
    if (c.code === HYPHEN_MARKER) continue
    if (isSpaceCode(c.code)) {
      if (!pendingSpace) {
        pendingSpaceGenerated = true
        pendingSpaceChar = null
        pendingSpaceCount = 0
      }
      pendingSpace = true
      pendingSpaceGenerated &&= c.isGenerated
      pendingSpaceCount++
      if (!c.isGenerated) pendingSpaceChar ??= c
      continue
    }

    if (
      pendingSpace &&
      pendingSpaceGenerated &&
      (isNoSpaceScript(c.script) || (prevVisible !== null && isNoSpaceScript(prevVisible.script)))
    ) {
      const boundary =
        prevVisible !== null && isNoSpaceScript(prevVisible.script) !== isNoSpaceScript(c.script)
      const fontPt = Math.max(
        prevVisible !== null ? Math.min(prevVisible.fontSize, c.fontSize) : c.fontSize,
        1,
      )
      const wideGap =
        prevVisible !== null && charGap(prevVisible, c) >= GENERATED_BOUNDARY_KEEP_EMS * fontPt
      if (!(boundary && wideGap)) pendingSpace = false
    }

    const underWordGap =
      wordGapFloor !== null &&
      prevVisible !== null &&
      !isNoSpaceScript(c.script) &&
      !isNoSpaceScript(prevVisible.script) &&
      charGap(prevVisible, c) < wordGapFloor
    if (pendingSpace && pendingSpaceGenerated && underWordGap) pendingSpace = false

    const inferredSpace =
      inferSpaces &&
      prevVisible !== null &&
      current.length > 0 &&
      ((!underWordGap && shouldInsertSpace(prevVisible, c, lineGap)) ||
        (trackedPitch !== null &&
          !isNoSpaceScript(prevVisible.script) &&
          !isNoSpaceScript(c.script) &&
          c.originX - prevVisible.originX >= TRACKED_PITCH_MIN_RATIO * trackedPitch))
    const noSpaceChar = isNoSpaceScript(c.script)
    const prevNoSpace = prevVisible !== null && isNoSpaceScript(prevVisible.script)

    if (pendingSpace || inferredSpace || noSpaceChar || prevNoSpace) {

      flush(currentSpaceBefore, currentSpaceAdvance)
      currentSpaceBefore = pendingSpace || inferredSpace

      currentSpaceAdvance =
        pendingSpace && pendingSpaceCount === 1 && pendingSpaceChar !== null
          ? c.originX - pendingSpaceChar.originX
          : undefined
      pendingSpace = false
    }
    current.push(c)
    prevVisible = c
  }
  flush(currentSpaceBefore, currentSpaceAdvance)
  return words
}
