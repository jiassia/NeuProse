import { median, minOf } from '../geometry'
import type { FootnoteIR, PageShapes, PdfChar } from '../ir'
import { groupIntoBlocks } from './blocks'
import { analyzeChars } from './chars'
import type { RawLine } from './lines'
import { groupIntoLines, isSpaceCode } from './lines'

const SEP_MAX_WIDTH_PT = 2
const SEP_MIN_LEN_PT = 36
const SEP_MAX_LEN_RATIO = 0.5
const SEP_LEFT_TOL_RATIO = 0.15
const SEP_MAX_Y_RATIO = 0.9

const MARKER_FONT_RATIO = 0.85
const ANCHOR_FONT_RATIO = 0.85

const ANCHOR_RAISE_RATIO = 0.12

const MARKER_MAX_START = 150
const MARKER_MAX_NOTES = 30

const isVisible = (c: PdfChar): boolean => !isSpaceCode(c.code) && c.code > 0x1f
const isDigit = (c: PdfChar): boolean => /^[0-9０-９]$/.test(c.text)

const digitValue = (chars: readonly PdfChar[]): number =>
  parseInt(
    chars
      .map((c) => String.fromCharCode(c.text.charCodeAt(0) - (c.text >= '０' ? 0xfee0 : 0)))
      .join(''),
    10,
  )

export interface DetectedFootnotes {

  bodyChars: PdfChar[]
  footnotes: FootnoteIR[]
}

const NONE = (chars: readonly PdfChar[]): DetectedFootnotes => ({
  bodyChars: [...chars],
  footnotes: [],
})

interface ParsedNote {
  num: number
  chars: PdfChar[]
}

function romanValue(text: string): number | null {
  if (!/^[ivx]{1,6}$/.test(text)) return null
  const one: Record<string, number> = { i: 1, v: 5, x: 10 }
  let total = 0
  for (let i = 0; i < text.length; i++) {
    const cur = one[text[i]!]!
    const next = one[text[i + 1] ?? ''] ?? 0
    total += cur < next ? -cur : cur
  }
  return total >= 1 && total <= 40 ? total : null
}

function markerLineValue(line: RawLine, bodyFont: number): number | null {
  const visible = line.chars.filter(isVisible)
  if (visible.length === 0 || visible.length > 3) return null
  const font = Math.max(...visible.map((c) => c.fontSize))
  if (font > MARKER_FONT_RATIO * bodyFont) return null
  if (visible.every(isDigit)) return digitValue(visible)
  return romanValue(visible.map((c) => c.text).join(''))
}

function inlineMarker(line: RawLine): { num: number; rest: PdfChar[] } | null {
  const chars = line.chars
  let i = 0
  while (i < chars.length && !isVisible(chars[i]!)) i++
  const digits: PdfChar[] = []
  while (i < chars.length && isDigit(chars[i]!) && digits.length <= 3) {
    digits.push(chars[i]!)
    i++
  }
  if (digits.length === 0 || digits.length > 3) return null
  const rest = chars.slice(i)
  const restVisible = rest.filter(isVisible)
  if (restVisible.length === 0) return null
  const restFont = median(restVisible.map((c) => c.fontSize))
  if (Math.max(...digits.map((c) => c.fontSize)) > MARKER_FONT_RATIO * restFont) return null
  return { num: digitValue(digits), rest }
}

const nextNumOk = (prev: number, next: number): boolean =>
  next === prev + 1 || next === prev || next === 1

function parseNotes(below: RawLine[], bodyFont: number): ParsedNote[] | null {
  const notes: ParsedNote[] = []
  let current: ParsedNote | null = null
  for (const line of below) {
    const markerValue = markerLineValue(line, bodyFont)
    if (markerValue !== null) {
      if (current) notes.push(current)
      current = { num: markerValue, chars: [] }
      continue
    }
    const inline = inlineMarker(line)
    if (inline && (current === null || nextNumOk(current.num, inline.num))) {
      if (current) notes.push(current)
      current = { num: inline.num, chars: [...inline.rest] }
      continue
    }
    if (current === null) return null
    current.chars.push(...line.chars)
  }
  if (current) notes.push(current)

  if (notes.length === 0 || notes.length > MARKER_MAX_NOTES) return null
  if (notes[0]!.num < 1 || notes[0]!.num > MARKER_MAX_START) return null
  for (const [i, note] of notes.entries()) {
    if (i > 0 && !nextNumOk(notes[i - 1]!.num, note.num)) return null
    if (!note.chars.some(isVisible)) return null
  }
  return notes
}

function findAnchor(body: readonly PdfChar[], num: number): number[] | null {
  const wanted = String(num)
  for (let i = 0; i < body.length; i++) {
    if (body[i]!.noteRef !== undefined) continue
    const idx: number[] = []
    for (let j = i; j < body.length && idx.length < wanted.length; j++) {
      const c = body[j]!
      if (!isVisible(c)) break
      if (!isDigit(c) || c.noteRef !== undefined) break
      idx.push(j)
    }
    if (idx.length === 0 || String(digitValue(idx.map((at) => body[at]!))) !== wanted) continue

    let nb: PdfChar | undefined
    for (let j = i - 1; j >= 0; j--) {
      const c = body[j]!
      if (isVisible(c) && !idx.includes(j)) {
        nb = c
        break
      }
    }
    if (!nb) {
      const after = body[idx[idx.length - 1]! + 1]
      if (after && isVisible(after)) nb = after
    }
    if (!nb) continue
    const c0 = body[i]!
    const raised = c0.originY >= nb.originY + ANCHOR_RAISE_RATIO * nb.fontSize
    const small = c0.fontSize <= ANCHOR_FONT_RATIO * nb.fontSize
    if (raised && small) return idx
  }
  return null
}

export function detectFootnotes(
  chars: readonly PdfChar[],
  shapes: PageShapes,
  pageIndex: number,
  widthPt: number,
  heightPt: number,
): DetectedFootnotes {
  const visible = chars.filter(isVisible)
  if (visible.length === 0 || shapes.strokes.length === 0) return NONE(chars)

  const contentLeft = minOf(visible.map((c) => c.box.x0))
  const bodyFont = median(visible.map((c) => c.fontSize)) || 12

  // underline never parses as notes, so the scan falls through to the real one
  const separators = shapes.strokes
    .filter((s) => {
      if (s.orientation !== 'h' || s.widthPt > SEP_MAX_WIDTH_PT) return false
      const len = s.box.x1 - s.box.x0
      if (len < SEP_MIN_LEN_PT || len > SEP_MAX_LEN_RATIO * widthPt) return false
      if (s.box.x0 > contentLeft + SEP_LEFT_TOL_RATIO * widthPt) return false
      return (s.box.y0 + s.box.y1) / 2 < SEP_MAX_Y_RATIO * heightPt
    })
    .sort((a, b) => b.box.y1 - a.box.y1)

  const lines = groupIntoLines(chars)
  for (const sep of separators) {
    const sepY = (sep.box.y0 + sep.box.y1) / 2
    const below = lines.filter((l) => l.baseline < sepY).sort((a, b) => b.baseline - a.baseline)
    if (below.length === 0) continue
    const notes = parseNotes(below, bodyFont)
    if (!notes) continue

    const noteChars = new Set<PdfChar>()
    for (const line of below) for (const c of line.chars) noteChars.add(c)
    const body = chars.filter((c) => !noteChars.has(c))
    const lastVisibleBody = [...body].reverse().find(isVisible)
    if (!lastVisibleBody) return NONE(chars)

    const footnotes: FootnoteIR[] = []
    const dropFromBody = new Set<PdfChar>()
    const syntheticAnchors: PdfChar[] = []
    for (const [seq, note] of notes.entries()) {

      const id = String((pageIndex + 1) * 100 + seq + 1)
      const anchor = findAnchor(body, note.num)
      if (anchor) {
        const first = body[anchor[0]]!
        first.noteRef = id
        first.text = ''
        for (const at of anchor.slice(1)) dropFromBody.add(body[at]!)
      } else {

        syntheticAnchors.push({
          ...lastVisibleBody,
          text: '',
          noteRef: id,
          box: { ...lastVisibleBody.box, x0: lastVisibleBody.box.x1 },
          looseBox: { ...lastVisibleBody.looseBox, x0: lastVisibleBody.looseBox.x1 },
          originX: lastVisibleBody.looseBox.x1,
          isGenerated: true,
        })
      }
      footnotes.push({
        id,
        marker: String(note.num),
        blocks: groupIntoBlocks(analyzeChars(note.chars)),
      })
    }

    const bodyChars: PdfChar[] = []
    for (const c of chars) {
      if (noteChars.has(c) || dropFromBody.has(c)) continue
      bodyChars.push(c)
      if (c === lastVisibleBody) bodyChars.push(...syntheticAnchors)
    }

    const sepIdx = shapes.strokes.indexOf(sep)
    if (sepIdx >= 0) shapes.strokes.splice(sepIdx, 1)
    return { bodyChars, footnotes }
  }
  return NONE(chars)
}
