import { approxEq, maxOf, median, minOf, rectCenterX, rectUnionAll } from '../geometry'
import type { Line, TextBlock } from '../ir'
import { isNoSpaceScript } from '../script'
import { firstStrongDir } from './rtl'

export interface BodyContext {
  bodyLeft: number
  bodyRight: number
}

const GAP_MEDIAN_RATIO = 1.5
const GAP_LINE_HEIGHT_MIN = 0.45

const ITEM_MAX_WIDTH_RATIO = 0.85

const ITEM_MAX_INDENT_EMS = 4

const GAP_ABS_MAX_LINE_HEIGHTS = 2

const INDENT_MIN_EMS = 0.8
const INDENT_MAX_EMS = 4

const JUSTIFY_MIN_LINES = 4

const JUSTIFY_RIGHT_TOL_EMS = 0.3

const SHORT_LINE_EMS = 3

const SIZE_BREAK_RATIO = 1.5

function lineFontSize(line: Line): number {
  return median(line.spans.map((s) => s.fontSize)) || 12
}

export function bodyContextOf(lines: readonly Line[]): BodyContext {
  if (lines.length === 0) return { bodyLeft: 0, bodyRight: 0 }
  return {
    bodyLeft: minOf(lines.map((l) => l.box.x0)),
    bodyRight: maxOf(lines.map((l) => l.box.x1)),
  }
}

function isParagraphBreak(
  prev: Line,
  cur: Line,
  medianGap: number,
  medianLineH: number,
  body: BodyContext,
): boolean {
  const fontSize = Math.max(lineFontSize(prev), lineFontSize(cur))
  const tol = 0.4 * fontSize

  const smaller = Math.min(lineFontSize(prev), lineFontSize(cur))
  if (smaller > 0 && fontSize / smaller >= SIZE_BREAK_RATIO) return true

  const gap = prev.box.y0 - cur.box.y1
  const allowed = Math.min(
    Math.max(GAP_MEDIAN_RATIO * medianGap, GAP_LINE_HEIGHT_MIN * medianLineH),
    GAP_ABS_MAX_LINE_HEIGHTS * medianLineH,
  )
  if (gap > allowed) return true

  if (cur.hardBreakBefore) return false

  const indent = cur.box.x0 - prev.box.x0
  if (
    approxEq(prev.box.x0, body.bodyLeft, tol) &&
    indent > INDENT_MIN_EMS * fontSize &&
    indent < INDENT_MAX_EMS * fontSize &&
    cur.box.x1 >= body.bodyRight - 2 * fontSize
  ) {
    return true
  }

  if (
    approxEq(prev.box.x0, body.bodyLeft, tol) &&
    approxEq(cur.box.x0, body.bodyLeft, tol) &&
    body.bodyRight - prev.box.x1 > SHORT_LINE_EMS * fontSize &&
    cur.box.x1 - prev.box.x1 > fontSize
  ) {
    return true
  }

  return false
}

function splitRunOnItems(group: Line[], wrap: { left: number; right: number }): Line[][] {
  if (group.length < 2) return [group]
  const fontSize = median(group.map(lineFontSize)) || 12
  const tol = 0.4 * fontSize
  const left = group[0]!.box.x0
  if (left - wrap.left >= ITEM_MAX_INDENT_EMS * fontSize) return [group]
  if (!group.every((l) => approxEq(l.box.x0, left, tol))) return [group]
  const groupRight = maxOf(group.map((l) => l.box.x1))
  const isItemEnd = (l: Line, next: Line): boolean =>
    l.box.x1 - l.box.x0 < ITEM_MAX_WIDTH_RATIO * (wrap.right - wrap.left) &&
    groupRight - l.box.x1 >= firstWordWidthPt(next) + HARD_BREAK_WORD_SLACK_EMS * fontSize
  const evidence = group.some((l, i) => i < group.length - 1 && isItemEnd(l, group[i + 1]!))
  if (!evidence) return [group]

  return group.map((l) => {
    if (!l.hardBreakBefore) return [l]
    const { hardBreakBefore: _, ...rest } = l
    return [rest]
  })
}

function inferFormat(
  lines: Line[],
  body: BodyContext,
): { align: TextBlock['align']; firstLineIndentPt: number } {
  const fontSize = median(lines.map(lineFontSize)) || 12
  const tol = Math.max(fontSize, (body.bodyRight - body.bodyLeft) * 0.02)

  if (lines.length === 1) {
    const line = lines[0]!
    const leftGap = line.box.x0 - body.bodyLeft
    const rightGap = body.bodyRight - line.box.x1
    if (leftGap <= tol) return { align: 'left', firstLineIndentPt: 0 }
    if (rightGap <= tol && leftGap > 2 * tol) return { align: 'right', firstLineIndentPt: 0 }
    if (approxEq(leftGap, rightGap, 2 * tol) && leftGap > 2 * tol) {
      return { align: 'center', firstLineIndentPt: 0 }
    }

    const indent = leftGap > 0.5 * fontSize && leftGap < INDENT_MAX_EMS * fontSize ? leftGap : 0
    return { align: 'left', firstLineIndentPt: indent }
  }

  const lefts = lines.map((l) => l.box.x0)
  const rights = lines.map((l) => l.box.x1)
  const centers = lines.map((l) => rectCenterX(l.box))
  const spread = (values: number[]): number => maxOf(values) - minOf(values)

  const bodyLefts = lefts.slice(1)
  const leftAligned = spread(bodyLefts) <= tol
  const rightAligned = spread(rights) <= tol
  const centerAligned = spread(centers) <= tol

  const floating = minOf(lefts) - body.bodyLeft > tol
  if (centerAligned && spread(lefts) > tol && spread(rights) > tol && floating) {
    return { align: 'center', firstLineIndentPt: 0 }
  }

  let align: TextBlock['align'] = 'left'
  if (!leftAligned && rightAligned) align = 'right'
  else if (!leftAligned && !rightAligned && centerAligned) align = 'center'

  else if (leftAligned && rightAligned === false && lines.length >= JUSTIFY_MIN_LINES) {
    const nonLast = rights.slice(0, -1)
    if (
      spread(nonLast) <= JUSTIFY_RIGHT_TOL_EMS * fontSize &&
      rights[rights.length - 1]! <= maxOf(nonLast) + tol
    ) {
      align = 'justify'
    }
  }

  let firstLineIndentPt = 0
  if ((align === 'left' || align === 'justify') && leftAligned) {
    const paraLeft = minOf(bodyLefts)
    const indent = lines[0]!.box.x0 - paraLeft
    if (indent > 0.5 * fontSize && indent < INDENT_MAX_EMS * fontSize) firstLineIndentPt = indent
  }
  return { align, firstLineIndentPt }
}

const HARD_BREAK_MIN_LEFTOVER_EMS = 1

const HARD_BREAK_WORD_SLACK_EMS = 0.5

const HARD_BREAK_MIN_LEFTOVER_RATIO = 0.4

const HARD_BREAK_ZONE_PITCH_RATIO = 1.35

const PIN_STACK_MAX_LINES = 3

const HEADING_BREAK_MIN_SIZE_PT = 24

const HEADING_BREAK_MAX_LINES = 3

function firstWordWidthPt(line: Line): number {
  const span = line.spans[0]
  if (!span) return 0
  const spanW = span.box.x1 - span.box.x0
  const text = span.text.trim()
  const chars = Math.max(1, [...text].length)
  if (isNoSpaceScript(span.script)) return spanW / chars
  const spaceIdx = text.indexOf(' ')
  if (spaceIdx <= 0) return spanW
  return spanW * (spaceIdx / chars)
}

function markHardBreaks(
  group: Line[],
  align: TextBlock['align'],
  wrapLeft: number,
  wrapRight: number,
  pinOpenLeaded: boolean,
): Line[] {
  if (group.length < 2) return group
  const groupLeft = minOf(group.map((l) => l.box.x0))
  const groupRight = maxOf(group.map((l) => l.box.x1))

  const displayHeading =
    group.length <= HEADING_BREAK_MAX_LINES &&
    group.every((l) => lineFontSize(l) >= HEADING_BREAK_MIN_SIZE_PT)
  return group.map((line, i) => {
    if (i === 0) return line
    const prev = group[i - 1]!
    if (prev.endsWithHyphen) return line
    if (displayHeading) return { ...line, hardBreakBefore: true }
    const fontSize = lineFontSize(prev)
    let leftover: number
    if (align === 'right') leftover = prev.box.x0 - wrapLeft
    else if (align === 'center') {
      leftover = wrapRight - wrapLeft - (prev.box.x1 - prev.box.x0)
    } else leftover = wrapRight - prev.box.x1
    const need = firstWordWidthPt(line) + HARD_BREAK_WORD_SLACK_EMS * fontSize
    if (
      leftover > HARD_BREAK_MIN_LEFTOVER_EMS * fontSize &&
      leftover >= HARD_BREAK_MIN_LEFTOVER_RATIO * (wrapRight - wrapLeft) &&
      leftover >= need
    ) {
      return { ...line, hardBreakBefore: true }
    }

    const openLeaded =
      Math.abs(prev.baseline - line.baseline) >= HARD_BREAK_ZONE_PITCH_RATIO * fontSize

    if (pinOpenLeaded && openLeaded && group.length <= PIN_STACK_MAX_LINES) {
      return { ...line, hardBreakBefore: true }
    }
    let zoneLeftover: number
    if (align === 'right') zoneLeftover = prev.box.x0 - groupLeft
    else if (align === 'center') {
      zoneLeftover = groupRight - groupLeft - (prev.box.x1 - prev.box.x0)
    } else zoneLeftover = groupRight - prev.box.x1
    if (
      openLeaded &&
      zoneLeftover > HARD_BREAK_MIN_LEFTOVER_EMS * fontSize &&
      zoneLeftover >= need
    ) {
      return { ...line, hardBreakBefore: true }
    }
    return line
  })
}

export interface BlockOptions {

  pinOpenLeadedBreaks?: boolean
}

const lineText = (line: Line): string => line.spans.map((s) => s.text).join('')
const LATIN_THEN_HYPHEN = /\p{Script=Latin}[-‐]$/u
const SOFT_HYPHEN_END = /­$/
const LOWER_LATIN = /^\p{Ll}$/u

function isTextHyphenation(prev: Line, next: Line): boolean {
  const prevText = lineText(prev).trimEnd()
  if (!LATIN_THEN_HYPHEN.test(prevText)) return false
  const first = [...lineText(next).trimStart()][0]
  return first !== undefined && LOWER_LATIN.test(first) && /\p{Script=Latin}/u.test(first)
}

function markTextHyphenation(lines: readonly Line[], wrapRight: number): Line[] {
  return lines.map((line, i) => {
    const next = lines[i + 1]
    if (line.endsWithHyphen || !next) return line
    if (SOFT_HYPHEN_END.test(lineText(line).trimEnd())) return { ...line, endsWithHyphen: true }
    if (!isTextHyphenation(line, next)) return line

    const leftover = wrapRight - line.box.x1
    const need = firstWordWidthPt(next) + HARD_BREAK_WORD_SLACK_EMS * lineFontSize(line)
    if (leftover >= need) return line
    return { ...line, endsWithHyphen: true }
  })
}

const VERSE_MIN_LINES = 3

const VERSE_MAX_NEAR_FULL_SHARE = 1 / 3

const VERSE_MIN_EVIDENCE_SHARE = 0.5

const VERSE_MAX_PITCH_EMS = 1.9

const VERSE_LEFT_TOL_EMS = 0.5

function verseChain(a: Line, b: Line): boolean {
  if (a.endsWithHyphen) return false
  const sizeA = lineFontSize(a)
  const sizeB = lineFontSize(b)
  if (Math.max(sizeA, sizeB) / Math.max(1, Math.min(sizeA, sizeB)) >= SIZE_BREAK_RATIO) {
    return false
  }
  const fontSize = Math.max(sizeA, sizeB)
  if (Math.abs(a.box.x0 - b.box.x0) > VERSE_LEFT_TOL_EMS * fontSize) return false
  const pitch = a.baseline - b.baseline
  if (pitch <= 0 || pitch > VERSE_MAX_PITCH_EMS * fontSize) return false
  const mixed = (l: Line): boolean =>
    l.spans.some((s) => isNoSpaceScript(s.script) || s.dir === 'rtl')
  return !mixed(a) && !mixed(b)
}

const VERSE_PUNCT_MIN_LINES = 4
const VERSE_PUNCT_MIN_SHARE = 0.8
const VERSE_PUNCT_MAX_NEAR_FULL_SHARE = 1 / 2
const VERSE_EOL_PUNCT = /[.,;:!?…—–"'"'»«)\]]\s*$/u

function isVerseRun(run: Line[]): boolean {
  if (run.length < VERSE_MIN_LINES) return false
  const fontSize = median(run.map(lineFontSize)) || 12
  const maxRight = maxOf(run.map((l) => l.box.x1))
  const nearFullShare = run.filter((l) => l.box.x1 >= maxRight - fontSize).length / run.length
  let evidence = 0
  for (let i = 0; i + 1 < run.length; i++) {
    const leftover = maxRight - run[i]!.box.x1
    const need = Math.max(
      HARD_BREAK_MIN_LEFTOVER_EMS * fontSize,
      firstWordWidthPt(run[i + 1]!) + HARD_BREAK_WORD_SLACK_EMS * fontSize,
    )
    if (leftover >= need) evidence++
  }
  if (
    nearFullShare <= VERSE_MAX_NEAR_FULL_SHARE &&
    evidence / (run.length - 1) >= VERSE_MIN_EVIDENCE_SHARE
  ) {
    return true
  }
  if (run.length < VERSE_PUNCT_MIN_LINES || nearFullShare > VERSE_PUNCT_MAX_NEAR_FULL_SHARE) {
    return false
  }
  const nonFinal = run.slice(0, -1)
  const punct = nonFinal.filter((l) => VERSE_EOL_PUNCT.test(lineText(l).trimEnd())).length
  return punct / nonFinal.length >= VERSE_PUNCT_MIN_SHARE
}

export function isVerseStack(lines: readonly Line[]): boolean {
  if (lines.length < VERSE_MIN_LINES) return false
  for (let i = 0; i + 1 < lines.length; i++) {
    if (!verseChain(lines[i]!, lines[i + 1]!)) return false
  }
  return isVerseRun([...lines])
}

function markVerseRuns(lines: readonly Line[]): Line[] {
  const out = [...lines]
  let start = 0
  while (start < out.length) {
    let end = start
    while (end + 1 < out.length && verseChain(out[end]!, out[end + 1]!)) end++
    const run = out.slice(start, end + 1)
    if (isVerseRun(run)) {
      for (let i = start + 1; i <= end; i++) {
        out[i] = { ...out[i]!, hardBreakBefore: true }
      }
    }
    start = end + 1
  }
  return out
}

export function groupIntoBlocks(
  rawLines: readonly Line[],
  body?: BodyContext,
  options: BlockOptions = {},
): TextBlock[] {
  if (rawLines.length === 0) return []
  const pinOpenLeaded = options.pinOpenLeadedBreaks ?? false
  const ctx = body ?? bodyContextOf(rawLines)

  const wrapRight = Math.min(ctx.bodyRight, maxOf(rawLines.map((l) => l.box.x1)))
  const wrapLeft = Math.max(ctx.bodyLeft, minOf(rawLines.map((l) => l.box.x0)))
  const lines = markVerseRuns(markTextHyphenation(rawLines, wrapRight))
  const wrap = { left: wrapLeft, right: wrapRight }

  const gaps: number[] = []
  for (let i = 1; i < lines.length; i++) {
    const gap = lines[i - 1]!.box.y0 - lines[i]!.box.y1
    if (gap > 0) gaps.push(gap)
  }
  const medianGap = median(gaps)
  const medianLineH = median(lines.map((l) => l.box.y1 - l.box.y0)) || 12

  const grouped: Line[][] = []
  let current: Line[] = [lines[0]!]
  for (let i = 1; i < lines.length; i++) {
    const prev = lines[i - 1]!
    const cur = lines[i]!
    if (isParagraphBreak(prev, cur, medianGap, medianLineH, ctx)) {
      grouped.push(current)
      current = []
    }
    current.push(cur)
  }
  grouped.push(current)

  const groups = grouped.flatMap((g) => splitRunOnItems(g, wrap))

  return groups.flatMap((group) => {
    const format = inferFormat(group, ctx)
    const dir = firstStrongDir(group)
    const marked =
      dir === 'ltr'
        ? markHardBreaks(group, format.align, wrapLeft, wrapRight, pinOpenLeaded)
        : group

    const pieces: Line[][] = []
    if (format.align === 'justify') {
      let piece: Line[] = []
      for (const line of marked) {
        if (line.hardBreakBefore && piece.length > 0) {
          pieces.push(piece)
          piece = []
        }
        piece.push(line.hardBreakBefore ? { ...line, hardBreakBefore: false } : line)
      }
      if (piece.length > 0) pieces.push(piece)
    } else {
      pieces.push(marked)
    }
    return pieces.map((piece) => ({
      kind: 'text' as const,
      lines: piece,
      box: rectUnionAll(piece.map((l) => l.box)),
      align: format.align,
      firstLineIndentPt: piece === pieces[0] ? format.firstLineIndentPt : 0,
      dir,
    }))
  })
}
