import { textHasEastAsian } from '@neuprose/docx-engine'
import {
  asciiOnlyCjkFace,
  autospaceLatinFirst,
  autospacePadBetween,
  autospacePadClass,
  autospacePadScale,
  autospaceSeams,
  balancedSpaceOffsets,
  codePointLengthAt,
  hasBalancedSpaceContext,
  justifySymbolRanges,
  krNoBreakOffsets,
  latinAutospaceGapEm,
  SIMSUN_GAP_CHAR_RE,
  simsunGapLineFactor,
  textHasHangul,
  type AutospaceMode,
} from '../line-metrics'

export interface InlineRunAttrs {
  font?: string | null
  fontAscii?: string | null
  eastAsiaFont?: string | null
  eaSlotEmpty?: boolean | null
  rawRPr?: string | null
}

export interface InlineRun {

  text: string

  offset: number

  size: number
  attrs: InlineRunAttrs | null
}

export interface InlineParagraph {
  runs: InlineRun[]

  autospace: AutospaceMode | null

  inheritedAscii: string | null

  inheritedEa: string | null

  wordWrap: boolean

  balancedSpaces: boolean

  justified: boolean

  simsunGapLineHeight: string | null
}

export interface Segment {
  from: number
  to: number
  cls?: string
  style?: string
}

export interface InlineSegments {
  segments: Segment[]

  joiners: number[]
}

const textOf = (run: InlineRun | undefined) => run?.text ?? ''

function autospacePads(p: InlineParagraph, mode: AutospaceMode): Segment[] {
  const out: Segment[] = []
  const cls = autospacePadClass(mode)
  const faceOf = (run: InlineRun): string | null =>
    (run.attrs?.fontAscii ?? run.attrs?.font) || p.inheritedAscii
  const push = (from: number, to: number, latinFirst: boolean, face: string | null) => {
    const scale = latinFirst ? autospacePadScale(latinAutospaceGapEm(face), mode) : 1
    out.push(
      scale === 1
        ? { from, to, cls }
        : {
            from,
            to,
            cls: `${cls} doc-autospace-pad-le`,
            style: `--doc-autospace-pad-le:${scale}`,
          },
    )
  }
  let prevText = ''
  let prevFace: string | null = null
  for (const run of p.runs) {
    if (!run.text) {
      prevText = ''
      continue
    }
    const face = faceOf(run)
    if (autospacePadBetween(prevText, run.text, mode)) {
      push(
        run.offset,
        run.offset + codePointLengthAt(run.text, 0),
        autospaceLatinFirst(prevText),
        prevFace,
      )
    }
    for (const seam of autospaceSeams(run.text, mode)) {
      push(
        run.offset + seam.at,
        run.offset + seam.at + codePointLengthAt(run.text, seam.at),
        seam.latinFirst,
        face,
      )
    }
    prevText = run.text
    prevFace = face
  }
  return out
}

function balancedSpaces(p: InlineParagraph): Segment[] {
  const out: Segment[] = []
  p.runs.forEach((run, k) => {
    if (!run.text) return
    for (const i of balancedSpaceOffsets(run.text, textOf(p.runs[k - 1]), textOf(p.runs[k + 1]))) {
      out.push({ from: run.offset + i, to: run.offset + i + 1, cls: 'doc-balanced-space' })
    }
  })
  return out
}

function krNoBreakJoiners(p: InlineParagraph): number[] {
  const out: number[] = []
  let prevText = ''
  for (const run of p.runs) {
    if (run.text) {
      for (const i of krNoBreakOffsets(run.text, prevText)) out.push(run.offset + i)
      prevText = run.text
    } else prevText = ''
  }
  return out
}

function simsunGapLifts(p: InlineParagraph, lineHeight: string): Segment[] {
  const out: Segment[] = []
  for (const run of p.runs) {
    if (!run.text || !SIMSUN_GAP_CHAR_RE.test(run.text)) continue
    const a = run.attrs
    const own = a?.font ?? a?.fontAscii
    const family =
      a?.eaSlotEmpty === true || (a && asciiOnlyCjkFace(a)) ? null : own || p.inheritedEa
    if (!family || simsunGapLineFactor(family) === null) continue
    for (let i = 0; i < run.text.length; i++) {
      if (SIMSUN_GAP_CHAR_RE.test(run.text[i]))
        out.push({
          from: run.offset + i,
          to: run.offset + i + 1,
          style: `line-height:${lineHeight}`,
        })
    }
  }
  return out
}

function justifySymbols(p: InlineParagraph): Segment[] {
  const out: Segment[] = []
  for (const run of p.runs) {
    if (!run.text) continue
    for (const r of justifySymbolRanges(run.text))
      out.push({ from: run.offset + r.from, to: run.offset + r.to, cls: 'doc-justify-symbol' })
  }
  return out
}

const EA_HINT_RE = /<w:rFonts\b[^>]*\bw:hint="eastAsia"/
const EA_QUOTES_RE = /[‘’“”]+/g

export function eaHintQuoteRanges(
  rawRPr: string | null | undefined,
  text: string,
): Array<{ from: number; to: number }> {
  if (!rawRPr || !text || !/[‘’“”]/.test(text)) return []
  if (!EA_HINT_RE.test(rawRPr.replace(/<w:rPrChange[\s\S]*?<\/w:rPrChange>/, ''))) return []
  const ranges: Array<{ from: number; to: number }> = []
  for (const m of text.matchAll(EA_QUOTES_RE))
    ranges.push({ from: m.index, to: m.index + m[0].length })
  return ranges
}

function eaHintQuotes(p: InlineParagraph): Segment[] {
  const out: Segment[] = []
  for (const run of p.runs) {
    for (const r of eaHintQuoteRanges(run.attrs?.rawRPr, run.text))
      out.push({ from: run.offset + r.from, to: run.offset + r.to, cls: 'doc-ea-quotes' })
  }
  return out
}

export function inlineSegments(p: InlineParagraph): InlineSegments {
  const text = p.runs.map((r) => r.text).join('')
  const segments: Segment[] = []
  if (p.autospace) segments.push(...autospacePads(p, p.autospace))
  if (p.balancedSpaces && hasBalancedSpaceContext(text)) segments.push(...balancedSpaces(p))
  if (p.simsunGapLineHeight) segments.push(...simsunGapLifts(p, p.simsunGapLineHeight))
  if (p.justified && !textHasEastAsian(text)) segments.push(...justifySymbols(p))
  segments.push(...eaHintQuotes(p))
  const joiners = p.wordWrap && textHasHangul(text) ? krNoBreakJoiners(p) : []
  return { segments, joiners }
}

export function segmentsOfRun(all: InlineSegments, run: InlineRun): InlineSegments {
  const end = run.offset + run.size
  return {
    segments: all.segments
      .filter((s) => s.from >= run.offset && s.to <= end)
      .map((s) => ({ ...s, from: s.from - run.offset, to: s.to - run.offset })),

    joiners: all.joiners.filter((at) => at >= run.offset && at < end).map((at) => at - run.offset),
  }
}

export interface RunLike {
  text: string
  image?: unknown
  font?: string | null
  fontAscii?: string | null
  eastAsiaFont?: string | null
  eaSlotEmpty?: boolean | null
  rawRPr?: string | null
}

export function inlineRunsOf(runs: readonly RunLike[]): { runs: InlineRun[]; byRun: InlineRun[] } {
  const out: InlineRun[] = []
  const byRun: InlineRun[] = []
  let offset = 0
  for (const r of runs) {
    const attrs =
      r.font || r.fontAscii || r.eastAsiaFont || r.rawRPr
        ? {
            font: r.font,
            fontAscii: r.fontAscii,
            eastAsiaFont: r.eastAsiaFont,
            eaSlotEmpty: r.eaSlotEmpty,
            rawRPr: r.rawRPr,
          }
        : null
    const run: InlineRun = { text: r.text, offset, size: r.text.length, attrs }
    byRun.push(run)
    if (r.text !== '') out.push(run)
    offset += r.text.length
    if (r.image) {
      out.push({ text: '', offset, size: 1, attrs: null })
      offset += 1
    }
  }
  return { runs: out, byRun }
}
