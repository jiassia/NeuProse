import type { Line, PdfChar, Span, TextBlock } from '../ir'
import { analyzeChars } from './chars'
import { firstStrongDir } from './rtl'
import type { LineUnit } from './units'
import { clusterUnitRows } from './units'

const TOC_LINE_RE = /^(.*?[^\s._\-–—])\s*([.·_\-–—]\s*){4,}\s*([0-9]{1,4}|[ivxlcdm]{1,6})\s*$/i

const LEVEL_INDENT_PT = 14
const MAX_TOC_LEVEL = 9

const PAGENUM_UNIT_RE = /^(?:[0-9]{1,4}|[ivxlcdm]{1,6})$/i

const TOC_RUN_MIN_ROWS = 3

const PAGENUM_ALIGN_TOL_EMS = 1.5

const TOC_ROW_GAP_MAX_RATIO = 2.5

const LEADER_RUN_MIN_DOTS = 4

export const LEADER_PAGE_MIN_LINES = 10

export const LEADER_PAGE_MIN_SHARE = 0.3

export function hasDotLeaderRun(chars: readonly PdfChar[]): boolean {
  let run = 0
  let armed = false
  let i = 0
  while (i < chars.length) {
    const c = chars[i]!
    if (
      c.text === '.' ||
      c.text === '·' ||
      c.text === '_' ||
      c.text === '-' ||
      c.text === '–' ||
      c.text === '—'
    ) {
      run++
      if (run >= LEADER_RUN_MIN_DOTS) armed = true
      i++
    } else if (c.text === ' ' || c.code === 0x20) {
      i++
    } else if (armed && c.text >= '0' && c.text <= '9') {

      let j = i
      while (j < chars.length && chars[j]!.text >= '0' && chars[j]!.text <= '9') j++
      const restBlank = chars.slice(j).every((d) => d.text === ' ' || d.code === 0x20)
      if (restBlank && j - i >= 1 && j - i <= 4) return true
      run = 0
      armed = false
      i = j
    } else if (armed && /[ivxlcdm]/i.test(c.text)) {

      let j = i
      while (j < chars.length && /[0-9a-zA-Z]/.test(chars[j]!.text)) j++
      const token = chars
        .slice(i, j)
        .map((d) => d.text)
        .join('')
      const restBlank = chars.slice(j).every((d) => d.text === ' ' || d.code === 0x20)
      if (restBlank && /^(?:[0-9]{1,4}|[ivxlcdm]{1,6})$/i.test(token)) return true
      run = 0
      armed = false
      i = j
    } else {
      run = 0
      armed = false
      i++
    }
  }
  return false
}

function spansBefore(spans: readonly Span[], end: number): Span[] {
  const out: Span[] = []
  let at = 0
  for (const span of spans) {
    const take = Math.min(span.text.length, Math.max(0, end - at))
    if (take > 0) {
      const text = span.text.slice(0, take).replace(/\s+$/u, '')
      if (text.length > 0) out.push({ ...span, text })
    }
    at += span.text.length
    if (at >= end) break
  }
  return out
}

function tocBlockOf(line: Line, src: TextBlock, level: number, pageNumber: string): TextBlock {
  const text = line.spans.map((s) => s.text).join('')
  const m = TOC_LINE_RE.exec(text)!
  const titleEnd = m[1]!.length
  const spans = spansBefore(line.spans, titleEnd)
  const titled: Line = { ...line, spans: spans.length > 0 ? spans : line.spans }
  return {
    kind: 'text',
    lines: [titled],
    box: line.box,
    align: 'left',
    firstLineIndentPt: 0,
    dir: firstStrongDir([titled]),
    tocEntry: { level, pageNumber },
  }
}

const romanRank = (s: string): number => {
  const one: Record<string, number> = { i: 1, v: 5, x: 10, l: 50, c: 100, d: 500, m: 1000 }
  let total = 0
  const t = s.toLowerCase()
  for (let i = 0; i < t.length; i++) {
    const cur = one[t[i]!] ?? 0
    const next = one[t[i + 1] ?? ''] ?? 0
    total += cur < next ? -cur : cur
  }
  return total
}

interface TocRowCand {
  units: LineUnit[]
  box: LineUnit['box']

  num: LineUnit
  roman: boolean
  value: number
}

export interface DetectedTocRows {
  blocks: TextBlock[]

  remainingUnits: LineUnit[]
}

export function detectTocRows(units: readonly LineUnit[]): DetectedTocRows {
  const rows = clusterUnitRows(units)
  const cands: Array<TocRowCand | null> = rows.map((row) => {
    if (row.units.length < 2) return null
    const num = row.units[row.units.length - 1]!
    const text = num.chars
      .map((c) => c.text)
      .join('')
      .trim()
    if (!PAGENUM_UNIT_RE.test(text)) return null
    const roman = /^[ivxlcdm]+$/i.test(text) && !/^\d+$/.test(text)
    return {
      units: row.units,
      box: row.box,
      num,
      roman,
      value: roman ? romanRank(text) : parseInt(text, 10),
    }
  })

  const blocks: TextBlock[] = []
  const consumed = new Set<LineUnit>()
  const acceptRun = (run: TocRowCand[]): void => {
    if (run.length < TOC_RUN_MIN_ROWS) return
    const em = run[0]!.num.fontSize || 12
    const rights = run.map((c) => c.num.box.x1)
    if (Math.max(...rights) - Math.min(...rights) > PAGENUM_ALIGN_TOL_EMS * em) return

    let sawArabic = false
    let prev = -1
    for (const c of run) {
      if (c.roman && sawArabic) return
      if (!c.roman && !sawArabic) {
        sawArabic = true
        prev = -1
      }
      if (c.value < prev) return
      prev = c.value
    }
    const minX0 = Math.min(...run.map((c) => c.box.x0))
    for (const c of run) {
      const titleChars = c.units.slice(0, -1).flatMap((u) => u.chars)
      const lines = analyzeChars(titleChars)
      if (lines.length === 0) continue
      const level = Math.min(
        MAX_TOC_LEVEL,
        1 + Math.max(0, Math.floor((c.box.x0 - minX0) / LEVEL_INDENT_PT)),
      )
      blocks.push({
        kind: 'text',
        lines,
        box: c.box,
        align: 'left',
        firstLineIndentPt: 0,
        dir: firstStrongDir(lines),
        tocEntry: {
          level,
          pageNumber: c.num.chars
            .map((ch) => ch.text)
            .join('')
            .trim(),
        },
      })
      for (const u of c.units) consumed.add(u)
    }
  }
  let run: TocRowCand[] = []
  const close = (): void => {
    acceptRun(run)
    run = []
  }
  for (let i = 0; i < rows.length; i++) {
    const cand = cands[i]
    if (!cand) {
      close()
      continue
    }
    const prev = run[run.length - 1]
    if (prev) {
      const gap = prev.box.y0 - cand.box.y1
      if (gap > TOC_ROW_GAP_MAX_RATIO * Math.max(prev.box.y1 - prev.box.y0, 1)) close()
    }
    run.push(cand)
  }
  close()
  return { blocks, remainingUnits: units.filter((u) => !consumed.has(u)) }
}

export function detectTocBlocks(blocks: TextBlock[]): TextBlock[] {
  const matches = new Map<Line, { title: string; pageNumber: string }>()
  for (const block of blocks) {
    if (block.list) continue
    for (const line of block.lines) {
      const m = TOC_LINE_RE.exec(line.spans.map((s) => s.text).join(''))
      if (m) matches.set(line, { title: m[1]!, pageNumber: m[3]! })
    }
  }
  if (matches.size === 0) return blocks

  const minX0 = Math.min(...[...matches.keys()].map((l) => l.box.x0))
  const levelOf = (line: Line): number =>
    Math.min(MAX_TOC_LEVEL, 1 + Math.max(0, Math.floor((line.box.x0 - minX0) / LEVEL_INDENT_PT)))

  const out: TextBlock[] = []
  for (const block of blocks) {
    if (!block.lines.some((l) => matches.has(l))) {
      out.push(block)
      continue
    }
    let plain: Line[] = []
    const flush = (): void => {
      if (plain.length > 0) {
        out.push({
          ...block,
          lines: plain,
          box: plain
            .map((l) => l.box)
            .reduce((a, b) => ({
              x0: Math.min(a.x0, b.x0),
              y0: Math.min(a.y0, b.y0),
              x1: Math.max(a.x1, b.x1),
              y1: Math.max(a.y1, b.y1),
            })),
        })
      }
      plain = []
    }
    for (const line of block.lines) {
      const m = matches.get(line)
      if (m) {
        flush()
        out.push(tocBlockOf(line, block, levelOf(line), m.pageNumber))
      } else {
        plain.push(line)
      }
    }
    flush()
  }
  return out
}
