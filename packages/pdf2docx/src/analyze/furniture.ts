import type { PdfChar } from '../ir'
import { groupIntoLines, isSpaceCode } from './lines'

const BAND_PT = 96

const REPEAT_MIN_PAGES = 3
const REPEAT_RATIO = 0.2

const PAGENO_MIN_PAGES = 2

const EDGE_TOL_PT = 6

const FURNITURE_MIN_FONT_PT = 2.5

export interface FurniturePage {
  index: number
  heightPt: number
  chars: readonly PdfChar[]
  skip?: boolean
}

const isVisible = (c: PdfChar): boolean => !isSpaceCode(c.code) && c.code > 0x1f

const normalize = (text: string): string => text.toLowerCase().replace(/\s+/g, ' ').trim()

const PAGENO_RE = /^[-—–‒―−‐·.()[\]/\s]*(?:[0-9０-９]+|[ivxlcdm]+)[-—–‒―−‐·.()[\]/\s]*$/i

const PAGENO_WORDS_RE = /^(?:page|of|pg|p|第|页|頁|共|ページ|стр|из)+$/i
const NON_LETTER_RE = /[^\p{L}]+/gu

const isPageNumberLine = (text: string): boolean => {
  const trimmed = text.trim()
  if (PAGENO_RE.test(trimmed)) return true
  const letters = trimmed.replace(/[0-9０-９]+/g, '').replace(NON_LETTER_RE, '')
  return letters.length > 0 && PAGENO_WORDS_RE.test(letters)
}

interface BandLine {
  page: number

  edgeDist: number
  chars: PdfChar[]
  norm: string
  pageNo: boolean
}

interface Slot {
  lines: BandLine[]
  pages: Set<number>
}

function slotsOf(lines: BandLine[]): Slot[] {
  const byText = new Map<string, BandLine[]>()
  for (const line of lines) {
    let list = byText.get(line.norm)
    if (!list) byText.set(line.norm, (list = []))
    list.push(line)
  }
  const slots: Slot[] = []
  for (const group of byText.values()) {
    const sorted = [...group].sort((a, b) => a.edgeDist - b.edgeDist)
    let current: BandLine[] = []
    for (const line of sorted) {

      const prev = current[current.length - 1]
      if (prev && line.edgeDist - prev.edgeDist > EDGE_TOL_PT) {
        slots.push({ lines: current, pages: new Set(current.map((l) => l.page)) })
        current = []
      }
      current.push(line)
    }
    if (current.length > 0) {
      slots.push({ lines: current, pages: new Set(current.map((l) => l.page)) })
    }
  }
  return slots
}

export const HF_PAGE_MARK = '\uE001'

const HF_MAX_TEXT_LEN = 120

const HF_MAX_PER_BAND = 2

export interface FurnitureHf {
  band: 'top' | 'bottom'

  text: string
  pageNo: boolean
  fontSizePt: number
  fontFamily: string
  bold: boolean
  italic: boolean

  color: string

  x0: number
  x1: number

  edgeDistPt: number

  coversFirstPage: boolean
}

export interface FurnitureResult {

  drop: Array<Set<PdfChar>>

  droppedLines: number

  hf: FurnitureHf[]
}

const lineText = (chars: readonly PdfChar[]): string =>
  chars
    .map((c) => c.text)
    .join('')
    .replace(/\s+/g, ' ')
    .trim()

function digitRuns(text: string): Array<{ value: number; index: number; length: number }> {
  const out: Array<{ value: number; index: number; length: number }> = []
  for (const m of text.matchAll(/[0-9０-９]+/g)) {
    const ascii = [...m[0]]
      .map((d) => String.fromCharCode(d.charCodeAt(0) - (d >= '０' ? 0xfee0 : 0)))
      .join('')
    out.push({ value: parseInt(ascii, 10), index: m.index!, length: m[0].length })
  }
  return out
}

const HAS_RTL_RE = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/

function hfShell(
  band: 'top' | 'bottom',
  line: BandLine,
  coversFirstPage: boolean,
): Omit<FurnitureHf, 'text' | 'pageNo'> | null {
  const visible = line.chars.filter(isVisible)
  const first = visible[0]
  if (!first) return null
  return {
    band,
    fontSizePt: first.fontSize,
    fontFamily: first.fontFamily,
    bold: first.fontWeight >= 600,
    italic: first.italic,
    color: first.color,
    x0: Math.min(...visible.map((c) => c.box.x0)),
    x1: Math.max(...visible.map((c) => c.box.x1)),
    edgeDistPt: line.edgeDist,
    coversFirstPage,
  }
}

function pageNoHf(band: 'top' | 'bottom', slot: Slot, firstTextPage: number): FurnitureHf | null {
  const samples = [...slot.lines].sort((a, b) => a.page - b.page)
  const probes = [
    samples[0]!,
    samples[Math.floor(samples.length / 2)]!,
    samples[samples.length - 1]!,
  ]
  const runsPer = probes.map((l) => ({
    l,
    text: lineText(l.chars),
    runs: digitRuns(lineText(l.chars)),
  }))
  const n = runsPer[0]!.runs.length
  if (n === 0 || runsPer.some((r) => r.runs.length !== n)) return null
  const tracking: number[] = []
  for (let i = 0; i < n; i++) {
    if (runsPer.every(({ l, runs }) => runs[i]!.value === l.page + 1)) tracking.push(i)
  }
  if (tracking.length === 0) return null
  const rep = runsPer[0]!
  if (rep.text.length > HF_MAX_TEXT_LEN || HAS_RTL_RE.test(rep.text)) return null
  let text = rep.text
  for (const i of tracking.reverse()) {
    const run = rep.runs[i]!
    text = text.slice(0, run.index) + HF_PAGE_MARK + text.slice(run.index + run.length)
  }
  const shell = hfShell(band, rep.l, slot.pages.has(firstTextPage))
  return shell ? { ...shell, text, pageNo: true } : null
}

function textHf(band: 'top' | 'bottom', slot: Slot, firstTextPage: number): FurnitureHf | null {
  const ordered = [...slot.lines].sort((a, b) => a.page - b.page)
  const rep = ordered[1] ?? ordered[0]!
  const text = lineText(rep.chars)
  if (!text || text.length > HF_MAX_TEXT_LEN || HAS_RTL_RE.test(text)) return null
  const shell = hfShell(band, rep, slot.pages.has(firstTextPage))
  return shell ? { ...shell, text, pageNo: false } : null
}

export function detectFurniture(
  pages: readonly FurniturePage[],
  { keepUnemitted = false }: { keepUnemitted?: boolean } = {},
): FurnitureResult {
  const drop: Array<Set<PdfChar>> = pages.map(() => new Set())
  const textPages = pages
    .map((page, at) => ({ page, at }))
    .filter(({ page }) => !page.skip && page.chars.length > 0)
  let droppedLines = 0
  const hf: FurnitureHf[] = []
  if (textPages.length < PAGENO_MIN_PAGES) return { drop, droppedLines, hf }

  const top: BandLine[] = []
  const bottom: BandLine[] = []
  for (const { page, at } of textPages) {
    for (const raw of groupIntoLines(page.chars)) {
      const text = raw.chars
        .filter(isVisible)
        .map((c) => c.text)
        .join('')
      const norm = normalize(text)
      if (!norm) continue
      const visible = raw.chars.filter(isVisible)
      if (Math.max(...visible.map((c) => c.fontSize)) < FURNITURE_MIN_FONT_PT) continue
      const line = { page: at, chars: raw.chars, norm, pageNo: isPageNumberLine(text) }
      const fromTop = page.heightPt - raw.baseline
      if (fromTop <= BAND_PT) top.push({ ...line, edgeDist: fromTop })
      else if (raw.baseline <= BAND_PT) bottom.push({ ...line, edgeDist: raw.baseline })
    }
  }

  const repeatMin = Math.max(REPEAT_MIN_PAGES, Math.ceil(REPEAT_RATIO * textPages.length))
  const firstTextPage = textPages[0]!.at
  for (const [bandName, band] of [
    ['top', top],
    ['bottom', bottom],
  ] as const) {
    let emitted = 0

    const numbered = band.filter((l) => l.pageNo)
    for (const slot of slotsOf(numbered.map((l) => ({ ...l, norm: '#pageno' })))) {
      if (slot.pages.size < PAGENO_MIN_PAGES) continue

      const entry =
        slot.pages.size >= repeatMin && emitted < HF_MAX_PER_BAND
          ? pageNoHf(bandName, slot, firstTextPage)
          : null
      if (entry) {
        hf.push(entry)
        emitted++
      }

      if (!entry && keepUnemitted) continue
      for (const line of slot.lines) {
        for (const c of line.chars) drop[line.page]!.add(c)
        droppedLines++
      }
    }
    const consumed = new Set<BandLine>()
    for (const slot of slotsOf(band.filter((l) => !l.pageNo))) {
      if (slot.pages.size < repeatMin) continue
      for (const l of slot.lines) consumed.add(l)
      const entry = emitted < HF_MAX_PER_BAND ? textHf(bandName, slot, firstTextPage) : null
      const ordered = [...slot.lines].sort((a, b) => a.page - b.page)
      if (entry) {

        hf.push(entry)
        emitted++
        for (const line of ordered) {
          for (const c of line.chars) drop[line.page]!.add(c)
          droppedLines++
        }
      } else if (!keepUnemitted) {

        for (const line of ordered.slice(1)) {
          for (const c of line.chars) drop[line.page]!.add(c)
          droppedLines++
        }
      }
    }

    const masked = band
      .filter((l) => !l.pageNo && !consumed.has(l) && /[0-9０-９]/.test(l.norm))
      .map((l) => ({ ...l, norm: l.norm.replace(/[0-9０-９]+/g, '#') }))
    for (const slot of slotsOf(masked)) {
      if (slot.pages.size < repeatMin || emitted >= HF_MAX_PER_BAND) continue
      const entry = pageNoHf(bandName, slot, firstTextPage)
      if (!entry) continue
      hf.push(entry)
      emitted++
      for (const line of slot.lines) {
        for (const c of line.chars) drop[line.page]!.add(c)
        droppedLines++
      }
    }
  }
  return { drop, droppedLines, hf }
}
