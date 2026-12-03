import type { Interval, Rect } from '../geometry'
import {
  complementIntervals,
  intersectIntervals,
  maxOf,
  median,
  mergeIntervals,
  minOf,
  rectUnion,
  rectUnionAll,
} from '../geometry'
import type { Dir, ImageBlock, TableBlock, TextBlock } from '../ir'
import { isRtlScript } from '../script'
import type { LineUnit } from './units'

const GUTTER_MIN_PT = 9

const GUTTER_MIN_PT_LANDSCAPE = 24

const GUTTER_MIN_EMS = 0.6

const HF_BAND_RATIO = 0.08

const HF_BAND_RATIO_LANDSCAPE = 0.12

const HF_GAP_LINE_HEIGHTS = 1.5

const MIN_COLUMN_ELEMENTS = 3

const STANDALONE_GUTTER_FACTOR = 3
const STANDALONE_MIN_ELEMENTS = 2

const MIN_COLUMN_WIDTH_PT = 24

const COLUMN_BAND_COVER_MIN = 0.35

export interface SectionElement {
  box: Rect
  unit?: LineUnit
  block?: TableBlock | ImageBlock | TextBlock
}

export interface LayoutColumn {
  box: Rect
  elements: SectionElement[]
}

export interface LayoutSection {
  box: Rect

  columns: LayoutColumn[]

  gutters: Interval[]

  dir: Dir
}

interface Slab {
  top: number
  bottom: number
  cover: Interval[]
  gaps: Interval[]
}

function internalGaps(gaps: readonly Interval[], cover: readonly Interval[]): Interval[] {
  return gaps.filter(
    (g) => cover.some((c) => c.hi <= g.lo + 0.01) && cover.some((c) => c.lo >= g.hi - 0.01),
  )
}

function slabsOf(elements: readonly SectionElement[], bodyLeft: number, bodyRight: number): Slab[] {
  const ys = [...new Set(elements.flatMap((e) => [e.box.y0, e.box.y1]))].sort((a, b) => b - a)
  const slabs: Slab[] = []
  for (let i = 1; i < ys.length; i++) {
    const top = ys[i - 1]!
    const bottom = ys[i]!
    const active = elements.filter((e) => e.box.y1 > bottom && e.box.y0 < top)
    if (active.length === 0) continue
    const cover = mergeIntervals(active.map((e) => ({ lo: e.box.x0, hi: e.box.x1 })))
    slabs.push({ top, bottom, cover, gaps: complementIntervals(cover, bodyLeft, bodyRight) })
  }
  return slabs
}

interface OpenSection {
  slabs: Slab[]
  gaps: Interval[]
  cover: Interval[]
}

const FRESH_STRUCTURE_MIN_RUN_LINES = 2.5

function sweepSections(
  slabs: Slab[],
  gutterMin: number,
  minRunHeightPt: number,
): Array<{ top: number; bottom: number }> {
  const ranges: Array<{ top: number; bottom: number }> = []
  let open: OpenSection | null = null

  const close = (o: OpenSection): void => {
    ranges.push({ top: o.slabs[0]!.top, bottom: o.slabs[o.slabs.length - 1]!.bottom })
  }

  for (const slab of slabs) {
    if (!open) {
      open = { slabs: [slab], gaps: slab.gaps, cover: slab.cover }
      continue
    }
    const tryGaps = intersectIntervals(open.gaps, slab.gaps).filter((g) => g.hi - g.lo >= gutterMin)
    const combinedCover = mergeIntervals([...open.cover, ...slab.cover])
    const internalTry = internalGaps(tryGaps, combinedCover)
    const openInternal = internalGaps(
      open.gaps.filter((g) => g.hi - g.lo >= gutterMin),
      open.cover,
    )
    const slabInternal = internalGaps(
      slab.gaps.filter((g) => g.hi - g.lo >= gutterMin),
      slab.cover,
    )

    const runHeightPt = open.slabs[0]!.top - open.slabs[open.slabs.length - 1]!.bottom
    const freshStructure =
      internalTry.length > 0 &&
      internalGaps(internalTry, open.cover).length === 0 &&
      runHeightPt >= minRunHeightPt

    const killedGutter = openInternal.some(
      (g) => !internalTry.some((t) => t.lo < g.hi && t.hi > g.lo),
    )

    if (
      !freshStructure &&
      !killedGutter &&
      (internalTry.length > 0 || (openInternal.length === 0 && slabInternal.length === 0))
    ) {
      open.slabs.push(slab)
      open.gaps = intersectIntervals(open.gaps, slab.gaps)
      open.cover = combinedCover
    } else {
      close(open)
      open = { slabs: [slab], gaps: slab.gaps, cover: slab.cover }
    }
  }
  if (open) close(open)
  return ranges
}

function sectionDir(elements: readonly SectionElement[]): Dir {
  let rtl = 0
  let ltr = 0
  for (const el of elements) {
    for (const c of el.unit?.chars ?? []) {
      if (isRtlScript(c.script)) rtl++
      else if (c.script !== 'common') ltr++
    }
  }
  return rtl > ltr ? 'rtl' : 'ltr'
}

function splitByGutters(
  elements: readonly SectionElement[],
  box: Rect,
  gutters: readonly Interval[],
): LayoutColumn[] {
  const bounds = [box.x0, ...gutters.map((g) => (g.lo + g.hi) / 2), box.x1]
  const columns: LayoutColumn[] = []
  for (let i = 1; i < bounds.length; i++) {
    columns.push({
      box: { x0: bounds[i - 1]!, x1: bounds[i]!, y0: box.y0, y1: box.y1 },
      elements: [],
    })
  }
  for (const el of elements) {
    const cx = (el.box.x0 + el.box.x1) / 2
    let col = columns.findIndex((c) => cx >= c.box.x0 && cx <= c.box.x1)
    if (col < 0) col = cx < box.x0 ? 0 : columns.length - 1
    columns[col]!.elements.push(el)
  }
  return columns
}

const contentWidthOf = (col: LayoutColumn): number =>
  col.elements.length === 0
    ? 0
    : maxOf(col.elements.map((e) => e.box.x1)) - minOf(col.elements.map((e) => e.box.x0))

function buildSection(elements: SectionElement[], gutterMin: number): LayoutSection {
  const box = rectUnionAll(elements.map((e) => e.box))
  const dir = sectionDir(elements)
  const single = (): LayoutSection => ({
    box,
    columns: [{ box, elements: [...elements].sort(byReadingOrder) }],
    gutters: [],
    dir,
  })

  const cover = mergeIntervals(elements.map((e) => ({ lo: e.box.x0, hi: e.box.x1 })))

  let gaps: Interval[] | null = null
  for (const slab of slabsOf(elements, box.x0, box.x1)) {
    gaps = gaps === null ? slab.gaps : intersectIntervals(gaps, slab.gaps)
  }
  let gutters = internalGaps(
    (gaps ?? []).filter((g) => g.hi - g.lo >= gutterMin),
    cover,
  )

  while (gutters.length > 0) {
    const columns = splitByGutters(elements, box, gutters)
    const heightOf = (c: LayoutColumn): number =>
      c.elements.length === 0
        ? 0
        : maxOf(c.elements.map((e) => e.box.y1)) - minOf(c.elements.map((e) => e.box.y0))
    const tallest = Math.max(...columns.map(heightOf))
    const isStrong = (c: LayoutColumn): boolean =>
      (c.elements.length >= MIN_COLUMN_ELEMENTS ||

        c.elements.some((e) => e.block?.kind === 'table')) &&
      contentWidthOf(c) >= MIN_COLUMN_WIDTH_PT &&
      heightOf(c) >= COLUMN_BAND_COVER_MIN * tallest

    const anchored = columns.some(isStrong)
    const weak = columns.findIndex((c, i) => {
      if (isStrong(c)) return false

      const flanks = [gutters[i - 1], gutters[i]].filter((g) => g !== undefined)
      const standalone =
        anchored &&
        c.elements.length >= STANDALONE_MIN_ELEMENTS &&
        contentWidthOf(c) >= MIN_COLUMN_WIDTH_PT &&
        flanks.every((g) => g.hi - g.lo >= STANDALONE_GUTTER_FACTOR * gutterMin)
      return !standalone
    })
    if (weak < 0) {
      for (const col of columns) {
        col.elements.sort(byReadingOrder)

        const extent = rectUnionAll(col.elements.map((e) => e.box))
        col.box = { ...col.box, x0: extent.x0, x1: extent.x1 }
      }
      return { box, columns, gutters, dir }
    }
    const left = weak > 0 ? gutters[weak - 1]! : undefined
    const right = weak < gutters.length ? gutters[weak] : undefined
    const dropAt =
      left === undefined
        ? weak
        : right === undefined || right.hi - right.lo >= left.hi - left.lo
          ? weak - 1
          : weak
    gutters = gutters.filter((_, i) => i !== dropAt)
  }
  return single()
}

function byReadingOrder(a: SectionElement, b: SectionElement): number {
  return b.box.y1 - a.box.y1 || a.box.x0 - b.box.x0
}

function peelHeaderFooter(
  elements: SectionElement[],
  pageHeightPt: number,
  bandRatio: number,
): { header: SectionElement[]; body: SectionElement[]; footer: SectionElement[] } {
  const lineH = median(elements.map((e) => e.box.y1 - e.box.y0)) || 12
  const minGap = HF_GAP_LINE_HEIGHTS * lineH
  const topBand = pageHeightPt * (1 - bandRatio)
  const bottomBand = pageHeightPt * bandRatio

  const header = elements.filter((e) => e.box.y0 >= topBand)
  const footer = elements.filter((e) => e.box.y1 <= bottomBand)
  const body = elements.filter((e) => !header.includes(e) && !footer.includes(e))

  const headerOk =
    header.length > 0 &&
    body.length > 0 &&
    minOf(header.map((e) => e.box.y0)) - maxOf(body.map((e) => e.box.y1)) >= minGap
  const footerOk =
    footer.length > 0 &&
    body.length > 0 &&
    minOf(body.map((e) => e.box.y0)) - maxOf(footer.map((e) => e.box.y1)) >= minGap

  return {
    header: headerOk ? header : [],
    body:
      headerOk && footerOk
        ? body
        : headerOk
          ? [...body, ...footer]
          : footerOk
            ? [...header, ...body]
            : elements,
    footer: footerOk ? footer : [],
  }
}

export function mergeTwinSections(sections: LayoutSection[]): LayoutSection[] {
  const out: LayoutSection[] = []
  for (const s of sections) {
    const prev = out[out.length - 1]
    const twins =
      prev !== undefined &&
      prev.columns.length >= 2 &&
      prev.dir === s.dir &&
      prev.columns.length === s.columns.length &&
      prev.gutters.length === s.gutters.length &&
      prev.gutters.every((g, i) => {
        const h = s.gutters[i]!
        return g.lo < h.hi && h.lo < g.hi
      })
    if (!twins) {
      out.push({ ...s, columns: s.columns.map((c) => ({ ...c, elements: [...c.elements] })) })
      continue
    }
    prev!.box = rectUnion(prev!.box, s.box)
    prev!.gutters = prev!.gutters.map((g, i) => ({
      lo: Math.max(g.lo, s.gutters[i]!.lo),
      hi: Math.min(g.hi, s.gutters[i]!.hi),
    }))
    for (const [i, col] of s.columns.entries()) {
      const pc = prev!.columns[i]!
      pc.box = rectUnion(pc.box, col.box)
      pc.elements.push(...col.elements)
    }
  }
  return out
}

export function detectSections(
  elements: readonly SectionElement[],
  pageHeightPt: number,
  pageWidthPt?: number,
): LayoutSection[] {
  if (elements.length === 0) return []
  const landscape = pageWidthPt !== undefined && pageWidthPt > pageHeightPt
  const { header, body, footer } = peelHeaderFooter(
    [...elements],
    pageHeightPt,
    landscape ? HF_BAND_RATIO_LANDSCAPE : HF_BAND_RATIO,
  )

  const sections: LayoutSection[] = []
  if (header.length > 0) sections.push(buildSectionSingle(header))

  if (body.length > 0) {
    const bodyBox = rectUnionAll(body.map((e) => e.box))
    const fontSize = median(body.filter((e) => e.unit).map((e) => e.unit!.fontSize)) || 12
    const gutterMin = Math.max(
      landscape ? GUTTER_MIN_PT_LANDSCAPE : GUTTER_MIN_PT,
      GUTTER_MIN_EMS * fontSize,
    )
    const lineH = median(body.map((e) => e.box.y1 - e.box.y0)) || 12
    const slabs = slabsOf(body, bodyBox.x0, bodyBox.x1)
    for (const range of sweepSections(slabs, gutterMin, FRESH_STRUCTURE_MIN_RUN_LINES * lineH)) {
      const inRange = body.filter((e) => {
        const cy = (e.box.y0 + e.box.y1) / 2
        return cy <= range.top + 0.01 && cy >= range.bottom - 0.01
      })
      if (inRange.length > 0) sections.push(buildSection(inRange, gutterMin))
    }

    const placed = new Set(sections.flatMap((s) => s.columns.flatMap((c) => c.elements)))
    const stray = body.filter((e) => !placed.has(e))
    if (stray.length > 0) sections.push(buildSectionSingle(stray))
  }

  if (footer.length > 0) sections.push(buildSectionSingle(footer))
  sections.sort((a, b) => b.box.y1 - a.box.y1)
  return sections
}

function buildSectionSingle(elements: SectionElement[]): LayoutSection {
  const box = rectUnionAll(elements.map((e) => e.box))
  return {
    box,
    columns: [{ box, elements: [...elements].sort(byReadingOrder) }],
    gutters: [],
    dir: sectionDir(elements),
  }
}
