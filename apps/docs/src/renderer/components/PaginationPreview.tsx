import { useEffect, useMemo, useState } from 'react'
import type {
  CommentInfo,
  HeaderFooter,
  HfImage,
  HfPartInfo,
  SectionInfo,
  SectionSettings,
} from '@neuprose/docx-engine'
import { decodeEntities } from '@neuprose/docx-engine'
import {
  appendEndnotesBlock,
  appendFloatSpillBlock,
  pageTextEnds,
  assignSections,
  effectiveBottomPx,
  effectiveHfRefs,
  effectiveTopPx,
  formatPageNumber,
  liveSections,
  measureBlocks,
  noteAreaPlacement,
  type HfSet,
  hfPartWidthPx,
  hfVariantOf,
  type HfVariant,
  type PageHf,
  pageHfStrips,
  singleVariantGeomOf,
  pinnedFloatPage,
  anchorBoxLift,
  pageRelHang,
  anchorShiftPx,
  sectionBidi,
  sectionColGeom,
  sectionFirstPages,
  sectionGeoms,
  sectionPageCounts,
  outerTableRows,
  sectionVertical,
  verticalBlockShift,
  sectionPageBox,
  rowSplitCss,
  sliceWithLineSplit,
  seamWindow,
  seamDecision,
  buildPageCuts,
  hoistWindow,
  pageCutDiffs,
  type PageCut,
  tableRowTops,
  ROW_SEAM_TOL_PX,
  type BlockBox,
  type BlockMetaOf,
  type FloatBox,
  type PageNoteItem,
  type PageSlice,
  type SectionGeom,
  type SectionHfHeights,
  type SliceOutputs,
  type RowSplitPatch,
} from '../pagination'
import type { PlanOf } from '../pagination-plan'
import type { PageLayout } from '../editor/goto'
import { hfVariantHeightsPx, sectionHfHeights } from '../hf-heights'
import { pageMargins } from '../page-margins'
import { cssFontFamily, FOOTNOTE_SEPARATOR_H } from '../line-metrics'
import { syncPreviewLineNumbers } from '../editor/line-numbers'
import type { EditorView } from '@tiptap/pm/view'
import {
  anchorPointFor,
  revGroupsOf,
  revWhen,
  visiblePointNear,
  type AnchorBlock,
  type AnchorPoint,
} from '../editor/margin-annotations'
import { pageBorderArtStripStyle, pageBorderStyleOf } from '../editor/pagination-gaps'
import { textColorValue } from '../editor/text-color'
import { textOutlineCssValue } from '../editor/text-outline'
import { noteMarkText } from '../note-format'
import { noteRowBox, noteRunClass } from '../editor/note-dom'
import { useI18n } from '../i18n/locale'
import {
  hfFloatPagePos,
  hfImageHangsOnPara,
  hfFloatTransform,
  hfStripGeom,
  hfWashoutFilter,
  wordArtSvgMarkup,
} from '../editor/hf-dom'
import { HeaderFooterArea } from './HeaderFooterArea'
import { createPdfjsVisualRenderer } from '../ai/visual'

const twipsToPx = (twips: number) => (twips / 1440) * 96

const MARKUP_EXTRA_W = 272
const MARKUP_BAND_GUTTER = 8
const BUBBLE_ENTRY = 40
const BUBBLE_RIGHT_PAD = 24
const BUBBLE_STACK_GAP = 8
const BUBBLE_FONT_PX = 12
const BUBBLE_LINE_H = 16
const BUBBLE_PAD_H = 12

const REV_FONT_PX = 11
const REV_LINE_H = 14
const REV_PAD_H = 6
const REV_STACK_GAP = 3
const REV_TEXT_MAX = 300

export type CommentSpot = { id: string; no: number; top: number; endX: number; endY: number }

export type RevSpot = {
  key: string
  kind: 'del' | 'fmt'
  text: string
  author: string
  date: string | null
  top: number
  endX: number
  endY: number
}

type MarkerSpot = { docxIndex: number; off: number; inTbl: boolean }

function scanCommentMarkers(
  blocks: AnchorBlock[] | undefined,
): Map<string, { start?: MarkerSpot; end?: MarkerSpot; ref?: MarkerSpot }> {
  const map = new Map<string, { start?: MarkerSpot; end?: MarkerSpot; ref?: MarkerSpot }>()
  if (!blocks) return map
  const re = /<w:tbl[\s>]|<\/w:tbl>|<w:comment(RangeStart|RangeEnd|Reference)\b[^>]*w:id="([^"]+)"/g
  for (const b of blocks) {
    if (b.docxIndex == null || !b.originalXml) continue
    re.lastIndex = 0
    let depth = 0
    let m: RegExpExecArray | null
    while ((m = re.exec(b.originalXml)) !== null) {
      if (m[0].startsWith('</w:tbl')) depth = Math.max(0, depth - 1)
      else if (m[0].startsWith('<w:tbl')) depth += 1
      else {
        const id = m[2]
        const kind = m[1] === 'RangeStart' ? 'start' : m[1] === 'RangeEnd' ? 'end' : 'ref'
        const entry = map.get(id) ?? {}
        if (!entry[kind]) {
          entry[kind] = { docxIndex: b.docxIndex, off: m.index, inTbl: depth > 0 }
          map.set(id, entry)
        }
      }
    }
  }
  return map
}

export function measureCommentSpots(
  pm: HTMLElement,
  comments: CommentInfo[],
  blocks: AnchorBlock[] | undefined,
  origin: number,
  factor: number,
  pmContentLeft: number,
): CommentSpot[] {

  const firstSpanOf = new Map<string, HTMLElement>()
  const lastSpanOf = new Map<string, HTMLElement>()
  for (const span of pm.querySelectorAll<HTMLElement>('.doc-comment')) {
    for (const id of (span.dataset.commentIds ?? '').split(' ')) {
      if (!id) continue
      if (!firstSpanOf.has(id)) firstSpanOf.set(id, span)
      lastSpanOf.set(id, span)
    }
  }
  const markers = scanCommentMarkers(blocks)
  const blockElOf = (spot: MarkerSpot | undefined): HTMLElement | null =>
    spot ? pm.querySelector<HTMLElement>(`[data-idx="${String(spot.docxIndex)}"]`) : null
  type Measured = CommentSpot & {
    spanEl: HTMLElement | null
    orderEl: HTMLElement

    pos: number
    balloon: boolean
  }
  const measured: Measured[] = []
  for (const c of comments) {
    if (c.parentId || c.done) continue
    const mk = markers.get(c.id)
    const startSpot = mk?.start ?? mk?.ref
    const endSpot = mk?.end ?? mk?.ref
    const spanEl = firstSpanOf.get(c.id) ?? null
    let el = spanEl
    let endEl = lastSpanOf.get(c.id) ?? el
    let balloon = true
    if (!el) {
      const startEl = blockElOf(startSpot)
      if (!startEl) continue
      el = startEl
      endEl = blockElOf(endSpot) ?? startEl

      balloon = !(startSpot?.inTbl || endSpot?.inTbl)
    }
    const rects = [...el.getClientRects()].filter((r) => r.height > 0)
    if (rects.length === 0) continue
    const endRects = [...(endEl?.getClientRects() ?? [])].filter((r) => r.height > 0)
    const first = rects[0]
    const last = endRects[endRects.length - 1] ?? rects[rects.length - 1]

    const orderEl =
      blockElOf(startSpot) ?? spanEl?.closest<HTMLElement>('[data-idx]') ?? (el as HTMLElement)
    measured.push({
      id: c.id,
      no: 0,
      top: (first.top - origin) / factor,
      endX: (last.right - pmContentLeft) / factor,
      endY: (last.bottom - origin) / factor - 1,
      spanEl,
      orderEl,
      pos: startSpot?.off ?? Number.POSITIVE_INFINITY,
      balloon,
    })
  }
  const domBefore = (a: HTMLElement, b: HTMLElement) =>
    (a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0

  for (const m of measured) {
    if (Number.isFinite(m.pos) || !m.spanEl) continue
    let prev = Number.NEGATIVE_INFINITY
    let next = Number.POSITIVE_INFINITY
    let pin = Number.POSITIVE_INFINITY

    for (const o of measured) {
      if (o === m || o.orderEl !== m.orderEl || !Number.isFinite(o.pos) || !o.spanEl) continue
      if (o.spanEl === m.spanEl) pin = Math.min(pin, o.pos)
      else if (domBefore(o.spanEl, m.spanEl)) prev = Math.max(prev, o.pos)
      else next = Math.min(next, o.pos)
    }
    if (Number.isFinite(pin)) {

      m.pos = pin + 0.5
      continue
    }

    for (const o of measured) {
      if (o === m || o.orderEl !== m.orderEl || !Number.isFinite(o.pos) || o.spanEl) continue
      if (o.pos < next) prev = Math.max(prev, o.pos)
    }
    if (Number.isFinite(prev) && Number.isFinite(next)) m.pos = (prev + next) / 2
    else if (Number.isFinite(prev)) m.pos = prev + 0.5
    else if (Number.isFinite(next)) m.pos = next - 0.5
  }
  measured.sort((a, b) => {
    if (a.orderEl !== b.orderEl) return domBefore(a.orderEl, b.orderEl) ? -1 : 1
    if (a.pos !== b.pos) return a.pos - b.pos
    if (a.spanEl && b.spanEl && a.spanEl !== b.spanEl) return domBefore(a.spanEl, b.spanEl) ? -1 : 1
    return a.top - b.top || a.endX - b.endX
  })
  measured.forEach((m, i) => {
    m.no = i + 1
  })
  return measured
    .filter((m) => m.balloon)
    .map(({ id, no, top, endX, endY }) => ({ id, no, top, endX, endY }))
}

export function measureRevisionSpots(
  view: EditorView | null,
  pm: HTMLElement,
  blocks: AnchorBlock[] | undefined,
  origin: number,
  factor: number,
  pmContentLeft: number,
  kinds: ReadonlySet<RevSpot['kind']> = new Set(['del', 'fmt']),
): RevSpot[] {
  const spots: RevSpot[] = []
  if (view) {
    for (const g of revGroupsOf(view.state.doc)) {
      if (!kinds.has(g.kind)) continue
      const p = anchorPointFor(view, pm, g.from)
      if (!p) continue
      spots.push({
        key: `m${g.from}`,
        kind: g.kind,
        text: g.text,
        author: g.author,
        date: g.date,
        top: (p.top - origin) / factor,
        endX: (p.left - pmContentLeft) / factor,
        endY: (p.bottom - origin) / factor - 1,
      })
    }
  }
  for (const b of blocks ?? []) {
    if (!kinds.has('del')) break
    if (b.type !== 'passthrough' || b.docxIndex == null || !b.originalXml?.includes('<w:delText'))
      continue
    const el = pm.querySelector<HTMLElement>(`[data-idx="${String(b.docxIndex)}"]`)
    if (!el) continue
    const rects = [...el.getClientRects()].filter((r) => r.height > 0)

    const p: AnchorPoint | null =
      rects.length > 0
        ? {
            top: rects[0].top,
            bottom: rects[rects.length - 1].bottom,
            left: rects[rects.length - 1].right,
          }
        : visiblePointNear(el, pm)
    if (!p) continue
    const text = Array.from(
      b.originalXml.matchAll(/<w:delText(?:\s[^>]*)?>([\s\S]*?)<\/w:delText>|<w:tab\/>/g),
      (m) => (m[1] === undefined ? ' ' : m[1]),
    ).join('')
    const delTag = /<w:del\b[^>]*>/.exec(b.originalXml)?.[0] ?? ''
    const attr = (name: string) =>
      decodeEntities(new RegExp(`w:${name}="([^"]*)"`).exec(delTag)?.[1] ?? '')
    spots.push({
      key: `x${b.docxIndex}`,
      kind: 'del',
      text: decodeEntities(text.trim()),
      author: attr('author'),
      date: attr('date') || null,
      top: (p.top - origin) / factor,
      endX: (p.left - pmContentLeft) / factor,
      endY: (p.bottom - origin) / factor - 1,
    })
  }
  spots.sort((a, b) => a.top - b.top || a.endX - b.endX)
  return spots
}

type BubbleMetrics = { fontPx: number; lineH: number; padH: number }
const COMMENT_METRICS: BubbleMetrics = {
  fontPx: BUBBLE_FONT_PX,
  lineH: BUBBLE_LINE_H,
  padH: BUBBLE_PAD_H,
}
const REV_METRICS: BubbleMetrics = { fontPx: REV_FONT_PX, lineH: REV_LINE_H, padH: REV_PAD_H }

function estimateBubbleHeight(text: string, innerW: number, m = COMMENT_METRICS): number {
  let w = 0
  let lines = 1
  for (const ch of text) {
    const wide = (ch.codePointAt(0) ?? 0) > 0x2e7f
    const cw = ch === '\n' ? Infinity : wide ? m.fontPx : m.fontPx * 0.55
    if (w + cw > innerW) {
      lines += 1
      w = ch === '\n' ? 0 : cw
    } else {
      w += cw
    }
  }
  return lines * m.lineH + m.padH
}

export type BalloonItem = {
  key: string

  anchorTop: number

  seq: number
  endX: number
  height: number

  compactHeight?: number

  sticky: boolean
}

export function mergeBalloonLists<T extends { orderTop: number; endX: number }>(
  a: T[],
  b: T[],
): Array<T & { seq: number }> {
  const out: Array<T & { seq: number }> = []
  let i = 0
  let j = 0
  while (i < a.length || j < b.length) {
    const x = a[i]
    const y = b[j]
    const takeA =
      !y || (!!x && (x.orderTop < y.orderTop || (x.orderTop === y.orderTop && x.endX <= y.endX)))
    const it = takeA ? a[i++] : b[j++]
    out.push({ ...it, seq: out.length })
  }
  return out
}

export function stackBalloons<T extends BalloonItem>(
  items: T[],
  bandTop: number,
  bandBottom: number,
  gapOf: (it: T) => number,
): Array<T & { top: number; compact: boolean }> {
  let sorted = [...items].sort((a, b) => a.seq - b.seq)
  const layout = (compact: boolean) => {
    const hs = sorted.map((it) =>
      compact && it.compactHeight != null ? it.compactHeight : it.height,
    )
    const tops: number[] = []
    let prevBottom = -Infinity
    sorted.forEach((it, i) => {
      const top = Math.max(it.anchorTop, prevBottom + gapOf(it))
      tops.push(top)
      prevBottom = top + hs[i]
    })
    let limit = bandBottom
    for (let i = sorted.length - 1; i >= 0; i--) {
      if (tops[i] + hs[i] > limit) tops[i] = limit - hs[i]
      limit = tops[i] - gapOf(sorted[i])
    }
    return { tops, hs, fits: sorted.length === 0 || tops[0] >= bandTop }
  }
  let compact = false
  let res = layout(false)
  if (!res.fits) {
    compact = true
    res = layout(true)
  }
  while (!res.fits) {
    const drop = sorted.map((it) => it.sticky).lastIndexOf(false)
    if (drop < 0) break
    sorted = sorted.filter((_, i) => i !== drop)
    res = layout(true)
  }

  const shift = res.fits ? 0 : bandTop - res.tops[0]
  return sorted.map((it, i) => ({
    ...it,
    top: res.tops[i] + shift,
    compact: compact && it.compactHeight != null,
  }))
}

export interface CloneChild {
  html: string
  vTop: number
  vBottom: number

  mt: number
  mb: number

  zero: boolean
}

const CLONE_PRUNE_BUDGET = 150_000

const CLONE_PRUNE_ELEMENT_BUDGET = 2_000_000

const CLONE_PRUNE_PAD = 2000

export function shouldPruneClones(pages: number, blocks: number, elements: number): boolean {
  return pages * blocks >= CLONE_PRUNE_BUDGET || pages * elements >= CLONE_PRUNE_ELEMENT_BUDGET
}

function cloneBlockHtml(el: HTMLElement): string {
  if (!el.querySelector('tr.page-gap, tr.page-repeat-header, [data-base-rowspan]')) {
    return el.outerHTML
  }
  const tmp = el.cloneNode(true) as HTMLElement
  for (const tr of Array.from(tmp.querySelectorAll('tr.page-gap, tr.page-repeat-header'))) {
    tr.remove()
  }
  for (const td of Array.from(tmp.querySelectorAll('[data-base-rowspan]'))) {
    td.setAttribute('rowspan', td.getAttribute('data-base-rowspan')!)
  }
  return tmp.outerHTML
}

export function prunedCloneHtml(kids: CloneChild[], from: number, to: number): string {
  const lo = from - CLONE_PRUNE_PAD
  const hi = to + CLONE_PRUNE_PAD
  const parts: string[] = []
  let lastKept: CloneChild | null = null
  let pruned = false
  for (const c of kids) {
    if (!c.zero && (c.vBottom <= lo || c.vTop >= hi)) {
      pruned = true
      continue
    }
    if (pruned) {

      const base = lastKept ? lastKept.vBottom + lastKept.mb : 0
      const h = Math.max(0, c.vTop - c.mt - base)
      parts.push(
        `<div class="pv-prune-spacer" style="margin:0;border:0;padding:0;height:${h}px"></div>`,
      )
      pruned = false
    }
    parts.push(c.html)

    lastKept = c
  }
  return parts.join('')
}

export function hoistPaperClamp(dy: number, topPx: number, boxOffsets: number[]): number {
  const top = Math.min(...boxOffsets.map((o) => topPx + dy + o))
  return top < 0 ? dy - top : dy
}

export function hoistPlan(wfs: FloatBox[]): { boxes: FloatBox[]; mixed: boolean } | null {
  if (wfs.some((f) => f.pinned)) return null
  const boxes = wfs.filter((f) => !f.pageRelV)
  if (boxes.length === 0) return null
  return { boxes, mixed: boxes.length < wfs.length }
}

export function hoistSlotOf(f: { el: HTMLElement }): 'left' | 'center' | 'right' | null {

  const carrier = f.el.parentElement?.classList.contains('box-rotator') ? f.el.parentElement : f.el
  const st = carrier.getAttribute('style') ?? ''

  if (/(?:^|;)\s*left:\s*(?:calc\(|clamp\([^,]*,\s*)?-?[\d.]+px/.test(st)) return 'left'
  if (/(?:^|;)\s*left:\s*50%/.test(st)) return 'center'
  if (/(?:^|;)\s*right:\s*0(?:px)?\s*(?:;|$)/.test(st)) return 'right'
  return null
}

export function verticalPageCss(
  blocks: BlockBox[],
  slices: PageSlice[],
  sections: SectionInfo[],
  geoms: SectionGeom[],
): string {
  const rules: string[] = []
  slices.forEach((slice, i) => {
    const si = Math.max(0, Math.min(slice.section, sections.length - 1))
    const mode = sectionVertical(sections[si]?.settings)
    const g = geoms[Math.min(si, geoms.length - 1)]
    if (!mode || !g || slice.regions) return
    const page = `.pv-page[data-pv-page="${i}"]`

    rules.push(
      `${page} .pv-content > [data-idx],` +
        `${page} .pv-content > :is([class*="page-gap"],.page-float-host){visibility:hidden;}`,
    )
    for (const b of blocks) {
      if (!b.el || b.top >= slice.end - 0.5 || b.top + b.height <= slice.start + 0.5) continue
      const idx = b.el.dataset.idx
      if (idx === undefined) continue
      const sel = `${page} .pv-content > [data-idx="${idx}"]`
      if (!b.el.classList.contains('doc-vert-block')) {
        rules.push(`${sel}{visibility:visible;}`)
        continue
      }
      const { dx, dy } = verticalBlockShift(mode, g.contentHeight, b.top - slice.start, b.height)
      rules.push(
        `${sel}{visibility:visible;--pv-vdx:${dx.toFixed(2)}px;--pv-vdy:${dy.toFixed(2)}px;}`,
      )
    }
  })
  return rules.join('\n')
}

export const EDGE_LEAK_PX = 12

export function leadLeakCss(blocks: BlockBox[], slices: PageSlice[]): string {
  const rules: string[] = []
  const pinCarrier = '[data-pin-page],[data-pv-hoist]'
  const root = blocks[0]?.el?.parentElement
  for (const el of root?.querySelectorAll('[data-pv-lead]') ?? [])
    el.removeAttribute('data-pv-lead')
  let leadRows = 0
  slices.forEach((slice, i) => {
    if (i === slices.length - 1 || slice.regions) return
    for (const b of blocks) {
      if (b.top < slice.end - 0.5 || b.top >= slice.end + EDGE_LEAK_PX) continue
      if (b.floated || b.floatTable || b.liftPx || b.pageRelVyPx !== undefined || b.isFloatSpill)
        continue
      const idx = b.el?.dataset.idx
      if (idx === undefined || b.el!.matches(pinCarrier) || b.el!.querySelector(pinCarrier))
        continue
      rules.push(
        `.pv-page[data-pv-page="${i}"] .pv-content > [data-idx="${idx}"]{visibility:hidden;}`,
      )
    }

    for (const b of blocks) {
      if (
        !b.tableRows ||
        !b.el ||
        b.top >= slice.end - ROW_SEAM_TOL_PX ||
        b.top + b.height <= slice.end + ROW_SEAM_TOL_PX
      )
        continue
      const seam = seamDecision(tableRowTops(b), slice.end)
      const tr = seam && seam.row > 0 ? outerTableRows(b.el)[seam.row] : undefined
      if (!tr) continue
      tr.dataset.pvLead = String(leadRows)
      rules.push(
        `.pv-page[data-pv-page="${i}"] .pv-content tr[data-pv-lead="${leadRows}"] > * > *{visibility:hidden;}`,
      )
      leadRows++
    }

    for (const b of blocks) {
      const hang = pageRelHang(b)
      if (hang >= 0 || b.top < slice.end - 0.5 || b.top + hang >= slice.end - 0.5) continue
      const next = slices[i + 1]
      if (b.top >= next.end - 0.5 && next.end > next.start) continue
      const idx = b.el?.dataset.idx
      if (idx === undefined) continue
      rules.push(
        `.pv-page[data-pv-page="${i}"] .pv-content > [data-idx="${idx}"]{visibility:hidden;}`,
      )
    }
  })

  slices.forEach((slice, i) => {
    if (i === 0 || !slice.liftTop || slice.regions) return
    for (const b of blocks) {
      if (b.top + b.height > slice.start + 0.5 || b.top + b.height <= slice.start - slice.liftTop)
        continue
      if (b.liftPx) continue
      const idx = b.el?.dataset.idx
      if (idx === undefined || b.el!.matches(pinCarrier) || b.el!.querySelector(pinCarrier))
        continue
      rules.push(
        `.pv-page[data-pv-page="${i}"] .pv-content > [data-idx="${idx}"]{visibility:hidden;}`,
      )
    }
  })
  return rules.join('\n')
}

export function bodyWindowHeight(
  slice: Pick<PageSlice, 'start' | 'end' | 'repeatHeader' | 'leadSpill'>,
  contentH: number,
  opts: { full: boolean; hasNotes: boolean; seamExtend: number },
): number {
  const cap =
    contentH - (slice.repeatHeader?.height ?? 0) + (opts.hasNotes ? 0 : (slice.leadSpill ?? 0))
  if (opts.full) return cap
  return Math.max(0, Math.min(slice.end - slice.start, cap) + opts.seamExtend)
}

export interface CellPageBox {
  page: number
  offX: number
  offY: number

  fromPaperEdge: boolean
  fromPage: boolean

  behind: boolean
  html: string
}

export function collectCellPageBoxes(pm: HTMLElement): CellPageBox[] {
  const out: CellPageBox[] = []
  for (const box of pm.querySelectorAll<HTMLElement>(
    '.doc-cell-boxes-page > .doc-textbox[data-cell-page]',
  )) {
    const page = parseInt(box.dataset.pinPage ?? '', 10)
    if (!Number.isFinite(page)) continue
    out.push({
      page,
      offX: parseFloat(box.dataset.cellPageX ?? '') || 0,
      offY: parseFloat(box.dataset.cellPageY ?? '') || 0,
      fromPaperEdge: box.dataset.pageRelXFrom === 'page',
      fromPage: box.dataset.pageRelFrom === 'page',
      behind: (parseInt(box.style.zIndex, 10) || 0) < 0,
      html: box.outerHTML,
    })
  }
  return out
}

export interface PageRelXPicture {
  page: number
  offX: number
  fromPaperEdge: boolean

  topY: number
  behind: boolean
  html: string
}

export function stripLeadingTranslate(transform: string): string {
  const m = /^\s*translate\(/.exec(transform)
  if (!m) return transform
  let depth = 0
  for (let i = m[0].length - 1; i < transform.length; i++) {
    if (transform[i] === '(') depth++
    else if (transform[i] === ')' && --depth === 0) return transform.slice(i + 1).trim()
  }
  return ''
}

export function pageRelXPictureHtml(img: HTMLElement): string {
  const copy = img.cloneNode(false) as HTMLElement

  const xf = stripLeadingTranslate(copy.style.transform)
  if (xf) copy.style.transform = xf
  else copy.style.removeProperty('transform')
  copy.style.left = '0px'
  copy.style.top = '0px'
  delete copy.dataset.pvOverlaid
  return copy.outerHTML
}

export function hoistWindowCss(wins: ReadonlyMap<number, ReadonlySet<string>>): string {
  const rules: string[] = []
  for (const [pg, keys] of wins) {
    for (const key of keys) {
      const w = `.pv-page[data-pv-page="${pg}"] .pv-content[data-pv-win]:not([data-pv-win="${key}"]) [data-pv-hoist='1'][data-pin-win="${key}"]`
      rules.push(`${w} > .doc-textbox,${w} > .box-rotator,${w} > .doc-img-wrap{visibility:hidden;}`)
    }
  }
  return rules.join('\n')
}

export function pinnedCloneCss(pageCount: number): string {
  const rules: string[] = []
  for (let i = 0; i < pageCount; i++) {
    rules.push(
      `.pv-page[data-pv-page="${i}"] .doc-protected-pagepinned[data-pin-page]:not([data-pin-page="${i}"]){visibility:hidden;}`,

      `.pv-page[data-pv-page="${i}"] [data-page-rel-v='1'][data-pin-page]:not([data-pin-page="${i}"]){visibility:hidden;}`,
      `.pv-page[data-pv-page="${i}"] [data-anchor-dy][data-pin-page]:not([data-pin-page="${i}"]){visibility:hidden;}`,

      `.pv-page[data-pv-page="${i}"] [data-pv-hoist='1']:not([data-pin-page="${i}"]) > .doc-textbox,` +
        `.pv-page[data-pv-page="${i}"] [data-pv-hoist='1']:not([data-pin-page="${i}"]) > .box-rotator,` +
        `.pv-page[data-pv-page="${i}"] [data-pv-hoist='1']:not([data-pin-page="${i}"]) > .doc-img-wrap{visibility:hidden;}`,
    )
  }
  return rules.join('\n')
}

function FloatHfImg({
  img,
  pos,
}: {
  img: HfImage
  pos: ReturnType<typeof hfFloatPagePos>
}): React.JSX.Element {
  const base: React.CSSProperties = {
    left: pos.x,
    top: pos.y,
    transform: hfFloatTransform(img, pos),
    ...(img.widthPx ? { width: img.widthPx } : {}),
    ...(img.heightPx ? { height: img.heightPx } : {}),
    ...(img.washout ? { filter: hfWashoutFilter(img.washout) } : {}),
    ...(img.behind ? {} : { zIndex: 1 }),
  }
  if (img.wordArt) {
    return (
      <span
        className="pv-watermark-img"
        aria-hidden="true"
        style={base}
        dangerouslySetInnerHTML={{ __html: wordArtSvgMarkup(img) }}
      />
    )
  }
  const c = img.crop
  if (c && img.widthPx && img.heightPx) {
    const span = (a: number, b: number) => Math.max(0.01, 1 - a - b)
    const sw = img.widthPx / span(c.l, c.r)
    const sh = img.heightPx / span(c.t, c.b)
    return (
      <span className="pv-watermark-img" aria-hidden="true" style={{ ...base, overflow: 'hidden' }}>
        <img
          src={img.dataUrl}
          alt=""
          style={{
            position: 'absolute',
            left: -c.l * sw,
            top: -c.t * sh,
            width: sw,
            height: sh,
            maxWidth: 'none',
          }}
        />
      </span>
    )
  }
  return (
    <img className="pv-watermark-img" src={img.dataUrl} alt="" aria-hidden="true" style={base} />
  )
}

export function PaginationPreview({
  section,
  canvasTop,
  sections,
  legacyBands,
  mirrorMargins = false,
  delSectBreaks,
  hfParts,
  colFlow,
  colMode,
  hf,
  watermarkDirty,
  pendingWatermark,
  blockMetaOf,
  blockPlans,
  layout,
  pageFootnotesOf,
  footnotesBeneathText,
  endnoteItems,
  resolveHf,
  clearPageGaps,
  comments,
  anchorBlocks,
  revisionView,
  balloonKinds,
  onExportPdf,
  onClose,
  suppressEscape,
  loadNativeWordPdf,
}: {

  section: SectionSettings

  canvasTop: number

  sections: SectionInfo[]

  mirrorMargins?: boolean

  delSectBreaks?: Set<number>

  hfParts: Record<string, HfPartInfo>

  colFlow: { cols: number; colWidthPx: number; gapPx: number } | null

  colMode: 'none' | 'uniform' | 'mixed'
  hf: HfSet

  legacyBands?: boolean

  watermarkDirty?: boolean

  pendingWatermark?: HfImage | null

  blockMetaOf?: BlockMetaOf

  blockPlans?: () => PlanOf | undefined

  layout?: () => PageLayout | null

  pageFootnotesOf?: (blocks: BlockBox[], slices: PageSlice[]) => PageNoteItem[][]

  footnotesBeneathText?: boolean

  endnoteItems?: PageNoteItem[]

  resolveHf?: (
    sections: SectionInfo[],
    sectionIndex: number,
    kind: 'header' | 'footer',
    variant: 'default' | 'first' | 'even',
  ) => { value: HeaderFooter | null; images?: HfImage[]; owner?: number }

  clearPageGaps?: () => void

  comments?: CommentInfo[]

  anchorBlocks?: AnchorBlock[]

  revisionView?: EditorView | null

  balloonKinds?: ReadonlySet<RevSpot['kind']>
  onExportPdf: () => void
  onClose: () => void

  suppressEscape?: boolean
  loadNativeWordPdf?: (() => Promise<Uint8Array>) | undefined
}) {
  const { t } = useI18n()
  const [wordPreview, setWordPreview] = useState<{
    pdf?: Uint8Array; total?: number; error?: string
  }>()
  const [wordPage, setWordPage] = useState(1)
  const [wordImage, setWordImage] = useState<string>()
  const pdfRenderer = useMemo(createPdfjsVisualRenderer, [])
  const wordPdf = wordPreview?.pdf
  useEffect(() => {
    if (!wordPdf) return
    let current = true
    void pdfRenderer.renderPages(wordPdf, [wordPage], 120).then(result => {
      if (current) setWordImage(result.pages[0]?.pngBase64)
    }).catch(error => {
      if (current) setWordPreview({ error: String(error) })
    })
    return () => { current = false }
  }, [pdfRenderer, wordPdf, wordPage])

  const openWordPreview = async () => {
    if (!loadNativeWordPdf) return
    setWordPreview({})
    setWordPage(1)
    setWordImage(undefined)
    try {
      const pdf = await loadNativeWordPdf()
      const pages = await pdfRenderer.inspectPages(pdf)
      setWordPreview({ pdf, total: pages.length })
    } catch (error) {
      setWordPreview({ error: error instanceof Error ? error.message : String(error) })
    }
  }
  const [slices, setSlices] = useState<PageCut[]>([])
  const [splitCss, setSplitCss] = useState('')
  const [hoistWinCss, setHoistWinCss] = useState('')
  const [vertCss, setVertCss] = useState('')
  const [leakCss, setLeakCss] = useState('')
  const [pageNotes, setPageNotes] = useState<PageNoteItem[][]>([])

  const [textEnds, setTextEnds] = useState<number[]>([])

  const [endnotesTop, setEndnotesTop] = useState<number | null>(null)
  const [html, setHtml] = useState('')

  const [cloneKids, setCloneKids] = useState<CloneChild[] | null>(null)
  const [cellPageBoxes, setCellPageBoxes] = useState<CellPageBox[]>([])
  const [relXPictures, setRelXPictures] = useState<PageRelXPicture[]>([])

  const [secs, setSecs] = useState<SectionInfo[]>(sections)

  const [commentSpots, setCommentSpots] = useState<CommentSpot[]>([])
  const [revSpots, setRevSpots] = useState<RevSpot[]>([])

  const canvasContentW = twipsToPx(section.pageWidth - section.marginLeft - section.marginRight)

  const settingsOf = (slice: PageSlice): SectionSettings =>
    secs[Math.min(slice.section, secs.length - 1)]?.settings ?? section

  const wrapWOf = (sectionIdx: number): number =>
    colFlow?.colWidthPx ??
    sectionPageBox(secs[Math.min(sectionIdx, Math.max(secs.length - 1, 0))]?.settings ?? section)
      .contentWidth

  useEffect(() => {
    const pm = document.querySelector('.editor-scroll .ProseMirror') as HTMLElement | null
    if (!pm) return

    const pass = layout?.()
    clearPageGaps?.()

    const zoomHost = pm.closest<HTMLElement>('.doc-zoom')
    const savedZoom = zoomHost?.style.zoom ?? ''
    if (zoomHost) zoomHost.style.zoom = '1'
    const factor = 1

    const measureNeutralize =
      colMode !== 'none' ||
      section.vAlign === 'center' ||
      section.vAlign === 'bottom' ||
      sections.some(
        (s) =>
          s.settings.vAlign === 'center' ||
          s.settings.vAlign === 'bottom' ||
          sectionVertical(s.settings),
      )
    if (measureNeutralize) pm.classList.add('measuring-columns')
    try {
      const origin = pm.getBoundingClientRect().top + canvasTop * factor
      const { blocks, totalHeight, floats, sectBreaks } = measureBlocks(
        pm,
        origin,
        factor,
        blockPlans?.(),
      )
      const live = liveSections(sections, blocks, sectBreaks, delSectBreaks)
      setSecs(live)
      if (live.length > 0) assignSections(blocks, live)
      const withEndnotes = appendEndnotesBlock(
        blocks,
        totalHeight,
        endnoteItems ?? [],
        FOOTNOTE_SEPARATOR_H,
      )

      const lastSec = live.length > 0 ? live[live.length - 1].settings : section
      const flowWithFloats = appendFloatSpillBlock(
        blocks,
        withEndnotes?.totalHeight ?? totalHeight,
        floats,
        lastSec ? twipsToPx(lastSec.marginBottom) : 0,
      )
      const flowH = flowWithFloats ?? withEndnotes?.totalHeight ?? totalHeight
      setEndnotesTop(withEndnotes?.top ?? null)

      const sliceHere = (): {
        cuts: PageCut[]
        geoms: SectionGeom[]
        hfHs: SectionHfHeights[]
        rowSplits: RowSplitPatch[]
      } => {
        const splitOut: SliceOutputs = { rowSplits: [], floatSplits: [] }
        if (live.length > 0) {

          const refs = effectiveHfRefs(live)
          const partOf = (i: number, kind: 'header' | 'footer', variant: HfVariant) => {
            const rId = refs[i]?.[kind]?.[variant]
            return rId ? hfParts[rId] : undefined
          }
          const hfHs = sectionHfHeights(
            live,
            resolveHf
              ? (i, kind, variant) => resolveHf(live, i, kind, variant)
              : (i, kind, variant) => {
                  const part = partOf(i, kind, variant)
                  const value = part
                    ? { text: part.text, pageNumber: part.hasPageNumber, paras: part.paras }
                    : null
                  if (variant !== 'default') return { value, images: part?.images }

                  const last = i === live.length - 1
                  return {
                    value: last ? (kind === 'header' ? hf.header : hf.footer) : value,
                    images: part?.images?.length
                      ? part.images
                      : last
                        ? hf.images?.[kind]
                        : undefined,
                  }
                },
            { titlePg: hf.titlePg, evenOddHf: hf.evenOddHf, legacyBands },
          )
          const geoms = sectionGeoms(live, hfHs, hf.evenOddHf)

          if (colMode === 'none') for (const g of geoms) if (g.cols) g.cols = undefined
          const computed = sliceWithLineSplit(blocks, geoms, flowH, factor, blockMetaOf, splitOut)
          const cuts = buildPageCuts(blocks, computed, geoms, hfHs, {
            evenOddHf: hf.evenOddHf,
            titlePgOf:
              live.length > 1
                ? (si) => live[Math.min(si, live.length - 1)].titlePg
                : () => hf.titlePg,
            pageNumberFmtOf: (si) => live[Math.min(si, live.length - 1)]?.pageNumberFmt,
            floatSplits: splitOut.floatSplits,
          })
          return { cuts, geoms, hfHs, rowSplits: splitOut.rowSplits ?? [] }
        }
        const hfPx = hfVariantHeightsPx(
          (kind, variant) => {
            const strips = pageHfStrips(variant, undefined, hf)
            return kind === 'header'
              ? { value: strips.header, images: strips.headerImages }
              : { value: strips.footer, images: strips.footerImages }
          },
          () => canvasContentW,
          hfStripGeom(section, legacyBands),
          hf.titlePg,
          hf.evenOddHf,
        )
        const singleGeom: SectionGeom = {
          contentHeight:
            twipsToPx(section.pageHeight) -
            effectiveTopPx(section, hfPx.headerPx) -
            effectiveBottomPx(section, hfPx.footerPx),
          forceBreak: false,
          ...singleVariantGeomOf(section, hfPx),
          ...(sections[0]?.pageNumberStart !== undefined
            ? { pageNumberStart: sections[0].pageNumberStart }
            : {}),
          ...(colFlow ? { cols: colFlow.cols } : {}),
        }
        const computed = sliceWithLineSplit(
          blocks,
          [singleGeom],
          flowH,
          factor,
          blockMetaOf,
          splitOut,
        )
        const cuts = buildPageCuts(blocks, computed, [singleGeom], [hfPx], {
          evenOddHf: hf.evenOddHf,
          titlePgOf: () => hf.titlePg,
          pageNumberFmtOf: () => sections[0]?.pageNumberFmt,
          floatSplits: splitOut.floatSplits,
        })
        return { cuts, geoms: [singleGeom], hfHs: [hfPx], rowSplits: splitOut.rowSplits ?? [] }
      }

      const shadow =
        import.meta.env.DEV ||
        (window as unknown as { __previewShadow?: boolean }).__previewShadow === true
      let computed: PageCut[]
      let liveGeoms: SectionGeom[]
      let liveHfHs: SectionHfHeights[]
      let rowSplits: RowSplitPatch[]
      let previewCutDiag: string[] = []
      let shadowed = false
      if (pass && pass.cuts.length > 0) {
        ;({ cuts: computed, geoms: liveGeoms, hfHeights: liveHfHs, rowSplits } = pass)
        if (shadow) {
          previewCutDiag = pageCutDiffs(computed, sliceHere().cuts)
          shadowed = true
        }
      } else {
        ;({ cuts: computed, geoms: liveGeoms, hfHs: liveHfHs, rowSplits } = sliceHere())
      }
      const lastIdx = computed.length - 1

      const winEndOf = (s: PageCut, i: number) => {
        const vAlign =
          live.length > 0
            ? live[Math.min(s.section, live.length - 1)]?.settings.vAlign
            : section.vAlign
        const full = i === lastIdx && vAlign !== 'center' && vAlign !== 'bottom'
        return full ? s.start + s.capacityPx : Math.min(s.end, s.start + s.capacityPx)
      }

      for (const b of blocks) {
        const el = b.el
        if (!el?.dataset.anchorDy) continue
        const pg = pinnedFloatPage(computed, b.top)
        el.dataset.pinPage = String(pg)
        const slice = computed[pg]

        if (slice.regions || slice.repeatHeader) {
          el.style.removeProperty('--pv-anchor-lift')
          continue
        }
        const paintTop = b.top + (b.leadFoldPx ?? 0) + anchorShiftPx(el)
        const wrapTop = el.getBoundingClientRect().top
        let top = Infinity
        let bottom = -Infinity
        for (const box of el.querySelectorAll<HTMLElement>(

          ':scope > .doc-textbox, :scope > .box-rotator > .doc-textbox',
        )) {
          const r = box.getBoundingClientRect()
          const boxTop = paintTop + (r.top - wrapTop) / factor
          top = Math.min(top, boxTop)
          bottom = Math.max(bottom, boxTop + r.height / factor)
        }
        const lift =
          top <= bottom ? anchorBoxLift(top, bottom, slice.start, winEndOf(slice, pg)) : 0
        if (Math.abs(lift) > 0.5) el.style.setProperty('--pv-anchor-lift', `${lift}px`)
        else el.style.removeProperty('--pv-anchor-lift')
      }

      for (const f of floats) {
        if (f.pinned) {
          const wrap = f.el.closest<HTMLElement>('.doc-protected-pagepinned')
          if (wrap) wrap.dataset.pinPage = String(pinnedFloatPage(computed, f.anchorTop))
        } else if (f.pageRelV) {

          f.el.dataset.pinPage = String(pinnedFloatPage(computed, f.anchorTop))
        }
      }

      for (const f of floats) {
        if (!f.pageRelV) continue
        const wrap = f.el.closest<HTMLElement>(
          '.doc-protected-floating, .doc-img-float, .doc-anchor-origin',
        )
        if (!wrap) continue
        const boxes = Array.from(
          wrap.querySelectorAll<HTMLElement>(
            ':scope > .doc-textbox, :scope > .box-rotator > .doc-textbox, ' +
              ':scope > .doc-img-wrap, :scope .doc-inline-img-anchor > img',
          ),
        )

        const absBoxes = boxes.filter((b) => {
          const carrier = b.parentElement?.classList.contains('box-rotator') ? b.parentElement : b
          return (
            /position:\s*absolute/.test(carrier.getAttribute('style') ?? '') &&
            b.getBoundingClientRect().height > 0
          )
        })
        if (absBoxes.length > 0 && absBoxes.every((b) => b.dataset.pageRelV === '1')) {
          wrap.dataset.pvPagerel = '1'
        } else {
          delete wrap.dataset.pvPagerel
        }
      }

      for (const el of pm.querySelectorAll<HTMLElement>('[data-pv-hoist]')) {
        delete el.dataset.pvHoist
        delete el.dataset.pvHoistSlot
        delete el.dataset.pinPage
        delete el.dataset.pinWin
        el.style.removeProperty('--pv-hoist-dy')
      }
      const hoistWins = new Map<number, Set<string>>()

      const hoistFirsts = sectionFirstPages(computed)
      const hoistPageTopPx = (pg: number, section: number): number => {
        const first = liveHfHs[section]?.firstHeaderPx
        return hoistFirsts[pg] && first !== undefined && live[section]
          ? effectiveTopPx(live[section].settings, first)
          : (liveGeoms[section]?.topPx ?? 0)
      }

      const relXPics: PageRelXPicture[] = []
      for (const f of floats) {
        if (!f.el.matches('.doc-inline-img-anchor > img[data-page-rel-x]') || f.pageRelV) continue
        delete f.el.dataset.pvOverlaid
        const pg = pinnedFloatPage(computed, f.anchorTop)
        const slice = computed[pg]
        if (!slice || slice.repeatHeader) continue
        const win = hoistWindow(slice, f.anchorTop)
        if (!win) continue
        f.el.dataset.pvOverlaid = '1'
        relXPics.push({
          page: pg,
          offX: parseFloat(f.el.dataset.pageRelXPx ?? '') || 0,
          fromPaperEdge: f.el.dataset.pageRelXFrom === 'page',
          topY: win.dy + f.top - f.anchorTop,
          behind: f.el.classList.contains('doc-inline-img--behind'),
          html: pageRelXPictureHtml(f.el),
        })
      }
      setRelXPictures(relXPics)
      const wrapFloats = new Map<HTMLElement, FloatBox[]>()
      for (const f of floats) {
        const wrap = f.el.closest<HTMLElement>('.doc-protected-floating, .doc-img-float')
        if (!wrap) continue
        const list = wrapFloats.get(wrap)
        if (list) list.push(f)
        else wrapFloats.set(wrap, [f])
      }
      for (const [wrap, all] of wrapFloats) {

        if (wrap.dataset.pvPagerel === '1' || wrap.classList.contains('doc-protected-pagepinned'))
          continue
        const plan = hoistPlan(all)
        if (!plan) continue
        const { boxes: wfs, mixed } = plan

        const slot = hoistSlotOf(wfs[0])
        if (!slot || !wfs.every((f) => hoistSlotOf(f) === slot)) continue
        const pg = pinnedFloatPage(computed, wfs[0].anchorTop)
        const slice = computed[pg]
        if (!slice || slice.repeatHeader) continue
        const win = hoistWindow(slice, wfs[0].anchorTop)
        if (!win) continue

        const pageRelX = wfs.every((f) => f.el.dataset.pageRelX === '1')
        if (win.multiCol && !pageRelX) continue
        const spills = wfs.some((f) => f.top + f.height > win.end + 1 || f.top < win.start - 1)
        if (!spills && !win.multiCol && !mixed) continue
        wrap.dataset.pvHoist = '1'
        wrap.dataset.pvHoistSlot = slot
        wrap.dataset.pinPage = String(pg)

        const winKey = win.start.toFixed(1)
        wrap.dataset.pinWin = winKey
        ;(hoistWins.get(pg) ?? hoistWins.set(pg, new Set()).get(pg)!).add(winKey)
        if (mixed) wrap.dataset.pvPagerel = '1'
        const dy = hoistPaperClamp(
          win.dy,
          hoistPageTopPx(pg, slice.section),
          wfs.map((f) => f.top - f.anchorTop),
        )
        wrap.style.setProperty('--pv-hoist-dy', `${dy}px`)
      }
      setSplitCss(rowSplitCss(rowSplits, blocks, computed))
      setHoistWinCss(hoistWindowCss(hoistWins))
      setVertCss(
        liveGeoms.some((g) => g.vertical) ? verticalPageCss(blocks, computed, live, liveGeoms) : '',
      )
      setLeakCss(leadLeakCss(blocks, computed))
      setSlices(computed)

      ;(window as unknown as Record<string, unknown>).__previewDebug = {
        slices: computed,
        shadowed,
        previewCutMismatch: previewCutDiag.length,
        previewCutDiag,

        blocks: shadowed
          ? blocks.map((b) => ({
              top: b.top,
              height: b.height,
              spaceBeforePx: b.spaceBeforePx,
              spaceAfterPx: b.spaceAfterPx,
              idx: b.el?.dataset.idx,
            }))
          : undefined,
      }
      setPageNotes(pageFootnotesOf ? pageFootnotesOf(blocks, computed) : [])
      setTextEnds(footnotesBeneathText ? pageTextEnds(blocks, computed) : [])

      const pmContentLeft =
        pm.getBoundingClientRect().left + (parseFloat(getComputedStyle(pm).paddingLeft) || 0)
      setCommentSpots(
        comments && comments.length > 0
          ? measureCommentSpots(pm, comments, anchorBlocks, origin, factor, pmContentLeft)
          : [],
      )
      setRevSpots(
        revisionView
          ? measureRevisionSpots(
              revisionView,
              pm,
              anchorBlocks,
              origin,
              factor,
              pmContentLeft,
              balloonKinds,
            )
          : [],
      )

      const kidEls = Array.from(pm.children) as HTMLElement[]
      setCellPageBoxes(collectCellPageBoxes(pm))
      if (shouldPruneClones(computed.length, kidEls.length, pm.getElementsByTagName('*').length)) {
        const metas: CloneChild[] = []
        let gapAccum = 0
        for (const el of kidEls) {
          const rect = el.getBoundingClientRect()
          if (el.classList.contains('page-gap') || el.classList.contains('page-float-host')) {
            gapAccum += rect.height
            continue
          }
          if (el.classList.contains('page-float-carry')) continue
          let innerGap = 0
          for (const g of el.querySelectorAll('.page-gap-inline'))
            innerGap += g.getBoundingClientRect().height
          const cs = window.getComputedStyle(el)
          const vTop = (rect.top - anchorShiftPx(el) * factor - origin - gapAccum) / factor
          const h = (rect.height - innerGap) / factor

          const cssFloat =
            (el.classList.contains('doc-table-float-left') ||
              el.classList.contains('doc-table-float-right')) &&
            !el.classList.contains('doc-table-float-flow')
          if (!cssFloat) gapAccum += innerGap
          metas.push({
            html: cloneBlockHtml(el),
            vTop,
            vBottom: vTop + h,
            mt: parseFloat(cs.marginTop) || 0,
            mb: parseFloat(cs.marginBottom) || 0,
            zero: rect.height <= 0,
          })
        }
        setCloneKids(metas)
        setHtml('')
      } else {
        setCloneKids(null)
        setHtml(Array.from(pm.children, (c) => cloneBlockHtml(c as HTMLElement)).join(''))
      }
    } finally {
      if (measureNeutralize) pm.classList.remove('measuring-columns')
      if (zoomHost) zoomHost.style.zoom = savedZoom
    }

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  useEffect(() => {

    if (suppressEscape) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation()
        onClose()
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [onClose, suppressEscape])

  useEffect(() => {
    const root = document.querySelector<HTMLElement>('.pv-scroll')
    if (root) syncPreviewLineNumbers(root, secs, blockMetaOf)
  }, [secs, blockMetaOf, slices, commentSpots, revSpots])

  const multiSection = secs.length > 1
  const commentById = useMemo(() => new Map((comments ?? []).map((c) => [c.id, c])), [comments])
  const effRefs = useMemo(() => effectiveHfRefs(secs), [secs])
  const nums = useMemo(() => slices.map((s) => s.pageNo), [slices])
  const firsts = useMemo(() => sectionFirstPages(slices), [slices])
  const sectionPages = useMemo(() => sectionPageCounts(slices), [slices])

  const endnoteRows = useMemo(() => {
    if (endnotesTop === null || !endnoteItems || endnoteItems.length === 0) return []
    let off = endnotesTop
    return endnoteItems.map((item, i) => {
      const height = (i === 0 ? FOOTNOTE_SEPARATOR_H : 0) + item.height
      const row = { item, top: off, height, withSeparator: i === 0 }
      off += height
      return row
    })
  }, [endnotesTop, endnoteItems])

  const toHf = (rId: string | undefined): HeaderFooter | null => {
    const part = rId ? hfParts[rId] : undefined
    if (!part) return null
    return {
      text: part.text,
      pageNumber: part.hasPageNumber,
      paras: part.paras.length > 0 ? part.paras : undefined,
    }
  }

  const hfFor = (i: number): PageHf => {
    const pageNo = nums[i]
    if (!multiSection) {
      const variant = hfVariantOf(hf.titlePg, i === 0, hf.evenOddHf, pageNo)
      return pageHfStrips(variant, resolveHf && ((kind) => resolveHf(secs, 0, kind, variant)), hf)
    }
    const slice = slices[i]
    const sec = secs[Math.min(slice.section, secs.length - 1)]
    const refs = effRefs[Math.min(slice.section, effRefs.length - 1)]
    const variant = hfVariantOf(sec.titlePg, firsts[i], hf.evenOddHf, pageNo)
    const ownW = twipsToPx(
      sec.settings.pageWidth - sec.settings.marginLeft - sec.settings.marginRight,
    )
    const inheritedW = (kind: 'header' | 'footer') => {
      const owner = resolveHf?.(secs, slice.section, kind, variant).owner
      const w = hfPartWidthPx(secs, slice.section, kind, variant, owner)
      return Math.abs(w - ownW) > 0.5 ? w : undefined
    }
    const widths = { headerColumnPx: inheritedW('header'), footerColumnPx: inheritedW('footer') }
    if (resolveHf) {
      const h = resolveHf(secs, slice.section, 'header', variant)
      const f = resolveHf(secs, slice.section, 'footer', variant)
      return {
        header: h.value,
        footer: f.value,
        headerImages: h.images,
        footerImages: f.images,
        ...widths,
      }
    }
    const headerRId = refs.header[variant]
    const footerRId = refs.footer[variant]
    return {
      header: toHf(headerRId),
      footer: toHf(footerRId),
      headerImages: headerRId ? hfParts[headerRId]?.images : undefined,
      footerImages: footerRId ? hfParts[footerRId]?.images : undefined,
      ...widths,
    }
  }

  return (
    <div className="pagination-preview">
      <div className="pv-toolbar">
        <span className="pv-title">{wordPreview ? 'Microsoft Word' : t('appPaginationPreview')}</span>
        <span className="pv-count">{wordPreview
          ? wordPreview.total && t('appPageOf', { current: wordPage, total: wordPreview.total })
          : t('appTotalPagesN', { n: slices.length })}</span>
        <span className="pv-hint">{t('appPvHint')}</span>
        {loadNativeWordPdf && (wordPreview
          ? <button type="button" className="pv-close" disabled={!wordPreview.pdf && !wordPreview.error}
              onClick={() => setWordPreview(undefined)}>{t('appPaginationPreview')}</button>
          : <button type="button" className="pv-close" onClick={() => void openWordPreview()}>Microsoft Word</button>)}
        {wordPreview?.total !== undefined && (
          <>
            <button className="pv-close" type="button" disabled={wordPage <= 1}
              onClick={() => { setWordImage(undefined); setWordPage(wordPage - 1) }}>{t('appPrintPrevPage')}</button>
            <button className="pv-close" type="button" disabled={wordPage >= wordPreview.total}
              onClick={() => { setWordImage(undefined); setWordPage(wordPage + 1) }}>{t('appPrintNextPage')}</button>
          </>
        )}
        {!wordPreview && <button className="pv-close" data-tip={t('appPvExportTip')} onClick={onExportPdf}>
          {t('appExportPdf')}
        </button>}
        <button className="pv-close" onClick={onClose}>
          {t('appClose')}
        </button>
      </div>
      <style>{pinnedCloneCss(slices.length)}</style>
      {splitCss && <style>{splitCss}</style>}
      {hoistWinCss && <style>{hoistWinCss}</style>}
      {vertCss && <style>{vertCss}</style>}
      {leakCss && <style>{leakCss}</style>}
      {/* aria-hidden: the cloned page stack is a visual print preview; exposing
          its full-document DOM to the accessibility tree overflows Blink's AX
          update queue on long documents and crashes the renderer */}
      {wordPreview && <div className="pv-scroll">
        {wordImage ? <img className="pv-page" style={{ display: 'block', maxWidth: '96%', height: 'auto' }}
          src={`data:image/png;base64,${wordImage}`} alt={t('appNavPage', { n: wordPage })} />
          : <div role="status">{wordPreview.error ? t('appPreviewUnavailable') + ' · ' + wordPreview.error : t('appPrintRendering')}</div>}
      </div>}
      <div className="pv-scroll" aria-hidden="true" hidden={Boolean(wordPreview)}>
        {slices.map((slice, i) => {
          const parts = hfFor(i)
          const s = settingsOf(slice)

          const sideMargins = pageMargins(s, nums[i], mirrorMargins)
          const mL = twipsToPx(sideMargins.left)
          const mR = twipsToPx(sideMargins.right)
          const pageBox = sectionPageBox(s)
          const pageW = pageBox.width
          const pageH = pageBox.height
          const secContentW = pageBox.contentWidth

          const mTop = effectiveTopPx(s, slice.hf.headerPx)
          const footerReservedPx = slice.hf.footerPx
          const mBottom = effectiveBottomPx(s, footerReservedPx)
          const contentH = pageH - mTop - mBottom
          const notes = pageNotes[i] ?? []
          const notesH =
            notes.length > 0
              ? notes.reduce((sum, n) => sum + n.height, 0) + FOOTNOTE_SEPARATOR_H
              : 0

          const usedH = Math.min(slice.end - slice.start, contentH)
          const vSpare = Math.max(0, contentH - usedH)

          const vOffset = sectionVertical(s)
            ? 0
            : s.vAlign === 'center'
              ? vSpare / 2
              : s.vAlign === 'bottom'
                ? vSpare
                : 0
          const noteArea = noteAreaPlacement(notesH, textEnds[i], slice, {
            pageH,
            mTop,
            mBottom,
            headerH: slice.repeatHeader?.height ?? 0,
            vOffset,
          })

          const openTop = i === 0 ? mTop : Math.min(slice.liftTop ?? 0, mTop)

          const seam = seamWindow(slice, slices[i + 1])
          const seamLift = Math.max(seam.lift, 0)
          const bodyLift = slice.repeatHeader ? 0 : seam.lift

          const pageNoText = formatPageNumber(
            nums[i],
            secs[Math.min(slice.section, secs.length - 1)]?.pageNumberFmt,
          )

          const pageBorder = pageBorderStyleOf(s)
          const firstOfSection = i === 0 || slices[i - 1].section !== slice.section
          const drawPageBorder =
            pageBorder &&
            !(pageBorder.display === 'firstPage' && !firstOfSection) &&
            !(pageBorder.display === 'notFirstPage' && firstOfSection)

          const markupOn = commentSpots.length > 0 || revSpots.length > 0
          const markupK = pageW / (pageW + MARKUP_EXTRA_W)
          const markupOffY = (pageH - pageH * markupK) / 2
          const markupTransform = {
            transform: `translateY(${markupOffY}px) scale(${markupK})`,
            transformOrigin: '0 0',
          } as const
          return (
            <div
              key={i}
              className="pv-page"
              data-pv-page={i}
              data-pv-section={slice.section}

              inert
              style={
                {
                  width: pageW,
                  height: pageH,
                  '--pv-page-h': `${pageH}px`,
                  '--page-w': `${pageW}px`,
                  '--page-h': `${pageH}px`,
                  '--section-content-w': `${secContentW}px`,
                  '--header-dist': `${pageBox.headerDist}px`,
                  '--footer-dist': `${pageBox.footerDist}px`,
                  '--pv-mr': `${mR}px`,
                  '--pv-ml': `${mL}px`,
                  '--pv-mt': `${mTop}px`,
                  '--pv-mt-page': `${twipsToPx(s.marginTop)}px`,
                } as React.CSSProperties
              }
            >
              <div
                className="pv-sheet"
                style={{
                  padding: `${mTop}px ${mR}px ${mBottom}px ${mL}px`,
                  ...(markupOn ? markupTransform : {}),
                }}
              >
                {drawPageBorder && (
                  <div
                    className={`pv-page-border${pageBorder.zOrder === 'back' ? ' pv-page-border-back' : ''}`}
                    aria-hidden="true"
                    style={{
                      top: pageBorder.sides.top?.insetPx ?? 0,
                      right: pageBorder.sides.right?.insetPx ?? 0,
                      bottom: pageBorder.sides.bottom?.insetPx ?? 0,
                      left: pageBorder.sides.left?.insetPx ?? 0,
                      borderTop: pageBorder.sides.top?.css,
                      borderRight: pageBorder.sides.right?.css,
                      borderBottom: pageBorder.sides.bottom?.css,
                      borderLeft: pageBorder.sides.left?.css,
                      boxShadow: pageBorder.boxShadow,
                    }}
                  >
                    {(['top', 'right', 'bottom', 'left'] as const).map((name) => {
                      const art = pageBorder.sides[name]?.art
                      return art ? (
                        <div
                          key={name}
                          className="page-border-art"
                          style={pageBorderArtStripStyle(name, art) as React.CSSProperties}
                        />
                      ) : null
                    })}
                  </div>
                )}
                {[
                  ...(watermarkDirty && pendingWatermark ? [pendingWatermark] : []),
                  ...(parts.headerImages ?? []).filter(
                    (img) =>
                      img.floating &&
                      !hfImageHangsOnPara(img) &&
                      !(watermarkDirty && (img.wordArt || img.watermark)),
                  ),
                ].map((img, k) => {

                  const pos = hfFloatPagePos(img, {
                    pageW,
                    pageH,
                    marginLeft: mL,
                    marginRight: mR,
                    marginTop: mTop,
                    marginBottom: mBottom,
                    headerDist: pageBox.headerDist,
                    sectMarginTop: twipsToPx(s.marginTop),
                    sectMarginBottom: twipsToPx(s.marginBottom),
                  })
                  return <FloatHfImg key={`wm${k}`} img={img} pos={pos} />
                })}
                {cellPageBoxes
                  .filter((b) => b.page === i)
                  .map((b, k) => (
                    <div
                      key={`cpb${k}`}
                      className="pv-cell-page-box"
                      aria-hidden="true"
                      style={{
                        left: b.fromPaperEdge ? b.offX : mL + b.offX,
                        top: b.fromPage ? b.offY : mTop + b.offY,

                        zIndex: b.behind ? -1 : 1,
                      }}
                      dangerouslySetInnerHTML={{ __html: b.html }}
                    />
                  ))}
                {relXPictures
                  .filter((b) => b.page === i)
                  .map((b, k) => (
                    <div
                      key={`rxp${k}`}
                      className="pv-cell-page-box"
                      aria-hidden="true"
                      style={{
                        left: b.fromPaperEdge ? b.offX : mL + b.offX,

                        top: Math.max(0, mTop + (slice.regions ? 0 : vOffset) + b.topY),
                        zIndex: b.behind ? -1 : 1,
                      }}
                      dangerouslySetInnerHTML={{ __html: b.html }}
                    />
                  ))}
                {(parts.footerImages ?? [])
                  .filter((img) => img.floating && !hfImageHangsOnPara(img))
                  .map((img, k) => {

                    const pos = hfFloatPagePos(img, {
                      pageW,
                      pageH,
                      marginLeft: mL,
                      marginRight: mR,
                      marginTop: mTop,
                      marginBottom: mBottom,
                      headerDist: pageBox.headerDist,
                      sectMarginTop: twipsToPx(s.marginTop),
                      sectMarginBottom: twipsToPx(s.marginBottom),
                      paraOriginY: pageH - pageBox.footerDist - footerReservedPx,
                    })
                    return <FloatHfImg key={`fwm${k}`} img={img} pos={pos} />
                  })}
                {/* image-only parts (logo headers) have a null text value but must still render */}
                {(parts.header || parts.headerImages?.some((img) => !img.floating)) && (
                  <HeaderFooterArea
                    kind="header"
                    value={parts.header ?? { text: '' }}
                    images={parts.headerImages?.filter(
                      (img) => !img.floating || hfImageHangsOnPara(img),
                    )}
                    readOnly
                    onCommit={() => {}}
                    pageNo={pageNoText}
                    pageTotal={slices.length}
                    sectionPages={sectionPages[i]}
                    style={
                      parts.headerColumnPx !== undefined
                        ? { width: parts.headerColumnPx }
                        : undefined
                    }
                    boxGeom={{ ...hfStripGeom(s, legacyBands), columnW: parts.headerColumnPx }}
                  />
                )}
                {slice.repeatHeader && !slice.regions && (

                  <div
                    className="pv-clip"
                    style={{ height: slice.repeatHeader.height + seamLift, marginTop: -seamLift }}
                  >
                    <div
                      className="pv-offset"
                      style={{
                        marginTop: -(slice.repeatHeader.top - seamLift),
                        width: wrapWOf(slice.section),
                      }}
                    >
                      <div
                        className="doc-page pv-content"
                        dangerouslySetInnerHTML={{
                          __html: cloneKids
                            ? prunedCloneHtml(
                                cloneKids,
                                slice.repeatHeader.top,
                                slice.repeatHeader.top + slice.repeatHeader.height,
                              )
                            : html,
                        }}
                      />
                    </div>
                  </div>
                )}
                {slice.regions ? (

                  slice.regions.map((region, ri) => {
                    const rSec = secs[Math.min(region.section, secs.length - 1)]
                    const rg = rSec
                      ? sectionColGeom(rSec)
                      : (colFlow ?? { cols: 1, colWidthPx: canvasContentW, gapPx: 0 })
                    const extent =
                      ri + 1 < slice.regions!.length
                        ? slice.regions![ri + 1].top - region.top
                        : undefined
                    const multi = rg.cols > 1
                    const rtl = multi && rSec != null && sectionBidi(rSec)
                    const geo = rg as Partial<{ widths: number[]; gaps: number[] }> & typeof rg

                    const widthOf = (ci: number) =>
                      multi ? (geo.widths?.[ci] ?? rg.colWidthPx) : undefined
                    const gapAfter = (ci: number) =>
                      multi && ci < region.columns.length - 1 ? (geo.gaps?.[ci] ?? rg.gapPx) : 0
                    return (
                      <div
                        key={ri}
                        className="pv-region"
                        style={{
                          ...(extent !== undefined ? { height: extent } : {}),

                          ...(rtl ? { flexDirection: 'row-reverse' as const } : {}),
                        }}
                      >
                        {region.columns.map((col, ci) => {

                          const tailWindow =
                            i === slices.length - 1 &&
                            ri === slice.regions!.length - 1 &&
                            ci === region.columns.length - 1 &&
                            vOffset <= 0.5
                          return (
                            <div
                              key={ci}
                              className="pv-col"
                              style={{
                                width: widthOf(ci),
                                ...(rtl
                                  ? { marginLeft: gapAfter(ci) }
                                  : { marginRight: gapAfter(ci) }),
                              }}
                            >
                              {col.repeatHeader && (
                                <div
                                  className="pv-clip"
                                  style={{ height: col.repeatHeader.height }}
                                >
                                  <div
                                    className="pv-offset"
                                    style={{
                                      marginTop: -col.repeatHeader.top,
                                      width: wrapWOf(region.section),
                                    }}
                                  >
                                    <div
                                      className="doc-page pv-content"
                                      dangerouslySetInnerHTML={{
                                        __html: cloneKids
                                          ? prunedCloneHtml(
                                              cloneKids,
                                              col.repeatHeader.top,
                                              col.repeatHeader.top + col.repeatHeader.height,
                                            )
                                          : html,
                                      }}
                                    />
                                  </div>
                                </div>
                              )}
                              <div
                                className="pv-clip"
                                style={{
                                  height: bodyWindowHeight(col, region.height, {
                                    full: tailWindow,
                                    hasNotes: notes.length > 0,
                                    seamExtend: 0,
                                  }),
                                }}
                              >
                                <div
                                  className="pv-offset"
                                  style={{ marginTop: -col.start, width: wrapWOf(region.section) }}
                                >
                                  <div
                                    className="doc-page pv-content"
                                    data-pv-body=""
                                    data-pv-win={col.start.toFixed(1)}
                                    dangerouslySetInnerHTML={{
                                      __html: cloneKids
                                        ? prunedCloneHtml(
                                            cloneKids,
                                            col.start,
                                            tailWindow ? col.start + region.height : col.end,
                                          )
                                        : html,
                                    }}
                                  />
                                </div>
                              </div>
                            </div>
                          )
                        })}
                      </div>
                    )
                  })
                ) : (
                  <div
                    className="pv-clip"
                    style={{

                      height:
                        openTop +
                        bodyLift +
                        bodyWindowHeight(slice, contentH, {
                          full: (i === slices.length - 1 && vOffset <= 0.5) || !!sectionVertical(s),
                          hasNotes: notes.length > 0,
                          seamExtend: seam.extend,
                        }),
                      ...(vOffset > 0.5 || openTop > 0 || bodyLift
                        ? { marginTop: (vOffset > 0.5 ? vOffset : 0) - openTop - bodyLift }
                        : {}),
                      ...(openTop > 0 ? { paddingTop: openTop } : {}),
                    }}
                  >
                    {/* the offset lives on a separate wrapper: print rules zero out .doc-page's margin;
                      width is fixed to the section's wrap width so the clone never reflows against the paper */}
                    <div
                      className="pv-offset"
                      style={{
                        marginTop: -(slice.start - bodyLift),
                        width: wrapWOf(slice.section),
                      }}
                    >
                      <div
                        className="doc-page pv-content"
                        data-pv-body=""
                        data-pv-win={slice.start.toFixed(1)}
                        dangerouslySetInnerHTML={{
                          __html: cloneKids
                            ? prunedCloneHtml(
                                cloneKids,
                                slice.start,

                                i === slices.length - 1 ? slice.start + contentH : slice.end,
                              )
                            : html,
                        }}
                      />
                    </div>
                  </div>
                )}
                {notes.length > 0 && (
                  <div
                    className="pv-footnotes"
                    style={{
                      left: mL,
                      width: pageW - mL - mR,
                      height: notesH,
                      ...(noteArea.top === null
                        ? { bottom: twipsToPx(s.marginBottom) }
                        : { top: noteArea.top }),
                    }}
                  >
                    {notes.map((n) => (

                      <div
                        key={n.id}
                        className={['pv-footnote', ...noteRowBox(n).classes].join(' ')}
                        style={{ minHeight: n.height, ...noteRowBox(n).style }}
                      >
                        {!n.noRefMark && <sup>{noteMarkText('footnote', n.no)}</sup>}
                        {n.richParas
                          ? n.richParas.map((para, pi) => (
                              <span key={pi}>
                                {pi > 0 && <br />}
                                {para.map((run, ri) => (
                                  <span
                                    key={ri}
                                    className={noteRunClass(run)}
                                    style={{
                                      fontWeight: run.bold ? 600 : undefined,
                                      fontStyle: run.italic ? 'italic' : undefined,
                                      textDecoration:
                                        [run.underline && 'underline', run.strike && 'line-through']
                                          .filter(Boolean)
                                          .join(' ') || undefined,
                                      color: run.color ? textColorValue(run.color) : undefined,
                                      fontSize: run.sizeHalfPoints
                                        ? `${run.sizeHalfPoints / 2}pt`
                                        : undefined,
                                      fontFamily: run.fontAscii
                                        ? cssFontFamily(run.fontAscii)
                                        : undefined,
                                      WebkitTextStroke: run.textOutline
                                        ? textOutlineCssValue(run.textOutline)
                                        : undefined,
                                      textTransform: run.caps === 'all' ? 'uppercase' : undefined,
                                      fontVariantCaps:
                                        run.caps === 'small' ? 'small-caps' : undefined,
                                    }}
                                  >
                                    {run.text}
                                  </span>
                                ))}
                              </span>
                            ))
                          : n.text}
                      </div>
                    ))}
                  </div>
                )}
                {(() => {

                  const rows = endnoteRows.filter(
                    (r) => r.top >= slice.start - 0.5 && r.top < slice.end - 0.5,
                  )
                  if (rows.length === 0) return null
                  return (
                    <div
                      className={`pv-endnotes${rows[0].withSeparator ? ' with-separator' : ''}`}
                      style={{
                        left: mL,
                        width: pageW - mL - mR,
                        top:
                          mTop +
                          (slice.regions ? 0 : vOffset) +
                          (slice.repeatHeader?.height ?? 0) +
                          (rows[0].top - slice.start) +
                          noteArea.endnoteShift,
                      }}
                    >
                      {rows.map(({ item: n, height, withSeparator }) => (
                        <div
                          key={n.id}
                          className={['pv-footnote', ...noteRowBox(n).classes].join(' ')}
                          style={{ minHeight: height, ...noteRowBox(n).style }}
                        >
                          {withSeparator && <div className="pv-endnote-separator" />}
                          {!n.noRefMark && <sup>{noteMarkText('endnote', n.no)}</sup>}
                          {n.richParas
                            ? n.richParas.map((para, pi) => (
                                <span key={pi}>
                                  {pi > 0 && <br />}
                                  {para.map((run, ri) => (
                                    <span
                                      key={ri}
                                      className={noteRunClass(run)}
                                      style={{
                                        fontWeight: run.bold ? 600 : undefined,
                                        fontStyle: run.italic ? 'italic' : undefined,
                                        textDecoration:
                                          [
                                            run.underline && 'underline',
                                            run.strike && 'line-through',
                                          ]
                                            .filter(Boolean)
                                            .join(' ') || undefined,
                                        color: run.color ? textColorValue(run.color) : undefined,
                                        fontSize: run.sizeHalfPoints
                                          ? `${run.sizeHalfPoints / 2}pt`
                                          : undefined,
                                        fontFamily: run.fontAscii
                                          ? cssFontFamily(run.fontAscii)
                                          : undefined,
                                        WebkitTextStroke: run.textOutline
                                          ? textOutlineCssValue(run.textOutline)
                                          : undefined,
                                        textTransform: run.caps === 'all' ? 'uppercase' : undefined,
                                        fontVariantCaps:
                                          run.caps === 'small' ? 'small-caps' : undefined,
                                      }}
                                    >
                                      {run.text}
                                    </span>
                                  ))}
                                </span>
                              ))
                            : n.text}
                        </div>
                      ))}
                    </div>
                  )
                })()}
                {(parts.footer || parts.footerImages?.some((img) => !img.floating)) && (
                  <HeaderFooterArea
                    kind="footer"
                    value={parts.footer ?? { text: '' }}
                    images={parts.footerImages?.filter(
                      (img) => !img.floating || hfImageHangsOnPara(img),
                    )}
                    readOnly
                    onCommit={() => {}}
                    pageNo={pageNoText}
                    pageTotal={slices.length}
                    sectionPages={sectionPages[i]}
                    style={
                      parts.footerColumnPx !== undefined
                        ? { width: parts.footerColumnPx }
                        : undefined
                    }
                    boxGeom={{ ...hfStripGeom(s, legacyBands), columnW: parts.footerColumnPx }}
                  />
                )}
                <div className="pv-pageno">{i + 1}</div>
              </div>
              {markupOn &&
                (() => {
                  const contentRight = pageW - mR
                  const bubbleLeft = contentRight + BUBBLE_ENTRY
                  const bubbleW = pageW + MARKUP_EXTRA_W - BUBBLE_RIGHT_PAD - bubbleLeft
                  const headerH = slice.repeatHeader?.height ?? 0

                  const sliceEnd =
                    i === slices.length - 1 && vOffset <= 0.5
                      ? Math.max(slice.end, slice.start + contentH - headerH)
                      : slice.end
                  const inPageTopOf = (sp: { top: number }): number | null => {
                    if (!slice.regions) {
                      if (sp.top < slice.start - 0.5 || sp.top >= sliceEnd - 0.5) return null
                      return mTop + vOffset + headerH + (sp.top - slice.start)
                    }
                    const base = slice.regions[0]?.top ?? slice.start
                    for (const region of slice.regions) {
                      for (const col of region.columns) {

                        const colEnd =
                          i === slices.length - 1 &&
                          region === slice.regions.at(-1) &&
                          col === region.columns.at(-1) &&
                          vOffset <= 0.5
                            ? Math.max(
                                col.end,
                                col.start + region.height - (col.repeatHeader?.height ?? 0),
                              )
                            : col.end
                        if (sp.top >= col.start - 0.5 && sp.top < colEnd - 0.5)
                          return (
                            mTop +
                            (region.top - base) +
                            (col.repeatHeader?.height ?? 0) +
                            (sp.top - col.start)
                          )
                      }
                    }
                    return null
                  }
                  type Item = Omit<BalloonItem, 'seq'> & {
                    kind: 'comment' | 'del' | 'fmt'
                    label: string
                    text: string

                    head?: { author: string; when: string }
                    endY: number

                    orderTop: number
                  }
                  const items: Item[] = []
                  let orderFloor = -Infinity
                  for (const sp of commentSpots) {
                    const anchorTop = inPageTopOf(sp)
                    if (anchorTop === null) continue
                    const root = commentById.get(sp.id)
                    const replies = (comments ?? []).filter((r) => r.parentId === sp.id)
                    const text = [root?.text ?? '', ...replies.map((r) => `${r.author}: ${r.text}`)]
                      .filter(Boolean)
                      .join('\n')

                    const label = `${t('appPvCommented')} [${root?.initials ?? ''}${sp.no}]: `
                    orderFloor = Math.max(orderFloor, anchorTop)
                    items.push({
                      key: `c${sp.id}`,
                      kind: 'comment',
                      label,
                      text,
                      anchorTop,
                      orderTop: orderFloor,
                      endX: sp.endX,
                      endY: sp.endY,

                      height: estimateBubbleHeight(label + text, bubbleW - 16),
                      sticky: true,
                    })
                  }
                  const revItems: Item[] = []
                  for (const sp of revSpots) {
                    const anchorTop = inPageTopOf(sp)
                    if (anchorTop === null) continue
                    const label = `${t(sp.kind === 'del' ? 'editorRevDeleted' : 'editorRevFormatted')}: `
                    const text =
                      sp.text.length > REV_TEXT_MAX ? `${sp.text.slice(0, REV_TEXT_MAX)}…` : sp.text
                    revItems.push({
                      key: sp.key,
                      kind: sp.kind,
                      label,
                      text,
                      head: {
                        author: sp.author || t('editorUnknownAuthor'),
                        when: revWhen(sp.date),
                      },
                      anchorTop,
                      orderTop: anchorTop,
                      endX: sp.endX,
                      endY: sp.endY,
                      height:
                        REV_LINE_H + estimateBubbleHeight(label + text, bubbleW - 12, REV_METRICS),
                      compactHeight: 2 * REV_LINE_H + REV_PAD_H,
                      sticky: false,
                    })
                  }
                  const placed = stackBalloons(
                    mergeBalloonLists(items, revItems),
                    mTop,
                    mTop + contentH,
                    (it) => (it.kind === 'comment' ? BUBBLE_STACK_GAP : REV_STACK_GAP),
                  )
                  return (
                    <div
                      className="pv-markup"
                      style={{
                        width: pageW + MARKUP_EXTRA_W,
                        height: pageH,
                        ...markupTransform,
                      }}
                    >
                      <div
                        className="pv-markup-band"
                        style={{
                          left: contentRight + MARKUP_BAND_GUTTER,
                          width: pageW + MARKUP_EXTRA_W - contentRight - MARKUP_BAND_GUTTER * 2,
                        }}
                      />
                      {placed.length > 0 && (
                        <svg
                          className="pv-comment-leaders"
                          width={pageW + MARKUP_EXTRA_W}
                          height={pageH}
                        >
                          {placed.map((p) => {

                            const endsHere =
                              !slice.regions &&
                              p.endY >= slice.start - 0.5 &&
                              p.endY < sliceEnd + 0.5
                            const ex = endsHere ? mL + p.endX : contentRight
                            const ey = endsHere
                              ? mTop + vOffset + headerH + (p.endY - slice.start)
                              : p.anchorTop + BUBBLE_LINE_H - 4
                            return (
                              <path
                                key={p.key}
                                className={p.kind === 'comment' ? undefined : 'pv-leader-rev'}
                                d={`M ${ex} ${ey} L ${contentRight + BUBBLE_ENTRY / 2} ${ey} L ${bubbleLeft} ${p.top + 10}`}
                              />
                            )
                          })}
                        </svg>
                      )}
                      {placed.map((p) => (
                        <div
                          key={p.key}
                          className={
                            p.kind === 'comment'
                              ? 'pv-comment-bubble'
                              : `pv-comment-bubble pv-rev-bubble${p.compact ? ' pv-rev-bubble-compact' : ''}`
                          }
                          style={{ left: bubbleLeft, top: p.top, width: bubbleW }}
                        >
                          {p.head && (
                            <div className="pv-rev-head">
                              <span className="pv-comment-label">{p.head.author}</span>
                              <span className="pv-rev-when">{p.head.when}</span>
                            </div>
                          )}
                          <div className="pv-rev-body">
                            <span className="pv-comment-label">{p.label}</span>
                            {p.text}
                          </div>
                        </div>
                      ))}
                    </div>
                  )
                })()}
            </div>
          )
        })}
      </div>
    </div>
  )
}
