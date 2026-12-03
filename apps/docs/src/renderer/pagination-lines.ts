import { rangeSlot } from './dom-range'
import { applyBlockMeta, lineLeadPx, unshiftRunRect } from './pagination-measure'
import { CapacityWindows, SortedYs } from './pagination-index'
import { blockInlineExtraPx } from './pagination-sections'
import {
  columnLineSplits,
  computeSectionedSlicesF2,
  insertParityBlanks,
  pageNoAfterOf,
  ROW_SEAM_TOL_PX,
  sectionFirstPages,
  type SliceResume,
} from './pagination-slices'
import type {
  BlockBox,
  BlockMetaOf,
  ColWrapRequest,
  ColWrapTable,
  PageSlice,
  RowCellBox,
  RowSplitPatch,
  SectionGeom,
  SliceOutputs,
  TableRowBox,
  LineBox,
} from './pagination-types'

const rowRange = rangeSlot()
const lineRange = rangeSlot()
const charRange = rangeSlot()
const anchorRange = rangeSlot()

export interface PassResume {

  prevSlices: PageSlice[]

  page: number

  block: number

  prevOut?: SliceOutputs
}

const PATCH_KEYS = [
  'rowFills',
  'rowSplits',
  'floatVShifts',
  'floatPullUps',
  'floatCarries',
  'floatFlows',
  'floatSplits',
  'oversizeClips',
] as const

export function carryStreamedSamples(
  blocks: BlockBox[],
  lastBlocks: BlockBox[],
  opts: { pending: boolean; dirty: number | null; lastPassChildCount: number },
): number {
  if (!opts.pending || lastBlocks.length === 0) return 0
  if (opts.dirty === null || opts.dirty < opts.lastPassChildCount) return 0
  const n = Math.min(blocks.length, lastBlocks.length)
  let carried = 0
  for (let i = 0; i < n; i++) {
    const b = blocks[i]
    const p = lastBlocks[i]

    if (!b.el || b.el !== p.el) break
    if (Math.abs(b.height - p.height) > 0.01) continue
    if ((b.spaceAfterPx ?? 0) !== (p.spaceAfterPx ?? 0)) continue
    if ((b.widthPx ?? -1) !== (p.widthPx ?? -1)) continue
    if (p.lineBoxes) b.lineBoxes = p.lineBoxes
    if (p.tableRows) {
      b.tableRows = p.tableRows

      if (p.tableRows.every((r) => r.keepNext)) b.keepNext = true
    }
    if (p.lineLeadPx !== undefined) b.lineLeadPx = p.lineLeadPx
    if (p.colWraps) b.colWraps = p.colWraps
    if (p.oversizeLineH !== undefined) b.oversizeLineH = p.oversizeLineH
    if (p.lineBoxes || p.tableRows) carried++
  }
  return carried
}

export function sliceWithLineSplit(
  blocks: BlockBox[],
  geoms: SectionGeom[],
  totalHeight: number,
  zoomFactor: number,
  metaOf?: BlockMetaOf,
  out?: SliceOutputs,
  resume?: PassResume,
): PageSlice[] {
  applyBlockMeta(blocks, metaOf, zoomFactor)
  const outs: SliceOutputs = out ?? {}
  outs.colWrapRequests ??= []
  outs.lineRequests ??= new Set()
  const prefix = resume ? resume.prevSlices.slice(0, resume.page) : []
  const run = resume ? blocks.slice(resume.block) : blocks
  const seed = resume ? resumeSeed(resume.prevSlices, resume.page, geoms) : undefined
  let slices = prefix.concat(computeSectionedSlicesF2(run, geoms, totalHeight, outs, seed))

  const maxPasses = Math.max(3, Math.min(24, slices.length))
  outs.iterations = 1
  outs.iterationsCapped = true
  outs.fillMs = 0
  outs.sliceRunMs = 0
  sigMemo = new Map()
  try {
    for (let i = 0; i < maxPasses; i++) {
      const t0 = performance.now()
      const changed = fillLineBoxes(run, geoms, zoomFactor, slices, metaOf, outs.lineRequests)
      const wrapped = fillColWraps(run, colWrapRequestsOf(run, slices, geoms, outs), zoomFactor)
      outs.fillMs += performance.now() - t0
      if (!changed && !wrapped) {
        outs.iterationsCapped = false
        break
      }
      const t1 = performance.now()
      slices = prefix.concat(computeSectionedSlicesF2(run, geoms, totalHeight, outs, seed))
      outs.sliceRunMs += performance.now() - t1
      outs.iterations++
    }
  } finally {
    sigMemo = null
  }
  if (resume?.prevOut) keepPatchesAbove(outs, resume.prevOut, resume.prevSlices[resume.page].start)
  outs.preParity = slices
  return insertParityBlanks(slices, geoms)
}

export function isResumePage(prev: PageSlice[], page: number): boolean {
  const p = prev[page]
  if (page < 1 || !p || p.end <= p.start + 0.01) return false
  if (prev[page - 1].start >= p.start - 0.5) return false
  return !p.repeatHeader && !p.liftTop
}

function resumeSeed(prev: PageSlice[], page: number, geoms: SectionGeom[]): SliceResume {
  const p = prev[page]
  const continued = !!p.continuedSection
  const geomOf = (s: number) => geoms[Math.max(0, Math.min(s, geoms.length - 1))]
  let pageNo = 0
  for (let i = 0; i <= page; i++) {
    pageNo = pageNoAfterOf(geomOf, pageNo, i > 0 ? prev[i - 1].section : -1, prev[i].section)
  }
  return {
    y: p.start,
    section: p.section,
    firstOfSection: !continued && (page === 0 || prev[page - 1].section !== p.section),
    continued,
    pageNo,
  }
}

function keepPatchesAbove(outs: SliceOutputs, prev: SliceOutputs, y: number): void {
  type Patches = Record<string, Array<{ blockTop: number }> | undefined>
  const o = outs as Patches
  const p = prev as Patches
  for (const key of PATCH_KEYS) {
    const kept = p[key]?.filter((patch) => patch.blockTop < y - 0.5)
    if (kept?.length) o[key] = [...kept, ...(o[key] ?? [])]
  }
}

function colWrapRequestsOf(
  blocks: BlockBox[],
  slices: PageSlice[],
  geoms: SectionGeom[],
  out: SliceOutputs,
): ColWrapRequest[] {
  const reqs = [...(out.colWrapRequests ?? [])]
  const colWidthsOf = (s: number) => geoms[Math.max(0, Math.min(s, geoms.length - 1))]?.colWidths
  for (const sp of columnLineSplits(blocks, slices, colWidthsOf)) {
    if (sp.tailBottom !== undefined) continue
    reqs.push({
      blockTop: blocks[sp.bi].top,
      headWidthPx: sp.headWidthPx,
      tailWidthPx: sp.tailWidthPx,
    })
  }
  return reqs
}

const colWrapCache = new WeakMap<HTMLElement, { sig: string; tables: ColWrapTable[] }>()

function colWrapSig(el: HTMLElement, zoomFactor: number): string {
  const cs = getComputedStyle(el)
  const props = [
    cs.fontFamily,
    cs.fontSize,
    cs.lineHeight,
    cs.textIndent,
    cs.textAlign,
    cs.letterSpacing,
    cs.wordSpacing,
    cs.paddingLeft,
    cs.paddingRight,
    cs.paddingTop,
    cs.paddingBottom,
    cs.marginLeft,
    cs.marginRight,
    cs.direction,
  ].join('|')
  let h = 5381
  for (const n of Array.from(el.childNodes)) {
    if (
      n instanceof Element &&
      (n.classList.contains('doc-col-split-float') || n.classList.contains('page-gap'))
    )
      continue
    const text = n instanceof Element ? n.outerHTML : (n.textContent ?? '')
    for (let i = 0; i < text.length; i++) h = ((h << 5) + h + text.charCodeAt(i)) | 0
  }
  return `${lineSampleFontEpoch}:${Math.round(zoomFactor * 1000)}:${props}:${h}`
}

const sameWraps = (t: { headWidthPx: number; tailWidthPx: number }, r: ColWrapRequest) =>
  Math.abs(t.headWidthPx - r.headWidthPx) < 0.5 && Math.abs(t.tailWidthPx - r.tailWidthPx) < 0.5

export function fillColWraps(
  blocks: BlockBox[],
  requests: ColWrapRequest[],
  zoomFactor: number,
  probe: typeof probeColWrap = probeColWrap,
): boolean {
  let changed = false
  for (const req of requests) {
    const b = blocks.find((x) => x.el && Math.abs(x.top - req.blockTop) < 0.5)
    if (!b?.el) continue
    if (b.colWraps?.some((t) => sameWraps(t, req))) continue
    const sig = colWrapSig(b.el, zoomFactor)
    let entry = colWrapCache.get(b.el)
    if (!entry || entry.sig !== sig) {
      entry = { sig, tables: [] }
      colWrapCache.set(b.el, entry)
    }
    let table = entry.tables.find((t) => sameWraps(t, req))
    if (!table) {
      const probed = probe(b.el, req.headWidthPx, req.tailWidthPx, zoomFactor)
      if (!probed) continue
      table = probed
      entry.tables.push(table)
    }
    b.colWraps = [...(b.colWraps ?? []), table]
    changed = true
  }
  return changed
}

function probeHost(pm: HTMLElement): HTMLElement | null {
  const parent = pm.parentElement
  if (!parent) return null
  const wrap = document.createElement('div')
  wrap.className = `${pm.className} measuring-columns doc-col-probe`
  const style = pm.getAttribute('style')
  if (style) wrap.setAttribute('style', style)
  const dir = pm.getAttribute('dir')
  if (dir) wrap.setAttribute('dir', dir)
  wrap.setAttribute('aria-hidden', 'true')
  Object.assign(wrap.style, {
    position: 'absolute',
    left: '0',
    top: '0',
    boxSizing: 'border-box',
    width: `${pm.offsetWidth}px`,
    height: '0',
    overflow: 'hidden',
    visibility: 'hidden',
    pointerEvents: 'none',
    columnCount: 'auto',
  })
  parent.appendChild(wrap)
  return wrap
}

export function splitFloatStyle(
  floatPx: number,
  heightPx: number,
  insetPx: number,
  rtl: boolean | undefined,
): string {
  const r = (n: number) => Math.round(n * 100) / 100
  return `float:${rtl ? 'left' : 'right'};width:${r(floatPx)}px;height:${r(heightPx)}px;shape-outside:inset(${r(insetPx)}px 0 0 0)`
}

const PROBE_FLOAT_H = 1e5

export function probeColWrap(
  el: HTMLElement,
  headWidthPx: number,
  tailWidthPx: number,
  zoomFactor: number,
): ColWrapTable | null {
  const pm = el.parentElement
  if (!pm) return null
  const rtl = getComputedStyle(el).direction === 'rtl'
  const wrap = probeHost(pm)
  if (!wrap) return null
  try {
    const clone = el.cloneNode(true) as HTMLElement
    clone.removeAttribute('data-col-patch')
    clone.removeAttribute('data-idx')
    for (const g of Array.from(
      clone.querySelectorAll('.page-gap, .page-gap-inline, .page-float-host, .doc-col-split-float'),
    ))
      g.remove()
    clone.classList.add('doc-col-block')
    const wide = Math.max(headWidthPx, tailWidthPx)
    clone.style.setProperty('--col-w', `${Math.max(0, wide - blockInlineExtraPx(el))}px`)
    const fl = document.createElement('span')
    fl.className = 'doc-col-split-float'
    clone.insertBefore(fl, clone.firstChild)
    wrap.appendChild(clone)
    const cs = getComputedStyle(clone)
    const padTop = (parseFloat(cs.paddingTop) || 0) + (parseFloat(cs.borderTopWidth) || 0)
    const padBottom = (parseFloat(cs.paddingBottom) || 0) + (parseFloat(cs.borderBottomWidth) || 0)
    const contentBottom = () => clone.getBoundingClientRect().height / zoomFactor - padBottom
    const headNarrow = headWidthPx < tailWidthPx
    const floatPx = Math.abs(headWidthPx - tailWidthPx)
    const setFloat = (heightPx: number, insetPx: number) => {
      fl.style.cssText = splitFloatStyle(floatPx, heightPx, insetPx, rtl)
    }
    setFloat(headNarrow ? PROBE_FLOAT_H : 0, 0)
    const headLines = domLineRects(clone, zoomFactor)
    const n = headLines.length
    if (n === 0) return null
    const bounds = lineBreakBoundaries(headLines)
    if (bounds.length !== n - 1) return null
    const headH = [0, ...bounds, contentBottom()]

    const shapeY = headH.map((_, k) =>
      k === 0 ? 0 : k === n ? headH[n] : headNarrow ? headLines[k - 1].bottom : headLines[k].offset,
    )
    const tailH: number[] = new Array(n + 1).fill(0)
    const tailBottom: number[] = new Array(n + 1).fill(headH[n])
    for (let k = 0; k < n; k++) {
      const at = Math.max(shapeY[k] - padTop, 0)
      if (headNarrow) setFloat(at, 0)
      else setFloat(PROBE_FLOAT_H, at)
      const bottom = contentBottom()
      tailBottom[k] = bottom
      tailH[k] = Math.max(bottom - headH[k], 0)
    }
    return { headWidthPx, tailWidthPx, n, headH, tailH, tailBottom, shapeY }
  } finally {
    wrap.remove()
  }
}

const lineSampleCache = new WeakMap<
  HTMLElement,
  {
    sig: string
    boundaries?: number[]
    rows?: TableRowBox[]
    soleLineBottom?: number
    soleLineTop?: number
  }
>()

let lineSampleFontEpoch = 0

export function bumpLineSampleFontEpoch(): void {
  lineSampleFontEpoch++
}

let sigMemo: Map<HTMLElement, string> | null = null

function lineSampleSig(el: HTMLElement, textH: number): string {
  const memoKey = Math.round(textH * 4)
  const memoHit = sigMemo?.get(el)
  if (memoHit && memoHit.startsWith(`${memoKey}:`)) return memoHit.slice(memoHit.indexOf(':') + 1)
  const sig = computeLineSampleSig(el, textH)
  sigMemo?.set(el, `${memoKey}:${sig}`)
  return sig
}

function computeLineSampleSig(el: HTMLElement, textH: number): string {

  const text = el.textContent ?? ''
  let h = 5381
  for (let i = 0; i < text.length; i++) h = ((h << 5) + h + text.charCodeAt(i)) | 0

  const w = el.getBoundingClientRect().width
  const nodes = el.getElementsByTagName('*').length

  let js = 0
  for (const sp of el.querySelectorAll<HTMLElement>('.doc-jshrink')) {
    const per = Math.round((parseFloat(sp.style.wordSpacing) || 0) * -100)
    js = (js * 33 + per + (sp.textContent?.length ?? 0)) | 0
  }
  return `${lineSampleFontEpoch}:${Math.round(textH * 4)}:${Math.round(w * 4)}:${nodes}:${h}:${js}`
}

export function fillLineBoxes(
  blocks: BlockBox[],
  geoms: SectionGeom[],
  zoomFactor: number,
  slices?: PageSlice[],
  metaOf?: BlockMetaOf,
  requested?: Set<BlockBox>,
): boolean {
  const geomOf = (s: number) => geoms[Math.max(0, Math.min(s, geoms.length - 1))]

  const breaks: number[] = []

  const windows: Array<{ start: number; end: number; cap: number }> = []
  ;(slices ?? []).forEach((s, i) => {
    if (i > 0) breaks.push(s.start)
    for (const r of s.regions ?? []) {
      for (const c of r.columns) {
        if (c.start > 0.5) breaks.push(c.start)
        windows.push({ start: c.start, end: c.end, cap: r.height })
      }
    }
  })
  const firsts = sectionFirstPages(slices ?? [])
  slices?.forEach((s, si) => {
    if (!firsts[si]) return
    const fc = geomOf(s.section)?.firstContentHeight
    if (fc !== undefined) windows.push({ start: s.start, end: s.end, cap: fc })
  })
  const capWindows = new CapacityWindows(windows)
  const breakYs = new SortedYs(breaks)
  let changed = false
  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i]
    if (!block.el || block.lineBoxes || block.tableRows) continue

    if (
      block.el.classList.contains('doc-protected-textboxes') ||
      block.el.classList.contains('img-wrap-band')
    )
      continue
    const contentH = geomOf(block.section ?? 0)?.contentHeight ?? 0
    if (contentH <= 0) continue
    const bottom = block.top + block.height
    const crossing = breakYs.hasBetween(block.top, bottom)
    const atPageTop = breakYs.hasNear(block.top, 0.5)

    const capH = capWindows.capAt(block.top, contentH)

    const clipMarked = block.el.dataset.oversizeClip !== undefined
    if (
      !clipMarked &&
      block.height <= capH &&
      !crossing &&
      !atPageTop &&
      !requested?.has(block) &&

      !block.innerBreaks?.length &&

      !block.hasCellBreak &&

      !(i > 0 && blocks[i - 1].keepNext && !block.keepNext)
    )
      continue
    if (block.lineLeadPx === undefined) {
      block.lineLeadPx = lineLeadPx(block.el)
      if (block.lineLeadPx > 0.5) changed = true
    }

    // images still fall through for the oversize-clip flag.
    if (!clipMarked && block.el.classList.contains('doc-protected-image') && block.height <= capH)
      continue

    const textH =
      block.height -
      (block.spaceAfterPx ?? 0) -
      (block.spaceBeforePx ?? 0) -
      (block.footnoteExtraPx ?? 0)
    const sig = lineSampleSig(block.el, textH)
    const cached = lineSampleCache.get(block.el)
    const hit = cached?.sig === sig ? cached : null

    if (block.el.querySelector('tr')) {

      const rows = hit?.rows
        ? hit.rows.map((r) => ({ ...r }))
        : domTableRows(block.el, textH, zoomFactor)
      if (!hit?.rows) lineSampleCache.set(block.el, { sig, rows: rows.map((r) => ({ ...r })) })
      if (block.rowPlan) {

        rows.forEach((r, i) => {
          const rp = block.rowPlan![i]
          if (!rp) return
          r.isHeader = rp.isHeader
          r.cantSplit = rp.cantSplit
          if (rp.keepNext) r.keepNext = true
          if (rp.minHPt !== undefined) r.minHPx = (rp.minHPt * 96) / 72
        })
      } else overlayLiveRowFlags(block.el, rows)
      if (rows.length > 0) {
        const flags =
          block.rowPlan || block.docxIndex === undefined
            ? undefined
            : metaOf?.(block.docxIndex)?.tableRowFlags
        if (flags)
          rows.forEach((r, i) => {

            if (r.isHeader === undefined && flags[i]?.isHeader) r.isHeader = true
            if (r.cantSplit === undefined && flags[i]?.cantSplit) r.cantSplit = true
            if (flags[i]?.keepNext) r.keepNext = true
            if (flags[i]?.minHPx) r.minHPx = flags[i].minHPx
          })

        if (rows.every((r) => r.keepNext)) block.keepNext = true
        const bands =
          block.docxIndex !== undefined ? metaOf?.(block.docxIndex)?.footnoteBands : undefined
        if (bands) applyRowNotes(block.el, rows, bands)
        block.tableRows = rows
        changed = true
      }
      continue
    }

    let boundaries: number[]
    let soleLineBottom: number | undefined
    let soleLineTop: number
    if (hit?.boundaries) {
      boundaries = [...hit.boundaries]
      soleLineBottom = hit.soleLineBottom
      soleLineTop = hit.soleLineTop ?? 0
    } else {
      const lines = domLineRects(block.el, zoomFactor)
      boundaries = lineBreakBoundaries(lines)
      soleLineBottom = lines.length === 1 ? lines[0].bottom : undefined
      soleLineTop = lines.length === 1 ? lines[0].offset : 0
      lineSampleCache.set(block.el, {
        sig,
        boundaries: [...boundaries],
        ...(soleLineBottom !== undefined ? { soleLineBottom, soleLineTop } : {}),
      })
    }

    if (boundaries.length === 0 && soleLineBottom !== undefined) {
      const replaced = replacedSoleLine(block.el)
      const overCap = !replaced
        ? soleLineBottom - soleLineTop > capH + 0.5
        : clipMarked
          ? soleLineBottom > capH - 0.01
          : soleLineBottom > capH + 0.5 || block.height - (block.spaceAfterPx ?? 0) > capH + 0.01
      if (overCap) {
        if (block.oversizeLineH !== soleLineBottom) {
          block.oversizeLineH = soleLineBottom
          changed = true
        }
        continue
      }

      if (!replaced && soleLineTop > 0.5 && block.height > contentH) {
        const boxes = tileBoxes([soleLineTop], textH)
        boxes[0].lead = true
        block.lineBoxes = boxes
        changed = true
        continue
      }
    }
    if (boundaries.length === 0 && block.height > contentH) {

      for (let y = contentH; y < block.height - 1; y += contentH) boundaries.push(y)
    }

    for (const y of block.innerBreaks ?? []) {
      if (y > 0.5 && y < textH - 0.5 && (boundaries.length === 0 || y < boundaries[0] - 1.5))
        boundaries.unshift(y)
    }
    if (boundaries.length > 0) {
      block.lineBoxes = tileBoxes(boundaries, textH)
      changed = true
    }
  }
  return changed
}

function replacedSoleLine(el: HTMLElement): boolean {
  if (el.classList.contains('doc-protected-image') || el.classList.contains('doc-protected-chart'))
    return true
  return el.querySelector('img') !== null && !(el.textContent ?? '').trim()
}

function tileBoxes(boundaries: number[], blockHeight: number): LineBox[] {
  const tops = [0, ...boundaries.filter((b) => b > 0.5 && b < blockHeight)]
  return tops.map((top, i) => ({
    offsetInBlock: top,
    height: (i + 1 < tops.length ? tops[i + 1] : blockHeight) - top,
  }))
}

export function outerTableRows(el: HTMLElement): HTMLElement[] {
  return Array.from(el.querySelectorAll<HTMLElement>('tr')).filter(
    (tr) =>
      !tr.closest('.doc-nested-table') &&
      !tr.classList.contains('page-gap') &&
      !tr.classList.contains('page-repeat-header'),
  )
}

export function rowSplitCss(
  splits: RowSplitPatch[],
  blocks: BlockBox[],
  slices: Array<{ start: number }>,
): string {
  const root = blocks[0]?.el?.parentElement
  for (const el of root?.querySelectorAll('[data-pv-split]') ?? [])
    el.removeAttribute('data-pv-split')
  const pageOf = (y: number) => {
    let pg = 0
    while (pg + 1 < slices.length && slices[pg + 1].start <= y + ROW_SEAM_TOL_PX) pg++
    return pg
  }
  const px = (v: number) => `${v.toFixed(1)}px`
  const out: string[] = []
  splits.forEach((split, n) => {

    let tr: HTMLElement | undefined
    for (const b of blocks) {
      if (!b.el || Math.abs(b.top - split.blockTop) >= 0.5) continue
      tr = outerTableRows(b.el)[split.row]
      if (tr) break
    }
    if (!tr) return
    tr.dataset.pvSplit = String(n)
    for (const r of split.rules) {
      const decl =
        r.dy !== undefined
          ? `transform:translateY(${px(r.dy)})`
          : r.clipTop !== undefined || r.clipBottom !== undefined
            ? `clip-path:inset(${px(r.clipTop ?? 0)} 0 ${px(r.clipBottom ?? 0)} 0)`
            : 'visibility:hidden'
      out.push(
        `.pv-page[data-pv-page="${pageOf(r.from)}"] .pv-content tr[data-pv-split="${n}"] > :nth-child(${r.cell + 1}) > :nth-child(${r.tail ? 'n+' : ''}${r.child + 1}){${decl}}`,
      )
    }
  })
  return out.join('\n')
}

export function applyRowNotes(
  el: HTMLElement,
  rows: TableRowBox[],
  bands: Array<{ heightPx: number }>,
): void {
  const refs = Array.from(
    el.querySelectorAll('sup.doc-note-ref[data-note-kind="footnote"]'),
  ).filter((ref) => !ref.closest('.page-gap, .page-float-host, .page-repeat-header'))
  if (refs.length !== bands.length) return
  const trs = outerTableRows(el)
  refs.forEach((ref, i) => {
    const ri = trs.findIndex((tr) => tr.contains(ref))
    if (ri >= 0 && rows[ri]) rows[ri].notesPx = (rows[ri].notesPx ?? 0) + bands[i].heightPx
  })
}

export function overlayLiveRowFlags(el: HTMLElement, rows: TableRowBox[]): void {
  const trs = outerTableRows(el)
  rows.forEach((row, i) => {
    const tr = trs[i]
    if (!tr) return
    if (tr.hasAttribute('data-repeat-header'))
      row.isHeader = tr.getAttribute('data-repeat-header') === '1'
    if (tr.hasAttribute('data-cant-split'))
      row.cantSplit = tr.getAttribute('data-cant-split') === '1'
  })
}

export function indexedRowBoxes(rowTops: number[], blockHeight: number): LineBox[] {
  const tops: number[] = []
  for (let i = 0; i < rowTops.length; i++) {
    const prev = i === 0 ? 0 : tops[i - 1]
    tops.push(i === 0 ? 0 : Math.min(Math.max(rowTops[i], prev), blockHeight))
  }
  if (tops.length === 0) tops.push(0)
  return tops.map((top, i) => ({
    offsetInBlock: top,
    height: (i + 1 < tops.length ? tops[i + 1] : blockHeight) - top,
  }))
}

function domTableRows(el: HTMLElement, blockHeight: number, zoomFactor: number): TableRowBox[] {
  const gaps = Array.from(el.querySelectorAll('.page-gap-inline')).map((g) =>
    g.getBoundingClientRect(),
  )
  const gapAbove = (top: number) => gaps.reduce((s, g) => (g.top <= top ? s + g.height : s), 0)
  const elTop = el.getBoundingClientRect().top
  const trs = outerTableRows(el)
  const tops = trs.map((tr) => {
    const trTop = tr.getBoundingClientRect().top
    return (trTop - elTop - gapAbove(trTop)) / zoomFactor
  })
  return indexedRowBoxes(tops, blockHeight).map((b, i) => {
    if (!trs[i]) return { height: b.height }
    const { cuts, contentBottom, cells, forcedCuts } = rowCutYs(
      trs[i],
      b.offsetInBlock,
      b.height,
      elTop,
      gapAbove,
      zoomFactor,
    )
    const splitExtra = parseFloat(trs[i].dataset.splitExtra ?? '')
    return {
      height: b.height,
      contentBottom,
      ...(trs[i].hasAttribute('data-repeat-header')
        ? { isHeader: trs[i].getAttribute('data-repeat-header') === '1' }
        : {}),
      ...(trs[i].hasAttribute('data-cant-split')
        ? { cantSplit: trs[i].getAttribute('data-cant-split') === '1' }
        : {}),
      ...(cuts.length > 0 ? { cutYs: cuts } : {}),
      ...(forcedCuts && forcedCuts.length > 0 ? { forcedCuts } : {}),
      ...(cells ? { cells } : {}),
      ...(splitExtra > 0 ? { splitExtra } : {}),
    }
  })
}

const PARA_SELECTOR = 'p, h1, h2, h3, h4, h5, h6, .doc-li'

export function forcedCutYs(
  breaks: ReadonlyArray<{ rect: DOMRect }>,
  elTop: number,
  rowTop: number,
  gapAbove: (top: number) => number,
  zoomFactor: number,
): number[] {
  const out: number[] = []
  for (const { rect } of breaks) {

    out.push((rect.top - elTop - gapAbove(rect.top)) / zoomFactor - rowTop)
  }
  return out
}

function rowCutYs(
  tr: Element,
  rowTop: number,
  rowHeight: number,
  elTop: number,
  gapAbove: (top: number) => number,
  zoomFactor: number,
): { cuts: number[]; contentBottom: number; cells?: RowCellBox[]; forcedCuts?: number[] } {
  const cells = Array.from(tr.children).filter((c) => c.tagName === 'TD' || c.tagName === 'TH')
  const range = rowRange()
  const cellBands: Array<Array<[number, number]>> = []
  const paraBands: Array<Array<[number, number]>> = []
  const cellBoxes: RowCellBox[] = []

  const forcedCuts = forcedCutYs(
    [...tr.querySelectorAll('p.page-break-before')].map((p) => ({
      rect: p.getBoundingClientRect(),
    })),
    elTop,
    rowTop,
    gapAbove,
    zoomFactor,
  )

  let cellsOk =
    cells.length >= 2 && !tr.querySelector(':scope > * > .cell-clip, :scope > * > .cell-vert')
  let paraSeq = 0
  for (const cell of cells) {
    const bands: Array<[number, number]> = []
    const byPara = new Map<Element, Array<[number, number]>>()
    const paraIds = new Map<Element, number>()
    const entries: Array<{ band: [number, number]; child: number; para: number }> = []
    const toBand = (r: DOMRect): [number, number] => [
      (r.top - elTop - gapAbove(r.top)) / zoomFactor - rowTop,
      (r.bottom - elTop - gapAbove(r.bottom)) / zoomFactor - rowTop,
    ]
    const childIndexOf = (node: Node | null): number => {
      let e: Node | null = node
      while (e && e.parentNode !== cell) e = e.parentNode
      return e ? Array.prototype.indexOf.call(cell.children, e) : -1
    }
    const paraIdOf = (para: Element | null, child: number) => {
      if (!para) return -1 - child
      let id = paraIds.get(para)
      if (id === undefined) {
        id = paraSeq++
        paraIds.set(para, id)
      }
      return id
    }
    const addEntry = (band: [number, number], node: Node, para: Element | null) => {
      const child = childIndexOf(node)
      if (child < 0) cellsOk = false
      else entries.push({ band, child, para: paraIdOf(para, child) })
    }
    const walker = document.createTreeWalker(cell, NodeFilter.SHOW_TEXT)
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const parent = n.parentElement
      if (parent?.closest('.page-gap, .page-float-host')) continue
      const para = parent?.closest(PARA_SELECTOR) ?? null
      range.selectNodeContents(n)
      for (const r of range.getClientRects()) {
        if (r.height <= 0 || r.width <= 0) continue
        const band = toBand(unshiftRunRect(r, n, zoomFactor))
        bands.push(band)
        addEntry(band, n, para)
        if (para) {
          const list = byPara.get(para) ?? []
          list.push(band)
          byPara.set(para, list)
        }
      }
    }
    for (const obj of cell.querySelectorAll('img, svg, canvas')) {

      if (obj.closest('.page-gap, .page-float-host')) continue
      const r = obj.getBoundingClientRect()
      if (r.height > 0 && r.width > 0) {
        const band = toBand(r)
        bands.push(band)
        addEntry(band, obj, obj.closest(PARA_SELECTOR))
      }
    }

    const contentB = bands.reduce((m, [, b]) => Math.max(m, b), -Infinity)
    for (const para of cell.querySelectorAll(PARA_SELECTOR)) {
      if (byPara.has(para) || para.closest('.page-gap, .page-float-host')) continue
      if (para.textContent?.trim() || para.querySelector('img, svg, canvas')) continue
      const r = para.getBoundingClientRect()
      if (r.height <= 0 || r.width <= 0) continue
      const band = toBand(r)
      if (band[0] >= contentB - 0.5) continue
      bands.push(band)
      byPara.set(para, [band])
      addEntry(band, para, para)
    }
    if (bands.length > 0) cellBands.push(bands)
    for (const list of byPara.values()) paraBands.push(list)
    if (cellsOk) cellBoxes.push(cellBoxOf(cell as HTMLElement, entries, zoomFactor, toBand))
  }
  const contentBottom = cellBands.reduce(
    (max, bands) => bands.reduce((m, [, b]) => Math.max(m, b), max),
    0,
  )

  const hasCells = cellsOk && cellBoxes.some((c) => c.lines.length > 0)
  return {
    cuts: cellCutYs(cellBands, rowHeight, paraBands, hasCells ? [] : forcedCuts),
    ...(forcedCuts.length > 0 ? { forcedCuts } : {}),
    contentBottom,
    ...(hasCells ? { cells: cellBoxes } : {}),
  }
}

function cellBoxOf(
  cell: HTMLElement,
  entries: Array<{ band: [number, number]; child: number; para: number }>,
  zoomFactor: number,
  toBand: (r: DOMRect) => [number, number],
): RowCellBox {
  const va = cell.style.verticalAlign
  let alignDy = 0
  let alignFrac = 0
  const first = cell.firstElementChild
  if ((va === 'middle' || va === 'bottom') && first && entries.length > 0) {
    alignFrac = va === 'middle' ? 0.5 : 1

    const cs = getComputedStyle(cell)
    const off =
      (first.getBoundingClientRect().top - cell.getBoundingClientRect().top) / zoomFactor -
      (parseFloat(getComputedStyle(first).marginTop) || 0) -
      (parseFloat(cs.paddingTop) || 0) -
      (parseFloat(cs.borderTopWidth) || 0)
    alignDy = Math.max(0, off)
  }
  const shifted = alignDy
    ? entries.map((e) => ({
        ...e,
        band: [e.band[0] - alignDy, e.band[1] - alignDy] as [number, number],
      }))
    : entries
  const childBox = Array.from(cell.children, (ch): [number, number] => {
    const [t, b] = toBand(ch.getBoundingClientRect())
    return [t - alignDy, b - alignDy]
  })

  const childAfter = Array.from(
    cell.children,
    (ch) => parseFloat(getComputedStyle(ch).marginBottom) || 0,
  )
  const childBefore = Array.from(cell.children, (ch, i) =>
    i > 0 && cell.children[i - 1].classList.contains('sp-auto-a')
      ? 0
      : parseFloat(getComputedStyle(ch).marginTop) || 0,
  )
  return { ...cellLinesOf(shifted), childBox, childAfter, childBefore, alignDy, alignFrac }
}

export function cellLinesOf(
  entries: Array<{ band: [number, number]; child: number; para: number }>,
): Pick<RowCellBox, 'lines' | 'childOf' | 'paraOf'> {
  const sorted = [...entries].sort((a, b) => a.band[0] - b.band[0])
  const lines: Array<[number, number]> = []
  const childOf: number[] = []
  const paraOf: number[] = []
  for (const e of sorted) {
    const [top, bottom] = e.band
    const last = lines[lines.length - 1]
    const overlap = last ? last[1] - top : 0
    const minH = last ? Math.min(last[1] - last[0], bottom - top) : 0
    if (last && overlap > 1 && overlap > 0.4 * minH) last[1] = Math.max(last[1], bottom)
    else {
      lines.push([top, bottom])
      childOf.push(e.child)
      paraOf.push(e.para)
    }
  }
  return { lines, childOf, paraOf }
}

function clusterLineBands(bands: Array<[number, number]>): Array<[number, number]> {
  const sorted = [...bands].sort((a, b) => a[0] - b[0])
  const lines: Array<[number, number]> = []
  for (const [top, bottom] of sorted) {
    const last = lines[lines.length - 1]
    const overlap = last ? last[1] - top : 0
    const minH = last ? Math.min(last[1] - last[0], bottom - top) : 0
    if (last && overlap > 1 && overlap > 0.4 * minH) last[1] = Math.max(last[1], bottom)
    else lines.push([top, bottom])
  }
  return lines
}

export function cellCutYs(
  cellBands: Array<Array<[number, number]>>,
  rowHeight: number,
  paraBands?: Array<Array<[number, number]>>,
  forcedCuts: readonly number[] = [],
): number[] {
  const cellLines = cellBands.map(clusterLineBands)
  const paraLines = (paraBands ?? []).map(clusterLineBands)
  const candidates: number[] = []
  for (const lines of cellLines) {
    for (let i = 0; i + 1 < lines.length; i++) {
      candidates.push((lines[i][1] + lines[i + 1][0]) / 2)
    }
  }
  candidates.sort((a, b) => a - b)
  const cuts: number[] = []
  for (const y of candidates) {
    if (y <= 2 || y >= rowHeight - 2) continue

    if (cellLines.some((lines) => lines.some(([t, b]) => y > t + 2 && y < b - 2))) continue
    if (
      paraLines.some((lines) => {
        const above = lines.filter(([, b]) => b <= y + 2).length
        const below = lines.filter(([t]) => t >= y - 2).length

        return above > 0 && below > 0 && (above < 2 || below < 2)
      })
    )
      continue
    if (cuts.length > 0 && y - cuts[cuts.length - 1] < 1) continue
    cuts.push(y)
  }
  const forced = [...forcedCuts].sort((a, b) => a - b)
  for (let i = 0; i < forced.length; i++) {
    const y = forced[i]

    if (y <= 2 || y >= rowHeight - 2) continue

    if (i > 0 && y - forced[i - 1] < 1) continue
    cuts.push(y)
  }
  return cuts.sort((a, b) => a - b).filter((y, i, all) => i === 0 || y - all[i - 1] >= 1)
}

type DomLineRect = {
  offset: number

  bottom: number
  left: number
  top: number
  node: Text | Element
}

export type DomLineRectsFn = (el: HTMLElement, zoomFactor: number) => DomLineRect[]

export function createLineRectsCache(): DomLineRectsFn {
  const memo = new Map<HTMLElement, DomLineRect[]>()
  return (el, zoomFactor) => {
    let lines = memo.get(el)
    if (!lines) {
      lines = domLineRects(el, zoomFactor)
      memo.set(el, lines)
    }
    return lines
  }
}

function inFlowWithin(node: Element, el: HTMLElement): boolean {
  for (let e: Element | null = node; e && e !== el; e = e.parentElement) {
    const cs = getComputedStyle(e)

    if ((cs.float && cs.float !== 'none') || cs.position === 'absolute' || cs.position === 'fixed')
      return false
  }
  return true
}

function joinedParagraphs(el: HTMLElement): HTMLElement[] {
  const out = [el]
  if (!el.classList.contains('doc-para-join-head')) return out
  for (let n = el.nextElementSibling; n; n = n.nextElementSibling) {
    if (getComputedStyle(n).display === 'none') continue
    if (!n.classList.contains('doc-para-join-tail')) break
    out.push(n as HTMLElement)
  }
  return out
}

function domLineRects(el: HTMLElement, zoomFactor: number): DomLineRect[] {
  const roots = joinedParagraphs(el)
  const gaps = roots.flatMap((root) =>
    Array.from(root.querySelectorAll('.page-gap-inline')).map((g) => g.getBoundingClientRect()),
  )
  const gapAbove = (top: number) => gaps.reduce((s, g) => (g.top <= top ? s + g.height : s), 0)
  const range = lineRange()
  const rects: Array<{ r: DOMRect; node: Text | Element }> = []
  for (const root of roots) {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      if (n.parentElement?.closest('.page-gap, .page-float-host')) continue
      range.selectNodeContents(n)
      for (const r of range.getClientRects()) {
        if (r.height > 0 && r.width > 0)
          rects.push({ r: unshiftRunRect(r, n, zoomFactor), node: n as Text })
      }
    }
  }

  for (const im of roots.flatMap((root) => Array.from(root.querySelectorAll('img')))) {
    if (im.closest('.page-gap, .page-float-host')) continue
    if (!inFlowWithin(im, (im.closest(PARA_SELECTOR) as HTMLElement | null) ?? el)) continue
    const r = im.getBoundingClientRect()
    if (r.height > 0 && r.width > 0) rects.push({ r, node: im })
  }
  rects.sort((a, b) => a.r.top - b.r.top)
  const elTop = el.getBoundingClientRect().top
  const lines: DomLineRect[] = []
  let lineBottom = -Infinity
  for (const { r, node } of rects) {

    const overlap = lineBottom - r.top
    if (overlap <= 1 || overlap < r.height / 2) {
      lines.push({
        offset: (r.top - elTop - gapAbove(r.top)) / zoomFactor,
        bottom: (r.bottom - elTop - gapAbove(r.top)) / zoomFactor,
        left: r.left,
        top: r.top,
        node,
      })
      lineBottom = r.bottom
    } else {
      lineBottom = Math.max(lineBottom, r.bottom)
      const last = lines[lines.length - 1]
      if (last) {
        last.bottom = Math.max(last.bottom, (r.bottom - elTop - gapAbove(r.top)) / zoomFactor)
        if (r.left < last.left) last.left = r.left

        if (last.node instanceof Element && !(node instanceof Element)) {
          last.node = node
          last.top = r.top
        }
      }
    }
  }
  return lines
}

export function lineBreakBoundaries(lines: Array<{ offset: number; bottom: number }>): number[] {
  return lines
    .slice(1)
    .map((ln, i) => Math.min(ln.offset, (lines[i].bottom + ln.offset) / 2))
    .filter((off) => off > 0.5)
}

export interface LineAnchor {
  node: Text | Element
  charOffset: number
}

export function anchorElement(a: LineAnchor): Element | null {
  return a.node instanceof Element ? a.node : a.node.parentElement
}

function lineStartCharOffset(node: Text, lineTop: number, zoomFactor: number): number {
  const len = node.length
  if (len === 0) return 0
  const range = charRange()
  const topAt = (i: number): number => {
    range.setStart(node, i)
    range.setEnd(node, i + 1)
    for (const r of range.getClientRects())
      if (r.height > 0) return unshiftRunRect(r, node, zoomFactor).top

    return -Infinity
  }

  let lo = 0
  let hi = len - 1
  let ans = 0
  while (lo <= hi) {
    const mid = (lo + hi) >> 1
    if (topAt(mid) >= lineTop - 1) {
      ans = mid
      hi = mid - 1
    } else {
      lo = mid + 1
    }
  }
  return ans
}

const toAnchor = (ln: { node: Text | Element; top: number }, zoomFactor: number): LineAnchor =>
  ln.node instanceof Element
    ? { node: ln.node, charOffset: 0 }
    : { node: ln.node, charOffset: lineStartCharOffset(ln.node, ln.top, zoomFactor) }

export function lineStartAnchor(
  el: HTMLElement,
  offsetInBlock: number,
  zoomFactor: number,
  rectsOf: DomLineRectsFn = domLineRects,
): LineAnchor | null {
  for (const ln of rectsOf(el, zoomFactor)) {
    if (Math.abs(ln.offset - offsetInBlock) < 1.5) return toAnchor(ln, zoomFactor)
  }
  return null
}

export function nextLineAnchor(
  el: HTMLElement,
  offsetInBlock: number,
  zoomFactor: number,
  rectsOf: DomLineRectsFn = domLineRects,
): LineAnchor | null {
  for (const ln of rectsOf(el, zoomFactor)) {
    if (ln.offset >= offsetInBlock - 1.5) return toAnchor(ln, zoomFactor)
  }
  return null
}

function anchorLineTop(a: LineAnchor, zoomFactor: number): number | null {
  if (a.node instanceof Element) return a.node.getBoundingClientRect().top
  if (a.node.length > 0) {
    const range = anchorRange()
    range.setStart(a.node, Math.min(a.charOffset, a.node.length - 1))
    range.setEnd(a.node, Math.min(a.charOffset + 1, a.node.length))
    // jsdom has no Range.getClientRects: fall through to the parent box
    for (const r of range.getClientRects?.() ?? [])
      if (r.height > 0) return unshiftRunRect(r, a.node, zoomFactor).top
  }
  return a.node.parentElement?.getBoundingClientRect().top ?? null
}

function cellContentBottom(cell: Element): number {
  let bottom = -Infinity
  for (const child of Array.from(cell.children)) {
    if (
      child.classList.contains('page-gap') ||
      child.classList.contains('page-gap-cut') ||
      child.classList.contains('page-float-host')
    )
      continue
    if ((child.textContent ?? '').trim() === '' && !child.querySelector('table, svg')) {
      const imgs = Array.from(child.querySelectorAll('img'))
      const isStrut = (im: Element) => {
        const r = im.getBoundingClientRect()
        return r.width <= 2.5 || r.height <= 2.5
      }

      if (imgs.length > 0 && imgs.every(isStrut)) continue
    }
    const r = child.getBoundingClientRect()
    if (r.height > 0 || r.width > 0) bottom = Math.max(bottom, r.bottom)
  }
  return bottom
}

function insideVerticalMerge(row: Element): boolean {
  const table = (row as HTMLTableRowElement).closest('table')
  const rows = table ? Array.from(table.rows) : []
  const i = rows.indexOf(row as HTMLTableRowElement)
  if (i < 0) return false
  for (let k = 0; k <= i; k++) {
    for (const cell of Array.from(rows[k].cells)) {

      const span =
        Number(cell.getAttribute('data-base-rowspan')) ||
        (cell as HTMLTableCellElement).rowSpan ||
        1
      if (k < i ? span > i - k : span > 1) return true
    }
  }
  return false
}

function hasHeightCoupledCell(cells: readonly Element[], host: Element | null): boolean {
  return cells.some((c) => {
    if (c === host) return false
    const va = (c as HTMLElement).style.verticalAlign
    if (va !== 'middle' && va !== 'bottom') return false
    return (c.textContent ?? '').trim() !== ''
  })
}

export function singleCutCell(
  row: Element | null,
  anchor?: LineAnchor | null,
  zoomFactor = 1,
): Element | null {
  const cells = row
    ? Array.from(row.children).filter((c) => c.tagName === 'TD' || c.tagName === 'TH')
    : []
  if (cells.length === 0) return null

  if (insideVerticalMerge(row as HTMLTableRowElement)) return null
  if (cells.length === 1) return cells[0]
  if (!anchor) return null
  const anchorCell = anchorElement(anchor)?.closest('td, th')
  const host = anchorCell && cells.find((c) => c === anchorCell || c.contains(anchorCell))
  if (!host) return null

  if (hasHeightCoupledCell(cells, host)) return null
  const cutTop = anchorLineTop(anchor, zoomFactor)
  if (cutTop === null) return null
  for (const c of cells) {
    if (c !== host && cellContentBottom(c) > cutTop + 1) return null
  }
  return host
}
