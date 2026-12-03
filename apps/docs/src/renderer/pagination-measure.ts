import type {
  BlockBox,
  BlockMetaOf,
  FloatBox,
  MeasuredContent,
  PageNoteItem,
  PageSlice,
} from './pagination-types'
import type { EditorView } from '@tiptap/pm/view'
import { rangeSlot } from './dom-range'
import { effectiveParaFlags } from './editor/para-flags'
import type { BlockPlan, PlanOf } from './pagination-plan'
import { floatKeepWholeOf, wrapperObstacleFacts } from './editor/obstacle-plan'

interface BreakFacts {
  breakOnly: boolean
  brLines: number
  hasText: boolean
  leadingCount: number
  trailingCount: number
  leadingCut: boolean
  leadingColBreak: boolean
  innerBreaks: number[]
  hasCellBreak: boolean
}

function scrapeFlags(
  f: BreakFacts,
  pageBreakBefore: boolean,
  hasColBreak: boolean,
  zeroHeight: boolean,
) {
  const leadingBreak = f.hasText && f.leadingCount > 0 && !f.leadingCut
  return {
    breakBefore: pageBreakBefore || leadingBreak || undefined,
    breakBeforeBr: leadingBreak || undefined,
    ...(f.hasText && f.leadingCount > 1 ? { extraBreaksBefore: f.leadingCount - 1 } : {}),
    breakAfter: f.trailingCount > 0 || undefined,
    ...(f.trailingCount > 1 ? { extraBreaksAfter: f.trailingCount - 1 } : {}),
    innerBreakCount: f.innerBreaks.length,
    ...(f.leadingCut ? { leadingBreakCut: true as const } : {}),
    ...(f.hasCellBreak ? { hasCellBreak: true as const } : {}),
    colBreakBefore: f.leadingColBreak || undefined,
    colBreakAfter: (hasColBreak && !f.leadingColBreak) || undefined,
    breakForce: (f.brLines + f.leadingCount + f.trailingCount > 0 && zeroHeight) || undefined,
    breakOnly: f.breakOnly,
  }
}
import { additiveParagraphSpacing, autoLineMultOf } from './line-metrics'
import { appliedFloatShift } from './editor/layout-health'

export function anchorShiftPx(el: HTMLElement): number {
  const anchor = parseFloat(el.dataset.anchorDy ?? '') || 0
  return anchor + (parseFloat(getComputedStyle(el).top) || 0)
}

export function lineLeadPx(el: HTMLElement): number {

  const inner = el.classList.contains('doc-protected-field')
    ? el.querySelector<HTMLElement>(':scope > .doc-toc-line, :scope > .doc-field-text')
    : null
  if (inner) el = inner
  const mult = autoLineMultOf(el)
  if (mult <= 1) return 0
  const cs = getComputedStyle(el)

  if (cs.getPropertyValue('--doc-grid-pitch').trim()) return 0

  if (el.classList.contains('doc-img-para')) {
    const effect = parseFloat(el.style.getPropertyValue('--doc-pic-effect-b')) || 0
    return Math.max(0, (parseFloat(cs.paddingBottom) || 0) - effect)
  }
  const lh = parseFloat(cs.lineHeight)
  if (!Number.isFinite(lh) || lh <= 0) return 0
  return lh * (1 - 1 / mult)
}

const ZERO_SLOT_PX = 0.05

function bucketByBlock(pm: HTMLElement, selector: string): Map<HTMLElement, HTMLElement[]> {
  const byOwner = new Map<HTMLElement, HTMLElement[]>()
  for (const hit of pm.querySelectorAll(selector)) {
    let owner = hit.parentElement
    while (owner && owner.parentElement !== pm) owner = owner.parentElement
    if (!owner || owner === pm) continue
    const el = owner as HTMLElement
    const list = byOwner.get(el)
    if (list) list.push(hit as HTMLElement)
    else byOwner.set(el, [hit as HTMLElement])
  }
  return byOwner
}

const isJoinHead = (el: HTMLElement) => el.classList.contains('doc-para-join-head')

const hiddenBlock = (el: Element) =>
  el.classList.contains('page-gap') ||
  el.classList.contains('page-float-host') ||
  getComputedStyle(el).display === 'none'

export function joinHeadOf(tail: Element): HTMLElement | null {
  let n = tail.previousElementSibling
  while (n && hiddenBlock(n)) n = n.previousElementSibling
  return n && isJoinHead(n as HTMLElement) ? (n as HTMLElement) : null
}

const JOIN_LINE_RE = /^[\d.]+px$/
const joinRange = rangeSlot()

export function alignJoinedParagraphs(
  pm: HTMLElement,
  zoomFactor: number,
  view?: EditorView,
): void {
  const tails = Array.from(pm.querySelectorAll(':scope > .doc-para-join-tail'))
  if (tails.length === 0) return

  const obs = (view as unknown as { domObserver?: { stop(): void; start(): void } } | undefined)
    ?.domObserver
  obs?.stop()
  try {
    alignTails(tails, zoomFactor)
  } finally {
    obs?.start()
  }
}

export function unshiftRunRect(r: DOMRect, text: Node, zoomFactor: number): DOMRect {
  let dy = 0
  for (let e = text.parentElement; e && !e.matches(RUN_SHIFT_STOP); e = e.parentElement) {
    if (e.style.top && e.style.position === 'relative')
      dy += parseFloat(getComputedStyle(e).top) || 0
  }
  return dy ? new DOMRect(r.x, r.y - dy * zoomFactor, r.width, r.height) : r
}
const RUN_SHIFT_STOP = 'p, h1, h2, h3, h4, h5, h6, li, td, th, .doc-li, .doc-textbox-para'

function inFlowRects(el: HTMLElement, range: Range, zoomFactor: number): DOMRect[] {
  const out: DOMRect[] = []
  if (typeof range.getClientRects !== 'function') return out
  const skip = (n: Element | null) => !!n?.closest('.page-gap, .page-float-host')
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (skip(n.parentElement)) continue
    range.selectNodeContents(n)
    for (const r of range.getClientRects())
      if (r.height > 0 && r.width > 0) out.push(unshiftRunRect(r, n, zoomFactor))
  }
  for (const im of Array.from(el.querySelectorAll('img'))) {
    if (skip(im)) continue
    let flow = true
    for (let e: Element | null = im; e && e !== el; e = e.parentElement) {
      const cs = getComputedStyle(e)
      if ((cs.float && cs.float !== 'none') || cs.position === 'absolute') flow = false
    }
    const r = im.getBoundingClientRect()
    if (flow && r.height > 0 && r.width > 0) out.push(r)
  }
  return out
}

function alignTails(tails: Element[], zoomFactor: number): void {
  const z = zoomFactor || 1
  const range = joinRange()
  const pad = (cs: CSSStyleDeclaration, side: 'Left' | 'Right' | 'Bottom') =>
    (parseFloat(cs[`padding${side}`]) || 0) + (parseFloat(cs[`border${side}Width`]) || 0)
  const write = (t: HTMLElement, lift: number, indent: number) => {
    const next = [`${lift.toFixed(2)}px`, `${Math.max(0, indent).toFixed(2)}px`]
    if (t.dataset.joinOn !== '1') t.dataset.joinOn = '1'
    if (t.style.getPropertyValue('--join-lift') !== next[0])
      t.style.setProperty('--join-lift', next[0])
    if (t.style.getPropertyValue('--join-indent') !== next[1])
      t.style.setProperty('--join-indent', next[1])
  }
  for (const tail of tails) {
    const t = tail as HTMLElement
    const head = joinHeadOf(t)
    if (!head || getComputedStyle(head).direction === 'rtl') {
      delete t.dataset.joinOn
      continue
    }
    const hcs = getComputedStyle(head)
    const hr = head.getBoundingClientRect()
    const rects = inFlowRects(head, range, z)
    const lastTop = rects.reduce((m, r) => Math.max(m, r.top), -Infinity)
    if (lastTop === -Infinity) {
      write(t, hr.height / z, 0)
      continue
    }
    const lastRight = rects.reduce(
      (m, r) => (r.top + r.height / 2 >= lastTop ? Math.max(m, r.right) : m),
      0,
    )
    const tcs = getComputedStyle(t)
    const tr = t.getBoundingClientRect()
    const lh = JOIN_LINE_RE.test(hcs.lineHeight)
      ? parseFloat(hcs.lineHeight)
      : (hr.bottom - lastTop) / z
    const room = (tr.right - lastRight) / z - pad(tcs, 'Right')
    if (room <= 0) {
      write(t, 0, 0)
      continue
    }
    write(t, lh + pad(hcs, 'Bottom'), (lastRight - tr.left) / z - pad(tcs, 'Left'))

    const first = inFlowRects(t, range, z)[0]
    if (first && first.top > lastTop + lh * z * 0.5) write(t, 0, 0)
  }
}

function planKeepWhole(
  el: HTMLElement,
  plan: BlockPlan,
  widthPx: number,
  zoomFactor: number,
): { bottom: number; maxH: number } | undefined {
  if (plan.kind !== 'protected' || !el.classList.contains('doc-protected-floating'))
    return undefined
  const facts = wrapperObstacleFacts(el, plan, widthPx, zoomFactor)
  return facts ? floatKeepWholeOf(facts) : undefined
}

export function measureBlocks(
  pm: HTMLElement,
  origin: number,
  zoomFactor: number,
  planOf?: PlanOf,

  shadow = false,

  carryOf?: (pos: number) => number | undefined,
): MeasuredContent {
  const blocks: BlockBox[] = []
  const floats: FloatBox[] = []
  const sectBreaks = new Set<number>()
  let totalHeight = 0
  let gapAccum = 0

  let carryApplied = 0

  let lastZeroTop = -Infinity
  const showDeleted = !!pm.closest('.rev-display-original')
  const breaksByBlock = bucketByBlock(pm, '.doc-field-pagebreak, .doc-page-br')
  const colBreaksByBlock = bucketByBlock(pm, '.doc-col-br')
  const gapInlinesByBlock = bucketByBlock(pm, '.page-gap-inline')
  const relImgsByBlock = bucketByBlock(pm, '.doc-inline-img-anchor > img[data-page-rel-v="1"]')
  const relXImgsByBlock = bucketByBlock(
    pm,
    '.doc-inline-img-anchor > img[data-page-rel-x="1"]:not([data-page-rel-v="1"])',
  )
  const imgsByBlock = bucketByBlock(pm, 'img')
  const tablesByBlock = bucketByBlock(pm, 'table')
  for (const el of Array.from(pm.children) as HTMLElement[]) {
    const rect = el.getBoundingClientRect()
    if (el.classList.contains('page-gap') || el.classList.contains('page-float-host')) {
      gapAccum += rect.height
      continue
    }

    if (el.classList.contains('doc-para-join-tail') && rect.height > 0) {
      const liveBreak = (b: Element) => showDeleted || !b.closest('.doc-del')
      const plain =
        !breaksByBlock.get(el)?.some(liveBreak) &&
        !colBreaksByBlock.get(el)?.some(liveBreak) &&
        [gapInlinesByBlock, relImgsByBlock, relXImgsByBlock].every((m) => !m.get(el)?.length)

      let headEl = joinHeadOf(el)
      while (headEl && !blocks.some((b) => b.el === headEl)) headEl = joinHeadOf(headEl)
      const prev = headEl ? blocks.find((b) => b.el === headEl) : undefined
      if (plain && prev) {
        const bottom = (rect.bottom - origin - gapAccum) / zoomFactor
        prev.height = Math.max(prev.height, bottom - prev.top)
        prev.domHeight = prev.height
        continue
      }
    }
    if (el.classList.contains('page-float-carry')) {
      carryApplied += rect.height / zoomFactor
      continue
    }

    let wrapFloatBottom: number | undefined
    const plan = planOf?.(el)
    const pageBreakBefore = plan
      ? plan.pageBreakBeforeDirect
      : el.classList.contains('page-break-before')
    let nudge = 0
    if (rect.height <= 0 && pageBreakBefore) {
      const raw = (rect.top - origin - gapAccum) / zoomFactor
      if (raw <= lastZeroTop + ZERO_SLOT_PX) nudge = lastZeroTop + ZERO_SLOT_PX - raw
      lastZeroTop = raw + nudge
    }
    if (el.classList.contains('doc-protected-floating') || el.classList.contains('doc-img-float')) {
      const anchorTop = (rect.top - origin - gapAccum) / zoomFactor + nudge
      const pinned = el.classList.contains('doc-protected-pagepinned')
      for (const box of Array.from(
        el.querySelectorAll(
          ':scope > .doc-textbox, :scope > .box-rotator > .doc-textbox, :scope > .doc-img-wrap',
        ),
      )) {
        const b = (box as HTMLElement).getBoundingClientRect()
        if (b.height <= 0) continue
        const applied = appliedFloatShift(box as HTMLElement)
        const top = (b.top - origin - (pinned ? 0 : gapAccum)) / zoomFactor - applied + nudge
        const height = b.height / zoomFactor
        if (!pinned) wrapFloatBottom = Math.max(wrapFloatBottom ?? 0, top + height)
        floats.push({
          el: box as HTMLElement,

          top,
          height,
          anchorTop,
          pinned,
          pageRelV: (box as HTMLElement).dataset.pageRelV === '1',
          ...((box as HTMLElement).dataset.pageRelFrom === 'page' ? { pageRelFromPage: true } : {}),
          ...((box as HTMLElement).dataset.noSpill === '1' ? { noSpill: true } : {}),
        })
      }
    }

    for (const img of relImgsByBlock.get(el) ?? []) {
      const b = img.getBoundingClientRect()
      if (b.height <= 0) continue
      const applied = appliedFloatShift(img)
      floats.push({
        el: img,
        top: (b.top - origin - gapAccum) / zoomFactor - applied,
        height: b.height / zoomFactor,
        anchorTop: (rect.top - origin - gapAccum) / zoomFactor,
        pinned: false,
        pageRelV: true,
        ...(img.dataset.pageRelFrom === 'page' ? { pageRelFromPage: true } : {}),
      })
    }

    for (const img of relXImgsByBlock.get(el) ?? []) {
      const b = img.getBoundingClientRect()
      if (b.height <= 0) continue
      floats.push({
        el: img,
        top: (b.top - origin - gapAccum) / zoomFactor,
        height: b.height / zoomFactor,
        anchorTop: (rect.top - origin - gapAccum) / zoomFactor,
        pinned: false,
        pageRelV: false,
        noSpill: true,
      })
    }

    if (el.classList.contains('doc-protected-sectbreak')) {
      const idx = el.getAttribute('data-idx')
      if (idx) sectBreaks.add(parseInt(idx, 10))
      continue
    }

    const breakEls = (breaksByBlock.get(el) ?? []).filter(
      (b) => !b.closest('td, th, .doc-textbox') && (showDeleted || !b.closest('.doc-del')),
    )
    const hasBreak = breakEls.length > 0
    const colBreakEls = (colBreaksByBlock.get(el) ?? []).filter(
      (b) => !b.closest('td, th, .doc-textbox') && (showDeleted || !b.closest('.doc-del')),
    )
    const hasColBreak = colBreakEls.length > 0

    if (rect.height <= 0 && !hasBreak && !pageBreakBefore) continue

    let innerGap = 0
    for (const g of gapInlinesByBlock.get(el) ?? []) innerGap += g.getBoundingClientRect().height
    let top = (rect.top - anchorShiftPx(el) * zoomFactor - origin - gapAccum) / zoomFactor + nudge

    const prev = blocks[blocks.length - 1]
    if (el.classList.contains('doc-sect-page-start') && prev?.pageRelVyPx !== undefined) {
      const prevDy = prev.floatShiftPx ?? 0
      if (prevDy > 0) top = Math.min(top, prev.top + prevDy + prev.height)
    }
    const height = (rect.height - innerGap) / zoomFactor
    const idxAttr = el.getAttribute('data-idx')

    const planned = plan && plan.breakCount === breakEls.length ? plan : undefined
    const gapRects = (gapInlinesByBlock.get(el) ?? []).map((g) => g.getBoundingClientRect())
    const gapAbove = (y: number) => gapRects.reduce((s, g) => (g.top <= y ? s + g.height : s), 0)

    const lineAfter = (r: Range, b: Element): number | undefined => {
      r.setStartAfter(b)
      r.setEnd(el, el.childNodes.length)
      const first = Array.from(r.getClientRects?.() ?? []).find((c) => c.height > 0 && c.width > 0)
      return first ? (first.top - rect.top - gapAbove(first.top)) / zoomFactor : undefined
    }

    const scrape = (): BreakFacts => {
      const breakOnly =
        hasBreak &&
        !(el.textContent ?? '').trim() &&
        !(imgsByBlock.get(el) ?? []).some((i) => !i.classList.contains('ProseMirror-separator'))
      const f: BreakFacts = {
        breakOnly,
        brLines: breakOnly ? el.querySelectorAll('br:not(.ProseMirror-trailingBreak)').length : 0,
        hasText: false,
        leadingCount: 0,
        trailingCount: 0,
        leadingCut: false,
        leadingColBreak: false,
        innerBreaks: [],
        hasCellBreak: !!el.querySelector('tr p.page-break-before'),
      }
      if (colBreakEls.length === 1) {
        const r = document.createRange()
        r.setStart(el, 0)
        r.setEndBefore(colBreakEls[0])
        f.leadingColBreak = !r.toString().trim()
      }
      if (hasBreak) {
        const r = document.createRange()
        const brs = breakEls.map((b) => {
          r.setStart(el, 0)
          r.setEndBefore(b)
          const before = r.toString().trim() !== ''
          r.setStartAfter(b)
          r.setEnd(el, el.childNodes.length)
          const after = r.toString().trim() !== ''
          return { b, before, after }
        })
        f.hasText = brs.some((x) => x.before || x.after)
        f.leadingCount = brs.filter((x) => !x.before).length
        f.trailingCount = brs.filter((x) => !x.after).length
        brs.forEach(({ b, before, after }, i) => {
          if (!after || !b.classList.contains('doc-page-br')) return
          if (!before && i !== f.leadingCount - 1) return
          const y = lineAfter(r, b)
          if (y === undefined) return
          f.innerBreaks.push(y)
          if (!before) f.leadingCut = true
        })
      }
      return f
    }
    const fromPlan = (p: BlockPlan): BreakFacts => {
      const innerBreaks: number[] = []
      if (p.innerBreakIdx.length > 0) {
        const r = document.createRange()
        for (const i of p.innerBreakIdx) {
          const y = lineAfter(r, breakEls[i])
          if (y !== undefined) innerBreaks.push(y)
        }
      }
      return {
        breakOnly: p.breakOnly,
        brLines: p.breakOnly ? p.hardBreaks : 0,
        hasText: p.hasText,
        leadingCount: p.leadingBreaks,
        trailingCount: p.trailingBreaks,
        leadingCut: p.leadingBreakCut,
        leadingColBreak: p.colBreakBefore,
        innerBreaks,
        hasCellBreak: p.hasCellBreak,
      }
    }
    const scraped = !planned || shadow ? scrape() : undefined
    const {
      breakOnly,
      brLines,
      hasText,
      leadingCount,
      trailingCount,
      leadingCut,
      leadingColBreak,
      innerBreaks,
      hasCellBreak,
    } = planned ? fromPlan(planned) : scraped!
    let breakOnlyLineH: number | undefined
    if (breakOnly) {
      const box = brLines > 1 ? height / brLines : height
      breakOnlyLineH = box / Math.max(1, autoLineMultOf(el))
    }
    const leadingBreak = hasText && leadingCount > 0 && !leadingCut
    const floatTable =
      el.classList.contains('doc-table-float-left') ||
      el.classList.contains('doc-table-float-right')
    const floatFlowed = floatTable && el.classList.contains('doc-table-float-flow')
    const lifted =
      el.dataset.anchorLiftBase !== undefined && (parseFloat(el.style.marginTop) || 0) < 0
    const floatPicture = /(?:^|\s)img-wrap-(?:square|tight|through)-(?:left|right)(?:\s|$)/.test(
      el.className,
    )
    const floated =
      floatPicture || el.classList.contains('doc-para-frame-float') || (floatTable && !floatFlowed)

    const pageRelBand = !floated && el.classList.contains('img-wrap-topBottom')
    const relVy = floated || pageRelBand ? parseFloat(el.dataset.tblpVy ?? '') : NaN
    const relVAnchor = el.dataset.tblpVanchor
    const relVSpec = el.dataset.tblpVspec
    const scrapedShift = Number.isFinite(relVy) ? parseFloat(el.dataset.tblpDy ?? '') || 0 : 0

    const planGeom = plan ? (plan.tableGeom ?? plan.anchorGeom) : undefined
    const planShift = plan?.floatShift && !plan.floatShift.flow ? plan.floatShift.dyPx : 0
    const relVApplied = plan ? (planGeom?.pageRelV ? planShift : 0) : scrapedShift
    const blockImgs = imgsByBlock.get(el) ?? []
    const emptyPara = !(el.textContent ?? '').trim() && blockImgs.length === 0
    const pictures = blockImgs.filter((i) => !i.classList.contains('ProseMirror-separator'))
    const anchorOnly =
      el.tagName === 'P' &&
      !(el.textContent ?? '').trim() &&
      pictures.length > 0 &&
      pictures.every(
        (i) => i.closest('.doc-inline-img-anchor') || /(?:^|\s)doc-inline-img--/.test(i.className),
      )

    const fixedWidth =
      el.tagName === 'TABLE' ||
      el.classList.contains('doc-protected-textboxes') ||
      !!tablesByBlock.get(el)?.length

    let paraFloatBottom: number | undefined
    if (el.tagName === 'P') {
      const img = (imgsByBlock.get(el) ?? []).find((i) =>
        i.matches(
          'img.doc-inline-img--wrap-square-left, img.doc-inline-img--wrap-square-right, ' +
            'img.doc-inline-img--wrap-tight-left, img.doc-inline-img--wrap-tight-right, ' +
            'img.doc-inline-img--wrap-through-left, img.doc-inline-img--wrap-through-right',
        ),
      )
      if (img) {
        const b = img.getBoundingClientRect()
        const lh = parseFloat(getComputedStyle(el).lineHeight) || 0
        if (
          b.height > 0 &&
          b.width >= rect.width - 36 * zoomFactor &&
          (rect.bottom - b.bottom) / zoomFactor <= 1.6 * lh
        ) {
          paraFloatBottom = (b.bottom - origin - gapAccum) / zoomFactor
        }
      }
    }
    const scrapedBandKeep =
      el.dataset.bandKeep === '1' && el.classList.contains('doc-protected-floating')
    const bandKeep =
      paraFloatBottom !== undefined || (plan ? !!planGeom?.bandKeep : scrapedBandKeep)
    const keepFloatBottom = wrapFloatBottom ?? paraFloatBottom

    const keepWhole = bandKeep
      ? undefined
      : plan
        ? planKeepWhole(el, plan, rect.width / zoomFactor, zoomFactor)
        : el.dataset.obsBottom !== undefined && el.dataset.obsMaxh !== undefined
          ? {
              bottom: parseFloat(el.dataset.obsBottom) || 0,
              maxH: parseFloat(el.dataset.obsMaxh) || 0,
            }
          : undefined
    const liftPx = parseFloat(el.dataset.tblpLift ?? '')

    const planSpaceBeforePx =
      plan && plan.kind !== 'table' && !plan.spaceBeforeInner && plan.spaceBeforePt !== undefined
        ? (plan.spaceBeforePt * 96) / 72
        : undefined
    const additive = additiveParagraphSpacing()
    const padBeforePx =
      additive && !el.matches('table')
        ? (planSpaceBeforePx ?? (parseFloat(getComputedStyle(el).paddingTop) || 0))
        : 0
    const marginBeforePx =
      planSpaceBeforePx === undefined ? undefined : additive ? 0 : planSpaceBeforePx

    const scrapedFloat = {
      ...(floatFlowed ? { floatFlowed: true as const } : {}),
      ...(liftPx > 0 ? { liftPx } : {}),
      ...(el.dataset.tblpPush === '1' ? { floatPushWhole: true as const } : {}),
      ...(paraFloatBottom !== undefined || scrapedBandKeep ? { bandKeep: true } : {}),
      ...(Number.isFinite(relVy) && (relVAnchor === 'page' || relVAnchor === 'margin')
        ? {
            pageRelVyPx: relVy,
            pageRelVAnchor: relVAnchor as 'page' | 'margin',
            ...(relVSpec === 'top' || relVSpec === 'center' || relVSpec === 'bottom'
              ? { pageRelVSpec: relVSpec as 'top' | 'center' | 'bottom' }
              : {}),
            ...(pageRelBand ? { pageRelVApplied: scrapedShift } : {}),
            floatShiftPx: scrapedShift,
          }
        : {}),
    }
    const plannedFloat = plan
      ? {
          ...(floatFlowed ? { floatFlowed: true as const } : {}),
          ...(planGeom?.liftPx ? { liftPx: planGeom.liftPx } : {}),
          ...(planGeom?.pushWhole ? { floatPushWhole: true as const } : {}),
          ...(bandKeep ? { bandKeep: true } : {}),
          ...(planGeom?.pageRelV
            ? {
                pageRelVyPx: planGeom.pageRelV.yPx,
                pageRelVAnchor: planGeom.pageRelV.band,
                ...(planGeom.pageRelV.spec ? { pageRelVSpec: planGeom.pageRelV.spec } : {}),
                ...(!planGeom.floated ? { pageRelVApplied: planShift } : {}),
                floatShiftPx: planShift,
              }
            : {}),
        }
      : scrapedFloat
    const carryAppliedPx = plan && carryOf ? (carryOf(plan.pos) ?? 0) : carryApplied
    blocks.push({
      top: top - relVApplied,
      height,
      domHeight: height,
      ...(padBeforePx > 0.5 ? { padBeforePx } : {}),
      ...(marginBeforePx !== undefined ? { marginBeforePx } : {}),
      ...(plan ? { dropAtPageTop: plan.dropAtPageTop } : {}),
      ...(plan?.forcedLeadSpacePt ? { forcedLeadSpacePx: (plan.forcedLeadSpacePt * 96) / 72 } : {}),
      ...(floated ? { floated: true } : {}),
      ...(floatPicture
        ? { floatPicture: true, anchorDyPx: parseFloat(el.dataset.anchorDy ?? '') || 0 }
        : {}),
      ...(floated && lifted ? { lifted: true } : {}),
      ...(floatTable ? { floatTable: true } : {}),
      ...plannedFloat,
      ...(bandKeep && keepFloatBottom !== undefined ? { floatBottom: keepFloatBottom } : {}),
      ...(keepWhole
        ? {
            floatKeepWhole: true,
            floatBottom: top - relVApplied + keepWhole.bottom,
            floatMaxH: keepWhole.maxH,
          }
        : {}),
      ...(emptyPara ? { emptyPara: true } : {}),
      ...(anchorOnly ? { anchorOnly: true } : {}),
      ...(fixedWidth
        ? { fixedWidthPx: rect.width / zoomFactor }
        : { widthPx: rect.width / zoomFactor }),
      breakBefore: pageBreakBefore || leadingBreak || undefined,
      breakBeforeBr: leadingBreak || undefined,
      ...(hasText && leadingCount > 1 ? { extraBreaksBefore: leadingCount - 1 } : {}),
      breakAfter: trailingCount > 0 || undefined,
      ...(trailingCount > 1 ? { extraBreaksAfter: trailingCount - 1 } : {}),
      ...(innerBreaks.length > 0 ? { innerBreaks } : {}),
      ...(leadingCut ? { leadingBreakCut: true } : {}),
      ...(hasCellBreak ? { hasCellBreak: true } : {}),
      ...(planned?.rowPlan ? { rowPlan: planned.rowPlan } : {}),
      ...(plan && scraped
        ? {
            shadowScrape: {
              ...scrapeFlags(scraped, pageBreakBefore, hasColBreak, rect.height <= 0),
              ...scrapedFloat,
            },
          }
        : {}),
      colBreakBefore: leadingColBreak || undefined,
      colBreakAfter: (hasColBreak && !leadingColBreak) || undefined,
      breakForce: (hasBreak && rect.height <= 0) || undefined,
      el,
      ...(breakOnlyLineH !== undefined ? { breakOnlyLineH } : {}),
      ...(idxAttr ? { docxIndex: parseInt(idxAttr, 10) } : {}),
      ...(carryAppliedPx > 0 ? { carryAppliedPx } : {}),
    })
    carryApplied = 0

    if (!floated) gapAccum += innerGap
    totalHeight = Math.max(totalHeight, top + height)
  }

  for (let i = 0; i + 1 < blocks.length; i++) {

    if (blocks[i].pageRelVyPx !== undefined) continue
    const gap = blocks[i + 1].top - (blocks[i].top + blocks[i].height)
    if (gap > 0.5) {
      blocks[i].spaceAfterPx = (blocks[i].spaceAfterPx ?? 0) + gap
      blocks[i].height += gap
    }
  }
  foldForcedLeadSpaceBefore(blocks)

  const first = blocks[0]
  const firstIsTable =
    !!first?.el && (first.el.matches('table') || !!tablesByBlock.get(first.el)?.length)
  if (first && !firstIsTable) {

    const lead = first.marginBeforePx ?? first.top
    if (first.shadowScrape) first.shadowScrape.leadPx = first.top
    if (lead > 0.5) {
      const rest = first.top - lead
      first.spaceBeforePx = (first.spaceBeforePx ?? 0) + lead
      first.height += lead
      first.top = rest > 0.1 ? rest : 0
      first.leadFoldPx = lead
    }
  }
  return { blocks, totalHeight, floats, sectBreaks }
}

export function foldForcedLeadSpaceBefore(blocks: BlockBox[]): void {
  for (let i = 1; i < blocks.length; i++) {
    const block = blocks[i]
    const prev = blocks[i - 1]

    if (!block.forcedLeadSpacePx || prev.breakAfter) continue
    const keep = Math.min(
      block.forcedLeadSpacePx,
      block.marginBeforePx ?? 0,
      prev.spaceAfterPx ?? 0,
    )
    if (keep <= 0.5) continue
    prev.spaceAfterPx = (prev.spaceAfterPx ?? 0) - keep
    prev.height -= keep
    block.top -= keep
    block.height += keep
    block.spaceBeforePx = (block.spaceBeforePx ?? 0) + keep
    block.leadFoldPx = (block.leadFoldPx ?? 0) + keep
    block.leadMtPx = keep
  }
}

export function endnotesAnchorY(pm: HTMLElement, baseTop: number, factor: number): number | null {
  for (let i = pm.children.length - 1; i >= 0; i--) {
    const el = pm.children[i] as HTMLElement
    if (
      el.classList.contains('page-gap') ||
      el.classList.contains('page-float-host') ||
      el.classList.contains('page-float-carry')
    )
      continue
    const rect = el.getBoundingClientRect()
    if (rect.height <= 0) continue
    return (
      (rect.bottom - anchorShiftPx(el) * factor - baseTop) / factor +
      (parseFloat(getComputedStyle(el).marginBottom) || 0)
    )
  }
  return null
}

export function trailingSpaceAfterPx(blocks: BlockBox[]): number {
  let last: BlockBox | undefined
  for (const b of blocks) {
    if (!b.el || b.height <= 0) continue
    if (!last || b.top + b.height > last.top + last.height) last = b
  }
  if (!last?.el || last.spaceAfterPx) return 0
  return parseFloat(getComputedStyle(last.el).marginBottom) || 0
}

export function pageTextEnds(blocks: BlockBox[], slices: PageSlice[]): number[] {
  const text = blocks.filter((b) => b.el || b.docxIndex !== undefined)
  const bottomOf = (b: BlockBox) => b.top + b.height - (b.footnoteExtraPx ?? 0)
  const flowEnd = text.reduce((m, b) => Math.max(m, bottomOf(b)), 0)
  const trailing = trailingSpaceAfterPx(blocks)
  return slices.map((s) => {
    let end = s.start
    for (const b of text) {
      const bottom = bottomOf(b)
      if (b.top >= s.end || bottom <= s.start) continue
      end = Math.max(end, Math.min(bottom, s.end))
    }
    if (flowEnd > s.start && flowEnd <= s.end + 0.5) end = Math.max(end, flowEnd + trailing)
    return end
  })
}

export function noteAreaPlacement(
  height: number,
  textEnd: number | undefined,
  slice: Pick<PageSlice, 'start' | 'regions'>,
  geom: { pageH: number; mTop: number; mBottom: number; headerH: number; vOffset: number },
): { top: number | null; endnoteShift: number } {
  if (height <= 0 || textEnd === undefined || slice.regions) return { top: null, endnoteShift: 0 }
  const beneath = geom.mTop + geom.headerH + geom.vOffset + (textEnd - slice.start)
  const top = Math.min(beneath, geom.pageH - geom.mBottom - height)
  return { top, endnoteShift: top + height - beneath }
}

export function appendEndnotesBlock(
  blocks: BlockBox[],
  totalHeight: number,
  items: PageNoteItem[],
  separatorH: number,
): { totalHeight: number; top: number } | null {
  if (items.length === 0) return null
  const top = totalHeight + trailingSpaceAfterPx(blocks)
  const lineBoxes: Array<{ offsetInBlock: number; height: number }> = []
  let off = 0
  for (let i = 0; i < items.length; i++) {
    const h = (i === 0 ? separatorH : 0) + items[i].height
    lineBoxes.push({ offsetInBlock: off, height: h })
    off += h
  }
  blocks.push({
    top,
    height: off,
    lineBoxes,
    widowControl: false,
    isEndnotes: true,
    ...(blocks.length > 0 && blocks[blocks.length - 1].section !== undefined
      ? { section: blocks[blocks.length - 1].section }
      : {}),
  })
  return { totalHeight: top + off, top }
}

export function appendFloatSpillBlock(
  blocks: BlockBox[],
  totalHeight: number,
  floats: FloatBox[],

  bottomOverhangPx = 0,
): number | null {
  let bottom = 0

  for (const f of floats) {
    if (!f.pinned && !f.pageRelV && !f.noSpill) bottom = Math.max(bottom, f.top + f.height)
  }
  bottom -= bottomOverhangPx
  if (bottom <= totalHeight + 1) return null
  const top = totalHeight
  const spill = bottom - totalHeight
  const STEP = 24
  const lineBoxes: Array<{ offsetInBlock: number; height: number }> = []
  for (let off = 0; off < spill; off += STEP) {
    lineBoxes.push({ offsetInBlock: off, height: Math.min(STEP, spill - off) })
  }
  blocks.push({
    top,
    height: spill,
    lineBoxes,
    widowControl: false,
    isFloatSpill: true,
    ...(blocks.length > 0 && blocks[blocks.length - 1].section !== undefined
      ? { section: blocks[blocks.length - 1].section }
      : {}),
  })
  return top + spill
}

export function tableRowFlags(
  tableXml: string,
  styleKeepNext?: (styleId: string) => boolean,
): Array<{ isHeader: boolean; cantSplit: boolean; keepNext?: boolean; minHPx?: number }> {
  const flags: Array<{
    isHeader: boolean
    cantSplit: boolean
    keepNext?: boolean
    minHPx?: number
  }> = []
  for (const m of outerRowsXml(tableXml).matchAll(/<w:tr[\s>][\s\S]*?(?=<w:tr[\s>]|<\/w:tbl>)/g)) {
    const trPr = m[0].match(/<w:trPr>[\s\S]*?<\/w:trPr>/)?.[0] ?? ''
    let keepNext = false
    const firstCell = /<w:tc[\s>]([\s\S]*?)(?=<w:tc[\s>]|<\/w:tr>|$)/.exec(m[0])?.[1] ?? ''
    const firstP =
      /<w:p(?:\s[^>]*)?\/>|<w:p[\s>][\s\S]*?(?=<\/w:p>|<w:p[\s>])/.exec(firstCell)?.[0] ?? ''
    const pPr = /<w:pPr>([\s\S]*?)<\/w:pPr>/.exec(firstP)?.[1]
    if (pPr) {
      const direct = /<w:keepNext\b[^>]*>/.exec(pPr)?.[0]
      if (direct) keepNext = !/w:val="(?:0|false)"/.test(direct)
      else {
        const styleId = /<w:pStyle w:val="([^"]+)"/.exec(pPr)?.[1]
        if (styleId && styleKeepNext?.(styleId)) keepNext = true
      }
    }

    const trH = trPr.match(/<w:trHeight\b[^>]*>/)?.[0] ?? ''
    const val = Number(/w:val="(\d+)"/.exec(trH)?.[1])
    const atLeast = Number.isFinite(val) && val > 0 && !/w:hRule="exact"/.test(trH)
    flags.push({
      isHeader: /<w:tblHeader(?!\s+w:val="(?:0|false)")/.test(trPr),
      cantSplit: /<w:cantSplit(?!\s+w:val="(?:0|false)")/.test(trPr),
      ...(keepNext ? { keepNext } : {}),
      ...(atLeast ? { minHPx: Math.min(val, 31680) / 15 } : {}),
    })
  }
  return flags
}

export function outerRowsXml(tableXml: string): string {
  let depth = 0
  let out = ''
  for (const m of tableXml.matchAll(/<w:tbl[\s>]|<\/w:tbl>|[^<]+|<[^>]*>/g)) {
    const tok = m[0]
    if (/^<w:tbl[\s>]/.test(tok)) {
      depth++
      if (depth === 1) out += tok
      continue
    }
    if (tok === '</w:tbl>') {
      if (depth === 1) out += tok
      depth--
      continue
    }
    if (depth <= 1) out += tok
  }
  return out
}

export function tableHeaderFlags(tableXml: string): boolean[] {
  return tableRowFlags(tableXml).map((f) => f.isHeader)
}

export function noteRefOffsets(el: HTMLElement, zoomFactor: number): number[] {
  const gaps = Array.from(el.querySelectorAll('.page-gap-inline')).map((g) =>
    g.getBoundingClientRect(),
  )
  const gapAbove = (top: number) => gaps.reduce((s, g) => (g.top <= top ? s + g.height : s), 0)
  const elTop = el.getBoundingClientRect().top
  const out: number[] = []
  for (const sup of Array.from(
    el.querySelectorAll('sup.doc-note-ref[data-note-kind="footnote"]'),
  )) {
    if (sup.closest('.page-gap, .page-float-host, .page-repeat-header')) continue
    const r = sup.getBoundingClientRect()
    out.push((r.top - elTop - gapAbove(r.top)) / zoomFactor)
  }
  return out
}

export function applyBlockMeta(
  blocks: BlockBox[],
  metaOf: BlockMetaOf | undefined,
  zoomFactor = 1,
): void {
  for (const b of blocks) {

    if (b.metaApplied) continue
    b.metaApplied = true

    const meta = b.docxIndex === undefined ? undefined : metaOf?.(b.docxIndex)
    const flags = effectiveParaFlags(b.el, meta)
    if (flags.keepNext) b.keepNext = true
    if (flags.keepLines) b.keepLines = true
    if (flags.widowControl === false) b.widowControl = false
    if (!meta) continue
    if (meta.modernTableHeaders) b.modernTableHeaders = true
    if (meta.modernAnchorFloats && (b.floatKeepWhole || b.floatPicture)) b.modernFloatTurn = true
    if (meta.cellWidowOff) b.cellWidowOff = true
    if (meta.breakBefore) b.breakBefore = true
    if (meta.footnoteExtraPx) {

      b.height += meta.footnoteExtraPx
      b.footnoteExtraPx = (b.footnoteExtraPx ?? 0) + meta.footnoteExtraPx

      if (meta.footnoteBands && b.el) {
        const offsets = noteRefOffsets(b.el, zoomFactor)
        if (offsets.length === meta.footnoteBands.length) {
          b.noteBands = meta.footnoteBands.map((band, i) => ({
            offset: offsets[i],
            height: band.heightPx,
          }))
        }
      }
    }
  }
}
