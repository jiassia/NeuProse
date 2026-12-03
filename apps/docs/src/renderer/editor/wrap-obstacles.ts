import { Extension } from '@tiptap/core'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import type { EditorView } from '@tiptap/pm/view'
import { insideFloatTable, isPageTurn } from './pagination-gaps'
import { pageReaderShadow } from '../pagination-cuts'
import { appliedFloatShift } from './layout-health'
import { TopLevelPositions } from './top-level-pos'
import {
  obstacleBounds,
  wrapperBoxes,
  wrapperObstacleFacts,
  type ObstacleFacts,
  type ObstacleShadow,
} from './obstacle-plan'
import type { PlanOf } from '../pagination-plan'

const key = new PluginKey<DecorationSet>('wrapObstacles')

export const WrapObstaclesExtension = Extension.create({
  name: 'wrapObstacles',
  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, set) {
            const next = tr.getMeta(key) as DecorationSet | undefined
            return next ?? set.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return key.getState(state)
          },
        },
      }),
    ]
  },
})

export interface ObstacleRect {
  left: number
  right: number
  top: number
  bottom: number

  band?: boolean

  perLine?: boolean
}

const MIN_BAND_GAP = 4

export interface LinePlacement {
  top: number
  left: number
  right: number
}

export function placeLine(
  rects: readonly ObstacleRect[],
  top: number,
  lineH: number,
  colLeft: number,
  colRight: number,
  needW: number,
): LinePlacement {
  let y = top
  const need = Math.max(needW, 1)
  for (let guard = 0; guard < 64; guard++) {
    const hit = rects.filter(
      (r) => r.top < y + lineH && r.bottom > y && r.right > colLeft && r.left < colRight,
    )
    if (hit.length === 0) return { top: y, left: colLeft, right: colRight }
    let best: [number, number] = [colLeft, colLeft]
    let cursor = colLeft
    for (const r of [...hit].sort((a, b) => a.left - b.left)) {
      if (r.left - cursor > best[1] - best[0]) best = [cursor, r.left]
      cursor = Math.max(cursor, r.right)
    }
    if (colRight - cursor > best[1] - best[0]) best = [cursor, colRight]
    if (best[1] - best[0] >= need) return { top: y, left: best[0], right: best[1] }
    y = Math.min(...hit.map((r) => r.bottom))
  }
  return { top: y, left: colLeft, right: colRight }
}

const SIDE_IMG_SEL = ['square', 'tight', 'through']
  .flatMap((w) => [`img.doc-inline-img--wrap-${w}-left`, `img.doc-inline-img--wrap-${w}-right`])
  .join(', ')

const sideImagesOf = (el: HTMLElement): HTMLElement[] =>
  el.getElementsByTagName('img').length === 0
    ? []
    : Array.from(el.querySelectorAll<HTMLElement>(SIDE_IMG_SEL)).filter(
        (img) => !img.closest('.doc-textbox'),
      )

export interface FloatBox {
  side: 'left' | 'right'
  left: number
  right: number
  top: number
  bottom: number
}

export function floatStacks(box: FloatBox, floats: readonly FloatBox[]): boolean {
  return floats.some(
    (f) =>
      f.top < box.bottom &&
      f.bottom > box.top &&
      (f.side === box.side || (f.left < box.right && f.right > box.left)),
  )
}

const sideOf = (img: HTMLElement): 'left' | 'right' =>
  img.className.includes('-right') ? 'right' : 'left'

function recordFloats(
  imgs: readonly HTMLElement[],
  rel: (r: DOMRect) => ObstacleRect,
  floats: FloatBox[],
): void {
  for (const img of imgs) {
    const r = rel(img.getBoundingClientRect())
    if (r.bottom <= r.top) continue
    const [l, rr, , bt] = distOf(img)
    const mt = parseFloat(getComputedStyle(img).marginTop) || 0
    floats.push({
      side: sideOf(img),
      left: r.left - l,
      right: r.right + rr,
      top: r.top - mt,
      bottom: r.bottom + bt,
    })
  }
}

const distOf = (el: HTMLElement): [number, number, number, number] => {
  const d = (el.dataset.wrapDist ?? '').split(' ').map(Number)
  return [d[0] || 0, d[1] || 0, d[2] || 0, d[3] || 0]
}

const isTextBlock = (el: Element): boolean =>
  el.tagName === 'P' || /^H[1-6]$/.test(el.tagName) || el.classList.contains('doc-li')

const px = (v: number): string => `${(Math.round(v * 10) / 10).toFixed(1)}px`

interface Write {
  el: HTMLElement
  style: Record<string, string>
  data: Record<string, string | undefined>
}

interface ParaSpec {
  el: HTMLElement
  base: [number, number, number]
  pad: [number, number, number]
}

interface FloatSpec {
  el: HTMLElement
  side: 'left' | 'right'
  width: number
  height: number
}

export type HeaderObstaclesOf = (pageIdx: number) => readonly ObstacleRect[]

const lastWritten = new WeakMap<HTMLElement, string>()

export function syncWrapObstacles(
  pm: HTMLElement,
  factor: number,
  view: EditorView,
  planOf?: PlanOf,

  shadow?: ObstacleShadow,

  pageLeads?: ReadonlyMap<Element, number>,

  headerObstaclesOf?: HeaderObstaclesOf,
): boolean {
  const pmRect = pm.getBoundingClientRect()
  const rel = (r: DOMRect): ObstacleRect => ({
    left: (r.left - pmRect.left) / factor,
    right: (r.right - pmRect.left) / factor,
    top: (r.top - pmRect.top) / factor,
    bottom: (r.bottom - pmRect.top) / factor,
  })
  const writes: Write[] = []
  const paras: ParaSpec[] = []
  const lineFloats: FloatSpec[] = []
  let rects: ObstacleRect[] = []
  const floats: FloatBox[] = []

  const pmCs = headerObstaclesOf ? getComputedStyle(pm) : null
  const colLeftPm = pmCs ? parseFloat(pmCs.paddingLeft) || 0 : 0
  const seedHeader = (pageIdx: number, bodyTop: number) => {
    if (!headerObstaclesOf) return
    for (const o of headerObstaclesOf(pageIdx)) {
      rects.push({
        left: o.left + colLeftPm,
        right: o.right + colLeftPm,
        top: o.top + bodyTop,
        bottom: o.bottom + bodyTop,
        perLine: true,
      })
    }
  }
  const gapBottom = (el: Element | null): number | undefined =>
    el && isPageTurn(el) ? rel(el.getBoundingClientRect()).bottom : undefined
  seedHeader(0, pmCs ? parseFloat(pmCs.paddingTop) || 0 : 0)

  let domTurns = 0
  let cutTurns = 0
  for (const el of Array.from(pm.children) as HTMLElement[]) {
    if (el.classList.contains('page-gap')) {
      if (isPageTurn(el) && !insideFloatTable(el)) {
        domTurns++
        if (!pageLeads) {
          rects = []
          seedHeader(domTurns, gapBottom(el) ?? 0)
        }
      }
      continue
    }
    if (
      el.classList.contains('page-float-host') ||
      el.classList.contains('page-float-carry') ||
      el.classList.contains('page-repeat-header')
    ) {
      continue
    }
    const leadPage = pageLeads?.get(el)
    if (leadPage !== undefined) {
      cutTurns++
      rects = []
      seedHeader(
        leadPage,
        gapBottom(el.previousElementSibling) ?? rel(el.getBoundingClientRect()).top,
      )
    }
    if (el.classList.contains('doc-protected-floating')) {
      if (el.classList.contains('doc-protected-pagepinned')) continue
      collectWrapper(el, rel, rects, writes, factor, planOf, shadow)
      continue
    }
    if (!isTextBlock(el)) continue
    const imgs = sideImagesOf(el)
    if (rects.length === 0 && el.dataset.obsMode !== '1' && !(imgs.length && floats.length)) {
      recordFloats(imgs, rel, floats)
      continue
    }
    if (!placeParagraph(el, rel, rects, paras, lineFloats, factor, imgs, floats))
      recordFloats(imgs, rel, floats)
  }
  if (pageLeads && pageReaderShadow.enabled && domTurns !== cutTurns)
    pageReaderShadow.report('obstacleTurns', domTurns, cutTurns)
  let changed = false
  for (const w of writes) {
    const sig = JSON.stringify([w.style, w.data])
    if (lastWritten.get(w.el) !== sig) {
      lastWritten.set(w.el, sig)
      changed = true
    }
    for (const [k, v] of Object.entries(w.style)) {
      if (w.el.style.getPropertyValue(k) === v) continue
      if (v) w.el.style.setProperty(k, v)
      else w.el.style.removeProperty(k)
    }
    for (const [k, v] of Object.entries(w.data)) {
      if (w.el.dataset[k] === v) continue
      if (v === undefined) delete w.el.dataset[k]
      else w.el.dataset[k] = v
    }
  }
  const positions = new TopLevelPositions(view)
  const decos: Decoration[] = []
  for (const p of paras) {
    const range = positions.of(p.el)
    if (!range) continue
    const style = `padding-top:${px(p.base[0] + p.pad[0])};padding-left:${px(p.base[1] + p.pad[1])};padding-right:${px(p.base[2] + p.pad[2])}`
    const base = p.base.map((v) => Math.round(v * 10) / 10).join(' ')
    decos.push(
      Decoration.node(
        range.from,
        range.to,
        { style, 'data-obs-mode': '1', 'data-obs-base': base },
        { key: `obs-${style}-${base}` },
      ),
    )
  }
  for (const f of lineFloats) {
    const range = positions.of(f.el)
    if (!range) continue
    const style = `float:${f.side};width:${px(f.width)};height:${px(f.height)}`
    decos.push(
      Decoration.widget(
        range.from + 1,
        () => {
          const span = document.createElement('span')
          span.className = 'doc-hf-wrap-float'
          span.contentEditable = 'false'
          span.style.cssText = style
          return span
        },
        { side: -1, key: `hf-float-${style}` },
      ),
    )
  }
  const prev = key.getState(view.state)
  const prevKeys = (prev ? prev.find() : []).map(specKey).join('|')
  const nextKeys = decos.map(specKey).join('|')
  if (prevKeys !== nextKeys) {
    const next = DecorationSet.create(view.state.doc, decos)
    view.dispatch(view.state.tr.setMeta(key, next).setMeta('addToHistory', false))
    changed = true
  }
  return changed
}

const specKey = (d: Decoration): string => `${d.from}:${(d.spec as { key?: string }).key ?? ''}`

function collectWrapper(
  el: HTMLElement,
  rel: (r: DOMRect) => ObstacleRect,
  rects: ObstacleRect[],
  writes: Write[],
  factor: number,
  planOf?: PlanOf,
  shadow?: ObstacleShadow,
): void {
  const all = wrapperBoxes(el)
  const sides = all.filter((b) => b.dataset.wrapSide === '1')
  const data: Write['data'] = {}
  const wr = rel(el.getBoundingClientRect())
  const domTop = wr.top
  const facts = planOf
    ? wrapperObstacleFacts(el, planOf(el), wr.right - wr.left, factor)
    : undefined
  if (facts && shadow) shadowWrapper(el, facts, all, sides, wr, rel, shadow)
  dropWrapper(el, wr, rects, writes, factor)
  const sideCount = facts ? facts.sides.length : sides.length
  if (sideCount === 0) {
    if (el.dataset.obsBottom !== undefined) {
      writes.push({ el, style: {}, data: { obsBottom: undefined, obsMaxh: undefined } })
    }
    dropStrut(el, wr, rects, writes, factor)
    const bands = gapBandsOf(el, factor)
    if (!bands) {
      restoreBand(el, writes)
      return
    }
    for (const [a, b] of bands) {
      rects.push({
        left: wr.left,
        right: wr.right,
        top: wr.top + a,
        bottom: wr.top + b,
        band: true,
      })
    }
    collapseBand(el, rects, wr.top, rel, writes, factor)
    return
  }
  const wrTop = wr.top
  dropStrut(el, wr, rects, writes, factor)
  let bottom = 0
  let maxH = 0

  const boxRects = facts ? planBoxRects(facts, wr.left, domTop) : domBoxRects(sides, rel)
  for (const { r, dist } of boxRects) {
    const [l, rr, t, b] = dist
    rects.push({ left: r.left - l, right: r.right + rr, top: r.top - t, bottom: r.bottom + b })
    bottom = Math.max(bottom, r.bottom - wrTop)
    maxH = Math.max(maxH, r.bottom - r.top)
  }

  const allSides = facts ? facts.allSides : sides.length === all.length
  const bandKeep = facts ? facts.bandKeep : el.dataset.bandKeep === '1'
  if (allSides && !bandKeep && bottom > 0) {
    data.obsBottom = px(bottom)
    data.obsMaxh = px(maxH)
  } else {
    data.obsBottom = undefined
    data.obsMaxh = undefined
  }
  writes.push({ el, style: {}, data })
  syncBand(el, allSides, rects, wrTop, rel, writes, factor)
}

interface BoxRect {
  r: ObstacleRect
  dist: [number, number, number, number]
}

function planBoxRects(facts: ObstacleFacts, left: number, top: number): BoxRect[] {
  const out: BoxRect[] = []
  for (const b of facts.sides) {
    if (b.pageRelV || b.h === undefined || b.h <= 0) continue
    const o = obstacleBounds(b, b.h)
    out.push({
      r: { left: left + o.x, right: left + o.x + o.w, top: top + o.y, bottom: top + o.y + o.h },
      dist: b.dist,
    })
  }
  return out
}

function domBoxRects(sides: HTMLElement[], rel: (r: DOMRect) => ObstacleRect): BoxRect[] {
  const out: BoxRect[] = []
  for (const box of sides) {

    if (box.dataset.pageRelV === '1') continue
    const r = rel(box.getBoundingClientRect())
    if (r.bottom <= r.top) continue
    const dy = appliedFloatShift(box)
    r.top -= dy
    r.bottom -= dy
    out.push({ r, dist: distOf(box) })
  }
  return out
}

const OBSTACLE_TOL = 0.5

function shadowWrapper(
  el: HTMLElement,
  facts: ObstacleFacts,
  all: HTMLElement[],
  sides: HTMLElement[],
  wr: ObstacleRect,
  rel: (r: DOMRect) => ObstacleRect,
  shadow: ObstacleShadow,
): void {
  shadow.wrappers++
  const push = (cls: string, plan: unknown, scrape: unknown) =>
    shadow.diffs.push({ el, cls, plan, scrape })
  if (facts.sides.length !== sides.length) {
    push('obstacle.count', facts.sides.length, sides.length)
    return
  }
  if (facts.allSides !== (sides.length === all.length))
    push('obstacle.allSides', facts.allSides, sides.length === all.length)
  if (facts.bandKeep !== (el.dataset.bandKeep === '1'))
    push('obstacle.bandKeep', facts.bandKeep, el.dataset.bandKeep === '1')
  const bands = facts.bands.map(([a, b]) => `${a}:${b}`).join(' ')
  if (bands !== (el.dataset.bands ?? '')) push('obstacle.bands', bands, el.dataset.bands ?? '')
  const r1 = (n: number) => Math.round(n * 10) / 10
  facts.sides.forEach((b, i) => {
    const box = sides[i]
    const pageRelV = box.dataset.pageRelV === '1'
    if (b.pageRelV !== pageRelV) {
      push('obstacle.pageRelV', b.pageRelV, pageRelV)
      return
    }
    if (pageRelV) return
    shadow.boxes++
    const dist = distOf(box)
    if (b.dist.some((v, k) => Math.abs(v - dist[k]) > OBSTACLE_TOL))
      push('obstacle.dist', b.dist, dist)
    const r = rel(box.getBoundingClientRect())
    const dy = appliedFloatShift(box)
    const scrape = [r.left, r.top - dy, r.right, r.bottom - dy]
    if (b.h === undefined) {
      if (r.bottom - r.top > OBSTACLE_TOL) push('obstacle.height', undefined, r1(r.bottom - r.top))
      return
    }
    const o = obstacleBounds(b, b.h)
    const plan = [wr.left + o.x, wr.top + o.y, wr.left + o.x + o.w, wr.top + o.y + o.h]
    if (plan.some((v, k) => Math.abs(v - scrape[k]) > OBSTACLE_TOL))
      push('obstacle', plan.map(r1), scrape.map(r1))
  })
}

function syncBand(
  el: HTMLElement,
  allSides: boolean,

  rects: ObstacleRect[],
  wrTop: number,
  rel: (r: DOMRect) => ObstacleRect,
  writes: Write[],
  factor: number,
): void {
  const band = Math.round(parseFloat(el.dataset.band ?? '0') || 0)
  if (
    !allSides ||
    band <= 0 ||
    el.dataset.bandKeep === '1' ||
    el.dataset.bandBeside === '1' ||
    el.dataset.bandAdj !== undefined ||
    isWrapper(el.previousElementSibling) ||
    isWrapper(el.nextElementSibling)
  ) {
    restoreBand(el, writes)
    return
  }
  const line = lineOf(el, factor)
  if (line <= 0 || !plainFlowWithinBand(el, line, band, [], factor)) {
    restoreBand(el, writes)
    return
  }
  collapseBand(el, rects, wrTop, rel, writes, factor)
}

function collapseBand(
  el: HTMLElement,
  rects: ObstacleRect[],
  wrTop: number,
  rel: (r: DOMRect) => ObstacleRect,
  writes: Write[],
  factor: number,
): void {
  const strut = strutOf(el)
  const line = lineOf(el, factor)
  if (!strut || line <= 0) {
    restoreBand(el, writes)
    return
  }
  const wr = rel(el.getBoundingClientRect())
  const lineTop =
    wrTop + (strut.getBoundingClientRect().top - el.getBoundingClientRect().top) / factor
  const drop = placeLine(rects, lineTop, line, wr.left, wr.right, 0).top - lineTop
  writes.push({ el, style: { 'min-height': px(line + drop) }, data: { obsBand: '1' } })
  writes.push({
    el: strut,
    style: { 'padding-top': drop > 0.5 ? px(drop) : '' },
    data: { obsDrop: drop > 0.5 ? px(drop) : undefined },
  })
}

function plainFlowWithinBand(
  el: HTMLElement,
  line: number,
  band: number,
  bands: ReadonlyArray<readonly [number, number]>,
  factor: number,
): boolean {
  let acc = line
  for (
    let sib = el.nextElementSibling as HTMLElement | null;
    sib && acc < band;
    sib = sib.nextElementSibling as HTMLElement | null
  ) {
    if (sib.classList.contains('page-gap') || sib.classList.contains('page-float-host')) continue
    const sibStrut = isWrapper(sib) ? strutOf(sib) : null
    if (!isTextBlock(sib) && !sibStrut) return false
    const cs = getComputedStyle(sib)
    if (bands.length === 0) {
      acc +=
        (sibStrut ?? sib).getBoundingClientRect().height / factor +
        (parseFloat(cs.marginTop) || 0) +
        (parseFloat(cs.marginBottom) || 0)
      continue
    }

    const applied = sibStrut
      ? parseFloat(sib.dataset.obsWrapDrop ?? '') || 0
      : sib.dataset.obsMode === '1'
        ? (parseFloat(cs.paddingTop) || 0) -
          (Number((sib.dataset.obsBase ?? '').split(' ')[0]) || 0)
        : 0
    const mt = (parseFloat(cs.marginTop) || 0) - (sibStrut ? applied : 0)
    const h =
      (sibStrut ?? sib).getBoundingClientRect().height / factor -
      (sibStrut ? parseFloat(sibStrut.style.paddingTop) || 0 : applied)
    let top = acc + mt
    for (const [a, b] of bands) if (a < top + h && b > top) top = b + mt
    acc = top + h + (parseFloat(cs.marginBottom) || 0)
  }
  return true
}

function gapBandsOf(el: HTMLElement, factor: number): Array<[number, number]> | null {
  if (
    el.dataset.bandKeep === '1' ||
    el.dataset.bandBeside === '1' ||
    el.dataset.bandAdj !== undefined ||
    isWrapper(el.previousElementSibling) ||
    isWrapper(el.nextElementSibling)
  ) {
    return null
  }
  const band = Math.round(parseFloat(el.dataset.band ?? '0') || 0)
  if (band <= 0) return null
  const line = lineOf(el, factor)
  if (line <= 0) return null
  const merged = bandGapRows(
    (el.dataset.bands ?? '').split(' ').map((s) => s.split(':').map(Number) as [number, number]),
    line,
  )
  return merged && plainFlowWithinBand(el, line, band, merged, factor) ? merged : null
}

export function bandGapRows(
  bands: ReadonlyArray<readonly [number, number]>,
  line: number,
): Array<[number, number]> | null {
  const sorted = bands
    .filter(([a, b]) => Number.isFinite(a) && Number.isFinite(b) && b > a)
    .sort((a, b) => a[0] - b[0])
  const merged: Array<[number, number]> = []
  for (const [a, b] of sorted) {
    const last = merged[merged.length - 1]
    if (last && a <= last[1]) last[1] = Math.max(last[1], b)
    else merged.push([a, b])
  }
  if (merged.length === 0) return null
  let gap = merged[0][0] - line
  for (let i = 1; i < merged.length; i++) gap = Math.max(gap, merged[i][0] - merged[i - 1][1])
  return gap >= MIN_BAND_GAP ? merged : null
}

function dropWrapper(
  el: HTMLElement,
  wr: ObstacleRect,
  rects: ObstacleRect[],
  writes: Write[],
  factor: number,
): void {
  const bands = rects.filter((r) => r.band)
  const applied = parseFloat(el.dataset.obsWrapDrop ?? '') || 0
  if (bands.length === 0 && !applied) return
  const strut = strutOf(el)
  const line = lineOf(el, factor)
  let drop = 0
  if (strut && line > 0 && bands.length) {
    const lineTop =
      wr.top -
      applied +
      (strut.getBoundingClientRect().top - el.getBoundingClientRect().top) / factor
    drop = placeLine(bands, lineTop, line, wr.left, wr.right, 0).top - lineTop
  }
  if (drop > 0.5) {
    const base =
      el.dataset.obsWrapBase !== undefined ? el.dataset.obsWrapBase : el.style.marginTop || ''
    const baseMt = parseFloat(base) || 0
    writes.push({
      el,
      style: { 'margin-top': px(baseMt + drop) },
      data: { obsWrapDrop: px(drop), obsWrapBase: base },
    })
    wr.top -= applied - drop
    wr.bottom -= applied - drop
  } else if (applied) {
    writes.push({
      el,
      style: { 'margin-top': el.dataset.obsWrapBase || '' },
      data: { obsWrapDrop: undefined, obsWrapBase: undefined },
    })
    wr.top -= applied
    wr.bottom -= applied
  }
}

const strutOf = (el: HTMLElement): HTMLElement | null =>
  el.querySelector<HTMLElement>(':scope > .doc-anchor-strut, :scope > .doc-textbox-stray')

const lineOf = (el: HTMLElement, factor: number): number => {
  const strut = strutOf(el)
  if (!strut) return 0
  return strut.getBoundingClientRect().height / factor - (parseFloat(strut.style.paddingTop) || 0)
}

function dropStrut(
  el: HTMLElement,
  wr: ObstacleRect,
  rects: ObstacleRect[],
  writes: Write[],
  factor: number,
): void {
  const strut = strutOf(el)
  if (!strut) return
  const strutPad = parseFloat(strut.style.paddingTop) || 0
  const ownPad = strut.dataset.obsDrop !== undefined
  const line = strut.getBoundingClientRect().height / factor - strutPad
  if (line <= 0) return
  const lineTop =
    wr.top + (strut.getBoundingClientRect().top - el.getBoundingClientRect().top) / factor
  const drop = rects.length
    ? placeLine(rects, lineTop, line, wr.left, wr.right, 0).top - lineTop
    : 0
  if (drop > 0.5) {
    writes.push({ el: strut, style: { 'padding-top': px(drop) }, data: { obsDrop: px(drop) } })
  } else if (ownPad) {
    writes.push({ el: strut, style: { 'padding-top': '' }, data: { obsDrop: undefined } })
  }
}

function restoreBand(el: HTMLElement, writes: Write[]): void {
  if (el.dataset.obsBand !== '1') return
  const band = Math.round(parseFloat(el.dataset.band ?? '0') || 0)
  writes.push({
    el,
    style: { 'min-height': band > 0 ? `${band}px` : '' },
    data: { obsBand: undefined },
  })
}

const isWrapper = (el: Element | null): boolean =>
  !!el &&
  el.classList.contains('doc-protected-floating') &&
  !el.classList.contains('doc-protected-pagepinned')

function firstWord(el: HTMLElement): Range | null {
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, {
    acceptNode: (n) =>
      /\S/.test(n.nodeValue ?? '') && !n.parentElement?.closest('.doc-textbox, .doc-anchor-strut')
        ? NodeFilter.FILTER_ACCEPT
        : NodeFilter.FILTER_SKIP,
  })
  const node = walker.nextNode() as Text | null
  if (!node) return null
  const m = /^(\s*)(\S+)/.exec(node.nodeValue ?? '')
  if (!m) return null
  const range = document.createRange()
  range.setStart(node, m[1].length)
  range.setEnd(node, m[1].length + m[2].length)
  return range
}

function placeParagraph(
  el: HTMLElement,
  rel: (r: DOMRect) => ObstacleRect,
  rects: ObstacleRect[],
  paras: ParaSpec[],
  lineFloats: FloatSpec[],
  factor: number,
  imgs: readonly HTMLElement[],
  floats: readonly FloatBox[],
): boolean {
  const cs = getComputedStyle(el)

  let base = (el.dataset.obsBase ?? '').split(' ').map(Number)
  if (el.dataset.obsMode !== '1' || base.length !== 3 || base.some((v) => !Number.isFinite(v))) {
    base = [
      parseFloat(cs.paddingTop) || 0,
      parseFloat(cs.paddingLeft) || 0,
      parseFloat(cs.paddingRight) || 0,
    ]
  }
  const applied = el.dataset.obsMode === '1' ? (parseFloat(cs.paddingTop) || 0) - base[0] : 0
  const r = rel(el.getBoundingClientRect())
  const border = [
    parseFloat(cs.borderTopWidth) || 0,
    parseFloat(cs.borderLeftWidth) || 0,
    parseFloat(cs.borderRightWidth) || 0,
  ]
  const top = r.top + border[0] + base[0]
  const colLeft = r.left + border[1] + base[1]
  const colRight = r.right - border[2] - base[2]
  const lh = parseFloat(cs.lineHeight)
  const lineH =
    Number.isFinite(lh) && lh > 0
      ? lh
      : Math.max(1, r.bottom - r.top - applied - base[0] - border[0])
  const hits = rects.filter(
    (o) => o.top < top + lineH && o.bottom > top && o.right > colLeft && o.left < colRight,
  )
  const external = hits.length > 0
  if (!external && imgs.length === 0) return false

  const word = firstWord(el)
  const needW = word
    ? Array.from(word.getClientRects()).reduce((w, r) => w + r.width, 0) / factor
    : 0

  const marginLeft = parseFloat(cs.getPropertyValue('--doc-margin-left')) || 0
  const marginRight = parseFloat(cs.getPropertyValue('--doc-margin-right')) || 0

  const colEdge = r.left - (cs.direction === 'rtl' ? 0 : parseFloat(cs.marginLeft) || 0) + border[1]
  const own: ObstacleRect[] = []
  let stacked = false
  for (const img of imgs) {
    const b = img.getBoundingClientRect()
    if (b.height <= 0) continue
    const w = b.width / factor
    const h = b.height / factor
    const x = parseFloat(img.dataset.obsX ?? '')

    const left = Number.isFinite(x)
      ? Math.max(
          colEdge - marginLeft,
          Math.min(
            colEdge + x - (img.dataset.obsXFrom === 'page' ? marginLeft : 0),
            r.right - border[2] + marginRight - w,
          ),
        )
      : sideOf(img) === 'right'
        ? colRight - w
        : colLeft
    const y = top + (parseFloat(img.dataset.obsY ?? '') || 0)
    const [l, rr, t, bt] = distOf(img)
    const rect = { left: left - l, right: left + w + rr, top: y - t, bottom: y + h + bt }
    own.push(rect)

    if (floatStacks({ side: sideOf(img), ...rect, top: Math.min(top, rect.top) }, floats))
      stacked = true
  }
  if (!external && !stacked) return false
  const all = own.length ? [...rects, ...own] : rects
  const p = placeLine(all, top, lineH, colLeft, colRight, needW)
  rects.push(...own)

  if (!own.length && p.top === top && hits.every((o) => o.perLine)) {
    const side = p.left > colLeft ? 'left' : p.right < colRight ? 'right' : null
    if (side) {
      const paraBottom = r.bottom - (parseFloat(cs.borderBottomWidth) || 0)
      const height = Math.min(Math.max(...hits.map((o) => o.bottom)), paraBottom) - top
      const width = side === 'left' ? p.left - colLeft : colRight - p.right
      lineFloats.push({ el, side, width, height })
      return true
    }
  }

  const bandHit = rects.some(
    (o) =>
      o.band && o.top < top + lineH && o.bottom > top && o.right > colLeft && o.left < colRight,
  )
  const padTop = p.top - top + (bandHit && p.top - top > 0.5 ? parseFloat(cs.marginTop) || 0 : 0)
  paras.push({
    el,
    base: [base[0], base[1], base[2]],
    pad: [padTop, p.left - colLeft, colRight - p.right],
  })
  return true
}
