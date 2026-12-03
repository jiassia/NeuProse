import { Extension } from '@tiptap/core'
import { Plugin, PluginKey, type EditorState, type Transaction } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import type { EditorView } from '@tiptap/pm/view'
import type { LineAnchor } from '../pagination'
import type { RowFillPatch } from '../pagination-types'
import { rangeSlot } from '../dom-range'
import { additiveParagraphSpacing, autoLineMultOf } from '../line-metrics'
import type { PlanOf } from '../pagination-plan'
import {
  flowOffsetAt,
  learnGapFlowTops,
  pagePaperEdges,
  pageReaderShadow,
  topPushAt,
  type FlowCarry,
  type GapLedgerEntry,
  type PageCut,
} from '../pagination-cuts'
import { pageOfY as pageOfCut } from '../pagination-slices'
import { TopLevelPositions } from './top-level-pos'
import { appliedFloatShift, floatShiftTarget, layoutHealth, writeFloatShift } from './layout-health'

const anchorRange = rangeSlot()

const key = new PluginKey<DecorationSet>('paginationGaps')

export class LayoutBatch {
  private readonly metas: Array<[PluginKey | string, unknown]> = []
  private readonly after: Array<() => void> = []

  constructor(private readonly view: EditorView) {}

  set(key: PluginKey | string, value: unknown): void {
    this.metas.push([key, value])
  }

  then(fn: () => void): void {
    this.after.push(fn)
  }

  commit(): void {
    if (this.metas.length > 0) {
      let tr = this.view.state.tr.setMeta('addToHistory', false)
      for (const [k, v] of this.metas) tr = tr.setMeta(k, v)
      this.view.dispatch(tr)
    }
    for (const fn of this.after) fn()
  }
}

export const PaginationGapsExtension = Extension.create({
  name: 'paginationGaps',

  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, set) {
            const next = tr.getMeta(key) as DecorationSet | undefined
            if (next) return next
            let removed: Set<unknown> | null = null
            const mapped = set.map(tr.mapping, tr.doc, {
              onRemove: (spec) => (removed ??= new Set()).add(spec),
            })
            if (!removed) return mapped
            const kept = keptGaps(set, mapped, removed, tr)
            return kept.length > 0 ? mapped.add(tr.doc, kept) : mapped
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

interface GapWidgetSpec {
  side: number
  key: string
  gapKind: GapKind
  toDOM: () => HTMLElement

  inlineDOM?: () => HTMLElement
}

const KEEP_GAP_MAX_DELETED = 200

function keptGaps(
  old: DecorationSet,
  mapped: DecorationSet,
  removed: Set<unknown>,
  tr: Transaction,
): Decoration[] {
  const taken = new Set(
    mapped.find(undefined, undefined, (spec) => spec.gapKind != null).map((d) => d.from),
  )
  const out: Decoration[] = []
  for (const d of old.find(undefined, undefined, (spec) => removed.has(spec))) {
    const spec = d.spec as Partial<GapWidgetSpec>
    if ((spec.gapKind !== 'block' && spec.gapKind !== 'inline') || !spec.toDOM) continue
    let p = d.from
    let deleted = 0
    for (const map of tr.mapping.maps) {
      map.forEach((oldStart, oldEnd) => {
        if (oldStart <= p && p <= oldEnd) deleted += oldEnd - oldStart
      })
      p = map.map(p, -1)
    }
    if (deleted > KEEP_GAP_MAX_DELETED || taken.has(p)) continue
    const $p = tr.doc.resolve(p)
    let widget: Decoration | null = null
    if ($p.depth === 0) {
      if (spec.gapKind === 'block') widget = Decoration.widget(p, spec.toDOM, spec)
    } else if ($p.parent.inlineContent) {
      if (spec.gapKind === 'inline') widget = Decoration.widget(p, spec.toDOM, spec)
      else if (spec.inlineDOM) {

        const joined: GapWidgetSpec = {
          side: -1,
          key: `${spec.key}-joined`,
          gapKind: 'inline',
          toDOM: spec.inlineDOM,
        }
        widget = Decoration.widget(p, joined.toDOM, joined)
      }
    }
    if (!widget) continue
    taken.add(p)
    out.push(widget)
  }
  return out
}

const rowFillKey = new PluginKey<DecorationSet>('paginationRowFills')

export const RowFillsExtension = Extension.create({
  name: 'paginationRowFills',
  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key: rowFillKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, set) {
            const next = tr.getMeta(rowFillKey) as DecorationSet | undefined
            if (next) return next
            return set.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return rowFillKey.getState(state)
          },
        },
      }),
    ]
  },
})

export function rowFillAttrs(
  targetPx: number,
  extraPx = 0,
  gapPx = 0,
): { style: string; 'data-split-extra'?: string } {

  const h = Math.round(targetPx - gapPx)
  const extra = extraPx > 0 ? h + gapPx - (targetPx - extraPx) : 0
  return { style: `height:${h}px`, ...(extra > 0 ? { 'data-split-extra': extra.toFixed(1) } : {}) }
}

export function canvasZoomOf(zoomEl: { style: { zoom: string } } | null, fallback: number): number {
  if (!zoomEl) return fallback
  const z = parseFloat(zoomEl.style.zoom || '1')
  return Number.isFinite(z) && z > 0 ? z : 1
}

function rowGapPx(tr: Element): number {
  const table = tr.closest('table')
  if (!table) return 0
  const cs = getComputedStyle(table)
  if (cs.borderCollapse !== 'separate') return 0
  const parts = cs.borderSpacing.split(' ')
  return parseFloat(parts[1] ?? parts[0]) || 0
}

export function rowFillsSig(fills: readonly RowFillPatch[]): string {
  return fills
    .map(
      (f) =>
        `${Math.round(f.blockTop)}:${f.row}:${Math.round(f.targetPx)}:${Math.round(f.extraPx ?? 0)}`,
    )
    .join(',')
}

export function setRowFills(
  view: EditorView,
  fills: Array<{ el: Element; targetPx: number; extraPx?: number }>,
  batch?: LayoutBatch,
): void {
  const decos: Decoration[] = []
  for (const [i, fill] of fills.entries()) {
    const attrs = rowFillAttrs(fill.targetPx, fill.extraPx, rowGapPx(fill.el))
    try {
      const $inside = view.state.doc.resolve(view.posAtDOM(fill.el, 0))
      for (let d = $inside.depth; d > 0; d--) {
        if ($inside.node(d).type.name !== 'docTableRow') continue
        decos.push(
          Decoration.node($inside.before(d), $inside.after(d), attrs, {
            key: `row-fill-${i}-${attrs.style}-${attrs['data-split-extra'] ?? ''}`,
          }),
        )
        break
      }
    } catch {

    }
  }
  const next = DecorationSet.create(view.state.doc, decos)
  const prev = rowFillKey.getState(view.state)
  if (!prev || !sameGaps(prev, next)) {
    if (batch) batch.set(rowFillKey, next)
    else view.dispatch(view.state.tr.setMeta(rowFillKey, next).setMeta('addToHistory', false))
  }
}

export function setOversizeClips(
  view: EditorView,
  clips: Array<{ el: HTMLElement; clipPx: number }>,
): void {
  const obs = (view as unknown as { domObserver?: { stop(): void; start(): void } }).domObserver
  obs?.stop()
  try {
    const want = new Map(clips.map((c) => [c.el, c.clipPx]))
    for (const el of Array.from(view.dom.querySelectorAll<HTMLElement>('[data-oversize-clip]'))) {
      if (want.has(el)) continue
      el.removeAttribute('data-oversize-clip')
      el.classList.remove('doc-oversize-clip')
      el.style.removeProperty('max-height')
    }
    for (const [el, clipPx] of want) {
      const px = clipPx.toFixed(1)
      if (el.dataset.oversizeClip === px) continue
      el.dataset.oversizeClip = px
      el.classList.add('doc-oversize-clip')
      el.style.maxHeight = `${px}px`
    }
  } finally {
    obs?.start()
  }
}

const floatVKey = new PluginKey<DecorationSet>('paginationFloatVShifts')

export const FloatVShiftsExtension = Extension.create({
  name: 'paginationFloatVShifts',
  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key: floatVKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, set) {
            const next = tr.getMeta(floatVKey) as DecorationSet | undefined
            if (next) return next
            return set.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return floatVKey.getState(state)
          },
        },
      }),
    ]
  },
})

export interface FloatShiftState {

  dyPx: number
  flow: boolean
}

export function floatShiftsOf(state: EditorState): (pos: number) => FloatShiftState | undefined {
  const set = floatVKey.getState(state)
  if (!set) return () => undefined
  const byPos = new Map<number, FloatShiftState>()
  for (const d of set.find()) {
    const spec = d.spec as { flow?: boolean; dy?: number }
    if (spec.flow) byPos.set(d.from, { dyPx: 0, flow: true })
    else if (typeof spec.dy === 'number') byPos.set(d.from, { dyPx: spec.dy, flow: false })
  }
  return (pos) => byPos.get(pos)
}

export function floatCarriesOf(state: EditorState): (pos: number) => number | undefined {
  const set = floatVKey.getState(state)
  if (!set) return () => undefined
  const byPos = new Map<number, number>()
  for (const d of set.find(undefined, undefined, (spec) => typeof spec.carry === 'number'))
    byPos.set(d.from, (byPos.get(d.from) ?? 0) + (d.spec as { carry: number }).carry)
  return (pos) => byPos.get(pos)
}

export const floatFlowChangedMeta = 'paginationFloatFlowChanged'

export function insideFloatTable(el: Element): boolean {
  const t = el.parentElement?.closest('.doc-table-float-left, .doc-table-float-right')
  return !!t && !t.classList.contains('doc-table-float-flow')
}

export function setFloatVShifts(
  view: EditorView,
  shifts: Array<{ el: Element; dyPx: number; flow?: boolean; carryPx?: number; pull?: boolean }>,
  batch?: LayoutBatch,
): void {
  const decos: Decoration[] = []
  const flowKeys: string[] = []
  const positions = new TopLevelPositions(view)
  for (const [i, shift] of shifts.entries()) {
    if (shift.carryPx !== undefined) {
      const carry = Math.round(shift.carryPx * 10) / 10
      if (carry < 0.5) continue
      try {
        const pos =
          positions.of(shift.el)?.from ??
          view.state.doc.resolve(view.posAtDOM(shift.el, 0)).before(1)
        decos.push(
          Decoration.widget(
            pos,
            () => {
              const div = document.createElement('div')
              div.className = 'page-float-carry'
              div.contentEditable = 'false'
              div.style.height = `${carry}px`
              return div
            },
            { side: -1, key: `tblp-carry-${i}-${carry}`, carry },
          ),
        )
      } catch {

      }
      continue
    }
    const dy = Math.round(shift.dyPx * 10) / 10
    if (!shift.flow && Math.abs(dy) < 0.5) continue
    try {

      const top = shift.el.parentElement === view.dom ? positions.of(shift.el) : null
      let range: [number, number] | null = null

      const leaf = top ? view.state.doc.nodeAt(top.from) : null
      if (leaf && leaf.type.name === 'docProtected' && leaf.content.size === 0) {
        range = [top!.from, top!.from + leaf.nodeSize]
      } else {
        const $inside = view.state.doc.resolve(top ? top.from + 1 : view.posAtDOM(shift.el, 0))
        for (let d = $inside.depth; d > 0; d--) {
          const name = $inside.node(d).type.name
          if (name !== 'docTable' && name !== 'docProtected') continue
          range = [$inside.before(d), $inside.after(d)]
          break
        }
      }
      if (range) {
        const [from, to] = range
        if (shift.flow) {
          flowKeys.push(String(from))
          decos.push(
            Decoration.node(
              from,
              to,
              { class: 'doc-table-float-flow' },
              { key: `tblp-flow-${i}`, flow: true },
            ),
          )
        } else if (shift.pull) {

          decos.push(
            Decoration.node(
              from,
              to,
              { style: `--float-pull-dy:${dy}px` },
              { key: `float-pull-${i}-${dy}`, pull: dy },
            ),
          )
        } else {
          decos.push(
            Decoration.node(
              from,
              to,
              { style: `--tblp-dy:${dy}px`, 'data-tblp-dy': String(dy) },
              { key: `tblp-dy-${i}-${dy}`, dy },
            ),
          )
        }
      }
    } catch {

    }
  }
  const next = DecorationSet.create(view.state.doc, decos)
  const prev = floatVKey.getState(view.state)
  if (!prev || !sameGaps(prev, next)) {
    const prevFlow = (prev?.find(undefined, undefined, (spec) => spec.flow === true) ?? [])
      .map((d) => String(d.from))
      .sort()
    const flowChanged = prevFlow.join(',') !== flowKeys.sort().join(',')
    layoutHealth.count('floatFlow', setDelta(prevFlow, flowKeys))
    const isCarry = (spec: { carry?: number }) => typeof spec.carry === 'number'
    const isDy = (spec: { flow?: boolean; carry?: number }) => spec.flow !== true && !isCarry(spec)
    layoutHealth.count(
      'tblpDy',
      setDelta(
        (prev?.find(undefined, undefined, isDy) ?? []).map(decoKey),
        next.find(undefined, undefined, isDy).map(decoKey),
      ),
    )
    layoutHealth.count(
      'carry',
      setDelta(
        (prev?.find(undefined, undefined, isCarry) ?? []).map(decoKey),
        next.find(undefined, undefined, isCarry).map(decoKey),
      ),
    )
    if (batch) {
      batch.set(floatVKey, next)
      batch.set(floatFlowChangedMeta, flowChanged)
    } else {
      view.dispatch(
        view.state.tr
          .setMeta(floatVKey, next)
          .setMeta(floatFlowChangedMeta, flowChanged)
          .setMeta('addToHistory', false),
      )
    }
  }
}

export interface GapMetrics {
  marginTop: number
  marginBottom: number

  marginLeft: number
  marginRight: number

  sectionMarginLeft?: number
  sectionMarginRight?: number
  sectionMarginTop?: number

  pageLeft?: number
  pageWidth?: number

  bodyPad?: number

  bodyMarginBottom?: number

  bodyHeight?: number
}

export const GAP_BAND = 28

export type GapKind = 'block' | 'inline' | 'table' | 'cut' | 'cell'

export const PAGE_TURN_SEL = '.page-gap:not(.page-gap-carry)'

export function isPageTurn(el: Element): boolean {
  return el.classList.contains('page-gap') && !el.classList.contains('page-gap-carry')
}

export function stampGapFlowTops(
  pm: HTMLElement,
  cuts: readonly PageCut[],
  origin: number,
  factor: number,
): void {
  const tops = Array.from(pm.querySelectorAll<HTMLElement>(PAGE_TURN_SEL)).map(
    (el) => (el.getBoundingClientRect().top - origin) / factor,
  )
  if (!learnGapFlowTops(cuts, tops))
    pageReaderShadow.report('gapCount', tops.length, cuts.filter((c) => c.gap).length)
}

export function gapLedgerOf(
  gaps: readonly PageGapSpec[],
  overlayPages: readonly number[],
): GapLedgerEntry[] {
  const out: GapLedgerEntry[] = []
  for (const gap of gaps) {
    if (gap.page === undefined || ('el' in gap && gap.carryPx !== undefined)) continue
    const m = gap.metrics
    const kind: GapKind = 'el' in gap ? 'block' : (gap.kind ?? 'inline')
    const cut = kind === 'cut'
    out.push({
      page: gap.page,
      kind,
      heightPx: cut ? 0 : m.marginBottom + GAP_BAND + m.marginTop,
      marginBottomPx: cut ? 0 : m.marginBottom,
      marginTopPx: cut ? 0 : m.marginTop,
      marginLeftPx: cut ? 0 : (m.sectionMarginLeft ?? m.marginLeft),
      ...(!cut && m.sectionMarginTop !== undefined
        ? { topPushPx: Math.max(0, m.marginTop - m.sectionMarginTop) }
        : {}),
      pullUpPx: cut || kind === 'table' ? 0 : (gap.pullUp ?? 0),
      repeatHeaderPx: gap.repeatHeaderPx ?? 0,
      ...(gap.floatGap ? { floatGap: true } : {}),
      ...(m.pageLeft !== undefined && m.pageWidth !== undefined
        ? { pageBox: { left: m.pageLeft, width: m.pageWidth } }
        : {}),
    })
  }
  for (const page of overlayPages)
    out.push({
      page,
      kind: 'cut',
      heightPx: 0,
      marginBottomPx: 0,
      marginTopPx: 0,
      marginLeftPx: 0,
      pullUpPx: 0,
      repeatHeaderPx: 0,
    })
  return out
}

export function makeGapEl(m: GapMetrics, kind: GapKind, cols?: number): HTMLElement {
  const gap = document.createElement(kind === 'table' ? 'tr' : 'div')
  gap.contentEditable = 'false'
  if (m.pageLeft !== undefined && m.pageWidth !== undefined) {
    gap.style.setProperty('--gap-page-x', `${m.pageLeft}px`)
    gap.style.setProperty('--gap-page-w', `${m.pageWidth}px`)
  }
  if (kind === 'cut') {

    gap.className = 'page-gap-cut'
    return gap
  }
  gap.style.height = `${m.marginBottom + GAP_BAND + m.marginTop}px`
  gap.style.setProperty('--gap-mb', `${m.marginBottom}px`)
  gap.style.setProperty('--gap-body-mb', `${m.bodyMarginBottom ?? m.marginBottom}px`)
  if (m.bodyPad) gap.dataset.bodyPad = m.bodyPad.toFixed(1)
  if (m.bodyHeight) gap.dataset.bodyHeight = m.bodyHeight.toFixed(1)
  gap.style.setProperty('--gap-mt', `${m.marginTop}px`)

  gap.style.setProperty('--gap-ml', `${m.sectionMarginLeft ?? m.marginLeft}px`)
  gap.style.setProperty('--gap-mr', `${m.sectionMarginRight ?? m.marginRight}px`)
  if (kind === 'table') {

    gap.className = 'page-gap page-gap-inline page-gap-table'
    const cell = document.createElement('td')

    cell.colSpan = Math.max(1, Math.round(cols ?? 1))
    cell.contentEditable = 'false'
    const fill = document.createElement('div')
    fill.className = 'page-gap-table-fill page-gap-paper'
    cell.appendChild(fill)
    gap.appendChild(cell)
    return gap
  }
  gap.className =
    kind === 'cell'
      ?
        'page-gap page-gap-paper page-gap-inline page-gap-cell'
      : kind === 'inline'
        ? 'page-gap page-gap-paper page-gap-inline'
        : 'page-gap page-gap-paper'
  gap.style.marginLeft = `-${m.marginLeft}px`
  gap.style.marginRight = `-${m.marginRight}px`

  if (kind !== 'block') gap.style.width = `calc(100% + ${m.marginLeft + m.marginRight}px)`
  return gap
}

export type PageGapSpec = {
  metrics: GapMetrics

  notes?: HTMLElement
  notesKey?: string

  hfEls?: HTMLElement[]
  hfKey?: string

  repeatHeaderEls?: HTMLElement[]
  repeatHeaderKey?: string

  suppressLeadMt?: boolean

  leadMtPx?: number

  pullUp?: number

  boundaryY?: number

  page?: number

  repeatHeaderPx?: number

  floatGap?: true

  cols?: number
} & (
  | {
      el: HTMLElement

      carryPx?: number
    }
  | { pos: number; kind?: Exclude<GapKind, 'block'> }
)

export function setPageGaps(
  view: EditorView,
  gaps: PageGapSpec[],

  firstPageEls?: { els: HTMLElement[]; key: string },
  batch?: LayoutBatch,
): void {
  const positions = new TopLevelPositions(view)
  const decos: Decoration[] = []
  if (firstPageEls?.els.length) {
    decos.push(
      Decoration.widget(
        0,
        () => {
          const wrap = document.createElement('div')
          wrap.className = 'page-float-host page-first-floats'
          wrap.contentEditable = 'false'
          for (const el of firstPageEls.els) wrap.appendChild(el)
          return wrap
        },
        { side: -1, key: `page-first-floats-${firstPageEls.key}` },
      ),
    )
  }
  let ordinal = -1
  for (const gap of gaps) {
    ordinal++
    const { metrics, notes, hfEls } = gap
    let pos: number
    let kind: GapKind
    if ('el' in gap) {
      kind = 'block'
      try {
        let after: number
        const range = positions.of(gap.el)
        if (range) ({ from: pos, to: after } = range)
        else {
          const $inside = view.state.doc.resolve(view.posAtDOM(gap.el, 0))
          pos = $inside.before(1)
          after = $inside.after(1)
        }
        if (gap.carryPx !== undefined) {
          const carry = Math.round(gap.carryPx)
          decos.push(
            Decoration.widget(
              pos,
              () => {
                const div = document.createElement('div')
                div.className = 'page-gap page-gap-carry'
                div.contentEditable = 'false'
                div.style.height = `${carry}px`
                return div
              },
              { side: -1, key: `page-gap-carry-${ordinal}-${carry}` },
            ),
          )
          continue
        }
        if (gap.suppressLeadMt)
          decos.push(
            Decoration.node(
              pos,
              after,
              { class: 'page-break-lead' },
              { key: `page-lead-${ordinal}` },
            ),
          )
        else if (gap.leadMtPx !== undefined) {
          const mt = Math.round(gap.leadMtPx * 100) / 100
          decos.push(
            Decoration.node(
              pos,
              after,
              { class: 'page-break-lead-trim', style: `--lead-mt: ${mt}px` },
              { key: `page-lead-trim-${ordinal}-${mt}` },
            ),
          )
        }
      } catch {
        continue
      }
    } else {
      pos = gap.pos
      kind = gap.kind ?? 'inline'
    }

    const mKey = `${metrics.marginTop},${metrics.marginBottom},${metrics.bodyMarginBottom ?? -1},${metrics.marginLeft},${metrics.marginRight},${Math.round(gap.pullUp ?? 0)},${Math.round(gap.boundaryY ?? -1)},${gap.cols ?? 0},${Math.round(metrics.pageLeft ?? -1)}`
    const build = (as: GapKind) => {
      const el = makeGapEl(metrics, as, gap.cols)

      if (gap.pullUp && as !== 'cut' && as !== 'table') el.style.marginTop = `-${gap.pullUp}px`

      const paper = el.classList.contains('page-gap-paper')
        ? el
        : el.querySelector('.page-gap-paper')
      if (paper) {
        if (notes) paper.appendChild(notes)
        for (const hf of hfEls ?? []) paper.appendChild(hf)
      }
      return el
    }
    const toDOM = () => build(kind)
    const spec: GapWidgetSpec = {
      side: -1,

      key: `page-gap-${kind}-${ordinal}-${mKey}${gap.notesKey ? `-${gap.notesKey}` : ''}${gap.hfKey ? `-${gap.hfKey}` : ''}`,
      gapKind: kind,
      toDOM,
      inlineDOM: kind === 'block' ? () => build('inline') : undefined,
    }
    decos.push(Decoration.widget(pos, toDOM, spec))

    if (kind === 'table' && gap.repeatHeaderEls?.length) {
      gap.repeatHeaderEls.forEach((rowEl, i) => {
        decos.push(
          Decoration.widget(pos, () => rowEl, {
            side: 0,
            key: `page-gap-rh-${pos}-${i}-${gap.repeatHeaderKey ?? ''}`,
          }),
        )
      })
    }
  }
  const next = DecorationSet.create(view.state.doc, decos)
  const prev = key.getState(view.state)
  if (!prev || !sameGaps(prev, next)) {
    if (batch) batch.set(key, next)
    else view.dispatch(view.state.tr.setMeta(key, next).setMeta('addToHistory', false))
  }

  const bridge = () => {
    const obs = (view as unknown as { domObserver?: { stop(): void; start(): void } }).domObserver
    obs?.stop()
    try {
      syncPhantomRowspans(view.dom as HTMLElement)
    } finally {
      obs?.start()
    }
  }
  if (batch) batch.then(bridge)
  else bridge()
}

function anchorTop(a: LineAnchor): number | null {
  if (a.node instanceof Element) return a.node.getBoundingClientRect().top
  if (a.node.length > 0) {
    const range = anchorRange()
    range.setStart(a.node, Math.min(a.charOffset, a.node.length - 1))
    range.setEnd(a.node, Math.min(a.charOffset + 1, a.node.length))
    for (const r of range.getClientRects()) if (r.height > 0) return r.top
  }
  return a.node.parentElement?.getBoundingClientRect().top ?? null
}

export function syncCutOverlays(
  wrap: HTMLElement,
  anchors: LineAnchor[],
  zoomFactor: number,
): void {
  let layer = wrap.querySelector(':scope > .page-cut-overlays') as HTMLElement | null
  if (anchors.length === 0) {
    layer?.remove()
    return
  }
  if (!layer) {
    layer = document.createElement('div')
    layer.className = 'page-cut-overlays'
    wrap.appendChild(layer)
  }
  layer.textContent = ''
  const wrapTop = wrap.getBoundingClientRect().top
  for (const a of anchors) {
    const top = anchorTop(a)
    if (top == null) continue
    const el = document.createElement('div')
    el.className = 'page-gap-cut page-cut-overlay'
    el.style.top = `${(top - wrapTop) / zoomFactor}px`
    layer.appendChild(el)
  }
}

export type PageBorderSideName = 'top' | 'right' | 'bottom' | 'left'

export interface PageBorderSide {

  css?: string

  art?: PageBorderArtStrip

  insetPx: number
}

export interface PageBorderArtStrip {

  sizePx: number
  backgroundImage: string
  backgroundSize: string
  backgroundRepeat: string
}

export interface PageBorderStyle {

  display?: 'firstPage' | 'notFirstPage'

  zOrder?: 'back'
  sides: Partial<Record<PageBorderSideName, PageBorderSide>>

  boxShadow?: string
}

const DOUBLE_BORDER_VALS = new Set([
  'double',
  'triple',
  'doubleWave',
  'thinThickSmallGap',
  'thickThinSmallGap',
  'thinThickThinSmallGap',
  'thinThickMediumGap',
  'thickThinMediumGap',
  'thinThickThinMediumGap',
  'thinThickLargeGap',
  'thickThinLargeGap',
  'thinThickThinLargeGap',
])

const DASHED_BORDER_VALS = new Set(['dashed', 'dashSmallGap', 'dotDash', 'dotDotDash'])

export function pageBorderLineCss(
  val: string,
  widthPt: number,
  color: string,
  frame?: boolean,
): string {
  const px = Math.max(1, Math.round((widthPt * 96) / 72))
  if (DASHED_BORDER_VALS.has(val)) return `${px}px dashed ${color}`
  if (val === 'dotted' || val === 'dotDashSlanted') return `${px}px dotted ${color}`

  if (DOUBLE_BORDER_VALS.has(val)) return `${Math.max(3, px * 2)}px double ${color}`
  if (val === 'threeDEmboss' || val === 'outset') return `${Math.max(3, px)}px outset ${color}`
  if (val === 'threeDEngrave' || val === 'inset') return `${Math.max(3, px)}px inset ${color}`

  if (frame) return `${Math.max(3, px)}px ridge ${color}`
  return `${px}px solid ${color}`
}

export function pageBorderShadowCss(widthPt: number, color: string): string {
  const px = Math.max(3, Math.round((widthPt * 96) / 72) * 2)
  return `${px}px ${px}px 0 ${color}`
}

type ArtFamily = 'zigzag' | 'dots' | 'dashes' | 'double' | 'solid'

const ART_ZIGZAG = new Set([
  'zigZag',
  'zigZagStitch',
  'crossStitch',
  'sawtooth',
  'sawtoothGray',
  'sharksTeeth',
  'waveline',
  'classicalWave',
  'lightning1',
  'lightning2',
  'triangles',
  'triangle1',
  'triangle2',
  'triangleParty',
  'zanyTriangles',
  'pyramids',
  'pyramidsAbove',
  'heebieJeebies',
  'marqueeToothed',
])

const ART_DASHES = new Set([
  'basicBlackDashes',
  'basicWhiteDashes',
  'basicBlackSquares',
  'basicWhiteSquares',
  'couponCutoutDashes',
  'checkedBarBlack',
  'checkedBarColor',
  'checkered',
  'film',
  'decoBlocks',
  'mosaic',
  'quadrants',
  'shadowedSquares',
  'eclipsingSquares1',
  'eclipsingSquares2',
  'circlesRectangles',
  'postageStamp',
  'marquee',
])

const ART_DOUBLE = new Set([
  'handmade1',
  'handmade2',
  'twistedLines1',
  'twistedLines2',
  'basicThinLines',
  'basicWideInline',
  'basicWideMidline',
  'basicWideOutline',
  'weavingAngles',
  'weavingBraid',
  'weavingRibbon',
  'weavingStrips',
  'chainLink',
  'doubleD',
  'papyrus',
  'tornPaper',
  'tornPaperBlack',
  'woodwork',
  'xIllusions',
  'hypnotic',
  'crazyMaze',
  'celticKnotwork',
  'vine',
  'gradient',
  'decoArch',
  'decoArchColor',
  'fans',
  'northwest',
  'southwest',
  'seattle',
  'safari',
  'swirligig',
  'cornerTriangles',
  'certificateBanner',
])

const ART_SOLID = new Set(['whiteFlowers'])

const ART_COLORS: Record<string, { fill: string; ink?: string }> = {
  zigZagStitch: { fill: '#E2E2E2' },
  gems: { fill: '#BFBFBF', ink: '#000000' },
  cakeSlice: { fill: '#FEEDC9', ink: '#000000' },
  peopleHats: { fill: '#FEFE7F', ink: '#BFBFBF' },
}

function artFamilyOf(val: string): ArtFamily {
  if (ART_ZIGZAG.has(val)) return 'zigzag'
  if (ART_DASHES.has(val)) return 'dashes'
  if (ART_DOUBLE.has(val)) return 'double'
  if (ART_SOLID.has(val)) return 'solid'
  return 'dots'
}

function svgTile(size: number, body: string): string {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 ${size} ${size}">${body}</svg>`
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}")`
}

function pageBorderArtCss(
  side: PageBorderSideName,
  val: string,
  heightPt: number,
  color: string | undefined,
): Pick<PageBorderSide, 'css' | 'art'> {
  const size = Math.max(2, Math.round((heightPt * 96) / 72))
  const known = ART_COLORS[val]
  const fill = color ?? known?.fill ?? (/Gray/.test(val) ? '#BFBFBF' : '#000000')
  const ink = color ? undefined : known?.ink
  const family = artFamilyOf(val)
  const horizontal = side === 'top' || side === 'bottom'
  if (family === 'dashes') return { css: `${size}px dashed ${fill}` }
  if (family === 'double') return { css: `${Math.max(3, Math.round(size / 2))}px double ${fill}` }
  if (family === 'solid') return { css: `${Math.max(1, Math.round(size / 8))}px solid ${fill}` }
  let body: string
  if (family === 'zigzag') {
    const lo = (size * 0.15).toFixed(2)
    const hi = (size * 0.85).toFixed(2)
    const mid = (size / 2).toFixed(2)
    const points = horizontal
      ? `0,${hi} ${mid},${lo} ${size},${hi}`
      : `${hi},0 ${lo},${mid} ${hi},${size}`
    body = `<polyline points="${points}" fill="none" stroke="${fill}" stroke-width="1.5"/>`
  } else {
    const r = (size * 0.32).toFixed(2)
    const stroke = ink ? ` stroke="${ink}" stroke-width="1"` : ''
    body = `<circle cx="${size / 2}" cy="${size / 2}" r="${r}" fill="${fill}"${stroke}/>`
  }
  return {
    art: {
      sizePx: size,
      backgroundImage: svgTile(size, body),
      backgroundSize: `${size}px ${size}px`,
      backgroundRepeat: horizontal ? 'repeat-x' : 'repeat-y',
    },
  }
}

export function pageBorderArtStripStyle(
  side: PageBorderSideName,
  art: PageBorderArtStrip,
): Record<string, string> {
  const thickness = `${art.sizePx}px`
  const place: Record<string, string> =
    side === 'top' || side === 'bottom'
      ? { left: '0', right: '0', height: thickness, [side]: '0' }
      : { top: '0', bottom: '0', width: thickness, [side]: '0' }
  return {
    ...place,
    backgroundImage: art.backgroundImage,
    backgroundSize: art.backgroundSize,
    backgroundRepeat: art.backgroundRepeat,
  }
}

interface PageBorderSection {
  pageBorder: boolean
  pageBorderProps?: {
    display?: 'firstPage' | 'notFirstPage'
    offsetFrom?: 'page' | 'text'
    zOrder?: 'back'
    spacePt: number
    widthPt: number
    color?: string
    sides?: Partial<
      Record<
        PageBorderSideName,
        {
          val: string
          widthPt: number
          spacePt: number
          color?: string
          art?: true
          shadow?: true
          frame?: true
        }
      >
    >
  }
  marginTop: number
  marginRight: number
  marginBottom: number
  marginLeft: number
}

export function pageBorderStyleOf(section: PageBorderSection): PageBorderStyle | null {
  if (!section.pageBorder) return null
  const p = section.pageBorderProps
  const inset = (marginTwips: number, spacePt: number) => {
    const spacePx = (spacePt * 96) / 72
    return !p || p.offsetFrom === 'page'
      ? spacePx
      : Math.max(0, (marginTwips / 1440) * 96 - spacePx)
  }
  const margins = {
    top: section.marginTop,
    right: section.marginRight,
    bottom: section.marginBottom,
    left: section.marginLeft,
  }
  const sides: PageBorderStyle['sides'] = {}
  let boxShadow: string | undefined

  const fallback: NonNullable<NonNullable<typeof p>['sides']>['top'] = {
    val: 'single',
    widthPt: p?.widthPt ?? 0.75,
    spacePt: p?.spacePt ?? 24,
    ...(p?.color ? { color: p.color } : {}),
  }
  const declared = p?.sides && Object.keys(p.sides).length > 0 ? p.sides : null
  for (const name of ['top', 'right', 'bottom', 'left'] as const) {
    const line = declared ? declared[name] : fallback
    if (!line) continue
    const insetPx = inset(margins[name], line.spacePt)
    if (line.art) {
      const color = line.color ? `#${line.color}` : undefined
      sides[name] = { ...pageBorderArtCss(name, line.val, line.widthPt, color), insetPx }
      if (line.shadow) boxShadow ??= pageBorderShadowCss(line.widthPt / 4, color ?? '#000000')
      continue
    }

    const color = `#${line.color ?? '000000'}`
    sides[name] = { css: pageBorderLineCss(line.val, line.widthPt, color, line.frame), insetPx }
    if (line.shadow) boxShadow ??= pageBorderShadowCss(line.widthPt, color)
  }
  return {
    ...(p?.display ? { display: p.display } : {}),
    ...(p?.zOrder ? { zOrder: p.zOrder } : {}),
    sides,
    ...(boxShadow ? { boxShadow } : {}),
  }
}

export interface PageFrame {
  top: number
  bottom: number

  left: number
  width: number
}

export function pageFramesFromGaps(
  wrap: HTMLElement,
  zoomFactor: number,
  first?: { left: number; width: number },
  cuts?: readonly PageCut[],
): PageFrame[] {
  const wr = wrap.getBoundingClientRect()
  const paper = wrap.querySelector<HTMLElement>('.doc-page')
  const paperRect = paper?.getBoundingClientRect()
  const paperX = paperRect ? (paperRect.left - wr.left) / zoomFactor : 0
  first ??= { left: 0, width: (paperRect?.width ?? wr.width) / zoomFactor }
  type GapGeom = {
    top: number
    height: number
    mb: number
    mt: number
    page: { left: number; width: number } | null
  }

  const fromDom = (): GapGeom[] =>
    Array.from(wrap.querySelectorAll<HTMLElement>(`${PAGE_TURN_SEL}, .page-gap-cut`))
      .map((g) => {
        const r = g.getBoundingClientRect()
        const cs = getComputedStyle(g)
        const mb = parseFloat(cs.getPropertyValue('--gap-mb')) || 0
        const mt = parseFloat(cs.getPropertyValue('--gap-mt')) || 0
        const x = parseFloat(g.style.getPropertyValue('--gap-page-x'))
        const w = parseFloat(g.style.getPropertyValue('--gap-page-w'))
        return {
          top: (r.top - wr.top) / zoomFactor,
          height: r.height / zoomFactor,
          mb,
          mt,
          page: Number.isFinite(x) && Number.isFinite(w) ? { left: x, width: w } : null,
        }
      })
      .sort((a, b) => a.top - b.top)
  const pm = wrap.querySelector<HTMLElement>('.ProseMirror')
  const fromCuts = (): GapGeom[] | null => {
    if (!cuts || !pm) return null
    const off = (pm.getBoundingClientRect().top - wr.top) / zoomFactor
    const firstMt = parseFloat(getComputedStyle(pm).paddingTop) || 0
    return pagePaperEdges(cuts, firstMt).map((e) => ({
      top: off + e.gapTop,
      height: e.gap.heightPx,
      mb: e.gap.marginBottomPx,
      mt: e.gap.marginTopPx,
      page: e.gap.pageBox ?? null,
    }))
  }
  const build = (gaps: GapGeom[]): PageFrame[] => {
    const frames: PageFrame[] = []
    let geom = first!
    let top = 0
    for (const g of gaps) {
      frames.push({ top, bottom: g.top + g.mb, left: paperX + geom.left, width: geom.width })
      geom = g.page ?? geom
      top = g.top + g.height - g.mt
    }
    frames.push({
      top,
      bottom: wr.height / zoomFactor,
      left: paperX + geom.left,
      width: geom.width,
    })
    return frames
  }
  const cutGaps = fromCuts()
  if (!cutGaps) return build(fromDom())
  const frames = build(cutGaps)
  if (pageReaderShadow.enabled) {
    const dom = build(fromDom())
    const off =
      dom.length !== frames.length
        ? `count ${dom.length} vs ${frames.length}`
        : dom
            .map((f, i) =>
              Math.abs(f.top - frames[i].top) > 1 || Math.abs(f.bottom - frames[i].bottom) > 1
                ? `frame ${i} ${f.top.toFixed(1)}-${f.bottom.toFixed(1)} vs ${frames[i].top.toFixed(1)}-${frames[i].bottom.toFixed(1)}`
                : '',
            )
            .find(Boolean)
    if (off) pageReaderShadow.report('pageFrames', dom.length, frames.length, off)
  }
  return frames
}

export function syncPageBorders(
  wrap: HTMLElement,
  style: PageBorderStyle | null,
  zoomFactor: number,
  first?: { left: number; width: number },
  cuts?: readonly PageCut[],
): void {
  let layer = wrap.querySelector(':scope > .page-border-overlays') as HTMLElement | null
  if (!style) {
    layer?.remove()
    return
  }
  if (!layer) {
    layer = document.createElement('div')
    layer.className = 'page-border-overlays'
    wrap.appendChild(layer)
  }

  layer.classList.toggle('page-border-overlays-back', style.zOrder === 'back')
  layer.textContent = ''
  const { sides } = style
  let page = 0
  for (const f of pageFramesFromGaps(wrap, zoomFactor, first, cuts)) {
    if (f.bottom - f.top <= 10) continue
    const pageIdx = page++
    if (style.display === 'firstPage' && pageIdx > 0) continue
    if (style.display === 'notFirstPage' && pageIdx === 0) continue
    const el = document.createElement('div')
    el.className = 'page-border-overlay'
    const insetTop = sides.top?.insetPx ?? 0
    const insetBottom = sides.bottom?.insetPx ?? 0
    const insetLeft = sides.left?.insetPx ?? 0
    const insetRight = sides.right?.insetPx ?? 0
    el.style.top = `${f.top + insetTop}px`
    el.style.left = `${f.left + insetLeft}px`
    el.style.width = `${f.width - insetLeft - insetRight}px`
    el.style.height = `${f.bottom - f.top - insetTop - insetBottom}px`
    if (style.boxShadow) el.style.boxShadow = style.boxShadow
    for (const name of ['top', 'right', 'bottom', 'left'] as const) {
      const side = sides[name]
      if (!side) continue
      if (side.css)
        el.style[`border${name[0].toUpperCase()}${name.slice(1)}` as 'borderTop'] = side.css
      if (side.art) {
        const strip = document.createElement('div')
        strip.className = 'page-border-art'
        Object.assign(strip.style, pageBorderArtStripStyle(name, side.art))
        el.appendChild(strip)
      }
    }
    layer.appendChild(el)
  }
}

export function syncPageSheets(
  wrap: HTMLElement,
  zoomFactor: number,
  first: { left: number; width: number } | null,
  cuts?: readonly PageCut[],
): void {
  let layer = wrap.querySelector(':scope > .page-sheets') as HTMLElement | null
  if (!first) {
    layer?.remove()
    return
  }
  if (!layer) {
    layer = document.createElement('div')
    layer.className = 'page-sheets'
    wrap.appendChild(layer)
  }
  layer.textContent = ''
  for (const f of pageFramesFromGaps(wrap, zoomFactor, first, cuts)) {
    if (f.bottom - f.top <= 10) continue
    const el = document.createElement('div')
    el.className = 'page-sheet'
    el.style.top = `${f.top}px`
    el.style.height = `${f.bottom - f.top}px`
    el.style.left = `${f.left}px`
    el.style.width = `${f.width}px`
    layer.appendChild(el)
  }
}

export function syncPhantomRowspans(root: HTMLElement): void {
  const isPhantom = (tr: HTMLTableRowElement) =>
    tr.classList.contains('page-gap') || tr.classList.contains('page-repeat-header')
  const grown = new Set<HTMLTableCellElement>()
  for (const table of Array.from(root.querySelectorAll('table'))) {
    const real: HTMLTableRowElement[] = []

    const phantomsBefore: number[] = []
    let pending = 0
    let hasPhantom = false
    for (const tr of Array.from(table.rows)) {
      if (isPhantom(tr)) {
        pending++
        hasPhantom = true
        continue
      }
      phantomsBefore.push(pending)
      pending = 0
      real.push(tr)
    }
    if (!hasPhantom) continue
    real.forEach((tr, start) => {
      for (const td of Array.from(tr.cells)) {
        const base = Number(td.getAttribute('data-base-rowspan')) || td.rowSpan
        if (base <= 1) continue

        let extra = 0
        for (let r = start + 1; r < Math.min(start + base, real.length); r++)
          extra += phantomsBefore[r]
        if (extra === 0) continue
        if (td.getAttribute('data-base-rowspan') !== String(base))
          td.setAttribute('data-base-rowspan', String(base))
        if (td.rowSpan !== base + extra) td.rowSpan = base + extra
        grown.add(td)
      }
    })
  }
  for (const td of Array.from(
    root.querySelectorAll<HTMLTableCellElement>('td[data-base-rowspan], th[data-base-rowspan]'),
  )) {
    if (grown.has(td)) continue
    td.rowSpan = Number(td.getAttribute('data-base-rowspan')) || 1
    td.removeAttribute('data-base-rowspan')
  }
}

const decoKey = (d: Decoration) => `${d.from}:${(d.spec as { key?: string }).key ?? ''}`

function setDelta(prev: string[], next: string[]): number {
  const a = new Set(prev)
  const b = new Set(next)
  return Math.max(next.filter((k) => !a.has(k)).length, prev.filter((k) => !b.has(k)).length)
}

function sameGaps(a: DecorationSet, b: DecorationSet): boolean {
  const keyOf = (d: Decoration) => (d.spec as { key?: string }).key ?? ''
  const af = a.find()
  const bf = b.find()
  return (
    af.length === bf.length &&
    af.every((d, i) => d.from === bf[i].from && keyOf(d) === keyOf(bf[i]))
  )
}

export function syncFloatShifts(
  pm: HTMLElement,
  floats: Array<{
    el: HTMLElement
    top: number
    height?: number
    anchorTop?: number
    pinned?: boolean
    pageRelV?: boolean
    pageRelFromPage?: boolean
    noSpill?: boolean
  }>,
  origin: number,
  factor: number,
  firstPagePush = 0,

  layout?: { cuts: readonly PageCut[]; carries: readonly FlowCarry[] },
): void {
  if (floats.length === 0) return
  type Place = { above: number; pageStart: number; pagePush: number; widgetTop?: number }

  const domGaps = () => {
    const gaps: Array<{ v: number; h: number }> = []
    let acc = 0
    for (const el of Array.from(
      pm.querySelectorAll<HTMLElement>('.page-gap, .page-float-host, .page-repeat-header'),
    )) {
      if (insideFloatTable(el)) continue
      const r = el.getBoundingClientRect()
      gaps.push({ v: (r.top - origin - acc) / factor, h: r.height })
      acc += r.height
    }
    return gaps
  }
  const gaps = !layout || pageReaderShadow.enabled ? domGaps() : null

  const fromDom = (ref: number, abs: boolean): Place => {
    let above = 0
    let pageStart = 0
    for (const g of gaps!) {
      if (g.v <= ref + 0.1) {
        above += g.h
        if (abs && g.v >= pageStart) pageStart = g.v
      }
    }
    return { above, pageStart, pagePush: firstPagePush }
  }

  const fromCuts = (ref: number, abs: boolean): Place => {
    const { cuts, carries } = layout!
    const p = cuts.length > 0 ? pageOfCut(cuts, ref, 0) : 0
    const turn = abs && p > 0
    return {
      above: flowOffsetAt(cuts, carries, ref) * factor,
      pageStart: turn ? cuts[p].start : 0,
      widgetTop: turn ? (cuts[p].gap?.flowTopPx ?? cuts[p].start) : 0,
      pagePush: abs ? (topPushAt(cuts, p) ?? firstPagePush) : firstPagePush,
    }
  }

  const anchorPageHolds = (f: (typeof floats)[number]): boolean => {
    if (f.anchorTop === undefined) return false
    if (f.noSpill) return true
    if (!layout || layout.cuts.length === 0) return false
    const cut = layout.cuts[pageOfCut(layout.cuts, f.anchorTop + 0.5, 0)]
    if (!cut || cut.regions) return false
    return f.top + (f.height ?? 0) <= cut.end + cut.padPx + 1
  }
  const curTops = floats.map((f) => f.el.getBoundingClientRect().top)
  floats.forEach((f, i) => {

    const abs = !!(f.pinned || f.pageRelV)
    const ref = abs || anchorPageHolds(f) ? (f.anchorTop ?? f.top) + 0.5 : f.top
    const place = layout ? fromCuts(ref, abs) : fromDom(ref, abs)
    if (layout && gaps) {
      const dom = fromDom(ref, abs)
      const widgetTop = place.widgetTop ?? place.pageStart
      if (Math.abs(dom.pageStart - widgetTop) >= 0.5 || Math.abs(dom.above - place.above) > 1)
        pageReaderShadow.report(
          'floatShift',
          `${dom.pageStart.toFixed(1)}+${dom.above.toFixed(1)}`,
          `${widgetTop.toFixed(1)}+${place.above.toFixed(1)}`,
          `ref ${ref.toFixed(1)}`,
        )
    }
    const { above, pageStart, pagePush } = place

    const rel = f.pageRelV ? f.top - (f.anchorTop ?? 0) - (f.pageRelFromPage ? pagePush : 0) : f.top
    const desired = origin + (pageStart + rel) * factor + above
    writeFloatShift(f.el, appliedFloatShift(f.el) + (desired - curTops[i]) / factor)
  })
}

const SIDE_FLOAT_RE = /(?:^|\s)img-wrap-(?:square|tight|through)-(?:left|right)(?:\s|$)/

export function syncAnchorBands(pm: HTMLElement, factor: number, modernLayout = false): void {
  let run: HTMLElement[] = []

  const writes: Array<[HTMLElement, number]> = []
  const drops: Array<[HTMLElement, number]> = []
  const apply = (el: HTMLElement, minHeight: number): void => {
    writes.push([el, minHeight])
  }
  const lineOf = (el: HTMLElement): HTMLElement | null =>
    el.querySelector<HTMLElement>(':scope > .doc-anchor-strut, :scope > .doc-textbox-stray')

  const lineHeightOf = (el: HTMLElement): number => {
    const strut = lineOf(el)
    if (!strut) return 0
    return strut.getBoundingClientRect().height / factor - (parseFloat(strut.style.paddingTop) || 0)
  }

  const ownDrop = (el: HTMLElement, line: number, inRun: boolean): number => {
    const strut = lineOf(el)
    if (!strut) return 0
    if (inRun || line <= 0 || el.dataset.bandBeside === '1' || el.dataset.bandKeep === '1') {
      drops.push([strut, 0])
      return 0
    }
    const lineTop = (strut.getBoundingClientRect().top - el.getBoundingClientRect().top) / factor
    const bands = bandsOf(el)
    const textH = modernLayout && bands.length ? line / autoLineMultOf(strut) : line
    let top = lineTop
    for (let guard = 0; guard < 64; guard++) {
      const hit = bands.filter(([a, b]) => a < top + textH && b > top)
      if (hit.length === 0) break
      top = Math.max(...hit.map(([, b]) => b))
    }
    const drop = Math.max(0, Math.round(top - lineTop))
    drops.push([strut, drop])
    return drop
  }
  const commit = (el: HTMLElement, minHeight: number): void => {
    const own = Math.round(parseFloat(el.dataset.band ?? '0') || 0)
    if (minHeight === own) {
      if (el.dataset.bandAdj === undefined) return
      delete el.dataset.bandAdj
      el.style.minHeight = own > 0 ? `${own}px` : ''
      return
    }
    if (el.dataset.bandAdj === String(minHeight)) return
    el.dataset.bandAdj = String(minHeight)
    el.style.minHeight = minHeight > 0 ? `${minHeight}px` : ''
  }
  const bandsOf = (el: HTMLElement): Array<[number, number]> =>
    (el.dataset.bands ?? '')
      .split(' ')
      .map((s) => s.split(':').map(Number) as [number, number])
      .filter(([a, b]) => Number.isFinite(a) && Number.isFinite(b) && b > a)

  const mergedOf = (intervals: Array<[number, number]>): Array<[number, number]> => {
    const sorted = [...intervals].sort((a, b) => a[0] - b[0])
    const out: Array<[number, number]> = []
    for (const [a, b] of sorted) {
      const last = out[out.length - 1]
      if (last && a <= last[1]) last[1] = Math.max(last[1], b)
      else out.push([a, b])
    }
    return out
  }

  const liftIntoBand = (wrapper: HTMLElement, float: HTMLElement): void => {
    if (wrapper.dataset.bandBeside === '1' || wrapper.dataset.bandKeep === '1') return
    const band = Math.round(parseFloat(wrapper.dataset.band ?? '0') || 0)
    const step = lineHeightOf(wrapper)
    if (band <= 0 || step <= 0) return
    if (float.dataset.anchorLiftBase === undefined) {
      float.dataset.anchorLiftBase = String(parseFloat(float.style.marginTop) || 0)
    }
    const base = parseFloat(float.dataset.anchorLiftBase) || 0
    const wr = wrapper.getBoundingClientRect()
    const rel = (r: DOMRect): [number, number, number, number] => [
      (r.left - wr.left) / factor,
      (r.right - wr.left) / factor,
      (r.top - wr.top) / factor,
      (r.bottom - wr.top) / factor,
    ]
    const boxes = Array.from(
      wrapper.querySelectorAll<HTMLElement>(

        ':scope > .doc-textbox, :scope > .box-rotator > .doc-textbox, :scope > .doc-img-wrap',
      ),
    )
      .map((b) => rel(b.getBoundingClientRect()))
      .filter((b) => b[3] > b[2])
    const colW = wr.width / factor
    const blocked = (y: number): boolean => {
      const hit = boxes
        .filter((b) => b[2] < y + step && b[3] > y)
        .map((b): [number, number] => [b[0], b[1]])
      let gap = 0
      let end = 0
      for (const [a, b] of mergedOf(hit)) {
        gap = Math.max(gap, a - end)
        end = Math.max(end, b)
      }
      return Math.max(gap, colW - end) < 36
    }
    let y = 0
    while (y < band - 0.5 && blocked(y)) y += step
    y += step
    const target = base - (y < band - 0.5 ? band - y : 0)
    if (Math.abs((parseFloat(float.style.marginTop) || 0) - target) > 0.5) {
      float.style.marginTop = `${target.toFixed(1)}px`
    }
  }

  let besideBand: HTMLElement | null = null
  let besideEmpties = 0
  const isEmptyParagraph = (el: HTMLElement): boolean =>
    el.tagName === 'P' && !(el.textContent ?? '').trim() && !el.querySelector('img, table')
  const settleBeside = (next: HTMLElement | null): void => {
    if (
      besideBand &&
      besideEmpties > 0 &&
      next &&
      (next.tagName === 'TABLE' || next.querySelector('table'))
    ) {
      const own = Math.round(parseFloat(besideBand.dataset.band ?? '0') || 0)
      const line = lineHeightOf(besideBand)
      apply(besideBand, Math.max(Math.round(line), Math.round(own - besideEmpties)))
    }
    besideBand = null
    besideEmpties = 0
  }
  const flush = (): void => {
    if (run.length > 1) {
      const intervals: Array<[number, number]> = []
      const tops: number[] = []
      let t = 0
      let bottom = 0

      let floor = 0
      for (const el of run) {
        const line = lineHeightOf(el)

        const merged = mergedOf(intervals)
        let cand = t
        for (let guard = 0; guard < 64 && line > 0; guard++) {
          const hit = merged.filter(([a, b]) => a < cand + line && b > cand)
          const covered = hit.reduce(
            (s, [a, b]) => s + Math.min(b, cand + line) - Math.max(a, cand),
            0,
          )
          if (covered <= line / 2) break
          cand = Math.max(floor, Math.min(...hit.map(([, b]) => b)))
        }
        tops.push(cand)
        const beside = el.dataset.bandBeside === '1'
        for (const [a, b] of bandsOf(el)) {
          intervals.push([cand + a, cand + b])
          bottom = Math.max(bottom, cand + b)
          if (!beside) floor = Math.max(floor, cand + b)
        }
        ownDrop(el, line, true)
        t = cand + line
        bottom = Math.max(bottom, t)
      }
      run.forEach((el, i) => {
        const h = i === run.length - 1 ? bottom - tops[i] : tops[i + 1] - tops[i]
        apply(el, Math.max(0, Math.round(h)))
      })
    } else if (run.length === 1) {
      apply(run[0], Math.round(parseFloat(run[0].dataset.band ?? '0') || 0))
      ownDrop(run[0], lineHeightOf(run[0]), false)
    }
    const last = run[run.length - 1]
    if (last?.dataset.bandBeside === '1') besideBand = last
    run = []
  }
  for (const el of Array.from(pm.children) as HTMLElement[]) {
    if (
      el.classList.contains('page-gap') ||
      el.classList.contains('page-float-host') ||
      el.classList.contains('page-float-carry') ||
      el.classList.contains('page-repeat-header')
    ) {
      continue
    }
    if (
      el.classList.contains('doc-protected-floating') &&
      !el.classList.contains('doc-protected-pagepinned')
    ) {
      settleBeside(null)
      run.push(el)
      continue
    }
    if (run.length === 1 && SIDE_FLOAT_RE.test(el.className)) liftIntoBand(run[0], el)
    flush()
    if (besideBand && isEmptyParagraph(el)) {
      const cs = getComputedStyle(el)
      besideEmpties +=
        el.getBoundingClientRect().height / factor +
        (parseFloat(cs.marginTop) || 0) +
        (parseFloat(cs.marginBottom) || 0)
      continue
    }
    settleBeside(el)
  }
  flush()
  settleBeside(null)
  for (const [el, minHeight] of writes) commit(el, minHeight)
  for (const [strut, drop] of drops) {
    const next = drop > 0 ? `${drop}px` : ''
    if (strut.style.paddingTop !== next) strut.style.paddingTop = next
  }
}

export function clampCellBoxTops(pm: HTMLElement, paperTop: number, factor: number): void {
  const boxes = Array.from(
    pm.querySelectorAll<HTMLElement>(
      '.doc-cell-boxes > .doc-textbox:not([data-cell-page]), .doc-cell-boxes > div:not([data-cell-page])',
    ),
  )
  const rects = boxes.map((box) => box.getBoundingClientRect())
  boxes.forEach((box, i) => {
    const r = rects[i]
    if (r.height <= 0) return
    const naturalTop = r.top - appliedFloatShift(box) * factor
    writeFloatShift(box, Math.max(0, (paperTop - naturalTop) / factor))
  })
}

export interface PaperTop {
  top: number
  mt: number
  ml: number
}

export function paperTopsOf(
  pm: HTMLElement,
  factor: number,
  cuts?: readonly PageCut[],
): PaperTop[] {
  const pmRect = pm.getBoundingClientRect()
  const fromDom = (): PaperTop[] =>
    Array.from(pm.querySelectorAll<HTMLElement>(PAGE_TURN_SEL)).map((el) => ({
      top:
        el.getBoundingClientRect().bottom -
        (parseFloat(el.style.getPropertyValue('--gap-mt')) || 0) * factor,
      mt: parseFloat(el.style.getPropertyValue('--gap-mt')) || 0,
      ml: parseFloat(el.style.getPropertyValue('--gap-ml')) || 0,
    }))
  if (!cuts) return fromDom()
  const firstMt = parseFloat(getComputedStyle(pm).paddingTop) || 0
  const tops = pagePaperEdges(cuts, firstMt)
    .filter((e) => e.gap.kind !== 'cut')
    .map((e) => ({
      top: pmRect.top + e.top * factor,
      mt: e.gap.marginTopPx,
      ml: e.gap.marginLeftPx,
    }))
  if (pageReaderShadow.enabled) {
    const dom = fromDom()
    const off =
      dom.length !== tops.length
        ? `count ${dom.length} vs ${tops.length}`
        : dom
            .map((d, i) =>
              Math.abs(d.top - tops[i].top) > 1
                ? `page ${i + 1} ${d.top.toFixed(1)} vs ${tops[i].top.toFixed(1)}`
                : '',
            )
            .find(Boolean)
    if (off) pageReaderShadow.report('paperTops', dom.length, tops.length, off)
  }
  return tops
}

function paperPageAt(pages: readonly PaperTop[], y: number): number {
  let page = -1
  for (const g of pages) {
    if (g.top > y + 0.5) break
    page++
  }
  return page
}

export function pinCellBoxesToPage(
  pm: HTMLElement,
  factor: number,
  cuts?: readonly PageCut[],
): void {
  const boxes = Array.from(
    pm.querySelectorAll<HTMLElement>('.doc-cell-boxes-page > .doc-textbox[data-cell-page]'),
  )
  if (boxes.length === 0) return
  const pmRect = pm.getBoundingClientRect()
  const pmCs = getComputedStyle(pm)
  const firstMt = parseFloat(pmCs.paddingTop) || 0
  const firstMl = parseFloat(pmCs.paddingLeft) || 0
  const pages = paperTopsOf(pm, factor, cuts)

  const pageLeftOf = (box: HTMLElement): number => {
    let block: HTMLElement | null = box
    while (block && block.parentElement !== pm) block = block.parentElement
    return block ? parseFloat(getComputedStyle(block).getPropertyValue('--page-cx')) || 0 : 0
  }
  const rects = boxes.map((box) => box.getBoundingClientRect())
  boxes.forEach((box, i) => {
    const r = rects[i]
    if (r.height <= 0) return
    const appliedX = parseFloat(box.dataset.cellPageDx ?? '') || 0
    const appliedY = parseFloat(box.dataset.cellPageDy ?? '') || 0
    const naturalTop = r.top - appliedY * factor
    const naturalLeft = r.left - appliedX * factor
    const idx = paperPageAt(pages, naturalTop)
    const page = idx + 1
    const paperTop = idx < 0 ? pmRect.top : pages[idx].top
    const mt = idx < 0 ? firstMt : pages[idx].mt
    const ml = idx < 0 ? firstMl : pages[idx].ml
    const offX = parseFloat(box.dataset.cellPageX ?? '') || 0
    const offY = parseFloat(box.dataset.cellPageY ?? '') || 0
    const fromPage = box.dataset.pageRelFrom === 'page'
    const targetTop = paperTop + (fromPage ? offY : mt + offY) * factor

    const fromPaperEdge = box.dataset.pageRelXFrom === 'page'
    const targetLeft = pmRect.left + (pageLeftOf(box) + (fromPaperEdge ? offX : ml + offX)) * factor
    const dy = (targetTop - naturalTop) / factor
    const dx = (targetLeft - naturalLeft) / factor
    if (Math.abs(dy - appliedY) > 0.5 || !box.dataset.cellPageDy) {
      box.style.setProperty('--cell-page-dy', `${dy.toFixed(1)}px`)
      box.dataset.cellPageDy = String(dy)
    }
    if (Math.abs(dx - appliedX) > 0.5 || !box.dataset.cellPageDx) {
      box.style.setProperty('--cell-page-dx', `${dx.toFixed(1)}px`)
      box.dataset.cellPageDx = String(dx)
    }
    if (box.dataset.pinPage !== String(page)) box.dataset.pinPage = String(page)
  })
}

export function pinPageRelXPictures(
  pm: HTMLElement,
  factor: number,
  cuts?: readonly PageCut[],
): void {
  const imgs = Array.from(
    pm.querySelectorAll<HTMLElement>(
      '.doc-anchor-origin .doc-inline-img-anchor > img[data-page-rel-x]',
    ),
  ).filter((img) => !img.closest('td'))
  if (imgs.length === 0) return
  const pmRect = pm.getBoundingClientRect()
  const pmCs = getComputedStyle(pm)
  const firstMl = parseFloat(pmCs.paddingLeft) || 0
  const pages = paperTopsOf(pm, factor, cuts)
  const pageLeftOf = (img: HTMLElement): number => {
    let block: HTMLElement | null = img
    while (block && block.parentElement !== pm) block = block.parentElement
    return block ? parseFloat(getComputedStyle(block).getPropertyValue('--page-cx')) || 0 : 0
  }
  const measured = imgs.map((img) => {
    const r = img.getBoundingClientRect()
    const undo = parseFloat(getComputedStyle(img).getPropertyValue('--page-rel-x-undo')) || 0
    return { left: r.left + undo * factor, top: r.top, height: r.height, pageLeft: pageLeftOf(img) }
  })
  imgs.forEach((img, i) => {
    const m = measured[i]
    if (m.height <= 0) return
    const idx = paperPageAt(pages, m.top)
    const ml = idx < 0 ? firstMl : pages[idx].ml
    const offX = parseFloat(img.dataset.pageRelXPx ?? '') || 0
    const fromPaperEdge = img.dataset.pageRelXFrom === 'page'
    const targetLeft = pmRect.left + (m.pageLeft + (fromPaperEdge ? offX : ml + offX)) * factor
    const pin = (m.left - targetLeft) / factor
    if (
      Math.abs(pin - (parseFloat(img.dataset.pageRelXPin ?? '') || 0)) > 0.5 ||
      !img.dataset.pageRelXPin
    ) {
      img.style.setProperty('--page-rel-x-pin', `${pin.toFixed(1)}px`)
      img.dataset.pageRelXPin = String(pin)
    }
  })
}

export function pinParagraphRelVPictures(
  pm: HTMLElement,
  planOf?: PlanOf,
  leadDropped?: ReadonlySet<HTMLElement>,
): void {
  const imgs = pm.querySelectorAll<HTMLElement>(
    '.doc-anchor-origin .doc-inline-img-anchor > img:not([data-page-rel-v])',
  )
  const additive = additiveParagraphSpacing()
  for (const img of imgs) {
    const host = img.closest<HTMLElement>('.doc-anchor-origin')
    if (!host) continue
    const plan = planOf?.(host)
    const planned =
      plan && plan.kind === 'para' && !plan.spaceBeforeInner && plan.spaceBeforePt !== undefined
        ? leadDropped?.has(host) || additive
          ? 0
          : (plan.spaceBeforePt * 96) / 72
        : undefined
    const before = Math.max(0, planned ?? (parseFloat(getComputedStyle(host).marginTop) || 0))
    const prev = parseFloat(img.style.getPropertyValue('--anchor-before')) || 0
    if (Math.abs(before - prev) > 0.1) {
      img.style.setProperty('--anchor-before', `${before.toFixed(1)}px`)
    }
  }
}

export function clampCellImageTops(pm: HTMLElement, factor: number): void {
  const imgs = Array.from(pm.querySelectorAll<HTMLElement>('td img[data-cell-lift]'))
  const rects = imgs.map((img) => {
    const cell = img.closest('td')
    if (!cell) return null
    const cs = getComputedStyle(cell)
    const inset = (parseFloat(cs.borderTopWidth) || 0) + (parseFloat(cs.paddingTop) || 0)
    return {
      top: img.getBoundingClientRect().top,
      cellTop: cell.getBoundingClientRect().top + inset * factor,
    }
  })
  imgs.forEach((img, i) => {
    const r = rects[i]
    if (!r) return
    const applied = parseFloat(img.dataset.cellLiftDy ?? '') || 0
    const next = Math.max(0, (r.cellTop - (r.top - applied * factor)) / factor)
    if (next < 0.5) {
      if (applied) {
        img.style.removeProperty('--cell-lift')
        delete img.dataset.cellLiftDy
      }
    } else if (Math.abs(next - applied) > 0.5) {
      img.style.setProperty('--cell-lift', `${next.toFixed(1)}px`)
      img.dataset.cellLiftDy = String(next)
    }
  })
}

export function alignTableGapFills(pm: HTMLElement, factor: number): void {
  const fills = pm.querySelectorAll<HTMLElement>('.page-gap-table-fill')
  if (fills.length === 0) return

  const px = (v: number) => `${Math.round(v * 10) / 10}px`
  const pmRect = pm.getBoundingClientRect()

  const cellLefts = Array.from(fills, (fill) => fill.parentElement?.getBoundingClientRect().left)
  Array.from(fills).forEach((fill, i) => {
    const cellLeft = cellLefts[i]
    if (cellLeft === undefined) return

    const gap = fill.closest<HTMLElement>('.page-gap')
    const pageX = parseFloat(gap?.style.getPropertyValue('--gap-page-x') ?? '')
    const pageW = parseFloat(gap?.style.getPropertyValue('--gap-page-w') ?? '')
    const onPage = Number.isFinite(pageX) && Number.isFinite(pageW)
    const left = px((pmRect.left - cellLeft) / factor + (onPage ? pageX : 0))
    const width = px(onPage ? pageW : pmRect.width / factor)
    if (fill.style.left !== left) fill.style.left = left
    if (fill.style.width !== width) fill.style.width = width

    if (fill.style.right !== 'auto') fill.style.right = 'auto'
  })
}

export function alignGapHfStrips(pm: HTMLElement, bodyLeftPx: number, factor: number): void {
  const pmLeft = pm.getBoundingClientRect().left
  const canvasTarget = pmLeft + bodyLeftPx * factor
  const strips = Array.from(pm.querySelectorAll<HTMLElement>('.page-gap-hf'))

  for (const el of strips) {
    if (el.style.transform !== 'none') el.style.transform = 'none'
    if (!el.style.left) el.style.left = '0px'
  }
  const stripLefts = strips.map((el) => el.getBoundingClientRect().left)
  strips.forEach((el, i) => {

    const own =
      el.style.getPropertyValue('--hf-ml') ||
      el.closest<HTMLElement>('.page-gap')?.style.getPropertyValue('--gap-ml')
    const ownPx = own ? parseFloat(own) : NaN
    const target = Number.isFinite(ownPx) ? pmLeft + ownPx * factor : canvasTarget
    const delta = (target - stripLefts[i]) / factor
    if (Math.abs(delta) < 0.5) return
    el.style.left = `${((parseFloat(el.style.left) || 0) + delta).toFixed(1)}px`
  })

  const anchored = Array.from(pm.querySelectorAll<HTMLElement>('.page-gap [data-paper-x]'))
  const hostLefts = anchored.map((el) => el.offsetParent?.getBoundingClientRect().left)
  anchored.forEach((el, i) => {
    const hostLeft = hostLefts[i]
    if (hostLeft === undefined) return
    const left = (parseFloat(el.dataset.paperX!) - (hostLeft - pmLeft) / factor).toFixed(1)
    if (el.style.left !== `${left}px`) el.style.left = `${left}px`
  })
}

export function clearFloatShifts(pm: HTMLElement): void {
  for (const el of Array.from(pm.querySelectorAll<HTMLElement>('[data-page-float-dy]'))) {
    floatShiftTarget(el).style.removeProperty('--page-float-dy')
    delete el.dataset.pageFloatDy
  }
}
