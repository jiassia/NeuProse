import { Extension, type Editor } from '@tiptap/core'
import { Plugin, PluginKey, type EditorState, type Transaction } from '@tiptap/pm/state'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { isInTable } from '@tiptap/pm/tables'
import { t } from '../i18n/locale'
import { type TabStop } from '@neuprose/docx-engine'

import { SearchHighlight, type ListNumberingStorage } from './extensions'
import { revisionDisplayState } from './marks'
import type { RevisionDisplayMode } from './revision-view'
import {
  affectsBorderGroup,
  borderGroupKey,
  borderMergeFlags,
  type ParaBorderAttrs,
  type StyleBorderLookup,
} from './para-border-merge'
import { rangeSlot } from '../dom-range'
import { PHASED_CONTENT_SETTLED_EVENT, isPhasedContentPending } from '../phased-content'
import { DOC_CSS_COMMITTED_EVENT, WRAP_WIDTHS_COMMITTED_EVENT } from './cjk-punct-shrink'
import { appendsAtEnd, touchedTopLevelBlocks } from './touched-blocks'
import { blockDecorationPlugin } from './local-edit'

const alignRange = rangeSlot()

export const searchPluginKey = new PluginKey<DecorationSet>('docSearch')

export const SearchHighlightExtension = Extension.create({
  name: 'docSearch',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: searchPluginKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, old) {
            const meta = tr.getMeta(searchPluginKey) as SearchHighlight | undefined
            if (meta) {
              return DecorationSet.create(
                tr.doc,
                meta.ranges.map((r, i) =>
                  Decoration.inline(r.from, r.to, {
                    class: i === meta.activeIndex ? 'search-hit search-hit-active' : 'search-hit',
                  }),
                ),
              )
            }
            return old.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)
          },
        },
      }),
    ]
  },
})

export const pendingCommentPluginKey = new PluginKey<DecorationSet>('pendingComment')

export const PendingCommentHighlightExtension = Extension.create({
  name: 'pendingComment',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: pendingCommentPluginKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, old) {
            const meta = tr.getMeta(pendingCommentPluginKey) as
              { from: number; to: number } | null | undefined
            if (meta === null) return DecorationSet.empty
            if (meta) {
              return DecorationSet.create(tr.doc, [
                Decoration.inline(meta.from, meta.to, { class: 'comment-pending' }),
              ])
            }
            return old.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)
          },
        },
      }),
    ]
  },
})

export const resolvedCommentsPluginKey = new PluginKey<Set<string>>('resolvedComments')

export const ResolvedCommentsExtension = Extension.create({
  name: 'resolvedComments',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: resolvedCommentsPluginKey,
        state: {
          init: () => new Set<string>(),
          apply(tr, old) {
            const meta = tr.getMeta(resolvedCommentsPluginKey) as Set<string> | undefined
            return meta ?? old
          },
        },
        props: {
          decorations(state) {
            const done = resolvedCommentsPluginKey.getState(state)
            if (!done || done.size === 0) return null
            const markType = state.schema.marks.comment
            const decos: Decoration[] = []
            state.doc.descendants((node, pos) => {
              if (!node.isText) return
              const mark = node.marks.find((m) => m.type === markType)
              if (!mark) return
              const ids = String(mark.attrs.ids ?? '')
                .split(' ')
                .filter(Boolean)
              if (ids.length === 0 || !ids.every((id) => done.has(id))) return
              decos.push(
                Decoration.inline(pos, pos + node.nodeSize, { class: 'doc-comment-resolved' }),
              )
            })
            return DecorationSet.create(state.doc, decos)
          },
        },
      }),
    ]
  },
})

function textDecorationState(
  key: PluginKey<DecorationSet>,
  decosOf: (node: ProseMirrorNode, pos: number, out: Decoration[]) => void,
) {
  const scan = (root: ProseMirrorNode, base: number, out: Decoration[]) =>
    root.descendants((node, pos) => {
      if (node.isText) decosOf(node, base + pos, out)
    })
  const full = (doc: ProseMirrorNode) => {
    const decos: Decoration[] = []
    scan(doc, 0, decos)
    return decos.length > 0 ? DecorationSet.create(doc, decos) : DecorationSet.empty
  }
  return {
    key,
    state: {
      init: (_config: unknown, state: EditorState) => full(state.doc),
      apply(tr: Transaction, old: DecorationSet) {
        if (!tr.docChanged) return old
        const touched = touchedTopLevelBlocks(tr)
        if (!touched) return full(tr.doc)
        let set = appendsAtEnd(tr) ? old : old.map(tr.mapping, tr.doc)
        const decos: Decoration[] = []
        for (const offset of touched) {
          const node = tr.doc.nodeAt(offset)
          if (!node) continue
          const end = offset + node.nodeSize
          const stale = set.find(offset, end).filter((d) => d.from >= offset && d.to <= end)
          if (stale.length) set = set.remove(stale)
          scan(node, offset + 1, decos)
        }
        return decos.length ? set.add(tr.doc, decos) : set
      },
    },
    props: {
      decorations(state: EditorState) {
        return key.getState(state)
      },
    },
  }
}

export const tabStopPluginKey = new PluginKey<DecorationSet>('tabStops')

export const tabReflowMeta = 'tabReflow'

export function tabReflowStart(
  before: ReadonlyMap<number, number>,
  heightOf: (pos: number) => number | null,
): number | null {
  let from: number | null = null
  for (const [pos, h] of before) {
    const now = heightOf(pos)
    if (now !== null && Math.abs(now - h) > 0.5 && (from === null || pos < from)) from = pos
  }
  return from
}

const TWIPS_PER_PX = 15

const DEFAULT_TAB_TWIPS = 720

export interface TabStopStorage {

  defaultTabStopTwips: number | null
}

declare module '@tiptap/core' {
  interface Storage {
    tabStops: TabStopStorage
  }
}

interface MeasuredTab {
  pos: number

  cssSize: number
  leader?: string

  underlined?: boolean

  collapsed?: boolean

  glue?: boolean

  fixed?: number

  wrap?: boolean
}

export interface TabTargetInput {

  x: number
  minAdv: number
  segWidth: number

  restWidth: number
  paraW: number
  stops: Array<{ x: number; val: TabStop['val']; leader?: string }>

  gridPx: number

  hangingX?: number

  segBreakable?: boolean

  restBlank?: boolean
}

export interface TabTarget {
  target: number

  start: number
  val: TabStop['val']
  leader?: string
  collapsed: boolean

  boxed: boolean
  glue: boolean

  wrap: boolean
}

const STOP_SLACK = 1 / 32

export function resolveTabTarget(input: TabTargetInput): TabTarget {
  const { x, minAdv, segWidth, restWidth, paraW, gridPx, hangingX } = input

  let next = input.stops.find((s) => s.x > x + STOP_SLACK)
  const inHang = hangingX !== undefined && x < hangingX
  if (inHang && !(next && next.x <= hangingX)) next = { x: hangingX, val: 'left' }
  let target: number
  let val: TabStop['val'] = 'left'
  let leader: string | undefined
  if (next) {
    target = next.x
    val = next.val
    leader = next.leader
  } else if (gridPx > 0) {

    target = (Math.floor((x + STOP_SLACK) / gridPx) + 1) * gridPx
  } else {

    target = x + minAdv
  }

  if (val === 'right' || val === 'decimal') target -= segWidth
  else if (val === 'center') target -= segWidth / 2

  const overflow = target + segWidth - (paraW - 1)
  if (val === 'left' && target > paraW - 1 && input.restBlank)
    return {
      target,
      start: target,
      val,
      leader,
      collapsed: false,
      boxed: false,
      glue: false,
      wrap: true,
    }
  if (
    overflow > 0 &&
    (val !== 'left' ||
      target > paraW - 1 ||
      (!inHang && paraW - segWidth - 1 > x && !(input.segBreakable && overflow > minAdv)))
  )
    target = paraW - 1 - restWidth
  let collapsed = false
  let boxed = false
  const start = Math.max(x, target)
  if (target < x + minAdv) {

    if (target > x) boxed = true
    else {
      collapsed = true
      target = x + minAdv / 2 + 0.5
    }
  }
  const glue =
    !collapsed && val !== 'left' && val !== 'bar' && segWidth > 0 && restWidth <= paraW / 2
  return { target, start, val, leader, collapsed, boxed, glue, wrap: false }
}

const paraHasTabCache = new WeakMap<ProseMirrorNode, boolean>()

let spaceMeasureCtx: CanvasRenderingContext2D | null | undefined

type LineCoords = { left: number; top: number; bottom: number }

export function tabSegmentWidth(
  start: LineCoords,
  end: LineCoords,
  paraW: number,
  zoom: number,
): number {
  if (!sameVisualLine(start, end)) return paraW
  return Math.max(0, (end.left - start.left) / zoom)
}

export function sameVisualLine(
  a: { top: number; bottom: number },
  b: { top: number; bottom: number },
): boolean {
  const midA = (a.top + a.bottom) / 2
  const midB = (b.top + b.bottom) / 2
  return (midA > b.top && midA < b.bottom) || (midB > a.top && midB < a.bottom)
}

function spaceWidthPx(cs: CSSStyleDeclaration): number {
  if (spaceMeasureCtx === undefined)
    spaceMeasureCtx = document.createElement('canvas').getContext('2d')
  if (!spaceMeasureCtx) return 4
  spaceMeasureCtx.font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`
  const w = spaceMeasureCtx.measureText(' ').width + (parseFloat(cs.letterSpacing) || 0)

  return Math.max(1, w * 1.2)
}

function tabGlyphLeft(view: EditorView, pos: number): number | null {
  const { node, offset } = view.domAtPos(pos, 1)
  if (node.nodeType !== Node.TEXT_NODE || node.nodeValue?.[offset] !== '\t') return null
  const range = document.createRange()
  range.setStart(node, offset)
  range.setEnd(node, offset + 1)
  const rect = range.getClientRects()[0]
  return rect ? rect.left : null
}

const SEG_BREAKABLE_RE = /\s|[\u2E80-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF\uFF00-\uFFEF]/

export function tocLeaderGap(
  titleLastRight: number,
  lineLeft: number,
  stopRight: number,
  pageWidth: number,
  minGap: number,
): number {
  const free = stopRight - titleLastRight - pageWidth
  if (free >= minGap) return free
  if (titleLastRight < stopRight) return 0
  return Math.max(0, stopRight - lineLeft - pageWidth)
}

function lastLineRect(el: HTMLElement): DOMRect | null {
  const range = alignRange()
  range.selectNodeContents(el)
  const rects = Array.from(range.getClientRects()).filter((r) => r.width > 0 || r.height > 0)
  if (rects.length === 0) return null
  let last = rects[0]
  for (const r of rects)
    if (
      r.bottom > last.bottom + 0.5 ||
      (Math.abs(r.bottom - last.bottom) <= 0.5 && r.right > last.right)
    )
      last = r
  return last
}

const MEASURE_RETRY_MAX = 10
const TOC_GAP_SLACK_PX = 1

const MEASURE_SIGS_MAX = 8

export const tabLayoutDiag = { freezes: 0 }

class TabLayoutView {
  private lastSig = ''
  private seenSigs = new Set<string>()
  private frozen = false
  private retryRaf = 0
  private retries = 0
  private resizeObserver?: ResizeObserver
  private lastDomWidth = -1

  private heightsBefore = new Map<number, number>()

  private tocGaps = new WeakMap<HTMLElement, string>()

  private onFontsLoaded = () => {
    this.invalidate()
    this.measure()
  }
  private onPhasedSettled = () => {
    this.invalidate()
    this.measure()
  }

  constructor(
    private view: EditorView,
    private storage: TabStopStorage,
  ) {
    this.measure()
    document.fonts?.addEventListener('loadingdone', this.onFontsLoaded)
    document.addEventListener(PHASED_CONTENT_SETTLED_EVENT, this.onPhasedSettled)

    document.addEventListener(DOC_CSS_COMMITTED_EVENT, this.onPhasedSettled)
    document.addEventListener(WRAP_WIDTHS_COMMITTED_EVENT, this.onPhasedSettled)
    if (typeof ResizeObserver !== 'undefined') {

      this.resizeObserver = new ResizeObserver(() => {
        const w = this.view.dom.offsetWidth
        if (w === this.lastDomWidth) return
        this.lastDomWidth = w
        this.invalidate()
        this.measure()
      })
      this.resizeObserver.observe(view.dom)
    }
  }

  private invalidate() {
    this.seenSigs.clear()
    this.frozen = false
  }

  update(view: EditorView, prevState: EditorState) {
    if (view.state.doc !== prevState.doc) {
      this.invalidate()
    } else if (

      tabStopPluginKey.getState(view.state) === tabStopPluginKey.getState(prevState)
    ) {
      return
    } else {
      this.signalReflow()
    }
    this.measure()
  }

  private paraHeight(pos: number): number | null {
    const el = this.view.nodeDOM(pos)
    return el instanceof HTMLElement ? el.getBoundingClientRect().height : null
  }

  private signalReflow() {
    const from = tabReflowStart(this.heightsBefore, (pos) => this.paraHeight(pos))
    if (from === null) return
    const { view } = this
    view.dispatch(view.state.tr.setMeta(tabReflowMeta, from).setMeta('addToHistory', false))
  }

  destroy() {
    document.fonts?.removeEventListener('loadingdone', this.onFontsLoaded)
    document.removeEventListener(PHASED_CONTENT_SETTLED_EVENT, this.onPhasedSettled)
    document.removeEventListener(DOC_CSS_COMMITTED_EVENT, this.onPhasedSettled)
    document.removeEventListener(WRAP_WIDTHS_COMMITTED_EVENT, this.onPhasedSettled)
    this.resizeObserver?.disconnect()
    if (this.retryRaf) cancelAnimationFrame(this.retryRaf)
  }

  private scheduleRetry() {
    if (this.retryRaf || this.retries >= MEASURE_RETRY_MAX) return
    this.retries++
    this.retryRaf = requestAnimationFrame(() => {
      this.retryRaf = 0
      this.measure()
    })
  }

  private measure() {
    if (this.retryRaf) {
      cancelAnimationFrame(this.retryRaf)
      this.retryRaf = 0
    }
    const { view } = this

    if (isPhasedContentPending()) return
    if (!view.dom.isConnected) {
      this.scheduleRetry()
      return
    }

    this.layoutTocLines()

    const paras: Array<{ node: ProseMirrorNode; pos: number }> = []
    view.state.doc.descendants((node, pos) => {
      if (!node.isTextblock) return true
      let hasTab = paraHasTabCache.get(node)
      if (hasTab === undefined) {
        hasTab = node.textContent.includes('\t')
        paraHasTabCache.set(node, hasTab)
      }
      if (hasTab) paras.push({ node, pos })
      return false
    })

    this.heightsBefore = new Map()
    for (const para of paras) {
      const h = this.paraHeight(para.pos)
      if (h !== null) this.heightsBefore.set(para.pos, h)
    }

    const paraRanges: Array<{ from: number; to: number }> = []
    const tabs: MeasuredTab[] = []
    let measurable = false

    if (paras.length > 0) view.dom.classList.add('doc-tabs-measuring')
    try {
      for (const para of paras) {
        const measured = this.measureParagraph(para.node, para.pos)
        if (!measured) continue
        measurable = true
        paraRanges.push({ from: para.pos, to: para.pos + para.node.nodeSize })
        tabs.push(...measured)
      }
    } finally {
      view.dom.classList.remove('doc-tabs-measuring')
    }

    if (paras.length > 0 && !measurable) {
      this.scheduleRetry()
      return
    }
    this.retries = 0

    const sig = JSON.stringify([paraRanges, tabs])
    if (sig === this.lastSig) return
    if (this.frozen) return
    if (this.seenSigs.has(sig) || this.seenSigs.size >= MEASURE_SIGS_MAX) {

      this.frozen = true
      tabLayoutDiag.freezes++
      console.warn('[docs] tab-stop layout did not converge; keeping current tab decorations')
      return
    }
    this.seenSigs.add(sig)
    this.lastSig = sig

    const old = tabStopPluginKey.getState(view.state)
    if (tabs.length === 0 && paraRanges.length === 0 && (!old || old === DecorationSet.empty))
      return

    const decos: Decoration[] = []
    for (const r of paraRanges)
      decos.push(Decoration.node(r.from, r.to, { class: 'has-tab-stops' }))
    for (const t of tabs) {

      const leader = t.leader && t.leader !== 'none' && !t.wrap ? ` doc-tab-leader-${t.leader}` : ''
      const underline = t.underlined ? ' doc-tab-underline' : ''
      const fixed = t.fixed !== undefined
      const collapse = t.collapsed && !fixed ? ' doc-tab-collapse' : ''
      const glue = t.glue && !fixed ? ' doc-tab-glue' : ''
      const box = fixed ? ' doc-tab-fixed' : ''
      const wrap = t.wrap ? ' doc-tab-wrap' : ''
      decos.push(
        Decoration.inline(
          t.pos,
          t.pos + 1,
          {
            class: `doc-tab${leader}${underline}${collapse}${glue}${box}${wrap}`,
            style: fixed ? `width:${t.fixed}px` : `tab-size:${t.cssSize}px`,
          },
          { wrap: t.wrap },
        ),
      )
    }
    view.dispatch(view.state.tr.setMeta(tabStopPluginKey, decos).setMeta('addToHistory', false))
  }

  private layoutTocLines() {
    const { view } = this
    const lines = view.dom.querySelectorAll<HTMLElement>('.doc-toc-line')
    if (lines.length === 0) return
    const changed: Array<{ el: HTMLElement; before: number }> = []
    const pending: Array<{ tail: HTMLElement; gap: string; el: HTMLElement }> = []

    for (const el of lines) {
      const body = el.querySelector<HTMLElement>(':scope > .doc-toc-body')
      const title = body?.querySelector<HTMLElement>(':scope > .doc-toc-title')
      const tail = body?.querySelector<HTMLElement>(':scope > .doc-toc-tail')
      const page = tail?.querySelector<HTMLElement>(':scope > .doc-toc-page')
      if (!body || !title || !tail || !page || el.offsetWidth === 0) continue
      const bodyRect = body.getBoundingClientRect()
      if (bodyRect.width === 0) continue
      const zoom = el.getBoundingClientRect().width / el.offsetWidth
      const titleLast = lastLineRect(title)
      if (!titleLast) continue
      const cs = getComputedStyle(body)
      const bodyLeft = bodyRect.left + (parseFloat(cs.paddingLeft) || 0) * zoom
      const bodyRight = bodyRect.right - (parseFloat(cs.paddingRight) || 0) * zoom

      const stopPt = parseFloat(cs.getPropertyValue('--doc-toc-stop'))
      const wrap = el.parentElement
      const stopX =
        Number.isFinite(stopPt) && wrap
          ? Math.min(
              bodyRight,
              wrap.getBoundingClientRect().left +
                ((stopPt * 96) / 72 - (parseFloat(getComputedStyle(wrap).marginLeft) || 0)) * zoom,
            )
          : bodyRight
      const pageW = page.getBoundingClientRect().width

      const minGap = 1 * zoom
      const free = tocLeaderGap(titleLast.right, bodyLeft, stopX, pageW, minGap)

      const gapPx = free > 0 ? Math.max(0, free / zoom - TOC_GAP_SLACK_PX) : 0
      const gap = `${gapPx.toFixed(2)}px`
      if (this.tocGaps.get(tail) === gap) continue
      pending.push({ tail, gap, el })
    }
    if (pending.length === 0) return
    for (const p of pending) changed.push({ el: p.el, before: p.el.getBoundingClientRect().height })
    for (const p of pending) {
      p.tail.style.setProperty('--doc-toc-gap', p.gap)
      this.tocGaps.set(p.tail, p.gap)
    }
    let from: number | null = null
    for (const c of changed) {
      if (Math.abs(c.el.getBoundingClientRect().height - c.before) <= 0.5) continue
      const pos = view.posAtDOM(c.el, 0)
      if (from === null || pos < from) from = pos
    }
    if (from === null) return
    view.dispatch(view.state.tr.setMeta(tabReflowMeta, from).setMeta('addToHistory', false))
  }

  private measureParagraph(node: ProseMirrorNode, pos: number): MeasuredTab[] | null {
    const { view } = this
    const el = view.nodeDOM(pos)
    if (!(el instanceof HTMLElement) || el.offsetWidth === 0) return null
    const rect = el.getBoundingClientRect()
    if (rect.width === 0) return null

    const zoom = rect.width / el.offsetWidth
    const cs = window.getComputedStyle(el)
    if (cs.direction === 'rtl') return null

    const marginLeft = parseFloat(cs.marginLeft) || 0
    const paddingLeft = parseFloat(cs.paddingLeft) || 0
    const paddingRight = parseFloat(cs.paddingRight) || 0
    const originX = rect.left - marginLeft * zoom

    const paraW = marginLeft + el.clientWidth - paddingRight

    const contentEdge = marginLeft + paddingLeft

    const align = (node.attrs?.align as string | null) ?? cs.textAlign
    let lineRects: DOMRect[] | null = null
    let firstLineTop = Infinity
    if (align === 'center' || align === 'right' || align === 'end') {
      const range = alignRange()
      range.selectNodeContents(el)
      lineRects = Array.from(range.getClientRects())
      for (const r of lineRects) if (r.height > 0) firstLineTop = Math.min(firstLineTop, r.top)
    }
    const contentLeft = rect.left + ((parseFloat(cs.borderLeftWidth) || 0) + paddingLeft) * zoom
    const textIndent = parseFloat(cs.textIndent) || 0
    const alignShiftAt = (coords: { top: number; bottom: number }): number => {
      if (!lineRects) return 0
      const mid = (coords.top + coords.bottom) / 2
      let lineLeft = Infinity
      let lineTop = Infinity
      for (const r of lineRects) {
        if (r.top > mid || r.bottom < mid) continue
        lineLeft = Math.min(lineLeft, r.left)
        lineTop = Math.min(lineTop, r.top)
      }
      if (!Number.isFinite(lineLeft)) return 0
      const expected = contentLeft + (lineTop <= firstLineTop + 1 ? textIndent * zoom : 0)
      return Math.max(0, lineLeft - expected)
    }

    const minAdv = spaceWidthPx(cs) + 1
    let stops: TabStop[] = []
    const raw = node.attrs?.tabStops as string | null
    if (raw) {
      try {
        const parsed = JSON.parse(raw)
        if (Array.isArray(parsed)) stops = parsed
      } catch {

      }
    }
    const stopsPx = stops
      .filter((s) => s.val !== 'clear' && s.val !== 'bar' && Number.isFinite(s.pos))

      .map((s) => ({
        x: s.rel === 'margin' ? (s.pos / 100) * paraW : s.pos / TWIPS_PER_PX,
        val: s.val,
        leader: s.leader,
      }))
      .sort((a, b) => a.x - b.x)

    const tabPositions: number[] = []
    const tabUnderlined = new Map<number, boolean>()
    const breakPositions: number[] = []
    node.forEach((child, offset) => {
      if (child.type.name === 'hardBreak') {

        const dom = view.nodeDOM(pos + 1 + offset) as Element | null
        if (!dom || dom.getClientRects().length > 0) breakPositions.push(pos + 1 + offset)
      }
      if (!child.isText || !child.text) return
      const underlined = child.marks.some((m) => m.type.name === 'underline')
      for (let i = 0; i < child.text.length; i++) {
        if (child.text[i] !== '\t') continue
        const p = pos + 1 + offset + i
        tabPositions.push(p)
        if (underlined) tabUnderlined.set(p, true)
      }
    })

    const paraEnd = pos + node.nodeSize - 1

    const endsAtBreak: boolean[] = []
    const segBreakable: boolean[] = []
    const restBlank: boolean[] = []
    const segWidths = tabPositions.map((tabPos, i) => {
      const segStart = tabPos + 1
      const nextTab = i + 1 < tabPositions.length ? tabPositions[i + 1] : paraEnd

      const nextBreak = breakPositions.find((b) => b >= segStart && b < nextTab)
      endsAtBreak[i] = nextBreak !== undefined
      const segEnd = nextBreak ?? nextTab
      const lineEnd = breakPositions.find((b) => b >= segStart) ?? paraEnd
      restBlank[i] =
        node.textBetween(segStart - pos - 1, lineEnd - pos - 1, undefined, '\ufffc').trim() === ''
      if (segEnd <= segStart) return 0
      segBreakable[i] = SEG_BREAKABLE_RE.test(
        node.textBetween(segStart - pos - 1, segEnd - pos - 1).trim(),
      )
      try {
        return tabSegmentWidth(
          view.coordsAtPos(segStart, 1),
          view.coordsAtPos(segEnd, -1),
          paraW,
          zoom,
        )
      } catch {
        return 0
      }
    })

    const restWidths = [...segWidths]
    for (let i = restWidths.length - 2; i >= 0; i--) {
      if (!endsAtBreak[i]) restWidths[i] += restWidths[i + 1]
    }
    const out: MeasuredTab[] = []

    const current = tabStopPluginKey.getState(view.state)
    let prevLine: { top: number; bottom: number } | null = null
    let prevEnd = 0
    for (let i = 0; i < tabPositions.length; i++) {
      const tabPos = tabPositions[i]

      const wrapped = current?.find(tabPos, tabPos + 1).some((d) => d.spec.wrap === true)
      let coords: { left: number; top: number; bottom: number }
      try {
        coords = view.coordsAtPos(tabPos, wrapped ? -1 : 1)

        const glyphLeft = wrapped ? null : tabGlyphLeft(view, tabPos)
        if (glyphLeft !== null) coords = { ...coords, left: glyphLeft }
      } catch {
        continue
      }
      const measuredX = (coords.left - alignShiftAt(coords) - originX) / zoom
      const sameLine = prevLine != null && sameVisualLine(coords, prevLine)
      let x = sameLine ? prevEnd : measuredX
      prevLine = { top: coords.top, bottom: coords.bottom }

      const segWidth = segWidths[i]
      const gridTwips = this.storage.defaultTabStopTwips ?? DEFAULT_TAB_TWIPS

      const inHang = textIndent < 0 && x < contentEdge
      const tabInput = {
        x,
        minAdv,
        segWidth,
        restWidth: restWidths[i],
        paraW,
        stops: stopsPx,
        gridPx: gridTwips > 0 ? gridTwips / TWIPS_PER_PX : 0,
        hangingX: inHang ? contentEdge : undefined,
        segBreakable: segBreakable[i],

        restBlank: restBlank[i] && x > contentEdge + STOP_SLACK,
      }
      let resolved = resolveTabTarget(tabInput)
      const wrap = resolved.wrap

      if (wrap) {
        resolved = resolveTabTarget({ ...tabInput, x: contentEdge, restBlank: false })
        x = contentEdge
      }
      const { target, start, leader, collapsed, boxed, glue } = resolved

      const cssSize = inHang ? 0 : Math.max(target - contentEdge, x - contentEdge + 0.6, 0.5)
      prevEnd = start + segWidth

      out.push({
        pos: tabPos,
        cssSize: Math.round(cssSize * 2) / 2,
        leader,
        underlined: tabUnderlined.get(tabPos),
        collapsed,
        glue,
        wrap,
        fixed: inHang
          ? Math.round((start - x) * 2) / 2
          : boxed
            ? Math.round((target - x) * 64) / 64
            : undefined,
      })
    }
    return out
  }
}

export const TabStopExtension = Extension.create({
  name: 'tabStops',
  addStorage() {
    return { defaultTabStopTwips: null } as TabStopStorage
  },
  addKeyboardShortcuts() {

    const insertTab = () => {
      if (!this.editor.isEditable) return false
      if (this.editor.isActive('docListItem')) return false
      if (isInTable(this.editor.state)) return false
      const { state, view } = this.editor
      if (!state.selection.$from.parent.isTextblock) return true
      view.dispatch(state.tr.insertText('\t').scrollIntoView())
      return true
    }
    const swallowShiftTab = () => {
      if (!this.editor.isEditable) return false
      if (this.editor.isActive('docListItem')) return false
      if (isInTable(this.editor.state)) return false
      return true
    }
    return {
      Tab: insertTab,
      'Shift-Tab': swallowShiftTab,
    }
  },
  addProseMirrorPlugins() {
    const storage = this.storage as TabStopStorage
    return [
      new Plugin({
        key: tabStopPluginKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, old) {
            const meta = tr.getMeta(tabStopPluginKey) as readonly Decoration[] | undefined
            // Preserve transaction metadata for the real dispatch after selection validation.
            if (meta) return DecorationSet.create(tr.doc, [...meta])
            return old.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)
          },
        },
        view: (view) => new TabLayoutView(view, storage),
      }),
    ]
  },
})

const dropCapPluginKey = new PluginKey<DecorationSet>('dropCap')

export const DropCapExtension = Extension.create({
  name: 'dropCap',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: dropCapPluginKey,
        props: {
          decorations(state) {
            const decos: Decoration[] = []
            state.doc.forEach((node, offset) => {
              const raw = node.attrs?.dropCap as string | null
              if (!raw) return

              const szOf = (n: ProseMirrorNode | null): number | undefined =>
                n?.isText
                  ? ((n.marks.find((m) => m.type.name === 'docTextStyle')?.attrs.sizeHalfPoints as
                      number | undefined) ?? undefined)
                  : undefined
              const firstSz = szOf(node.firstChild)
              let restSz: number | undefined
              node.forEach((child, _off, i) => {
                if (i === 0 || restSz !== undefined || !child.isText) return
                restSz = szOf(child) ?? 0
              })
              const ownSize =
                firstSz !== undefined &&
                (restSz !== undefined ? firstSz >= Math.max(restSz, 20) * 1.8 : firstSz >= 48)
              decos.push(
                Decoration.node(offset, offset + node.nodeSize, {
                  'data-drop-cap': raw,
                  class: ownSize ? 'has-drop-cap drop-cap-own-size' : 'has-drop-cap',
                }),
              )
            })
            return decos.length > 0 ? DecorationSet.create(state.doc, decos) : DecorationSet.empty
          },
        },
      }),
    ]
  },
})

const wsRunPluginKey = new PluginKey<DecorationSet>('wsRunLineHeight')

export const WsRunLineHeightExtension = Extension.create({
  name: 'wsRunLineHeight',
  addProseMirrorPlugins() {
    return [
      new Plugin(
        textDecorationState(wsRunPluginKey, (node, pos, decos) => {
          if (!node.text || !/^[ \t]+$/.test(node.text)) return

          const styled = node.marks.some(
            (m) => m.type.name === 'docTextStyle' && (m.attrs.sizeHalfPoints || m.attrs.styleId),
          )
          if (!styled) return
          decos.push(Decoration.inline(pos, pos + node.nodeSize, { class: 'doc-ws-run' }))
        }),
      ),
    ]
  },
})

export const paraBorderMergePluginKey = new PluginKey('paraBorderMerge')

const styleTableIds = new WeakMap<object, number>()
let nextStyleTableId = 0
function styleBorderLookup(editor: Editor): {
  lookup: StyleBorderLookup | undefined
  sig: string
} {
  const styles = (editor.storage.listNumbering as ListNumberingStorage | undefined)?.styles
  if (!styles) return { lookup: undefined, sig: '' }
  let id = styleTableIds.get(styles)
  if (id == null) styleTableIds.set(styles, (id = ++nextStyleTableId))
  let defaultId: string | null = null
  for (const info of styles.values()) {
    if (info.isDefault && info.type === 'paragraph') defaultId = info.styleId
  }
  return {
    lookup: (styleId) => {
      const d = styles.get(styleId ?? defaultId ?? '')?.display
      return d ? { borderSides: d.borderSides, shadingFill: d.shadingFill } : undefined
    },
    sig: String(id),
  }
}

export const ParaBorderMergeExtension = Extension.create({
  name: 'paraBorderMerge',
  addProseMirrorPlugins() {
    const styleTable = () => styleBorderLookup(this.editor)
    return [
      blockDecorationPlugin({
        key: paraBorderMergePluginKey,
        build(doc) {
          const { lookup } = styleTable()
          const items: ParaBorderAttrs[] = []
          const spans: Array<{ from: number; to: number }> = []
          doc.forEach((node, offset) => {

            items.push(node.isTextblock ? (node.attrs as ParaBorderAttrs) : { break: true })
            spans.push({ from: offset, to: offset + node.nodeSize })
          })
          const decos: Decoration[] = []
          borderMergeFlags(items, lookup).forEach((f, i) => {
            if (!f.suppressTop && !f.suppressBottom) return
            const cls = [
              f.suppressTop ? 'pbdr-suppress-top' : '',
              f.suppressBottom ? 'pbdr-suppress-bottom' : '',
            ]
              .filter(Boolean)
              .join(' ')
            decos.push(Decoration.node(spans[i].from, spans[i].to, { class: cls }))
          })
          return decos
        },

        needsRecompute: (node) =>
          node.isTextblock &&
          affectsBorderGroup(node.attrs as ParaBorderAttrs, styleTable().lookup),

        changed: (before, after) => {
          const { lookup } = styleTable()
          const key = (n: ProseMirrorNode) =>
            n.isTextblock ? borderGroupKey(n.attrs as ParaBorderAttrs, lookup) : ''
          return key(before) !== key(after)
        },

        signature: () => styleTable().sig,
      }),
    ]
  },
})

const sdtPluginKey = new PluginKey<boolean>('sdt')

export const SdtExtension = Extension.create({
  name: 'sdt',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: sdtPluginKey,

        state: {
          init: () => false,
          apply: (tr, focused) => (tr.getMeta(sdtPluginKey) as boolean | undefined) ?? focused,
        },

        view: (editorView) => {
          const onWindowBlur = () => {
            if (sdtPluginKey.getState(editorView.state)) {
              editorView.dispatch(editorView.state.tr.setMeta(sdtPluginKey, false))
            }
          }
          window.addEventListener('blur', onWindowBlur)
          return { destroy: () => window.removeEventListener('blur', onWindowBlur) }
        },
        props: {
          handleDOMEvents: {
            focus: (view) => {
              view.dispatch(view.state.tr.setMeta(sdtPluginKey, true))
              return false
            },
            blur: (view, event) => {

              if ((event as FocusEvent).relatedTarget) return false
              view.dispatch(view.state.tr.setMeta(sdtPluginKey, false))
              return false
            },
          },
          decorations(state) {

            if (!sdtPluginKey.getState(state)) return DecorationSet.empty
            const { from, to } = state.selection

            type Entry = { offset: number; end: number; alias: string; group?: number }
            const entries: Entry[] = []
            state.doc.forEach((node, offset) => {
              const raw = node.attrs?.sdtShell as string | null
              if (!raw) return
              let alias = ''
              let group: number | undefined
              try {
                const parsed = JSON.parse(raw)
                alias = parsed?.alias || parsed?.tag || t('editorContentControl')
                if (typeof parsed?.group === 'number') group = parsed.group
              } catch {

              }
              entries.push({ offset, end: offset + node.nodeSize, alias, group })
            })
            const rangeOf = (e: Entry): [number, number] => {
              if (e.group === undefined) return [e.offset, e.end]
              const members = entries.filter((m) => m.group === e.group)
              return [members[0].offset, members[members.length - 1].end]
            }
            const hit = entries.find((e) => {
              const [start, end] = rangeOf(e)
              return from >= start && to <= end
            })
            if (!hit) return DecorationSet.empty
            const members =
              hit.group === undefined ? [hit] : entries.filter((m) => m.group === hit.group)
            const decos = members.map((m, i) =>
              Decoration.node(m.offset, m.end, {

                ...(i === 0 ? { 'data-sdt-alias': m.alias } : {}),
                class: i === 0 ? 'has-sdt' : 'has-sdt has-sdt-follow',
              }),
            )
            return DecorationSet.create(state.doc, decos)
          },
        },
      }),
    ]
  },
})

const moveRevisionPluginKey = new PluginKey('moveRevision')

export const MoveRevisionExtension = Extension.create({
  name: 'moveRevision',
  addProseMirrorPlugins() {
    return [
      blockDecorationPlugin({
        key: moveRevisionPluginKey,
        build(doc) {
          const decos: Decoration[] = []
          doc.forEach((node, offset) => {
            const rev = node.attrs?.moveRevision as string | null
            if (!rev) return

            let author = ''
            let runLevel = false
            node.descendants((child) => {
              if (!child.isText) return
              const m = child.marks.find((x) => x.type.name === (rev === 'from' ? 'del' : 'ins'))
              if (m?.attrs.move) runLevel = true
              if (m && !author) author = String(m.attrs.author ?? '')
            })
            if (runLevel) return
            decos.push(
              Decoration.node(offset, offset + node.nodeSize, {
                'data-move-revision': rev,
                'data-rev-author': author,
                class: rev === 'from' ? 'has-move-from' : 'has-move-to',
              }),
            )
          })
          return decos
        },
        needsRecompute: (node) => !!node.attrs?.moveRevision,
      }),
    ]
  },
})

const paraMarkDelPluginKey = new PluginKey('paraMarkDel')

export function paraDeletionClass(node: {
  attrs?: Record<string, unknown>
  childCount: number
  forEach: (f: (child: { marks: readonly { type: { name: string } }[] }) => void) => void
}): string | null {
  let visible = false
  node.forEach((child) => {
    if (!child.marks.some((m) => m.type.name === 'del')) visible = true
  })
  if (node.attrs?.paraMarkDel) {
    return visible ? 'doc-para-mark-del' : 'doc-para-mark-del doc-para-del-collapse'
  }
  return !visible && node.childCount > 0 ? 'doc-para-content-del' : null
}

export function paraJoinClasses(
  doc: ProseMirrorNode,
  mode: RevisionDisplayMode,
): Map<number, string> {
  const out = new Map<number, string>()
  if (mode !== 'none' && mode !== 'simple') return out
  const collapsed = (n: ProseMirrorNode) =>
    !!paraDeletionClass(n)?.includes('doc-para-del-collapse')
  for (let i = 0; i + 1 < doc.childCount; i++) {
    const head = doc.child(i)
    if (!head.isTextblock || !head.attrs?.paraMarkDel || collapsed(head)) continue

    let j = i + 1
    while (j < doc.childCount && doc.child(j).isTextblock && collapsed(doc.child(j))) j++
    if (j >= doc.childCount || !doc.child(j).isTextblock) continue
    out.set(i, `${out.get(i) ?? ''} doc-para-join-head`.trim())
    out.set(j, 'doc-para-join-tail')
  }
  return out
}

export const ParaMarkDelExtension = Extension.create({
  name: 'paraMarkDel',
  addProseMirrorPlugins() {
    return [
      blockDecorationPlugin({
        key: paraMarkDelPluginKey,
        build(doc) {
          const decos: Decoration[] = []
          const joins = paraJoinClasses(doc, revisionDisplayState.mode)
          doc.forEach((node, offset, index) => {
            if (!node.isTextblock && !node.attrs?.paraMarkDel) return
            const cls = [paraDeletionClass(node), joins.get(index)].filter(Boolean).join(' ')
            if (cls) decos.push(Decoration.node(offset, offset + node.nodeSize, { class: cls }))
          })
          return decos
        },
        needsRecompute: (node) =>
          !!node.attrs?.paraMarkDel ||
          (node.isTextblock && node.childCount > 0 && paraDeletionClass(node) !== null),
        signature: () => revisionDisplayState.mode,
      }),
    ]
  },
})

const pPrChangePluginKey = new PluginKey('pPrChange')

export const PPrChangeExtension = Extension.create({
  name: 'pPrChange',
  addProseMirrorPlugins() {
    return [
      blockDecorationPlugin({
        key: pPrChangePluginKey,
        build(doc) {
          const decos: Decoration[] = []
          doc.forEach((node, offset) => {
            const raw = node.attrs?.pPrChange as string | null
            if (!raw) return
            let author = ''
            let old: Record<string, unknown> = {}
            try {
              const parsed = JSON.parse(raw)
              author = parsed?.author || ''
              old = (parsed?.old ?? {}) as Record<string, unknown>
            } catch {

            }

            let style = ''
            if (revisionDisplayState.mode === 'original') {
              const styles = [
                `text-align:${(old.align as string) ?? 'start'}`,
                `margin-left:${old.indentLeft ? Number(old.indentLeft) / 20 : 0}pt`,
                `margin-right:${old.indentRight ? Number(old.indentRight) / 20 : 0}pt`,
                `text-indent:${old.indentFirstLine ? Number(old.indentFirstLine) / 20 : 0}pt`,
                `margin-top:${old.spaceBefore ? Number(old.spaceBefore) / 20 : 0}pt`,
                `margin-bottom:${old.spaceAfter ? Number(old.spaceAfter) / 20 : 0}pt`,
                `background:${old.shadingFill ? `#${old.shadingFill}` : 'transparent'}`,
              ]
              if (old.lineRule === 'exact' || old.lineRule === 'atLeast') {
                styles.push(`line-height:${Number(old.lineRawTwips || 240) / 20}pt`)
              } else if (old.lineSpacing) {
                styles.push(`line-height:${Number(old.lineSpacing) * 1.2}`)
              } else {
                styles.push('line-height:inherit')
              }
              style = styles.join(';')
            }
            decos.push(
              Decoration.node(offset, offset + node.nodeSize, {
                'data-ppr-change-author': author,
                'data-ppr-change-label': t('editorFormatRevision'),
                class: 'has-ppr-change',
                ...(style ? { style } : {}),
              }),
            )
          })
          return decos
        },
        needsRecompute: (node) => !!node.attrs?.pPrChange,

        signature: () => revisionDisplayState.mode,
      }),
    ]
  },
})
