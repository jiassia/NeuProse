import { Extension } from '@tiptap/core'
import { PAGE_TURN_SEL } from './pagination-gaps'
import { Plugin, PluginKey, Selection, TextSelection } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'

const key = new PluginKey('pageGapArrowNav')

function scrollableAncestor(el: HTMLElement | null): HTMLElement | null {
  for (let n = el; n; n = n.parentElement) {
    if (n.scrollHeight > n.clientHeight + 1) {
      const oy = getComputedStyle(n).overflowY
      if (oy === 'auto' || oy === 'scroll') return n
    }
  }
  return (document.scrollingElement as HTMLElement | null) ?? null
}

type Rect = { left: number; right: number; top: number; bottom: number }

function caretRect(view: EditorView, head: number, dir: -1 | 1): Rect {
  const estimate = view.coordsAtPos(head, dir === 1 ? -1 : 1)
  const domSel = (view.root as Document).getSelection?.()
  if (domSel?.focusNode && view.dom.contains(domSel.focusNode)) {

    const focusEl =
      domSel.focusNode.nodeType === Node.TEXT_NODE
        ? domSel.focusNode.parentElement
        : (domSel.focusNode as HTMLElement)
    if (!focusEl?.closest?.('.page-gap')) {
      try {
        const range = document.createRange()
        range.setStart(domSel.focusNode, domSel.focusOffset)
        range.collapse(true)
        const r = range.getClientRects()[0] ?? range.getBoundingClientRect()
        const estimateH = Math.max(estimate.bottom - estimate.top, 8)
        if (r && r.height > 0 && r.height <= estimateH * 3) return r
      } catch {
        /* element-boundary offsets: fall through to the estimate */
      }
    }
  }
  return estimate
}

let lastConsumedHead = -1
const consumePress = (head: number): boolean => {
  const firstTime = head !== lastConsumedHead
  lastConsumedHead = head
  return firstTime
}

function crossPageGap(view: EditorView, dir: -1 | 1, extend: boolean): boolean {
  const { selection, doc } = view.state
  if (!(selection instanceof TextSelection)) return false
  const caret = caretRect(view, selection.head, dir)
  const lineH = Math.max(caret.bottom - caret.top, 8)

  const estimate = view.coordsAtPos(selection.head, dir === 1 ? -1 : 1)
  const x = (estimate.left + estimate.right) / 2

  let gap: HTMLElement | null = null
  let gapRect: DOMRect | null = null
  for (const el of Array.from(view.dom.querySelectorAll<HTMLElement>(PAGE_TURN_SEL))) {
    const r = el.getBoundingClientRect()
    if (r.height <= 0 || x < r.left - 2 || x > r.right + 2) continue
    if (dir === 1 ? r.top < caret.top : r.bottom > caret.bottom) continue
    if (!gapRect || (dir === 1 ? r.top < gapRect.top : r.bottom > gapRect.bottom)) {
      gap = el
      gapRect = r
    }
  }
  if (!gap || !gapRect) return false

  const scroller = scrollableAncestor(view.dom)
  const savedScrollTop = scroller?.scrollTop ?? 0
  const restore = () => {
    if (scroller) scroller.scrollTop = savedScrollTop
  }
  const ensureVisible = (y: number): number => {
    if (!scroller) return 0
    const s = scroller.getBoundingClientRect()
    const top = Math.max(s.top, 0)
    const bottom = Math.min(s.bottom, window.innerHeight)
    if (y >= top + lineH && y <= bottom - lineH) return 0
    const before = scroller.scrollTop
    scroller.scrollTop += y - (top + bottom) / 2
    return scroller.scrollTop - before
  }

  let caretTop = caret.top
  let caretBottom = caret.bottom
  const band = () =>
    dir === 1
      ? { top: caretBottom, bottom: gapRect!.top }
      : { top: gapRect!.bottom, bottom: caretTop }
  let b = band()
  if (b.bottom - b.top > 2) {
    if (ensureVisible((b.top + b.bottom) / 2) !== 0) {

      const c = caretRect(view, selection.head, dir)
      caretTop = c.top
      caretBottom = c.bottom
      gapRect = gap.getBoundingClientRect()
      b = band()
    }
    const mid = view.posAtCoords({ left: x, top: (b.top + b.bottom) / 2 })
    if (!mid) {

      restore()
      return false
    }
    const r = view.coordsAtPos(mid.pos)
    if (r.top > b.top - 2 && r.bottom < b.bottom + 2) {
      restore()
      return false
    }
  }
  const landingY = (r: DOMRect) => (dir === 1 ? r.bottom + lineH * 0.5 : r.top - lineH * 0.5)
  let landingGapRect: DOMRect = gapRect
  let targetY = landingY(landingGapRect)
  if (ensureVisible(targetY) !== 0) {
    landingGapRect = gap.getBoundingClientRect()
    targetY = landingY(landingGapRect)
  }
  const target = view.posAtCoords({ left: x, top: targetY })
  if (!target) {

    restore()
    return consumePress(selection.head)
  }

  const landed = view.coordsAtPos(target.pos)
  if (
    dir === 1
      ? landed.top > landingGapRect.bottom + lineH * 2
      : landed.bottom < landingGapRect.top - lineH * 2
  ) {
    restore()
    return consumePress(selection.head)
  }
  const next = extend
    ? TextSelection.create(doc, selection.anchor, target.pos)
    : Selection.near(doc.resolve(target.pos), dir)
  if (next.head === selection.head) {
    restore()
    return false
  }

  lastConsumedHead = -1
  view.dispatch(view.state.tr.setSelection(next).scrollIntoView())
  return true
}

let nativeArrow: {
  head: number
  dir: -1 | 1
  extend: boolean
  anchor: number
  gapPositions: number[]
  at: number
} | null = null

function recordNativeArrow(view: EditorView, dir: -1 | 1, extend: boolean): void {
  const { selection } = view.state
  if (!(selection instanceof TextSelection)) {
    nativeArrow = null
    return
  }
  const gapPositions: number[] = []
  for (const el of Array.from(view.dom.querySelectorAll<HTMLElement>(PAGE_TURN_SEL))) {
    try {
      gapPositions.push(view.posAtDOM(el, 0))
    } catch {

    }
  }
  gapPositions.sort((a, b) => a - b)
  nativeArrow = {
    head: selection.head,
    dir,
    extend,
    anchor: selection.anchor,
    gapPositions,
    at: Date.now(),
  }
}

export const PageGapNavExtension = Extension.create({
  name: 'pageGapArrowNav',

  addProseMirrorPlugins() {
    return [
      new Plugin({
        key,
        props: {
          handleKeyDown(view, event) {
            if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return false
            if (event.altKey || event.ctrlKey || event.metaKey) return false
            const dir = event.key === 'ArrowDown' ? 1 : -1
            const handled = crossPageGap(view, dir, event.shiftKey)
            if (handled) nativeArrow = null
            else recordNativeArrow(view, dir, event.shiftKey)
            return handled
          },
        },
        appendTransaction(transactions, oldState, newState) {
          const pending = nativeArrow
          if (!pending) return null
          if (!transactions.some((tr) => tr.selectionSet)) return null

          if (Date.now() - pending.at > 300) {
            nativeArrow = null
            return null
          }
          nativeArrow = null
          const selection = newState.selection
          if (!(selection instanceof TextSelection)) return null
          if (oldState.selection.head !== pending.head) return null
          const moved = selection.head - pending.head
          if (pending.dir === 1 ? moved <= 0 : moved >= 0) return null

          const crossed = pending.gapPositions.filter((gapPos) =>
            pending.dir === 1
              ? gapPos > pending.head && gapPos <= selection.head
              : gapPos <= pending.head && gapPos > selection.head,
          )
          if (crossed.length <= 1) return null
          // eslint-disable-next-line no-console -- deliberate breadcrumb: the


          console.warn('[gap-nav] clamped a multi-boundary native jump', {
            from: pending.head,
            to: selection.head,
            crossed: crossed.length,
          })

          const firstGap = pending.dir === 1 ? Math.min(...crossed) : Math.max(...crossed)

          const neighborGap =
            pending.dir === 1
              ? Math.min(...pending.gapPositions.filter((gapPos) => gapPos > firstGap), Infinity)
              : Math.max(...pending.gapPositions.filter((gapPos) => gapPos < firstGap), -Infinity)
          const nudgedCandidate =
            pending.dir === 1
              ? Math.min(newState.doc.content.size, firstGap + 1)
              : Math.max(0, firstGap - 1)

          const nudged =
            pending.dir === 1
              ? nudgedCandidate >= neighborGap
                ? firstGap
                : nudgedCandidate
              : nudgedCandidate < neighborGap
                ? firstGap
                : nudgedCandidate
          const clampedHead = Selection.near(newState.doc.resolve(nudged), pending.dir).head
          const next = pending.extend
            ? TextSelection.create(newState.doc, pending.anchor, clampedHead)
            : Selection.near(newState.doc.resolve(clampedHead), pending.dir)
          return newState.tr.setSelection(next).scrollIntoView()
        },
      }),
    ]
  },
})
