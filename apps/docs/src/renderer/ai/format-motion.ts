import { useEffect } from 'react'
import type { Editor } from '@tiptap/core'
import type { Transaction } from '@tiptap/pm/state'
import { DOCS_FORMAT_MOTION } from './format-task'

const duration = 235
const paintProperties = [
  'color',
  'direction',
  'font',
  'font-variant',
  'letter-spacing',
  'line-height',
  'padding',
  'tab-size',
  'text-align',
  'text-indent',
  'white-space',
  'word-break',
  'word-spacing',
  'writing-mode',
]

function visualCopy(element: HTMLElement, rect: DOMRect, viewport: DOMRect) {
  const copy = element.cloneNode(true) as HTMLElement
  copy.removeAttribute('id')
  copy.querySelectorAll('[id]').forEach((node) => node.removeAttribute('id'))
  const computed = getComputedStyle(element)
  for (const property of paintProperties) {
    copy.style.setProperty(property, computed.getPropertyValue(property))
  }
  const unscaledWidth = element.offsetWidth || rect.width
  const scale = unscaledWidth ? rect.width / unscaledWidth : 1
  Object.assign(copy.style, {
    position: 'absolute',
    top: rect.top - viewport.top + 'px',
    left: rect.left - viewport.left + 'px',
    margin: '0',
    width: unscaledWidth + 'px',
    transform: 'scale(' + scale + ')',
    transformOrigin: 'top left',
    boxSizing: 'border-box',
  })
  return copy
}

export function useFormatMotion(editor: Editor) {
  useEffect(() => {
    const reduce = matchMedia('(prefers-reduced-motion: reduce)')
    let frame = 0
    let capture:
      | { shell: HTMLElement; scrollTop: number; anchor?: number; boxes: Map<number, number> }
      | undefined
    const running = new Set<Animation>()
    let layer: HTMLElement | undefined
    const cancel = () => {
      for (const animation of running) animation.cancel()
      running.clear()
      layer?.remove()
      layer = undefined
    }
    const paragraphAt = (pos: number) => {
      const node = editor.view.nodeDOM(pos)
      return node instanceof HTMLElement ? node : undefined
    }
    const before = ({ transaction }: { transaction: Transaction }) => {
      if (!transaction.getMeta(DOCS_FORMAT_MOTION)) return
      cancelAnimationFrame(frame)
      cancel()
      capture = undefined
      const shell = editor.view.dom.closest<HTMLElement>('.editor-scroll')
      if (!shell) return
      const viewport = shell.getBoundingClientRect()
      const boxes = new Map<number, number>()
      let anchor: number | undefined
      transaction.before.forEach((node, pos) => {
        if (node.type.name !== 'docParagraph' && node.type.name !== 'docHeading') return
        const y = paragraphAt(pos)?.getBoundingClientRect()
        if (!y || y.bottom < viewport.top || y.top > viewport.bottom) return
        boxes.set(pos, y.top)
        if (anchor === undefined && y.top >= viewport.top) anchor = pos
      })
      capture = { shell, scrollTop: shell.scrollTop, anchor, boxes }
    }
    const after = ({ transaction }: { transaction: Transaction }) => {
      if (!transaction.getMeta(DOCS_FORMAT_MOTION) || !capture) return
      const { shell, scrollTop, anchor, boxes } = capture
      capture = undefined
      frame = requestAnimationFrame(() => {
        if (editor.isDestroyed || !shell.isConnected || document.hidden) return
        const anchorElement = anchor === undefined ? undefined : paragraphAt(anchor)
        if (
          anchorElement &&
          anchor !== undefined &&
          scrollTop > 4 &&
          Math.abs(shell.scrollTop - scrollTop) < 5
        ) {
          const shift = anchorElement.getBoundingClientRect().top - (boxes.get(anchor) ?? 0)
          if (Math.abs(shift) > 1) shell.scrollTop += shift
        }
        if (reduce.matches) return
        const viewport = shell.getBoundingClientRect()
        const presentation = document.createElement('div')
        presentation.className = 'word-format-motion-layer'
        presentation.setAttribute('aria-hidden', 'true')
        presentation.inert = true
        Object.assign(presentation.style, {
          top: viewport.top + 'px',
          left: viewport.left + 'px',
          width: viewport.width + 'px',
          height: viewport.height + 'px',
        })
        for (const [pos, top] of boxes) {
          const element = paragraphAt(pos)
          if (
            !element?.isConnected ||
            element.querySelector('img, svg, canvas, video, [contenteditable="false"]')
          )
            continue
          const rect = element.getBoundingClientRect()
          const delta = top - rect.top
          if (Math.abs(delta) < 2 || Math.abs(delta) > 300) continue
          // Animate a paint-only copy outside the editor. The pagination engine
          // keeps measuring the untransformed native paragraph throughout.
          const copy = visualCopy(element, rect, viewport)
          presentation.append(copy)
          const paint = copy.animate(
            [
              { translate: '0 ' + delta + 'px', opacity: 0.86 },
              { translate: '0 0', opacity: 1 },
            ],
            { duration, easing: 'cubic-bezier(.2,.7,.2,1)', id: 'neuprose-word-format-position' },
          )
          const hide = element.animate([{ opacity: 0 }, { opacity: 0 }], { duration })
          running.add(paint)
          running.add(hide)
          void paint.finished
            .catch(() => undefined)
            .finally(() => {
              copy.remove()
              hide.cancel()
              running.delete(paint)
              running.delete(hide)
              if (!presentation.childElementCount) {
                presentation.remove()
                if (layer === presentation) layer = undefined
              }
            })
        }
        if (presentation.childElementCount) {
          document.body.append(presentation)
          layer = presentation
        }
      })
    }
    const reduceChanged = () => {
      if (reduce.matches) cancel()
    }
    const cancelOnScroll = () => {
      if (layer) cancel()
    }
    editor.on('beforeTransaction', before)
    editor.on('transaction', after)
    reduce.addEventListener('change', reduceChanged)
    window.addEventListener('resize', cancel)
    window.addEventListener('wheel', cancelOnScroll, { passive: true, capture: true })
    document.addEventListener('visibilitychange', cancel)
    return () => {
      editor.off('beforeTransaction', before)
      editor.off('transaction', after)
      reduce.removeEventListener('change', reduceChanged)
      window.removeEventListener('resize', cancel)
      window.removeEventListener('wheel', cancelOnScroll, true)
      document.removeEventListener('visibilitychange', cancel)
      cancelAnimationFrame(frame)
      cancel()
    }
  }, [editor])
}
