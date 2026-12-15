import { createI18n, defineStrings, normalizeLang } from '@neuprose/i18n'
import type { InlineCompletionController, InlineCompletionSnapshot } from './controller'
import './ghost.css'

const ghostLabel = createI18n(defineStrings({
  zh: { accept: '接受建议', hint: '点击或按 {key} 接受建议' },
  'zh-TW': { accept: '接受建議', hint: '點選或按 {key} 接受建議' },
  en: { accept: 'Accept suggestion', hint: 'Click or press {key} to accept' },
}))

type Anchor = { left: number; top: number; bottom: number; fontElement: Element; clip?: DOMRect }

export function intersectRects(a: DOMRect, b: DOMRect): DOMRect {
  const left = Math.max(a.left, b.left), top = Math.max(a.top, b.top)
  return new DOMRect(left, top, Math.max(0, Math.min(a.right, b.right) - left),
    Math.max(0, Math.min(a.bottom, b.bottom) - top))
}

/** Content area in viewport pixels, excluding padding, borders and scrollbars. */
export function contentBox(element: HTMLElement): DOMRect {
  const rect = element.getBoundingClientRect(), style = element.ownerDocument.defaultView!.getComputedStyle(element)
  const sx = element.offsetWidth ? rect.width / element.offsetWidth : 1
  const sy = element.offsetHeight ? rect.height / element.offsetHeight : 1
  const pl = parseFloat(style.paddingLeft), pr = parseFloat(style.paddingRight)
  const pt = parseFloat(style.paddingTop), pb = parseFloat(style.paddingBottom)
  return new DOMRect(rect.left + (element.clientLeft + pl) * sx, rect.top + (element.clientTop + pt) * sy,
    Math.max(0, (element.clientWidth - pl - pr) * sx), Math.max(0, (element.clientHeight - pt - pb) * sy))
}

export function visibleClip(element: Element): DOMRect | null {
  const win = element.ownerDocument.defaultView!
  if (!element.isConnected || element.getClientRects().length === 0) return null
  let left = 0, top = 0, right = win.innerWidth, bottom = win.innerHeight
  for (let parent = element.parentElement; parent; parent = parent.parentElement) {
    const style = win.getComputedStyle(parent)
    if (style.display === 'none' || style.visibility === 'hidden') return null
    const rect = parent.getBoundingClientRect()
    if (/(auto|scroll|hidden|clip)/.test(style.overflowX)) { left = Math.max(left, rect.left); right = Math.min(right, rect.right) }
    if (/(auto|scroll|hidden|clip)/.test(style.overflowY)) { top = Math.max(top, rect.top); bottom = Math.min(bottom, rect.bottom) }
  }
  return new DOMRect(left, top, Math.max(0, right - left), Math.max(0, bottom - top))
}

/** The overlay is outside the editor DOM and does not participate in layout. */
export function createGhostLayer(doc: Document, anchor: (snapshot: InlineCompletionSnapshot) => Anchor | null,
  accept: () => boolean, shortcut: () => string) {
  let node: HTMLSpanElement | null = null
  let current: { text: string; snapshot: InlineCompletionSnapshot } | null = null
  const win = doc.defaultView!
  const measure = doc.createElement('canvas').getContext('2d')!
  const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' })
  let observed: Element | null = null, frame = 0
  const resized = new win.ResizeObserver(() => schedule())
  const changed = new win.MutationObserver(() => schedule())
  function schedule() {
    if (current && !frame) frame = win.requestAnimationFrame(() => { frame = 0; position() })
  }
  const clear = () => {
    current = null; node?.remove(); node = null
    resized.disconnect(); changed.disconnect(); observed = null
    win.cancelAnimationFrame(frame); frame = 0
  }
  const position = () => {
    if (!current || !node) return
    const point = anchor(current.snapshot)
    const viewport = new DOMRect(0, 0, win.innerWidth, win.innerHeight)
    const clip = point?.clip ? intersectRects(viewport, point.clip) : viewport
    if (!point || ![point.left, point.top, point.bottom].every(Number.isFinite) || clip.width < 1 || clip.height < 1 ||
      point.top < clip.top - 1 || point.bottom > clip.bottom + 1 || point.left < clip.left - 1 || point.left > clip.right + 1) {
      node.style.display = 'none'
      return
    }
    const style = win.getComputedStyle(point.fontElement)
    if (observed !== point.fontElement) {
      resized.disconnect(); changed.disconnect(); observed = point.fontElement
      for (let el: Element | null = observed; el; el = el.parentElement) {
        resized.observe(el)
        changed.observe(el, { attributes: true, attributeFilter: ['style', 'class'] })
      }
    }
    const x = Math.max(clip.left, Math.min(point.left, clip.right))
    const line = Math.max(1, point.bottom - point.top)
    const rtl = style.direction === 'rtl'
    const indent = rtl ? clip.right - x : x - clip.left
    const below = Math.max(0, clip.bottom - point.bottom - 3), above = Math.max(0, point.top - clip.top - 3)
    const zoom = (point.fontElement as Element & { currentCSSZoom?: number }).currentCSSZoom || 1
    node.style.display = 'block'
    // Computed font shorthand can be empty (for example when ProseMirror disables ligatures).
    for (const property of ['fontFamily', 'fontWeight', 'fontStyle', 'fontStretch', 'fontVariant',
      'fontFeatureSettings', 'fontVariationSettings', 'fontKerning'] as const) node.style[property] = style[property]
    node.style.fontSize = `${parseFloat(style.fontSize) * zoom}px`
    node.style.letterSpacing = style.letterSpacing === 'normal' ? 'normal' : `${parseFloat(style.letterSpacing) * zoom}px`
    node.style.direction = style.direction
    // Start inline at the caret and let subsequent lines use the whole column.
    // At the last line, move a wrapped preview above the caret instead of into the page footer.
    measure.font = `${style.fontStyle} ${style.fontWeight} ${node.style.fontSize} ${style.fontFamily}`
    measure.letterSpacing = node.style.letterSpacing === 'normal' ? '0px' : node.style.letterSpacing
    const metrics = measure.measureText(current.text)
    const textWidth = Math.ceil(metrics.width)
    const wraps = textWidth > clip.width - indent
    const firstGlyph = graphemes.segment(current.text)[Symbol.iterator]().next().value?.segment ?? ''
    const nextLine = wraps && Math.ceil(measure.measureText(firstGlyph).width) + 1 > clip.width - indent
    const lineAdvance = Math.max(line, (parseFloat(style.lineHeight) || 0) * zoom,
      Math.ceil(metrics.fontBoundingBoxAscent + metrics.fontBoundingBoxDescent))
    node.style.lineHeight = `${lineAdvance}px`
    const leadingWord = current.text.match(/^[^\s\p{Ideographic}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]*/u)?.[0] ?? ''
    const wordOverflows = !!leadingWord && Math.ceil(measure.measureText(leadingWord).width) + 1 > clip.width - indent
    const floating = current.text.includes('\n') || !!current.snapshot.suffix.split('\n', 1)[0] ||
      (wraps && (rtl || wordOverflows || (below < lineAdvance && above >= line)))
    const root = floating ? point.fontElement?.closest<HTMLElement>('[contenteditable]:not([contenteditable="false"])') : null
    const editableClip = root ? visibleClip(root) : null
    const safe = root?.parentElement && editableClip ? intersectRects(contentBox(root.parentElement), editableClip) : null
    const rootRect = root?.getBoundingClientRect()
    const rightGap = safe && rootRect ? safe.right - Math.max(rootRect.right, safe.left) - 8 : 0
    const leftGap = safe && rootRect ? Math.min(rootRect.left, safe.right) - safe.left - 8 : 0
    const side = !safe || point.bottom <= safe.top || point.top >= safe.bottom ? 0
      : (rtl ? [-1, 1] : [1, -1]).find(s => (s > 0 ? rightGap : leftGap) >= 120) ?? 0
    const aboveCaret = !side && floating && below < Math.min(3 * line, above)
    const popupWidth = side ? (side > 0 ? rightGap : leftGap)
      : Math.min(clip.width, Math.max(14 * line, rtl ? x - clip.left : clip.right - x))
    const left = side > 0 ? safe!.right - rightGap : side < 0 ? safe!.left
      : floating ? Math.max(clip.left, Math.min(rtl ? x - popupWidth : x, clip.right - popupWidth))
      : wraps ? clip.left : rtl ? Math.max(clip.left, x - textWidth) : x
    // The caret bounds describe the font, not the full CSS line box.
    const inlineTop = point.top + (line - lineAdvance) / 2 + (nextLine ? lineAdvance : 0)
    const top = side ? Math.max(safe!.top, Math.min(point.top, safe!.bottom - (lineAdvance + 8)))
      : floating ? Math.max(clip.top, point.bottom + 3) : inlineTop
    node.style.clipPath = !floating && top < clip.top ? `inset(${clip.top - top}px 0 0)` : 'none'
    const room = side ? Math.max(0, safe!.bottom - top) : floating ? (aboveCaret ? above : below) : Math.max(0, clip.bottom - top)
    if (room < 1) { node.style.display = 'none'; return }
    node.style.left = `${left}px`
    node.style.top = aboveCaret ? 'auto' : `${top}px`
    node.style.bottom = aboveCaret ? `${win.innerHeight - point.top + 3}px` : 'auto'
    node.style.width = !floating && wraps ? `${clip.width}px` : 'max-content'
    node.style.maxWidth = `${floating ? popupWidth : clip.right - left}px`
    node.style.maxHeight = `${Math.min(10 * lineAdvance, room)}px`
    node.style.textIndent = !floating && wraps && !nextLine ? `${indent}px` : '0'
    node.style.color = floating ? 'var(--as-text-secondary)' : style.color
    node.classList.toggle('is-floating', floating)
    node.style.background = floating ? 'var(--as-surface)' : 'transparent'
    node.style.padding = floating && room >= line + 8 && popupWidth >= 14 ? '4px 6px' : '0'
    node.style.borderRadius = floating ? '6px' : '0'
    node.style.boxShadow = floating ? 'var(--as-shadow-popover)' : 'none'
  }
  const onPointerDown = (event: PointerEvent) => { event.preventDefault(); event.stopPropagation() }
  const onClick = (event: MouseEvent) => { event.preventDefault(); event.stopPropagation(); accept() }
  const show = (text: string, snapshot: InlineCompletionSnapshot, continuing: boolean) => {
    current = { text, snapshot }
    if (!node) {
      node = doc.createElement('span')
      node.className = 'neuprose-inline-completion-ghost'
      node.setAttribute('role', 'button')
      Object.assign(node.style, { position: 'fixed', zIndex: '2147483000', whiteSpace: 'pre-wrap',
        boxSizing: 'border-box', textAlign: 'start', overflowWrap: 'anywhere', overflowX: 'hidden', overflowY: 'auto',
        pointerEvents: 'none', cursor: 'pointer', userSelect: 'none' })
      const textNode = doc.createElement('span')
      textNode.style.pointerEvents = 'auto'
      node.append(textNode)
      node.addEventListener('pointerdown', onPointerDown)
      node.addEventListener('click', onClick)
      doc.body.appendChild(node)
    }
    const lang = normalizeLang(doc.documentElement.lang), key = shortcut()
    node.setAttribute('aria-label', ghostLabel(lang, 'accept'))
    node.setAttribute('aria-keyshortcuts', key)
    node.title = ghostLabel(lang, 'hint', { key })
    const content = node.firstElementChild!
    content.textContent = text
    position()
    // Animate the preview once, never its anchor, scroll updates or a typed-through tail.
    if (!continuing && node.style.display !== 'none' && win.matchMedia?.('(prefers-reduced-motion: no-preference)').matches) {
      content.animate?.([{ opacity: 0.65 }, { opacity: 1 }], { duration: 140, easing: 'ease-out' })
    }
  }
  win.addEventListener('scroll', position, true)
  win.addEventListener('resize', position)
  return { show, clear, visible: () => !!node && node.style.display !== 'none' && node.getClientRects().length > 0,
    destroy() { clear(); win.removeEventListener('scroll', position, true); win.removeEventListener('resize', position) } }
}

/** Native input events prevent programmatic transactions, paste, undo and redo from initiating requests. */
export function bindTypingSurface(element: HTMLElement, controller: InlineCompletionController,
  isComposing: () => boolean, isApplying: () => boolean) {
  const doc = element.ownerDocument
  let composing = false
  let nativeCompositionInput = false
  let continuing = false
  let pending: { candidate: ReturnType<InlineCompletionController['candidate']>; text: string | null } | null = null
  let timer: ReturnType<typeof setTimeout> | undefined
  let destroyed = false
  const cancelTimer = () => { if (timer !== undefined) clearTimeout(timer); timer = undefined }
  const queue = (old: typeof pending, delay = 0) => {
    cancelTimer()
    const scope = controller.scopeVersion
    timer = setTimeout(() => {
      timer = undefined
      if (destroyed || scope !== controller.scopeVersion || composing || isComposing() || isApplying()) return
      // Only a matching remainder is shown synchronously by typed(). New requests are async.
      continuing = !!old?.candidate
      // The IME settling interval is part of the idle delay.
      try { controller.typed(old?.candidate, old?.text, delay) } finally { continuing = false }
    }, delay)
  }
  const beforeInput = (event: Event) => {
    const input = event as InputEvent
    if (!event.isTrusted || isApplying()) return
    // Chromium can dispatch the final composition input after compositionend.
    // Let the composition handler schedule the request against the committed text.
    if (input.inputType === 'insertCompositionText' || input.inputType === 'insertFromComposition') return
    cancelTimer()
    if (!composing && !isComposing() && input.inputType === 'insertText') {
      pending = { candidate: controller.candidate(), text: input.data }
    } else pending = null
    controller.interrupt()
  }
  const input = (event: Event) => {
    const e = event as InputEvent
    if (!event.isTrusted || isApplying()) return
    if (e.inputType === 'insertCompositionText' || e.inputType === 'insertFromComposition') {
      if (composing) nativeCompositionInput = true
      return
    }
    if (composing || isComposing() || e.isComposing) return
    if (e.inputType === 'insertText' || e.inputType === 'insertParagraph' || e.inputType === 'insertLineBreak') {
      const prior = pending
      pending = null
      queue(prior ?? { candidate: null, text: e.data })
    } else { pending = null; cancelTimer(); controller.interrupt() }
  }
  const start = () => {
    composing = true; nativeCompositionInput = false; pending = null; cancelTimer(); controller.interrupt()
  }
  const end = (event: Event) => {
    const committed = (event.isTrusted || nativeCompositionInput) && (event as CompositionEvent).data
    composing = false
    nativeCompositionInput = false
    pending = null
    if (committed) queue(null, 40)
  }
  const blur = () => { composing = false; nativeCompositionInput = false; pending = null; cancelTimer(); controller.interrupt() }
  const selection = () => controller.check()
  const keydown = (event: KeyboardEvent) => {
    if (composing || isComposing() || event.isComposing || event.keyCode === 229 || event.ctrlKey || event.metaKey || event.shiftKey) return
    if (!event.altKey && (event.key === 'Escape' || event.key === 'Tab')) {
      cancelTimer()
      pending = null
      if (!controller.candidate()) { controller.interrupt(); return }
    }
    const candidate = controller.candidate()
    const acceptKey = candidate?.acceptKey ?? 'Tab'
    const accept = (acceptKey === 'Tab' && event.key === 'Tab' && !event.altKey) ||
      (acceptKey === 'Alt+Enter' && event.key === 'Enter' && event.altKey)
    const handled = accept ? controller.accept() : event.key === 'Escape' && !event.altKey ? controller.dismiss() : false
    if (handled) { event.preventDefault(); event.stopImmediatePropagation() }
  }
  element.addEventListener('beforeinput', beforeInput, true)
  element.addEventListener('input', input, true)
  element.addEventListener('compositionstart', start, true)
  element.addEventListener('compositionend', end, true)
  element.addEventListener('blur', blur, true)
  element.addEventListener('keydown', keydown, true)
  doc.addEventListener('selectionchange', selection)
  return {
    get composing() { return composing },
    get continuing() { return continuing },
    destroy() {
      destroyed = true; cancelTimer()
      element.removeEventListener('beforeinput', beforeInput, true)
      element.removeEventListener('input', input, true)
      element.removeEventListener('compositionstart', start, true)
      element.removeEventListener('compositionend', end, true)
      element.removeEventListener('blur', blur, true)
      element.removeEventListener('keydown', keydown, true)
      doc.removeEventListener('selectionchange', selection)
    },
  }
}
