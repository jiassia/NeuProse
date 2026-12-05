import type { InlineCompletionController, InlineCompletionSnapshot } from './controller'

type Anchor = { left: number; top: number; bottom: number; fontElement: Element; clip?: DOMRect }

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
  const clear = () => { current = null; node?.remove(); node = null }
  const position = () => {
    if (!current || !node) return
    const point = anchor(current.snapshot)
    if (!point || ![point.left, point.top, point.bottom].every(Number.isFinite) ||
      point.bottom <= 0 || point.top >= win.innerHeight || point.left < 0 || point.left >= win.innerWidth ||
      (point.clip && (point.top < point.clip.top || point.bottom > point.clip.bottom ||
      point.left < point.clip.left || point.left >= point.clip.right))) {
      node.style.display = 'none'
      return
    }
    const style = win.getComputedStyle(point.fontElement)
    node.style.display = 'block'
    node.style.left = `${point.left}px`
    const floating = current.text.includes('\n') || !!current.snapshot.suffix.split('\n', 1)[0]
    node.style.top = `${floating ? Math.min(point.bottom + 3, win.innerHeight - 30) : point.top}px`
    node.style.maxWidth = `${Math.max(0, Math.min(win.innerWidth, point.clip?.right ?? win.innerWidth) - point.left)}px`
    node.style.font = style.font
    node.style.letterSpacing = style.letterSpacing
    node.style.lineHeight = `${Math.max(1, point.bottom - point.top)}px`
    node.style.direction = style.direction
    node.style.color = floating ? 'var(--as-text-secondary)' : style.color
    node.style.opacity = floating ? '1' : '0.42'
    node.style.background = floating ? 'var(--as-surface)' : 'transparent'
    node.style.padding = floating ? '4px 6px' : '0'
    node.style.borderRadius = floating ? '6px' : '0'
    node.style.boxShadow = floating ? 'var(--as-shadow-popover)' : 'none'
  }
  const onPointerDown = (event: PointerEvent) => { event.preventDefault(); event.stopPropagation() }
  const onClick = (event: MouseEvent) => { event.preventDefault(); event.stopPropagation(); accept() }
  const show = (text: string, snapshot: InlineCompletionSnapshot) => {
    current = { text, snapshot }
    if (!node) {
      node = doc.createElement('span')
      node.className = 'neuprose-inline-completion-ghost'
      node.setAttribute('role', 'button')
      node.setAttribute('aria-label', doc.documentElement.lang.startsWith('zh') ? '接受建议' : 'Accept suggestion')
      Object.assign(node.style, { position: 'fixed', zIndex: '2147483000', whiteSpace: 'pre-wrap',
        overflowWrap: 'anywhere', overflowY: 'auto', maxHeight: '10em', width: 'max-content',
        opacity: '0.42', pointerEvents: 'auto', cursor: 'pointer', userSelect: 'none' })
      node.addEventListener('pointerdown', onPointerDown)
      node.addEventListener('click', onClick)
      doc.body.appendChild(node)
    }
    node.title = doc.documentElement.lang.startsWith('zh') ? `点击或按 ${shortcut()} 接受建议` : `Click or press ${shortcut()} to accept`
    node.textContent = text
    position()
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
  let pending: { candidate: ReturnType<InlineCompletionController['candidate']>; text: string | null } | null = null
  let timer: ReturnType<typeof setTimeout> | undefined
  let destroyed = false
  const cancelTimer = () => { if (timer !== undefined) clearTimeout(timer); timer = undefined }
  const queue = (old: typeof pending, delay = 0) => {
    cancelTimer()
    timer = setTimeout(() => {
      timer = undefined
      if (!destroyed && !composing && !isComposing() && !isApplying()) controller.typed(old?.candidate, old?.text)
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
    if (composing || isComposing() || event.isComposing || event.ctrlKey || event.metaKey || event.shiftKey) return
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
