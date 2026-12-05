import { createInlineCompletionController, type InlineCompletionHandle, type InlineCompletionOptions,
  type InlineCompletionSnapshot } from './controller'
import { bindTypingSurface, createGhostLayer, visibleClip } from './surface'

export interface SourceInlineCompletionOptions extends InlineCompletionOptions {
  element: HTMLTextAreaElement
  getContext?: (text: string, pos: number) => string
  canSuggest?: (text: string, pos: number) => boolean
  prepareInsert?: (text: string, snapshot: InlineCompletionSnapshot) => boolean
  onInsert?: (text: string, snapshot: InlineCompletionSnapshot) => void
}

/** Position a temporary mirror outside the viewport to measure the textarea caret. */
function caretAnchor(element: HTMLTextAreaElement, snapshot: InlineCompletionSnapshot) {
  const doc = element.ownerDocument, win = doc.defaultView!
  const outerClip = visibleClip(element)
  if (!outerClip) return null
  const rect = element.getBoundingClientRect()
  const left = Math.max(rect.left, outerClip.left), top = Math.max(rect.top, outerClip.top)
  const right = Math.min(rect.right, outerClip.right), bottom = Math.min(rect.bottom, outerClip.bottom)
  const clip = new DOMRect(left, top, Math.max(0, right - left), Math.max(0, bottom - top))
  const style = win.getComputedStyle(element)
  const mirror = doc.createElement('div')
  const properties = [
    'boxSizing', 'width', 'borderLeftWidth', 'borderRightWidth', 'borderTopWidth', 'borderBottomWidth',
    'borderStyle', 'paddingLeft', 'paddingRight', 'paddingTop', 'paddingBottom', 'fontFamily', 'fontSize',
    'fontWeight', 'fontStyle', 'fontVariant', 'lineHeight', 'letterSpacing', 'textTransform', 'textIndent',
    'textAlign', 'tabSize', 'wordSpacing', 'direction',
  ] as const
  for (const property of properties) mirror.style[property] = style[property]
  Object.assign(mirror.style, { position: 'fixed', left: '-100000px', top: '0', visibility: 'hidden',
    overflow: 'hidden', whiteSpace: element.wrap === 'off' ? 'pre' : 'pre-wrap', overflowWrap: 'break-word' })
  mirror.textContent = snapshot.text.slice(0, snapshot.pos)
  const marker = doc.createElement('span')
  marker.textContent = '\u200b'
  mirror.appendChild(marker)
  doc.body.appendChild(mirror)
  const mirrorRect = mirror.getBoundingClientRect(), markerRect = marker.getBoundingClientRect()
  const point = { left: rect.left + markerRect.left - mirrorRect.left - element.scrollLeft,
    top: rect.top + markerRect.top - mirrorRect.top - element.scrollTop,
    bottom: rect.top + markerRect.bottom - mirrorRect.top - element.scrollTop, fontElement: element, clip }
  mirror.remove()
  return point
}

export function attachSourceInlineCompletion(options: SourceInlineCompletionOptions): InlineCompletionHandle {
  const element = options.element, doc = element.ownerDocument
  let applying = false
  let destroyed = false
  const capture = (): InlineCompletionSnapshot | null => {
    try {
      const text = element.value, pos = element.selectionStart
      if (destroyed || doc.activeElement !== element || element.disabled || element.readOnly ||
          pos !== element.selectionEnd || options.canSuggest?.(text, pos) === false) return null
      return { text, pos, prefix: text.slice(Math.max(0, pos - 4000), pos), suffix: text.slice(pos, pos + 2000),
        context: options.getContext?.(text, pos) ?? '', documentKey: options.getDocumentKey?.() ?? '' }
    } catch { return null }
  }
  const current = (snapshot: InlineCompletionSnapshot) => {
    const fresh = capture()
    return !!fresh && fresh.text === snapshot.text && fresh.pos === snapshot.pos &&
      fresh.context === snapshot.context && fresh.documentKey === snapshot.documentKey
  }
  let controller: ReturnType<typeof createInlineCompletionController>
  const layer = createGhostLayer(doc, snapshot => current(snapshot) ? caretAnchor(element, snapshot) : null,
    () => controller.accept(), () => controller.candidate()?.acceptKey ?? 'Tab')
  const closeTyping = () => {
    const pos = element.selectionStart
    // A real selection move ends Chromium's current typing command without
    // changing the value, focus, or the native undo and redo stacks.
    const adjacent = pos > 0 ? pos - 1 : Math.min(1, element.value.length)
    element.setSelectionRange(adjacent, adjacent)
    element.setSelectionRange(pos, pos)
  }
  controller = createInlineCompletionController(options, {
    capture, current,
    show: (text, snapshot) => layer.show(text, snapshot),
    clear: () => layer.clear(),
    visible: () => layer.visible(),
    insert(text, snapshot) {
      if (!current(snapshot) || options.prepareInsert?.(text, snapshot) === false || !current(snapshot)) return false
      applying = true
      try {
        // Chromium inserts through the native editing command, preserving the
        // textarea's input event, React's change tracking and native history.
        closeTyping()
        if (!doc.execCommand('insertText', false, text)) return false
        closeTyping()
        options.onInsert?.(text, snapshot)
        return true
      } finally { applying = false }
    },
  })
  const surface = bindTypingSurface(element, controller, () => false, () => applying)
  return {
    invalidate: controller.invalidate,
    destroy() {
      if (destroyed) return
      destroyed = true
      surface.destroy(); controller.destroy(); layer.destroy()
    },
  }
}
