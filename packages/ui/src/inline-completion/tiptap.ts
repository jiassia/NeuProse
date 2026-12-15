import type { Editor } from '@tiptap/core'
import { Mark } from '@tiptap/pm/model'
import type { EditorState, Transaction } from '@tiptap/pm/state'
import { createInlineCompletionController, type InlineCompletionHandle, type InlineCompletionOptions,
  type InlineCompletionSnapshot } from './controller'
import { bindTypingSurface, contentBox, createGhostLayer, intersectRects, visibleClip } from './surface'

export interface TiptapInlineCompletionOptions extends InlineCompletionOptions {
  editor: Editor
  /** Use the history function from the same @tiptap/pm instance as the editor. */
  closeHistory: (transaction: Transaction) => Transaction
  getContext?: (editor: Editor) => string
  getTextBounds?: (editor: Editor, position: number, element: Element,
    caret: { left: number; top: number; bottom: number }) => DOMRect | null
  canSuggest?: (editor: Editor) => boolean
  prepareInsert?: (editor: Editor, text: string, snapshot: InlineCompletionSnapshot) => boolean
  onInsert?: (editor: Editor, text: string, snapshot: InlineCompletionSnapshot, beforeState: EditorState) => void
}

export function attachTiptapInlineCompletion(options: TiptapInlineCompletionOptions): InlineCompletionHandle {
  const { editor } = options
  const view = editor.view
  const doc = view.dom.ownerDocument
  const identities = new WeakMap<InlineCompletionSnapshot, EditorState['doc']>()
  let applying = false
  let destroyed = false
  let composing = false
  const capture = (): InlineCompletionSnapshot | null => {
    try {
      const state = editor.state, selection = state.selection
      if (destroyed || editor.isDestroyed || !editor.isEditable || !view.hasFocus() || view.composing || composing ||
          !selection.empty || !selection.$from.parent.isTextblock || options.canSuggest?.(editor) === false) return null
      const pos = selection.from, document = state.doc
      const prefix = document.textBetween(Math.max(0, pos - 4000), pos, '\n', '\n')
      const suffix = document.textBetween(pos, Math.min(document.content.size, pos + 2000), '\n', '\n')
      const snapshot: InlineCompletionSnapshot = {
        text: prefix + suffix, pos, prefix, suffix,
        context: options.getContext?.(editor) ?? '',
        documentKey: options.getDocumentKey?.() ?? '',
      }
      identities.set(snapshot, document)
      return snapshot
    } catch { return null }
  }
  const current = (snapshot: InlineCompletionSnapshot) => {
    try {
      const state = editor.state, selection = state.selection
      return !destroyed && !editor.isDestroyed && editor.isEditable && view.hasFocus() && !view.composing && !composing &&
        state.doc === identities.get(snapshot) && selection.empty && selection.from === snapshot.pos &&
        selection.$from.parent.isTextblock && options.canSuggest?.(editor) !== false &&
        (options.getDocumentKey?.() ?? '') === snapshot.documentKey &&
        (options.getContext?.(editor) ?? '') === snapshot.context
    } catch { return false }
  }
  let controller: ReturnType<typeof createInlineCompletionController>
  const layer = createGhostLayer(doc, snapshot => {
    if (!current(snapshot)) return null
    try {
      const coords = view.coordsAtPos(snapshot.pos)
      // 在 mark 边界处，仅当相邻文本节点的 marks 与实际插入 marks 一致时才偏向该侧，否则保持中性位置。
      const state = editor.state, $from = state.selection.$from
      const marks = state.storedMarks ?? $from.marks()
      const before = $from.nodeBefore, after = $from.nodeAfter
      const side = before?.isText && Mark.sameSet(before.marks, marks) ? -1
        : after?.isText && Mark.sameSet(after.marks, marks) ? 1 : undefined
      const at = (side === undefined ? view.domAtPos(snapshot.pos) : view.domAtPos(snapshot.pos, side)).node
      const element = at.nodeType === 1 ? at as Element : at.parentElement
      if (!element) return null
      let clip = visibleClip(element)
      if (!clip) return null
      if (options.getTextBounds) {
        const bounds = options.getTextBounds(editor, snapshot.pos, element, coords)
        if (!bounds) return null
        clip = intersectRects(clip, bounds)
      }
      const block = view.nodeDOM(editor.state.selection.$from.before())
      if (block instanceof HTMLElement) {
        const box = contentBox(block)
        clip = intersectRects(clip, new DOMRect(box.left, clip.top, box.width, clip.height))
      }
      // coordsAtPos may return a DOMRect with non-enumerable coordinates.
      return { left: coords.left, top: coords.top, bottom: coords.bottom, fontElement: element, clip }
    } catch { return null }
  }, () => controller.accept(), () => controller.candidate()?.acceptKey ?? 'Tab')
  controller = createInlineCompletionController(options, {
    capture, current,
    show: (text, snapshot) => layer.show(text, snapshot, surface.continuing),
    clear: () => layer.clear(),
    visible: () => layer.visible(),
    insert(text, snapshot) {
      const beforeState = editor.state
      if (!current(snapshot) || options.prepareInsert?.(editor, text, snapshot) === false ||
          editor.state !== beforeState || !current(snapshot)) return false
      applying = true
      try {
        view.dispatch(options.closeHistory(beforeState.tr.insertText(text, snapshot.pos, snapshot.pos)))
        options.onInsert?.(editor, text, snapshot, beforeState)
        view.dispatch(options.closeHistory(editor.state.tr).setMeta('addToHistory', false))
        return true
      } finally { applying = false }
    },
  })
  const surface = bindTypingSurface(view.dom, controller, () => view.composing || composing, () => applying)
  const transaction = ({ transaction: tr }: { transaction: Transaction }) => {
    if (applying) return
    if (tr.docChanged || tr.storedMarksSet) controller.interrupt()
    else if (tr.selectionSet) controller.check()
  }
  // Track composition explicitly because ProseMirror can finish its internal
  // composition just before the DOM compositionend event arrives.
  const start = () => { composing = true }
  const end = () => { composing = false }
  view.dom.addEventListener('compositionstart', start, true)
  view.dom.addEventListener('compositionend', end, true)
  editor.on('transaction', transaction)
  return {
    invalidate: controller.invalidate,
    destroy() {
      if (destroyed) return
      destroyed = true
      editor.off('transaction', transaction)
      view.dom.removeEventListener('compositionstart', start, true)
      view.dom.removeEventListener('compositionend', end, true)
      surface.destroy(); controller.destroy(); layer.destroy()
    },
  }
}
