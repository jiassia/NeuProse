import { acceptCompletion, closeCompletion, completionStatus, hasNextSnippetField, nextSnippetField, pickedCompletion, selectedCompletion, type Completion } from '@codemirror/autocomplete'
import { isolateHistory } from '@codemirror/commands'
import { EditorState, Facet, Prec, StateEffect, StateField, Transaction, type Extension } from '@codemirror/state'
import { Decoration, EditorView, keymap, WidgetType, type DecorationSet } from '@codemirror/view'

interface Preview { pos: number; inlineText: string; blockText?: string; suffix?: string }
export interface GhostSuggestion extends Preview { source: 'local' | 'ai'; insertText?: string; validate?: () => boolean }
export type LocalGhostResolver = (state: EditorState, completion: Completion) => Preview | null
const resolver = Facet.define<LocalGhostResolver, LocalGhostResolver | undefined>({ combine: values => values[0] })
type External = { pos: number; text: string; validate?: () => boolean } | null
export const setExternalGhost = StateEffect.define<External>()
export const dismissGhost = StateEffect.define<void>()
const visibility = StateEffect.define<{ composing?: boolean; blurred?: boolean }>()

class InlineGhost extends WidgetType {
  constructor(readonly text: string, readonly hint: boolean) { super() }
  eq(other: InlineGhost) { return this.text === other.text && this.hint === other.hint }
  toDOM(view: EditorView) {
    const doc = view.dom.ownerDocument
    const dom = doc.createElement('span')
    dom.className = 'cm-latex-ghost'
    dom.setAttribute('aria-hidden', 'true')
    const text = dom.appendChild(doc.createElement('span'))
    text.className = 'cm-latex-ghost-text'
    text.textContent = this.text
    if (this.hint) {
      const hint = dom.appendChild(doc.createElement('span'))
      hint.className = 'cm-latex-ghost-hint'
      hint.textContent = 'Tab'
    }
    return dom
  }
  ignoreEvent() { return true }
}
class BlockGhost extends WidgetType {
  constructor(readonly text: string, readonly suffix = '', readonly ai = false) { super() }
  eq(other: BlockGhost) { return this.text === other.text && this.suffix === other.suffix && this.ai === other.ai }
  toDOM(view: EditorView) {
    const dom = view.dom.ownerDocument.createElement('div')
    dom.className = 'cm-latex-ghost-block'
    dom.setAttribute('aria-hidden', 'true')
    const content = dom.appendChild(view.dom.ownerDocument.createElement('span'))
    content.textContent = this.text
    if (this.suffix) {
      const suffix = dom.appendChild(view.dom.ownerDocument.createElement('span'))
      suffix.className = 'cm-latex-ghost-suffix'
      suffix.textContent = this.suffix
    }
    if (this.ai) {
      const hint = dom.appendChild(view.dom.ownerDocument.createElement('span'))
      hint.className = 'cm-latex-ghost-block-hint'
      hint.textContent = view.dom.ownerDocument.documentElement.lang.startsWith('zh')
        ? 'Tab · 全部　Alt+] · 逐行　Esc · 忽略'
        : 'Tab · Accept all　Alt+] · Accept line　Esc · Dismiss'
    }
    return dom
  }
  ignoreEvent() { return true }
}
interface GhostState {
  external: External; composing: boolean; blurred: boolean; dismissed: boolean
  active: GhostSuggestion | null; decorations: DecorationSet
}
const ghostField = StateField.define<GhostState>({
  create: () => ({ external: null, composing: false, blurred: false, dismissed: false, active: null, decorations: Decoration.none }),
  update(prev, tr) {
    let { external, composing, blurred, dismissed } = prev
    const state = tr.state, cursor = state.selection.main
    if (tr.docChanged) {
      dismissed = false
      if (external) {
        const old = external
        let count = 0, prefix = ''
        tr.changes.iterChanges((from, to, _a, _b, insert) => {
          count++
          if (from === old.pos && to === from) prefix = insert.toString()
        })
        external = count === 1 && prefix && old.text.startsWith(prefix) && prefix.length < old.text.length
          ? { ...old, pos: old.pos + prefix.length, text: old.text.slice(prefix.length) } : null
      }
    } else if (tr.selection) {
      if (cursor.head !== external?.pos) external = null
      if (!completionStatus(state)) dismissed = false
    }
    for (const effect of tr.effects) {
      if (effect.is(setExternalGhost)) { external = effect.value; dismissed = false }
      if (effect.is(dismissGhost)) { external = null; dismissed = true }
      if (effect.is(visibility)) {
        composing = effect.value.composing ?? composing
        blurred = effect.value.blurred ?? blurred
        if (blurred || composing) external = null
      }
    }
    if (tr.annotation(pickedCompletion)) { external = null; dismissed = false }
    let active: GhostSuggestion | null = null
    if (!dismissed && !composing && !blurred && !state.readOnly && state.facet(EditorView.editable) && cursor.empty && state.selection.ranges.length === 1) {
      const picked = selectedCompletion(state)
      if (completionStatus(state)) {
        if (picked && completionStatus(state) === 'active') {
          const preview = state.facet(resolver)?.(state, picked)
          if (preview) active = { ...preview, source: 'local' }
        }
      } else if (external?.pos === cursor.head && external.text) {
        const [inlineText, ...rest] = external.text.split('\n')
        const suffix = rest.length ? state.sliceDoc(cursor.head, state.doc.lineAt(cursor.head).to) : ''
        active = { pos: cursor.head, inlineText, ...(rest.length ? { blockText: rest.join('\n'), suffix } : {}), source: 'ai', insertText: external.text, validate: external.validate }
      }
    }
    const ranges = []
    if (active?.inlineText) ranges.push(Decoration.widget({ widget: new InlineGhost(active.inlineText, state.doc.lineAt(active.pos).to === active.pos), side: 1 }).range(active.pos))
    if (active?.source === 'ai' && active.suffix) ranges.push(Decoration.replace({}).range(active.pos, state.doc.lineAt(active.pos).to))
    if (active?.blockText !== undefined && (active.blockText || active.source === 'ai')) ranges.push(Decoration.widget({ widget: new BlockGhost(active.blockText, active.suffix, active.source === 'ai'), side: 1, block: true }).range(state.doc.lineAt(active.pos).to))
    return { external, composing, blurred, dismissed, active, decorations: Decoration.set(ranges, true) }
  },
  // 直接提供块级装饰，编辑器可在计算视口前得知环境预览的高度。
  provide: field => EditorView.decorations.from(field, value => value.decorations),
})
export function getActiveGhost(state: EditorState) { return state.field(ghostField, false)?.active ?? null }
export function getExternalGhost(state: EditorState) { return state.field(ghostField, false)?.external ?? null }
export function isLatexComposing(view: EditorView) { return !!(view.composing || view.compositionStarted || view.state.field(ghostField, false)?.composing) }
export function acceptGhostOrCompletion(view: EditorView): boolean {
  if (isLatexComposing(view) || view.state.readOnly || !view.state.facet(EditorView.editable)) return false
  if (hasNextSnippetField(view.state)) return nextSnippetField(view)
  if (view.state.selection.ranges.length !== 1 || !view.state.selection.main.empty) return false
  if (completionStatus(view.state) === 'active' && selectedCompletion(view.state)) return acceptCompletion(view)
  if (completionStatus(view.state)) return false
  const ghost = getActiveGhost(view.state)
  if (ghost?.source !== 'ai' || !ghost.insertText) return false
  if (ghost.validate && !ghost.validate()) { view.dispatch({ effects: dismissGhost.of() }); return false }
  view.dispatch({ changes: { from: ghost.pos, insert: ghost.insertText }, selection: { anchor: ghost.pos + ghost.insertText.length },
    effects: setExternalGhost.of(null), annotations: [isolateHistory.of('full'), Transaction.userEvent.of('input.complete')], scrollIntoView: true })
  return true
}
/** 接受到下一个换行；剩余内容继续保持预览，并在下一次接受时再次校验依赖。 */
export function acceptGhostLine(view: EditorView): boolean {
  if (isLatexComposing(view) || view.state.readOnly || !view.state.facet(EditorView.editable) ||
      completionStatus(view.state) || hasNextSnippetField(view.state)) return false
  const ghost = getActiveGhost(view.state)
  if (ghost?.source !== 'ai' || !ghost.insertText) return false
  if (ghost.validate && !ghost.validate()) { view.dispatch({ effects: dismissGhost.of() }); return false }
  const newline = ghost.insertText.indexOf('\n')
  if (newline < 0) return acceptGhostOrCompletion(view)
  const accepted = ghost.insertText.slice(0, newline + 1)
  view.dispatch({ changes: { from: ghost.pos, insert: accepted }, selection: { anchor: ghost.pos + accepted.length },
    annotations: [isolateHistory.of('full'), Transaction.userEvent.of('input.complete.partial')], scrollIntoView: true })
  return true
}
export function dismissGhostOrCompletion(view: EditorView): boolean {
  if (isLatexComposing(view) || (!completionStatus(view.state) && !getActiveGhost(view.state))) return false
  closeCompletion(view)
  view.dispatch({ effects: dismissGhost.of() })
  return true
}
export function createLatexGhostExtension(local: LocalGhostResolver): Extension {
  return [resolver.of(local), ghostField,
    // 将撤销边界附在真实采纳事务上，键盘与鼠标共用，无需额外修改文档。
    EditorState.transactionExtender.of(tr => tr.annotation(pickedCompletion) ? { annotations: isolateHistory.of('full') } : null),
    EditorView.domEventHandlers({
      compositionstart(_e, view) { view.dispatch({ effects: visibility.of({ composing: true }) }) },
      compositionend(_e, view) { view.dispatch({ effects: visibility.of({ composing: false }) }) },
    }),
    // 让编辑器先同步原生选区，再随焦点事务更新装饰，避免把光标重置到文首。
    EditorView.focusChangeEffect.of((state, focusing) => state.field(ghostField).blurred === focusing ? visibility.of({ blurred: !focusing }) : null),
    Prec.high(keymap.of([{ key: 'Tab', run: acceptGhostOrCompletion }, { key: 'Alt-]', run: acceptGhostLine }, { key: 'Escape', run: dismissGhostOrCompletion }])),
  ]
}
