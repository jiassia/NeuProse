import { getActiveGhost, isLatexComposing } from './language/ghost-completion'
import { createLatexAiCompletion, invalidateLatexCompletion, requestLongLatexCompletion, type LatexAiAdapter } from './language/ai-completion'
import { planDocumentScaffold } from './language/document-scaffold'
import { forwardRef, useImperativeHandle, useLayoutEffect, useRef } from 'react'
import {
  Compartment,
  EditorSelection,
  EditorState,
  Facet,
  Prec,
  StateEffect,
  StateField,
  Transaction,
  type Text,
} from '@codemirror/state'
import {
  history,
  historyKeymap,
  defaultKeymap,
  indentWithTab,
  isolateHistory,
  undo,
  redo,
  toggleComment,
} from '@codemirror/commands'
import { bracketMatching, indentOnInput } from '@codemirror/language'
import { closeBrackets, closeBracketsKeymap, closeCompletion, completionStatus } from '@codemirror/autocomplete'
import {
  Decoration,
  drawSelection,
  dropCursor,
  EditorView,
  highlightActiveLine,
  highlightActiveLineGutter,
  highlightSpecialChars,
  keymap,
  lineNumbers,
  ViewPlugin,
  type ViewUpdate,
} from '@codemirror/view'
import {
  createLatexLanguageExtensions,
  dismissGhost,
  formatLatex,
  type LatexFormatAction,
  type LatexFormatFailure,
  latexMathHover,
  setLatexDiagnostics,
  type LatexCompletionData,
  type LatexEditorDiagnostic,
} from './language'

const theme = EditorView.theme({
  '&': { '--latex-source-font-family': "'SF Mono', Consolas, 'Liberation Mono', monospace", height: '100%', backgroundColor: 'var(--surface)', color: 'var(--text)' },
  '.cm-scroller': {
    fontFamily: 'var(--latex-source-font-family)',
    fontSize: 'var(--latex-source-font-size, 14px)',
    lineHeight: '1.6',
    overflow: 'auto',
  },
  '.cm-content': { padding: '16px 20px 64px 8px', caretColor: 'var(--text)' },
  '.cm-cursor, .cm-dropCursor': { borderLeftColor: 'var(--text)' },
  '&.cm-focused > .cm-scroller > .cm-selectionLayer .cm-selectionBackground, .cm-selectionBackground':
    { backgroundColor: 'var(--accent-soft)' },
  '.cm-activeLine': { backgroundColor: 'var(--hover)' },
  '.cm-gutters': {
    backgroundColor: 'var(--surface)',
    color: 'var(--text-muted)',
    borderRight: '1px solid var(--border)',
  },
  '.cm-activeLineGutter': { backgroundColor: 'var(--hover)' },
  '.cm-tooltip': {
    backgroundColor: 'var(--surface)',
    color: 'var(--text)',
    borderColor: 'var(--border-strong)',
  },
})

interface SourceDisplayOptions {
  mathHover?: boolean
  lineWrapping?: boolean
  fontSize?: number
}
export interface SourceStateOptions extends SourceDisplayOptions {
  onComposition?: (composing: boolean) => void
  getCompletionData?: () => LatexCompletionData
  aiCompletion?: LatexAiAdapter
}
const formatKeys = new Compartment()
const highlightLine = StateEffect.define<number | null>()
const syncLine = StateField.define({
  create: () => Decoration.none,
  update(value, tr) {
    if (tr.docChanged) value = Decoration.none
    for (const effect of tr.effects) if (effect.is(highlightLine)) {
      value = effect.value === null ? Decoration.none : Decoration.set([Decoration.line({ class: 'latex-source-sync-line' }).range(effect.value)])
    }
    return value
  },
  provide: (field) => EditorView.decorations.from(field),
})
// Keep feedback in the mounted view, never in cached file states or undo history.
const clearAgentCue = StateEffect.define<void>()
const agentCue = ViewPlugin.fromClass(class {
  decorations = Decoration.none
  private timer?: ReturnType<typeof setTimeout>

  update(update: ViewUpdate) {
    if (!update.docChanged && !update.transactions.some(tr => tr.effects.some(e => e.is(clearAgentCue)))) return
    clearTimeout(this.timer)
    this.decorations = Decoration.none
    if (!update.docChanged || isLatexComposing(update.view)) return
    const agent = update.transactions.some(tr => tr.isUserEvent('input.agent'))
    const accepted = update.transactions.some(tr =>
      tr.isUserEvent('input.complete') && getActiveGhost(tr.startState)?.source === 'ai')
    if (!agent && !accepted) return

    const lines = new Set<number>()
    update.changes.iterChangedRanges((_a, _b, from, to) => {
      if (lines.size >= 24) return
      if (accepted && to > from) {
        this.decorations = this.decorations.update({
          add: [Decoration.mark({ class: 'latex-ai-accepted' }).range(from, to)],
        })
      } else {
        lines.add(update.state.doc.lineAt(from).from)
      }
    })
    if (lines.size) {
      const edge = Decoration.line({ class: 'latex-agent-edit' })
      this.decorations = this.decorations.update({ add: Array.from(lines, pos => edge.range(pos)), sort: true })
    }
    this.timer = setTimeout(() => update.view.dispatch({ effects: clearAgentCue.of() }), 950)
  }

  destroy() { clearTimeout(this.timer) }
}, { decorations: plugin => plugin.decorations })

const mathDisplay = new Compartment()
const wrapDisplay = new Compartment()
const fontDisplay = new Compartment()
const initialDisplay = Facet.define<Required<SourceDisplayOptions>, Required<SourceDisplayOptions>>(
  {
    combine: (values) => values[0] ?? { mathHover: true, lineWrapping: true, fontSize: 14 },
  },
)
const bufferIdentity = Facet.define<object, object | undefined>({ combine: (values) => values[0] })
const disabled = [] as const
const editorKeys = [...closeBracketsKeymap, ...defaultKeymap, ...historyKeymap, indentWithTab]
const fontStyles = Array.from({ length: 39 }, (_, index) =>
  EditorView.theme({ '&': { '--latex-source-font-size': `${index + 10}px` } }),
)
const fontStyle = (size: number) =>
  fontStyles[Number.isFinite(size) ? Math.max(10, Math.min(48, Math.round(size))) - 10 : 4]

export type SourceEditEvent = 'typing' | 'undo' | 'other'

export function sameSourceBuffer(a: EditorState, b: EditorState): boolean {
  return a.facet(bufferIdentity) === b.facet(bufferIdentity)
}

export function scaffoldInteractionActive(view: EditorView): boolean {
  return isLatexComposing(view) || !!completionStatus(view.state) || !!getActiveGhost(view.state)
}

export function scaffoldTransaction(state: EditorState, trigger: 'idle' | 'compile', cursorOffset?: number): Transaction | null {
  if (state.readOnly || !state.facet(EditorView.editable)) return null
  const plan = planDocumentScaffold(state.doc, { trigger, cursorOffset })
  if (!plan) return null
  const ranges = state.selection.ranges.map(({ anchor, head }) => {
    const mapped = plan.mapSelection(anchor, head)
    return EditorSelection.range(mapped.anchor, mapped.head)
  })
  return state.update({ changes: plan.changes, selection: EditorSelection.create(ranges, state.selection.mainIndex),
    annotations: [isolateHistory.of('full'), Transaction.userEvent.of('input.scaffold')] })
}

export function createSourceState(
  text: string,
  onChange: (state: EditorState, docChanged: boolean, event: SourceEditEvent) => void,
  readOnly = false,
  options: SourceStateOptions = {},
): EditorState {
  const display = {
    mathHover: options.mathHover ?? true,
    lineWrapping: options.lineWrapping ?? true,
    fontSize: options.fontSize ?? 14,
  }
  return EditorState.create({
    doc: text,
    extensions: [
      lineNumbers(),
      highlightActiveLineGutter(),
      highlightSpecialChars(),
      history(),
      drawSelection(),
      dropCursor(),
      indentOnInput(),
      bracketMatching(),
      closeBrackets(),
      highlightActiveLine(),
      keymap.of(editorKeys),
      formatKeys.of(disabled),
      syncLine,
      agentCue,
      createLatexLanguageExtensions({
        getCompletionData: options.getCompletionData,
        mathHover: false,
      }),
      options.aiCompletion ? createLatexAiCompletion(options.aiCompletion) : disabled,
      theme,
      initialDisplay.of(display),
      bufferIdentity.of({}),
      wrapDisplay.of(display.lineWrapping ? EditorView.lineWrapping : disabled),
      mathDisplay.of(display.mathHover ? latexMathHover : disabled),
      fontDisplay.of(fontStyle(display.fontSize)),
      EditorState.readOnly.of(readOnly),
      EditorView.editable.of(!readOnly),
      EditorView.contentAttributes.of({ spellcheck: 'false', 'aria-label': 'LaTeX source' }),
      EditorView.domEventObservers({
        compositionstart() { options.onComposition?.(true) },
        compositionend() { options.onComposition?.(false) },
      }),
      EditorView.updateListener.of((update) => {
        if (!update.docChanged && !update.selectionSet) return
        const changed = update.transactions.filter(tr => tr.docChanged)
        const event = changed.length && changed.every(tr => tr.isUserEvent('input.type') || tr.isUserEvent('input.paste'))
          ? 'typing' : changed.some(tr => tr.isUserEvent('undo')) ? 'undo' : 'other'
        onChange(update.state, update.docChanged, event)
      }),
    ],
  })
}

export interface SourceCursorPosition {
  line: number
  column: number
  offset: number
}
export interface SourceEditorHandle {
  goTo(offset: number, endOffset?: number): void
  flashLine(offset: number): void
  applyFormat(action: LatexFormatAction): boolean
  getSelectionCoords(): { left: number; top: number; bottom: number } | null
  focus(): void
  undo(): void
  redo(): void
  clearSelection(): void
  replaceIfCurrent(state: EditorState, from: number, to: number, text: string): boolean
  applyAtomicChanges(state: EditorState, changes: readonly { from: number; to: number; insert: string }[], selection?: { anchor: number; head: number }): boolean
  toggleComment(): boolean
  insertText(text: string): boolean
  wrapSelection(prefix: string, suffix: string): boolean
  getView(): EditorView | null
  getCursorPosition(): SourceCursorPosition | null
  setDiagnostics(
    version: EditorState | Text,
    diagnostics: readonly LatexEditorDiagnostic[],
  ): boolean
}
interface Props extends SourceDisplayOptions {
  fileId: string
  state: EditorState
  generation: number
  documentRoot?: boolean
  formatEnabled?: boolean
  onFormatFailure?: (reason: LatexFormatFailure) => void
  onAutoSync?: () => void
  onSync?: () => boolean
  onFormatBar?: () => boolean
  completionAvailable?: boolean
  completionPaused?: boolean
  completionScopeKey?: string
  completionLanguage?: string
  onToggleCompletion?: () => void
}

function canEdit(view: EditorView | null): view is EditorView {
  return !!view && !view.state.readOnly && view.state.facet(EditorView.editable)
}

export const SourceEditor = forwardRef<SourceEditorHandle, Props>(function SourceEditor(
  { fileId, state, generation, lineWrapping, mathHover, fontSize, completionAvailable, completionPaused,
    completionScopeKey, completionLanguage, onToggleCompletion, ...formatOptions },
  ref,
) {
  const hostRef = useRef<HTMLDivElement>(null)
  const viewRef = useRef<EditorView | null>(null)
  const stateRef = useRef(state)
  const active = useRef<{ fileId: string; generation: number } | null>(null)
  const cache = useRef(new Map<string, { generation: number; state: EditorState }>())
  const identity = state.facet(bufferIdentity)
  stateRef.current = state
  const options = useRef(formatOptions)
  options.current = formatOptions
  const flashTimer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  const applyFormat = (action: LatexFormatAction): boolean => {
    const view = viewRef.current
    if (!canEdit(view) || !options.current.formatEnabled || view.composing || view.compositionStarted || view.state.selection.ranges.length !== 1) return false
    const { anchor, head } = view.state.selection.main
    const result = formatLatex(view.state.doc, anchor, head, action, options.current.documentRoot)
    if ('reason' in result) { options.current.onFormatFailure?.(result.reason); return true }
    view.dispatch({ changes: result.changes, selection: EditorSelection.range(result.anchor, result.head),
      annotations: [isolateHistory.of('full'), Transaction.userEvent.of('input.format')], scrollIntoView: true })
    view.focus()
    return true
  }
  const bindings = useRef([EditorView.domEventHandlers({
    mousedown(event, view) {
      if (event.button !== 0 || !(event.ctrlKey || event.metaKey) || isLatexComposing(view)) return false
      const pos = view.posAtCoords({ x: event.clientX, y: event.clientY })
      if (pos === null) return false
      event.preventDefault()
      view.dispatch({ selection: EditorSelection.cursor(pos) }); view.focus()
      return options.current.onSync?.() ?? false
    },
    mouseup(event, view) {
      if (event.button === 0 && !event.ctrlKey && !event.metaKey && !isLatexComposing(view)) options.current.onAutoSync?.()
      return false
    },
  }), EditorView.updateListener.of(update => {
    // 仅响应人工选区事务；诊断、反向同步和查找跳转不触发正向同步。
    if (update.selectionSet && !update.docChanged && update.view.hasFocus && !isLatexComposing(update.view) &&
        update.transactions.some(tr => tr.isUserEvent('select') && !tr.isUserEvent('select.pointer'))) options.current.onAutoSync?.()
  }), Prec.high(keymap.of([
    { key: 'Mod-b', run: () => applyFormat('bold') },
    { key: 'Mod-i', run: () => applyFormat('italic') },
    { key: 'Mod-u', run: () => applyFormat('underline') },
    { key: 'Mod-Shift-m', run: () => applyFormat('inlineMath') },
    { key: 'Mod-Alt-j', run: () => options.current.onSync?.() ?? false },
    { key: 'Mod-Shift-f', run: () => options.current.onFormatBar?.() ?? false },
  ]))])
  useLayoutEffect(() => {
    if (!hostRef.current) return
    const view = new EditorView({ parent: hostRef.current, state: stateRef.current })
    let selecting = false
    const start = (event: MouseEvent) => { selecting = event.button === 0 && !event.ctrlKey && !event.metaKey }
    const release = (event: MouseEvent) => {
      // 跨越源码区边缘拖动，最终松开不会冒泡到编辑器。
      if (selecting && event.button === 0 && !view.dom.contains(event.target as Node) && view.hasFocus && !isLatexComposing(view)) options.current.onAutoSync?.()
      selecting = false
    }
    view.contentDOM.addEventListener('mousedown', start)
    window.addEventListener('mouseup', release)
    viewRef.current = view
    return () => {
      clearTimeout(flashTimer.current)
      view.contentDOM.removeEventListener('mousedown', start); window.removeEventListener('mouseup', release)
      view.destroy()
      active.current = null
      viewRef.current = null
    }
  }, [])
  useLayoutEffect(() => {
    const view = viewRef.current
    if (!view) return
    const old = active.current
    if (old && (old.fileId !== fileId || old.generation !== generation)) {
      clearTimeout(flashTimer.current)
      if (view.state.field(syncLine).size) view.dispatch({ effects: highlightLine.of(null) })
      closeCompletion(view)
      view.dispatch({ effects: dismissGhost.of() })
      cache.current.set(old.fileId, { generation: old.generation, state: view.state })
      // 上限与项目索引一致；应用本身仍持有每个已打开文件的文档和历史。
      if (cache.current.size > 256) cache.current.delete(cache.current.keys().next().value!)
    }
    const incoming = stateRef.current
    const saved = cache.current.get(fileId)
    const next =
      saved?.generation === generation &&
      saved.state.doc === incoming.doc &&
      saved.state.facet(bufferIdentity) === incoming.facet(bufferIdentity)
        ? saved.state
        : incoming
    if (view.state !== next) view.setState(next)
    active.current = { fileId, generation }
    cache.current.delete(fileId)
  }, [fileId, generation, identity])
  useLayoutEffect(() => {
    const view = viewRef.current
    if (!view) return
    const initial = view.state.facet(initialDisplay)
    const wrap = (lineWrapping ?? initial.lineWrapping) ? EditorView.lineWrapping : disabled
    const math = (mathHover ?? initial.mathHover) ? latexMathHover : disabled
    const font = fontStyle(fontSize ?? initial.fontSize)
    const effects = []
    if (formatKeys.get(view.state) !== bindings.current) effects.push(formatKeys.reconfigure(bindings.current))
    if (wrapDisplay.get(view.state) !== wrap) effects.push(wrapDisplay.reconfigure(wrap))
    if (mathDisplay.get(view.state) !== math) effects.push(mathDisplay.reconfigure(math))
    if (fontDisplay.get(view.state) !== font) effects.push(fontDisplay.reconfigure(font))
    if (effects.length) view.dispatch({ effects })
  }, [fileId, generation, identity, lineWrapping, mathHover, fontSize])
  useLayoutEffect(() => {
    const view = viewRef.current
    if (!view) return
    const effects = [invalidateLatexCompletion.of()]
    if (getActiveGhost(view.state)?.source === 'ai') effects.push(dismissGhost.of())
    view.dispatch({ effects })
  }, [fileId, generation, identity, completionScopeKey, completionPaused])
  useImperativeHandle(
    ref,
    () => ({
      goTo(offset, endOffset) {
        const view = viewRef.current
        if (!view || !Number.isFinite(offset)) return
        const pos = Math.max(0, Math.min(Math.trunc(offset), view.state.doc.length))
        const end = endOffset !== undefined && Number.isFinite(endOffset)
          ? Math.max(pos, Math.min(Math.trunc(endOffset), view.state.doc.length)) : pos
        view.dispatch({
          selection: EditorSelection.range(pos, end),
          effects: EditorView.scrollIntoView(pos, { y: 'center' }),
        })
        view.focus()
      },
      flashLine(offset) {
        const view = viewRef.current
        if (!view || !Number.isFinite(offset)) return
        const pos = Math.max(0, Math.min(Math.trunc(offset), view.state.doc.length))
        clearTimeout(flashTimer.current)
        if (view.state.field(syncLine).size) view.dispatch({ effects: highlightLine.of(null) })
        view.dispatch({ effects: highlightLine.of(view.state.doc.lineAt(pos).from) })
        flashTimer.current = setTimeout(() => {
          if (viewRef.current === view) view.dispatch({ effects: highlightLine.of(null) })
        }, 2100)
      },
      applyFormat,
      getSelectionCoords() {
        const view = viewRef.current
        if (!view || view.state.selection.main.empty) return null
        const { from, to } = view.state.selection.main
        const first = view.coordsAtPos(from, 1), last = view.coordsAtPos(to, -1)
        const bounds = view.scrollDOM.getBoundingClientRect()
        const visible = (p: typeof first) => !!p && p.bottom >= bounds.top && p.top <= bounds.bottom && p.left >= bounds.left && p.left <= bounds.right
        const point = visible(first) ? first : visible(last) ? last : null
        if (!point) return null
        const left = first && last && first.top === last.top ? (first.left + last.left) / 2 : point.left
        return { left, top: point.top, bottom: point.bottom }
      },
      focus: () => viewRef.current?.focus(),
      undo: () => {
        if (canEdit(viewRef.current)) undo(viewRef.current)
      },
      redo: () => {
        if (canEdit(viewRef.current)) redo(viewRef.current)
      },
      clearSelection: () => {
        const view = viewRef.current
        if (view)
          view.dispatch({ selection: EditorSelection.cursor(view.state.selection.main.head) })
      },
      replaceIfCurrent: (expected, from, to, text) => {
        const view = viewRef.current
        if (
          !canEdit(view) ||
          view.state.doc !== expected.doc ||
          view.state.facet(bufferIdentity) !== expected.facet(bufferIdentity) ||
          !view.state.selection.eq(expected.selection) ||
          !Number.isInteger(from) ||
          !Number.isInteger(to) ||
          from < 0 ||
          to < from ||
          to > expected.doc.length
        )
          return false
        view.dispatch({
          changes: { from, to, insert: text },
          annotations: isolateHistory.of('full'),
        })
        return true
      },
      applyAtomicChanges: (expected, changes, selection) => {
        const view = viewRef.current
        if (
          !canEdit(view) || view.composing || view.compositionStarted ||
          view.state.doc !== expected.doc ||
          view.state.facet(bufferIdentity) !== expected.facet(bufferIdentity) ||
          !view.state.selection.eq(expected.selection)
        ) return false
        view.dispatch({
          changes,
          ...(selection ? { selection: EditorSelection.range(selection.anchor, selection.head) } : {}),
          annotations: [isolateHistory.of('full'), Transaction.userEvent.of('input.agent')],
        })
        return true
      },
      toggleComment: () => canEdit(viewRef.current) && toggleComment(viewRef.current),
      insertText: (text) => {
        const view = viewRef.current
        if (!canEdit(view)) return false
        view.dispatch(view.state.replaceSelection(text), {
          annotations: Transaction.userEvent.of('input'),
          scrollIntoView: true,
        })
        view.focus()
        return true
      },
      wrapSelection: (prefix, suffix) => {
        const view = viewRef.current
        if (!canEdit(view)) return false
        const state = view.state
        const changes = state.changeByRange((range) => {
          const { from, to, anchor, head } = range
          return {
            changes: { from, to, insert: prefix + state.sliceDoc(from, to) + suffix },
            range: EditorSelection.range(anchor + prefix.length, head + prefix.length),
          }
        })
        view.dispatch(changes, {
          annotations: Transaction.userEvent.of('input'),
          scrollIntoView: true,
        })
        view.focus()
        return true
      },
      getView: () => viewRef.current,
      getCursorPosition: () => {
        const view = viewRef.current
        if (!view) return null
        const offset = view.state.selection.main.head
        const line = view.state.doc.lineAt(offset)
        return { offset, line: line.number, column: offset - line.from + 1 }
      },
      setDiagnostics: (version, diagnostics) => {
        const view = viewRef.current
        if (
          !view ||
          ('doc' in version && version.facet(bufferIdentity) !== view.state.facet(bufferIdentity))
        )
          return false
        return setLatexDiagnostics(view, version, diagnostics)
      },
    }),
    [],
  )
  const english = !completionLanguage?.startsWith('zh')
  return <div className="source-editor-wrap">
    <div className="source-editor" ref={hostRef} />
    {completionAvailable && <div className="latex-ai-completion-controls" onMouseDown={event => event.preventDefault()}>
      <button type="button" disabled={completionPaused} title={english ? 'Request a longer suggestion (Alt+\\)' : '请求较长建议（Alt+\\）'} onClick={() => {
        const view = viewRef.current
        if (view && !isLatexComposing(view)) { view.focus(); view.dispatch({ effects: requestLongLatexCompletion.of() }) }
      }}>{english ? 'Long suggestion' : '长建议'}</button>
      <button type="button" title={english ? 'Pause suggestions for this document' : '暂停当前文档的自动补全'}
        aria-pressed={!!completionPaused} onClick={() => { onToggleCompletion?.(); viewRef.current?.focus() }}>
        {completionPaused ? (english ? 'Resume' : '恢复补全') : (english ? 'Pause' : '暂停补全')}
      </button>
    </div>}
  </div>
})
