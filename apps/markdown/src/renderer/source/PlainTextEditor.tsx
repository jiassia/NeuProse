import { forwardRef, useEffect, useImperativeHandle, useRef } from 'react'
import { Annotation, Compartment, EditorState } from '@codemirror/state'
import {
  EditorView,
  keymap,
  lineNumbers,
  highlightActiveLine,
  drawSelection,
  dropCursor,
  rectangularSelection,
  crosshairCursor,
  highlightSpecialChars,
  highlightActiveLineGutter,
} from '@codemirror/view'
import {
  defaultKeymap,
  history,
  historyKeymap,
  indentWithTab,
  redo,
  redoDepth,
  undo,
  undoDepth,
} from '@codemirror/commands'
import {
  HighlightStyle,
  bracketMatching,
  indentOnInput,
  syntaxHighlighting,
} from '@codemirror/language'
import { closeBrackets, closeBracketsKeymap } from '@codemirror/autocomplete'
import { json } from '@codemirror/lang-json'
import { tags } from '@lezer/highlight'
import type { FindTarget } from '@neuprose/ui'
import type { TextMode } from '../../shared/text-mode'
import { buildFindTarget, findHighlight } from './plain-find'

const Loaded = Annotation.define<boolean>()

export interface PlainTextEditorHandle {

  setDoc(text: string): void

  applyText(text: string): void
  selection(): { from: number; to: number } | undefined
  reveal(from: number, to: number): boolean
  focus(): void
  undo(): boolean
  redo(): boolean
  canUndo(): boolean
  canRedo(): boolean
  findTarget(): FindTarget | null
}

interface Props {
  initialText: string
  mode: Extract<TextMode, 'plain' | 'json'>
  onChange: (text: string) => void
  className?: string
  spellcheck: boolean
}

const highlight = HighlightStyle.define([
  { tag: tags.propertyName, color: 'var(--accent)' },
  { tag: tags.string, color: 'var(--success)' },
  { tag: tags.number, color: 'var(--danger)' },
  { tag: tags.bool, color: 'var(--danger)' },
  { tag: tags.null, color: 'var(--text-muted)' },
  { tag: tags.bracket, color: 'var(--text-muted)' },
  { tag: tags.punctuation, color: 'var(--text-muted)' },
  { tag: tags.invalid, color: 'var(--danger)' },
])

const theme = EditorView.theme({
  '&': { height: '100%', backgroundColor: 'var(--surface)', color: 'var(--text)' },
  '.cm-scroller': {
    fontFamily: "'SF Mono', Menlo, Consolas, monospace",
    fontSize: '13px',
    lineHeight: '1.6',
  },
  '.cm-content': { caretColor: 'var(--text)' },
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
})

function extensionsFor(mode: Props['mode']) {
  return [
    lineNumbers(),
    highlightActiveLineGutter(),
    highlightSpecialChars(),
    history(),
    drawSelection(),
    dropCursor(),
    indentOnInput(),
    syntaxHighlighting(highlight),
    bracketMatching(),
    closeBrackets(),
    rectangularSelection(),
    crosshairCursor(),
    highlightActiveLine(),
    keymap.of([...closeBracketsKeymap, ...defaultKeymap, ...historyKeymap, indentWithTab]),

    ...(mode === 'json' ? [json()] : []),
    findHighlight,
    theme,
    EditorView.lineWrapping,
  ]
}

export const PlainTextEditor = forwardRef<PlainTextEditorHandle, Props>(function PlainTextEditor(
  { initialText, mode, onChange, className, spellcheck },
  ref,
) {
  const hostRef = useRef<HTMLDivElement>(null)
  const viewRef = useRef<EditorView | null>(null)
  const spellRef = useRef<Compartment | null>(null)
  const findTargetRef = useRef<FindTarget | null>(null)
  const onChangeRef = useRef(onChange)
  onChangeRef.current = onChange

  useEffect(() => {
    const host = hostRef.current
    if (!host) return
    const listeners = new Set<() => void>()

    const spellCompartment = new Compartment()
    const view = new EditorView({
      parent: host,
      state: EditorState.create({
        doc: initialText,
        extensions: [
          ...extensionsFor(mode),
          spellCompartment.of(EditorView.contentAttributes.of({ spellcheck: String(spellcheck) })),
          EditorView.updateListener.of((update) => {

            if (update.transactions.some((tr) => tr.annotation(Loaded))) return
            if (!update.docChanged) return
            onChangeRef.current(view.state.doc.toString())
            for (const listener of listeners) listener()
          }),
        ],
      }),
    })
    viewRef.current = view
    spellRef.current = spellCompartment
    findTargetRef.current = buildFindTarget(view, (listener) => {
      listeners.add(listener)
      return () => listeners.delete(listener)
    })
    return () => {
      view.destroy()
      viewRef.current = null
      spellRef.current = null
      findTargetRef.current = null
    }

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [mode])

  useEffect(() => {
    const view = viewRef.current
    const compartment = spellRef.current
    if (!view || !compartment) return
    view.dispatch({
      effects: compartment.reconfigure(
        EditorView.contentAttributes.of({ spellcheck: String(spellcheck) }),
      ),
    })
  }, [spellcheck])

  useImperativeHandle(ref, () => ({
    setDoc(text) {
      const view = viewRef.current
      if (!view || view.state.doc.toString() === text) return
      view.dispatch({
        changes: { from: 0, to: view.state.doc.length, insert: text },
        annotations: Loaded.of(true),
      })
    },
    applyText(text) {
      const view = viewRef.current
      if (!view) throw new Error('HOST_UNAVAILABLE: source editor is not mounted')
      const previous = view.state.doc.toString()
      if (previous === text) return
      let from = 0
      while (from < previous.length && from < text.length && previous[from] === text[from]) from++
      let to = previous.length, end = text.length
      while (to > from && end > from && previous[to - 1] === text[end - 1]) { to--; end-- }
      view.dispatch({ changes: { from, to, insert: text.slice(from, end) }, userEvent: 'input.agent' })
    },
    selection: () => {
      const selection = viewRef.current?.state.selection.main
      return selection ? { from: selection.from, to: selection.to } : undefined
    },
    reveal: (from, to) => {
      const view = viewRef.current
      if (!view || from < 0 || to < from || to > view.state.doc.length) return false
      view.dispatch({ selection: { anchor: from, head: to }, scrollIntoView: true })
      view.focus()
      return true
    },
    focus: () => viewRef.current?.focus(),
    undo: () => (viewRef.current ? undo(viewRef.current) : false),
    redo: () => (viewRef.current ? redo(viewRef.current) : false),
    canUndo: () => (viewRef.current ? undoDepth(viewRef.current.state) > 0 : false),
    canRedo: () => (viewRef.current ? redoDepth(viewRef.current.state) > 0 : false),
    findTarget: () => findTargetRef.current,
  }))

  return <div ref={hostRef} className={className} />
})
