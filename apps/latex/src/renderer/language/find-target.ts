import { isolateHistory } from '@codemirror/commands'
import { foldedRanges, unfoldEffect } from '@codemirror/language'
import { StateEffect, type Text } from '@codemirror/state'
import {
  Decoration,
  EditorView,
  ViewPlugin,
  type DecorationSet,
  type ViewUpdate,
} from '@codemirror/view'
import { findInText, type FindOptions, type FindTarget } from '@neuprose/ui'

interface SearchMarks {
  positions: readonly number[]
  length: number
  active: number
}
const updateMarks = StateEffect.define<SearchMarks | null>()
const changed = new WeakMap<EditorView, Set<() => void>>()
const hit = Decoration.mark({ class: 'cm-latex-find-match' })
const currentHit = Decoration.mark({ class: 'cm-latex-find-active' })

export const latexFindExtensions = [
  ViewPlugin.fromClass(
    class {
      marks: SearchMarks | null = null
      decorations: DecorationSet = Decoration.none
      update(update: ViewUpdate) {
        if (update.docChanged) this.marks = null
        let dirty = update.docChanged || update.viewportChanged
        for (const tr of update.transactions) {
          for (const effect of tr.effects)
            if (effect.is(updateMarks)) {
              this.marks = effect.value
              dirty = true
            }
        }
        if (dirty) this.decorations = this.visibleMarks(update.view)
        if (update.docChanged) {
          // 不在 CodeMirror 的更新周期内执行会再次 dispatch 的回调。
          const listeners = [...(changed.get(update.view) ?? [])]
          if (listeners.length)
            queueMicrotask(() => {
              for (const listener of listeners)
                if (changed.get(update.view)?.has(listener)) listener()
            })
        }
      }
      visibleMarks(view: EditorView): DecorationSet {
        if (!this.marks) return Decoration.none
        const { positions, length, active } = this.marks
        const ranges = []
        let lastIndex = -1
        for (const visible of view.visibleRanges) {
          let lo = lastIndex + 1
          let hi = positions.length
          while (lo < hi) {
            const mid = (lo + hi) >>> 1
            if (positions[mid] + length <= visible.from) lo = mid + 1
            else hi = mid
          }
          for (let index = lo; index < positions.length && positions[index] < visible.to; index++) {
            const from = positions[index]
            ranges.push((index === active ? currentHit : hit).range(from, from + length))
            lastIndex = index
          }
        }
        return Decoration.set(ranges)
      }
    },
    { decorations: (plugin) => plugin.decorations },
  ),
  EditorView.baseTheme({
    '.cm-latex-find-match': { backgroundColor: 'var(--accent-soft, #f8e8a0)' },
    '.cm-latex-find-active': {
      backgroundColor: 'var(--warning-soft, #eec965)',
      outline: '1px solid var(--warning, #a56b14)',
    },
  }),
]

export function findLatexMatches(doc: Text, query: string, options: FindOptions): number[] {
  return findInText(doc.toString(), query, options)
}

export function createLatexFindTarget(getView: () => EditorView | null): FindTarget {
  let matches: number[] = []
  let document: Text | undefined
  let length = 0
  const liveView = () => {
    const view = getView()
    return view?.state.doc === document ? view : null
  }
  const marks = (active: number) => updateMarks.of({ positions: matches, length, active })
  const editable = (view: EditorView | null) =>
    !!view && !view.state.readOnly && view.state.facet(EditorView.editable)
  return {
    get editable() {
      return editable(getView())
    },
    search(query, options, activeIndex) {
      const view = getView()
      document = view?.state.doc
      length = query.length
      matches = document ? findLatexMatches(document, query, options) : []
      view?.dispatch({ effects: marks(Math.max(0, Math.min(activeIndex, matches.length - 1))) })
      return matches.length
    },
    activate(index) {
      const view = liveView()
      const from = matches[index]
      if (!view || from === undefined) return
      const effects = [marks(index), EditorView.scrollIntoView(from, { y: 'center' })]
      foldedRanges(view.state).between(from, from + length, (start, end) => {
        if (start < from + length && end > from)
          effects.push(unfoldEffect.of({ from: start, to: end }))
      })
      view.dispatch({ effects })
    },
    replaceOne(index, replacement) {
      const view = liveView()
      const from = matches[index]
      if (!view || !editable(view) || from === undefined) return
      view.dispatch({
        changes: { from, to: from + length, insert: replacement },
        annotations: isolateHistory.of('full'),
      })
    },
    replaceAll(replacement) {
      const view = liveView()
      if (!view || !editable(view) || !matches.length) return
      view.dispatch({
        changes: matches.map((from) => ({ from, to: from + length, insert: replacement })),
        annotations: isolateHistory.of('full'),
      })
    },
    clear() {
      matches = []
      document = undefined
      length = 0
      getView()?.dispatch({ effects: updateMarks.of(null) })
    },
    onDocChanged(listener) {
      const view = getView()
      if (!view) return () => {}
      let listeners = changed.get(view)
      if (!listeners) changed.set(view, (listeners = new Set()))
      listeners.add(listener)
      return () => {
        listeners.delete(listener)
      }
    },
  }
}
