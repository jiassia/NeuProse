import { Extension } from '@tiptap/core'
import { Plugin, type Transaction } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { PHASED_CONTENT_SETTLED_EVENT, isPhasedContentPending } from '../phased-content'

export const PHASED_APPEND = 'phasedAppend'

export function touchesStreamingTail(tr: Transaction): boolean {
  if (!tr.docChanged || tr.getMeta(PHASED_APPEND)) return false
  const last = tr.before.lastChild
  const tailStart = tr.before.content.size - (last?.nodeSize ?? 0)
  let touches = false

  tr.mapping.maps[0]?.forEach((_oldStart, oldEnd) => {
    if (oldEnd >= tailStart) touches = true
  })
  if (tr.mapping.maps.length === 0 && tr.steps.length > 0) touches = true
  return touches
}

interface HeldText {

  at: number
  text: string
}

function replacesWholeDocument(tr: Transaction): boolean {
  return tr.steps.some((step, i) => {
    const s = step as { from?: unknown; to?: unknown }
    return (
      typeof s.from === 'number' &&
      typeof s.to === 'number' &&
      s.from === 0 &&
      s.to >= tr.docs[i]!.content.size
    )
  })
}

export const StreamingTailGuardExtension = Extension.create({
  name: 'streamingTailGuard',
  addProseMirrorPlugins() {

    let held: HeldText | null = null
    const insertHeld = (view: EditorView): void => {
      const pending = held
      held = null
      if (!pending || view.isDestroyed) return

      const at = Math.min(pending.at, view.state.doc.content.size)
      view.dispatch(view.state.tr.insertText(pending.text, at))
    }
    return [
      new Plugin({
        filterTransaction: (tr) => !isPhasedContentPending() || !touchesStreamingTail(tr),
        appendTransaction: (trs) => {
          if (!held) return null
          for (const tr of trs) {
            if (!tr.docChanged) continue

            if (replacesWholeDocument(tr)) {
              held = null
              return null
            }

            held.at = tr.mapping.map(held.at)
          }
          return null
        },
        props: {
          handleTextInput: (view, from, to, text) => {
            if (!isPhasedContentPending()) {

              insertHeld(view)
              return false
            }

            if (!touchesStreamingTail(view.state.tr.insertText(text, from, to))) return false

            if (from !== to) return false

            held = held?.at === from ? { at: from, text: held.text + text } : { at: from, text }
            return true
          },
        },
        view: (view) => {
          const onSettled = (): void => insertHeld(view)
          document.addEventListener(PHASED_CONTENT_SETTLED_EVENT, onSettled)
          return {
            destroy: () => document.removeEventListener(PHASED_CONTENT_SETTLED_EVENT, onSettled),
          }
        },
      }),
    ]
  },
})
