import { Extension } from '@tiptap/core'
import type { Mark as PmMark } from '@tiptap/pm/model'
import { Plugin, TextSelection, type EditorState, type Transaction } from '@tiptap/pm/state'
import { sdtCheckboxGlyphs } from '@neuprose/docx-engine'
import { TRACK_IGNORE } from './revisions'

export interface CheckboxToggleStorage {

  formsFill: boolean
}

declare module '@tiptap/core' {
  interface Storage {
    checkboxToggle: CheckboxToggleStorage
  }
}

const FORM_FIELD_GLYPHS = { checked: '\u2612', unchecked: '\u2610' }

function toggledGlyph(glyph: string, marks: readonly PmMark[]): string | null {
  const field = marks.find((m) => m.type.name === 'instrField')
  const control = marks.find((m) => m.type.name === 'ctrlCheckbox')
  const glyphs = control
    ? sdtCheckboxGlyphs(String(control.attrs.sdtPr ?? ''))
    : field?.attrs.instr === 'FORMCHECKBOX'
      ? FORM_FIELD_GLYPHS
      : null
  if (!glyphs) return null
  if (glyph === glyphs.checked) return glyphs.unchecked
  if (glyph === glyphs.unchecked) return glyphs.checked
  return null
}

export function toggleCheckboxAt(
  state: EditorState,
  pos: number,
  side: 'before' | 'after',
): Transaction | null {
  const from = side === 'after' ? pos : pos - 1
  if (from < 0 || from >= state.doc.content.size) return null
  const node = state.doc.resolve(from).nodeAfter
  if (!node?.isText || !node.text) return null
  const glyph = node.text[0]
  const next = toggledGlyph(glyph, node.marks)
  if (next === null) return null
  const tr = state.tr.replaceWith(from, from + glyph.length, state.schema.text(next, node.marks))
  tr.setSelection(TextSelection.create(tr.doc, from + next.length))
  return tr.setMeta(TRACK_IGNORE, true).setMeta('addToHistory', true)
}

export const CheckboxToggleExtension = Extension.create<object, CheckboxToggleStorage>({
  name: 'checkboxToggle',

  addStorage() {
    return { formsFill: false }
  },

  addProseMirrorPlugins() {
    const storage = this.storage
    return [
      new Plugin({
        props: {
          handleClick(view, pos, event) {
            if (event.button !== 0 || event.detail > 1) return false
            if (event.shiftKey || event.altKey || event.ctrlKey || event.metaKey) return false
            if (!view.editable && !storage.formsFill) return false

            let side: 'before' | 'after' = 'after'
            try {
              side = event.clientX >= view.coordsAtPos(pos).left ? 'after' : 'before'
            } catch {
              // a position without layout (mid-rerender): fall through
            }
            const tr = toggleCheckboxAt(view.state, pos, side)
            if (!tr) return false
            view.dispatch(tr)
            return true
          },
        },
      }),
    ]
  },
})
