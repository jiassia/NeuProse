import { Mark, type Editor } from '@tiptap/core'
import { REDACT_EL } from '@neuprose/docx-engine'
import { REDACT_MARK } from '../ai/redact'

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    docsRedaction: {

      setRedaction: (label: string) => ReturnType

      unsetRedaction: () => ReturnType
    }
  }
}

const BDR = { val: 'single', sz: 6, color: '6B4FC0' }

export const DocRedaction = Mark.create({
  name: REDACT_MARK,
  inclusive: false,
  exitable: true,
  spanning: false,

  addAttributes() {
    return {
      label: { default: 'private' },

      rawRPr: { default: null as string | null, rendered: false },
    }
  },

  parseHTML() {
    return [{ tag: 'span[data-redaction]' }]
  },

  renderHTML({ HTMLAttributes }) {
    return [
      'span',
      {
        'data-redaction': '',
        'data-label': String(HTMLAttributes.label ?? 'private'),
        class: 'redact-span',
      },
      0,
    ]
  },

  addCommands() {
    return {
      setRedaction:
        (label: string) =>
        ({ tr, dispatch }) => {
          const clean = label.trim()
          if (!clean) return false
          if (dispatch) {

            tr.addMark(
              tr.selection.from,
              tr.selection.to,
              this.type.create({
                label: clean,

                rawRPr: `<w:rPr><w:bdr w:val="${BDR.val}" w:sz="${BDR.sz}" w:color="${BDR.color}"/><${REDACT_EL} w:label="${escapeXmlAttr(clean)}"/></w:rPr>`,
              }),
            )
            dispatch(tr)
          }
          return true
        },
      unsetRedaction:
        () =>
        ({ editor, tr, dispatch }) => {
          const { from, to, empty, $from } = editor.state.selection

          const range = empty
            ? { from: $from.pos, to: $from.pos + $from.parent.content.size }
            : { from, to }
          if (dispatch) {
            tr.removeMark(range.from, range.to, this.type)
            dispatch(tr)
          }
          return true
        },
    }
  },
})

export function hasRedactionIn(editor: Editor, from: number, to: number): boolean {
  const type = editor.state.schema.marks[REDACT_MARK]
  if (!type) return false
  return editor.state.doc.rangeHasMark(from, to, type)
}

function escapeXmlAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}
