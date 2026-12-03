import { Mark, mergeAttributes, type Editor } from '@tiptap/core'
import { REDACT_MARK } from './redact'

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    redaction: {

      setRedaction: (label: string) => ReturnType

      unsetRedaction: () => ReturnType
    }
  }
}

export const Redaction = Mark.create({
  name: REDACT_MARK,
  inclusive: false,
  exitable: true,
  spanning: false,

  addAttributes() {
    return {
      label: {
        default: 'private',
        parseHTML: (element) => element.getAttribute('data-label') ?? 'private',
        renderHTML: (attributes) => ({ 'data-label': String(attributes.label ?? 'private') }),
      },
    }
  },

  parseHTML() {

    return [{ tag: 'span[data-redaction]' }]
  },

  renderHTML({ HTMLAttributes }) {
    return [
      'span',
      mergeAttributes(HTMLAttributes, { class: 'redact-span', 'data-redaction': '' }),
      0,
    ]
  },

  addCommands() {
    return {
      setRedaction:
        (label: string) =>
        ({ editor, tr, dispatch }) => {
          if (label.trim() === '') return false
          if (dispatch) {
            tr.addMark(
              editor.state.selection.from,
              editor.state.selection.to,
              this.type.create({ label }),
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

  markdownTokenName: REDACT_MARK,

  parseMarkdown: (token, helpers) => {
    const attrs = token.attrs as { label?: unknown } | undefined
    const label =
      typeof attrs?.label === 'string' && attrs.label.trim() !== '' ? attrs.label : 'private'
    return {
      mark: REDACT_MARK,
      attrs: { label },
      content: helpers.parseInline(
        (token.tokens as Array<{ type: string; text?: string }> | undefined) ?? [],
      ),
    }
  },

  renderMarkdown(node, helpers) {
    const label = String(node.attrs?.label ?? 'private')

    const text = helpers.renderChildren(node).replace(/</g, '&lt;').replace(/>/g, '&gt;')
    return `<span class="redact-span" data-redaction="" data-label="${label.replace(/"/g, '&quot;')}">${text}</span>`
  },
})

export function hasRedactionIn(editor: Editor, from: number, to: number): boolean {
  const type = editor.state.schema.marks[REDACT_MARK]
  if (!type) return false
  return editor.state.doc.rangeHasMark(from, to, type)
}
