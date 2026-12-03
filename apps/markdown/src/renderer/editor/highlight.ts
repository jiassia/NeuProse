import { Mark, mergeAttributes } from '@tiptap/core'

export const Highlight = Mark.create({
  name: 'highlight',
  inclusive: false,
  exitable: true,

  parseHTML() {
    return [{ tag: 'mark' }]
  },

  renderHTML({ HTMLAttributes }) {
    return ['mark', mergeAttributes(HTMLAttributes), 0]
  },

  markdownTokenName: 'highlight',

  parseMarkdown: (token, helpers) => ({
    mark: 'highlight',
    content: helpers.parseInline(
      (token.tokens as Array<{ type: string; text?: string }> | undefined) ?? [],
    ),
  }),

  renderMarkdown(node, helpers) {
    return `==${helpers.renderChildren(node)}==`
  },
})
