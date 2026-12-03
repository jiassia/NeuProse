import type { JSONContent, MarkdownParseHelpers, MarkdownToken, Node } from '@tiptap/core'
import { BulletList, OrderedList, TaskList } from '@tiptap/extension-list'
import { renderList } from './markdownStyleRenderers'

const FENCE = /^ *(`{3,}|~{3,})[^\n]*\n[\s\S]*?\n *\1[`~]* *$/gm

function isLoose(token: MarkdownToken): boolean {
  if (typeof token.loose === 'boolean') return token.loose

  return /\n[ \t]*\n[ \t]*\S/.test(
    String(token.raw ?? '')
      .replace(FENCE, 'fence')
      .trimEnd(),
  )
}

function withLoose(list: Node): Node {
  const base = list.config.parseMarkdown!
  return list.extend({
    addAttributes() {
      return {
        ...this.parent?.(),
        loose: { default: false, rendered: false, parseHTML: () => false },
      }
    },
    parseMarkdown: (token: MarkdownToken, h: MarkdownParseHelpers) => {
      const out = base(token, h) as JSONContent | JSONContent[]
      if (Array.isArray(out)) return out
      return { ...out, attrs: { ...out.attrs, loose: isLoose(token) } }
    },
    renderMarkdown: renderList,
  })
}

export const LooseBulletList = withLoose(BulletList)
export const LooseOrderedList = withLoose(OrderedList)
export const LooseTaskList = withLoose(TaskList)
