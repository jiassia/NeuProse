import { Node } from '@tiptap/core'

export const HTML_COMMENT_TYPE = 'htmlComment'
const IMPORT_COMMENT = 'data-md-import-comment'

export function isHtmlCommentJson(node: unknown): boolean {
  return !!node && typeof node === 'object' && 'type' in node && node.type === HTML_COMMENT_TYPE
}

export function htmlCommentSource(value: unknown): string | null {
  if (typeof value !== 'string' || !value.startsWith('<!--')) return null
  const close = value.indexOf('-->', 4)
  return close >= 4 && close + 3 === value.length ? value : null
}

/** The HTML importer ignores comment nodes. Carry real comments through its schema conversion. */
export function preserveWrappedHtmlComments(html: string): string {
  if (!html.includes('<!--') || typeof DOMParser === 'undefined') return html
  const parsed = new DOMParser().parseFromString(html, 'text/html')
  const walker = parsed.createTreeWalker(parsed.body, NodeFilter.SHOW_COMMENT)
  const comments: Comment[] = []
  for (let node = walker.nextNode(); node; node = walker.nextNode()) comments.push(node as Comment)
  let lastEnd = 0
  for (const comment of comments) {
    const source = `<!--${comment.data}-->`
    const start = html.indexOf(source, lastEnd)
    if (!htmlCommentSource(source) || start < 0) continue
    const placeholder = parsed.createElement('span')
    placeholder.setAttribute(IMPORT_COMMENT, source)
    comment.replaceWith(placeholder)
    lastEnd = start + source.length
  }
  return lastEnd ? parsed.body.innerHTML : html
}

/** Retain inline source comments without exposing their contents in the rendered document. */
export const HtmlComment = Node.create({
  name: HTML_COMMENT_TYPE,
  group: 'inline',
  inline: true,
  atom: true,
  selectable: false,

  addAttributes() {
    return { source: { default: '', rendered: false } }
  },

  parseHTML() {
    return [{
      tag: `span[${IMPORT_COMMENT}]`,
      getAttrs: (element) => {
        const source = htmlCommentSource(element.getAttribute(IMPORT_COMMENT))
        return source === null ? false : { source }
      },
    }]
  },

  renderHTML: () => ['span', { hidden: 'hidden', 'data-md-source-comment': '' }],

  parseMarkdown: (token, helpers) =>
    helpers.createNode(HTML_COMMENT_TYPE, { source: htmlCommentSource(token.raw) ?? '' }),

  renderMarkdown: (node) => htmlCommentSource(node.attrs?.source) ?? '',
})
