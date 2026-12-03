import type { AnyExtension } from '@tiptap/core'
import { Extension } from '@tiptap/core'
import { NodeSelection, Plugin } from '@tiptap/pm/state'
import { DOMParser as ProseMirrorDOMParser, DOMSerializer } from '@tiptap/pm/model'
import { BlockMath, InlineMath } from '@tiptap/extension-mathematics'
import { openMathEditor } from './mathEdit'
import { matchInlineMath, strictInlineMathStart } from './mathSyntax'

const StrictInlineMath = InlineMath.extend({
  addAttributes() {
    return { ...this.parent?.(), delimiter: { default: 'dollar', rendered: false } }
  },
  parseMarkdown: (token) => ({
    type: 'inlineMath',
    attrs: { latex: token.latex, delimiter: token.delimiter ?? 'dollar' },
  }),
  renderMarkdown: (node) =>
    node.attrs?.delimiter === 'paren'
      ? `\\(${node.attrs?.latex ?? ''}\\)`
      : `$${node.attrs?.latex ?? ''}$`,
  markdownTokenizer: {
    name: 'inlineMath',
    level: 'inline',
    start: strictInlineMathStart,
    tokenize: (src: string) => {
      const match = matchInlineMath(src)
      return match && { type: 'inlineMath', ...match }
    },
  },
})

const ExtendedBlockMath = BlockMath.extend({
  addAttributes() {
    return { ...this.parent?.(), delimiter: { default: 'dollar', rendered: false } }
  },
  parseMarkdown: (token) => ({
    type: 'blockMath',
    attrs: { latex: token.latex, delimiter: token.delimiter ?? 'dollar' },
  }),
  renderMarkdown: (node) =>
    node.attrs?.delimiter === 'bracket'
      ? `\\[\n${node.attrs?.latex ?? ''}\n\\]`
      : `$$\n${node.attrs?.latex ?? ''}\n$$`,
  markdownTokenizer: {
    name: 'blockMath',
    level: 'block',
    start: (src: string) => {
      const dollar = src.indexOf('$$')
      const bracket = src.search(/(?:^|\n) {0,3}\\\[/)
      return dollar < 0 ? bracket : bracket < 0 ? dollar : Math.min(dollar, bracket)
    },
    tokenize: (src: string) => {
      const bracket = /^ {0,3}\\\[([\s\S]+?)\\\][ \t]*(?=\n|$)/.exec(src)
      if (bracket && bracket[1].trim())
        return { type: 'blockMath', raw: bracket[0], latex: bracket[1].trim(), delimiter: 'bracket' }
      const dollar = /^\$\$([^$]+)\$\$/.exec(src)
      return dollar ? { type: 'blockMath', raw: dollar[0], latex: dollar[1].trim() } : undefined
    },
  },
})

function isLatexLike(inner: string): boolean {
  if (inner.includes('^') || inner.includes('_') || inner.includes('=')) return true
  if (/\\[a-zA-Z]+/.test(inner)) return true
  if (/\d\s*[+\-*/<>|]|[+\-*/<>|]\s*\d/.test(inner)) return true
  return false
}

export function normalizePastedMath(text: string, plain = false): string {
  if (plain) return text

  return text
    .split(
      /(^[ \t]*`{3,}[^\n]*\n[\s\S]*?^[ \t]*`{3,}[ \t]*$|^[ \t]*~{3,}[^\n]*\n[\s\S]*?^[ \t]*~{3,}[ \t]*$|`+[^`]*`+)/m,
    )
    .map((part, index) => (index % 2 ? part : normalizeMathDelimiters(part)))
    .join('')
}

function normalizeMathDelimiters(text: string): string {
  const withBlocks = text.replace(
    /\\\[(.+?)\\\]/gs,
    (match: string, latex: string, offset: number, full: string) => {
      const inner = latex.trim()
      if (inner === '' || !isLatexLike(inner)) return match
      const before = full.slice(0, offset)
      const after = full.slice(offset + match.length)
      const lineStart = before.lastIndexOf('\n') + 1
      const beforeOnLine = before.slice(lineStart, offset)
      const nextNl = after.indexOf('\n')
      const afterOnLine = nextNl === -1 ? after : after.slice(0, nextNl)
      if (beforeOnLine.trim() !== '' || afterOnLine.trim() !== '') return match
      return '$$' + inner + '$$'
    },
  )

  return withBlocks
    .split(/(\$\$[\s\S]*?\$\$)/)
    .map((segment, index) =>
      index % 2 === 1
        ? segment
        : segment.replace(/\\\((.+?)\\\)/gs, (match: string, latex: string) => {
            const inner = latex.trim()
            if (inner === '' || inner.includes('\n')) return match
            if (!isLatexLike(inner)) return match
            return `$${inner}$`
          }),
    )
    .join('')
}

function normalizeMathHtml(html: string): string {
  const root = document.createElement('div')
  root.innerHTML = html
  const mathElement = (latex: string, block: boolean) => {
    const element = document.createElement(block ? 'div' : 'span')
    element.setAttribute('data-type', block ? 'block-math' : 'inline-math')
    element.setAttribute('data-latex', latex)
    return element
  }

  for (const annotation of root.querySelectorAll('annotation[encoding="application/x-tex"]')) {
    if (annotation.closest('pre, code, [data-type]')) continue
    const carrier =
      annotation.closest('.katex-display') ??
      annotation.closest('.katex') ??
      annotation.closest('.mwe-math-element') ??
      annotation.closest('math')
    const latex = annotation.textContent?.trim()
    if (!carrier || !latex) continue
    carrier.replaceWith(
      mathElement(
        latex,
        carrier.matches('.katex-display, math[display="block"]') ||
          !!carrier.querySelector('math[display="block"], .mwe-math-fallback-image-display'),
      ),
    )
  }

  for (const block of root.querySelectorAll('p, div')) {
    if (
      block.closest('pre, code, [data-type]') ||
      block.querySelector('pre, code, [data-type], p, div, ul, ol, table, blockquote')
    )
      continue
    const source = block.cloneNode(true) as HTMLElement
    for (const br of source.querySelectorAll('br')) br.replaceWith('\n')
    const normalized = normalizePastedMath(source.textContent ?? '').trim()
    const match = /^\$\$([^$]+)\$\$$/.exec(normalized)
    if (match) block.replaceWith(mathElement(match[1].trim(), true))
  }
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
  const texts: Text[] = []
  while (walker.nextNode()) texts.push(walker.currentNode as Text)
  for (const text of texts) {
    if (text.parentElement?.closest('pre, code, [data-type], script, style')) continue
    const normalized = normalizePastedMath(text.data)
    const fragment = document.createDocumentFragment()

    const pattern =
      /`+[^`]*`+|(?<![\\$])\$\$([^$]+)\$\$|(?<![\\$])\$(?![\s$])([^$\n]*[^\s$])\$(?![\d$])/g
    let start = 0
    let changed = false
    for (const match of normalized.matchAll(pattern)) {
      if (match[0].startsWith('`')) continue
      fragment.append(normalized.slice(start, match.index))
      fragment.append(mathElement((match[1] ?? match[2]).trim(), match[1] !== undefined))
      start = match.index! + match[0].length
      changed = true
    }
    if (changed) {
      fragment.append(normalized.slice(start))
      text.replaceWith(fragment)
    }
  }
  return root.innerHTML
}

const MathClickEdit = Extension.create({
  name: 'mathClickEdit',

  addProseMirrorPlugins() {
    const editor = this.editor
    return [
      new Plugin({
        props: {
          clipboardTextParser: (text, context, plain) => {

            const root = document.createElement('div')
            const serializer = DOMSerializer.fromSchema(editor.schema)
            let paragraph: HTMLElement | undefined
            const appendText = (value: string) => {
              if (!paragraph && root.lastElementChild?.getAttribute('data-type') === 'block-math')
                value = value.replace(/^(?:\r\n?|\n)+/, '')
              if (!value) return
              const lines = value.split(/(?:\r\n?|\n)+/)
              lines.forEach((line, index) => {
                if (index) paragraph = undefined
                if (!paragraph) paragraph = root.appendChild(document.createElement('p'))
                if (line)
                  paragraph.appendChild(
                    serializer.serializeNode(editor.schema.text(line, context.marks())),
                  )
              })
            }
            const parts = plain
              ? [text]
              : text.split(
                  /(^[ \t]*`{3,}[^\n]*\n[\s\S]*?^[ \t]*`{3,}[ \t]*$|^[ \t]*~{3,}[^\n]*\n[\s\S]*?^[ \t]*~{3,}[ \t]*$|`+[^`]*`+)/m,
                )
            parts.forEach((part, index) => {
              if (plain || index % 2) {
                appendText(part)
                return
              }
              const normalized = normalizeMathDelimiters(part)
              const pattern =
                /(?<![\\$])\$\$([^$]+)\$\$|(?<![\\$])\$(?![\s$])([^$\n]*[^\s$])\$(?![\d$])/g
              let start = 0
              for (const match of normalized.matchAll(pattern)) {
                appendText(normalized.slice(start, match.index))
                const block = match[1] !== undefined
                const node = editor.schema.nodes[block ? 'blockMath' : 'inlineMath'].create({
                  latex: (match[1] ?? match[2]).trim(),
                })
                if (block) {
                  if (paragraph && !paragraph.hasChildNodes()) paragraph.remove()
                  root.appendChild(serializer.serializeNode(node))
                  paragraph = undefined
                } else {
                  if (!paragraph) paragraph = root.appendChild(document.createElement('p'))
                  paragraph.appendChild(serializer.serializeNode(node))
                }
                start = match.index! + match[0].length
              }
              appendText(normalized.slice(start))
            })
            return ProseMirrorDOMParser.fromSchema(editor.schema).parseSlice(root, {
              preserveWhitespace: true,
              context,
            })
          },
          transformPastedHTML: normalizeMathHtml,
          handleClickOn: (view, _pos, node, nodePos, event) => {
            if (node.type.name !== 'blockMath' && node.type.name !== 'inlineMath') return false
            if (!view.editable) return false
            if (event.altKey) {
              view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, nodePos)))
              view.focus()
              return true
            }
            const target = event.target as HTMLElement | null
            const anchor = target?.closest?.('.tiptap-mathematics-render') ?? target
            if (!anchor) return false
            openMathEditor(editor, { pos: nodePos, anchor: anchor.getBoundingClientRect() })
            return true
          },
        },
      }),
    ]
  },
})

export function buildMathExtensions(): AnyExtension[] {
  return [ExtendedBlockMath, StrictInlineMath, MathClickEdit]
}
