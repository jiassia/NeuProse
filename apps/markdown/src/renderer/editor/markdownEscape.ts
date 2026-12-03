import { Markdown } from '@tiptap/markdown'
import { ImageParagraph } from './localImage'
import { Paragraph } from '@tiptap/extension-paragraph'
import { patchInlineParsing } from './inlineTokens'
import { containsMathSyntax } from './mathSyntax'

const LINK_LIKE_RE = /\]\(/
const TASK_MARKER_RE = /^\s*\[[ xX]\]/
const REF_DEFINITION_RE = /^\s*\[[^\]]+\]:/

export function escapeBrackets(text: string): string {
  if (!text.includes('[') && !text.includes(']')) return text
  const risky = LINK_LIKE_RE.test(text) || TASK_MARKER_RE.test(text) || REF_DEFINITION_RE.test(text)
  return risky ? text.replace(/([[\]])/g, '\\$1') : text
}

let inTable = false

export function renderingTable(): boolean {
  return inTable
}

export function withTableRendering<T>(fn: () => T): T {
  const previous = inTable
  inTable = true
  try {
    return fn()
  } finally {
    inTable = previous
  }
}

export function escapeMarkdownText(text: string): string {

  let escaped = escapeBrackets(text.replace(/([\\`*_~])/g, '\\$1')).replace(/\u00a0/g, '&nbsp;')

  if (containsMathSyntax(text)) escaped = escaped.replace(/\$/g, '\\$')
  return inTable ? escaped.replace(/\|/g, '\\|') : escaped
}

const BLOCK_START_RE =
  /^( {0,3})(?:(\d{1,9})(?=[.)](?:\s|$))|(#{1,6}(?=\s|$)|&gt;|[-+*](?=\s|$)|-{3,}\s*$|=+\s*$))/
const TABLE_DELIMITER_RE = /^\s*\|?\s*:?-+:?\s*(?:\|\s*:?-+:?\s*)*\|?\s*$/

export function escapeBlockStarts(text: string): string {
  return text
    .split('\n')
    .map((line, i) => {
      if (i > 0 && line.includes('|') && TABLE_DELIMITER_RE.test(line)) {
        return line.replace(/^(\s*)/, '$1\\')
      }

      if (i > 0 && /^ {0,3}-+\s*$/.test(line)) return line.replace(/^(\s*)/, '$1\\')

      if (i === 0 && /^\s*<[a-zA-Z](?:[^>"']|"[^"]*"|'[^']*')*>\s{2,}$/.test(line)) {
        return line.replace(/\s+$/, ' \\')
      }
      const m = BLOCK_START_RE.exec(line)
      if (!m) return line
      if (m[2]) return `${m[1]}${m[2]}\\${line.slice(m[0].length)}`
      if (m[3] === '&gt;') return `${m[1]}\\>${line.slice(m[0].length)}`
      if (m[3]!.startsWith('=') && i === 0) return line
      return `${m[1]}\\${line.slice(m[1]!.length)}`
    })
    .join('\n')
}

export const BlockStartEscapedParagraph = ImageParagraph.extend({
  renderMarkdown: (node, h, ctx) => {
    const text = Paragraph.config.renderMarkdown!(node, h, ctx)

    return ctx?.parentType === 'table' ? text : escapeBlockStarts(text)
  },
})

export function fenceCodeSpan(text: string): string {
  const runs = text.match(/`+/g) ?? []
  const fence = '`'.repeat(Math.max(1, ...runs.map((run) => run.length + 1)))
  const pad = /^`|`$/.test(text) || (/^ .* $/s.test(text) && text.trim() !== '') ? ' ' : ''
  return `${fence}${pad}${text}${pad}${fence}`
}

type JsonNode = { type?: string; marks?: Array<string | { type: string }> }
type Serializer = {
  escapeMarkdownSyntax: (text: string) => string
  encodeTextForMarkdown: (text: string, node: JsonNode, parent?: JsonNode) => string
}

const hasMark = (node: JsonNode, name: string): boolean =>
  (node.marks ?? []).some((m) => (typeof m === 'string' ? m : m.type) === name)

export const SelectiveEscapeMarkdown = Markdown.extend({
  onBeforeCreate(props) {
    this.parent?.(props)
    const manager = this.editor.markdown as unknown as Serializer | undefined
    if (!manager) return
    manager.escapeMarkdownSyntax = escapeMarkdownText
    const encode = manager.encodeTextForMarkdown.bind(manager)
    manager.encodeTextForMarkdown = (text, node, parent) => {
      if (hasMark(node, 'code')) return fenceCodeSpan(text)

      if (hasMark(node, 'wikiLink')) return text
      return encode(text, node, parent)
    }
    patchInlineParsing(manager)
  },
})
