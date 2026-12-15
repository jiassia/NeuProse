import type { JSONContent } from '@tiptap/core'
import { HTML_COMMENT_TYPE, htmlCommentSource, preserveWrappedHtmlComments } from './htmlComment'

export interface InlineToken {
  type: string
  raw?: string
  text?: string
  tokens?: InlineToken[]
  block?: boolean

  attrs?: { label?: unknown }
}

type InlineParser = {
  parseInlineTokens(tokens: InlineToken[]): JSONContent[]
  parseHTMLToken(token: InlineToken): JSONContent | JSONContent[] | null
}

const REDACTION_OPEN_RE = /<span\b[^>]*\bdata-redaction\b[^>]*>/i
const REDACTION_LABEL_RE = /\bdata-label\s*=\s*(?:"([^"]*)"|'([^']*)')/i
const SPAN_CLOSE_RE = /^<\/span\b/i

const FORMATTING_TAGS = new Set([
  'a',
  'b',
  'br',
  'code',
  'del',
  'em',
  'i',
  'img',
  's',
  'strike',
  'strong',
])

const TAG_NAME_RE = /^<\/?([a-zA-Z][a-zA-Z0-9-]*)(?=[\s/>])/

function isInertTag(raw: string): boolean {
  const match = TAG_NAME_RE.exec(raw)
  return match !== null && !FORMATTING_TAGS.has(match[1]!.toLowerCase())
}

const ENTITY_RE = /&(?:#(\d{1,8})|#[xX]([0-9a-fA-F]{1,8})|([a-zA-Z][a-zA-Z0-9]{1,31}));/g
const namedCache = new Map<string, string>()

function fromCodePoint(code: number): string {
  if (code === 0 || code > 0x10ffff || (code >= 0xd800 && code <= 0xdfff)) return '�'
  return String.fromCodePoint(code)
}

function decodeNamed(entity: string): string {
  let text = namedCache.get(entity)
  if (text === undefined) {
    text = entity
    if (typeof DOMParser !== 'undefined') {
      const body = new DOMParser().parseFromString(entity, 'text/html').body
      text = body?.textContent ?? entity
    }
    namedCache.set(entity, text)
  }
  return text
}

export function decodeEntities(text: string): string {
  if (!text.includes('&')) return text
  return text.replace(ENTITY_RE, (entity, dec: string | undefined, hex: string | undefined) => {
    if (dec !== undefined) return fromCodePoint(parseInt(dec, 10))
    if (hex !== undefined) return fromCodePoint(parseInt(hex, 16))
    return decodeNamed(entity)
  })
}

const UPSTREAM_DECODED_RE = /&(?=(?:lt|gt|quot|amp);)/g

function redactSpans(tokens: InlineToken[]): InlineToken[] {
  const out: InlineToken[] = []
  let label: string | null = null
  for (const token of tokens) {
    const raw = token.type === 'html' ? (token.raw ?? token.text ?? '') : ''
    const open = raw.startsWith('<!--') ? null : REDACTION_OPEN_RE.exec(raw)
    if (open) {
      const found = REDACTION_LABEL_RE.exec(open[0])
      label = (found?.[1] ?? found?.[2] ?? 'private').trim() || 'private'
      out.push({ type: 'redaction', text: '', attrs: { label }, tokens: [] })
      continue
    }
    if (label !== null && SPAN_CLOSE_RE.test(raw)) {
      out.push({ type: 'redaction-close', text: '' })
      label = null
      continue
    }
    out.push(token)
  }
  return out
}

function prepareTokens(tokens: InlineToken[]): InlineToken[] {
  const out: InlineToken[] = []
  for (const token of tokens) {
    if (token.type === 'html') {
      const raw = token.raw ?? token.text ?? ''
      const source = htmlCommentSource(raw)
      if (source !== null) {
        out.push({ type: HTML_COMMENT_TYPE, raw: source })
        continue
      }
      if (isInertTag(raw)) continue
    }
    if (token.type === 'text' && !token.tokens && token.text?.includes('&')) {
      const text = decodeEntities(token.text).replace(UPSTREAM_DECODED_RE, '&amp;')
      out.push({ ...token, text })
      continue
    }
    out.push(token)
  }
  return out
}

function dropNewlineAfterHardBreak(nodes: JSONContent[]): JSONContent[] {
  for (let i = 0; i + 1 < nodes.length; i++) {
    const next = nodes[i + 1]!
    if (nodes[i]!.type !== 'hardBreak' || next.type !== 'text' || !next.text?.startsWith('\n')) {
      continue
    }
    const text = next.text.slice(1)
    if (text) nodes[i + 1] = { ...next, text }
    else nodes.splice(i + 1, 1)
  }
  return nodes
}

const HIGHLIGHT_SAME_RE = /==([^=\n]+)==/g

const HIGHLIGHT_OPEN_RE = /^((?:[^=]|=(?!=))*?)==(?!\s)([^=\n]*)$/

const HIGHLIGHT_CLOSE_RE = /^([^=\n]*)(?<!\s)==(?!=)/

function highlightSameTokenRuns(tokens: InlineToken[]): InlineToken[] {
  const out: InlineToken[] = []
  for (const token of tokens) {
    if (token.type !== 'text' || token.tokens || !token.text?.includes('==')) {
      out.push(token)
      continue
    }
    let last = 0
    for (const m of token.text.matchAll(HIGHLIGHT_SAME_RE)) {
      const index = m.index ?? 0
      if (index > last) out.push({ type: 'text', text: token.text.slice(last, index) })
      out.push({ type: 'highlight', tokens: [{ type: 'text', text: m[1]! }] })
      last = index + m[0].length
    }
    if (last === 0) {
      out.push(token)
      continue
    }
    if (last < token.text.length) out.push({ type: 'text', text: token.text.slice(last) })
  }
  return out
}

const plainText = (token: InlineToken): string | null =>
  token.type === 'text' && !token.tokens && token.text !== undefined && !token.text.includes('\n')
    ? token.text
    : null

function highlightTokenStreams(input: InlineToken[]): InlineToken[] {
  const tokens = [...input]
  const out: InlineToken[] = []
  let i = 0
  while (i < tokens.length) {
    const token = tokens[i]!
    const text = plainText(token)
    const open = text === null ? null : HIGHLIGHT_OPEN_RE.exec(text)
    if (!open) {
      out.push(token)
      i += 1
      continue
    }
    let close = -1
    let closeMatch: RegExpExecArray | null = null
    for (let j = i + 1; j < tokens.length; j++) {
      const t = plainText(tokens[j]!)
      const m = t === null ? null : HIGHLIGHT_CLOSE_RE.exec(t)
      if (m) {
        close = j
        closeMatch = m
        break
      }
    }
    if (close === -1 || !closeMatch) {
      out.push(token)
      i += 1
      continue
    }
    const before = open[1]!
    const innerHead = open[2]!
    const innerTail = closeMatch[1]!
    const after = tokens[close]!.text!.slice(closeMatch[0].length)
    if (before) out.push({ type: 'text', text: before })
    const inner: InlineToken[] = []
    if (innerHead) inner.push({ type: 'text', text: innerHead })
    inner.push(...tokens.slice(i + 1, close))
    if (innerTail) inner.push({ type: 'text', text: innerTail })
    out.push({ type: 'highlight', tokens: inner })
    if (after) tokens[close] = { ...tokens[close]!, text: after }
    i = after ? close : close + 1
  }
  return out
}

export function patchInlineParsing(manager: unknown): void {
  const parser = manager as InlineParser
  const upstream = parser.parseInlineTokens.bind(parser)
  const parseHtml = parser.parseHTMLToken.bind(parser)
  parser.parseHTMLToken = (token) => {
    const html = token.text || token.raw
    if (!html || token.block) return parseHtml(token)
    const preserved = preserveWrappedHtmlComments(html)
    if (preserved === html) return parseHtml(token)
    const parsed = parseHtml({ ...token, text: preserved })
    if (!Array.isArray(parsed)) return parsed
    // HTML applies formatting to all children, while Markdown marks only the visible text.
    return parsed.map((node) => node.type === HTML_COMMENT_TYPE ? { type: node.type, attrs: node.attrs } : node)
  }

  parser.parseInlineTokens = (tokens) => {

    const spans = markSpanTokens(redactSpans(tokens))
    const prepared = highlightSameTokenRuns(prepareTokens(spans))
    return dropNewlineAfterHardBreak(upstream(highlightTokenStreams(prepared)))
  }
}

function markSpanTokens(tokens: InlineToken[]): InlineToken[] {
  const out: InlineToken[] = []
  let open: InlineToken | null = null
  for (const token of tokens) {
    if (token.type === 'redaction') {
      open = token
      out.push(token)
      continue
    }
    if (token.type === 'redaction-close') {
      open = null
      continue
    }
    if (open) {
      const inner = open.tokens ?? []
      open.tokens = [
        ...inner,
        { type: 'text', raw: token.raw ?? token.text ?? '', text: token.text ?? token.raw ?? '' },
      ]
      continue
    }
    out.push(token)
  }
  return out
}
