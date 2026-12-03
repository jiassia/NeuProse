import { Node } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'

export const WIKI_EMBED_RE = /^!\[\[([^[\]|\n]+?)(?:\|([^[\]\n]+))?\]\]/

export function wikiEmbedStart(src: string): number {
  for (let i = 0; i < src.length - 2; i++) {
    if (src[i] !== '!' || src[i + 1] !== '[' || src[i + 2] !== '[') continue
    if (i > 0 && src[i - 1] === '\\') continue
    return i
  }
  return -1
}

const IMAGE_EXTS = new Set([
  '.png',
  '.jpg',
  '.jpeg',
  '.gif',
  '.webp',
  '.svg',
  '.bmp',
  '.avif',
  '.ico',
])

export function isImagePath(path: string): boolean {
  const dot = path.lastIndexOf('.')
  if (dot < 0) return false
  return IMAGE_EXTS.has(path.slice(dot).toLowerCase())
}

export function embedInner(raw: string): string {
  const match = WIKI_EMBED_RE.exec(raw)
  if (!match) return raw
  return `${match[1] ?? ''}${match[2] !== undefined ? `|${match[2]}` : ''}`
}

export function embedWidth(raw: string): number | null {
  const match = WIKI_EMBED_RE.exec(raw)
  const hint = match?.[2] ?? ''
  return /^\d{1,4}$/.test(hint) ? Number(hint) : null
}

export interface WikiEmbedSpan {

  inner: string

  from: number
  to: number
}

export function wikiEmbedSpans(doc: PmNode): WikiEmbedSpan[] {
  const spans: WikiEmbedSpan[] = []
  doc.descendants((node, pos) => {
    if (node.type.name !== 'wikiEmbed') return
    spans.push({
      inner: embedInner(String(node.attrs.raw ?? '')),
      from: pos,
      to: pos + node.nodeSize,
    })
  })
  return spans
}

export function collectWikiEmbedTargets(doc: PmNode): string[] {
  const seen = new Set<string>()
  const out: string[] = []
  for (const span of wikiEmbedSpans(doc)) {
    if (seen.has(span.inner)) continue
    seen.add(span.inner)
    out.push(span.inner)
  }
  return out
}

export const WikiEmbed = Node.create({
  name: 'wikiEmbed',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,

  addAttributes() {
    return {

      raw: { default: '![[]]' },
    }
  },

  markdownTokenizer: {
    name: 'wikiEmbed',
    level: 'inline',
    start: wikiEmbedStart,
    tokenize: (src: string) => {
      const match = WIKI_EMBED_RE.exec(src)
      if (!match) return undefined
      return { type: 'wikiEmbed', raw: match[0] }
    },
  },

  parseMarkdown: (token: Record<string, unknown>, helpers: any) =>
    helpers.createNode('wikiEmbed', { raw: String(token.raw) }),

  renderMarkdown: (node: any) => String(node.attrs?.raw ?? ''),

  renderHTML({ node }: { node: PmNode }) {
    return [
      'span',
      { class: 'wiki-embed', 'data-wiki-raw': String(node.attrs.raw ?? '') },
      String(node.attrs.raw ?? ''),
    ]
  },
})
