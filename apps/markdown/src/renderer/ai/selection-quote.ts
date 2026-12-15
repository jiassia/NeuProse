import { getTextSerializersFromSchema, type Editor } from '@tiptap/core'
import type { Node } from '@tiptap/pm/model'
import { placeholderSource } from '../editor/redact'
import { mathSource } from '../editor/math-source'

export function projectedMarkdownPicture(node: Node): string | null {
  if (node.type.name !== 'image' || node.attrs.redact || node.marks.some((mark) => mark.type.name === 'redaction')) return null
  const alt = typeof node.attrs.alt === 'string'
    // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
    ? node.attrs.alt.replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim()
    : ''
  const source = typeof node.attrs.src === 'string' ? node.attrs.src.trim() : ''
  if (!alt || (source && alt.includes(source)) || /(?:[a-z][a-z0-9+.-]*:\/\/|\b(?:data|https?|file|ftp|blob|mailto):|\bwww\.|\b[a-z]:\S+|\\\\|[^\s]+[\\/][^\s]+|(?:^|\s)(?:[a-z0-9-]+\.)+[a-z]{2,}(?=\s|$)|^[^\s]+\.(?:png|jpe?g|gif|webp|svg|bmp)$)/i.test(alt)) return '【图片】'
  return `【图片：${alt}】`
}

export function projectedMarkdownMath(node: Node): string | null {
  return mathSource(node.type.name, node.attrs)
}

export function projectedVisualSelection(editor: Editor, from: number, to: number): string {
  const serializers = getTextSerializersFromSchema(editor.schema)
  const range = { from, to }
  let text = ''
  let firstBlock = true
  editor.state.doc.nodesBetween(from, to, (node, pos, parent, index) => {
    const mark = node.marks.find((item) => item.type.name === 'redaction')
    const hidden = node.attrs.redact
    const picture = !mark && !hidden ? projectedMarkdownPicture(node) : null
    const math = !mark && !hidden ? projectedMarkdownMath(node) : null
    const serializer = serializers[node.type.name]
    let value = ''
    let skipChildren = false
    if (mark || hidden) {
      const label = mark?.attrs.label ?? hidden
      value = placeholderSource(typeof label === 'string' ? label : 'private')
      skipChildren = true
    } else if (picture !== null) {
      value = picture
      skipChildren = true
    } else if (math !== null) {
      value = math
      skipChildren = true
    } else if (node.type.name === 'hardBreak') {
      value = '\n'
      skipChildren = true
    } else if (serializer && parent) {
      value = serializer({ node, pos, parent, index, range })
      skipChildren = true
    } else if (node.isText) {
      value = node.text?.slice(Math.max(from, pos) - pos, to - pos) ?? ''
    }
    if (node.isBlock && (node.isTextblock || (node.isLeaf && value))) {
      if (!firstBlock) text += '\n'
      firstBlock = false
    }
    text += value
    if (skipChildren) return false
  })
  return text
}

export function projectedSourceSelection(source: string, from: number, to: number, editor: Editor | null, pending: boolean): string {
  if (!editor) return source.slice(from, to).replace(/\r\n/g, '\n')
  const frontmatter = /^(?:\uFEFF)?---\r?\n[\s\S]*?\r?\n---(?:\r?\n|$)/.exec(source)
  const bodyStart = frontmatter?.[0].length ?? 0
  if (to <= bodyStart) return source.slice(from, to).replace(/\r\n/g, '\n')
  let hasProtectedContent = false
  editor?.state.doc.descendants((node) => {
    if (node.attrs.redact || node.marks.some((mark) => mark.type.name === 'redaction')) {
      hasProtectedContent = true
      return false
    }
  })
  const containsMarker = /data-redaction\b/i.test(source.slice(bodyStart))
  if (pending && (hasProtectedContent || containsMarker)) return ''
  if (!hasProtectedContent) return source.slice(from, to).replace(/\r\n/g, '\n')
  const ranges: { from: number; to: number; label: string }[] = []
  const stack: { from: number; label?: string }[] = []
  const tags = /<\/?span\b(?:[^'"<>]|"[^"]*"|'[^']*')*>/gi
  tags.lastIndex = bodyStart
  for (const match of source.matchAll(tags)) {
    const tag = match[0]
    const start = match.index
    if (/^<\/span\b/i.test(tag)) {
      const open = stack.pop()
      if (open?.label !== undefined) ranges.push({ from: open.from, to: start + tag.length, label: open.label })
    } else {
      const marked = /\bdata-redaction\b/i.test(tag)
      const label = /\bdata-label\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(tag)
      stack.push(marked ? { from: start, label: (label?.[1] ?? label?.[2] ?? 'private').trim() || 'private' } : { from: start })
    }
  }
  for (const open of stack) {
    if (open.label !== undefined) ranges.push({ from: open.from, to: source.length, label: open.label })
  }
  if (containsMarker && ranges.length === 0) return ''
  if (hasProtectedContent && ranges.length === 0) return ''
  ranges.sort((a, b) => a.from - b.from || b.to - a.to)
  let text = ''
  let cursor = from
  for (const range of ranges) {
    if (range.to <= cursor || range.from >= to) continue
    text += source.slice(cursor, Math.max(cursor, range.from)) + placeholderSource(range.label)
    cursor = Math.min(to, range.to)
  }
  return (text + source.slice(cursor, to)).replace(/\r\n/g, '\n')
}

