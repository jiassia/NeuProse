import { getTextSerializersFromSchema, type Editor } from '@tiptap/core'
import type { Node } from '@tiptap/pm/model'
import type { Block } from '@neuprose/docx-engine'
import { placeholderSource } from './redact'

function safeAlt(value: unknown): string {
  if (typeof value !== 'string') return ''
  // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
  const text = value.replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim()
  if (!text || /(?:[a-z][a-z0-9+.-]*:\/\/|\b(?:data|https?|file|ftp|blob|mailto):|\bwww\.|\b[a-z]:\S+|\\\\|[^\s]+[\\/][^\s]+|(?:^|\s)(?:[a-z0-9-]+\.)+[a-z]{2,}(?=\s|$)|^[^\s]+\.(?:png|jpe?g|gif|webp|svg|bmp)$)/i.test(text)) return ''
  return text
}

function xmlAlt(xml: unknown): string {
  if (typeof xml !== 'string') return ''
  const tag = /<(?:[\w.-]+:)?docPr\b(?:[^'"<>]|"[^"]*"|'[^']*')*>/i.exec(xml)?.[0]
  if (!tag) return ''
  const attribute = /\bdescr\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(tag) ??
    /\btitle\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(tag)
  const encoded = attribute?.[1] ?? attribute?.[2] ?? ''
  return encoded.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (_match, entity: string) => {
    const named: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }
    const lower = entity.toLowerCase()
    if (named[lower]) return named[lower]
    const code = lower.startsWith('#x') ? Number.parseInt(lower.slice(2), 16) : Number.parseInt(lower.slice(1), 10)
    return Number.isInteger(code) && code > 0 && code <= 0x10ffff && !(code >= 0xd800 && code <= 0xdfff)
      ? String.fromCodePoint(code)
      : '\uFFFD'
  })
}

export function projectedWordPicture(node: Node, originals: readonly Block[] = []): string | null {
  if (node.attrs.redact || node.marks.some((mark) => mark.type.name === 'redaction')) return null
  const inline = node.type.name === 'docInlineImage' && !node.attrs.rule
  const block = node.type.name === 'docProtected' && (node.attrs.blockType === 'image' || node.attrs.brokenImage === true)
  if (!inline && !block) return null
  const original = block && typeof node.attrs.docxIndex === 'number'
    ? originals.find((item) => item.docxIndex === node.attrs.docxIndex)
    : undefined
  const generated = node.attrs.genImage as { altText?: unknown } | null | undefined
  const alt = safeAlt(inline ? xmlAlt(node.attrs.xml) :
    (xmlAlt(original?.originalXml) || xmlAlt(node.attrs.genXml) || generated?.altText || node.attrs.previewText))
  return alt ? `【图片：${alt}】` : '【图片】'
}

export function projectedSelectionText(editor: Editor, from: number, to: number, originals: readonly Block[] = []): string {
  const serializers = getTextSerializersFromSchema(editor.schema)
  const range = { from, to }
  let text = ''
  let firstBlock = true
  editor.state.doc.nodesBetween(from, to, (node, pos, parent, index) => {
    const mark = node.marks.find((item) => item.type.name === 'redaction')
    const hidden = node.attrs.redact
    const picture = !mark && !hidden ? projectedWordPicture(node, originals) : null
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
