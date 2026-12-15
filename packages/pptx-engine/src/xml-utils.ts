export type XmlNode = Record<string, unknown>

export function asXmlNode(v: unknown): XmlNode {
  return typeof v === 'object' && v !== null ? (v as XmlNode) : {}
}

export function xmlArray(v: unknown): XmlNode[] {
  if (Array.isArray(v)) return v.map(asXmlNode)
  return v ? [asXmlNode(v)] : []
}

export function decodeNumericCharRefs(text: string): string {
  return text.replace(/&#(?:x([0-9a-fA-F]+)|(\d+));/g, (reference, hex, decimal) => {
    const code = hex === undefined ? Number(decimal) : Number.parseInt(hex, 16)
    return code <= 0x10ffff && (code < 0xd800 || code > 0xdfff)
      ? String.fromCodePoint(code)
      : reference
  })
}





// eslint-disable-next-line no-control-regex -- the forbidden chars are the subject
const XML_INVALID_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|\p{Cs}/gu

export function sanitizeXmlChars(text: string): string {
  XML_INVALID_CHARS.lastIndex = 0
  if (!XML_INVALID_CHARS.test(text)) return text
  XML_INVALID_CHARS.lastIndex = 0
  return text.replace(XML_INVALID_CHARS, (ch) => (ch === '\u000B' || ch === '\u000C' ? ' ' : ''))
}

export function escapeXmlText(text: string): string {
  return sanitizeXmlChars(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

export function escapeXmlAttr(text: string): string {
  return escapeXmlText(text).replace(/"/g, '&quot;')
}

const RELATIONSHIP_ID = /\bId\s*=\s*(["'])rId(\d+)\1/g

export function maxRelationshipIdNumber(relsXml: string): number {
  let max = 0
  for (const match of relsXml.matchAll(RELATIONSHIP_ID)) {
    const n = Number(match[2])
    if (n > max) max = n
  }
  return max
}

const PART_NAME = /\bPartName\s*=\s*(["'])(.*?)\1/g

export function hasContentTypeOverride(contentTypes: string, partPath: string): boolean {
  const wanted = `/${partPath}`
  for (const match of contentTypes.matchAll(PART_NAME)) {
    if (match[2] === wanted) return true
  }
  return false
}

export function creationIdExtXml(): string {
  return (
    '<a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">' +
    `<a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{${globalThis.crypto.randomUUID().toUpperCase()}}"/>` +
    '</a:ext>'
  )
}

export function creationIdXml(): string {
  return `<a:extLst>${creationIdExtXml()}</a:extLst>`
}

const DEFAULT_TAG = /<Default\b[^>]*\/?>/g

export function hasDefaultFor(ct: string, ext: string): boolean {
  const re = new RegExp(`\\bExtension\\s*=\\s*(["'])${ext}\\1`)
  for (const tag of ct.matchAll(DEFAULT_TAG)) if (re.test(tag[0])) return true
  return false
}
