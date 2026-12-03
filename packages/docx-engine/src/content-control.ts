export const CONTENT_CONTROL_LOCKS = [
  'none',
  'sdtLocked',
  'contentLocked',
  'sdtContentLocked',
] as const

export type ContentControlLock = (typeof CONTENT_CONTROL_LOCKS)[number]

export interface ContentControlSpec {

  tag?: string

  title?: string

  lock?: ContentControlLock

  id?: string
}

export function isContentControlLock(value: unknown): value is ContentControlLock {
  return typeof value === 'string' && (CONTENT_CONTROL_LOCKS as readonly string[]).includes(value)
}

export interface ContentControlShell {

  openXml: string

  closeXml: string
}

const escapeAttr = (value: string): string =>
  value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

export function buildContentControlXml(spec: ContentControlSpec): ContentControlShell {
  const pr: string[] = []
  if (spec.title) pr.push(`<w:alias w:val="${escapeAttr(spec.title)}"/>`)
  if (spec.tag) pr.push(`<w:tag w:val="${escapeAttr(spec.tag)}"/>`)
  if (spec.id) pr.push(`<w:id w:val="${escapeAttr(spec.id)}"/>`)
  if (spec.lock && spec.lock !== 'none') pr.push(`<w:lock w:val="${spec.lock}"/>`)
  pr.push('<w:richText/>')
  return {
    openXml: `<w:sdt><w:sdtPr>${pr.join('')}</w:sdtPr><w:sdtContent>`,
    closeXml: '</w:sdtContent></w:sdt>',
  }
}

export function nextContentControlId(documentXml: string): number {
  let max = 0
  for (const m of documentXml.matchAll(/<w:sdtPr>([\s\S]*?)<\/w:sdtPr>/g)) {
    const id = /<w:id[^>]*\bw:val=(?:"(\d+)"|'(\d+)')/.exec(m[1] ?? '')
    const value = Number(id?.[1] ?? id?.[2] ?? 0)
    if (Number.isFinite(value)) max = Math.max(max, value)
  }
  return max + 1
}
