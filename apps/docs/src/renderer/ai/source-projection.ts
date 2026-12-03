import type { Editor, JSONContent } from '@tiptap/core'
import { redactNode, type RedactableNode } from './redact-view'
import { placeholderSource } from './redact'

export function docsSourceBody(editor: Editor): unknown {
  const model = redactNode(editor.getJSON() as RedactableNode) as JSONContent
  return sanitizeSourceValue(model)
}

export function sanitizeSourceValue(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(sanitizeSourceValue)
  if (!value || typeof value !== 'object') return value
  const source = value as Record<string, unknown>
  if (typeof source.rawRPr === 'string' && /<go:redact\b/.test(source.rawRPr)) {
    const label = /<go:redact\b[^>]*\bw:label="([^"]*)"/.exec(source.rawRPr)?.[1] ?? 'private'
    return { text: placeholderSource(label) }
  }
  const containsWithheldRuns = JSON.stringify(source).includes('<go:redact')
  const result: Record<string, unknown> = {}
  for (const [key, item] of Object.entries(source)) {
    if (
      /xml|rpr|dataurl|base64|partpath|workbookpath|mediahash/i.test(key) ||
      ['imageReplace', 'genImage', 'newPictures', 'image'].includes(key)
    )
      continue
    if (containsWithheldRuns && (key === 'previewText' || key === 'text')) continue
    result[key] = sanitizeSourceValue(item)
  }
  return result
}
