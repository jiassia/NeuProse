import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { parseDocText, stripLegacyFencedDivs } from './docText'

export interface VisualSourcePosition {
  source: string
  body: string
  bodyOffset: number
  rawOffset: number
  position: number
}

function parsedDoc(editor: Editor, body: string): PmNode | null {
  try {
    return editor.schema.nodeFromJSON(editor.markdown!.parse(body))
  } catch {
    return null
  }
}

function rawOffsetForBody(source: string, bodyOffset: number): number {
  const envelope = parseDocText(source)
  const normalOffset = envelope.frontmatter.length + bodyOffset
  const withoutBom = source.startsWith('\uFEFF') ? source.slice(1) : source
  let normalized = 0
  let raw = 0
  while (normalized < normalOffset && raw < withoutBom.length) {
    if (withoutBom[raw] === '\r' && withoutBom[raw + 1] === '\n') raw++
    raw++
    normalized++
  }
  return raw + Number(source.startsWith('\uFEFF'))
}

/** Locate a cursor only when a trial insertion reproduces the exact ProseMirror document. */
export function mapVisualSourcePosition(editor: Editor, source: string): VisualSourcePosition | null {
  const state = editor.state
  if (!editor.markdown || !state.selection.empty) return null
  const { $from } = state.selection
  const parent = $from.parent
  if (!parent.isTextblock || !parent.textContent || parent.content.content.some(node => !node.isText)) return null
  const envelope = parseDocText(source)
  if (stripLegacyFencedDivs(envelope.body) !== envelope.body) return null
  const original = parsedDoc(editor, envelope.body)
  if (!original?.eq(state.doc)) return null
  const needle = parent.textContent
  const probe = 'NeuProseInlineProbe314159'
  if (source.includes(probe)) return null
  const expected = state.tr.insertText(probe, $from.pos, $from.pos).doc
  let start = -1
  let matches = 0
  let found = -1
  while ((start = envelope.body.indexOf(needle, start + 1)) >= 0) {
    if (++matches > 64) return null
    const offset = start + $from.parentOffset
    const next = envelope.body.slice(0, offset) + probe + envelope.body.slice(offset)
    if (parsedDoc(editor, next)?.eq(expected)) {
      if (found >= 0) return null
      found = offset
    }
  }
  if (found < 0) return null
  return { source, body: envelope.body, bodyOffset: found, rawOffset: rawOffsetForBody(source, found), position: $from.pos }
}

/** Refuse insertions whose Markdown parse would change anything beyond the native text transaction. */
export function applyVisualSourceInsertion(editor: Editor, mapping: VisualSourcePosition, text: string): string | null {
  const state = editor.state
  if (!state.selection.empty || state.selection.from !== mapping.position) return null
  const expected = state.tr.insertText(text, mapping.position, mapping.position).doc
  const body = mapping.body.slice(0, mapping.bodyOffset) + text + mapping.body.slice(mapping.bodyOffset)
  if (!parsedDoc(editor, body)?.eq(expected)) return null
  const eol = parseDocText(mapping.source).eol
  const rawText = eol === '\r\n' ? text.replace(/\n/g, '\r\n') : text
  return mapping.source.slice(0, mapping.rawOffset) + rawText + mapping.source.slice(mapping.rawOffset)
}
