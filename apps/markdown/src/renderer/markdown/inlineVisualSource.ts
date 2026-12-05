import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { EditorState, TextSelection, type Transaction } from '@tiptap/pm/state'
import { ReplaceStep } from '@tiptap/pm/transform'
import { parseDocText, stripLegacyFencedDivs } from './docText'

export interface VisualSourcePosition {
  source: string
  body: string
  bodyOffset: number
  rawOffset: number
  position: number
}

function matchesSource(editor: Editor, body: string, expected: PmNode): boolean {
  try {
    const parsed = editor.schema.nodeFromJSON(editor.markdown!.parse(body))
    if (parsed.eq(expected)) return true
    const trailing = expected.lastChild
    // The editor adds an empty paragraph after blocks such as code fences.
    // Match that editor-only node without adding it to the raw Markdown.
    return !!trailing && trailing.type.name === 'paragraph' && trailing.content.size === 0 &&
      parsed.copy(parsed.content.append(expected.content.cut(expected.content.size - trailing.nodeSize))).eq(expected)
  } catch {
    return false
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
export function mapVisualSourcePosition(editor: Editor, source: string, state = editor.state): VisualSourcePosition | null {
  if (!editor.markdown || !state.selection.empty) return null
  const { $from } = state.selection
  const parent = $from.parent
  if (!parent.isTextblock || !parent.textContent || parent.content.content.some(node => !node.isText)) return null
  const envelope = parseDocText(source)
  if (stripLegacyFencedDivs(envelope.body) !== envelope.body) return null
  if (!matchesSource(editor, envelope.body, state.doc)) return null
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
    if (matchesSource(editor, next, expected)) {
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
  return insertSourceText(editor, mapping, text, expected)
}

/** Preserve original markup for a text edit within one source-mapped block. */
export function preserveVisualTypingSource(editor: Editor, source: string, transaction: Transaction): string | null {
  if (transaction.steps.length !== 1) return null
  const step = transaction.steps[0]
  if (!(step instanceof ReplaceStep) || step.slice.openStart || step.slice.openEnd ||
      step.slice.content.childCount > 1 || (step.slice.content.childCount && !step.slice.content.firstChild?.isText)) return null
  const caret = transaction.before.resolve(step.from)
  if (!caret.parent.isTextblock || !caret.sameParent(transaction.before.resolve(step.to))) return null
  const state = EditorState.create({ doc: transaction.before, selection: TextSelection.create(transaction.before, step.from) })
  const mapping = mapVisualSourcePosition(editor, source, state)
  return mapping ? insertSourceText(editor, mapping, step.slice.content.firstChild?.text ?? '', transaction.doc, step.to - step.from) : null
}

function insertSourceText(editor: Editor, mapping: VisualSourcePosition, text: string, expected: PmNode, removed = 0): string | null {
  const end = mapping.bodyOffset + removed
  const body = mapping.body.slice(0, mapping.bodyOffset) + text + mapping.body.slice(end)
  if (!matchesSource(editor, body, expected)) return null
  const eol = parseDocText(mapping.source).eol
  const rawText = eol === '\r\n' ? text.replace(/\n/g, '\r\n') : text
  const rawEnd = removed ? rawOffsetForBody(mapping.source, end) : mapping.rawOffset
  return mapping.source.slice(0, mapping.rawOffset) + rawText + mapping.source.slice(rawEnd)
}
