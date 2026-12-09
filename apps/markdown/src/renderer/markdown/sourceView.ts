import type { Editor } from '@tiptap/core'
import { parseDocText, stripLegacyFencedDivs, type DocEnvelope } from './docText'
import { buildSourceMap, type SourceMap } from './sourceSplice'

import { writeSourceText, type SourceTextFormat } from '../../shared/source-text'

export function readEditorSource(
  plain: { text: string; format: SourceTextFormat; exact?: { normalized: string; raw: string } | null } | null,
  pending: string | null, visual: () => string | null | undefined,
): string {
  if (plain) return plain.exact?.normalized === plain.text ? plain.exact.raw : writeSourceText(plain.text, plain.format)
  return pending ?? visual() ?? ''
}

export interface AppliedSource {

  envelope: DocEnvelope

  sourceMap: SourceMap | null
}

export function applySourceText(editor: Editor, text: string): AppliedSource {
  const envelope = parseDocText(text)
  const body = stripLegacyFencedDivs(envelope.body)
  editor.chain().setMeta('addToHistory', false).setContent(body, { contentType: 'markdown' }).run()
  return { envelope, sourceMap: buildSourceMap(editor, editor.state.doc, body) }
}

// A successful disk write acknowledges the captured text, not later edits.
export async function saveBeforeClose(
  revision: () => number, hasUnsaved: () => boolean, save: () => Promise<boolean>,
): Promise<boolean> {
  if (!hasUnsaved()) return true
  const captured = revision()
  return (await save()) && revision() === captured && !hasUnsaved()
}
