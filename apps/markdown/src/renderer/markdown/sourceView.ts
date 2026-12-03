import type { Editor } from '@tiptap/core'
import { parseDocText, stripLegacyFencedDivs, type DocEnvelope } from './docText'
import { buildSourceMap, type SourceMap } from './sourceSplice'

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
