import type { Editor } from '@tiptap/core'
import { suggestFileName } from '@neuprose/ui'
import { modelTextOf } from './editor/redact'
import { deriveAutoFileName } from './auto-file-name'

function modelTextOfDocument(editor: Editor): string {
  return modelTextOf(editor.state.doc.toJSON() as never)
}

export async function modelSaveAsName(editor: Editor): Promise<string> {
  return suggestFileName({ content: modelTextOfDocument(editor) })
}

export async function proposedSaveName(
  editor: Editor,
  options: { filePath: string | null; suggestedName?: string; proposedName?: string },
): Promise<string | undefined> {
  if (options.proposedName) return options.proposedName
  if (options.filePath) return undefined
  if (options.suggestedName) return undefined
  return deriveAutoFileName(editor) || undefined
}
