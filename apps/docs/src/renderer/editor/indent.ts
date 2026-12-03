import type { Editor } from '@tiptap/core'
import { runUiOps } from '../ai/ops'

export function stepHangingIndent(editor: Editor, delta: 1 | -1): boolean {
  return runUiOps(editor, [{ op: 'stepHangingIndent', target: { scope: 'selection' }, delta }])
}

export function stepParagraphIndent(editor: Editor, delta: 1 | -1): boolean {
  return runUiOps(editor, [{ op: 'stepIndent', target: { scope: 'selection' }, delta }])
}
