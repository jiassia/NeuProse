import { Extension } from '@tiptap/core'
import { moveSelectedBlocks, uiOp } from './ops'

export const BlockKeymap = Extension.create({
  name: 'blockKeymap',

  addKeyboardShortcuts() {
    return {
      'Mod-d': () => uiOp(this.editor, { op: 'duplicateBlocks', target: 'selection' }),
      'Mod-D': () => uiOp(this.editor, { op: 'duplicateBlocks', target: 'selection' }),
      'Mod-Shift-Backspace': () => uiOp(this.editor, { op: 'deleteBlocks', target: 'selection' }),
      'Mod-Shift-ArrowUp': () => moveSelectedBlocks(this.editor, -1),
      'Mod-Shift-ArrowDown': () => moveSelectedBlocks(this.editor, 1),
      'Mod-k': () => {
        const editor = this.editor
        if (editor.isActive('link')) {
          return uiOp(editor, { op: 'setLink', target: 'selection', href: null })
        }
        const href = window.prompt('URL:')
        if (!href?.trim()) return true
        return uiOp(editor, { op: 'setLink', target: 'selection', href: href.trim() })
      },
    }
  },
})
