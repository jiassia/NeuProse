import type { Editor } from '@tiptap/core'
import type { Node as PMNode } from '@tiptap/pm/model'

const WORD_CHAR = /[\p{L}\p{N}\p{M}'’_-]/u

const isWordChar = (ch: string | undefined) => ch !== undefined && WORD_CHAR.test(ch)

export function misspelledRangeAt(
  doc: PMNode,
  pos: number,
  word: string,
): { from: number; to: number } | null {
  if (!word || pos < 0 || pos > doc.content.size) return null
  const $pos = doc.resolve(pos)
  const parent = $pos.parent
  if (!parent.isTextblock) return null
  const start = $pos.start()

  const text = parent.textBetween(0, parent.content.size, undefined, '￼')
  const offset = pos - start
  let best: { from: number; to: number } | null = null
  let bestDist = Infinity
  let idx = text.indexOf(word)
  while (idx !== -1) {
    const end = idx + word.length
    if (!isWordChar(text[idx - 1]) && !isWordChar(text[end])) {
      const dist = offset < idx ? idx - offset : offset > end ? offset - end : 0
      if (dist < bestDist) {
        bestDist = dist
        best = { from: start + idx, to: start + end }
      }
    }
    idx = text.indexOf(word, idx + 1)
  }
  return best && bestDist <= 1 ? best : null
}

export function replaceMisspelledWord(
  editor: Editor,
  pos: number,
  word: string,
  replacement: string,
): boolean {
  const range = misspelledRangeAt(editor.state.doc, pos, word)
  if (!range) return false
  return editor
    .chain()
    .focus()
    .command(({ tr }) => {
      tr.insertText(replacement, range.from, range.to)
      return true
    })
    .run()
}

const BLINK_REPLACE_GRACE_MS = 1500

export function applySpellingSuggestion(
  editor: Editor,
  pos: number | null,
  word: string,
  replacement: string,
  blinkReplace?: (replacement: string) => Promise<void>,
): void {
  const range = pos != null ? misspelledRangeAt(editor.state.doc, pos, word) : null
  const fallback = () => {
    if (range) replaceMisspelledWord(editor, range.from, word, replacement)
  }
  if (!blinkReplace) return fallback()

  if (range) editor.commands.setTextSelection(range)
  else if (!editor.state.selection.empty) return
  const before = editor.state.doc
  editor.view.focus()
  let settled = false
  const finish = (landed: boolean) => {
    if (settled) return
    settled = true
    editor.off('transaction', onTransaction)
    clearTimeout(timer)
    if (!landed && !editor.isDestroyed) fallback()
  }
  const onTransaction = () => {
    if (editor.state.doc !== before) finish(true)
  }
  editor.on('transaction', onTransaction)
  const timer = setTimeout(
    () => finish(editor.isDestroyed || editor.state.doc !== before),
    BLINK_REPLACE_GRACE_MS,
  )
  void blinkReplace(replacement).catch(() => finish(false))
}
