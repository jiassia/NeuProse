import type { Editor } from '@tiptap/core'

type Listener = (docChanged: boolean) => void

let active: Editor | null = null
const listeners = new Set<Listener>()

function emit(docChanged: boolean): void {
  for (const fn of listeners) fn(docChanged)
}

export function getActiveSubEditor(): Editor | null {
  if (active?.isDestroyed) active = null
  return active
}

export function setActiveSubEditor(editor: Editor | null): void {
  if (active === editor) return
  active = editor
  emit(false)
}

export function dropActiveSubEditor(editor: Editor): void {
  if (active === editor) {
    active = null
    emit(false)
  }
}

export function notifySubEditorState(docChanged: boolean): void {
  emit(docChanged)
}

export function subscribeSubEditorState(fn: Listener): () => void {
  listeners.add(fn)
  return () => {
    listeners.delete(fn)
  }
}
