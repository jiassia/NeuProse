const target = new EventTarget()
const FILES_CHANGED = 'files-changed'

export function notifyFilesChanged(): void {
  target.dispatchEvent(new Event(FILES_CHANGED))
}

export function onFilesChanged(handler: () => void): () => void {
  target.addEventListener(FILES_CHANGED, handler)
  return () => target.removeEventListener(FILES_CHANGED, handler)
}
