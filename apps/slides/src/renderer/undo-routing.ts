type UndoTarget = {
  tagName?: string
  isContentEditable?: boolean
  getAttribute?: (name: string) => string | null
} | null

export function isTextUndoTarget(target: UndoTarget): boolean {
  return (
    !!target &&
    (target.tagName === 'INPUT' ||
      target.tagName === 'TEXTAREA' ||
      target.isContentEditable === true)
  )
}

export function shouldRouteHistoryToDeck(target: UndoTarget): boolean {
  return (
    !!target &&
    target.getAttribute?.('data-slides-ai-input') === 'true' &&
    target.getAttribute('data-deck-undo-ready') === 'true'
  )
}
