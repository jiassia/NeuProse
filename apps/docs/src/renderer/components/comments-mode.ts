export type CommentsMode = 'contextual' | 'list'

const KEY = 'aidocs.commentsMode'

export function loadCommentsMode(): CommentsMode {
  return localStorage.getItem(KEY) === 'list' ? 'list' : 'contextual'
}

export function saveCommentsMode(mode: CommentsMode): void {
  localStorage.setItem(KEY, mode)
}

export interface CommentsView {

  cards: boolean

  panel: boolean
}

export function commentsView(
  show: boolean,
  mode: CommentsMode,
  cardsPossible: boolean,
  panelOpen: boolean,
): CommentsView {
  if (!show) return { cards: false, panel: false }
  if (mode === 'list') return { cards: false, panel: true }
  return { cards: cardsPossible, panel: panelOpen }
}

export function iconClickTarget(view: CommentsView): 'focus' | 'popup' {
  return view.cards || view.panel ? 'focus' : 'popup'
}
