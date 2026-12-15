import { normalizeLang } from '@neuprose/i18n'
import type { EditorView } from '@tiptap/pm/view'
import { tV3Panel } from '../v3/i18n/strings-panel'
import type { AiReviewState } from './review'
import { positionReview } from './position'

type Decision = 'keep' | 'revert'

export function reviewControls(view: EditorView, state: AiReviewState,
  decide: (action: Decision, index?: number) => void): () => void {
  const owner = view.dom.ownerDocument
  const lang = normalizeLang(owner.documentElement.lang || 'zh')
  const count = state.changes.length
  const label = tV3Panel(lang, count === 1 ? 'reviewOne' : 'reviewCount', { count })
  const group = (name: string) => {
    const bar = owner.createElement('div')
    bar.className = name
    bar.setAttribute('role', 'group')
    bar.setAttribute('aria-label', label)
    owner.body.append(bar)
    return bar
  }
  let active = 0
  const button = (bar: HTMLElement, action: Decision, title: string, single = false) => {
    const el = owner.createElement('button')
    el.type = 'button'
    el.className = 'ai-review-btn is-' + action
    el.dataset.action = action
    el.disabled = state.runActive
    const svg = owner.createElementNS('http://www.w3.org/2000/svg', 'svg')
    svg.setAttribute('viewBox', '0 0 16 16')
    svg.setAttribute('aria-hidden', 'true')
    const path = owner.createElementNS(svg.namespaceURI, 'path')
    path.setAttribute('d', action === 'keep' ? 'M3 8.5 6.4 12 13 4.5' : 'M4 4 12 12 M12 4 4 12')
    svg.append(path)
    el.append(svg, title)
    el.onmousedown = event => event.preventDefault()
    el.onclick = event => {
      if (event.detail <= 1) decide(action, single ? active : undefined)
    }
    bar.append(el)
  }
  const bar = group('ai-review-toolbar')
  const status = owner.createElement('span')
  status.className = 'ai-review-count'
  status.textContent = label
  bar.append(status)
  button(bar, 'keep', tV3Panel(lang, 'reviewAllKeep'))
  button(bar, 'revert', tV3Panel(lang, 'reviewAllRevert'))
  const local = state.changes[0]?.paragraph ? group('ai-review-capsule') : undefined
  if (local) {
    button(local, 'keep', tV3Panel(lang, 'reviewKeep'), true)
    button(local, 'revert', tV3Panel(lang, 'reviewRevert'), true)
  }
  const stop = positionReview(view, bar, local, index => { active = index })
  return () => {
    stop()
    bar.remove()
    local?.remove()
  }
}
