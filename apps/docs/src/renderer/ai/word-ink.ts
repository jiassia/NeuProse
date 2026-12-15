import type { Editor } from '@tiptap/core'
import type { Transaction } from '@tiptap/pm/state'
import { AI_REVIEW_KEY, diffRange, type AiReviewCommand } from '@neuprose/ui/ai-review'

// Animate the existing page, never a second document or a sequence of edits.
// A single pass is bounded even when the writer delivers an entire manuscript.
const MAX_PARAGRAPHS = 16
const MAX_DURATION = 1650
const MAX_STROKE = 545
const mask = {
  maskImage: 'linear-gradient(110deg, black 32%, transparent 66%)',
  maskSize: '300% 100%',
  maskRepeat: 'no-repeat',
}

function changedParagraphs(editor: Editor, tr: Transaction, rewrite: boolean) {
  const { doc, before } = tr
  const range = diffRange(before, doc)
  if (!range || range.newFrom >= range.newTo) return []

  const start = doc.resolve(range.newFrom)
  let pos = start.depth ? start.before(1) : range.newFrom
  const end = Math.min(doc.childCount, start.index(0) + MAX_PARAGRAPHS)
  const groups: HTMLElement[][] = []
  for (let i = start.index(0); i < end && pos < range.newTo; i++) {
    const block = doc.child(i)
    const el = editor.view.nodeDOM(pos)
    pos += block.nodeSize
    if (!block.isTextblock || !block.content.size || !(el instanceof HTMLElement)) continue
    // The old wording, pagination gaps and running headers stay fully visible.
    if (rewrite || el.querySelector('.page-gap, .page-float-host, img, svg')) {
      const runs = el.querySelectorAll<HTMLElement>(rewrite ? '.ai-compare-added:not(.is-node)' : '.ai-new-text')
      if (runs.length && runs.length <= 12) groups.push(Array.from(runs))
    } else {
      groups.push([el])
    }
  }
  return groups
}

export function installWordInk(editor: Editor) {
  const root = editor.view.dom
  const motion = window.matchMedia?.('screen and (prefers-reduced-motion: no-preference)')
  if (!motion || !root.animate) return
  const active = new Set<Animation>()
  const finish = () => {
    for (const animation of active) animation.cancel()
    active.clear()
  }
  const render = ({ transaction: tr }: { transaction: Transaction }) => {
    const command = tr.getMeta(AI_REVIEW_KEY) as AiReviewCommand | undefined
    if (active.size && (tr.docChanged || tr.selectionSet || (command && command.type !== 'set-run-active'))) finish()
    if (!tr.docChanged || command?.type !== 'arm' || !tr.getMeta('docsAgentOperationId')) return
    if (!motion.matches || root.ownerDocument.hidden || editor.view.composing) return
    const groups = changedParagraphs(editor, tr, command.replace)
    if (!groups.length) return
    const durations = groups.map(runs =>
      Math.min(MAX_STROKE, 270 + 5 * runs.reduce((sum, run) => sum + (run.textContent?.length ?? 0), 0)),
    )
    // Overlap adjacent paragraphs. Reserve enough time for the last one.
    const lead = durations.slice(0, -1).reduce((a, b) => a + b, 0)
    const stride = Math.min(0.59, (MAX_DURATION - MAX_STROKE) / Math.max(1, lead))
    let delay = 0
    groups.forEach((runs, index) => {
      const duration = durations[index]!
      for (const el of runs) {
        const animation = el.animate([
          { ...mask, maskPosition: '100% 0' },
          { ...mask, maskPosition: '0% 0' },
        ], { id: 'docs-agent-ink', delay, duration, fill: 'backwards', easing: 'cubic-bezier(.3,.08,.22,1)' })
        active.add(animation)
        animation.onfinish = () => active.delete(animation)
      }
      delay += duration * stride
    })
  }
  editor.on('transaction', render)
  root.addEventListener('pointerdown', finish, true)
  root.addEventListener('keydown', finish, true)
  window.addEventListener('beforeprint', finish)
  motion.addEventListener?.('change', finish)
  return () => {
    finish()
    editor.off('transaction', render)
    root.removeEventListener('pointerdown', finish, true)
    root.removeEventListener('keydown', finish, true)
    window.removeEventListener('beforeprint', finish)
    motion.removeEventListener?.('change', finish)
  }
}
