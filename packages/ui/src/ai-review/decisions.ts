import { Fragment, Slice, type Node as PmNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import type { AiReviewChange, AiReviewState } from './review'

// Only offer independent decisions where block boundaries are stable. A table,
// split paragraph or deletion with open edges must be restored as a unit.
export function paragraphChanges(before: PmNode, after: PmNode): AiReviewChange[] | undefined {
  if (before.childCount !== after.childCount) return
  const changes: AiReviewChange[] = []
  let b = 0
  for (let i = 0; i < before.childCount; i++) {
    const old = before.child(i)
    const next = after.child(i)
    if (!old.eq(next)) {
      if (!old.isTextblock || !next.isTextblock || old.type !== next.type) return
      changes.push({ from: b, to: b + next.nodeSize, before: new Slice(Fragment.from(old), 0, 0), paragraph: true })
    }
    b += next.nodeSize
  }
  return changes.length ? changes : undefined
}

export function restoreDocument(tr: Transaction, doc: PmNode): void {
  if (tr.doc.eq(doc)) return
  const from = tr.doc.content.findDiffStart(doc.content)
  const end = tr.doc.content.findDiffEnd(doc.content)
  if (from != null && end && from <= Math.min(end.a, end.b)) {
    tr.replace(from, end.a, doc.slice(from, end.b))
  }
  if (!tr.doc.eq(doc)) tr.replaceWith(0, tr.doc.content.size, doc.content)
}

// Never roll back accepted changes or edits outside the pending blocks.
function pendingBase(doc: PmNode, changes: readonly AiReviewChange[]): PmNode {
  // Only independent top-level paragraphs can be pending. Build the
  // snapshot in one pass instead of copying the document per change.
  let index = 0
  const blocks: PmNode[] = []
  doc.forEach((node, offset) => {
    const next = changes[index]
    if (next?.from === offset) {
      blocks.push(next.before.content.firstChild!)
      index++
    } else blocks.push(node)
  })
  return doc.copy(Fragment.fromArray(blocks))
}

export function mapPending(state: AiReviewState, tr: Transaction): AiReviewState | undefined {
  if (state.phase !== 'review' || !state.changes[0]?.paragraph) return
  // DOCX save can replace the document to update its internal provenance.
  // Its step map collapses all positions. Revalidate the original boundaries.
  const saved = tr.getMeta('aiReviewRebase') === true
  const changes: AiReviewChange[] = []
  for (const c of state.changes) {
    const from = saved ? c.from : tr.mapping.map(c.from, 1)
    const to = saved ? c.to : tr.mapping.map(c.to, -1)
    if (from >= to || to > tr.doc.content.size || tr.doc.resolve(from).depth !== 0) continue
    const next = tr.doc.nodeAt(from)
    const prev = tr.before.nodeAt(c.from)!
    if (!next || from + next.nodeSize !== to || prev.type !== next.type) continue
    // Save normalizes the run marks as well as paragraph metadata.
    if (saved ? prev.textContent === next.textContent : prev.eq(next)) changes.push({ ...c, from, to })
  }
  if (!changes.length) return
  return { ...state, changes, originalDoc: pendingBase(tr.doc, changes) }
}

export function resolveDecision(state: AiReviewState, tr: Transaction,
  action: 'keep' | 'revert', index?: number): AiReviewState {
  const pending = index === undefined ? [] : state.changes
    .filter((_, i) => i !== index)
    .map(change => ({
      ...change,
      from: tr.mapping.map(change.from, 1),
      to: tr.mapping.map(change.to, -1),
    }))
  return {
    ...state,
    phase: pending.length ? 'review' : 'idle',
    reason: pending.length ? undefined : action,
    originalDoc: pending.length ? pendingBase(tr.doc, pending) : undefined,
    comparing: pending.length > 0 && state.comparing,
    changes: pending,
  }
}
