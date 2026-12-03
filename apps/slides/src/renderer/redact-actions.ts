import type { ActionCtx } from './action-context'
import type { PictureRenderNode } from '@neuprose/pptx-render'
import { mediaLabelOf, sanitizeLabel } from './ai/redact'
import { applySelectionRedaction, saveEditSelection, selectionRedaction } from './TextEditOverlay'

function pictureAt(ctx: ActionCtx, sourceId: string): PictureRenderNode | null {
  const node = ctx.findNodeCtx(sourceId)?.node
  return node?.type === 'picture' ? node : null
}

export async function toggleElementRedaction(ctx: ActionCtx, sourceId: string): Promise<void> {
  const pic = pictureAt(ctx, sourceId)
  if (!pic) return
  if (mediaLabelOf({ redact: pic.redact }) !== null) {
    await applyElementRedaction(ctx, sourceId, null)
    return
  }
  ctx.setRedactDialog({ sourceId, run: false, seed: pic.name ?? '' })
}

export function openTextRedaction(ctx: ActionCtx): void {
  if (!ctx.editing && !ctx.editingCell) return
  if (selectionRedaction() !== null) {
    applySelectionRedaction(null)
    return
  }

  saveEditSelection()
  ctx.setRedactDialog({ sourceId: null, run: true, seed: selectedText() })
}

export async function applyRedaction(ctx: ActionCtx, label: string | null): Promise<void> {
  const target = ctx.redactDialog
  if (!target) return
  const clean = label === null ? null : sanitizeLabel(label)
  if (target.run) {

    applySelectionRedaction(clean)
    ctx.setRedactDialog(null)
    return
  }
  ctx.setRedactDialog(null)
  if (!target.sourceId) return
  await applyElementRedaction(ctx, target.sourceId, clean)
}

async function applyElementRedaction(
  ctx: ActionCtx,
  sourceId: string,
  label: string | null,
): Promise<void> {
  const result = await window.slidesApi.applyTxn({
    ops: [{ op: 'setRedaction', target: { slide: ctx.current, el: sourceId }, label }],
  })
  if (!result?.applied) {

    const reason = result?.failures?.[0]?.error
    if (reason) ctx.setStatus(reason)
    return
  }

  if (result.slides) {
    ctx.applyDeck(result.slides, Math.max(0, Math.min(ctx.current, result.slides.length - 1)))
  }
}

function selectedText(): string {
  const sel = window.getSelection()
  if (!sel?.rangeCount) return ''
  return sel.getRangeAt(0).toString().trim().slice(0, 24)
}
