import { deleteSelectedVertex } from './edit-points-actions'
import type { FontSizeStep } from '@neuprose/pptx-ops/font-size'
import type { ActionCtx, EditingState } from './action-context'
import type { EditTransformMultiOp } from '../shared/ipc'
import { FIT_WIDTH, NUDGE_STEP_PX } from './app-constants'
import { isConnectorNode, isEditableText } from './konva-adapter'
import * as clipboardActions from './clipboard-actions'
import * as arrangeActions from './arrange-actions'
import * as slideActions from './slide-actions'
import * as showActions from './show-actions'
import * as styleActions from './style-actions'
import { flushActiveEdit } from './file-actions'
import { shouldRouteHistoryToDeck } from './undo-routing'
import { rangeSelection } from '../shared/slide-selection'
import { nextPreset, prevPreset } from './zoom-steps'

function inTextField(): boolean {
  const el = document.activeElement as HTMLElement | null
  return !!el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.isContentEditable)
}

function inEditorOverlay(): boolean {
  return !!document.activeElement?.closest('.slide-text-editor')
}

const ALIGN_KEYS: Record<string, 'left' | 'center' | 'right' | 'justify'> = {
  l: 'left',
  e: 'center',
  r: 'right',
  j: 'justify',
}

const TOGGLE_KEYS: Record<string, 'bold' | 'italic' | 'underline'> = {
  b: 'bold',
  i: 'italic',
  u: 'underline',
}

function fontSizeStepFor(e: KeyboardEvent): FontSizeStep | null {
  if (!e.shiftKey) {
    if (e.key === ']') return { dir: 1, mode: 'point' }
    if (e.key === '[') return { dir: -1, mode: 'point' }
    return null
  }
  if (e.key === '>' || e.key === '.') return { dir: 1, mode: 'ladder' }
  if (e.key === '<' || e.key === ',') return { dir: -1, mode: 'ladder' }
  return null
}

export function slideRailHasFocus(): boolean {
  return !!document.activeElement?.closest('.slide-list, .outline-pane, .sorter-view')
}

function editEntry(e: KeyboardEvent, ctx: ActionCtx): Partial<EditingState> | null {
  if (e.metaKey || e.ctrlKey || e.altKey) return null
  if (e.key.length === 1) return { replaceWith: e.key }
  if (e.key !== 'Enter' && e.key !== 'F2') return null
  if (e.shiftKey || e.defaultPrevented || ctx.masterItems || ctx.viewMode === 'reading') return null
  return e.key === 'F2' ? { selectAll: true } : {}
}

function resizeBy(size: number, dir: number): number {
  return dir > 0
    ? size + NUDGE_STEP_PX
    : Math.max(Math.min(size, NUDGE_STEP_PX), size - NUDGE_STEP_PX)
}

export function handleGlobalKeydown(
  ctx: ActionCtx,
  e: KeyboardEvent,
  platform = navigator.platform,
): void {
  if (ctx.slideShow || ctx.presenter) return
  const mod = e.metaKey || e.ctrlKey
  const inField = inTextField()
  const { editing, selectedIds, slide } = ctx

  if (e.key === 'F5' && !mod) {
    e.preventDefault()
    showActions.startSlideShow(ctx, !e.shiftKey)
    return
  }

  if (
    /mac/i.test(platform) &&
    e.metaKey &&
    !e.ctrlKey &&
    !e.altKey &&
    !e.shiftKey &&
    e.key === 'Enter'
  ) {
    if (e.defaultPrevented || editing || inField || ctx.cropTarget) return
    e.preventDefault()
    showActions.startSlideShow(ctx, false)
    return
  }

  const mac = /mac/i.test(platform)
  if (
    mod &&
    !e.altKey &&
    ((!mac && !e.shiftKey && (e.key === 'm' || e.key === 'M')) ||
      (mac && e.metaKey && e.shiftKey && (e.key === 'n' || e.key === 'N')))
  ) {
    if (e.defaultPrevented || ctx.viewMode === 'reading' || ctx.masterItems || ctx.cropTarget)
      return
    e.preventDefault()
    void flushActiveEdit(ctx)
      .then(() => ctx.flushNotes())
      .then(() => slideActions.addSlide(ctx))
    return
  }

  if (mod && !e.altKey && (e.key === 'z' || e.key === 'Z')) {
    if (editing || (inField && !shouldRouteHistoryToDeck(e.target as HTMLElement))) return
    e.preventDefault()
    void (e.shiftKey ? ctx.redo() : ctx.undo())
    return
  }
  if (mod && !e.altKey && (e.key === 'y' || e.key === 'Y')) {
    if (editing || (inField && !shouldRouteHistoryToDeck(e.target as HTMLElement))) return
    e.preventDefault()
    void ctx.redo()
    return
  }

  if (mod && !e.altKey && (e.key === 'f' || e.key === 'F')) {
    if (editing) return
    e.preventDefault()
    ctx.setFindOpen(true)
    return
  }

  if (mod && !e.altKey && !e.shiftKey && (e.key === 'p' || e.key === 'P')) {
    if (editing || inField) return
    e.preventDefault()
    ctx.setPrintDlgOpen(true)
    return
  }

  if (
    mod &&
    !e.altKey &&
    !e.defaultPrevented &&
    !ctx.masterItems &&
    ctx.viewMode !== 'reading' &&
    !ctx.cropTarget
  ) {
    const inEditor = !!(editing || ctx.editingCell) && inEditorOverlay()
    if (inEditor || (!inField && selectedIds.length > 0)) {
      const lower = e.key.toLowerCase()
      const align = e.shiftKey ? undefined : ALIGN_KEYS[lower]
      if (align) {
        e.preventDefault()
        styleActions.onAlign(ctx, align)
        return
      }
      const step = fontSizeStepFor(e)
      if (step) {
        e.preventDefault()
        styleActions.onFontSizeStep(ctx, step)
        return
      }
      const toggle = e.shiftKey ? undefined : TOGGLE_KEYS[lower]
      if (toggle && !inEditor) {
        e.preventDefault()
        styleActions.onTextToggle(ctx, toggle)
        return
      }
    }
  }

  if (mod && !inField && (e.key === '=' || e.key === '+')) {
    e.preventDefault()
    ctx.setZoom(nextPreset)
    return
  }
  if (mod && !inField && e.key === '-') {
    e.preventDefault()
    ctx.setZoom(prevPreset)
    return
  }
  if (mod && !inField && e.key === '0') {
    e.preventDefault()
    ctx.setZoom(1)
    return
  }
  if (editing || inField) return

  if (mod && !e.altKey && !e.shiftKey && ['c', 'C', 'x', 'X'].includes(e.key)) {
    const sel = window.getSelection()
    if (sel && !sel.isCollapsed) return
  }

  if (e.key === 'Escape' && ctx.overlayOpen) return

  if (e.key === 'Escape' && ctx.inkTool !== 'select') {
    e.preventDefault()
    ctx.setInkTool('select')
    return
  }

  if (e.key === 'Escape' && ctx.brushMode) {
    e.preventDefault()
    ctx.setBrushMode(null)
    ctx.setStatus('')
    return
  }
  if (e.key === 'Escape' && ctx.editPointsTarget) {
    e.preventDefault()
    ctx.setEditPointsTarget(null)
    return
  }

  if ((e.key === 'Delete' || e.key === 'Backspace') && ctx.editPointsTarget?.vertex != null) {
    e.preventDefault()
    deleteSelectedVertex(ctx)
    return
  }

  if (mod && !e.altKey && (e.key === 'v' || e.key === 'V')) {
    if (e.shiftKey) {

      e.preventDefault()
      void clipboardActions.pasteFormat(ctx)
      return
    }
    e.preventDefault()
    void clipboardActions.pasteClipboard(ctx)
    return
  }

  if (e.key === 'Escape' && ctx.enteredGroupId) {
    e.preventDefault()
    ctx.setSelectedIds([ctx.enteredGroupId])
    ctx.setEnteredGroupId(null)
    return
  }

  if (e.key === 'Escape' && selectedIds.length > 0) {
    e.preventDefault()
    ctx.setSelectedIds([])
    return
  }

  if (selectedIds.length === 1 && document.activeElement === document.body) {
    const entry = editEntry(e, ctx)
    const ctx0 = entry && ctx.findNodeCtx(selectedIds[0]!)
    const n0 = ctx0?.node
    if (entry && n0 && isEditableText(n0)) {
      e.preventDefault()
      ctx.setEditing({
        sourceId: n0.sourceId,
        ...entry,
        ...(ctx0.groupId ? { groupId: ctx0.groupId } : {}),
      })
      return
    }
  }

  if (e.key === 'Tab' && !mod && !e.altKey && document.activeElement === document.body) {
    const ids = (slide?.nodes ?? [])
      .filter((n) => !n.decoration && n.type !== 'placeholder-chip')
      .map((n) => n.sourceId)
    if (ids.length) {
      e.preventDefault()
      const cur = selectedIds.length ? ids.indexOf(selectedIds[selectedIds.length - 1]!) : -1
      const next =
        cur < 0
          ? e.shiftKey
            ? ids.length - 1
            : 0
          : e.shiftKey
            ? (cur - 1 + ids.length) % ids.length
            : (cur + 1) % ids.length
      ctx.setSelectedIds([ids[next]!])
    }
    return
  }

  if (mod && !e.altKey && (e.key === 'a' || e.key === 'A')) {
    e.preventDefault()
    if (slideRailHasFocus() && ctx.slides.length > 0) {
      ctx.setSelectedSlides(rangeSelection(0, ctx.slides.length - 1))
      return
    }
    const ids = (slide?.nodes ?? [])
      .filter((n) => !n.decoration && !n.background && n.type !== 'placeholder-chip')
      .map((n) => n.sourceId)
    if (ids.length) ctx.setSelectedIds(ids)
    return
  }

  if (selectedIds.length === 0) {
    const railFocus = slideRailHasFocus()
    if (
      !mod &&
      !e.altKey &&
      !e.defaultPrevented &&
      !ctx.masterItems &&
      ctx.slides.length > 0 &&
      (railFocus || document.activeElement === document.body) &&
      (e.key === 'ArrowUp' || e.key === 'ArrowDown' || e.key === 'PageUp' || e.key === 'PageDown')
    ) {
      e.preventDefault()
      const delta = e.key === 'ArrowUp' || e.key === 'PageUp' ? -1 : 1
      const next = Math.max(0, Math.min(ctx.current + delta, ctx.slides.length - 1))
      ctx.setCurrent(next)
      ctx.setSelectedSlides([next])
      return
    }

    if (!railFocus) return

    if (
      !mod &&
      !e.altKey &&
      !e.defaultPrevented &&
      !ctx.masterItems &&
      ctx.slides.length > 0 &&
      (e.key === 'Home' || e.key === 'End')
    ) {
      e.preventDefault()
      const edge = e.key === 'Home' ? 0 : ctx.slides.length - 1
      if (e.shiftKey) {
        ctx.setSelectedSlides(rangeSelection(ctx.current, edge))
      } else {
        ctx.setCurrent(edge)
        ctx.setSelectedSlides([edge])
      }
      return
    }

    if (
      !mod &&
      !e.altKey &&
      !e.defaultPrevented &&
      !ctx.masterItems &&
      ctx.inkTool === 'select' &&
      ctx.viewMode !== 'reading' &&
      ctx.slides.length > 0 &&
      (window.getSelection()?.isCollapsed ?? true) &&
      (e.key === 'Delete' || e.key === 'Backspace')
    ) {
      e.preventDefault()
      void slideActions.deleteSlides(ctx, ctx.selectedSlides)
      return
    }
    if (mod && !e.altKey && !e.shiftKey && (e.key === 'c' || e.key === 'C')) {
      e.preventDefault()
      void clipboardActions.copySlides(ctx, ctx.selectedSlides)
    } else if (mod && !e.altKey && !e.shiftKey && (e.key === 'x' || e.key === 'X')) {
      e.preventDefault()
      void slideActions.cutSlides(ctx, ctx.selectedSlides)
    }
    return
  }
  if (mod && !e.altKey && (e.key === 'c' || e.key === 'C')) {
    if (e.shiftKey) {

      e.preventDefault()
      clipboardActions.copyFormat(ctx)
      return
    }
    e.preventDefault()
    void clipboardActions.copySelected(ctx)
    return
  }
  if (mod && !e.altKey && (e.key === 'x' || e.key === 'X')) {
    e.preventDefault()
    void clipboardActions.cutSelected(ctx)
    return
  }

  if (mod && !e.altKey && (e.key === 'd' || e.key === 'D')) {
    e.preventDefault()
    void clipboardActions.duplicateSelected(ctx, selectedIds)
    return
  }

  if (mod && !e.altKey && (e.key === 'g' || e.key === 'G')) {
    e.preventDefault()
    if (e.shiftKey) void arrangeActions.ungroupSelected(ctx)
    else void arrangeActions.groupSelected(ctx)
    return
  }
  if (e.key === 'Delete' || e.key === 'Backspace') {
    e.preventDefault()
    void clipboardActions.deleteSelected(ctx)
    return
  }
  if (e.altKey) return
  let ux = 0
  let uy = 0
  if (e.key === 'ArrowLeft') ux = -1
  else if (e.key === 'ArrowRight') ux = 1
  else if (e.key === 'ArrowUp') uy = -1
  else if (e.key === 'ArrowDown') uy = 1
  else return
  e.preventDefault()

  const step = mod ? 1 / (ctx.zoom || 1) : NUDGE_STEP_PX
  const items: EditTransformMultiOp['items'] = []
  for (const id of selectedIds) {
    const nodeCtx = ctx.findNodeCtx(id)
    if (!nodeCtx) continue
    const b = nodeCtx.node.box
    const box = { x: b.x, y: b.y, w: b.w, h: b.h, rotationDeg: b.rotationDeg }
    if (e.shiftKey && !mod) {
      if (isConnectorNode(nodeCtx.node)) continue
      if (ux) {
        box.w = resizeBy(b.w, ux)
        box.x = b.x + (b.w - box.w) / 2
      } else {
        box.h = resizeBy(b.h, -uy)
        box.y = b.y + (b.h - box.h) / 2
      }
    } else {
      box.x = b.x + ux * step
      box.y = b.y + uy * step
    }
    items.push({
      sourceId: id,
      xPx: box.x,
      yPx: box.y,
      wPx: box.w,
      hPx: box.h,
      rotationDeg: box.rotationDeg,
      ...(nodeCtx.groupId ? { groupId: nodeCtx.groupId } : {}),
    })
  }
  void commitTransforms(ctx, items)
}

async function commitTransforms(
  ctx: ActionCtx,
  items: EditTransformMultiOp['items'],
): Promise<void> {
  if (!items.length) return
  if (items.length === 1) {
    const it = items[0]!
    await ctx.onTransform(
      it.sourceId,
      { x: it.xPx, y: it.yPx, w: it.wPx, h: it.hPx, rotationDeg: it.rotationDeg },
      undefined,
      it.groupId,
    )
    return
  }
  const updated = await window.slidesApi.editTransformMulti({
    slideIndex: ctx.current,
    fitWidthPx: FIT_WIDTH,
    items,
  })
  if (updated) ctx.applySlide(ctx.current, updated)
}
