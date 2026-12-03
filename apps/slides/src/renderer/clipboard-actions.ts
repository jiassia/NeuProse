import type { ActionCtx } from './action-context'
import type { PasteSlideMode, PasteSlideResult } from '../shared/ipc'
import { rangeSelection } from '../shared/slide-selection'
import { mergeSlideUpdate } from '../shared/slide-update'
import { FIT_WIDTH } from './app-constants'
import { renderSlidesToPngBase64 } from './export-render'
import { renderSelectionToPngBase64 } from './selection-image'
import {
  extractBrushFormat,
  computeBrushApply,
  buildEditParagraphsWithFormat,
} from './format-brush'
import { t } from './i18n/locale'

export async function deleteSelected(ctx: ActionCtx): Promise<void> {
  if (ctx.selectedIds.length) {
    const updated = await window.slidesApi.deleteElements({
      slideIndex: ctx.current,
      sourceIds: ctx.selectedIds,
    })
    if (updated) ctx.applySlide(ctx.current, updated)
  }
  ctx.setSelectedIds([])
}

export async function copySelected(ctx: ActionCtx): Promise<void> {
  if (ctx.selectedIds.length === 0) return
  const clipboardToken = crypto.randomUUID()
  const sourceIds = [...ctx.selectedIds]
  const n = await window.slidesApi.copyElements({
    slideIndex: ctx.current,
    sourceIds,
    clipboardToken,
  })
  if (n > 0) {
    ctx.setHasClipboard(true)
    ctx.setStatus(t('appStatusCopied', { count: n }))
    if (ctx.slide) {
      try {
        const png = await renderSelectionToPngBase64(ctx.slide, sourceIds, ctx.images)
        await window.slidesApi.copyElementsImage(clipboardToken, png)
      } catch {

      }
    }
  }
}

export async function cutSelected(ctx: ActionCtx): Promise<void> {
  if (ctx.selectedIds.length === 0) return
  const n = await window.slidesApi.copyElements({
    slideIndex: ctx.current,
    sourceIds: ctx.selectedIds,
    cut: true,
  })
  if (n > 0) {
    ctx.setHasClipboard(true)
    await deleteSelected(ctx)
    ctx.setStatus(t('appStatusCut', { count: n }))
  }
}

export async function insertExternalImage(
  ctx: ActionCtx,
  base64: string,
  ext: string,
  atPx?: { x: number; y: number },
): Promise<void> {
  const naturalPx = await new Promise<{ width: number; height: number }>((resolve) => {
    const img = new Image()
    img.onload = () => resolve({ width: img.naturalWidth || 320, height: img.naturalHeight || 240 })
    img.onerror = () => resolve({ width: 320, height: 240 })
    img.src = `data:image/${ext};base64,${base64}`
  })
  const r = await window.slidesApi.addImageBytes({
    slideIndex: ctx.current,
    base64,
    ext,
    naturalPx,
    ...(atPx ? { centerPx: atPx } : {}),
    fitWidthPx: FIT_WIDTH,
  })
  if (!r) return
  if ('error' in r) {
    ctx.setSelectedIds([])
    ctx.setStatus(t('appStatusImageUnsupported', { ext: r.ext.toUpperCase() }))
    return
  }
  ctx.applySlide(ctx.current, r.slide)
  ctx.setSelectedIds([r.sourceId])
}

export async function copySlides(ctx: ActionCtx, indexes: number[]): Promise<void> {
  const sel = [...new Set(indexes)].sort((a, b) => a - b).filter((i) => ctx.slides[i])
  if (!sel.length) return

  let pngs: string[] | undefined
  try {
    pngs = await renderSlidesToPngBase64(
      sel.map((i) => ctx.slides[i]!),
      ctx.images,
    )
  } catch {
    pngs = undefined
  }
  const ok = await window.slidesApi.copySlides({ slideIndexes: sel, ...(pngs ? { pngs } : {}) })
  ctx.setCanPasteSlide(ok)
  ctx.setStatus(ok ? t('appStatusSlideCopied') : t('appStatusSlideCopyFailed'))
}

function applySlidePaste(ctx: ActionCtx, r: PasteSlideResult, mode: PasteSlideMode): void {
  ctx.setSlides((slides) => mergeSlideUpdate(slides, r))
  ctx.setCurrent(r.index)
  ctx.setSelectedSlides(rangeSelection(r.index, r.index + Math.max(r.count - 1, 0)))
  ctx.setSelectedIds(r.sourceIds ?? [])
  ctx.setEditing(null)
  ctx.setDirty(true)
  ctx.setPasteFloater({ index: r.index, mode })
}

export async function pasteSlideAfter(
  ctx: ActionCtx,
  index: number,
  mode: PasteSlideMode = 'theme',
): Promise<void> {
  const r = await window.slidesApi.pasteSlide({ afterIndex: index, fitWidthPx: FIT_WIDTH, mode })
  if (!r) {
    ctx.setStatus(t('appStatusSlidePasteFailed'))
    return
  }
  applySlidePaste(ctx, r, mode)
}

export async function repasteSlideAs(ctx: ActionCtx, mode: PasteSlideMode): Promise<void> {
  if (ctx.pasteFloater?.mode === mode) return
  const r = await window.slidesApi.repasteSlide({ mode, fitWidthPx: FIT_WIDTH })
  if (!r) {
    ctx.setPasteFloater(null)
    ctx.setStatus(t('appStatusPasteOptionsExpired'))
    return
  }
  applySlidePaste(ctx, r, mode)
}

export const MAX_PASTE_TEXT_CHARS = 1_000_000
export const MAX_PASTE_PARAGRAPHS = 50_000

export function pasteParagraphs(text: string): {
  paragraphs: { runs: { text: string }[] }[]
  truncated: boolean
} {
  const lines = text.slice(0, MAX_PASTE_TEXT_CHARS).split(/\r?\n/)
  const kept = lines.slice(0, MAX_PASTE_PARAGRAPHS)
  return {
    paragraphs: kept.map((line) => ({ runs: [{ text: line }] })),
    truncated: text.length > MAX_PASTE_TEXT_CHARS || kept.length < lines.length,
  }
}

export async function pasteClipboard(ctx: ActionCtx): Promise<void> {
  const external = await window.slidesApi.clipboardExternal()
  if (external.kind === 'slide') {
    await pasteSlideAfter(ctx, Math.max(...ctx.selectedSlides, ctx.current))
    return
  }
  if (external.kind === 'image') {
    await insertExternalImage(ctx, external.base64, external.ext)
    return
  }
  if (external.kind === 'text') {
    const w = 400
    const { paragraphs, truncated } = pasteParagraphs(external.text)
    const r = await window.slidesApi.addElement({
      slideIndex: ctx.current,
      kind: 'textbox',
      xPx: ((ctx.slide?.widthPx ?? FIT_WIDTH) - w) / 2,
      yPx: (ctx.slide?.heightPx ?? FIT_WIDTH * 0.5625) / 2 - 40,
      wPx: w,
      hPx: 80,
      fitWidthPx: FIT_WIDTH,
      paragraphs,
    })
    if (r) {
      ctx.applySlide(ctx.current, r.slide)
      ctx.setSelectedIds([r.sourceId])
      if (truncated) ctx.setStatus(t('appStatusPasteTruncated'))
    }
    return
  }
  const r = await window.slidesApi.pasteElements({ slideIndex: ctx.current, fitWidthPx: FIT_WIDTH })
  if (r) {
    ctx.applySlide(ctx.current, r.slide)
    ctx.setSelectedIds(r.sourceIds)
    ctx.setEditing(null)
  }
}

export async function duplicateSelected(
  ctx: ActionCtx,
  ids: string[],
  dxPx = 16,
  dyPx = 16,
): Promise<void> {
  if (!ids.length) return
  const r = await window.slidesApi.duplicateElements({
    slideIndex: ctx.current,
    sourceIds: ids,
    dxPx,
    dyPx,
    fitWidthPx: FIT_WIDTH,
  })
  if (r) {
    ctx.applySlide(ctx.current, r.slide)
    ctx.setSelectedIds(r.sourceIds)
  }
}

export function copyFormat(ctx: ActionCtx): void {
  if (ctx.selectedIds.length !== 1 || !ctx.slide) return
  const node = ctx.slide.nodes.find((n) => n.sourceId === ctx.selectedIds[0])
  if (!node) return
  const fmt = extractBrushFormat(node)
  if (fmt) {
    ctx.setBrushFormat(fmt)
    ctx.setStatus(t('appStatusFormatCopied'))
  }
}

export async function pasteFormat(ctx: ActionCtx): Promise<void> {
  if (!ctx.brushFormat || ctx.selectedIds.length === 0 || !ctx.slide) return
  for (const id of ctx.selectedIds) {
    const node = ctx.slide.nodes.find((n) => n.sourceId === id)
    if (!node) continue
    const plan = computeBrushApply(ctx.brushFormat, node)

    if (plan.fillColor !== undefined) {
      await window.slidesApi.editFill({
        slideIndex: ctx.current,
        sourceId: id,
        fill: plan.fillColor,
      })
    }

    if (plan.stroke !== undefined) {
      await window.slidesApi.editStroke({
        slideIndex: ctx.current,
        sourceId: id,
        stroke: plan.stroke,
      })
    }

    if ((plan.runFormat || plan.align) && (node.type === 'shape' || node.type === 'text')) {
      const paras = buildEditParagraphsWithFormat(node, plan.runFormat, plan.align)
      if (paras) {
        const updated = await window.slidesApi.editText({
          slideIndex: ctx.current,
          sourceId: id,
          paragraphs: paras,
        })
        if (updated) ctx.applySlide(ctx.current, updated)
      }
    } else if (plan.fillColor !== undefined || plan.stroke !== undefined) {

      const updated = await window.slidesApi.editFill({
        slideIndex: ctx.current,
        sourceId: id,
        fill: plan.fillColor ?? 'none',
      })
      if (updated) ctx.applySlide(ctx.current, updated)
    }
  }

  ctx.setStatus(t('appStatusFormatPasted'))
}

export function onFormatBrushClick(ctx: ActionCtx): void {
  if (ctx.selectedIds.length !== 1 || !ctx.slide) return
  const node = ctx.slide.nodes.find((n) => n.sourceId === ctx.selectedIds[0])
  if (!node) return
  const fmt = extractBrushFormat(node)
  if (!fmt) return
  ctx.setBrushFormat(fmt)
  ctx.setBrushMode('once')
  ctx.setStatus(t('appStatusBrushOnce'))
}

export function onFormatBrushDoubleClick(ctx: ActionCtx): void {
  if (ctx.selectedIds.length !== 1 || !ctx.slide) return
  const node = ctx.slide.nodes.find((n) => n.sourceId === ctx.selectedIds[0])
  if (!node) return
  const fmt = extractBrushFormat(node)
  if (!fmt) return
  ctx.setBrushFormat(fmt)
  ctx.setBrushMode('continuous')
  ctx.setStatus(t('appStatusBrushContinuous'))
}

export async function applyBrushToElement(ctx: ActionCtx, targetId: string): Promise<void> {
  if (!ctx.brushFormat || !ctx.slide) return
  const node = ctx.slide.nodes.find((n) => n.sourceId === targetId)
  if (!node) return
  const plan = computeBrushApply(ctx.brushFormat, node)

  if (plan.fillColor !== undefined) {
    const updated = await window.slidesApi.editFill({
      slideIndex: ctx.current,
      sourceId: targetId,
      fill: plan.fillColor,
    })
    if (updated) ctx.applySlide(ctx.current, updated)
  }
  if (plan.stroke !== undefined) {
    const updated = await window.slidesApi.editStroke({
      slideIndex: ctx.current,
      sourceId: targetId,
      stroke: plan.stroke,
    })
    if (updated) ctx.applySlide(ctx.current, updated)
  }
  if ((plan.runFormat || plan.align) && (node.type === 'shape' || node.type === 'text')) {
    const paras = buildEditParagraphsWithFormat(node, plan.runFormat, plan.align)
    if (paras) {
      const updated = await window.slidesApi.editText({
        slideIndex: ctx.current,
        sourceId: targetId,
        paragraphs: paras,
      })
      if (updated) ctx.applySlide(ctx.current, updated)
    }
  }

  if (ctx.brushMode === 'once') {
    ctx.setBrushMode(null)
    ctx.setStatus(t('appStatusFormatApplied'))
  }
}
