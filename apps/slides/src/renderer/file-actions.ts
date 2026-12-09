import type { RenderSlide } from '@neuprose/pptx-render'
import type { ExportPdfLink } from '../shared/ipc'
import { baseName } from '../shared/base-name'
import { modelSaveAsName } from './file-naming'
import type { ActionCtx } from './action-context'
import { collectExportPdfLinks } from './export-links'
import { renderSlidesToPdfPages } from './export-pages'
import { renderSlidesToImageBase64 } from './export-render'
import { t } from './i18n/locale'
import { showToast } from './components/toast-bus'

export async function flushActiveEdit(ctx: ActionCtx): Promise<void> {
  const active = document.activeElement as HTMLElement | null
  if (!active?.isContentEditable) return
  active.blur()
  for (let i = 0; i < 40 && ctx.editingActiveRef.current; i++) {
    await new Promise((r) => setTimeout(r, 50))
  }
}

export function adoptSavedSlides(ctx: ActionCtx, next: RenderSlide[]): void {
  const page = ctx.slides[ctx.current]
  const remap = (id: string) => {
    const i = page?.nodes.findIndex((n) => n.sourceId === id) ?? -1
    return i >= 0 ? (next[ctx.current]?.nodes[i]?.sourceId ?? null) : null
  }
  ctx.setSelectedIds((ids) => ids.map(remap).filter((x): x is string => x !== null))
  ctx.setEnteredGroupId(null)

  ctx.setEditing((e) => {
    const id = e && remap(e.sourceId)
    return id ? { sourceId: id } : null
  })
  ctx.setEditingCell((c) => {
    const id = c && remap(c.sourceId)
    return id && c ? { ...c, sourceId: id } : null
  })
  ctx.setSlides(next)
}

let saveTail: Promise<unknown> | null = null

async function runSerialized<T>(pass: () => Promise<T>): Promise<T> {
  const prior = saveTail
  const current = (async (): Promise<T> => {
    if (prior) await prior.catch(() => undefined)
    return pass()
  })()
  const tail = current.then(
    () => undefined,
    () => undefined,
  )
  saveTail = tail
  void current.then(
    () => {
      if (saveTail === tail) saveTail = null
    },
    () => {
      if (saveTail === tail) saveTail = null
    },
  )
  return current
}

function saveFailureText(error?: string): string {
  const path = /SAVE_COMMITTED_REOPEN: ([^\r\n]+)/.exec(error ?? '')?.[1]
  return path ? t('appCommittedReopen', { path }) : t('appStatusSaveFailed', {error: error ?? t('appErrorCanceled')})
}

export async function save(getCtx: () => ActionCtx, quiet = false): Promise<boolean> {
  return runSerialized(async () => {

    const ctx = getCtx()
    await flushActiveEdit(ctx)
    try {
      await ctx.flushNotes()
    } catch {
      return false
    }

    const r = await window.slidesApi.save()
    if (r.ok) {
      if (r.slides) adoptSavedSlides(ctx, r.slides)
      if (r.path) ctx.setPath(r.path)
      ctx.setDirty(r.stillDirty === true)
      const saved = t('appStatusSaved')
      ctx.setStatus(r.stillDirty ? '' : saved)
      if (!quiet && !r.stillDirty) showToast(saved)
    } else {
      const failed = saveFailureText(r.error)
      ctx.setStatus(failed)

      showToast(failed, 'error')
    }
    return r.ok && r.stillDirty !== true
  })
}

export async function saveAs(getCtx: () => ActionCtx): Promise<void> {
  await saveAsWithName(getCtx, null)
}

export async function nameWithAi(getCtx: () => ActionCtx): Promise<void> {
  const ctx = getCtx()

  const editing = ctx.editingActiveRef.current
  await flushActiveEdit(ctx)

  const deck = editing ? getCtx() : ctx
  const stem = await modelSaveAsName(deck.slides)
  if (!stem) return
  await saveAsWithName(getCtx, `${stem}.pptx`)
}

export async function saveAsWithName(getCtx: () => ActionCtx, name: string | null): Promise<void> {

  await runSerialized(async () => {
    const ctx = getCtx()
    await flushActiveEdit(ctx)
    try {
      await ctx.flushNotes()
    } catch {
      return
    }
    const target = name ?? (baseName(ctx.path ?? '') || 'presentation.pptx')
    const r = await window.slidesApi.saveAs(target)
    if (r.ok) {
      if (r.slides) adoptSavedSlides(ctx, r.slides)
      ctx.setPath(r.path ?? ctx.path)
      ctx.setDirty(r.stillDirty === true)
      const saved = t('appStatusSavedAs')
      ctx.setStatus(r.stillDirty ? '' : saved)
      if (!r.stillDirty) showToast(saved)
    } else if (r.error) {

      const failed = saveFailureText(r.error)
      ctx.setStatus(failed)
      showToast(failed, 'error')
    }
  })
}

export function exportBaseName(ctx: ActionCtx): string {
  return (baseName(ctx.path ?? '') || t('appUntitledPresentation')).replace(/\.pptx$/i, '')
}

export async function exportImages(ctx: ActionCtx, format: 'png' | 'jpg' = 'png'): Promise<void> {
  const visible = ctx.slides.filter((s) => !s.hidden)
  if (visible.length === 0) {
    ctx.setStatus(t('appExportNoSlides'))
    return
  }
  const dir = await window.slidesApi.pickExportDir()
  if (!dir) return
  ctx.setStatus(t('appExportImagesProgress', { count: visible.length }))
  try {
    const pages = await renderSlidesToImageBase64(visible, ctx.images, { format })
    const r = await window.slidesApi.exportImages({
      dir,
      baseName: exportBaseName(ctx),
      format,
      pngsBase64: pages,
    })
    ctx.setStatus(
      r.ok
        ? t('appExportImagesDone', { count: r.paths?.length ?? 0, dir })
        : t('appExportImagesFailed', { error: r.error ?? t('appUnknownError') }),
    )
  } catch (err) {
    ctx.setStatus(t('appExportImagesFailed', { error: String(err) }))
  }
}

async function collectPdfLinks(ctx: ActionCtx): Promise<ExportPdfLink[][]> {
  const modelIndexes = ctx.slides.flatMap((s, i) => (s.hidden ? [] : [i]))
  const pageOfModelIndex = new Map(modelIndexes.map((mi, page) => [mi, page] as const))
  try {
    const [linkLists, runLinkLists] = await Promise.all([
      Promise.all(modelIndexes.map((mi) => window.slidesApi.getSlideLinks(mi))),
      Promise.all(modelIndexes.map((mi) => window.slidesApi.getRunLinks(mi))),
    ])
    const visible = modelIndexes.map((mi) => ctx.slides[mi]!)
    return collectExportPdfLinks(visible, linkLists, runLinkLists, pageOfModelIndex)
  } catch {
    return []
  }
}

export async function exportPdf(
  ctx: ActionCtx,
  outPath?: string,
  options: { throwOnError?: boolean; rasterPages?: boolean } = {},
): Promise<boolean> {
  const visible = ctx.slides.filter((s) => !s.hidden)
  if (visible.length === 0) {
    ctx.setStatus(t('appExportNoSlides'))
    return false
  }
  const target = outPath ?? (await window.slidesApi.pickExportPdfPath(`${exportBaseName(ctx)}.pdf`))
  if (!target) return false
  ctx.setStatus(t('appExportPdfProgress'))
  try {
    const { pages, fontCss, formulaRendering } = await renderSlidesToPdfPages(visible, ctx.images, options)
    const links = await collectPdfLinks(ctx)
    const r = await window.slidesApi.exportPdf({
      filePath: target,
      pages,
      widthPx: visible[0].widthPx,
      heightPx: visible[0].heightPx,
      links,
      fontCss,
      formulaRendering,
    })
    ctx.setStatus(
      r.ok
        ? t('appExportPdfDone', { path: r.path ?? '' })
        : t('appExportPdfFailed', { error: r.error ?? t('appUnknownError') }),
    )
    if (!r.ok && options.throwOnError) throw new Error(r.error ?? 'Slide PDF export failed')
    return r.ok
  } catch (err) {
    ctx.setStatus(t('appExportPdfFailed', { error: String(err) }))
    if (options.throwOnError) throw err
    return false
  }
}
