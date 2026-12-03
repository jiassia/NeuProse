import type { PDFDocumentProxy } from 'pdfjs-dist'
import type { PrintJobOptions } from '../shared/ipc'

export function maySpoolOriginal(diskPassword: string | null): boolean {
  return diskPassword === null
}

const BASE_DPI = 150

const TARGET_DPI = 200

const MAX_PRINT_PIXELS = 150_000_000

export const PRINT_DIALOG_TIMEOUT_MS = 300_000

export function printScaleForAreas(areas: number[]): number {
  const target = TARGET_DPI / 72
  const total = areas.reduce((sum, area) => sum + area, 0)
  if (!(total > 0) || !Number.isFinite(total)) return target
  const atTarget = total * target * target
  if (!Number.isFinite(atTarget) || atTarget <= 0) return target
  if (atTarget <= MAX_PRINT_PIXELS) return target
  return Math.max(BASE_DPI / 72, target * Math.sqrt(MAX_PRINT_PIXELS / atTarget))
}

/**
 * Sequentially render pages as JPEG images into a print-only container (canvas discarded
 * immediately to avoid keeping full-doc hi-res bitmaps in memory), then hand off to the
 * system print dialog; clean up after it closes (including cancel).
 * Caller flushes unsaved changes and re-getDocument first — rotations/deleted pages are
 * already in the file.
 * @param pages 1-based file pages to render; defaults to the whole document.
 * The 200 DPI pixel budget is computed over the selected pages only, so a
 * small range out of a huge document still prints at full target quality.
 */

function waitForPrintDialog(timeoutMs: number): Promise<void> {
  return new Promise<void>((resolve, reject) => {
    let timer: ReturnType<typeof setTimeout> | null = null
    const detach = () => {
      if (timer !== null) clearTimeout(timer)
      timer = null
      window.removeEventListener('afterprint', onAfterPrint)
    }
    function onAfterPrint(): void {
      detach()
      resolve()
    }
    timer = setTimeout(() => {
      detach()
      reject(new Error('the print dialog never reported completion; released the rendered pages'))
    }, timeoutMs)
    window.addEventListener('afterprint', onAfterPrint)
    try {
      window.print()
    } catch (err) {
      detach()
      reject(err instanceof Error ? err : new Error(String(err)))
    }
  })
}

export function filterPageParity(pages: number[], parity: PageParity): number[] {
  if (parity === 'all') return pages
  return pages.filter((n) => n % 2 === (parity === 'odd' ? 1 : 0))
}

export type PageParity = 'all' | 'odd' | 'even'

export async function printPdf(
  doc: PDFDocumentProxy,
  pages?: number[],
  job?: PrintJobOptions,
): Promise<void> {
  const root = document.createElement('div')
  root.className = 'pdf-print-root'
  const canvas = document.createElement('canvas')

  const targets =
    pages && pages.length > 0
      ? [...new Set(pages)]
          .filter((n) => Number.isInteger(n) && n >= 1 && n <= doc.numPages)
          .sort((a, b) => a - b)
      : Array.from({ length: doc.numPages }, (_x, i) => i + 1)

  if (pages && pages.length > 0 && targets.length === 0) {
    throw new Error(
      `none of the requested pages (${pages.join(', ')}) exist in this ${doc.numPages}-page document`,
    )
  }

  const areas: number[] = []

  let firstPageSizeIn: { width: number; height: number } | undefined
  for (const n of targets) {
    const page = await doc.getPage(n)
    try {
      const unit = page.getViewport({ scale: 1 })
      const area = unit.width * unit.height
      areas.push(Number.isFinite(area) && area > 0 ? area : 0)
      if (
        firstPageSizeIn === undefined &&
        Number.isFinite(unit.width) &&
        unit.width > 0 &&
        Number.isFinite(unit.height) &&
        unit.height > 0
      ) {
        firstPageSizeIn = { width: unit.width / 72, height: unit.height / 72 }
      }
    } finally {
      try {
        page.cleanup()
      } catch {

      }
    }
  }
  const scale = printScaleForAreas(areas)

  const MAX_PAGE_PIXELS = MAX_PRINT_PIXELS
  for (const n of targets) {
    const page = await doc.getPage(n)
    try {
      let viewport = page.getViewport({ scale })
      let w = Math.floor(viewport.width)
      let h = Math.floor(viewport.height)
      if (!Number.isFinite(w) || !Number.isFinite(h) || w <= 0 || h <= 0) {

        continue
      }
      if (w * h > MAX_PAGE_PIXELS) {

        const pageScale = scale * Math.sqrt(MAX_PAGE_PIXELS / (w * h))
        viewport = page.getViewport({ scale: pageScale })
        w = Math.floor(viewport.width)
        h = Math.floor(viewport.height)
        if (!Number.isFinite(w) || !Number.isFinite(h) || w <= 0 || h <= 0) {
          continue
        }
      }
      canvas.width = w
      canvas.height = h
      await page.render({ canvas, viewport }).promise
      const img = document.createElement('img')
      img.src = canvas.toDataURL('image/jpeg', 0.92)
      root.appendChild(img)
    } finally {
      try {
        page.cleanup()
      } catch {

      }
    }
  }
  canvas.width = 0
  canvas.height = 0
  document.body.appendChild(root)
  try {
    await Promise.all([...root.querySelectorAll('img')].map((img) => img.decode()))
    if (job) {
      const r = await window.pdfApi.print({
        ...job,
        ...(firstPageSizeIn ? { pageSizeIn: firstPageSizeIn } : {}),
      })
      if (!r.ok && r.error) throw new Error(r.error)
    } else {
      await waitForPrintDialog(PRINT_DIALOG_TIMEOUT_MS)
    }
  } finally {
    root.remove()
  }
}
