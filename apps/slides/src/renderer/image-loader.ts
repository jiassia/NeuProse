import { metafileToDataUrl } from '@neuprose/docx-engine/metafile'
import type { RenderFill, RenderNode, RenderSlide } from '@neuprose/pptx-render'

export function setImageSource(img: HTMLImageElement, url: string): void {
  if (url.startsWith('neuprose-slide-media:')) img.crossOrigin = 'anonymous'
  img.src = url
}

export type ApplyImages = (entries: ReadonlyArray<readonly [string, HTMLImageElement]>) => void

export function collectSlideImageUrls(slides: readonly RenderSlide[]): Set<string> {
  const urls = new Set<string>()
  const fill = (value?: RenderFill) => {
    if (value?.kind === 'image' && value.dataUrl) urls.add(value.dataUrl)
  }
  const text = (value?: { lines: Array<{ runs: Array<{ image?: string }> }> }) => {
    for (const line of value?.lines ?? []) for (const run of line.runs) if (run.image) urls.add(run.image)
  }
  const walk = (nodes: readonly RenderNode[]) => {
    for (const node of nodes) {
      if (node.type === 'picture') {
        if (node.dataUrl) urls.add(node.dataUrl)
        fill(node.fill)
      } else if (node.type === 'shape' || node.type === 'text') {
        fill(node.fill)
        fill(node.fillOverlay)
        text(node.text)
      } else if (node.type === 'chart') {
        fill(node.bgFill)
        fill(node.plotRect?.fill)
        for (const bar of node.bars) fill(bar.fill)
      } else if (node.type === 'table') {
        fill(node.bgFill)
        for (const cell of node.cells) { fill(cell.fill); text(cell.text) }
      } else if (node.type === 'group') walk(node.children)
    }
  }
  for (const slide of slides) { fill(slide.background); walk(slide.nodes) }
  return urls
}

export function missingSlideImages(
  slides: readonly RenderSlide[],
  images: ReadonlyMap<string, HTMLImageElement>,
): string[] {
  return [...collectSlideImageUrls(slides)].filter((url) => {
    const image = images.get(url)
    return !image || !image.complete || image.naturalWidth <= 0 || image.naturalHeight <= 0
  })
}

export function assertSlideImagesReady(
  slides: readonly RenderSlide[],
  images: ReadonlyMap<string, HTMLImageElement>,
): void {
  const missing = missingSlideImages(slides, images)
  if (missing.length) throw new SlideImageResourceError(missing.length)
}

export class SlideImageResourceError extends Error {
  constructor(count: number) {
    super(`Slide export requires ${count} decoded image(s) in the current render snapshot`)
    this.name = 'SlideImageResourceError'
  }
}

const METAFILE_RE = /^data:(image\/x-(?:emf|wmf)|image\/(?:emf|wmf));base64,/
const LAZY_METAFILE_RE = /^neuprose-slide-media:.*[?&]mime=image%2F(?:x-)?(emf|wmf)(?:&|$)/i

export const MAX_METAFILE_RASTER_PX = 2048

export const MAX_METAFILE_BASE64_CHARS = 56 * 1024 * 1024

function waitForDocFonts(timeoutMs = 4000): Promise<void> {
  if (typeof window === 'undefined' || window.__neuproseDocFontsSynced !== false)
    return Promise.resolve()
  return new Promise((resolve) => {
    const started = Date.now()
    const tick = () => {
      if (window.__neuproseDocFontsSynced !== false || Date.now() - started >= timeoutMs) resolve()
      else setTimeout(tick, 50)
    }
    setTimeout(tick, 50)
  })
}

async function rasterizeMetafile(url: string): Promise<string | null> {
  const m = METAFILE_RE.exec(url)
  const lazy = LAZY_METAFILE_RE.exec(url)
  if (!m && !lazy) return null
  await waitForDocFonts()
  if (lazy) {
    const response = await fetch(url)
    if (!response.ok) return null
    const maxBytes = Math.floor((MAX_METAFILE_BASE64_CHARS * 3) / 4)
    const size = Number(response.headers.get('Content-Length'))
    if (size > maxBytes) return null
    const bytes = new Uint8Array(await response.arrayBuffer())
    if (bytes.byteLength > maxBytes) return null
    return metafileToDataUrl(bytes, `image/x-${lazy[1]!.toLowerCase()}`, {
      maxSidePx: MAX_METAFILE_RASTER_PX,
    })
  }
  const b64 = url.slice(url.indexOf(',') + 1)

  if (b64.length > MAX_METAFILE_BASE64_CHARS) return null
  const bin = atob(b64)
  const bytes = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i)
  const mime = m![1]!.includes('emf') ? 'image/x-emf' : 'image/x-wmf'
  return metafileToDataUrl(bytes, mime, { maxSidePx: MAX_METAFILE_RASTER_PX })
}

export function createImageLoader(apply: ApplyImages, batchSize = 16, delayMs = 100) {
  const loaded = new Map<string, HTMLImageElement>()
  const loading = new Set<string>()
  const failed = new Set<string>()
  const buf = new Map<string, HTMLImageElement>()
  let timer: ReturnType<typeof setTimeout> | null = null
  let disposed = false

  const flush = () => {
    if (timer) {
      clearTimeout(timer)
      timer = null
    }
    if (disposed || buf.size === 0) return
    const entries = [...buf]
    buf.clear()
    apply(entries)
  }

  return {

    pending(): number {
      return loading.size
    },
    status(url: string): 'unrequested' | 'loading' | 'loaded' | 'failed' {
      return loaded.has(url) ? 'loaded' : loading.has(url) ? 'loading' : failed.has(url) ? 'failed' : 'unrequested'
    },
    resetFailures() {
      failed.clear()
    },
    load(urls: Iterable<string>) {
      for (const u of urls) {
        if (loaded.has(u) || loading.has(u) || failed.has(u)) continue
        loading.add(u)
        const img = new Image()
        let settled = false
        const done = (ok: boolean) => {
          if (settled) return
          settled = true
          loading.delete(u)
          if (ok) {
            loaded.set(u, img)
            if (!disposed) buf.set(u, img)
          } else failed.add(u)
          if (buf.size >= batchSize || loading.size === 0) flush()
          else if (!timer && buf.size > 0) timer = setTimeout(flush, delayMs)
        }
        img.onload = () => {

          if (typeof img.decode !== 'function') { done(true); return }
          void img.decode()
            .then(() => done(img.complete && img.naturalWidth > 0 && img.naturalHeight > 0))
            .catch(() => done(false))
        }
        img.onerror = () => done(false)
        if (METAFILE_RE.test(u) || LAZY_METAFILE_RE.test(u)) {
          void rasterizeMetafile(u)
            .then((png) => {
              if (png) img.src = png
              else done(false)
            })
            .catch(() => done(false))
        } else {
          setImageSource(img, u)
        }
      }
    },

    dispose() {
      disposed = true
      if (timer) clearTimeout(timer)
    },
  }
}
