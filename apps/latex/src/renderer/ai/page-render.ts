import { getDocument, GlobalWorkerOptions } from 'pdfjs-dist/legacy/build/pdf.mjs'
import workerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import { AgentWorkspaceAuthorityError, type AgentVisualCapturedPage, type AgentVisualPageInfo } from '@neuprose/electron-utils/agent-workspace-wire'
import type { LatexPreviewDocument } from '../LatexPreview'

GlobalWorkerOptions.workerSrc = workerUrl
const metadata = new WeakMap<LatexPreviewDocument, Promise<{ pageCount: number; pages: AgentVisualPageInfo[] }>>()
const fail = (code: string, message: string): never => { throw new AgentWorkspaceAuthorityError(code, message, 'none') }

async function withPdf<T>(build: LatexPreviewDocument, read: (pdf: PDFDocumentProxy) => Promise<T>) {
  // PDF.js 会转移传入的缓冲区；绝不能把预览所持的原始字节交给 worker。
  const data = build.bytes instanceof Uint8Array ? new Uint8Array(build.bytes) : new Uint8Array(build.bytes.slice(0))
  const base = globalThis.document?.baseURI
  const assets = base ? new URL('pdfjs/', base).href : undefined
  const task = getDocument({ data, enableXfa: false, ...(assets ? {
    cMapUrl: `${assets}cmaps/`, cMapPacked: true, standardFontDataUrl: `${assets}standard_fonts/`, wasmUrl: `${assets}wasm/`,
  } : {}) })
  try { return await read(await task.promise) } finally { await task.destroy() }
}

export function pdfMetadata(build: LatexPreviewDocument) {
  const cached = metadata.get(build)
  if (cached) return cached
  const result = withPdf(build, async pdf => {
    if (pdf.numPages > 5000) return fail('PAYLOAD_LIMIT', 'PDF 页数超出读取预算。')
    const pages: AgentVisualPageInfo[] = []
    for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber++) {
      const page = await pdf.getPage(pageNumber)
      const { width, height } = page.getViewport({ scale: 1 })
      pages.push({ pageNumber, widthPt: width, heightPt: height }); page.cleanup()
    }
    return { pageCount: pdf.numPages, pages }
  }).catch(error => { metadata.delete(build); throw error })
  metadata.set(build, result)
  return result
}

export async function capturePdfPages(build: LatexPreviewDocument, pages = [1], dpi = 144) {
  if (!Array.isArray(pages) || pages.length < 1 || pages.length > 4 || !Number.isFinite(dpi) || dpi < 36 || dpi > 300)
    return fail('INVALID_ARGUMENT', '截图仅支持 1 至 4 页，DPI 范围为 36 至 300。')
  return withPdf(build, async pdf => {
    if (pages.some(n => !Number.isSafeInteger(n) || n < 1 || n > pdf.numPages)) return fail('INVALID_ARGUMENT', `PDF 页码范围为 1–${pdf.numPages}。`)
    const images: AgentVisualCapturedPage[] = []
    let pixels = 0, bytes = 0
    for (const pageNumber of pages) {
      const page = await pdf.getPage(pageNumber)
      const viewport = page.getViewport({ scale: dpi / 72 })
      const widthPx = Math.ceil(viewport.width), heightPx = Math.ceil(viewport.height)
      pixels += widthPx * heightPx
      if (!Number.isSafeInteger(pixels) || pixels > 24000000 || widthPx > 16384 || heightPx > 16384) return fail('PAYLOAD_LIMIT', '截图尺寸超限，请降低 DPI。')
      const canvas = document.createElement('canvas')
      try {
        canvas.width = widthPx; canvas.height = heightPx
        await page.render({ canvas, viewport }).promise
        const encoded = canvas.toDataURL('image/png')
        if (!encoded.startsWith('data:image/png;base64,')) return fail('HOST_UNAVAILABLE', '无法从画布读取 PNG。')
        const pngBase64 = encoded.slice('data:image/png;base64,'.length)
        bytes += pngBase64.length
        if (bytes > 16000000) return fail('PAYLOAD_LIMIT', 'PNG 超出传输预算，请减少页数或降低 DPI。')
        images.push({ pageNumber, widthPx, heightPx, pngBase64 })
      } finally { canvas.width = 0; canvas.height = 0; page.cleanup() }
    }
    return { pageCount: pdf.numPages, pages: images }
  })
}
