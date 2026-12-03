import type { Editor } from '@tiptap/core'
import {
  AgentWorkspaceAuthorityError,
  type AgentVisualCaptureRequest,
  type AgentVisualCaptureResult,
  type AgentVisualCapturedPage,
  type AgentVisualPageInfo,
  type AgentVisualRenderStatus,
} from '../../../../../packages/electron-utils/src/agent-workspace-wire'
import { buildPrintHtml } from '../export/printHtml'

export interface MarkdownVisualPdfRenderer {
  inspectPages(pdfBytes: Uint8Array): Promise<AgentVisualPageInfo[]>
  renderPages(
    pdfBytes: Uint8Array,
    pages: readonly number[],
    dpi: number,
  ): Promise<{ pageCount: number; pages: AgentVisualCapturedPage[] }>
}

export interface MarkdownVisualDeps {
  getEditor(): Editor | null
  mode(): string
  revision(): string
  source(): string
  hasPendingSource?(): boolean
  title(): string
  renderPdfBytes(html: string): Promise<Uint8Array>
  pdfRenderer?: MarkdownVisualPdfRenderer
}

interface CachedMarkdownVisualPdf {
  revision: string
  bytes: Uint8Array
  pageCount: number
  pages: AgentVisualPageInfo[]
}

// 解码主进程返回的 Base64 PDF 数据
export function decodePdfBase64(base64: string): Uint8Array {
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(base64, 'base64'))
  }
  const bin = atob(base64)
  const out = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i)
  return out
}

// 基于编辑器当前 live DOM（或源码模式兜底 DOM）构建完整打印 HTML（含 Mermaid/WaveDrom SVG 与 KaTeX）
export function buildMarkdownVisualPrintHtml(
  deps: Pick<MarkdownVisualDeps, 'getEditor' | 'mode' | 'source' | 'hasPendingSource' | 'title'>,
): string {
  const editor = deps.getEditor()
  if (deps.mode() === 'markdown' && editor && !deps.hasPendingSource?.()) {
    const dom = editor.view?.dom as HTMLElement | undefined
    if (dom) return buildPrintHtml(dom, deps.title())
  }
  const container = document.createElement('div')
  container.className = 'ProseMirror'
  const pre = document.createElement('pre')
  pre.textContent = deps.source()
  container.appendChild(pre)
  return buildPrintHtml(container, deps.title())
}

// 默认基于 pdfjs-dist 与离屏 <canvas> 将 PDF 渲染为页信息及 PNG Base64
export function createMarkdownPdfjsRenderer(): MarkdownVisualPdfRenderer {
  const loadPdfjs = async () => {
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
    const { default: workerUrl } = await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs?url')
    pdfjs.GlobalWorkerOptions.workerSrc = workerUrl
    return pdfjs
  }

  return {
    async inspectPages(pdfBytes: Uint8Array): Promise<AgentVisualPageInfo[]> {
      const pdfjs = await loadPdfjs()
      // 传入切片拷贝避免 Worker transfer 分离外层缓存的 PDF 字节
      const task = pdfjs.getDocument({ data: pdfBytes.slice(), useWasm: false })
      const pdfDoc = await task.promise
      try {
        const infos: AgentVisualPageInfo[] = []
        for (let pageNumber = 1; pageNumber <= pdfDoc.numPages; pageNumber++) {
          const page = await pdfDoc.getPage(pageNumber)
          const viewport = page.getViewport({ scale: 1 })
          infos.push({
            pageNumber,
            widthPt: Math.round(viewport.width * 100) / 100,
            heightPt: Math.round(viewport.height * 100) / 100,
          })
          page.cleanup()
        }
        return infos
      } finally {
        await task.destroy().catch(() => {})
      }
    },

    async renderPages(
      pdfBytes: Uint8Array,
      pages: readonly number[],
      dpi: number,
    ): Promise<{ pageCount: number; pages: AgentVisualCapturedPage[] }> {
      const pdfjs = await loadPdfjs()
      const task = pdfjs.getDocument({ data: pdfBytes.slice(), useWasm: false })
      const pdfDoc = await task.promise
      try {
        const pageCount = pdfDoc.numPages
        for (const pageNumber of pages) {
          if (!Number.isInteger(pageNumber) || pageNumber < 1 || pageNumber > pageCount) {
            throw new AgentWorkspaceAuthorityError(
              'INVALID_ARGUMENT',
              `Requested page ${pageNumber} is out of range (1..${pageCount})`,
              'none',
            )
          }
        }
        const scale = dpi / 72
        const out: AgentVisualCapturedPage[] = []
        for (const pageNumber of pages) {
          const page = await pdfDoc.getPage(pageNumber)
          const viewport = page.getViewport({ scale })
          const canvas = document.createElement('canvas')
          canvas.width = Math.max(1, Math.round(viewport.width))
          canvas.height = Math.max(1, Math.round(viewport.height))
          const ctx = canvas.getContext('2d')
          if (!ctx) {
            page.cleanup()
            throw new AgentWorkspaceAuthorityError(
              'HOST_UNAVAILABLE',
              'Offscreen canvas 2D context is unavailable for page rendering',
              'none',
            )
          }
          await page.render({ canvas, viewport }).promise
          page.cleanup()
          const dataUrl = canvas.toDataURL('image/png')
          const pngBase64 = dataUrl.includes(',') ? (dataUrl.split(',')[1] ?? '') : dataUrl
          out.push({
            pageNumber,
            widthPx: canvas.width,
            heightPx: canvas.height,
            pngBase64,
          })
        }
        return { pageCount, pages: out }
      } finally {
        await task.destroy().catch(() => {})
      }
    },
  }
}

// 创建 Markdown 权威层 deps.visual 处理器（按 revision 缓存 PDF 字节，不弹窗且不依赖预览开关）
export function createMarkdownVisualHandler(deps: MarkdownVisualDeps) {
  const renderer = deps.pdfRenderer ?? createMarkdownPdfjsRenderer()
  let cached: CachedMarkdownVisualPdf | null = null
  let inflight: { revision: string; promise: Promise<CachedMarkdownVisualPdf> } | null = null

  const ensurePdfForRevision = async (): Promise<CachedMarkdownVisualPdf> => {
    const rev = deps.revision()
    if (cached && cached.revision === rev) return cached
    if (inflight && inflight.revision === rev) return inflight.promise

    const promise = (async (): Promise<CachedMarkdownVisualPdf> => {
      if (typeof document !== 'undefined' && document.fonts?.ready) {
        await document.fonts.ready.catch(() => {})
      }
      const dom = deps.getEditor()?.view?.dom as HTMLElement | undefined
      if (dom && typeof dom.querySelectorAll === 'function') {
        await Promise.all(
          [...dom.querySelectorAll<HTMLImageElement>('img[src]:not(.ProseMirror-separator)')].map(
            (img) => (typeof img.decode === 'function' ? img.decode().catch(() => {}) : Promise.resolve()),
          ),
        )
      }
      const html = buildMarkdownVisualPrintHtml(deps)
      const bytes = await deps.renderPdfBytes(html)
      const pages = await renderer.inspectPages(bytes)
      const entry: CachedMarkdownVisualPdf = {
        revision: rev,
        bytes,
        pageCount: pages.length,
        pages,
      }
      if (deps.revision() === rev) cached = entry
      return entry
    })()

    inflight = { revision: rev, promise }
    try {
      return await promise
    } finally {
      if (inflight?.promise === promise) inflight = null
    }
  }

  return {
    async status(): Promise<AgentVisualRenderStatus> {
      const entry = await ensurePdfForRevision()
      return {
        documentKind: 'markdown',
        revision: entry.revision,
        pageCount: entry.pageCount,
        pages: entry.pages,
      }
    },

    async capturePages(input: AgentVisualCaptureRequest): Promise<AgentVisualCaptureResult> {
      const entry = await ensurePdfForRevision()
      const requested = input.pages && input.pages.length > 0 ? [...input.pages] : [1]
      const dpi = input.dpi ?? 144
      for (const pageNumber of requested) {
        if (!Number.isInteger(pageNumber) || pageNumber < 1 || pageNumber > entry.pageCount) {
          throw new AgentWorkspaceAuthorityError(
            'INVALID_ARGUMENT',
            `Requested page ${pageNumber} is out of range (1..${entry.pageCount})`,
            'none',
          )
        }
      }
      const rendered = await renderer.renderPages(entry.bytes, requested, dpi)
      return {
        documentKind: 'markdown',
        revision: entry.revision,
        pageCount: rendered.pageCount,
        pages: rendered.pages,
      }
    },
  }
}
