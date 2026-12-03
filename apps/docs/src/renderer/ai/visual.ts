import type { Editor } from '@tiptap/core'
import {
  AgentWorkspaceAuthorityError,
  type AgentVisualCaptureRequest,
  type AgentVisualCaptureResult,
  type AgentVisualCapturedPage,
  type AgentVisualPageInfo,
  type AgentVisualRenderStatus,
} from '../../../../../packages/electron-utils/src/agent-workspace-wire'
import { buildStandaloneHtml } from '../html-export'
import type { AiSectionState } from './page-setup'

export interface DocsVisualPdfRenderer {
  inspectPages(pdfBytes: Uint8Array): Promise<AgentVisualPageInfo[]>
  renderPages(
    pdfBytes: Uint8Array,
    pages: readonly number[],
    dpi: number,
  ): Promise<{ pageCount: number; pages: AgentVisualCapturedPage[] }>
}

export interface DocsVisualDeps {
  getEditor(): Editor | null
  current(): void
  revision(): string
  title(): string
  firstSection(): AiSectionState | undefined
  renderPdfBytes(
    html: string,
    paper?: { widthTwips: number; heightTwips: number },
  ): Promise<Uint8Array>
  pdfRenderer?: DocsVisualPdfRenderer
}

interface CachedVisualPdf {
  revision: string
  bytes: Uint8Array
  pageCount: number
  pages: AgentVisualPageInfo[]
}

const TWIPS_PER_INCH = 1440

// 解码主进程返回的 Base64 PDF 数据为字节数组
export function base64ToUint8Array(base64: string): Uint8Array {
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(base64, 'base64'))
  }
  const bin = atob(base64)
  const out = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i)
  return out
}

// 为当前内存活跃文档构造适配无头 printToPDF 的独立 HTML（注入物理纸张与页边距）
export function buildDocsVisualPrintHtml(
  editor: Editor,
  title: string,
  section?: AiSectionState,
): { html: string; paper?: { widthTwips: number; heightTwips: number } } {
  const baseHtml = buildStandaloneHtml(editor.view.dom as HTMLElement, { title })
  const wIn = section ? (section.width / TWIPS_PER_INCH).toFixed(4) : '8.5000'
  const hIn = section ? (section.height / TWIPS_PER_INCH).toFixed(4) : '11.0000'
  const mtIn = section ? (section.margins.top / TWIPS_PER_INCH).toFixed(4) : '1.0000'
  const mrIn = section ? (section.margins.right / TWIPS_PER_INCH).toFixed(4) : '1.0000'
  const mbIn = section ? (section.margins.bottom / TWIPS_PER_INCH).toFixed(4) : '1.0000'
  const mlIn = section ? (section.margins.left / TWIPS_PER_INCH).toFixed(4) : '1.0000'
  const pageOverride =
    `<style>\n` +
    `@page { size: ${wIn}in ${hIn}in; margin: ${mtIn}in ${mrIn}in ${mbIn}in ${mlIn}in; }\n` +
    `.doc { max-width: none !important; margin: 0 !important; padding: 0 !important; }\n` +
    `</style>`
  const html = baseHtml.includes('</head>')
    ? baseHtml.replace('</head>', `${pageOverride}\n</head>`)
    : `${pageOverride}\n${baseHtml}`
  return {
    html,
    ...(section
      ? { paper: { widthTwips: section.width, heightTwips: section.height } }
      : {}),
  }
}

// 默认基于 pdfjs-dist 与离屏 <canvas> 的 PDF 页信息提取及 PNG 光栅化实现
export function createPdfjsVisualRenderer(): DocsVisualPdfRenderer {
  const loadPdfjs = async () => {
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
    const { default: workerUrl } = await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs?url')
    pdfjs.GlobalWorkerOptions.workerSrc = workerUrl
    return pdfjs
  }

  return {
    async inspectPages(pdfBytes: Uint8Array): Promise<AgentVisualPageInfo[]> {
      const pdfjs = await loadPdfjs()
      // 传入拷贝防止 Worker transfer 分离外层缓存字节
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

// 创建 Word 权威层的 deps.visual 实现，按 revision 缓存 PDF 字节以避免翻页重复打印
export function createDocsVisualHandler(deps: DocsVisualDeps) {
  const renderer = deps.pdfRenderer ?? createPdfjsVisualRenderer()
  let cached: CachedVisualPdf | null = null
  let inflight: { revision: string; promise: Promise<CachedVisualPdf> } | null = null

  const ensurePdfForRevision = async (): Promise<CachedVisualPdf> => {
    deps.current()
    const editor = deps.getEditor()
    if (!editor || editor.isDestroyed) {
      throw new AgentWorkspaceAuthorityError('HOST_UNAVAILABLE', 'Word editor is not available', 'none')
    }
    const rev = deps.revision()
    if (cached && cached.revision === rev) return cached
    if (inflight && inflight.revision === rev) return inflight.promise

    const promise = (async (): Promise<CachedVisualPdf> => {
      if (typeof document !== 'undefined' && document.fonts?.ready) {
        await document.fonts.ready.catch(() => {})
      }
      const { html, paper } = buildDocsVisualPrintHtml(editor, deps.title(), deps.firstSection())
      const bytes = await deps.renderPdfBytes(html, paper)
      const pages = await renderer.inspectPages(bytes)
      const entry: CachedVisualPdf = {
        revision: rev,
        bytes,
        pageCount: pages.length,
        pages,
      }
      // 仅当期间文档版本未变化时写入缓存，避免旧版本污染缓存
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
        documentKind: 'docs',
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
        documentKind: 'docs',
        revision: entry.revision,
        pageCount: rendered.pageCount,
        pages: rendered.pages,
      }
    },
  }
}
