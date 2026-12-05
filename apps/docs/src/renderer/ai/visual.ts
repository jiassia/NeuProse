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
  inspectPages(pdfBytes: Uint8Array, headings?: PaginationHeading[]): Promise<AgentVisualPageInfo[]>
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
  paragraphBreaks?(): ReadonlyMap<Element, readonly string[]>
  renderNativePdf?(): Promise<Uint8Array | undefined>
  useNativePdf?(): boolean
  paginationHeadings?(): PaginationHeading[]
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
  native: boolean
}

const TWIPS_PER_INCH = 1440

type PaginationHeading = { anchor: string; following: string }
type PageEdge = { top: string[]; bottom: string[] }
const compactLine = (s: string) => s.normalize('NFKC').replace(/\s/gu, '')

// Use the same native PDF as the screenshot. Row grouping keeps Word's margin
// numbers separate from the manuscript text even when the PDF interleaves them.
function pageEdge(items: readonly ({ str: string; transform: number[] } | { type: string })[]): PageEdge {
  const rows = new Map<number, { x: number; text: string }[]>()
  for (const item of items) {
    if (!('str' in item) || !item.str.trim()) continue
    const y = Math.round(item.transform[5]), x = item.transform[4]
    const row = rows.get(y) ?? []
    row.push({ x, text: item.str })
    rows.set(y, row)
  }
  const lines = [...rows].sort(([a], [b]) => b - a).map(([, parts]) =>
    compactLine(parts.sort((a, b) => a.x - b.x).map(part => part.text).join('')))
  return { top: lines.slice(0, 8), bottom: lines.slice(-8) }
}

export function headingAcrossBoundary(bottom: string[], top: string[], headings: PaginationHeading[]) {
  const withMargin = (line: string, text: string, exact: boolean) => {
    const index = line.indexOf(text)
    return index >= 0 && /^\d{0,4}$/u.test(line.slice(0, index)) && (!exact || index + text.length === line.length)
  }
  for (const { anchor, following } of headings) {
    const title = compactLine(anchor), start = compactLine(following).slice(0, 18)
    if (start.length < 4) continue
    const at = bottom.findLastIndex(line => withMargin(line, title, true))
    if (at >= 0 && !bottom.slice(at + 1).some(line => withMargin(line, start, false)) &&
        top.some(line => withMargin(line, start, false))) return anchor
  }
  return undefined
}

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

export async function renderWordSnapshot(bytes: Uint8Array): Promise<Uint8Array> {
  const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer
  const result = await window.desktop?.renderNativeWordPreview?.(buffer)
  if (!result?.ok || !result.base64)
    throw new AgentWorkspaceAuthorityError('HOST_UNAVAILABLE',
      result?.error ?? 'Microsoft Word 原生复核不可用', 'none')
  return base64ToUint8Array(result.base64)
}

// 为当前内存活跃文档构造适配无头 printToPDF 的独立 HTML（注入物理纸张与页边距）
export function buildDocsVisualPrintHtml(
  editor: Editor,
  title: string,
  section?: AiSectionState,
  paragraphBreaks?: ReadonlyMap<Element, readonly string[]>,
): { html: string; paper?: { widthTwips: number; heightTwips: number } } {
  const baseHtml = buildStandaloneHtml(editor.view.dom as HTMLElement, { title, paragraphBreaks })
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
    async inspectPages(pdfBytes: Uint8Array, headings = []): Promise<AgentVisualPageInfo[]> {
      const pdfjs = await loadPdfjs()
      // 传入拷贝防止 Worker transfer 分离外层缓存字节
      const task = pdfjs.getDocument({ data: pdfBytes.slice(), useWasm: false })
      const pdfDoc = await task.promise
      try {
        const infos: AgentVisualPageInfo[] = []
        let previous: PageEdge | undefined
        for (let pageNumber = 1; pageNumber <= pdfDoc.numPages; pageNumber++) {
          const page = await pdfDoc.getPage(pageNumber)
          const viewport = page.getViewport({ scale: 1 })
          if (headings.length && pdfDoc.numPages > 1) {
            const edge = pageEdge((await page.getTextContent()).items)
            if (previous) {
              const anchor = headingAcrossBoundary(previous.bottom, edge.top, headings)
              if (anchor) infos[infos.length - 1].separatedHeading = anchor
            }
            previous = edge
          }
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
  let inflight: { revision: string; native: boolean; promise: Promise<CachedVisualPdf> } | null = null

  const ensurePdfForRevision = async (): Promise<CachedVisualPdf> => {
    deps.current()
    const editor = deps.getEditor()
    if (!editor || editor.isDestroyed) {
      throw new AgentWorkspaceAuthorityError('HOST_UNAVAILABLE', 'Word editor is not available', 'none')
    }
    const rev = deps.revision()
    const native = deps.useNativePdf?.() === true
    if (cached?.revision === rev && cached.native === native) return cached
    if (inflight?.revision === rev && inflight.native === native) return inflight.promise

    const promise = (async (): Promise<CachedVisualPdf> => {
      if (typeof document !== 'undefined' && document.fonts?.ready) {
        await document.fonts.ready.catch(() => {})
      }
      let bytes = native ? await deps.renderNativePdf?.() : undefined
      if (native && !bytes?.length) {
        throw new AgentWorkspaceAuthorityError('HOST_UNAVAILABLE', 'Microsoft Word did not return a native PDF', 'none')
      }
      if (!bytes) {
        const { html, paper } = buildDocsVisualPrintHtml(editor, deps.title(), deps.firstSection(), deps.paragraphBreaks?.())
        bytes = await deps.renderPdfBytes(html, paper)
      }
      const pages = await renderer.inspectPages(bytes, native ? deps.paginationHeadings?.() : undefined)
      const entry: CachedVisualPdf = {
        revision: rev,
        native,
        bytes,
        pageCount: pages.length,
        pages,
      }
      // 仅当期间文档版本未变化时写入缓存，避免旧版本污染缓存
      if (deps.revision() === rev) cached = entry
      return entry
    })()

    inflight = { revision: rev, native, promise }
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
        ...(entry.native ? { renderer: 'microsoft-word' as const } : {}),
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
        ...(entry.native ? { renderer: 'microsoft-word' as const } : {}),
        pages: rendered.pages,
      }
    },
  }
}
