import type { PDFDocumentProxy } from 'pdfjs-dist'
import { AnnotationMode } from 'pdfjs-dist/legacy/build/pdf.mjs'
import {
  AgentWorkspaceAuthorityError,
  type AgentVisualCapturedPage,
} from '../../../../../packages/electron-utils/src/agent-workspace-wire'

export async function renderPdfLivePages(
  doc: PDFDocumentProxy,
  numbers: number[],
  dpi: number,
  check: () => void,
): Promise<AgentVisualCapturedPage[]> {
  const pages: AgentVisualCapturedPage[] = []
  let encodedLength = 0
  for (const pageNumber of numbers) {
    check()
    const page = await doc.getPage(pageNumber)
    const viewport = page.getViewport({ scale: dpi / 72 })
    const widthPx = Math.ceil(viewport.width),
      heightPx = Math.ceil(viewport.height)
    if (!(
      widthPx > 0 &&
      heightPx > 0 &&
      widthPx <= 8192 &&
      heightPx <= 8192 &&
      widthPx * heightPx <= 12_000_000
    ))
      throw new AgentWorkspaceAuthorityError(
        'PAYLOAD_LIMIT',
        'PDF canvas exceeds pixel budget; retry with lower dpi',
      )
    check()
    const canvas = document.createElement('canvas')
    try {
      canvas.width = widthPx
      canvas.height = heightPx
      await page.render({ canvas, viewport, annotationMode: AnnotationMode.ENABLE_STORAGE }).promise
      // 没有原生外观流的便笺由 PDF.js 的交互层显示，离屏画布补画其位置。
      const annotations = await page.getAnnotations({ intent: 'display' })
      const ctx = canvas.getContext('2d')
      for (const note of annotations) {
        if (
          note.subtype !== 'Text' ||
          note.hasAppearance ||
          note.inReplyTo ||
          !Array.isArray(note.rect) ||
          !ctx ||
          Number(note.annotationFlags) & 35
        )
          continue
        const [a, b, c, d, e, f] = viewport.transform as [
          number,
          number,
          number,
          number,
          number,
          number,
        ]
        const [l, bot, r, t] = note.rect as [number, number, number, number]
        const [x1, y1, x2, y2] = [
          a * l + c * bot + e,
          b * l + d * bot + f,
          a * r + c * t + e,
          b * r + d * t + f,
        ]
        ctx.fillStyle = '#ffdf59'
        ctx.strokeStyle = '#514525'
        ctx.fillRect(Math.min(x1, x2), Math.min(y1, y2), Math.abs(x2 - x1), Math.abs(y2 - y1))
        ctx.strokeRect(Math.min(x1, x2), Math.min(y1, y2), Math.abs(x2 - x1), Math.abs(y2 - y1))
      }
      check()
      const pngBase64 = canvas.toDataURL('image/png').split(',')[1]
      if (!pngBase64 || (encodedLength += pngBase64.length) > 16_000_000)
        throw new AgentWorkspaceAuthorityError(
          'PAYLOAD_LIMIT',
          'PDF PNG exceeds capture budget; retry with lower dpi',
        )
      pages.push({ pageNumber, widthPx, heightPx, pngBase64 })
    } finally {
      canvas.width = 0
      canvas.height = 0
    }
  }
  return pages
}
