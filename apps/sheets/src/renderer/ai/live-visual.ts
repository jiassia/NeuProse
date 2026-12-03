import type { LiveAuthorityVisualHandler } from '@neuprose/electron-utils/agent-workspace-live'
import {
  AgentWorkspaceAuthorityError,
  type AgentWorkspaceRequest,
} from '@neuprose/electron-utils/agent-workspace-wire'

export function sheetsVisual(
  revision: () => string,
  print: () => Promise<Uint8Array>,
  authorize: (request: AgentWorkspaceRequest) => void,
): LiveAuthorityVisualHandler {
  let cache: { revision: string; bytes: Uint8Array } | undefined
  async function open(request: AgentWorkspaceRequest) {
    authorize(request)
    const start = revision()
    const bytes = cache?.revision === start ? cache.bytes : await print()
    authorize(request)
    if (revision() !== start)
      throw new AgentWorkspaceAuthorityError(
        'REVISION_CONFLICT',
        'Workbook changed while printing; retry',
        'none',
      )
    cache = { revision: start, bytes }
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
    pdfjs.GlobalWorkerOptions.workerSrc = (
      await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs?url')
    ).default
    const task = pdfjs.getDocument({ data: bytes.slice() })
    const pdf = await task.promise
    const assertCurrent = () => {
      authorize(request)
      if (revision() !== start)
        throw new AgentWorkspaceAuthorityError(
          'REVISION_CONFLICT',
          'Workbook changed during page capture',
          'none',
        )
    }
    return { pdf, task, start, assertCurrent }
  }
  return {
    async status(request) {
      const { pdf, task, start, assertCurrent } = await open(request)
      try {
        assertCurrent()
        return { documentKind: 'sheets', revision: start, pageCount: pdf.numPages }
      } finally {
        await task.destroy()
      }
    },
    async capturePages(input, request) {
      const { pdf, task, start, assertCurrent } = await open(request)
      try {
        const pages = []
        for (const pageNumber of input.pages ?? [1]) {
          if (pageNumber < 1 || pageNumber > pdf.numPages)
            throw new AgentWorkspaceAuthorityError(
              'INVALID_ARGUMENT',
              `Page must be in 1..${pdf.numPages}`,
              'none',
            )
          const page = await pdf.getPage(pageNumber)
          const viewport = page.getViewport({ scale: (input.dpi ?? 144) / 72 })
          if (viewport.width * viewport.height > 16_000_000)
            throw new AgentWorkspaceAuthorityError(
              'PAYLOAD_LIMIT',
              'Reduce the capture DPI',
              'none',
            )
          const canvas = document.createElement('canvas')
          canvas.width = Math.ceil(viewport.width)
          canvas.height = Math.ceil(viewport.height)
          try {
            await page.render({ canvas, viewport }).promise
            pages.push({
              pageNumber,
              widthPx: canvas.width,
              heightPx: canvas.height,
              pngBase64: canvas.toDataURL('image/png').split(',')[1]!,
            })
          } finally {
            canvas.width = canvas.height = 0
            page.cleanup()
          }
        }
        assertCurrent()
        return { documentKind: 'sheets', revision: start, pageCount: pdf.numPages, pages }
      } finally {
        await task.destroy()
      }
    },
  }
}
