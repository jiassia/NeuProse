import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

import { BrowserWindow, dialog } from 'electron'

import { isHeadlessMode, showSaveDialogWithMemory } from '@neuprose/electron-utils'

import { atomicWriteFile } from './atomic-write'
import { evenPageRanges, stitchPlan, type PageVariant } from './pdf-page-variants'
import { printOptionsFor } from './print-options'
import { printPdfViaCups, printToPdfOptionsFor } from '@neuprose/electron-utils/print-cups'

import type { IpcMainInvokeEvent, WebContents } from 'electron'
import type { PDFDocument } from 'pdf-lib'
import type {
  WorkbookExportPdfRequest,
  WorkbookExportPdfResult,
  WorkbookPrintResult,
} from '../shared/desktop-api'

export async function renderAgentPdf(request: WorkbookExportPdfRequest): Promise<Uint8Array> {
  const window = new BrowserWindow({
    show: false,
    webPreferences: {
      sandbox: true,
      javascript: false,
      nodeIntegration: false,
      contextIsolation: true,
      partition: 'sheets-agent-print',
    },
  })
  try {
    window.webContents.session.webRequest.onBeforeRequest((details, callback) =>
      callback({ cancel: !details.url.startsWith('data:') && details.url !== 'about:blank' }),
    )
    window.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
    await window.loadURL(
      'data:text/html;charset=utf-8;base64,' + Buffer.from(request.html).toString('base64'),
    )
    return new Uint8Array(await renderPdf(window.webContents, request))
  } finally {
    window.destroy()
  }
}

export async function exportPdf(
  event: IpcMainInvokeEvent,
  request: WorkbookExportPdfRequest,
): Promise<WorkbookExportPdfResult> {
  const parent = BrowserWindow.fromWebContents(event.sender)
  const dialogOptions = {
    defaultPath: request.fileName,
    filters: [{ name: 'PDF', extensions: ['pdf'] }],
  }

  const selection =
    isHeadlessMode() && request.outPath
      ? { canceled: false as const, filePath: request.outPath }
      : await showSaveDialogWithMemory(dialog, parent, dialogOptions)
  if (selection.canceled || !selection.filePath) return { canceled: true }

  const workDir = await mkdtemp(join(tmpdir(), 'ai-excel-pdf-'))
  const htmlPath = join(workDir, 'print.html')
  const window = new BrowserWindow({
    show: false,
    webPreferences: { sandbox: true, javascript: false },
  })
  try {
    await writeFile(htmlPath, request.html, 'utf8')
    await window.loadFile(htmlPath)
    const pdf = await renderPdf(window.webContents, request)
    await atomicWriteFile(selection.filePath, pdf)
    return { canceled: false, path: selection.filePath }
  } finally {
    window.destroy()
    await rm(workDir, { recursive: true, force: true })
  }
}

export async function printWorkbook(
  event: IpcMainInvokeEvent,
  request: WorkbookExportPdfRequest,
): Promise<WorkbookPrintResult> {
  const owner = BrowserWindow.fromWebContents(event.sender)
  const workDir = await mkdtemp(join(tmpdir(), 'ai-excel-print-'))
  const htmlPath = join(workDir, 'print.html')
  const window = new BrowserWindow({
    show: false,
    ...(owner && !owner.isDestroyed() ? { parent: owner } : {}),

    ...(process.platform === 'win32' && request.deviceName === undefined
      ? { width: 900, height: 700, autoHideMenuBar: true, closable: false, skipTaskbar: true }
      : {}),
    webPreferences: { sandbox: true, javascript: false },
  })
  try {
    await writeFile(htmlPath, request.html, 'utf8')
    await window.loadFile(htmlPath)
    if (process.platform === 'win32' && request.deviceName === undefined) {
      window.show()
      window.focus()
    }
    const printOpts = printOptionsFor(request)

    if (process.platform === 'darwin' && printOpts.silent) {
      const printed = await window.webContents.printToPDF({
        ...printToPdfOptionsFor({
          marginsIn: request.margins,
          landscape: request.landscape,
          scale: request.scale,
        }),

        pageSize: request.pageSize,
        preferCSSPageSize: true,
      })
      return printPdfViaCups(printed, printOpts)
    }
    const outcome = await new Promise<{ success: boolean; failureReason: string }>((resolve) => {
      window.webContents.print(printOpts, (success, failureReason) =>
        resolve({ success, failureReason }),
      )
    })
    if (outcome.success) return { ok: true }
    return outcome.failureReason === 'Print job canceled'
      ? { ok: false }
      : { ok: false, error: outcome.failureReason }
  } catch (error: unknown) {
    return { ok: false, error: error instanceof Error ? error.message : String(error) }
  } finally {
    window.destroy()
    await rm(workDir, { recursive: true, force: true })
  }
}

interface TemplatePair {
  readonly headerTemplate?: string | undefined
  readonly footerTemplate?: string | undefined
}

async function printPass(
  contents: WebContents,
  request: WorkbookExportPdfRequest,
  templates: TemplatePair | undefined,
  pageRanges?: string,
): Promise<Buffer> {
  return contents.printToPDF({
    landscape: request.landscape,
    pageSize: request.pageSize,
    margins: request.margins,
    scale: request.scale,

    preferCSSPageSize: true,
    printBackground: true,
    ...(pageRanges === undefined ? {} : { pageRanges }),
    ...(templates
      ? {
          displayHeaderFooter: true,
          headerTemplate: templates.headerTemplate ?? '<span></span>',
          footerTemplate: templates.footerTemplate ?? '<span></span>',
        }
      : {}),
  })
}

async function renderPdf(
  contents: WebContents,
  request: WorkbookExportPdfRequest,
): Promise<Buffer> {
  const oddTemplates: TemplatePair | undefined =
    request.headerTemplate !== undefined || request.footerTemplate !== undefined
      ? { headerTemplate: request.headerTemplate, footerTemplate: request.footerTemplate }
      : undefined
  const flags = {
    hasFirst: request.firstPage !== undefined,
    hasEven: request.evenPages !== undefined,
  }
  const showHeaderFooter = oddTemplates !== undefined || flags.hasFirst || flags.hasEven
  const odd = await printPass(
    contents,
    request,
    showHeaderFooter ? (oddTemplates ?? {}) : undefined,
  )
  if (!flags.hasFirst && !flags.hasEven) return odd

  const { PDFDocument: PdfDocument } = await import('pdf-lib')
  const oddDocument = await PdfDocument.load(odd)
  const total = oddDocument.getPageCount()
  const passes: Partial<Record<PageVariant, PDFDocument>> = { odd: oddDocument }
  if (request.firstPage !== undefined && total >= 1) {
    const first = await printPass(contents, request, request.firstPage, '1')
    passes.first = await PdfDocument.load(first)
  }
  const evenRanges = evenPageRanges(total)
  if (request.evenPages !== undefined && evenRanges !== '') {
    const even = await printPass(contents, request, request.evenPages, evenRanges)
    passes.even = await PdfDocument.load(even)
  }
  const merged = await PdfDocument.create()
  for (const step of stitchPlan(total, flags)) {

    const source = passes[step.source]
    const [page] =
      source !== undefined && step.index < source.getPageCount()
        ? await merged.copyPages(source, [step.index])
        : await merged.copyPages(oddDocument, [step.page - 1])
    if (page) merged.addPage(page)
  }
  return Buffer.from(await merged.save())
}
