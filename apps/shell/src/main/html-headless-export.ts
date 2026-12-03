import { pathToFileURL } from 'node:url'
import { BrowserWindow } from 'electron'
import { atomicWriteFile, type HeadlessExportFormat } from '@neuprose/electron-utils'
import { convertHtmlToDocx } from '../../../../packages/html2docx/src'
import { ElectronBrowserDriver } from '../../../../packages/html2docx/src/drivers/electron'

const HTML2DOCX_VIEWPORT = { width: 794, height: 1123, deviceScaleFactor: 2 }
const HTML_EXPORT_TIMEOUT_MS = 180_000

async function raceTimeout<T>(
  promise: Promise<T>,
  onTimeout: () => void,
  label: string,
): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    return await Promise.race([
      promise,
      new Promise<never>((_, reject) => {
        timer = setTimeout(() => {
          onTimeout()
          reject(new Error(`${label} timed out after ${HTML_EXPORT_TIMEOUT_MS}ms`))
        }, HTML_EXPORT_TIMEOUT_MS)
      }),
    ])
  } finally {
    if (timer) clearTimeout(timer)
  }
}

async function exportHtmlToPdf(input: string, outPath: string): Promise<void> {

  const printWin = new BrowserWindow({
    show: false,
    webPreferences: { sandbox: true, javascript: false },
  })
  printWin.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
  printWin.webContents.on('will-prevent-unload', (event) => event.preventDefault())
  try {
    const pdfBuffer = await raceTimeout(
      (async () => {
        await printWin.loadFile(input)
        return await printWin.webContents.printToPDF({
          pageSize: 'A4',
          printBackground: true,
          margins: { top: 0.6, bottom: 0.6, left: 0.6, right: 0.6 },
        })
      })(),
      () => {
        if (!printWin.isDestroyed()) printWin.destroy()
      },
      'html to pdf export',
    )
    await atomicWriteFile(outPath, pdfBuffer)
  } finally {
    if (!printWin.isDestroyed()) printWin.destroy()
  }
}

async function exportHtmlToDocx(input: string, outPath: string): Promise<void> {
  let driver: ElectronBrowserDriver | null = await ElectronBrowserDriver.create(HTML2DOCX_VIEWPORT)
  try {
    const { docx } = await raceTimeout(
      convertHtmlToDocx({ url: pathToFileURL(input).href }, driver),
      () => {
        if (driver && !driver.isWindowDestroyed()) driver.destroyNow()
        driver = null
      },
      'html to docx export',
    )
    await atomicWriteFile(outPath, Buffer.from(docx))
  } finally {
    await driver?.close()
  }
}

export async function exportHtmlHeadless(
  input: string,
  outPath: string,
  format: HeadlessExportFormat,
): Promise<void> {
  if (format === 'docx') {
    await exportHtmlToDocx(input, outPath)
    return
  }
  if (format === 'pdf') {
    await exportHtmlToPdf(input, outPath)
    return
  }
  throw new Error(`html headless export does not support target format: ${format}`)
}
