import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { convertPdfToDocx, PdfLoadError } from '../../../../packages/pdf2docx/src'
import type { ConvertResult, OcrEngine, PdfiumModule } from '../../../../packages/pdf2docx/src'
import {
  createVisionOcrEngine,
  createWindowsOcrEngine,
} from '../../../../packages/pdf2docx/src/ocr-vision'
import { pdfiumWasmPath } from '../../../pdf/src/main/wasm-path'

export type { ConvertResult, PageResult } from '../../../../packages/pdf2docx/src'
export { PdfLoadError } from '../../../../packages/pdf2docx/src'

let ocrEngine: OcrEngine | null | undefined
function ensureOcrEngine(): OcrEngine | null {
  if (ocrEngine !== undefined) return ocrEngine
  const here = dirname(fileURLToPath(import.meta.url))
  const helper = process.platform === 'darwin' ? 'vision-ocr' : 'win-ocr.exe'
  const create = process.platform === 'darwin' ? createVisionOcrEngine : createWindowsOcrEngine
  const candidates = [
    ...(process.resourcesPath ? [join(process.resourcesPath, 'ocr', helper)] : []),
    join(here, '../../../../packages/pdf2docx/ocr-helper', helper),
  ]
  ocrEngine = null
  for (const path of candidates) {
    const engine = create(path)
    if (engine) {
      ocrEngine = engine
      break
    }
  }
  return ocrEngine
}

let pdfiumPromise: Promise<PdfiumModule> | null = null

export function ensurePdfium(): Promise<PdfiumModule> {
  pdfiumPromise ??= (async () => {
    const { init } = (await import('@embedpdf/pdfium')) as unknown as {
      init(overrides: object): Promise<object>
    }
    const raw = readFileSync(pdfiumWasmPath())

    const wasmBinary = raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength)

    const wrapped = (await init({ wasmBinary, thisProgram: 'neuprose-pdf' })) as {
      pdfium?: unknown
    }
    const m = (wrapped.pdfium ?? wrapped) as PdfiumModule & { _PDFiumExt_Init(): void }
    m._PDFiumExt_Init()
    return m
  })()
  return pdfiumPromise
}

export async function convertPdfFileToDocxLocal(
  pdfPath: string,
  onProgress?: (page: number, total: number) => void,
  password?: string,
): Promise<ConvertResult> {
  const pdfium = await ensurePdfium()
  const bytes = readFileSync(pdfPath)
  const pdf = new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const ocr = ensureOcrEngine()
  return convertPdfToDocx(pdf, {
    pdfium,
    ...(ocr ? { ocr } : {}),
    ...(onProgress !== undefined ? { onProgress } : {}),
    ...(password !== undefined ? { password } : {}),
  })
}

export async function convertWithPasswordRetry<T>(
  convert: (password: string | undefined) => Promise<T>,
  promptPassword: (retry: boolean) => Promise<string | null>,
): Promise<T | null> {
  let password: string | undefined
  for (;;) {
    try {
      return await convert(password)
    } catch (err) {
      if (!(err instanceof PdfLoadError) || err.code !== 'password-required') throw err
      const entered = await promptPassword(password !== undefined)
      if (entered === null) return null
      password = entered
    }
  }
}

export function convertPdfFileToDocxLocalWithPrompt(
  pdfPath: string,
  promptPassword: (retry: boolean) => Promise<string | null>,
  onProgress?: (page: number, total: number) => void,
): Promise<ConvertResult | null> {
  return convertWithPasswordRetry(
    (password) => convertPdfFileToDocxLocal(pdfPath, onProgress, password),
    promptPassword,
  )
}
