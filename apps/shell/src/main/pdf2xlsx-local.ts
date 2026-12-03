import { readFileSync } from 'node:fs'
import { convertPdfToXlsx } from '../../../../packages/pdf2docx/src'
import type { ConvertXlsxResult } from '../../../../packages/pdf2docx/src'
import { convertWithPasswordRetry, ensurePdfium } from './pdf2docx-local'

export type { ConvertXlsxResult } from '../../../../packages/pdf2docx/src'

export async function convertPdfFileToXlsxLocal(
  pdfPath: string,
  onProgress?: (page: number, total: number) => void,
  password?: string,
): Promise<ConvertXlsxResult> {
  const pdfium = await ensurePdfium()
  const bytes = readFileSync(pdfPath)
  const pdf = new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  return convertPdfToXlsx(pdf, {
    pdfium,
    ...(onProgress !== undefined ? { onProgress } : {}),
    ...(password !== undefined ? { password } : {}),
  })
}

export function convertPdfFileToXlsxLocalWithPrompt(
  pdfPath: string,
  promptPassword: (retry: boolean) => Promise<string | null>,
  onProgress?: (page: number, total: number) => void,
): Promise<ConvertXlsxResult | null> {
  return convertWithPasswordRetry(
    (password) => convertPdfFileToXlsxLocal(pdfPath, onProgress, password),
    promptPassword,
  )
}
