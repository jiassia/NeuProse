import { readFileSync } from 'node:fs'
import { convertPdfToPptx } from '../../../../packages/pdf2docx/src'
import type { ConvertPptxResult } from '../../../../packages/pdf2docx/src'
import { convertWithPasswordRetry, ensurePdfium } from './pdf2docx-local'

export type { ConvertPptxResult } from '../../../../packages/pdf2docx/src'

export async function convertPdfFileToPptxLocal(
  pdfPath: string,
  onProgress?: (page: number, total: number) => void,
  password?: string,
): Promise<ConvertPptxResult> {
  const pdfium = await ensurePdfium()
  const bytes = readFileSync(pdfPath)
  const pdf = new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  return convertPdfToPptx(pdf, {
    pdfium,
    ...(onProgress !== undefined ? { onProgress } : {}),
    ...(password !== undefined ? { password } : {}),
  })
}

export function convertPdfFileToPptxLocalWithPrompt(
  pdfPath: string,
  promptPassword: (retry: boolean) => Promise<string | null>,
  onProgress?: (page: number, total: number) => void,
): Promise<ConvertPptxResult | null> {
  return convertWithPasswordRetry(
    (password) => convertPdfFileToPptxLocal(pdfPath, onProgress, password),
    promptPassword,
  )
}
