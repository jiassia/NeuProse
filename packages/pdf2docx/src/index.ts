export { cropPaperRegion, type PaperRegion } from './paper-region'
import { extractIrDocument, isScannedDocument, type ConvertOptions } from './pipeline'
import type { PageResult } from './pipeline'
import { rebuildDocx } from './rebuild'

export type { PdfiumModule, PdfLoadErrorCode } from './extract/pdfium'
export { PdfLoadError } from './extract/pdfium'
export * from './ir'
export * from './geometry'
export * from './script'
export * as extract from './extract'
export * as analyze from './analyze'
export * as rebuild from './rebuild'
export type { ConvertOptions, PageResult, IrDocument } from './pipeline'
export { extractIrDocument } from './pipeline'
export type { OcrEngine, OcrLine, OcrChar } from './ocr'
export { convertPdfToPptx, type ConvertPptxResult } from './rebuild-pptx'
export { convertPdfToXlsx, type ConvertXlsxResult } from './rebuild-xlsx'

export interface ConvertResult {
  docx: Uint8Array
  pages: number

  warnings: string[]

  pageResults: PageResult[]

  scannedDocument: boolean
}

export async function convertPdfToDocx(
  pdf: Uint8Array,
  opts: ConvertOptions,
): Promise<ConvertResult> {
  const { irPages, warnings, pageResults, furnitureHf } = extractIrDocument(pdf, opts)
  const docx = await rebuildDocx(irPages, { furnitureHf })
  return {
    docx,
    pages: irPages.length,
    warnings,
    pageResults,
    scannedDocument: isScannedDocument(pageResults, irPages.length),
  }
}
