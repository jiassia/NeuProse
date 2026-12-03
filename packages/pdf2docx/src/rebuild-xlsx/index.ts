import {
  extractIrDocument,
  isScannedDocument,
  type ConvertOptions,
  type PageResult,
} from '../pipeline'
import { applyOutputFontSubstitutions } from '../rebuild/fontmap'
import { rebuildXlsx } from './rebuild'

export interface ConvertXlsxResult {
  xlsx: Uint8Array
  pages: number

  warnings: string[]

  pageResults: PageResult[]

  scannedDocument: boolean
}

export async function convertPdfToXlsx(
  pdf: Uint8Array,
  opts: ConvertOptions,
): Promise<ConvertXlsxResult> {
  const { irPages, warnings, pageResults, furnitureHf } = extractIrDocument(pdf, {
    ...opts,
    cellData: true,
  })

  applyOutputFontSubstitutions(irPages, [])
  const { xlsx, warnings: xlsxWarnings } = await rebuildXlsx(irPages, furnitureHf)
  return {
    xlsx,
    pages: irPages.length,
    warnings: [...warnings, ...xlsxWarnings],
    pageResults,
    scannedDocument: isScannedDocument(pageResults, irPages.length),
  }
}

export { rebuildXlsx } from './rebuild'
export { parseCellValue, type ParsedCell } from './numbers'
export { ptToColumnChars, flattenBlockText } from './rebuild'
