import {
  extractIrDocument,
  isScannedDocument,
  type ConvertOptions,
  type PageResult,
} from '../pipeline'
import { applyOutputFontSubstitutions } from '../rebuild/fontmap'
import { rebuildPptx } from './rebuild'

export interface ConvertPptxResult {
  pptx: Uint8Array
  pages: number

  warnings: string[]

  pageResults: PageResult[]

  scannedDocument: boolean
}

export async function convertPdfToPptx(
  pdf: Uint8Array,
  opts: ConvertOptions,
): Promise<ConvertPptxResult> {
  const { irPages, warnings, pageResults } = extractIrDocument(pdf, {
    ...opts,
    absoluteLayout: true,
  })

  applyOutputFontSubstitutions(irPages, [])
  const pptx = await rebuildPptx(irPages)
  return {
    pptx,
    pages: irPages.length,
    warnings,
    pageResults,
    scannedDocument: isScannedDocument(pageResults, irPages.length),
  }
}

export { rebuildPptx } from './rebuild'
export { textBlockParagraph, blockRuns } from './text'
export { tableGridOptions, type PageMapper } from './table'
