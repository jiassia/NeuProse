import { openPptContainer } from './container'
import { parsePptPresentation } from './ppt'
import { writePptxPresentation } from './pptx-writer'

export { LegacyPptError, LEGACY_PPT_ERROR_CODES, type LegacyPptErrorCode } from './errors'
export type { PptPresentation, PptSlide, PptSlideText } from './ppt'
export { parsePptPresentation } from './ppt'

export interface PptConversionResult {

  bytes: Uint8Array
  slideCount: number

  warnings: string[]
}

export async function convertPptToPptx(bytes: Uint8Array): Promise<PptConversionResult> {
  const container = openPptContainer(bytes)
  const presentation = parsePptPresentation(container.document, container.currentUser)
  const out = await writePptxPresentation(presentation)
  const warnings: string[] = []
  warnings.push('shapes land as stacked text boxes; the original geometry is a later stage')
  warnings.push('text formatting (runs, indents, autofit) is a later stage')
  return { bytes: out, slideCount: presentation.slides.length, warnings }
}
