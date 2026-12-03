import { verifyFormulaRendering } from './equation-render'

import type { RenderSlide } from '@neuprose/pptx-render'
import type { ExportPdfPage } from '../shared/ipc'
import { collectExportFontCss } from './export-fonts'
import { rasterizeSlideNode, renderSlidesToPngBase64 } from './export-render'
import { renderSlideToSvg } from './export-svg'
import { assertSlideImagesReady, SlideImageResourceError } from './image-loader'

export interface PdfExportPages {
  pages: ExportPdfPage[]
  fontCss: string
  formulaRendering: import('../shared/ipc').FormulaRenderingReceipt
}

export async function renderSlidesToPdfPages(
  slides: RenderSlide[],
  images: Map<string, HTMLImageElement>,
  options: { rasterPages?: boolean } = {},
): Promise<PdfExportPages> {

  const snapshotImages = new Map(images)
  assertSlideImagesReady(slides, snapshotImages)
  const formulaRendering = await verifyFormulaRendering(slides)
  if (formulaRendering.status !== 'passed') throw new Error('Formula typesetting verification failed')
  if (options.rasterPages) {
    const pngs = await renderSlidesToPngBase64(slides, snapshotImages, 1)
    return { pages: pngs.map((png) => ({ png })), fontCss: '', formulaRendering }
  }
  const pages: ExportPdfPage[] = []
  const fonts = new Set<string>()
  for (const [i, slide] of slides.entries()) {
    try {
      const page = await renderSlideToSvg(slide, snapshotImages, {
        rasterizeNode: (node) => rasterizeSlideNode(node, slide, snapshotImages),
        idPrefix: `p${i + 1}-`,
      })
      for (const f of page.fontFamilies) fonts.add(f)
      pages.push({ svg: page.svg })
    } catch (error) {
      if (error instanceof SlideImageResourceError) throw error
      const [png] = await renderSlidesToPngBase64([slide], snapshotImages)
      pages.push({ png: png ?? '' })
    }
  }
  let fontCss = ''
  try {
    fontCss = await collectExportFontCss(fonts)
  } catch {

  }
  return { pages, fontCss, formulaRendering }
}
