import type { RenderSlide } from '@neuprose/pptx-render'
import { suggestFileName } from '@neuprose/ui'
import { textForModel } from './ai/redact-view'

function modelTextOfDeck(slides: readonly RenderSlide[]): string {
  const blocks: string[] = []
  for (const [index, slide] of slides.entries()) {
    const text = slide.nodes
      .map((node) => textForModel(node))
      .filter((line) => line.trim())
      .join('\n')
    blocks.push(`## Slide ${index + 1}\n${text}`)
  }
  return blocks.join('\n\n')
}

export async function modelSaveAsName(slides: readonly RenderSlide[]): Promise<string> {
  return suggestFileName({ content: modelTextOfDeck(slides) })
}
