import { createBlankPptx, insertBlankSlide, openPptx, savePptx } from '@neuprose/pptx-engine'
import { runTxn } from '@neuprose/pptx-ops'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'
import { MAX_OUTLINE_SLIDES, outlineToOps, parsePptxOutline } from './mcp/pptx-outline'

const maxOutlineLength = 200_000

export const projectPptxOutline = {
  type: 'string', minLength: 1, maxLength: maxOutlineLength,
  description: 'Markdown with 1–100 slides. Start each slide with "# Title". Use "- bullet", "1. item" or "## bold line" inside a slide.',
}

export async function createProjectPptx(outline: unknown) {
  if (typeof outline !== 'string' || outline.length > maxOutlineLength || !/^#\s+\S/u.test(outline.trim()))
    throw new RuntimeError('INVALID_ARGUMENT', 'Supply a Markdown outline beginning with # Title.')
  const slides = parsePptxOutline('markdown', outline.trim())
  if (slides.length < 1 || slides.length > MAX_OUTLINE_SLIDES || slides.some(slide => !slide.title))
    throw new RuntimeError('INVALID_ARGUMENT', 'Use 1–100 slides, each starting with a separate # Title line.')

  const opened = await openPptx(await createBlankPptx())
  // Transaction planning resolves every target before applying any operation.
  // Allocate the pages first so all text boxes can be validated together.
  for (let i = 1; i < slides.length; i++) {
    if (!insertBlankSlide(opened, i - 1)) throw new RuntimeError('SAVE_FAILED', 'Could not allocate a presentation slide.')
  }
  const ops = outlineToOps(slides).filter(op => op.op === 'addElement')
  const result = runTxn(opened, { isolation: 'atomic', ops })
  if (!result.applied) throw new RuntimeError('INVALID_ARGUMENT', result.failures?.[0]?.error ?? 'Invalid presentation outline.')

  const bytes = Buffer.from(await savePptx(opened))
  const { deck } = await openPptx(bytes)
  if (deck.slides.length !== slides.length || deck.slides.some((slide, index) => {
    const expected = slides[index]!
    const text = slide.elements.flatMap(element => element.type === 'text' || element.type === 'shape'
      ? element.text?.paragraphs.map(p => p.runs.map(run => run.text).join('')) ?? [] : [])
    const lines = [expected.title, ...expected.paragraphs.map(p => p.text)]
    return text.length !== lines.length || lines.some((line, i) => text[i] !== line)
  })) throw new RuntimeError('SAVE_FAILED', 'Reopening the generated presentation did not reproduce its editable text.')
  return { bytes, slideCount: slides.length }
}
