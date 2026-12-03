import { rectHeight } from '../geometry'
import type { Span, TextBlock } from '../ir'
import { isNoSpaceScript } from '../script'
import type { Paragraph, TextRun } from '../../../pptx-engine/src/types'

const TRAILING_HYPHEN = /[-­‐]$/

export interface TextBlockOptions {

  hardBreaks?: boolean
}

function runFromSpan(span: Span, scale: number): TextRun | null {

  if (span.invisible) return null
  const run: TextRun = { text: span.text }
  if (span.bold) run.bold = true
  if (span.italic) run.italic = true
  if (span.underline) run.underline = true
  if (span.strike) run.strike = true
  if (span.fontSize > 0) run.fontSize = span.fontSize * scale
  if (span.fontFamily) run.fontFamily = span.fontFamily
  run.color = `#${span.color || '000000'}`
  if (span.highlight) run.highlight = `#${span.highlight}`
  if (span.charSpacingPt !== undefined && span.charSpacingPt !== 0) {
    run.letterSpacing = span.charSpacingPt * scale
  }
  return run
}

const sameRunStyle = (a: TextRun, b: TextRun): boolean =>
  a.bold === b.bold &&
  a.italic === b.italic &&
  a.underline === b.underline &&
  a.strike === b.strike &&
  a.fontSize === b.fontSize &&
  a.fontFamily === b.fontFamily &&
  a.color === b.color &&
  a.highlight === b.highlight &&
  a.letterSpacing === b.letterSpacing

function pushRun(runs: TextRun[], run: TextRun): void {
  const last = runs[runs.length - 1]
  if (last && sameRunStyle(last, run)) last.text += run.text
  else runs.push(run)
}

export function blockRuns(block: TextBlock, scale = 1, opts: TextBlockOptions = {}): TextRun[] {
  const hardBreaks = opts.hardBreaks ?? true
  const runs: TextRun[] = []
  for (const [i, line] of block.lines.entries()) {
    if (i > 0) {
      const prevLine = block.lines[i - 1]!
      const last = runs[runs.length - 1]
      const lastSpan = prevLine.spans[prevLine.spans.length - 1]
      const nextSpan = line.spans[0]
      if (hardBreaks || line.hardBreakBefore) {
        if (last) last.text += '\n'
        else runs.push({ text: '\n' })
      } else if (prevLine.endsWithHyphen && last) {
        last.text = last.text.replace(TRAILING_HYPHEN, '')
      } else if (
        last &&
        lastSpan &&
        nextSpan &&
        !isNoSpaceScript(lastSpan.script) &&
        !isNoSpaceScript(nextSpan.script)
      ) {
        last.text += ' '
      }
    }
    for (const span of line.spans) {
      const run = runFromSpan(span, scale)
      if (run) pushRun(runs, run)
    }
  }

  return runs.filter((r) => r.text !== '')
}

export function textBlockParagraph(
  block: TextBlock,
  scale = 1,
  opts: TextBlockOptions = {},
): Paragraph {
  const runs = blockRuns(block, scale, opts)

  if (block.list?.marker !== undefined && runs.length > 0) {
    runs.unshift({ ...runs[0]!, text: `${block.list.marker.trimEnd()} ` })
  }

  if (block.tocEntry && runs.length > 0) {
    runs.push({ ...runs[runs.length - 1]!, text: `\t${block.tocEntry.pageNumber}` })
  }
  const p: Paragraph = { runs }
  if (block.align !== 'left') p.align = block.align
  if (block.dir === 'rtl') {
    p.rtl = true
    if (!p.align) p.align = 'right'
  }
  if (block.lines.length > 0) {
    const pitch = (rectHeight(block.box) / block.lines.length) * scale
    if (pitch > 0) p.lineExact = pitch
  }
  return p
}
