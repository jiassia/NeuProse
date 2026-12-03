import type { PageBlock, PageSection } from '../ir'

const EMIT_MIN_PT = 2

const NEG_TOL_PT = 1

const isFloat = (b: PageBlock): boolean => b.kind === 'image' && b.float !== undefined

const MICRO_TEXT_MAX_PT = 2.5
export const isMicroTextBlock = (b: PageBlock): boolean =>
  b.kind === 'text' &&
  b.lines.length > 0 &&
  b.lines.every((l) => l.spans.every((s) => s.fontSize < MICRO_TEXT_MAX_PT))

export function applySpacingChain(sections: readonly PageSection[]): string[] {
  const warnings: string[] = []
  let prevSectionBottom: number | null = null

  for (const section of sections) {
    for (const [ci, column] of section.columns.entries()) {
      const flow = column.blocks.filter((b) => !isFloat(b) && !isMicroTextBlock(b))
      for (const [i, block] of flow.entries()) {
        let gap: number | null = null
        if (i > 0) {
          gap = flow[i - 1]!.box.y0 - block.box.y1
        } else if (ci === 0 && prevSectionBottom !== null) {
          gap = prevSectionBottom - block.box.y1
        }
        if (gap === null) continue

        if (!Number.isFinite(gap)) continue
        if (gap < -NEG_TOL_PT) {
          warnings.push(`overlapping blocks: negative gap ${gap.toFixed(1)}pt clamped to 0`)
          gap = 0
        }
        if (gap >= EMIT_MIN_PT) block.spacingBeforePt = Math.min(gap, 1584)
      }
    }
    prevSectionBottom = section.box.y0
  }
  return warnings
}
