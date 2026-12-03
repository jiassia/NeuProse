export const FONT_SIZE_PT_MIN = 1
export const FONT_SIZE_PT_MAX = 4000

export const FONT_SIZES = [
  8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96,
]

export const DEFAULT_FONT_SIZE_PT = 18

export interface FontSizeStep {
  dir: 1 | -1
  mode: 'ladder' | 'point'
}

const LADDER_MIN = FONT_SIZES[0]!
const LADDER_MAX = FONT_SIZES[FONT_SIZES.length - 1]!

const ABOVE_LADDER_STEP = 8

export function stepFontSizePt(cur: number, dir: 1 | -1): number {

  const from = Number.isFinite(cur) ? cur : DEFAULT_FONT_SIZE_PT
  if (dir > 0) {
    if (from >= LADDER_MAX) return Math.min(FONT_SIZE_PT_MAX, from + ABOVE_LADDER_STEP)
    if (from < LADDER_MIN) return Math.min(LADDER_MIN, from + 1)
    return FONT_SIZES.find((s) => s > from) ?? DEFAULT_FONT_SIZE_PT
  }
  if (from > LADDER_MAX) return Math.max(LADDER_MAX, from - ABOVE_LADDER_STEP)
  if (from <= LADDER_MIN) return Math.max(FONT_SIZE_PT_MIN, from - 1)
  for (let i = FONT_SIZES.length - 1; i >= 0; i--) if (FONT_SIZES[i]! < from) return FONT_SIZES[i]!
  return LADDER_MIN
}

export function nudgeFontSizePt(cur: number, dir: 1 | -1): number {

  const from = Number.isFinite(cur) ? cur : DEFAULT_FONT_SIZE_PT
  return Math.min(FONT_SIZE_PT_MAX, Math.max(FONT_SIZE_PT_MIN, from + dir))
}

export function applyFontSizeStep(cur: number, step: FontSizeStep): number {

  const from = Number.isFinite(cur) ? cur : DEFAULT_FONT_SIZE_PT
  return step.mode === 'ladder' ? stepFontSizePt(from, step.dir) : nudgeFontSizePt(from, step.dir)
}
