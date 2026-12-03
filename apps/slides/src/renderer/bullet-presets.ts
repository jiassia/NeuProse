import { formatAutoNum } from '@neuprose/pptx-render'

export interface BulletPreset {
  char: string
  font: string
  glyph: string
}

export const BULLET_PRESETS: readonly BulletPreset[] = [
  { char: '•', font: 'Arial', glyph: '•' },
  { char: 'o', font: 'Courier New', glyph: '○' },
  { char: '§', font: 'Wingdings', glyph: '▪' },
  { char: 'q', font: 'Wingdings', glyph: '❑' },
  { char: 'v', font: 'Wingdings', glyph: '❖' },
  { char: 'Ø', font: 'Wingdings', glyph: '➢' },
  { char: 'ü', font: 'Wingdings', glyph: '✓' },
]

export const EXTRA_BULLET_SYMBOLS = [
  '\u25c6',
  '\u25c7',
  '\u2605',
  '\u2606',
  '\u2726',
  '\u27a4',
  '\u2794',
  '\u2192',
  '\u2713',
  '\u2717',
  '\u2666',
  '\u25c9',
  '\u25ce',
  '\u25b8',
  '\u2023',
  '\u2013',
] as const

export interface NumberPreset {
  numType: string

  sample: string[]
}
export const NUMBER_PRESETS: readonly NumberPreset[] = [
  'arabicPeriod',
  'arabicParenR',
  'romanUcPeriod',
  'alphaUcPeriod',
  'alphaLcParenR',
  'alphaLcPeriod',
  'romanLcPeriod',
  'circleNumDbPlain',
  'ea1ChsPeriod',
].map((numType) => ({ numType, sample: [1, 2, 3].map((n) => formatAutoNum(n, numType)) }))

export const BULLET_HANG_PRESETS = [
  ['ribbonBulletHangNarrow', 171450],
  ['ribbonBulletHangNormal', 285750],
  ['ribbonBulletHangWide', 342900],
] as const

const SYMBOL_BULLET_RE = /^(wingdings|webdings)/i

export function bulletRunText(char: string, font?: string): string {
  if (!font || !SYMBOL_BULLET_RE.test(font)) return char
  const cp = char.codePointAt(0) ?? 0
  return cp >= 0x20 && cp <= 0xff ? String.fromCodePoint(0xf000 + cp) : char
}
