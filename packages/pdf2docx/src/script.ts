export type UnicodeScript =
  'latin' | 'cjk' | 'hangul' | 'kana' | 'thai' | 'arabic' | 'hebrew' | 'common'

interface Range {
  from: number
  to: number
  script: UnicodeScript
}

const RANGES: Range[] = [
  { from: 0x41, to: 0x5a, script: 'latin' },
  { from: 0x61, to: 0x7a, script: 'latin' },
  { from: 0xaa, to: 0xaa, script: 'latin' },
  { from: 0xba, to: 0xba, script: 'latin' },
  { from: 0xc0, to: 0xd6, script: 'latin' },
  { from: 0xd8, to: 0xf6, script: 'latin' },
  { from: 0xf8, to: 0x2af, script: 'latin' },
  { from: 0x1e00, to: 0x1eff, script: 'latin' },
  { from: 0x2c60, to: 0x2c7f, script: 'latin' },
  { from: 0xa720, to: 0xa7ff, script: 'latin' },
  { from: 0x590, to: 0x5ff, script: 'hebrew' },
  { from: 0xfb1d, to: 0xfb4f, script: 'hebrew' },
  { from: 0x600, to: 0x6ff, script: 'arabic' },
  { from: 0x750, to: 0x77f, script: 'arabic' },
  { from: 0x8a0, to: 0x8ff, script: 'arabic' },
  { from: 0xfb50, to: 0xfdff, script: 'arabic' },
  { from: 0xfe70, to: 0xfeff, script: 'arabic' },
  { from: 0xe00, to: 0xe7f, script: 'thai' },
  { from: 0x1100, to: 0x11ff, script: 'hangul' },
  { from: 0x3130, to: 0x318f, script: 'hangul' },
  { from: 0xa960, to: 0xa97f, script: 'hangul' },
  { from: 0xac00, to: 0xd7ff, script: 'hangul' },
  { from: 0x3040, to: 0x30ff, script: 'kana' },
  { from: 0x31f0, to: 0x31ff, script: 'kana' },
  { from: 0xff66, to: 0xff9f, script: 'kana' },
  { from: 0x2e80, to: 0x2fdf, script: 'cjk' },
  { from: 0x3000, to: 0x303f, script: 'cjk' },
  { from: 0x3400, to: 0x4dbf, script: 'cjk' },
  { from: 0x4e00, to: 0x9fff, script: 'cjk' },
  { from: 0xf900, to: 0xfaff, script: 'cjk' },
  { from: 0xfe30, to: 0xfe4f, script: 'cjk' },
  { from: 0xff00, to: 0xff65, script: 'cjk' },
  { from: 0xffe0, to: 0xffee, script: 'cjk' },
  { from: 0x20000, to: 0x3134f, script: 'cjk' },
]

export function scriptOf(code: number): UnicodeScript {
  for (const r of RANGES) if (code >= r.from && code <= r.to) return r.script
  return 'common'
}

export function isNoSpaceScript(script: UnicodeScript): boolean {
  return script === 'cjk' || script === 'kana' || script === 'thai'
}

export function isRtlScript(script: UnicodeScript): boolean {
  return script === 'arabic' || script === 'hebrew'
}

export function isEastAsianScript(script: UnicodeScript): boolean {
  return script === 'cjk' || script === 'kana' || script === 'hangul'
}

const COMBINING: Array<[number, number]> = [
  [0x300, 0x36f],
  [0x483, 0x489],
  [0x591, 0x5c7],
  [0x610, 0x61a],
  [0x64b, 0x65f],
  [0x670, 0x670],
  [0x6d6, 0x6dc],
  [0x6df, 0x6e4],
  [0x6e7, 0x6e8],
  [0x6ea, 0x6ed],
  [0xe31, 0xe31],
  [0xe34, 0xe3a],
  [0xe47, 0xe4e],
  [0xeb1, 0xeb1],
  [0xeb4, 0xebc],
  [0xec8, 0xecd],
  [0x1ab0, 0x1aff],
  [0x1dc0, 0x1dff],
  [0x200b, 0x200f],
  [0x20d0, 0x20ff],
  [0xfe00, 0xfe0f],
  [0xfe20, 0xfe2f],
]

export function isCombiningMark(code: number): boolean {
  for (const [from, to] of COMBINING) if (code >= from && code <= to) return true
  return false
}
