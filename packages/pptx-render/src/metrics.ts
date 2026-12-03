export interface RunStyle {
  fontFamily: string
  fontSizePx: number
  bold: boolean
  italic: boolean

  kerning?: boolean

  substScript?: 'ja' | 'ko' | 'sc' | 'tc'

  latinOnly?: boolean

  redact?: string
}

export interface FontMetrics {

  ascent: number

  descent: number

  lineHeight: number

  externalLeading?: number
}

export interface FontMetricsProvider {

  metrics(style: RunStyle): FontMetrics

  measure(text: string, style: RunStyle): number

  displayFamily?(style: RunStyle, text?: string): string

  substituted?(style: RunStyle): boolean
}

const SEGMENTER: Intl.Segmenter | null =
  typeof Intl !== 'undefined' && 'Segmenter' in Intl
    ? new Intl.Segmenter(undefined, { granularity: 'grapheme' })
    : null

export function graphemes(text: string): string[] {
  if (!SEGMENTER) return [...text]
  const out: string[] = []
  for (const s of SEGMENTER.segment(text)) out.push(s.segment)
  return out
}

const WIDE_RANGES: ReadonlyArray<readonly [number, number]> = [
  [0x1100, 0x115f],
  [0x2e80, 0x303e],
  [0x3041, 0x33ff],
  [0x3400, 0x4dbf],
  [0x4e00, 0x9fff],
  [0xa000, 0xa4cf],
  [0xa960, 0xa97f],
  [0xac00, 0xd7a3],
  [0xf900, 0xfaff],
  [0xfe30, 0xfe4f],
  [0xff00, 0xff60],
  [0xffe0, 0xffe6],
  [0x1b000, 0x1b2ff],
  [0x20000, 0x3fffd],
]

export function isWideChar(code: number): boolean {
  for (const [lo, hi] of WIDE_RANGES) {
    if (code >= lo && code <= hi) return true
  }
  return false
}

function charAdvanceEm(code: number): number {
  if (isWideChar(code)) return 1.0

  if (code >= 0x1f000 || (code >= 0x2600 && code <= 0x27bf)) return 1.0

  if ((code >= 0x25a0 && code <= 0x25ff) || code === 0x203b) return 1.0

  if (code >= 0x2460 && code <= 0x24ff) return 1.0

  if ("iIlj.,:;'!|".includes(String.fromCharCode(code))) return 0.28
  if (' ftr'.includes(String.fromCharCode(code))) return 0.32
  if ('mwMW'.includes(String.fromCharCode(code))) return 0.82

  return 0.52
}

const ZERO_WIDTH_RE = /[\p{Mn}\p{Me}\p{Cf}]/u

// eslint-disable-next-line no-misleading-character-class -- individual composition code points are matched on purpose
const EMOJI_JOIN_RE = /[\u200d\ufe0f\u{1f1e6}-\u{1f1ff}\u{1f3fb}-\u{1f3ff}]/u

function clusterAdvanceEm(g: string): number {
  if (g.length > 1 && EMOJI_JOIN_RE.test(g)) return 1.0
  let em = 0
  for (const ch of g) {
    em += ZERO_WIDTH_RE.test(ch) ? 0 : charAdvanceEm(ch.codePointAt(0) ?? 0)
  }
  return em
}

export class HeuristicMetrics implements FontMetricsProvider {
  metrics(style: RunStyle): FontMetrics {
    const s = style.fontSizePx

    return {
      ascent: s * 0.8,
      descent: s * 0.2,
      lineHeight: s * 1.2,
    }
  }

  measure(text: string, style: RunStyle): number {
    let em = 0
    for (const g of graphemes(text)) {
      em += clusterAdvanceEm(g)
    }
    const boldFactor = style.bold ? 1.04 : 1
    return em * style.fontSizePx * boldFactor
  }
}

export interface OpentypeFontLike {
  unitsPerEm: number
  ascender: number
  descender: number

  lineGap?: number

  getAdvanceWidth(text: string, fontSize: number, options?: { kerning?: boolean }): number

  charToGlyphIndex?(char: string): number
}

export class OpentypeMetrics implements FontMetricsProvider {
  constructor(
    private fontResolver: (style: RunStyle) => OpentypeFontLike | undefined,
    private fallback: FontMetricsProvider = new HeuristicMetrics(),
  ) {}

  metrics(style: RunStyle): FontMetrics {
    const font = this.fontResolver(style)
    if (!font) return this.fallback.metrics(style)
    const scale = style.fontSizePx / font.unitsPerEm
    const ascent = font.ascender * scale
    const descent = Math.abs(font.descender) * scale

    const lineGap = (font.lineGap ?? 0) * scale
    return {
      ascent,
      descent,
      lineHeight: ascent + descent,
      ...(lineGap > 0 ? { externalLeading: lineGap } : {}),
    }
  }

  measure(text: string, style: RunStyle): number {
    const font = this.fontResolver(style)
    if (!font) return this.fallback.measure(text, style)
    try {

      if (font.charToGlyphIndex) {
        for (const ch of text) {
          if (font.charToGlyphIndex(ch) === 0) return this.fallback.measure(text, style)
        }
      }
      return font.getAdvanceWidth(text, style.fontSizePx, { kerning: style.kerning !== false })
    } catch {
      return this.fallback.measure(text, style)
    }
  }
}
