import type { TextBody, Paragraph, TextRun } from '@neuprose/pptx-engine'
import type { RenderTextLayout, TextLine, GlyphRun } from './render-tree'
import bidiFactory from 'bidi-js'
import { graphemes, isWideChar, type FontMetricsProvider, type RunStyle } from './metrics'
import { emuToPx, ptToPx, type Viewport } from './coords'
import type { MediaResolver } from './fill'
import { formatAutoNum } from './auto-num'
import { cacheKeyFor } from './image-dpi'

type EaLang = Exclude<NonNullable<TextRun['eaLang']>, 'none'>

export { formatAutoNum }

const DEFAULT_FONT = 'Arial'
const DEFAULT_SIZE_PT = 18

export const DEFAULT_INSETS_EMU = { l: 91440, t: 45720, r: 91440, b: 45720 }

interface Token {
  text: string
  style: RunStyle
  color: string
  underline: boolean
  strike?: boolean

  highlight?: string

  blPct?: number

  ls: number

  breakable: boolean

  isSpace: boolean

  isTab?: boolean

  wOverride?: number

  isBreak?: boolean

  srcRun: number

  srcFont?: string

  logicalOrder?: number

  level?: number

  blShift?: number

  outline?: { color: string; widthPx: number }

  shadow?: { color: string; blurPx: number; offsetX: number; offsetY: number }

  gradient?: { stops: Array<{ pos: number; color: string }>; angleDeg: number; scaled?: boolean }

  glow?: { color: string; blurPx: number }

  eaLang?: EaLang

  midBreak?: boolean

  reflection?: boolean

  link?: string
}

function hexAlpha(hex: string | undefined): number {
  return hex && hex.length === 9 ? parseInt(hex.slice(7), 16) / 255 : 1
}

function scaleHexAlpha(hex: string, factor: number): string {
  if (factor >= 1) return hex
  const a = Math.round(hexAlpha(hex) * factor * 255)
  return hex.slice(0, 7) + Math.max(0, Math.min(255, a)).toString(16).padStart(2, '0').toUpperCase()
}

function runStyle(run: TextRun, scale: number, fontScale: number): RunStyle {

  const sizePt = (run.fontSize ?? DEFAULT_SIZE_PT) * (run.baseline ? 2 / 3 : 1)

  const effPt = fontScale !== 1 ? Math.max(1, Math.round(sizePt * fontScale)) : sizePt

  const kernMinPt = run.kern ?? 12
  return {
    fontFamily: run.fontFamily || DEFAULT_FONT,
    ...(run.fontScriptHint != null ? { substScript: run.fontScriptHint } : {}),
    ...(run.text && !hasWideChar(run.text) ? { latinOnly: true } : {}),

    ...(run.redact ? { redact: run.redact } : {}),
    fontSizePx: ptToPx(effPt, scale),
    bold: !!run.bold,
    italic: !!run.italic,
    kerning: kernMinPt > 0 && effPt >= kernMinPt,
  }
}

const HEAVY_FAMILY_RE = /\s(?:black|heavy|(?:extra|ultra)[- ]?bold)$/i
const HG_HEAVY_RE = /^HG.*(?:UB|EB)$/
const LIGHT_FAMILY_RE = /\s(?:thin|hairline|(?:extra|ultra|semi)?[- ]?light)$/i

function substituteStyle(tok: Token, metrics: FontMetricsProvider): Token {
  const st = tok.style
  let next: RunStyle | undefined
  if (st.bold && LIGHT_FAMILY_RE.test(st.fontFamily)) next = { ...st, bold: false }
  if (metrics.substituted?.(st)) {
    if (st.kerning !== false) next = { ...(next ?? st), kerning: false }
    if (!st.bold && (HEAVY_FAMILY_RE.test(st.fontFamily) || HG_HEAVY_RE.test(st.fontFamily)))
      next = { ...(next ?? st), bold: true }
  }
  return next ? { ...tok, style: next } : tok
}

function tokenWidth(tok: Token, metrics: FontMetricsProvider): number {
  if (tok.wOverride != null) return tok.wOverride
  const w = metrics.measure(tok.text, tok.style)
  return tok.ls ? w + tok.ls * [...tok.text].length : w
}

function applyCap(text: string, cap: string | undefined): string {
  if (cap !== 'all' && cap !== 'small') return text
  let out = ''
  for (const ch of text) {
    const u = ch.toUpperCase()
    out += [...u].length === 1 ? u : ch
  }
  return out
}

const SYMBOL_TO_UNICODE: Record<number, number> = {
  0x22: 0x2200,
  0x24: 0x2203,
  0x27: 0x220b,
  0x2a: 0x2217,
  0x2d: 0x2212,
  0x40: 0x2245,
  0x41: 0x0391,
  0x42: 0x0392,
  0x43: 0x03a7,
  0x44: 0x0394,
  0x45: 0x0395,
  0x46: 0x03a6,
  0x47: 0x0393,
  0x48: 0x0397,
  0x49: 0x0399,
  0x4a: 0x03d1,
  0x4b: 0x039a,
  0x4c: 0x039b,
  0x4d: 0x039c,
  0x4e: 0x039d,
  0x4f: 0x039f,
  0x50: 0x03a0,
  0x51: 0x0398,
  0x52: 0x03a1,
  0x53: 0x03a3,
  0x54: 0x03a4,
  0x55: 0x03a5,
  0x56: 0x03c2,
  0x57: 0x03a9,
  0x58: 0x039e,
  0x59: 0x03a8,
  0x5a: 0x0396,
  0x5c: 0x2234,
  0x5e: 0x22a5,
  0x60: 0x203e,
  0x61: 0x03b1,
  0x62: 0x03b2,
  0x63: 0x03c7,
  0x64: 0x03b4,
  0x65: 0x03b5,
  0x66: 0x03c6,
  0x67: 0x03b3,
  0x68: 0x03b7,
  0x69: 0x03b9,
  0x6a: 0x03d5,
  0x6b: 0x03ba,
  0x6c: 0x03bb,
  0x6d: 0x03bc,
  0x6e: 0x03bd,
  0x6f: 0x03bf,
  0x70: 0x03c0,
  0x71: 0x03b8,
  0x72: 0x03c1,
  0x73: 0x03c3,
  0x74: 0x03c4,
  0x75: 0x03c5,
  0x76: 0x03d6,
  0x77: 0x03c9,
  0x78: 0x03be,
  0x79: 0x03c8,
  0x7a: 0x03b6,
  0x7e: 0x223c,
  0xa1: 0x03d2,
  0xa2: 0x2032,
  0xa3: 0x2264,
  0xa4: 0x2044,
  0xa5: 0x221e,
  0xa6: 0x0192,
  0xa7: 0x2663,
  0xa8: 0x2666,
  0xa9: 0x2665,
  0xaa: 0x2660,
  0xab: 0x2194,
  0xac: 0x2190,
  0xad: 0x2191,
  0xae: 0x2192,
  0xaf: 0x2193,
  0xb0: 0x00b0,
  0xb1: 0x00b1,
  0xb2: 0x2033,
  0xb3: 0x2265,
  0xb4: 0x00d7,
  0xb5: 0x221d,
  0xb6: 0x2202,
  0xb7: 0x2022,
  0xb8: 0x00f7,
  0xb9: 0x2260,
  0xba: 0x2261,
  0xbb: 0x2248,
  0xbc: 0x2026,
  0xbf: 0x21b5,
  0xc0: 0x2135,
  0xc1: 0x2111,
  0xc2: 0x211c,
  0xc3: 0x2118,
  0xc4: 0x2297,
  0xc5: 0x2295,
  0xc6: 0x2205,
  0xc7: 0x2229,
  0xc8: 0x222a,
  0xc9: 0x2283,
  0xca: 0x2287,
  0xcb: 0x2284,
  0xcc: 0x2282,
  0xcd: 0x2286,
  0xce: 0x2208,
  0xcf: 0x2209,
  0xd0: 0x2220,
  0xd1: 0x2207,
  0xd2: 0x00ae,
  0xd3: 0x00a9,
  0xd4: 0x2122,
  0xd5: 0x220f,
  0xd6: 0x221a,
  0xd7: 0x22c5,
  0xd8: 0x00ac,
  0xd9: 0x2227,
  0xda: 0x2228,
  0xdb: 0x21d4,
  0xdc: 0x21d0,
  0xdd: 0x21d1,
  0xde: 0x21d2,
  0xdf: 0x21d3,
  0xe0: 0x25ca,
  0xe1: 0x2329,
  0xe5: 0x2211,
  0xf1: 0x232a,
  0xf2: 0x222b,
}
const SYMBOL_FONT_RE = /^symbol$/i

function symbolRunText(text: string): string {
  let out = ''
  for (const ch of text) {
    let cp = ch.codePointAt(0) ?? 0
    if (cp >= 0xf000 && cp <= 0xf0ff) cp -= 0xf000

    const fallback = cp >= 0x20 && cp <= 0x7f ? cp : (ch.codePointAt(0) ?? 0)
    out += String.fromCodePoint(SYMBOL_TO_UNICODE[cp] ?? fallback)
  }
  return out
}

function hasWideChar(text: string): boolean {
  for (const ch of text) if (isWideChar(ch.codePointAt(0) ?? 0)) return true
  return false
}

const LATIN_WORD_RE = /^[\u0020-\u024f\u1e00-\u1eff\u2000-\u206f\u20a0-\u20cf\u2100-\u214f]+$/
const HALFWIDTH_KANA_RE = /[\uff61-\uff9f]/

const SMALL_CAP_SCALE = 0.8
function expandSmallCaps(runs: Paragraph['runs']): Array<{ run: TextRun; srcRun: number }> {
  const out: Array<{ run: TextRun; srcRun: number }> = []
  runs.forEach((run, srcRun) => {
    if (run.cap !== 'small' || run.fontSize == null || !run.text) {
      out.push({ run, srcRun })
      return
    }
    let seg = ''
    let segLower: boolean | undefined
    const flush = () => {
      if (!seg) return
      out.push({
        run: segLower
          ? { ...run, text: seg, fontSize: run.fontSize! * SMALL_CAP_SCALE }
          : { ...run, text: seg },
        srcRun,
      })
      seg = ''
    }
    for (const ch of run.text) {
      const lower = ch !== ch.toUpperCase() && [...ch.toUpperCase()].length === 1
      if (segLower !== undefined && lower !== segLower) flush()
      segLower = lower
      seg += ch
    }
    flush()
  })
  return out
}

function tokenizeParagraph(p: Paragraph, scale: number, fontScale: number): Token[] {
  const tokens: Token[] = []
  expandSmallCaps(p.runs).forEach(({ run, srcRun }) => {
    const style = runStyle(run, scale, fontScale)
    const eaLang = run.eaLang === 'none' ? undefined : run.eaLang

    let latinStyle: RunStyle | undefined
    const eaText = hasWideChar(run.text) || HALFWIDTH_KANA_RE.test(run.text)
    if (run.latinFamily || (run.fontScriptHint != null && eaText)) {
      latinStyle = { ...style, fontFamily: run.latinFamily ?? style.fontFamily, latinOnly: true }
      delete latinStyle.substScript
    }
    const color = run.color ?? '#000000'
    const underline = !!run.underline
    const ls = run.letterSpacing ? ptToPx(run.letterSpacing, scale) * fontScale : 0

    const blShift = run.baseline ? style.fontSizePx * 1.5 * (run.baseline / 100) : 0
    const base = {
      style,
      color,
      underline,
      ls,
      srcRun,
      ...(eaLang ? { eaLang } : {}),
      ...(run.fontFamily ? { srcFont: run.fontFamily } : {}),
      ...(run.hyperlink ? { link: run.hyperlink } : {}),
      ...(run.strike ? { strike: true } : {}),
      ...(run.highlight ? { highlight: run.highlight } : {}),
      ...(run.baseline ? { blPct: run.baseline } : {}),
      ...(blShift ? { blShift } : {}),
      ...(run.outline
        ? {
            outline: {
              color: run.outline.color,
              widthPx: emuToPx(run.outline.widthEmu, scale) * fontScale,
            },
          }
        : {}),
      ...(run.gradient
        ? {
            gradient: {
              stops: run.gradient.stops.map((s) => ({ pos: s.pos, color: s.color })),

              angleDeg: (run.gradient.angle ?? 5400000) / 60000,
              ...(run.gradient.scaled ? { scaled: true } : {}),
            },
          }
        : {}),
      ...(run.glow
        ? {
            glow: {
              color: run.glow.color,
              blurPx: emuToPx(run.glow.radius, scale) * fontScale,
            },
          }
        : {}),
      ...(run.reflection ? { reflection: true } : {}),
      ...(run.shadow
        ? {
            shadow: {

              color: scaleHexAlpha(run.shadow.color, hexAlpha(run.color)),
              blurPx: emuToPx(run.shadow.blurRad, scale) * fontScale,
              offsetX:
                emuToPx(run.shadow.dist, scale) *
                fontScale *
                Math.cos((run.shadow.dirDeg * Math.PI) / 180),
              offsetY:
                emuToPx(run.shadow.dist, scale) *
                fontScale *
                Math.sin((run.shadow.dirDeg * Math.PI) / 180),
            },
          }
        : {}),
    }
    let buf = ''
    const flushWord = () => {
      if (!buf) return

      const wordBase = latinStyle && LATIN_WORD_RE.test(buf) ? { ...base, style: latinStyle } : base
      if (WORD_SEG && SEA_RE.test(buf)) {

        for (const s of WORD_SEG.segment(buf)) {
          tokens.push({ ...wordBase, text: s.segment, breakable: true, isSpace: false })
        }
      } else {
        tokens.push({
          ...wordBase,
          text: buf,
          breakable: false,
          isSpace: false,

          ...(p.latinLnBrk && eaLang !== 'ko' ? { midBreak: true } : {}),
        })
      }
      buf = ''
    }

    const runText = SYMBOL_FONT_RE.test(style.fontFamily)
      ? symbolRunText(run.text)
      : applyCap(run.text, run.cap)

    for (const ch of graphemes(runText)) {
      const cp = ch.codePointAt(0) ?? 0
      if (ch === '\n' || ch === '\v') {
        flushWord()
        tokens.push({ ...base, text: '\n', breakable: true, isSpace: false, isBreak: true })
      } else if (ch === ' ' || ch === '　') {

        flushWord()
        tokens.push({ ...base, text: ch, breakable: true, isSpace: true })
      } else if (ch === '\t') {
        flushWord()
        tokens.push({ ...base, text: ch, breakable: true, isSpace: true, isTab: true })
      } else if (ch === ' ') {

        buf += ' '
      } else if (isWideChar(cp) && (!isHangul(cp) || p.latinLnBrk || eaLang !== 'ko')) {

        flushWord()
        tokens.push({ ...base, text: ch, breakable: true, isSpace: false })
      } else if (BREAK_AFTER_DASH.has(cp) && buf) {

        buf += ch
        flushWord()
      } else {
        buf += ch
      }
    }
    flushWord()
  })
  return tokens
}

class AutoNumCounter {
  private counts: number[] = []
  private schemes: string[] = []
  private starts: number[] = []

  next(p: Paragraph, hasText: boolean): number | undefined {
    if (!hasText) return undefined
    const lvl = Number.isFinite(p.level) ? Math.max(0, Math.min(8, Math.trunc(p.level!))) : 0
    const b = p.bullet
    const from = b?.type === 'number' ? lvl + 1 : lvl
    for (let l = from; l < this.counts.length; l++) this.counts[l] = 0
    if (b?.type !== 'number') return undefined
    const scheme = b.numType ?? 'arabicPeriod'
    const start = Math.max(1, b.startAt ?? 1) || 1
    const running = this.counts[lvl] && this.schemes[lvl] === scheme && start === this.starts[lvl]
    const n = running ? this.counts[lvl]! + 1 : start
    if (!running) this.starts[lvl] = start
    this.counts[lvl] = n
    this.schemes[lvl] = scheme
    return n
  }
}

function bulletRunStyle(
  base: RunStyle,
  b: Paragraph['bullet'],
  scale: number,
  fontScale: number,
): RunStyle {
  if (b?.sizePt != null) {
    const pt = fontScale !== 1 ? Math.max(1, Math.round(b.sizePt * fontScale)) : b.sizePt
    return { ...base, fontSizePx: ptToPx(pt, scale) }
  }
  if (b?.sizePct != null) return { ...base, fontSizePx: base.fontSizePx * (b.sizePct / 100) }
  return base
}

const isBulletKind = (t: string | undefined): boolean =>
  t === 'char' || t === 'number' || t === 'blip'

const imageAspectCache = new Map<string, number>()

export const IMAGE_ASPECT_CACHE_MAX = 256

export function imageAspectCacheSize(): number {
  return imageAspectCache.size
}

export function imageAspectCacheKeys(): string[] {
  return [...imageAspectCache.keys()]
}

export function clearImageAspectCache(): void {
  imageAspectCache.clear()
}

export function imageAspect(dataUrl: string): number {
  const key = cacheKeyFor(dataUrl)
  const cached = imageAspectCache.get(key)
  if (cached != null) {
    imageAspectCache.delete(key)
    imageAspectCache.set(key, cached)
    return cached
  }
  let ratio = 1
  const comma = dataUrl.indexOf(',')
  if (comma > 0 && /;base64$/i.test(dataUrl.slice(0, comma))) {
    try {
      const bytes = base64Head(dataUrl.slice(comma + 1), 64 * 1024)
      const be32 = (o: number) =>
        ((bytes[o]! << 24) | (bytes[o + 1]! << 16) | (bytes[o + 2]! << 8) | bytes[o + 3]!) >>> 0
      if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes.length >= 24) {
        ratio = be32(16) / be32(20)
      } else if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes.length >= 10) {
        ratio = (bytes[6]! | (bytes[7]! << 8)) / (bytes[8]! | (bytes[9]! << 8))
      } else if (bytes[0] === 0xff && bytes[1] === 0xd8) {
        for (let o = 2; o + 9 < bytes.length;) {
          if (bytes[o] !== 0xff) break
          const marker = bytes[o + 1]!
          const len = (bytes[o + 2]! << 8) | bytes[o + 3]!
          const sof = marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)
          if (sof) {
            const h = (bytes[o + 5]! << 8) | bytes[o + 6]!
            const w = (bytes[o + 7]! << 8) | bytes[o + 8]!
            ratio = w / h
            break
          }
          o += 2 + len
        }
      }
    } catch {
      ratio = 1
    }
  }
  if (!Number.isFinite(ratio) || ratio <= 0) ratio = 1
  if (imageAspectCache.size >= IMAGE_ASPECT_CACHE_MAX) {
    const oldest = imageAspectCache.keys().next()
    if (!oldest.done) imageAspectCache.delete(oldest.value)
  }
  imageAspectCache.set(key, ratio)
  return ratio
}

function base64Head(b64: string, maxBytes: number): Uint8Array {
  const chunk = b64.slice(0, Math.ceil((maxBytes * 4) / 3))
  const aligned = chunk.slice(0, chunk.length - (chunk.length % 4))
  if (typeof atob === 'function') {
    const bin = atob(aligned)
    const out = new Uint8Array(bin.length)
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i)
    return out
  }
  return new Uint8Array(Buffer.from(aligned, 'base64'))
}

const SYMBOL_BULLET_RE = /^(wingdings|webdings)/i
function symbolBulletText(font: string | undefined, char: string): string | undefined {
  if (!font) return undefined
  if (SYMBOL_FONT_RE.test(font)) return symbolRunText(char)
  if (!SYMBOL_BULLET_RE.test(font)) return undefined
  const cp = char.codePointAt(0) ?? 0
  if (cp >= 0xf000 && cp <= 0xf0ff) return char
  return cp >= 0x20 && cp <= 0xff ? String.fromCodePoint(0xf000 + cp) : char
}

interface KinsokuRules {
  hang: ReadonlySet<string>
  noStart: ReadonlySet<string>
  noEnd: ReadonlySet<string>
}
function kinsokuRules(hang: string, pull: string, noEnd: string): KinsokuRules {
  return { hang: new Set(hang), noStart: new Set(hang + pull), noEnd: new Set(noEnd) }
}
const KINSOKU: Record<EaLang, KinsokuRules> = {
  ja: kinsokuRules(
    '、。,.，．',
    '々!?:;)]}%！？：；）］｝％〉》」』】〕｡｣､･ｰﾞﾟ・ーぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶ゛゜ゝゞヽヾ°’”‰′″℃￠',
    '([{$（［｛＄〈《「『【〔｢￡￥‘“',
  ),
  sc: kinsokuRules(
    '、。,.!?:;)]}，！？：；）］｝〉》」』】〕〗’”',
    '々．〃＂＇｀｜～·ˇ‖…',
    '([{（［｛〈《「『【〔‘“〖',
  ),
  tc: kinsokuRules(
    '、。,.!?:;)]}，！？：；）〉》」』】〕’”',
    '．′〞｜·…‥–﹐﹒﹔﹕﹖﹗︰︱︳︴︶︸︺︼︾﹀﹂﹄﹚﹜﹞﹏',
    '([{（〈《「『【〔〝‘“︵︷︹︻︽︿﹁﹃﹙﹛﹝',
  ),

  ko: kinsokuRules(
    '、。,.!?:;)]}，．！？：；）］｝〉》」』】〕’”',
    '%％°℃￠',
    '([{$（［｛＄〈《「『【〔￡￥‘“',
  ),
}

function kinsokuRulesFor(p: Paragraph): (t: Token) => KinsokuRules | undefined {
  const eastAsian = p.runs.some((r) => hasWideChar(r.text))
  const hangul = p.runs.some((r) => [...r.text].some((c) => isHangul(c.codePointAt(0) ?? 0)))
  return (t) =>
    eastAsian && t.eaLang && (t.eaLang !== 'ko' || hangul) ? KINSOKU[t.eaLang] : undefined
}

function isHangul(cp: number): boolean {
  return (
    (cp >= 0xac00 && cp <= 0xd7a3) ||
    (cp >= 0x1100 && cp <= 0x11ff) ||
    (cp >= 0x3130 && cp <= 0x318f) ||
    (cp >= 0xa960 && cp <= 0xa97f) ||
    (cp >= 0xd7b0 && cp <= 0xd7ff)
  )
}

function hangingTailWidth(
  tok: Token,
  rules: KinsokuRules | undefined,
  metrics: FontMetricsProvider,
): number {
  const last = [...tok.text].pop()
  if (!last || !rules?.hang.has(last)) return 0
  return tokenWidth({ ...tok, text: last, wOverride: undefined }, metrics)
}

const BREAK_AFTER_DASH = new Set([0x2d, 0x2010, 0x2012, 0x2013, 0x2014])

const SEA_RE = /[฀-໿က-႟ក-៿]/
const WORD_SEG: Intl.Segmenter | null =
  typeof Intl !== 'undefined' && 'Segmenter' in Intl
    ? new Intl.Segmenter(undefined, { granularity: 'word' })
    : null

const RTL_RE = /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufeff]/
let bidiApi: ReturnType<typeof bidiFactory> | null = null

function applyBidi(tokens: Token[], baseRtl?: boolean): Token[] {
  const text = tokens.map((t) => t.text).join('')

  if (!RTL_RE.test(text) && !baseRtl) return tokens
  bidiApi ??= bidiFactory()
  const { levels } = bidiApi.getEmbeddingLevels(
    text,
    baseRtl == null ? undefined : baseRtl ? 'rtl' : 'ltr',
  )
  const out: Token[] = []
  let off = 0
  for (const tok of tokens) {
    const end = off + tok.text.length
    let segStart = off
    for (let i = off + 1; i <= end; i++) {
      if (i === end || levels[i] !== levels[segStart]) {
        out.push({ ...tok, text: text.slice(segStart, i), level: levels[segStart] ?? 0 })
        segStart = i
      }
    }
    off = end
  }
  return out
}

function visualOrder(toks: Token[]): Token[] {
  let max = 0
  let minOdd = Infinity
  for (const t of toks) {
    const lv = t.level ?? 0
    if (lv > max) max = lv
    if (lv % 2 === 1 && lv < minOdd) minOdd = lv
  }
  if (minOdd === Infinity) return toks
  const arr = [...toks]
  for (let l = max; l >= minOdd; l--) {
    for (let i = 0; i < arr.length;) {
      if ((arr[i]!.level ?? 0) >= l) {
        let j = i
        while (j < arr.length && (arr[j]!.level ?? 0) >= l) j++
        for (let a = i, b = j - 1; a < b; a++, b--) {
          const t = arr[a]!
          arr[a] = arr[b]!
          arr[b] = t
        }
        i = j
      } else {
        i++
      }
    }
  }
  return arr
}

function paraBaseRtl(p: Paragraph): boolean {
  if (p.rtl != null) return p.rtl
  for (const r of p.runs) {
    for (const ch of r.text) {
      if (RTL_RE.test(ch)) return true
      // eslint-disable-next-line no-misleading-character-class -- broad strong-LTR ranges; combining marks inside are irrelevant for a per-char strong-direction probe
      if (/[A-Za-z\u00c0-\u058f\u0900-\ud7ff\uf900-\ufdcf]/.test(ch)) return false
    }
  }
  return false
}

interface LaidLine {
  runs: GlyphRun[]
  height: number
  ascent: number
  descent: number

  singleH: number

  leadAbove?: number

  trailingSpace?: boolean

  trailingText?: string

  softBreakAfter?: number
}

function layoutParagraph(
  p: Paragraph,
  availWidth: number,
  wrap: boolean,
  metrics: FontMetricsProvider,
  scale: number,
  fontScale: number,
  lnSpcRed = 0,

  firstLineShrinkPx = 0,

  tabs?: { stopsPx: number[]; defaultPx: number; originPx: number },
): LaidLine[] {
  const tokens = applyBidi(tokenizeParagraph(p, scale, fontScale), p.rtl).map(
    (tok, logicalOrder) => ({
      ...substituteStyle(tok, metrics),
      logicalOrder,
    }),
  )
  const lines: LaidLine[] = []
  let cur: Token[] = []
  let curW = 0

  const pushLine = (toks: Token[]) => {

    let trailingSpace = false
    let trailingText = ''
    while (toks.length && toks[toks.length - 1]!.isSpace) {
      trailingText = toks.pop()!.text + trailingText
      trailingSpace = true
    }
    if (!toks.length) {

      const src = p.runs[0]
      const st: RunStyle = src
        ? runStyle(src, scale, fontScale)
        : {
            fontFamily: DEFAULT_FONT,
            fontSizePx: ptToPx(
              fontScale !== 1
                ? Math.max(1, Math.round(DEFAULT_SIZE_PT * fontScale))
                : DEFAULT_SIZE_PT,
              scale,
            ),
            bold: false,
            italic: false,
          }
      const m = metrics.metrics(st)
      const box = lineH(p, st.fontSizePx, scale, lnSpcRed)
      const leadAbove = baselineOff(p, box, m.descent) - m.ascent
      lines.push({
        runs: src
          ? [
              {
                text: '',
                x: 0,
                baselineY: 0,
                fontFamily: st.fontFamily,
                ...(src.fontFamily ? { srcFontFamily: src.fontFamily } : {}),
                fontSizePx: st.fontSizePx,
                color: src.color ?? '#000000',
                bold: st.bold,
                italic: st.italic,
                underline: !!src.underline,
                widthPx: 0,
                srcRunIdx: 0,
                ascentPx: m.ascent,
              },
            ]
          : [],
        height: box,
        ...(leadAbove ? { leadAbove } : {}),
        ascent: m.ascent,
        descent: m.descent,
        singleH: PPT_SINGLE * st.fontSizePx,
        ...(trailingSpace ? { trailingSpace, trailingText } : {}),
      })
      return
    }
    const line = buildLine(toks, metrics, p, scale, lnSpcRed)
    if (trailingSpace) {
      line.trailingSpace = true
      line.trailingText = trailingText
    }
    lines.push(line)
  }

  const hangingOn = p.hangingPunct !== false
  const rulesOf = kinsokuRulesFor(p)
  let endedWithBreak = false
  for (let tok of tokens) {

    if (tok.isBreak) {
      pushLine(cur)
      lines[lines.length - 1]!.softBreakAfter = tok.srcRun
      cur = []
      curW = 0
      endedWithBreak = true
      continue
    }
    endedWithBreak = false
    if (tok.isTab && tabs) {

      const cursor = tabs.originPx + (lines.length === 0 ? firstLineShrinkPx : 0) + curW
      const stop = tabs.stopsPx.find((s) => s > cursor + 0.5)
      tok.wOverride = Math.max(
        (stop ?? (Math.floor(cursor / tabs.defaultPx) + 1) * tabs.defaultPx) - cursor,
        0,
      )
    }
    let w = tokenWidth(tok, metrics)

    const lineAvail = () => (lines.length === 0 ? availWidth - firstLineShrinkPx : availWidth)

    while (wrap && tok.midBreak && cur.length && curW + w > lineAvail()) {
      const split = splitToFit(tok, lineAvail() - curW, metrics)
      if (!split) break
      cur.push(split[0])
      pushLine(cur)
      cur = []
      curW = 0
      tok = split[1]
      w = tokenWidth(tok, metrics)
    }

    const hangW = hangingOn && !tok.isSpace ? hangingTailWidth(tok, rulesOf(tok), metrics) : 0
    if (wrap && cur.length && curW + w - hangW > lineAvail() && !tok.isSpace) {

      const carry: Token[] = []
      while (cur.length > 1) {
        const head = carry[0] ?? tok
        const last = cur[cur.length - 1]!
        if (last.isSpace || p.eaLnBrk === false) break
        if (!rulesOf(head)?.noStart.has(head.text) && !rulesOf(last)?.noEnd.has(last.text)) break
        carry.unshift(cur.pop()!)
      }
      pushLine(cur)
      cur = carry
      curW = carry.reduce((s, t) => s + tokenWidth(t, metrics), 0)
    }

    if (wrap && !cur.length && w - hangW > lineAvail() && tok.text.length > 1 && !tok.isSpace) {
      const segs = hardBreak(tok, lineAvail(), metrics)
      for (const seg of segs.slice(0, -1)) pushLine([seg])
      const tail = segs[segs.length - 1]!
      cur.push(tail)
      curW += tokenWidth(tail, metrics)
      continue
    }
    cur.push(tok)
    curW += w
  }
  if (cur.length) pushLine(cur)

  else if (endedWithBreak) pushLine([])
  if (!lines.length) pushLine([])
  return lines
}

function splitToFit<T extends Token>(
  tok: T,
  room: number,
  metrics: FontMetricsProvider,
): [T, T] | null {
  const gs = graphemes(tok.text)
  const clusterW = new Map<string, number>()
  let n = 0
  let w = 0
  for (; n < gs.length - 1; n++) {
    const g = gs[n]!
    let cw = clusterW.get(g)
    if (cw === undefined) {
      cw = tokenWidth({ ...tok, text: g }, metrics)
      clusterW.set(g, cw)
    }
    if (w + cw > room) break
    w += cw
  }
  if (n === 0) return null
  return [
    { ...tok, text: gs.slice(0, n).join('') },
    { ...tok, text: gs.slice(n).join('') },
  ]
}

function hardBreak(tok: Token, availWidth: number, metrics: FontMetricsProvider): Token[] {
  const out: Token[] = []
  const clusterW = new Map<string, number>()
  let buf = ''
  let bufW = 0

  for (const ch of graphemes(tok.text)) {
    let cw = clusterW.get(ch)
    if (cw === undefined) {
      cw = tokenWidth({ ...tok, text: ch }, metrics)
      clusterW.set(ch, cw)
    }
    if (buf && bufW + cw > availWidth) {
      out.push({ ...tok, text: buf })
      buf = ch
      bufW = cw
    } else {
      buf += ch
      bufW += cw
    }
  }
  if (buf) out.push({ ...tok, text: buf })
  return out
}

function buildLine(
  toks: Token[],
  metrics: FontMetricsProvider,
  p: Paragraph,
  scale: number,
  lnSpcRed = 0,
): LaidLine {
  let x = 0
  let ascent = 0
  let descent = 0
  let sizeM = 0
  const runs: GlyphRun[] = []

  for (const tok of visualOrder(toks)) {
    const m = metrics.metrics(tok.style)
    ascent = Math.max(ascent, m.ascent)
    descent = Math.max(descent, m.descent)
    sizeM = Math.max(sizeM, tok.style.fontSizePx)
    const w = tokenWidth(tok, metrics)
    runs.push({
      text: tok.text,
      x,

      ...(tok.style.redact ? { redact: tok.style.redact } : {}),
      baselineY: 0,

      fontFamily: metrics.displayFamily?.(tok.style, tok.text) ?? tok.style.fontFamily,
      ...(tok.srcFont ? { srcFontFamily: tok.srcFont } : {}),
      fontSizePx: tok.style.fontSizePx,
      color: tok.color,
      bold: tok.style.bold,
      italic: tok.style.italic,
      underline: tok.underline,
      ...(tok.strike ? { strike: true } : {}),
      ...(tok.highlight ? { highlight: tok.highlight } : {}),
      widthPx: w,
      ...(tok.ls ? { letterSpacingPx: tok.ls } : {}),
      ...(tok.style.kerning === false ? { kerningOff: true } : {}),
      ...(tok.outline ? { outline: tok.outline } : {}),
      ...(tok.gradient ? { gradient: tok.gradient } : {}),
      ...(tok.glow ? { glow: tok.glow } : {}),
      ...(tok.reflection ? { reflection: true } : {}),
      ...(tok.shadow ? { shadow: tok.shadow } : {}),
      ...(tok.blShift ? { baselineShiftPx: tok.blShift } : {}),
      ...(tok.blPct ? { baselinePct: tok.blPct } : {}),
      ...(tok.level != null && tok.level % 2 === 1 ? { rtl: true } : {}),
      srcRunIdx: tok.srcRun,
      ...(tok.link ? { link: tok.link } : {}),
      ...(tok.logicalOrder != null ? { logicalOrder: tok.logicalOrder } : {}),
      ascentPx: m.ascent,
    })
    x += w
  }
  const box = lineH(p, sizeM, scale, lnSpcRed)
  const leadAbove = baselineOff(p, box, descent) - ascent
  return {
    runs,
    height: box,
    ...(leadAbove ? { leadAbove } : {}),
    ascent,
    descent,
    singleH: PPT_SINGLE * sizeM,
  }
}

const PPT_SINGLE = 1.2
const PPT_BASELINE_FRAC = 0.88 / 1.2

function lineH(p: Paragraph, sizePx: number, scale: number, lnSpcRed = 0): number {
  if (p.lineExact != null) return ptToPx(p.lineExact, scale)
  const single = PPT_SINGLE * sizePx
  const base = p.lineHeight != null ? single * (p.lineHeight / 100) : single
  return base * (1 - lnSpcRed)
}

function baselineOff(p: Paragraph, box: number, descent: number): number {

  if (p.lineExact != null || (p.lineHeight != null && p.lineHeight !== 100)) {
    return PPT_BASELINE_FRAC * box
  }
  return box - descent
}

export interface TextLayoutInput {
  body: TextBody
  boxWidthPx: number
  boxHeightPx: number
  metrics: FontMetricsProvider
  vp: Viewport

  trimEdgeSpacing?: boolean

  refitAutofit?: boolean

  media?: MediaResolver

  defaultEaLang?: EaLang
}

function withDefaultEaLang(body: TextBody, ea: EaLang | undefined): TextBody {
  if (!ea || !body.paragraphs.some((p) => p.runs.some((r) => r.eaLang === undefined))) return body
  return {
    ...body,
    paragraphs: body.paragraphs.map((p) => ({
      ...p,
      runs: p.runs.map((r) => (r.eaLang === undefined ? { ...r, eaLang: ea } : r)),
    })),
  }
}

function flowIntoColumns(
  result: { lines: TextLine[]; contentHeight: number },
  availHeight: number,
  numCol: number,
  stride: number,
): { lines: TextLine[]; contentHeight: number } {
  const out: TextLine[] = []
  let col = 0
  let colTop = 0
  let maxBottom = 0
  for (const ln of result.lines) {
    let top = ln.top - colTop
    if (col < numCol - 1 && top > 0 && top + ln.height > availHeight) {
      col += 1
      colTop = ln.top
      top = 0
    }
    const dx = col * stride
    const dy = top - ln.top
    out.push({
      ...ln,
      top,
      runs:
        dx || dy
          ? ln.runs.map((r) => ({ ...r, x: r.x + dx, baselineY: r.baselineY + dy }))
          : ln.runs,
    })
    maxBottom = Math.max(maxBottom, top + ln.height)
  }
  return { lines: out, contentHeight: maxBottom }
}

export function layoutText(input: TextLayoutInput): RenderTextLayout {
  const tagged = withDefaultEaLang(input.body, input.defaultEaLang)
  if (tagged !== input.body) return layoutText({ ...input, body: tagged })
  const { body, boxWidthPx, boxHeightPx, metrics, vp } = input
  const insets = {
    l: emuToPx(body.insets?.l ?? DEFAULT_INSETS_EMU.l, vp.scale),
    t: emuToPx(body.insets?.t ?? DEFAULT_INSETS_EMU.t, vp.scale),
    r: emuToPx(body.insets?.r ?? DEFAULT_INSETS_EMU.r, vp.scale),
    b: emuToPx(body.insets?.b ?? DEFAULT_INSETS_EMU.b, vp.scale),
  }
  const availWidth = Math.max(boxWidthPx - insets.l - insets.r, 1)
  const availHeight = Math.max(boxHeightPx - insets.t - insets.b, 1)
  const wrap = body.wrap !== false

  if (body.vert === 'vert' || body.vert === 'vert270') return layoutTextRotated(input, body.vert)
  if (body.vert)
    return {
      ...layoutTextVertical(
        body,
        body.vert,
        availWidth,
        availHeight,
        insets,
        wrap,
        metrics,
        vp.scale,
      ),
      autofit: body.autofit ?? 'none',
    }

  const numCol = body.numCol && body.numCol > 1 ? Math.floor(body.numCol) : 1
  const colGapPx = numCol > 1 ? emuToPx(body.spcCol ?? 0, vp.scale) : 0
  const colWidth =
    numCol > 1 ? Math.max((availWidth - (numCol - 1) * colGapPx) / numCol, 1) : availWidth

  const build = (fontScale: number, lnSpcRed: number) =>
    layoutAll(
      body,
      colWidth,
      wrap,
      metrics,
      vp.scale,
      fontScale,
      lnSpcRed,
      input.trimEdgeSpacing,
      input.media,
    )

  const storedScale = body.autofit === 'shrink' ? (body.fontScale ?? 1) : 1
  const storedRed = body.autofit === 'shrink' ? (body.lnSpcReduction ?? 0) : 0
  let fontScale = storedScale
  let lnSpcReduction = storedRed
  let result = build(fontScale, lnSpcReduction)

  const fitSpan = (r: { lines: TextLine[]; contentHeight: number }): number => {
    let top: number | undefined
    let bottom: number | undefined
    for (const ln of r.lines) {
      if (!ln.runs.some((run) => run.text.trim())) continue
      top ??= ln.top
      bottom = ln.top + ln.height
    }
    return bottom === undefined ? r.contentHeight : bottom - (top ?? 0)
  }

  const fitTarget = availHeight * numCol

  if (
    body.autofit === 'shrink' &&
    (input.refitAutofit || body.fontScale == null) &&
    fitSpan(result) > fitTarget * 1.03
  ) {
    for (const [fs, red] of SHRINK_STEPS) {
      if (fs >= storedScale - 1e-6) continue
      const effRed = Math.max(red, storedRed)
      const r = build(fs, effRed)
      fontScale = fs
      lnSpcReduction = effRed
      result = r
      if (fitSpan(r) <= fitTarget) break

    }
  }
  if (numCol > 1) result = flowIntoColumns(result, availHeight, numCol, colWidth + colGapPx)

  const anchor = body.anchor ?? 'top'

  const extraH = availHeight - (result.inkBottom ?? result.contentHeight)
  const dy = anchor === 'middle' ? extraH / 2 : anchor === 'bottom' ? extraH : 0

  let dxCtr = 0
  if (body.anchorCtr && numCol === 1) {
    let minX = Infinity
    let maxX = -Infinity
    for (const ln of result.lines) {
      for (const r of ln.runs) {
        if (!r.text) continue
        if (r.x < minX) minX = r.x
        if (r.x + r.widthPx > maxX) maxX = r.x + r.widthPx
      }
    }
    if (maxX > minX) dxCtr = (availWidth - (maxX - minX)) / 2 - minX
  }
  const lines =
    dy || dxCtr
      ? result.lines.map((ln) => ({
          ...ln,
          top: ln.top + dy,
          runs: ln.runs.map((r) => ({ ...r, x: r.x + dxCtr, baselineY: r.baselineY + dy })),
        }))
      : result.lines

  let extrusion: RenderTextLayout['extrusion']
  if (body.extrusion3d) {
    const e = body.extrusion3d
    const d = emuToPx(e.depthEmu, vp.scale)
    const la = (e.latDeg * Math.PI) / 180
    const lo = (e.lonDeg * Math.PI) / 180
    extrusion = {
      color: e.color,
      dx: -d * Math.sin(lo),
      dy: d * Math.sin(la) * Math.cos(lo),
    }
  }

  return {
    lines,
    insets,
    anchor,
    fontScale,
    ...(lnSpcReduction ? { lnSpcReduction } : {}),
    contentHeight: result.contentHeight,
    ...(result.inkBottom ? { inkBottom: result.inkBottom } : {}),
    wrap,
    autofit: body.autofit ?? 'none',
    ...(extrusion ? { extrusion } : {}),
    ...(body.txWarp ? { txWarp: body.txWarp } : {}),
  }
}

const SHRINK_STEPS: Array<[number, number]> = [
  [0.925, 0],
  [0.85, 0.1],
  [0.775, 0.1],
  [0.7, 0.2],
  [0.625, 0.2],
  [0.55, 0.2],
  [0.475, 0.2],
  [0.4, 0.2],
  [0.325, 0.2],
  [0.25, 0.2],
]

function layoutTextRotated(input: TextLayoutInput, vert: 'vert' | 'vert270'): RenderTextLayout {
  const { body, boxWidthPx, boxHeightPx, vp } = input
  const ins = {
    l: body.insets?.l ?? DEFAULT_INSETS_EMU.l,
    t: body.insets?.t ?? DEFAULT_INSETS_EMU.t,
    r: body.insets?.r ?? DEFAULT_INSETS_EMU.r,
    b: body.insets?.b ?? DEFAULT_INSETS_EMU.b,
  }
  const h = layoutText({
    ...input,
    body: {
      ...body,
      vert: undefined,

      insets: { l: ins.t, r: ins.b, t: ins.l, b: ins.r },
    },
    boxWidthPx: boxHeightPx,
    boxHeightPx: boxWidthPx,
  })
  const realInsets = {
    l: emuToPx(ins.l, vp.scale),
    t: emuToPx(ins.t, vp.scale),
    r: emuToPx(ins.r, vp.scale),
    b: emuToPx(ins.b, vp.scale),
  }

  const wc = Math.max(boxWidthPx - realInsets.l - realInsets.r, 1)
  const hc = Math.max(boxHeightPx - realInsets.t - realInsets.b, 1)

  const lines = h.lines.map((ln) => ({
    ...ln,
    runs: ln.runs.map((r) => {
      const topOff = 0.8 * r.fontSizePx
      return vert === 'vert'
        ? { ...r, x: wc - (r.baselineY - topOff), baselineY: r.x + topOff, rotate90: true }
        : { ...r, x: r.baselineY - topOff, baselineY: hc - r.x + topOff, rotate270: true }
    }),
  }))

  let contentHeight = 0
  for (const ln of h.lines)
    for (const r of ln.runs) contentHeight = Math.max(contentHeight, r.x + r.widthPx)
  const { inkBottom: _layoutSpaceInk, ...rest } = h
  return { ...rest, lines, insets: realInsets, vert, contentHeight }
}

function layoutTextVertical(
  body: TextBody,
  vert: NonNullable<TextBody['vert']>,
  availWidth: number,
  availHeight: number,
  insets: { l: number; t: number; r: number; b: number },
  wrap: boolean,
  metrics: FontMetricsProvider,
  scale: number,
): RenderTextLayout {
  const fontScale = body.autofit === 'shrink' ? (body.fontScale ?? 1) : 1

  interface Col {
    runs: GlyphRun[]
    usedH: number
    colW: number
    paraStart: boolean
    align?: Paragraph['align']
    alignExplicit?: boolean
    rtl?: boolean
    softBreakAfter?: number

    gapBefore: number
    gapAfter: number
  }
  const cols: Col[] = []
  const autoNum = new AutoNumCounter()

  for (const p of body.paragraphs) {
    const paraCols: Col[] = []
    let cur: GlyphRun[] = []
    let curH = 0
    let agg = { ascent: 0, descent: 0, size: 0 }

    const finishCol = (soft?: number) => {
      let size = agg.size
      if (!cur.length)
        size = ptToPx(
          fontScale !== 1 ? Math.max(1, Math.round(DEFAULT_SIZE_PT * fontScale)) : DEFAULT_SIZE_PT,
          scale,
        )
      paraCols.push({
        runs: cur,
        usedH: curH,

        colW: lineH(p, size, scale, 0),
        paraStart: false,
        ...(soft != null ? { softBreakAfter: soft } : {}),
        gapBefore: 0,
        gapAfter: 0,
      })
      cur = []
      curH = 0
      agg = { ascent: 0, descent: 0, size: 0 }
    }

    const pushCell = (
      tok: Token,
      g: string,
      isBullet = false,
      numType?: string,
      startAt?: number,
    ) => {
      const m = metrics.metrics(tok.style)

      const adv = m.ascent + m.descent + tok.ls
      if (wrap && cur.length && curH + adv > availHeight) finishCol()
      agg = {
        ascent: Math.max(agg.ascent, m.ascent),
        descent: Math.max(agg.descent, m.descent),
        size: Math.max(agg.size, tok.style.fontSizePx),
      }
      cur.push({
        text: g,
        x: 0,
        baselineY: curH + m.ascent,
        fontFamily: metrics.displayFamily?.(tok.style, g) ?? tok.style.fontFamily,
        ...(tok.srcFont ? { srcFontFamily: tok.srcFont } : {}),
        fontSizePx: tok.style.fontSizePx,
        color: tok.color,
        bold: tok.style.bold,
        italic: tok.style.italic,
        underline: tok.underline,
        ...(tok.strike ? { strike: true } : {}),
        ...(tok.highlight ? { highlight: tok.highlight } : {}),
        ...(tok.outline ? { outline: tok.outline } : {}),
        ...(tok.gradient ? { gradient: tok.gradient } : {}),
        ...(tok.glow ? { glow: tok.glow } : {}),
        ...(tok.reflection ? { reflection: true } : {}),
        ...(tok.shadow ? { shadow: tok.shadow } : {}),
        widthPx: metrics.measure(g, tok.style),
        ...(tok.blPct ? { baselinePct: tok.blPct } : {}),
        ...(isBullet ? { isBullet: true } : { srcRunIdx: tok.srcRun }),
        ...(numType ? { numType } : {}),
        ...(numType && startAt != null ? { startAt } : {}),
        ...(!isBullet && tok.link ? { link: tok.link } : {}),
        ascentPx: m.ascent,
      })
      curH += adv
    }

    const pushRotated = (tok: Token) => {
      const m = metrics.metrics(tok.style)
      const adv = tokenWidth(tok, metrics)
      if (wrap && cur.length && curH + adv > availHeight) finishCol()
      agg = {
        ascent: Math.max(agg.ascent, m.ascent),
        descent: Math.max(agg.descent, m.descent),
        size: Math.max(agg.size, tok.style.fontSizePx),
      }
      cur.push({
        text: tok.text,
        x: 0,
        baselineY: curH + m.ascent,
        fontFamily: metrics.displayFamily?.(tok.style, tok.text) ?? tok.style.fontFamily,
        ...(tok.srcFont ? { srcFontFamily: tok.srcFont } : {}),
        fontSizePx: tok.style.fontSizePx,
        color: tok.color,
        bold: tok.style.bold,
        italic: tok.style.italic,
        underline: tok.underline,
        ...(tok.strike ? { strike: true } : {}),
        ...(tok.highlight ? { highlight: tok.highlight } : {}),
        ...(tok.outline ? { outline: tok.outline } : {}),
        ...(tok.gradient ? { gradient: tok.gradient } : {}),
        ...(tok.glow ? { glow: tok.glow } : {}),
        ...(tok.reflection ? { reflection: true } : {}),
        ...(tok.shadow ? { shadow: tok.shadow } : {}),
        widthPx: adv,

        ...(tok.style.kerning === false ? { kerningOff: true } : {}),
        rotate90: true,
        srcRunIdx: tok.srcRun,
        ...(tok.link ? { link: tok.link } : {}),
        ascentPx: m.ascent,
      })
      curH += adv
    }

    const hasText = p.runs.some((r) => r.text.trim())
    const bulletType = p.bullet?.type
    const hasBullet = hasText && isBulletKind(bulletType)
    const num = autoNum.next(p, hasText)
    if (hasBullet && p.runs[0]) {
      const base = runStyle(p.runs[0], scale, fontScale)
      let st = bulletRunStyle(base, p.bullet, scale, fontScale)

      let glyph =
        bulletType === 'number'
          ? formatAutoNum(num ?? 1, p.bullet?.numType)
          : (p.bullet?.char ?? '•')
      const sym = bulletType === 'char' ? symbolBulletText(p.bullet?.font, glyph) : undefined
      if (sym) {
        glyph = sym
        st = { ...st, fontFamily: p.bullet!.font! }
      }
      pushCell(
        {
          text: '',
          style: st,
          color: p.bullet?.color ?? p.runs[0].color ?? '#000000',
          underline: false,
          ls: 0,
          breakable: false,
          isSpace: false,
          srcRun: 0,
        },
        glyph,
        true,
        bulletType === 'number' ? (p.bullet?.numType ?? 'arabicPeriod') : undefined,
        bulletType === 'number' ? p.bullet?.startAt : undefined,
      )
    }

    for (const rawTok of tokenizeParagraph(p, scale, fontScale)) {
      const tok = substituteStyle(rawTok, metrics)
      if (tok.isBreak) {
        finishCol(tok.srcRun)
        continue
      }

      const hasWide = [...tok.text].some((ch) => isWideChar(ch.codePointAt(0) ?? 0))
      if (vert !== 'wordArtVert' && !hasWide && tok.text.trim()) {
        pushRotated(tok)
        continue
      }
      for (const g of graphemes(tok.text)) pushCell(tok, g)
    }
    if (cur.length || !paraCols.length) finishCol()

    paraCols[0]!.paraStart = true
    const singleW = paraCols[0]!.colW
    paraCols[0]!.gapBefore =
      ptToPx(p.spaceBefore ?? 0, scale) +
      (p.spaceBeforePct ? singleW * (p.spaceBeforePct / 100) : 0)
    paraCols[paraCols.length - 1]!.gapAfter =
      ptToPx(p.spaceAfter ?? 0, scale) + (p.spaceAfterPct ? singleW * (p.spaceAfterPct / 100) : 0)
    if (p.align) {
      for (const c of paraCols) {
        c.align = p.align
        c.alignExplicit = true
      }
    }
    if (paraBaseRtl(p)) for (const c of paraCols) c.rtl = true
    cols.push(...paraCols)
  }

  const ltr = vert === 'wordArtVert'
  const contentW = cols.reduce((a, c) => a + c.gapBefore + c.colW + c.gapAfter, 0)
  const anchor = body.anchor ?? 'top'
  const extraW = availWidth - contentW
  const anchorOff = anchor === 'middle' ? extraW / 2 : anchor === 'bottom' ? extraW : 0
  let xFlow = ltr ? anchorOff : availWidth - anchorOff
  let contentHeight = 0
  const lines: TextLine[] = cols.map((c) => {
    let colX: number
    if (ltr) {
      xFlow += c.gapBefore
      colX = xFlow
      xFlow = colX + c.colW + c.gapAfter
    } else {
      xFlow -= c.gapBefore
      colX = xFlow - c.colW
      xFlow = colX - c.gapAfter
    }

    const dy =
      c.align === 'center'
        ? (availHeight - c.usedH) / 2
        : c.align === 'right'
          ? availHeight - c.usedH
          : 0
    contentHeight = Math.max(contentHeight, dy + c.usedH)
    return {
      runs: c.runs.map((r) => ({
        ...r,

        x: r.rotate90 ? colX + (c.colW + r.fontSizePx) / 2 : colX + (c.colW - r.widthPx) / 2,
        baselineY: r.baselineY + dy,
      })),
      top: dy,
      height: c.usedH,
      paraStart: c.paraStart,
      ...(c.softBreakAfter != null ? { softBreakAfter: c.softBreakAfter } : {}),
      ...(c.alignExplicit && c.align ? { align: c.align } : {}),
      ...(c.rtl ? { rtl: true } : {}),
    }
  })

  return { lines, insets, anchor, fontScale, contentHeight, wrap, vert }
}

function alignOffset(align: Paragraph['align'], availWidth: number, lineWidth: number): number {
  if (align === 'center') return (availWidth - lineWidth) / 2
  if (align === 'right') return availWidth - lineWidth
  return 0
}

function layoutAll(
  body: TextBody,
  availWidth: number,
  wrap: boolean,
  metrics: FontMetricsProvider,
  scale: number,
  fontScale: number,
  lnSpcRed: number,
  trimEdgeSpacing?: boolean,
  media?: MediaResolver,
): { lines: TextLine[]; contentHeight: number; inkBottom?: number } {
  const outLines: TextLine[] = []

  let inkBottom = 0
  let y = 0
  const autoNum = new AutoNumCounter()
  for (const [pIdx, p] of body.paragraphs.entries()) {

    const marLPx = emuToPx(p.marL ?? (p.level ? p.level * 457200 : 0), scale)
    const indentPx = emuToPx(p.indent ?? 0, scale)
    const hasText = p.runs.some((r) => r.text.trim())
    const bulletType = p.bullet?.type
    const hasBullet = hasText && isBulletKind(bulletType)
    const num = autoNum.next(p, hasText)

    const bulletImage =
      hasBullet && bulletType === 'blip' && p.bullet?.mediaRef
        ? media?.(p.bullet.mediaRef)
        : undefined
    let bulletText =
      bulletType === 'number'
        ? formatAutoNum(num ?? 1, p.bullet?.numType)
        : bulletImage
          ? ''
          : (p.bullet?.char ?? '•')
    const symText = bulletType === 'char' ? symbolBulletText(p.bullet?.font, bulletText) : undefined
    if (symText) bulletText = symText

    const textX = marLPx
    const marRPx = emuToPx(p.marR ?? 0, scale)
    const avail = Math.max(availWidth - textX - marRPx, 1)

    const mirror = paraBaseRtl(p)

    const align = p.align ?? (mirror ? ('right' as const) : undefined)

    let bulletSt: RunStyle | undefined
    let bulletW = 0
    let bulletImgH = 0
    if (hasBullet) {
      bulletSt = bulletRunStyle(runStyle(p.runs[0]!, scale, fontScale), p.bullet, scale, fontScale)
      if (symText) bulletSt = { ...bulletSt, fontFamily: p.bullet!.font! }

      if (bulletImage) {
        bulletImgH = bulletSt.fontSizePx * 0.75
        bulletW = bulletImgH * imageAspect(bulletImage)
      } else bulletW = metrics.measure(bulletText, bulletSt)
    }
    const bulletX = Math.max(marLPx + indentPx, 0)

    const bulletOverflowPx = hasBullet ? Math.max(bulletX + bulletW - textX, 0) : 0

    const firstLineDx = hasBullet ? bulletOverflowPx : Math.max(indentPx, -marLPx)
    const laid = layoutParagraph(p, avail, wrap, metrics, scale, fontScale, lnSpcRed, firstLineDx, {
      stopsPx: (p.tabStops ?? []).map((t) => emuToPx(t.pos, scale)),
      defaultPx: Math.max(emuToPx(p.defTabSz ?? 914400, scale), 1),
      originPx: textX,
    })

    const singleH = laid[0]?.singleH ?? 0
    if (pIdx !== 0)
      y +=
        ptToPx(p.spaceBefore ?? 0, scale) +
        (p.spaceBeforePct ? singleH * (p.spaceBeforePct / 100) : 0)
    laid.forEach((ln, li) => {
      const baseline = y + (ln.leadAbove ?? 0) + ln.ascent
      inkBottom = Math.max(inkBottom, baseline + ln.descent)
      const lineWidth = ln.runs.reduce((acc, r) => acc + r.widthPx, 0)

      const firstShift = !hasBullet && li === 0 ? firstLineDx : 0
      const bulletShift = li === 0 ? bulletOverflowPx : 0

      let lineRuns = ln.runs
      if (
        align === 'justify' &&
        wrap &&
        li < laid.length - 1 &&
        ln.softBreakAfter == null &&
        ln.runs.length
      ) {
        const extra = avail - firstShift - bulletShift - lineWidth

        const last = ln.runs.length - 1
        const spaceCount = ln.runs.reduce(
          (acc, r, i) =>
            acc + ((i === last ? r.text.replace(/ +$/, '') : r.text).match(/ /g)?.length ?? 0),
          0,
        )
        if (extra > 0 && spaceCount > 0 && !ln.runs.some((r) => r.rtl)) {
          const per = extra / spaceCount
          let remaining = spaceCount
          let shift = 0
          lineRuns = ln.runs.flatMap((r) => {
            if (remaining <= 0 || !r.text.includes(' ')) return [{ ...r, x: r.x + shift }]
            const style = {
              fontFamily: r.fontFamily,
              fontSizePx: r.fontSizePx,
              bold: r.bold,
              italic: r.italic,
            }
            const ls = r.letterSpacingPx ?? 0
            const frags = r.text.match(/[^ ]+ *| +/g) ?? [r.text]
            const widths = frags.map((f) => metrics.measure(f, style) + ls * [...f].length)
            const wSum = widths.reduce((a, b) => a + b, 0)

            const norm = wSum > 0 ? r.widthPx / wSum : 1
            let fx = r.x + shift
            return frags.map((f, i) => {
              const natural = widths[i]! * norm
              const nSp = Math.min(/ +$/.exec(f)?.[0].length ?? 0, remaining)
              remaining -= nSp
              const frag = { ...r, text: f, x: fx, widthPx: natural + nSp * per }
              fx += natural + nSp * per
              shift += nSp * per
              return frag
            })
          })
        } else {
          const totalChars = ln.runs.reduce((acc, r) => acc + [...r.text].length, 0)
          if (totalChars > 1 && extra > 0) {
            const per = extra / (totalChars - 1)
            let consumed = 0
            lineRuns = ln.runs.map((r) => {
              const chars = [...r.text].length
              const jr = {
                ...r,
                x: r.x + consumed * per,
                widthPx: r.widthPx + chars * per,
                justifyExtraPx: per,
              }
              consumed += chars
              return jr
            })
          }
        }
      }

      const off = alignOffset(align, avail, lineWidth + bulletShift)
      let dx = textX + firstShift + bulletShift + off

      const rightEdge = availWidth - textX - firstShift - bulletShift
      const mirrorSpread = mirror && align === 'justify' && lineRuns !== ln.runs
      if (mirror) {

        dx =
          mirrorSpread || align === 'left'
            ? marRPx
            : align === 'center'
              ? marRPx + (rightEdge - marRPx - lineWidth) / 2
              : rightEdge - lineWidth
      }
      const runs = lineRuns.map((r) => ({
        ...r,
        x: r.x + dx,
        baselineY: baseline - (r.baselineShiftPx ?? 0),
      }))
      if (hasBullet && li === 0) {
        const st = bulletSt!

        const bx = mirror
          ? dx + (mirrorSpread ? rightEdge : lineWidth) + (textX + bulletShift - bulletX - bulletW)
          : bulletX + off
        runs.unshift({
          text: bulletText,
          x: bx,
          ...(mirror ? { rtl: true } : {}),
          baselineY: baseline,
          fontFamily: metrics.displayFamily?.(st, bulletText) ?? st.fontFamily,
          fontSizePx: st.fontSizePx,
          color: p.bullet?.color ?? p.runs[0]?.color ?? '#000000',
          bold: st.bold,
          italic: false,
          underline: false,
          widthPx: bulletW,
          isBullet: true,
          ...(bulletType === 'number' ? { numType: p.bullet?.numType ?? 'arabicPeriod' } : {}),
          ...(bulletType === 'number' && p.bullet?.startAt != null
            ? { startAt: p.bullet.startAt }
            : {}),
          ...(bulletImage ? { image: bulletImage } : {}),
          ascentPx: bulletImage ? bulletImgH : metrics.metrics(st).ascent,
        })
      }
      outLines.push({
        runs,
        top: y,
        height: ln.height,
        ...(ln.leadAbove ? { leadAbove: ln.leadAbove } : {}),
        paraStart: li === 0,
        ...(ln.trailingSpace ? { trailingSpace: true } : {}),
        ...(ln.trailingText ? { trailingText: ln.trailingText } : {}),
        ...(ln.softBreakAfter != null ? { softBreakAfter: ln.softBreakAfter } : {}),
        ...(p.align ? { align: p.align } : {}),
        ...(paraBaseRtl(p) ? { rtl: true } : {}),
        ...(p.level ? { level: p.level } : {}),
        ...(marLPx ? { marLPx } : {}),
        ...(indentPx ? { indentPx } : {}),
      })
      y += ln.height
    })
    if (!(trimEdgeSpacing && pIdx === body.paragraphs.length - 1))
      y +=
        ptToPx(p.spaceAfter ?? 0, scale) + (p.spaceAfterPct ? singleH * (p.spaceAfterPct / 100) : 0)
  }
  return { lines: outLines, contentHeight: y, inkBottom }
}
