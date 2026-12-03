import {
  CJK_LETTERED_RE as CJK_NAMED_RE,
  isEastAsianFaceName,
  isJapaneseFaceName,
  isKoreanFaceName,
  KO_FACE_RE as KO_FONT_RE,
} from './text-layout/face-info'
import type { DocGrid } from '@neuprose/docx-engine'
import {
  isCjkLetterChar,
  isDoubleByteChar,
  isEastAsianChar,
  isEastAsianLangTag,
  isHangulChar,
  textHasEastAsian,
} from '@neuprose/docx-engine'
import {
  arabicCodePage,
  latinSlotSubstitute,
  type ResolvedFace,
} from '@neuprose/font-metrics/resolve'

import {
  recordResolveDiff,
  resolveDeclaredFace,
  setResolverEmbeddedFaces,
  setResolverFontTable,
} from './font-resolve'
import {
  ARABIC_NAME_RE,
  MONO_FONT_RE,
  NOTO_HAN_REGIONAL_RE,
  THAI_FONT_RE,
} from './font-name-patterns'
import {
  BOX,
  CJK_SANS,
  CJK_SERIF,
  cssChain,
  JA_SANS,
  JA_SERIF,
  KO_SANS,
  KO_SERIF,
  namedFaceChain,
} from './text-layout/face-chains'
import {
  LINE_FACTOR_PINS,
  LINE_FACTOR_RULES,
  LINE_FACTORS,
  type LineFactorStage,
} from './line-factors.generated'
import standInBoxesJson from './fonts/stand-in-boxes.json'

export interface RunStyle {
  fontFamily: string
  fontSizePx: number
  bold: boolean
  italic: boolean
}

export interface FontMetrics {
  ascent: number
  descent: number
  lineHeight: number
}

export interface FontMetricsProvider {
  metrics(style: RunStyle): FontMetrics
  measure(text: string, style: RunStyle): number
}

export function monospaceAdvanceEm(fontFamily: string): number | null {
  const head = fontFamily.split(',')[0]
  if (/^'?(ms (gothic|mincho)|ＭＳ (ゴシック|\u660e\u671d))'?$/i.test(head.trim())) return 0.5
  if (!MONO_FONT_RE.test(head)) return null
  return /consolas/i.test(head) ? 0.55 : 0.6
}

function charAdvanceEm(code: number): number {
  if (
    isHangul(code) ||
    (code >= 0x3000 && code <= 0x30ff) ||
    (code >= 0x3400 && code <= 0x9fff) ||
    (code >= 0xf900 && code <= 0xfaff) ||
    (code >= 0xff00 && code <= 0xff60) ||
    (code >= 0xffe0 && code <= 0xffe6)
  ) {
    return 1.0
  }
  if (code >= 0x1f000 || (code >= 0x2600 && code <= 0x27bf)) return 1.0

  if (
    (code >= 0x0600 && code <= 0x06ff) ||
    (code >= 0x0750 && code <= 0x077f) ||
    (code >= 0x08a0 && code <= 0x08ff)
  ) {
    return 0.35
  }
  if ("iIlj.,:;'!|".includes(String.fromCharCode(code))) return 0.28
  if (' ftr'.includes(String.fromCharCode(code))) return 0.32
  if ('mwMW'.includes(String.fromCharCode(code))) return 0.82
  return 0.52
}

export class HeuristicMetrics implements FontMetricsProvider {
  metrics(style: RunStyle): FontMetrics {
    const s = style.fontSizePx

    return {
      ascent: s * 0.8,
      descent: s * 0.2,
      lineHeight: s * lineHeightFactor(style.fontFamily),
    }
  }

  measure(text: string, style: RunStyle): number {
    const monoEm = monospaceAdvanceEm(style.fontFamily)
    let em = 0
    for (const ch of text) {
      const cp = ch.codePointAt(0) ?? 0
      const base = charAdvanceEm(cp)

      em += monoEm !== null && base < 1 ? monoEm : base
    }
    const boldFactor = style.bold && monoEm === null ? 1.04 : 1
    return em * style.fontSizePx * boldFactor
  }
}

export class CanvasMetrics implements FontMetricsProvider {
  private cache = new Map<string, number>()
  constructor(
    private ctx: CanvasRenderingContext2D,
    private fallback: FontMetricsProvider = new HeuristicMetrics(),
  ) {

    if ('fontKerning' in ctx) ctx.fontKerning = 'none'

    if (typeof document !== 'undefined' && document.fonts?.addEventListener) {
      document.fonts.addEventListener('loadingdone', () => this.cache.clear())
    }
  }

  metrics(style: RunStyle): FontMetrics {
    return this.fallback.metrics(style)
  }

  measure(text: string, style: RunStyle): number {
    const font = `${style.italic ? 'italic ' : ''}${style.bold ? 'bold ' : ''}${style.fontSizePx}px ${cssFontFamily(style.fontFamily)}`
    const key = `${font}|${text}`
    let w = this.cache.get(key)
    if (w === undefined) {
      this.ctx.font = font
      w = this.ctx.measureText(text).width
      if (this.cache.size > 20000) this.cache.clear()
      this.cache.set(key, w)
    }
    return w
  }
}

function canvasContext(): CanvasRenderingContext2D | null {
  try {
    return typeof document === 'undefined'
      ? null
      : document.createElement('canvas').getContext('2d')
  } catch {
    return null
  }
}

let canvasMetricsSingleton: FontMetricsProvider | null | undefined

export function canvasMetrics(): FontMetricsProvider | null {
  if (canvasMetricsSingleton !== undefined) return canvasMetricsSingleton
  const ctx = canvasContext()
  canvasMetricsSingleton =
    ctx && typeof ctx.measureText === 'function' ? new CanvasMetrics(ctx) : null
  return canvasMetricsSingleton
}

let embeddedLineBoxes = new Map<string, { factor: number; descent: number }>()

function embeddedBox(fontFamily: string): { factor: number; descent: number } | undefined {
  const box = embeddedLineBoxes.get(fontFamily.normalize('NFKC').toLowerCase().trim())
  if (!box) return undefined
  return resolveDeclaredFace(fontFamily)?.source === 'embedded' ? box : undefined
}

export function setEmbeddedLineMetrics(
  faces: ReadonlyArray<{ family: string; ascent: number; descent: number; lineGap: number }>,
): void {
  embeddedLineBoxes = new Map()
  for (const f of faces) {
    const key = f.family.normalize('NFKC').toLowerCase().trim()
    const factor = f.ascent + f.descent + f.lineGap
    if (embeddedLineBoxes.has(key) || !(factor > 0.5 && factor < 4)) continue
    embeddedLineBoxes.set(key, { factor: Math.round(factor * 1e4) / 1e4, descent: f.descent })
  }
  setResolverEmbeddedFaces(faces.map((f) => ({ ...f, eastAsian: isCjkFontName(f.family) })))
}

const SIMSUN_NAME_RE = /simsun|\u5b8b\u4f53|xiaobiaosong|\u5c0f\u6807\u5b8b/

export function tableLineHeightFactor(fontFamily: string): number {
  return knownLineFactor(fontFamily) ?? unknownLatinFactor(fontFamily)
}

export function lineHeightFactor(fontFamily: string): number {
  const known = knownLineFactor(fontFamily)
  const legacy = known ?? unknownLatinFactor(fontFamily)
  const face = resolveDeclaredFace(fontFamily)
  if (face && resolverAnswers(fontFamily, face, known)) return face.lineFactor
  if (face?.lineFactor !== legacy) recordResolveDiff(fontFamily, legacy, face)
  return legacy
}

function resolverAnswers(name: string, face: ResolvedFace, known: number | undefined): boolean {
  const key = name.normalize('NFKC').toLowerCase().trim()

  const real = face.source === 'installed' && !face.substituted && face.metrics.eastAsian
  if (known !== undefined && !real && LINE_FACTOR_PINS.some((pin) => pin.test(key))) return false
  if (face.metrics.eastAsian) {

    if (!face.substituted) {
      const shipped = face.source !== 'installed' && face.source !== 'system'
      return (
        (shipped || isCjkFontName(name) || installedEaCharsetFace(name)) && !krCharsetRoute(name)
      )
    }

    return true
  }
  if (face.source === 'embedded') return false
  if (face.substituted) {

    if (CJK_NAMED_RE.test(key) && altNameRouted(key, face)) return true
    return face.exception && known === undefined
  }
  return latinCutover(name, face, known)
}

function altNameRouted(key: string, face: ResolvedFace): boolean {
  const alt = docFontTable.get(key)?.altName
  return !!alt && alt.normalize('NFKC').toLowerCase().trim() === face.path[1]
}

function latinCutover(name: string, face: ResolvedFace, known: number | undefined): boolean {
  if (face.substituted || face.metrics.eastAsian) return false
  if (isCjkFontName(name)) return false
  return known === undefined || known === face.lineFactor
}

function unknownLatinFactor(fontFamily: string): number {
  const alt = missingLatinAltName(fontFamily)
  if (alt) return lineHeightFactor(alt)
  return missingLatinSubstitute(fontFamily) === 'calibri'
    ? LINE_FACTORS.calibri!.factor
    : LINE_FACTORS.cambria!.factor
}

function ruleFactor(f: string, stage: LineFactorStage): number | undefined {
  for (const rule of LINE_FACTOR_RULES) {
    if (rule.stage !== stage || !rule.match.test(f) || rule.exclude?.test(f)) continue
    return rule.factor
  }
  return undefined
}

function knownLineFactor(fontFamily: string): number | undefined {
  const f = fontFamily.toLowerCase()

  const embedded = embeddedBox(fontFamily)

  if (embedded && !isCjkFontName(fontFamily)) return embedded.factor
  const first = ruleFactor(f, 'first')
  if (first !== undefined) return first

  if (
    /mincho|\u660e\u671d|\u30b4\u30b7\u30c3\u30af|ms (ui )?p?gothic|hiragino|osaka|kozuka|\u5c0f\u585a/.test(
      f.normalize('NFKC'),
    )
  )
    return simsunLineFactor()
  if (/^(noto|source han) (sans|serif)( cjk)? ?(sc|cn|tc|tw|hk)\b/.test(f))
    return simsunLineFactor()
  const arabicCloud = ruleFactor(f, 'arabic')
  if (arabicCloud !== undefined) return arabicCloud
  const arabicAlt = arabicAltNameFace(fontFamily) ?? arabicCodePageFace(fontFamily)
  if (arabicAlt) return lineHeightFactor(arabicAlt)
  const latin = ruleFactor(f, 'latin')
  if (latin !== undefined) return latin

  const krRoute = krCharsetRoute(f)
  if (krRoute) return krRoute === 'malgun' ? malgunLineFactor() : batangLineFactor()

  if (/[\uac00-\ud7a3]/.test(f)) return batangLineFactor()

  if (/[\u4e00-\u9fff]/.test(f)) return simsunLineFactor()

  return ruleFactor(f, 'last')
}

const SYMBOL_FACE_ASCENT: Record<string, number> = {
  symbol: 1.0054,
  'segoe ui symbol': 1.0791,
  wingdings: 0.8989,
  'wingdings 2': 0.8433,
  'wingdings 3': 0.9277,
  webdings: 0.7998,
}

const LEGACY_FACE_ALIAS: Array<[RegExp, string]> = [
  [/^times\b(?! new)/, 'Times New Roman'],
  [/^courier\b(?! new)/, 'Courier New'],
  [/^helvetica\b(?! neue)/, 'Arial'],
  [/^arial unicode/, 'Arial'],
]

function legacyFaceAlias(font: string): string | undefined {
  const key = font.normalize('NFKC').toLowerCase().trim()
  return LEGACY_FACE_ALIAS.find(([re]) => re.test(key))?.[1]
}

function latinFace(font: string): ResolvedFace | null {
  if (!font.trim()) return null
  return resolveDeclaredFace(legacyFaceAlias(font) ?? font)
}

function latinDescent(font: string): number {
  const embedded = embeddedBox(font)?.descent
  if (embedded !== undefined) return embedded
  const face = latinFace(font)
  return face && !face.metrics.eastAsian ? face.metrics.descent : 0.25
}

export function oversizedMarkerExtraPt(
  markerFont: string,
  markerPt: number,
  textPt: number,
): number | null {
  if (!(markerPt > textPt) || !(textPt > 0)) return null
  const extra = (markerPt - textPt) * (lineHeightFactor(markerFont) - latinDescent(markerFont))
  return Math.round(extra * 1000) / 1000
}

function markerFaceAscent(font: string): number | undefined {
  const key = font.trim().toLowerCase()
  const symbol = SYMBOL_FACE_ASCENT[key]
  if (symbol !== undefined) return symbol
  const face = resolveDeclaredFace(font)

  if (!face?.metrics.eastAsian || !isCjkFontName(font) || /^arial unicode/.test(key))
    return undefined
  const { ascent, descent } = face.metrics
  return ascent + (lineHeightFactor(font) - ascent - descent) / 2
}

export function markerFaceLifts(font: string): boolean {
  return markerFaceAscent(font) !== undefined
}

export function symbolBulletLinePt(
  symbolFont: string,
  markerPt: number,
  textFont: string | null,
  textPt: number,
): number | null {
  const asc = markerFaceAscent(symbolFont)
  if (asc === undefined || !(markerPt > 0) || !(textPt > 0)) return null
  const line = asc * markerPt + latinDescent(textFont ?? '') * textPt
  if (line <= lineHeightFactor(textFont ?? 'Calibri') * textPt + 0.01) return null
  return Math.round(line * 1000) / 1000
}

export { NOTO_HAN_REGIONAL_RE }

export function cjkDeclaredLineFactor(fontFamily: string): number | null {
  const krName = krNameLineFactor(fontFamily)
  if (krName !== null) return krName
  const m = NOTO_HAN_REGIONAL_RE.exec(fontFamily.toLowerCase())
  if (!m) return null
  if (m[1] === 'kr') return lineHeightFactor(fontFamily)

  const face = resolveDeclaredFace(fontFamily)
  if (face && face.source === 'installed' && !face.substituted && face.metrics.eastAsian)
    return lineHeightFactor(fontFamily)
  return simsunLineFactor()
}

export const simsunLineFactor = (): number => resolveDeclaredFace('SimSun')?.lineFactor ?? 1.3
export const yaheiLineFactor = (): number =>
  resolveDeclaredFace('Microsoft YaHei')?.lineFactor ?? 1.7157
export const batangLineFactor = (): number => resolveDeclaredFace('Batang')?.lineFactor ?? 1.3
export const malgunLineFactor = (): number =>
  resolveDeclaredFace('Malgun Gothic')?.lineFactor ?? 1.7291

export const SIMSUN_GAP_CHAR_RE = /[・〜]/

export function simsunGapLineFactor(fontFamily: string): number | null {
  const f = fontFamily.toLowerCase()

  if (/[가-힣ᄀ-ᇿ㄰-㆏]/.test(f.normalize('NFKC')) || KO_FONT_RE.test(f.normalize('NFKC'))) {
    return null
  }
  if (cjkDeclaredLineFactor(fontFamily) === simsunLineFactor()) return yaheiLineFactor()
  if (SIMSUN_NAME_RE.test(f)) return yaheiLineFactor()
  return null
}

export interface OpentypeFontLike {
  unitsPerEm: number
  ascender: number
  descender: number
  getAdvanceWidth(text: string, fontSize: number): number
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
    return { ascent, descent, lineHeight: ascent + descent }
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
      return font.getAdvanceWidth(text, style.fontSizePx)
    } catch {
      return this.fallback.measure(text, style)
    }
  }
}

const TWIPS_TO_PX = 96 / 1440

const GRID_SNAP_EPS = 0.004

export function snapLineToPitch(heightPx: number, pitchPx: number): number {
  return pitchPx > 0 ? Math.ceil(heightPx / pitchPx - GRID_SNAP_EPS) * pitchPx : heightPx
}

/**
 * Compute a single line's height (px) per Word's line-height rules.
 *
 * @param naturalLineH the font's natural line height (ascent+descent, px)
 * @param lineRule      'auto'|'atLeast'|'exact'
 * @param lineRawTwips  raw w:spacing w:line twips (auto = multiple of 240; atLeast/exact = absolute)
 * @param docGrid       the section docGrid (optional; when present, round to linePitch)
 */
export function computeLineHeight(
  naturalLineH: number,
  lineRule: 'auto' | 'atLeast' | 'exact' | undefined,
  lineRawTwips: number | undefined,
  docGrid: DocGrid | undefined,
): number {

  const pitchPx =
    docGrid && (docGrid.type === 'lines' || docGrid.type === 'linesAndChars') && docGrid.linePitch
      ? docGrid.linePitch * TWIPS_TO_PX
      : 0
  const snapped = snapLineToPitch(naturalLineH, pitchPx)

  if (lineRule === 'exact' && lineRawTwips !== undefined) {

    return lineRawTwips * TWIPS_TO_PX
  }
  if (lineRule === 'atLeast' && lineRawTwips !== undefined) {

    if (lineRawTwips === 0) return naturalLineH

    return Math.max(lineRawTwips * TWIPS_TO_PX, snapped)
  }
  if (lineRule === 'auto' && lineRawTwips !== undefined) {
    const mult = lineRawTwips / 240
    return pitchPx > 0 ? Math.max(mult * pitchPx, snapped) : naturalLineH * mult
  }

  return snapped
}

export const BUNDLED_FONTS = new Set([
  'Noto Sans CJK SC',
  'Noto Serif CJK SC',
  'Neuprose Sans KR',
  'Neuprose Serif KR',
  'Neuprose Gothic KR',
  'Neuprose Poppins',
  'Neuprose DM Sans',
  'Neuprose Tamil',
  'Neuprose Cordia',
  'Neuprose Sarabun',
  'Neuprose Bengali',
  'Neuprose Fullwidth TC',
  'Neuprose Songti SC',
  'Neuprose Songti TC',
  'Carlito GO',
  'Aptos GO',
  'Aptos Display GO',
  'Aptos Narrow GO',
  'Century Gothic GO',
  'Cambria Math GO',
  'Caladea',
  'Liberation Serif',
  'Liberation Sans',
  'Liberation Mono',
])
const BUNDLED_LC = new Set([...BUNDLED_FONTS].map((f) => f.toLowerCase()))
export function isBundledFont(name: string): boolean {
  return BUNDLED_LC.has(name.toLowerCase())
}

const fontAvailableCache = new Map<string, boolean>()
export function isFontAvailable(font: string): boolean {
  if (typeof document === 'undefined') return false
  const cached = fontAvailableCache.get(font)
  if (cached !== undefined) return cached
  let available = false
  try {
    const canvas = document.createElement('canvas')
    const ctx = canvas.getContext('2d')
    if (ctx) {
      const sample = '한글あア中文abcWXYmm123'
      const quoted = `"${font.replace(/"/g, '')}"`
      const widthWith = (family: string) => {
        ctx.font = `32px ${family}`
        return ctx.measureText(sample).width
      }
      available =
        widthWith(`${quoted}, monospace`) !== widthWith('monospace') ||
        widthWith(`${quoted}, serif`) !== widthWith('serif')
    }
  } catch {

  }
  fontAvailableCache.set(font, available)
  return available
}

const chainMetricsCache = new Map<string, { ascentPct: number; descentPct: number } | null>()

export function noteEmbeddedFontsChanged(families: readonly string[]): void {
  for (const f of families) fontAvailableCache.delete(f)
  chainMetricsCache.clear()
}
const GENERIC_FAMILIES = new Set([
  'serif',
  'sans-serif',
  'monospace',
  'cursive',
  'fantasy',
  'system-ui',
])

export function unloadedBundledPrimary(chain: string): string | null {
  const fonts = typeof document === 'undefined' ? undefined : document.fonts
  if (!fonts?.check) return null

  for (const raw of chain.split(',')) {
    const family = raw.trim().replace(/^["']|["']$/g, '')
    if (!family || GENERIC_FAMILIES.has(family.toLowerCase())) return null
    if (isWebFace(family)) {
      try {
        if (!fonts.check(`16px "${family}"`)) return family
      } catch {
        return null
      }
    } else if (isFontAvailable(family)) return null
  }
  return null
}

function isWebFace(family: string): boolean {
  return isBundledFont(family) || / GO$/.test(family) || /^Neuprose /.test(family)
}

function bundledPrimary(chain: string): string | null {
  for (const raw of chain.split(',')) {
    const family = raw.trim().replace(/^["']|["']$/g, '')
    if (!family || GENERIC_FAMILIES.has(family.toLowerCase())) return null
    if (isBundledFont(family)) return family
    if (isFontAvailable(family)) return null
  }
  return null
}

const FACE_VARIANTS = ['', 'bold ', 'italic ', 'bold italic ']

export async function loadBundledStandIns(
  families: Iterable<string>,
  timeoutMs = 3000,
): Promise<void> {
  const fonts = typeof document === 'undefined' ? undefined : document.fonts
  if (!fonts?.check || !fonts.load) return
  const loads: Promise<unknown>[] = []
  const seen = new Set<string>()
  for (const family of families) {
    const face = bundledPrimary(cssFontFamily(family))
    if (!face || seen.has(face)) continue
    seen.add(face)
    for (const variant of FACE_VARIANTS) {
      const spec = `${variant}16px "${face}"`
      try {
        if (!fonts.check(spec)) loads.push(fonts.load(spec).catch(() => undefined))
      } catch {

      }
    }
  }
  if (loads.length === 0) return
  await Promise.race([
    Promise.all(loads),
    new Promise<void>((resolve) => setTimeout(resolve, timeoutMs)),
  ])
}

const metricsPendingFaces = new Set<string>()

export function takeSettledMetricFaces(): boolean {
  let settled = false
  for (const family of metricsPendingFaces) {
    try {
      if (!document.fonts.check(`16px "${family}"`)) continue
    } catch {
      continue
    }
    metricsPendingFaces.delete(family)
    settled = true
  }
  if (settled) chainMetricsCache.clear()
  return settled
}

export function fontChainMetricsPct(
  chain: string,
): { ascentPct: number; descentPct: number } | null {
  const cached = chainMetricsCache.get(chain)
  if (cached !== undefined) return cached
  const pending = unloadedBundledPrimary(chain)
  if (pending) {
    metricsPendingFaces.add(pending)
    try {
      void document.fonts.load(`16px "${pending}"`).catch(() => {})
    } catch {

    }
  }
  let out: { ascentPct: number; descentPct: number } | null = null
  try {
    const ctx = document.createElement('canvas').getContext('2d')
    if (ctx) {
      ctx.font = `1000px ${chain}`
      const m = ctx.measureText('M')
      if (typeof m.fontBoundingBoxAscent === 'number' && m.fontBoundingBoxAscent > 0) {
        out = { ascentPct: m.fontBoundingBoxAscent / 10, descentPct: m.fontBoundingBoxDescent / 10 }
      }
    }
  } catch {
    out = null
  }
  if (!pending) chainMetricsCache.set(chain, out)
  return out
}

type FontTableHints = {
  altName?: string
  panose?: string
  family?: string
  charset?: string
  csb0?: string
}
let docFontTable = new Map<string, FontTableHints>()

export function setDocFontTable(
  entries: ReadonlyArray<{ name: string } & FontTableHints> | null | undefined,
): void {
  docFontTable = new Map()
  setResolverFontTable(entries)
  for (const e of entries ?? []) {
    docFontTable.set(e.name.normalize('NFKC').toLowerCase(), {
      ...(e.altName ? { altName: e.altName } : {}),
      ...(e.panose ? { panose: e.panose } : {}),
      ...(e.family ? { family: e.family } : {}),
      ...(e.charset ? { charset: e.charset } : {}),
      ...(e.csb0 ? { csb0: e.csb0 } : {}),
    })
  }
}

export function krCharsetRoute(font: string): 'malgun' | 'batang' | null {
  const head = font.split(',')[0].replace(/['"]/g, '').normalize('NFKC').trim()
  const hints = docFontTable.get(head.toLowerCase())
  if (hints?.charset !== '81' || !(isBundledFont(head) || !isFontAvailable(head))) return null

  const face = resolveDeclaredFace(head)
  if (face && !face.substituted && (face.source === 'dfonts' || face.source === 'installed'))
    return null
  return hints.family?.toLowerCase() === 'roman' ? 'batang' : 'malgun'
}

export function installedEaCharsetFace(font: string): boolean {
  const head = font.split(',')[0].replace(/['"]/g, '').normalize('NFKC').trim()
  if (docFontTable.get(head.toLowerCase())?.charset !== '81' || isBundledFont(head)) return false
  const face = resolveDeclaredFace(head)
  return !!face && !face.substituted && face.source === 'installed' && face.metrics.eastAsian
}

export function isEaLayoutFace(font: string): boolean {
  return isCjkFontName(font) || installedEaCharsetFace(font)
}

export function isKoreanLayoutFace(font: string): boolean {
  return isKoreanFontName(font) || installedEaCharsetFace(font)
}

export function krCharsetMalgunSubstituted(font: string): boolean {
  return krCharsetRoute(font) === 'malgun'
}

export function krBatangAltNamed(font: string): boolean {
  const head = font.split(',')[0].replace(/['"]/g, '').normalize('NFKC').trim()
  if (!/[\uac00-\ud7a3]/.test(head)) return false
  const alt = docFontTable.get(head.toLowerCase())?.altName?.normalize('NFKC').toLowerCase()
  return !!alt && /batang|\ubc14\ud0d5/.test(alt)
}

function panoseSerifHint(font: string): 'serif' | 'sans' | undefined {
  const panose = docFontTable.get(font.normalize('NFKC').toLowerCase())?.panose
  const hex = panose?.replace(/[^0-9a-f]/gi, '')
  if (!hex || hex.length < 4 || /^0+$/.test(hex)) return undefined
  const serifStyle = parseInt(hex.slice(2, 4), 16)
  if (serifStyle >= 0x0b && serifStyle <= 0x0f) return 'sans'
  if (serifStyle >= 0x02 && serifStyle <= 0x0a) return 'serif'
  return undefined
}

export function missingLatinSubstitute(font: string): 'calibri' | 'cambria' | null {
  const head = font.split(',')[0].replace(/['"]/g, '').normalize('NFKC').trim()
  if (CJK_NAMED_RE.test(head)) return null
  const hints = docFontTable.get(head.toLowerCase())
  if (!hints || hints.charset === '81') return null
  if (hints.altName && hints.altName.normalize('NFKC').toLowerCase() !== head.toLowerCase())
    return null
  if (!(isBundledFont(head) || !isFontAvailable(head))) return null
  return panoseSerifHint(head) === 'serif' ? 'cambria' : 'calibri'
}

function missingLatinAltName(font: string): string | null {
  const head = font.split(',')[0].replace(/['"]/g, '').normalize('NFKC').trim()
  if (CJK_NAMED_RE.test(head)) return null
  const hints = docFontTable.get(head.toLowerCase())
  const alt = hints?.altName?.trim()
  if (!alt || hints?.charset === '81' || alt.normalize('NFKC').toLowerCase() === head.toLowerCase())
    return null
  if (!(isBundledFont(head) || !isFontAvailable(head))) return null
  return alt
}

export function krNameLineFactor(font: string): number | null {
  const nfkc = font.normalize('NFKC')
  if (!/[가-힣ᄀ-ᇿ㄰-㆏]/.test(nfkc)) return null
  if (KO_FONT_RE.test(nfkc)) return null
  const route = krCharsetRoute(font)
  if (route) return route === 'malgun' ? malgunLineFactor() : batangLineFactor()
  return batangLineFactor()
}

export function wordMetricAliasFace(font: string): string | null {
  const f = font.toLowerCase().normalize('NFKC')
  if (f.includes('dengxian') || f.includes('\u7b49\u7ebf')) return 'DengXian GO'
  if (/p?mingliu|\u7d30\u660e\u9ad4/.test(f)) return 'PMingLiU GO'
  return null
}

type Generic = 'serif' | 'sans-serif' | 'monospace'

const STAND_IN_CHAINS: Record<string, [string[], Generic]> = {
  calibri: [['Carlito GO', 'Calibri Arabic GO', CJK_SANS], 'sans-serif'],
  'calibri light': [
    ['Calibri Light GO', 'Carlito GO', 'Calibri Arabic GO', CJK_SANS],
    'sans-serif',
  ],
  cambria: [['Caladea', BOX, CJK_SERIF], 'serif'],
  'times new roman': [['Liberation Serif', BOX, CJK_SERIF], 'serif'],

  'bookman old style': [['Bookman Old Style GO', BOX, CJK_SERIF], 'serif'],

  'barlow condensed': [['Barlow Condensed GO', CJK_SANS], 'sans-serif'],
  consolas: [['Consolas GO', CJK_SANS], 'monospace'],
  'segoe ui': [['Segoe UI GO', 'Noto Sans CJK GO', 'Neuprose PUA Blank'], 'sans-serif'],
  david: [['David GO', BOX, CJK_SERIF], 'serif'],
  'ms gothic': [['MS Gothic GO', ...JA_SANS], 'sans-serif'],
  'ms \u30b4\u30b7\u30c3\u30af': [['MS Gothic GO', ...JA_SANS], 'sans-serif'],
  'ms pgothic': [['MS PGothic GO', 'MS PGothic JA GO', ...JA_SANS], 'sans-serif'],
  'ms p\u30b4\u30b7\u30c3\u30af': [['MS PGothic GO', 'MS PGothic JA GO', ...JA_SANS], 'sans-serif'],
  'ms ui gothic': [['MS UI Gothic GO', 'MS UI Gothic JA GO', ...JA_SANS], 'sans-serif'],
  'ms mincho': [['MS Mincho GO', ...JA_SERIF], 'serif'],
  'ms \u660e\u671d': [['MS Mincho GO', ...JA_SERIF], 'serif'],
  'ms pmincho': [JA_SERIF, 'serif'],
  'ms p\u660e\u671d': [JA_SERIF, 'serif'],
  meiryo: [['Meiryo GO', ...JA_SANS], 'sans-serif'],
  '\u30e1\u30a4\u30ea\u30aa': [['Meiryo GO', ...JA_SANS], 'sans-serif'],
  'meiryo ui': [['Meiryo UI GO', ...JA_SANS], 'sans-serif'],
  'yu gothic': [['Yu Gothic GO', 'Yu Gothic Sans GO', ...JA_SANS], 'sans-serif'],
  '\u6e38\u30b4\u30b7\u30c3\u30af': [
    ['Yu Gothic GO', 'Yu Gothic Sans GO', ...JA_SANS],
    'sans-serif',
  ],
  'yu gothic light': [['Yu Gothic Light GO', 'Yu Gothic Sans GO', ...JA_SANS], 'sans-serif'],
  '\u6e38\u30b4\u30b7\u30c3\u30af light': [
    ['Yu Gothic Light GO', 'Yu Gothic Sans GO', ...JA_SANS],
    'sans-serif',
  ],
  'yu mincho': [['Yu Mincho GO', 'Yu Mincho Serif GO', ...JA_SERIF], 'serif'],
  '\u6e38\u660e\u671d': [['Yu Mincho GO', 'Yu Mincho Serif GO', ...JA_SERIF], 'serif'],
  'malgun gothic': [KO_SANS, 'sans-serif'],
  '\ub9d1\uc740 \uace0\ub515': [KO_SANS, 'sans-serif'],
  batang: [KO_SERIF, 'serif'],
  gulim: [KO_SANS, 'sans-serif'],
  '\uad74\ub9bc': [KO_SANS, 'sans-serif'],
  dotum: [KO_SANS, 'sans-serif'],
  '\ub3cb\uc6c0': [KO_SANS, 'sans-serif'],

  nanumgothic: [['Neuprose Gothic KR', ...KO_SANS], 'sans-serif'],
  'nanum gothic': [['Neuprose Gothic KR', ...KO_SANS], 'sans-serif'],
  '\ub098\ub214\uace0\ub515': [['Neuprose Gothic KR', ...KO_SANS], 'sans-serif'],
  'nanumgothic extrabold': [['Neuprose Gothic KR', ...KO_SANS], 'sans-serif'],
  '\ub098\ub214\uace0\ub515 extrabold': [['Neuprose Gothic KR', ...KO_SANS], 'sans-serif'],
  nanummyeongjo: [KO_SERIF, 'serif'],
  'nanum myeongjo': [KO_SERIF, 'serif'],
  '\ub098\ub214\uba85\uc870': [KO_SERIF, 'serif'],
  nanummyeongjoextrabold: [KO_SERIF, 'serif'],
  '\ub098\ub214\uba85\uc870 extrabold': [KO_SERIF, 'serif'],
  simsun: [
    ['Neuprose SimSun Latin', 'Neuprose Songti SC', 'STSong', 'SimSun', CJK_SERIF],
    'serif',
  ],
  '\u5b8b\u4f53': [
    ['Neuprose SimSun Latin', 'Neuprose Songti SC', 'STSong', 'SimSun', CJK_SERIF],
    'serif',
  ],
  simhei: [['Heiti SC', 'STHeiti', 'SimHei', 'PingFang SC', CJK_SANS], 'sans-serif'],
  '\u9ed1\u4f53': [['Heiti SC', 'STHeiti', 'SimHei', 'PingFang SC', CJK_SANS], 'sans-serif'],
  'microsoft yahei': [['Microsoft YaHei', 'PingFang SC', CJK_SANS], 'sans-serif'],
  '\u5fae\u8f6f\u96c5\u9ed1': [['Microsoft YaHei', 'PingFang SC', CJK_SANS], 'sans-serif'],
  dengxian: [['DengXian GO', 'DengXian', 'PingFang SC', 'Microsoft YaHei', CJK_SANS], 'sans-serif'],
  '\u7b49\u7ebf': [
    ['DengXian GO', 'DengXian', 'PingFang SC', 'Microsoft YaHei', CJK_SANS],
    'sans-serif',
  ],
  kaiti: [['STKaiti', 'Kaiti SC', 'KaiTi', CJK_SERIF], 'serif'],
  '\u6977\u4f53': [['STKaiti', 'Kaiti SC', 'KaiTi', CJK_SERIF], 'serif'],
  fangsong: [['STFangsong', 'FangSong', CJK_SERIF], 'serif'],
  '\u4eff\u5b8b': [['STFangsong', 'FangSong', CJK_SERIF], 'serif'],
}

export function standInFontFamily(font: string): string | null {
  const face = resolveDeclaredFace(font)
  if (!face || face.substituted) return null
  const hit = STAND_IN_CHAINS[face.family.normalize('NFKC').toLowerCase()]
  if (!hit) return null
  const [families, generic] = hit
  const head = font.split(',')[0].replace(/['"]/g, '').trim()
  return `${[...new Set([head, ...families])].map((x) => `'${x}'`).join(',')},${generic}`
}

function arabicAltNameFace(font: string): string | null {
  const head = font.split(',')[0].replace(/['"]/g, '').normalize('NFKC').trim()
  if (!ARABIC_NAME_RE.test(head) || isBundledFont(head) || isFontAvailable(head)) return null
  const alt = docFontTable.get(head.toLowerCase())?.altName?.normalize('NFKC').trim()
  return alt && alt.toLowerCase() !== head.toLowerCase() && !ARABIC_NAME_RE.test(alt) ? alt : null
}

const ARABIC_CLOUD_RE = /dubai|simplified arabic|traditional arabic|sakkal majalla|aldhabi|andalus/i

function arabicCodePageFace(font: string): string | null {
  const head = font.split(',')[0].replace(/['"]/g, '').normalize('NFKC').trim()
  if (!ARABIC_NAME_RE.test(head) || isBundledFont(head) || isFontAvailable(head)) return null

  if (ARABIC_CLOUD_RE.test(head)) return null
  const hints = docFontTable.get(head.toLowerCase())
  return hints && arabicCodePage(hints) && hints.charset !== 'B2' ? 'Arial' : null
}

const HAN_REGIONAL_NAME_RE =
  /^(?:noto|source han) (?:sans|serif)(?: cjk)? ?(?:sc|cn|tc|tw|hk|jp|kr|k)\b/i

function latinSlotHead(sub: string): string[] {
  const k = sub.normalize('NFKC').toLowerCase()
  if (k === 'calibri') return ['Carlito GO']
  if (k === 'cambria') return ['KR Theme Latin GO']
  if (k === 'simsun' || k === '\u5b8b\u4f53') return ['Neuprose SimSun Latin']
  return latinChainHead(sub)
}

const NAME_KEYED_SUBSTITUTE_RE = /\u6a19\u6977|dfkai|math|aptos/i

function latinSlotTarget(font: string): string | null {
  const face = resolveDeclaredFace(font)
  if (!face?.substituted || !face.exception) return null
  const head = font.split(',')[0].replace(/['"]/g, '').trim()
  const nfkc = head.normalize('NFKC')
  if (ARABIC_NAME_RE.test(nfkc) || NAME_KEYED_SUBSTITUTE_RE.test(nfkc)) return null
  if (!CJK_NAMED_RE.test(nfkc) && !HAN_REGIONAL_NAME_RE.test(nfkc)) return null
  if (!/^(simsun|batang|\u5b8b\u4f53|\ubc14\ud0d5)$/i.test(face.family.normalize('NFKC')))
    return null
  return latinSlotSubstitute(head, docFontTable.get(nfkc.toLowerCase()))
}

function substituteFontFamily(font: string): string | null {
  const face = resolveDeclaredFace(font)
  if (!face?.substituted) return null
  const head = font.split(',')[0].replace(/['"]/g, '').trim()
  const nfkc = head.normalize('NFKC')
  if (ARABIC_NAME_RE.test(nfkc) || NAME_KEYED_SUBSTITUTE_RE.test(nfkc)) return null
  const slot = latinSlotTarget(font)
  const latin = slot ? latinSlotHead(slot) : []

  const headLeads =
    !isBundledFont(head) &&
    !krBatangAltNamed(head) &&
    !(CJK_NAMED_RE.test(nfkc) && isFontAvailable(head))
  const lead = cssChain(...(headLeads ? [head] : []), ...latin)
  const target = cssFontFamily(face.family)

  const hangulTail =
    /^(simsun|\u5b8b\u4f53)$/i.test(face.family.normalize('NFKC')) && !/[\uac00-\ud7a3]/.test(nfkc)
      ? `,'Neuprose Batang','Neuprose Serif KR'`
      : ''
  const generic = target.lastIndexOf(',')
  const chain = `${target.slice(0, generic)}${hangulTail}${target.slice(generic)}`
  return lead ? `${lead},${chain}` : chain
}

/** The system-font alias lookup the renderer populates from the installed
    faces' name tables: a declared family name maps to the face's other
    spellings, the canonical (en-US) one first. Null until the main process
    answers; cssFontFamily falls through to the default chain until then
    (neuprose#2449). */
let fontAliasLookup: ((name: string) => readonly string[] | null) | null = null

export function setFontAliasLookup(fn: (name: string) => readonly string[] | null): void {
  fontAliasLookup = fn
}

function declaredFamily(font: string): string {
  return font.split(',')[0].replace(/['"]/g, '').trim()
}

export function cssFontFamily(font: string): string {

  const declared = declaredFamily(font)
  if (!isFontAvailable(declared)) {
    const candidate = fontAliasLookup?.(declared)?.find((name) => isFontAvailable(name))
    if (candidate) font = candidate
  }

  if (THAI_FONT_RE.test(font.normalize('NFKC').toLowerCase())) {
    const face = /^th sarabunpsk$/i.test(font.normalize('NFKC'))
      ? 'Neuprose Sarabun'
      : 'Neuprose Cordia'
    return `${cssChain(font, face, 'Thonburi')},sans-serif`
  }
  const byFace = standInFontFamily(font) ?? substituteFontFamily(font)
  if (byFace) return byFace
  const named = namedFaceChain({
    font,
    available: isFontAvailable(font),
    bundled: isBundledFont(font),
    aliasFace: wordMetricAliasFace,
    arabicAlt: (nfkc) => arabicAltNameFace(nfkc) ?? arabicCodePageFace(nfkc),
    recurse: cssFontFamily,
  })
  if (named) return named.css
  const nfkc = font.normalize('NFKC')
  const chain = cssChain

  const hint = isBundledFont(font) || !isFontAvailable(font) ? panoseSerifHint(font) : undefined
  const serifLike = hint ? hint === 'serif' : /宋|明|serif|song|ming/i.test(font)

  const latinNamed = !CJK_NAMED_RE.test(nfkc)
  const tail = serifLike
    ? latinNamed
      ? 'Noto Serif CJK GO'
      : CJK_SERIF
    : latinNamed
      ? 'Noto Sans CJK GO'
      : CJK_SANS

  const pua = latinNamed ? ['Neuprose PUA Blank'] : []
  return `${chain(font, tail, ...pua)},${serifLike ? 'serif' : 'sans-serif'}`
}

function latinChainHead(ascii: string): string[] {
  const fams = cssFontFamily(ascii).split(',')
  const generic = fams[fams.length - 1]
  const latin = fams.filter(
    (fam) =>
      !/noto (sans|serif) cjk/i.test(fam) &&
      !/ JA GO'$/.test(fam) &&
      !/^(serif|sans-serif|monospace)$/.test(fam),
  )

  if (generic !== 'monospace') {
    latin.push(generic === 'serif' ? "'Latin Serif GO'" : "'Latin Sans GO'")
  }
  return latin
}

export function docLatinChainCss(ascii: string): string {
  return latinChainHead(ascii).join(',')
}

function latinBackstopFor(font: string): string {
  return cssFontFamily(font).endsWith('sans-serif') ? "'Latin Sans GO'" : "'Latin Serif GO'"
}

/**
 * Fallback chain for a dual-slot run (w:ascii ≠ w:eastAsia): Latin families first,
 * then the full East Asian chain. The Latin part drops its own CJK/generic fallbacks
 * so CJK glyphs fall through to the eastAsia font instead of a lookalike.
 */
export function cssDualFontFamily(ascii: string, eastAsia: string): string {
  if (ascii === eastAsia) return cssFontFamily(ascii)

  if (KO_FONT_RE.test(ascii.normalize('NFKC'))) {
    return `'${ascii.replace(/'/g, '')}',${latinBackstopFor(ascii)},${cssFontFamily(eastAsia)}`
  }
  return `${latinChainHead(ascii).join(',')},${cssFontFamily(eastAsia)}`
}

export function cssEaOnlyFontFamily(ea: string): string {
  const eaChain = cssFontFamily(ea)
  const backstop = eaChain.endsWith('sans-serif') ? "'Latin Sans GO'" : "'Latin Serif GO'"
  return `var(--doc-latin-chain,${backstop}),${eaChain}`
}

export function cutAdjustedAlias(cssFamily: string): boolean {
  return cssFamily.includes("'Merriweather GO'")
}

export function cssRunFontFamily(
  ascii: string | null | undefined,
  ea: string | null | undefined,
): string {
  if (ascii && ea) return cssDualFontFamily(ascii, ea)
  if (ea) return cssEaOnlyFontFamily(ea)
  return cssFontFamily(ascii!)
}

export function textHasComplexScript(text: string): boolean {
  return /[\u0590-\u05FF\u0600-\u077F\u0780-\u07FF\u08A0-\u08FF\u0900-\u0DFF\u0E00-\u0E7F\uFB1D-\uFDFF\uFE70-\uFEFF]/.test(
    text,
  )
}

export function charScaleEm(text: string, scalePct: number): number {
  let sum = 0
  let n = 0
  for (const ch of text) {
    sum += isDoubleByteChar(ch.codePointAt(0)!) ? 1 : 0.52
    n++
  }
  const avg = n > 0 ? sum / n : 0.52
  return Math.round((scalePct / 100 - 1) * avg * 1000) / 1000
}

export function wordKerns(
  kernHalfPoints: number | undefined,
  sizeHalfPoints: number | undefined,
): boolean | undefined {
  if (kernHalfPoints === undefined) return undefined
  return kernHalfPoints > 0 && (sizeHalfPoints === undefined || sizeHalfPoints >= kernHalfPoints)
}

export function fontKerningCss(run: {
  kernHalfPoints?: number
  sizeHalfPoints?: number
}): 'normal' | 'none' | null {
  const on = wordKerns(run.kernHalfPoints, run.sizeHalfPoints)
  return on === undefined ? null : on ? 'normal' : 'none'
}

export function runLetterSpacingCss(run: {
  text: string
  charSpacingTwips?: number
  charScalePct?: number
}): string | null {
  const spacingPt = run.charSpacingTwips ? run.charSpacingTwips / 20 : 0
  const scaleEm = run.charScalePct ? charScaleEm(run.text, run.charScalePct) : 0
  if (spacingPt && scaleEm) return `calc(${spacingPt}pt + ${scaleEm}em)`
  if (spacingPt) return `${spacingPt}pt`
  if (scaleEm) return `${scaleEm}em`
  return run.charSpacingTwips === 0 ? '0' : null
}

export function cssCsFontFamily(cs: string, ascii?: string, eastAsia?: string): string {

  const base =
    ascii && eastAsia && ascii !== eastAsia
      ? cssDualFontFamily(ascii, eastAsia)
      : ascii
        ? cssFontFamily(ascii)
        : eastAsia
          ? `${latinBackstopFor(eastAsia)},${cssFontFamily(eastAsia)}`
          : ''
  if (!base) return cssFontFamily(cs)
  const head = cssFontFamily(cs)
    .split(',')
    .filter((f) => !/^(serif|sans-serif|monospace)$/.test(f))
  const baseFams = base.split(',')
  const generic = /^(serif|sans-serif|monospace)$/

  const notoIdx = head.findIndex((f) =>
    /noto (naskh|sans) arabic|sakkal majalla go\b|dubai go\b|arial arabic go\b/i.test(f),
  )
  const latinSub = /times new roman|liberation serif/i
  const pre = head.slice(0, notoIdx + 1)
  const preKept = pre.filter((f) => !latinSub.test(f))
  if (notoIdx >= 0 && pre.some((f) => latinSub.test(f))) preKept.splice(-1, 0, "'Times Punct GO'")
  const merged =
    notoIdx >= 0
      ? [
          ...preKept,
          ...baseFams.filter((f) => !generic.test(f)),
          ...pre.filter((f) => latinSub.test(f)),
          ...head.slice(notoIdx + 1),
          ...baseFams.filter((f) => generic.test(f)),
        ]
      : [...head, ...baseFams]
  return [...new Set(merged)].join(',')
}

export function facesDiffer(ascii: unknown, ea: unknown): boolean {
  if (!ea) return false
  if (!ascii) return true
  return String(ascii).trim().toLowerCase() !== String(ea).trim().toLowerCase()
}

export function textHasCjk(text: string): boolean {
  for (const ch of text) {
    if (isCjk(ch.codePointAt(0) ?? 0)) return true
  }
  return false
}

export function textHasHangul(text: string): boolean {
  for (const ch of text) {
    if (isHangul(ch.codePointAt(0) ?? 0)) return true
  }
  return false
}

export function textHasLatinInk(text: string): boolean {
  for (const ch of text) {
    if (!/\s/.test(ch) && !isCjk(ch.codePointAt(0) ?? 0)) return true
  }
  return false
}

export function cjkScriptRanges(text: string): Array<{ from: number; to: number }> {
  const ranges: Array<{ from: number; to: number }> = []
  let start = -1
  let end = -1
  let i = 0
  for (const ch of text) {
    if (isCjk(ch.codePointAt(0) ?? 0)) {
      if (start < 0) start = i
      end = i + ch.length
    } else if (start >= 0) {

      ranges.push({ from: start, to: end })
      start = -1
    }
    i += ch.length
  }
  if (start >= 0) ranges.push({ from: start, to: end })
  return ranges
}

export function paraLineFactorCss(text: string): string {
  if (textHasHangul(text)) return `var(--doc-line-factor-kr,${batangLineFactor()})`
  if (textHasCjk(text)) return 'var(--doc-line-factor-cjk,1.7)'
  return 'var(--doc-line-factor-latin,1.2)'
}

export function asciiOnlyCjkFace(attrs: {
  font?: string | null
  fontAscii?: string | null
  eastAsiaFont?: string | null
}): string | null {
  const ascii = attrs.fontAscii
  if (!ascii || attrs.eastAsiaFont || attrs.font !== ascii || !isCjkFontName(ascii)) return null
  return ascii
}

export function nonCjkInkRanges(text: string): Array<{ from: number; to: number }> {
  const ranges: Array<{ from: number; to: number }> = []
  let prev = 0
  const push = (from: number, to: number) => {
    if (to > from && /\S/.test(text.slice(from, to))) ranges.push({ from, to })
  }
  for (const r of cjkScriptRanges(text)) {
    push(prev, r.from)
    prev = r.to
  }
  push(prev, text.length)
  return ranges
}

export function runLatinFactorFaces(
  text: string,
  fontAscii: string | null | undefined,
  csFont: string | null | undefined,
  cs?: boolean | null,
): Array<string | null | undefined> {
  if (!csFont) return [fontAscii]

  if (cs) return [csFont]
  if (!textHasComplexScript(text)) return [fontAscii]
  return /[A-Za-z]/.test(text) ? [csFont, fontAscii] : [csFont]
}

export function krLineFactor(fontFamily: string | undefined): number {
  if (!fontFamily) return batangLineFactor()
  const krName = krNameLineFactor(fontFamily)
  if (krName !== null) return krName
  if (isKoreanLayoutFace(fontFamily)) return lineHeightFactor(fontFamily)
  if (krCharsetMalgunSubstituted(fontFamily)) return malgunLineFactor()

  if (!isJapaneseFontName(fontFamily)) return batangLineFactor()
  return /yu (gothic|mincho)|yugoth|\u6e38/i.test(fontFamily.normalize('NFKC'))
    ? batangLineFactor()
    : malgunLineFactor()
}

export const isKoreanFontName = isKoreanFaceName
export const isJapaneseFontName = isJapaneseFaceName

export function emptyEaSlotHangulFactor(
  family: string | null | undefined,
  text: string,
): number | null {
  if (!family || !isCjkFontName(family) || isKoreanFontName(family)) return null
  return textHasHangul(text) ? krLineFactor(family) : null
}

const GRID_PITCH = 'var(--doc-grid-pitch,0.0001px)'

export function cssGridLineExpr(): string {
  return `round(up, calc(var(--doc-line-factor,1.2) * 1em - ${GRID_PITCH} * ${GRID_SNAP_EPS}), ${GRID_PITCH})`
}

export function cssGridObjectPadExpr(): string {
  return `calc((round(up, var(--doc-obj-h) - ${GRID_PITCH} * ${GRID_SNAP_EPS}, ${GRID_PITCH}) - var(--doc-obj-h)) / 2)`
}

export function cssGridLineMaxExpr(): string {
  return `max(calc(${GRID_PITCH} * var(--doc-line-mult,1)), ${cssGridLineExpr()})`
}

export function cssSimsunGapLineExpr(multiple: number | 'inherited'): string {
  const single = `round(up, calc(${yaheiLineFactor()} * 1em - ${GRID_PITCH} * ${GRID_SNAP_EPS}), ${GRID_PITCH})`
  if (multiple === 1) return single

  const m = multiple === 'inherited' ? 'var(--doc-line-mult,1)' : String(multiple)
  return `max(calc(${GRID_PITCH} * ${m}), calc(${single} * var(--doc-grid-single-mult,${m})))`
}

export function cssGridLineBase(): string {
  return 'var(--doc-line-grid,var(--doc-line-factor,1.2))'
}

export function strutFontCss(halfPoints: number, mixed = false): string[] {
  const pt = `${halfPoints / 2}pt`

  const strut = mixed ? `min(${pt},var(--doc-base-fs,${pt}))` : pt
  return [`--doc-strut:${strut}`, 'font-size:var(--doc-strut)']
}

export function cssGridSpacingPt(pt: number): string {
  return `${pt.toFixed(1)}pt`
}

export const WORD_AUTO_SPACING_PT = 14

let additiveSpacing = false
export function setAdditiveParagraphSpacing(on: boolean): void {
  additiveSpacing = on
}
export function additiveParagraphSpacing(): boolean {
  return additiveSpacing
}
export function spaceBeforeProp(additive = additiveSpacing): 'padding-top' | 'margin-top' {
  return additive ? 'padding-top' : 'margin-top'
}
export function autoSpacingPt(additive = additiveSpacing): number {
  return additive ? 0 : WORD_AUTO_SPACING_PT
}

export const SPACE_ONLY_RE = /^[ \u00a0\u3000]+$/

export function cssExactLineCap(
  lineRule: 'auto' | 'atLeast' | 'exact' | undefined,
  lineRawTwips: number | undefined,
): string | null {
  return lineRule === 'exact' && lineRawTwips ? `${(lineRawTwips / 20).toFixed(1)}pt` : null
}

export function cssLineHeight(
  lineRule: 'auto' | 'atLeast' | 'exact' | undefined,
  lineRawTwips: number | undefined,
  lineSpacing: number | undefined,
): string | null {
  const FACTOR = 'var(--doc-line-factor,1.2)'
  if (lineRule === 'exact' && lineRawTwips) return `${(lineRawTwips / 20).toFixed(1)}pt`
  if (lineRule === 'atLeast' && lineRawTwips != null) {

    if (lineRawTwips === 0) return `calc(${FACTOR} * 1em)`
    return `max(${(lineRawTwips / 20).toFixed(1)}pt, var(--doc-line-grid, calc(${FACTOR} * 1em)))`
  }
  const m = lineSpacing ?? (lineRule === 'auto' && lineRawTwips ? lineRawTwips / 240 : undefined)

  if (m) return m === 1 ? cssGridLineBase() : `var(--doc-line-max, calc(${FACTOR} * ${m}))`
  return null
}

export function cssLeadTop(
  lineRule: 'auto' | 'atLeast' | 'exact' | undefined,
  lineRawTwips: number | undefined,
  lineSpacing: number | undefined,
): string | null {

  if (lineRule === 'exact' && lineRawTwips) return 'var(--doc-lead-exact, 0px)'
  if (lineRule === 'atLeast' && lineRawTwips != null) {
    if (lineRawTwips === 0) return 'var(--doc-lead-gap, 0px)'
    return `calc(max(0px, (${(lineRawTwips / 20).toFixed(1)}pt - var(--doc-line-grid, calc(var(--doc-line-factor,1.2) * 1em))) / 2) + var(--doc-lead-gap, 0px))`
  }
  return cssAutoLineMult(lineRule, lineRawTwips, lineSpacing) ? 'initial' : null
}

const LINE_BOX_FACE_RE =
  /aptos|calibri|carlito|cambria|caladea|times|liberation serif|\barial\b(?! unicode)|liberation sans|georgia|verdana|reference sans|tahoma|courier|trebuchet/

interface FaceBox {
  ascent: number
  descent: number
}

const standInBoxes = standInBoxesJson as {
  bundled: Record<string, FaceBox>
  installed: Record<string, FaceBox>
}

function chromiumBox(chain: string): FaceBox | null {
  for (const member of chain.split(',')) {
    const key = member.replace(/['"]/g, '').normalize('NFKC').toLowerCase().trim()
    if (!key || key.startsWith('var(')) return null
    const hit = standInBoxes.bundled[key] ?? standInBoxes.installed[key]
    if (hit) return hit
  }
  return null
}

export function fontBoxCss(chain: string): string[] {

  const head = /^\s*(?:'([^']*)'|"([^"]*)"|([^,]*))/.exec(chain)
  const face = (head?.[1] ?? head?.[2] ?? head?.[3] ?? '').trim().toLowerCase()
  if (!face || face.startsWith('var(')) return []
  const box = LINE_BOX_FACE_RE.test(face) ? chromiumBox(chain) : null

  if (!box) return ['--doc-font-box:initial', '--doc-font-skew:initial']
  const { ascent, descent } = box
  return [
    `--doc-font-box:${(ascent + descent).toFixed(4)}`,
    `--doc-font-skew:${(ascent - descent).toFixed(4)}`,
  ]
}

export function cssAutoLineMult(
  lineRule: 'auto' | 'atLeast' | 'exact' | undefined,
  lineRawTwips: number | undefined,
  lineSpacing: number | undefined,
): number | undefined {
  if (lineRule === 'exact' || lineRule === 'atLeast') return undefined
  return lineSpacing ?? (lineRule === 'auto' && lineRawTwips ? lineRawTwips / 240 : undefined)
}

export function autoLineMultOf(el: HTMLElement): number {
  if (el.classList.contains('doc-lh-fixed')) return 1
  const inlineMult = el.style.getPropertyValue('--doc-line-mult')
  if (inlineMult) return parseFloat(inlineMult) || 1
  const cs = getComputedStyle(el)
  const fixed =
    el.style.getPropertyValue('--doc-line-fixed') || cs.getPropertyValue('--doc-line-fixed')
  if (fixed.trim() === '1') return 1
  return parseFloat(cs.getPropertyValue('--doc-line-mult')) || 1
}

export function snapSpacingToGrid(spacingTwips: number, _docGrid: DocGrid | undefined): number {
  return spacingTwips * TWIPS_TO_PX
}

export const isCjk = isEastAsianChar
const isHangul = isHangulChar

const isCjkAutospaceSide = isCjkLetterChar

function isLatinAlnum(cp: number): boolean {
  if ((cp >= 0x30 && cp <= 0x39) || (cp >= 0x41 && cp <= 0x5a) || (cp >= 0x61 && cp <= 0x7a)) {
    return true
  }

  return cp >= 0xc0 && cp <= 0x24f && cp !== 0xd7 && cp !== 0xf7
}

export type AutospaceMode = true | 'latin' | 'digits'

function isDigit(cp: number): boolean {
  return cp >= 0x30 && cp <= 0x39
}

export function needsAutospacePad(
  prevCp: number,
  nextCp: number,
  mode: AutospaceMode = true,
): boolean {
  const latin =
    isCjkAutospaceSide(prevCp) && isLatinAlnum(nextCp)
      ? nextCp
      : isLatinAlnum(prevCp) && isCjkAutospaceSide(nextCp)
        ? prevCp
        : -1
  if (latin < 0) return false
  return mode === true || (mode === 'digits') === isDigit(latin)
}

function lastCodePoint(text: string): number {
  const tail = text.charCodeAt(text.length - 1)
  if (tail >= 0xdc00 && tail <= 0xdfff && text.length > 1) {
    return text.codePointAt(text.length - 2)!
  }
  return tail
}

export function autospacePadBetween(
  prev: string,
  next: string,
  mode: AutospaceMode = true,
): boolean {
  if (!prev || !next) return false
  return needsAutospacePad(lastCodePoint(prev), next.codePointAt(0)!, mode)
}

export function autospaceMode(autoSpace: unknown): AutospaceMode | null {
  if (autoSpace === false) return null
  return autoSpace === 'latin' || autoSpace === 'digits' ? autoSpace : true
}

export function autospacePadClass(mode: AutospaceMode): string {
  return mode === true ? 'doc-autospace-pad' : 'doc-autospace-pad doc-autospace-pad-full'
}

export function codePointLengthAt(text: string, offset: number): number {
  return text.codePointAt(offset)! > 0xffff ? 2 : 1
}

export function autospaceBoundaries(text: string, mode: AutospaceMode = true): number[] {
  const out: number[] = []
  let prev = -1
  for (let i = 0; i < text.length;) {
    const cp = text.codePointAt(i)!
    if (prev >= 0 && needsAutospacePad(prev, cp, mode)) out.push(i)
    prev = cp
    i += cp > 0xffff ? 2 : 1
  }
  return out
}

export function autospaceSeams(
  text: string,
  mode: AutospaceMode = true,
): Array<{ at: number; latinFirst: boolean }> {
  const out: Array<{ at: number; latinFirst: boolean }> = []
  let prev = -1
  for (let i = 0; i < text.length;) {
    const cp = text.codePointAt(i)!
    if (prev >= 0 && needsAutospacePad(prev, cp, mode))
      out.push({ at: i, latinFirst: isLatinAlnum(prev) })
    prev = cp
    i += cp > 0xffff ? 2 : 1
  }
  return out
}

export function autospaceLatinFirst(prev: string): boolean {
  return prev !== '' && isLatinAlnum(lastCodePoint(prev))
}

function latinAvgCharWidth(font: string): number | null {
  const face = latinFace(font)
  return face && !face.metrics.eastAsian ? face.metrics.xAvg : null
}

const cambriaAvgCharWidth = () => latinAvgCharWidth('Cambria') ?? 0.5

const latinGapCache = new Map<string, number>()

export function latinAutospaceGapEm(font: string | null | undefined): number {
  if (!font) return 0.25
  const cached = latinGapCache.get(font)
  if (cached !== undefined) return cached

  const avg = isCjkNamedFont(font) && !legacyFaceAlias(font) ? null : latinAvgCharWidth(font)
  let gap: number
  if (avg !== null) gap = avg / 2
  else if (isCjkNamedFont(font)) {
    const latin = latinSlotFace(font)
    gap = latin ? (latinAvgCharWidth(latin) ?? 0.5) / 2 : 0.25
  } else if (!isBundledFont(font) && !isFontAvailable(font)) gap = cambriaAvgCharWidth() / 2
  else gap = 0.25
  latinGapCache.set(font, gap)
  return gap
}

function latinSlotFace(font: string): string | null {
  if (!isCjkNamedFont(font)) return null
  const target = latinSlotTarget(font)
  if (target) {
    const face = latinFace(target)
    return face && !face.metrics.eastAsian ? target : null
  }
  const face = resolveDeclaredFace(font)
  return face?.substituted && !face.metrics.eastAsian ? face.family : null
}

export function latinLineFactor(font: string): number {
  const latin = latinSlotFace(font)
  return latin ? lineHeightFactor(latin) : lineHeightFactor(font)
}

export function autospacePadScale(gapEm: number, mode: AutospaceMode): number {
  const pad = gapEm - (mode === true ? 0.125 : 0)
  return Math.round((pad / 0.125) * 1000) / 1000
}

const KR_NOBREAK_MIDDLE = new Set([0xb7, 0x30fb, 0x2027, 0x2022])
const KR_NOBREAK_OPEN = new Set(
  [...'([{\u300c\u300e\u3008\u300a\u3010\u3014\uff08\u201c\u2018'].map((c) => c.codePointAt(0)!),
)
const KR_NOBREAK_CLOSE = new Set(
  [...')]}\u300d\u300f\u3009\u300b\u3011\u3015\uff09\u201d\u2019'].map((c) => c.codePointAt(0)!),
)

export function krNoBreakOffsets(text: string, prev = ''): number[] {
  const out: number[] = []
  let prevCp = prev ? lastCodePoint(prev) : -1
  for (let i = 0; i < text.length;) {
    const cp = text.codePointAt(i)!
    if (
      prevCp >= 0 &&
      ((isHangul(prevCp) && (KR_NOBREAK_MIDDLE.has(cp) || KR_NOBREAK_OPEN.has(cp))) ||
        (isHangul(cp) && (KR_NOBREAK_MIDDLE.has(prevCp) || KR_NOBREAK_CLOSE.has(prevCp))))
    ) {
      out.push(i)
    }
    prevCp = cp
    i += cp > 0xffff ? 2 : 1
  }
  return out
}

let balancedSpaceWidening = false
export function balancedSpaceWideningFor(
  settings: { balanceDbcsSpacing?: boolean; useFELayout?: boolean },
  docEaFace?: string | null,
): boolean {
  if (settings.balanceDbcsSpacing !== true) return false
  return settings.useFELayout === true || (!!docEaFace && isCjkFontName(docEaFace))
}

export function setBalancedSpaceWidening(on: boolean): void {
  balancedSpaceWidening = on
}
export function balancedSpaceWideningOn(): boolean {
  return balancedSpaceWidening
}

export function hasBalancedSpaceContext(text: string): boolean {
  return text.includes('  ') || textHasEastAsian(text)
}

let latinViaEaSlot = false

let docEaSlotFace: string | null = null
export function latinViaEastAsiaSlotFor(parsed: { docDefaults?: { lang?: string } }): boolean {
  return isEastAsianLangTag(parsed.docDefaults?.lang)
}
export function setLatinViaEastAsiaSlot(on: boolean, docEaFace?: string | null): void {
  latinViaEaSlot = on
  docEaSlotFace = docEaFace ?? null
}
export function latinViaEastAsiaSlotOn(): boolean {
  return latinViaEaSlot
}

export function wordSlotFaces<T extends string | null | undefined>(
  ascii: T,
  eastAsia: T,
  on: boolean = latinViaEaSlot,
): { ascii: T | string; eastAsia: T | string } {
  if (!on) return { ascii, eastAsia }
  const face = eastAsia || docEaSlotFace || ascii
  if (!face) return { ascii, eastAsia }
  const laid = eastAsianCoverage(face) ? face : 'SimSun'
  return { ascii: laid, eastAsia: laid }
}

function eastAsianCoverage(face: string): boolean {
  if (isEastAsianFaceName(face)) return true
  const r = resolveDeclaredFace(face)
  if (!r || r.substituted || !r.metrics.eastAsian) return false
  return r.source !== 'installed' && r.source !== 'system'
}

export function inheritedMarkFace<T extends string | null | undefined>(ascii: T): T | string {
  if (!latinViaEaSlot || !docEaSlotFace || !eastAsianCoverage(docEaSlotFace)) return ascii
  return docEaSlotFace
}

export function inheritedSlotFace(): string | null {
  if (!latinViaEaSlot || !docEaSlotFace) return null
  return eastAsianCoverage(docEaSlotFace) ? docEaSlotFace : 'SimSun'
}

export function runSlotFaces(attrs: {
  font?: string | null
  fontAscii?: string | null
  eastAsiaFont?: string | null
  rawRPr?: string | null
}): { ascii: string | null; eastAsia: string | null; declaredEa: string | null } {
  const font = attrs.font ?? null
  const ascii = attrs.fontAscii ?? null
  const declaredEa = attrs.eastAsiaFont ?? (!attrs.rawRPr && font !== ascii ? font : null)
  if (!latinViaEaSlot) return { ascii, eastAsia: font, declaredEa }
  const slot = wordSlotFaces(ascii, declaredEa)
  return { ascii: slot.ascii, eastAsia: slot.eastAsia ?? slot.ascii, declaredEa }
}

export function balancedSpaceOffsets(text: string, prev = '', next = ''): number[] {
  const out: number[] = []
  let prevCp = prev ? lastCodePoint(prev) : -1
  const widens = (cp: number) => cp === 0x20 || isCjk(cp)
  for (let i = 0; i < text.length;) {
    const cp = text.codePointAt(i)!
    if (cp === 0x20) {
      const nextCp =
        i + 1 < text.length ? text.codePointAt(i + 1)! : next ? next.codePointAt(0)! : -1
      if (widens(prevCp) || widens(nextCp)) out.push(i)
    }
    prevCp = cp
    i += cp > 0xffff ? 2 : 1
  }
  return out
}

const CHROMIUM_CJK_SYMBOLS = new Set([
  0x2c7, 0x2ca, 0x2cb, 0x2d9, 0x2020, 0x2021, 0x2030, 0x203b, 0x203c, 0x2042, 0x2047, 0x2048,
  0x2049, 0x2051, 0x20dd, 0x20de, 0x2100, 0x2103, 0x2105, 0x2109, 0x210a, 0x2113, 0x2116, 0x2121,
  0x212b, 0x213b, 0x2150, 0x2151, 0x2152, 0x217f, 0x2189, 0x2307, 0x2312, 0x23ce, 0x2423, 0x25a0,
  0x25a1, 0x25a2, 0x25aa, 0x25ab, 0x25b1, 0x25b2, 0x25b3, 0x25b6, 0x25b7, 0x25bc, 0x25bd, 0x25c0,
  0x25c1, 0x25c6, 0x25c7, 0x25c9, 0x25cb, 0x25cc, 0x25ef, 0x2605, 0x2606, 0x260e, 0x2616, 0x2617,
  0x26a0, 0x2713, 0x271a, 0x273f, 0x2740, 0x2756, 0x2763, 0x2b1a,
])
const CHROMIUM_CJK_SYMBOL_RANGES: ReadonlyArray<readonly [number, number]> = [
  [0x2156, 0x215a],
  [0x2160, 0x216b],
  [0x2170, 0x217b],
  [0x23be, 0x23cc],
  [0x2460, 0x2492],
  [0x249c, 0x24ff],
  [0x25ce, 0x25d3],
  [0x25e2, 0x25e6],
  [0x2600, 0x2603],
  [0x2660, 0x266f],
  [0x2672, 0x267d],
  [0x2776, 0x277f],
]

export function isChromiumCjkSymbol(cp: number): boolean {
  if (cp < 0x2c7 || cp >= 0x2e80) return false
  if (CHROMIUM_CJK_SYMBOLS.has(cp)) return true
  return CHROMIUM_CJK_SYMBOL_RANGES.some(([lo, hi]) => cp >= lo && cp <= hi)
}

export function justifySymbolRanges(text: string): Array<{ from: number; to: number }> {
  const out: Array<{ from: number; to: number }> = []
  for (let i = 0; i < text.length; i++) {
    if (isChromiumCjkSymbol(text.charCodeAt(i))) out.push({ from: i, to: i + 1 })
  }
  return out
}

/**
 * CJK character line-height factor (by font family).
 * Known CJK families take their LO-probe factor (lineHeightFactor); CJK text
 * inside Latin-font runs falls through LO's font fallback (~1.3 on this
 * platform), so the legacy 1.3 stays as the default.
 */

export const isCjkNamedFont = isEastAsianFaceName
export const isCjkFontName = isEastAsianFaceName

function cjkLineHFactor(fontFamily: string): number {
  const f = fontFamily.toLowerCase()
  if (f.includes('pmingliu') || f.includes('mingliu')) return 1.0
  const declared = cjkDeclaredLineFactor(fontFamily)
  if (declared !== null) return declared
  if (isEaLayoutFace(fontFamily)) return lineHeightFactor(fontFamily)
  return 1.3
}

const CJK_LINE_HEIGHT_FACTOR = NaN

export function simulateLines(
  runs: Array<{
    text: string
    fontFamily?: string
    sizeHalfPoints?: number
    bold?: boolean
    italic?: boolean
  }>,
  availWidthPx: number,
  metrics: FontMetricsProvider,
  defaultFontSize: number,
  defaultFontFamily: string,
  cjkFactor = CJK_LINE_HEIGHT_FACTOR,
): Array<{ naturalLineH: number; text: string }> {
  if (availWidthPx <= 0)
    return [{ naturalLineH: defaultFontSize * 1.2, text: runs.map((r) => r.text).join('') }]

  const keepAll = runs.some((r) => textHasHangul(r.text))

  const lines: Array<{ naturalLineH: number; text: string }> = []
  let curLineW = 0
  let curLineH = 0
  let curText = ''

  let squeezableW = 0
  let lastWasSpace = false

  const pushLine = (h: number) => {
    lines.push({ naturalLineH: h, text: curText })
    curLineW = 0
    curLineH = 0
    curText = ''
    squeezableW = 0
    lastWasSpace = false
  }

  const getStyle = (run: (typeof runs)[0]): RunStyle => ({
    fontFamily: run.fontFamily ?? defaultFontFamily,
    fontSizePx: (run.sizeHalfPoints ? run.sizeHalfPoints / 2 : defaultFontSize) * (96 / 72),
    bold: !!run.bold,
    italic: !!run.italic,
  })

  for (const run of runs) {
    if (!run.text) continue
    const style = getStyle(run)
    const m = metrics.metrics(style)

    const lineH = isNaN(cjkFactor)
      ? m.lineHeight
      : Math.min(m.lineHeight, style.fontSizePx * Math.max(cjkFactor, 1.0))

    let buf = ''
    let bufCjkH = 0
    const flushWord = () => {
      if (!buf) return
      const wordH = Math.max(lineH, bufCjkH)
      bufCjkH = 0
      const w = metrics.measure(buf, style)
      if (curLineW + w > availWidthPx && curLineW > 0) {
        if (curLineW - squeezableW + w <= availWidthPx) {
          curLineW -= squeezableW
          squeezableW = 0
        } else {
          pushLine(Math.max(curLineH, lineH))
          curLineH = lineH
        }
      }
      lastWasSpace = false
      if (curLineW === 0 && w > availWidthPx) {

        let fragment = ''
        for (const ch of buf) {
          const cw = metrics.measure(fragment + ch, style)
          if (fragment && cw > availWidthPx) {
            curText = fragment
            pushLine(wordH)
            curLineH = wordH
            fragment = ch
          } else {
            fragment += ch
          }
        }
        if (fragment) {
          curLineW += metrics.measure(fragment, style)
          curLineH = Math.max(curLineH, wordH)
          curText = fragment
        }
      } else {
        curLineW += w
        curLineH = Math.max(curLineH, wordH)
        curText += buf
      }
      buf = ''
    }

    for (const ch of run.text) {
      const cp = ch.codePointAt(0) ?? 0
      if (ch === '\n') {
        flushWord()
        pushLine(Math.max(curLineH, lineH))
        curLineH = lineH
        continue
      }
      if (ch === ' ') {
        flushWord()
        const spW = metrics.measure(ch, style)
        curLineH = Math.max(curLineH, lineH)
        curText += ch
        if (curLineW + spW <= availWidthPx || curLineW === 0) {
          curLineW += spW
          if (lastWasSpace) squeezableW += spW
        }
        lastWasSpace = true
        continue
      }
      if (ch === '\t') {
        flushWord()
        const spW = metrics.measure(ch, style)
        if (curLineW + spW > availWidthPx && curLineW > 0) {
          pushLine(Math.max(curLineH, lineH))
          curLineH = lineH

        } else {
          curLineW += spW
          curLineH = Math.max(curLineH, lineH)
          curText += ch
        }
        continue
      }
      if (isCjk(cp)) {

        let runCjkFactor = isNaN(cjkFactor) ? cjkLineHFactor(style.fontFamily) : cjkFactor

        if (isNaN(cjkFactor) && SIMSUN_GAP_CHAR_RE.test(ch)) {
          runCjkFactor = Math.max(runCjkFactor, simsunGapLineFactor(style.fontFamily) ?? 0)
        }
        const cjkH = style.fontSizePx * runCjkFactor
        if (keepAll) {
          buf += ch
          bufCjkH = Math.max(bufCjkH, cjkH)
          continue
        }
        flushWord()
        const cw = metrics.measure(ch, style)
        if (curLineW + cw > availWidthPx && curLineW > 0) {
          pushLine(Math.max(curLineH, lineH))
          curLineH = lineH
        }
        curLineW += cw
        curText += ch
        curLineH = Math.max(curLineH, cjkH)
        lastWasSpace = false
        continue
      }
      buf += ch
    }
    flushWord()
  }

  if (curLineH > 0 || lines.length === 0) {

    const lastLineMin = isNaN(cjkFactor)
      ? defaultFontSize * (96 / 72) * lineHeightFactor(defaultFontFamily)
      : defaultFontSize * (96 / 72) * Math.max(cjkFactor, 1.0)
    pushLine(Math.max(curLineH, lastLineMin))
  }

  return lines
}

export function maxWordWidthPx(
  runs: Array<{
    text: string
    fontFamily?: string
    sizeHalfPoints?: number
    bold?: boolean
    italic?: boolean
  }>,
  metrics: FontMetricsProvider = defaultMetrics,
  maxWords = 200,
): number {
  const keepAll = runs.some((r) => textHasHangul(r.text))
  let max = 0
  let cur = 0
  let words = 0
  let scanned = 0
  let breakAfter: '' | '-' | '/' = ''
  const endWord = () => {
    if (cur > max) max = cur
    if (cur > 0) words++
    cur = 0
  }
  for (const run of runs) {
    if (!run.text) continue
    const style: RunStyle = {
      fontFamily: run.fontFamily ?? DEFAULT_FONT_FAMILY,
      fontSizePx: (run.sizeHalfPoints ? run.sizeHalfPoints / 2 : DEFAULT_FONT_SIZE_PT) * (96 / 72),
      bold: !!run.bold,
      italic: !!run.italic,
    }
    let buf = ''
    const flushSeg = () => {
      if (!buf) return
      cur += metrics.measure(buf, style)
      buf = ''
    }
    for (const ch of run.text) {
      if (words >= maxWords || scanned >= maxWords * 60) {
        flushSeg()
        endWord()
        return max
      }
      scanned++

      if (breakAfter) {
        const digit = ch >= '0' && ch <= '9'
        if (breakAfter === '-' || !digit) {
          flushSeg()
          endWord()
        }
        breakAfter = ''
      }
      if (ch === ' ' || ch === '\t' || ch === '\n') {
        flushSeg()
        endWord()
        continue
      }
      if (ch === '-' || ch === '/') breakAfter = ch
      if (!keepAll && isCjk(ch.codePointAt(0) ?? 0)) {
        flushSeg()
        endWord()
        cur = metrics.measure(ch, style)
        endWord()
        continue
      }
      buf += ch
    }
    flushSeg()
  }
  endWord()
  return max
}

export function maxLineWidthPx(
  runs: Array<{
    text: string
    fontFamily?: string
    sizeHalfPoints?: number
    bold?: boolean
    italic?: boolean
  }>,
  metrics: FontMetricsProvider = defaultMetrics,
): number {
  let max = 0
  let cur = 0
  for (const run of runs) {
    if (!run.text) continue
    const style: RunStyle = {
      fontFamily: run.fontFamily ?? DEFAULT_FONT_FAMILY,
      fontSizePx: (run.sizeHalfPoints ? run.sizeHalfPoints / 2 : DEFAULT_FONT_SIZE_PT) * (96 / 72),
      bold: !!run.bold,
      italic: !!run.italic,
    }
    const lines = run.text.split('\n')
    lines.forEach((line, i) => {
      if (i > 0) {
        max = Math.max(max, cur)
        cur = 0
      }
      if (line) cur += metrics.measure(line, style)
    })
  }
  return Math.max(max, cur)
}

export interface LineMetricsInput {
  runs: Array<{
    text: string
    fontFamily?: string
    sizeHalfPoints?: number
    bold?: boolean
    italic?: boolean
  }>
  availWidthPx: number

  lineRule?: 'auto' | 'atLeast' | 'exact'

  lineRawTwips?: number

  spaceBefore?: number

  spaceAfter?: number

  docGrid?: DocGrid

  defaultFontSizePt?: number

  defaultFontFamily?: string

  metrics?: FontMetricsProvider

  isEmpty?: boolean

  tableCellMode?: boolean

  cjkFactor?: number
}

export interface LineMetricsResult {

  lineCount: number

  lineHeights: number[]

  lineTexts: string[]

  spaceBeforePx: number

  spaceAfterPx: number

  totalHeight: number
}

export interface LineBox {

  offsetInBlock: number

  height: number
}

export interface LineMetricsResultEx extends LineMetricsResult {

  lineBoxes: LineBox[]
}

const DEFAULT_FONT_FAMILY = 'Calibri'
const DEFAULT_FONT_SIZE_PT = 12

const defaultMetrics = new HeuristicMetrics()

export function computeLineMetrics(input: LineMetricsInput): LineMetricsResultEx {
  const {
    runs,
    availWidthPx,
    lineRule,
    lineRawTwips,
    spaceBefore = 0,
    spaceAfter = 0,
    docGrid,
    defaultFontSizePt = DEFAULT_FONT_SIZE_PT,
    defaultFontFamily = DEFAULT_FONT_FAMILY,
    metrics = defaultMetrics,
    isEmpty = false,
    tableCellMode = false,
  } = input

  const defaultFontSizePx = defaultFontSizePt * (96 / 72)

  const cjkFactor = input.cjkFactor ?? (tableCellMode ? 1.0 : CJK_LINE_HEIGHT_FACTOR)

  const markRuns = isEmpty ? runs.filter((r) => r.sizeHalfPoints || r.fontFamily) : []
  const emptyNaturalH =
    markRuns.length > 0
      ? Math.max(
          ...markRuns.map(
            (r) =>
              (r.sizeHalfPoints ? r.sizeHalfPoints / 2 : defaultFontSizePt) *
              (96 / 72) *
              lineHeightFactor(inheritedMarkFace(r.fontFamily ?? defaultFontFamily)),
          ),
        )
      : defaultFontSizePx * lineHeightFactor(inheritedMarkFace(defaultFontFamily))

  const lines =
    isEmpty || runs.length === 0
      ? [{ naturalLineH: emptyNaturalH, text: '' }]
      : simulateLines(runs, availWidthPx, metrics, defaultFontSizePt, defaultFontFamily, cjkFactor)

  const lineHeights = lines.map((ln) =>
    computeLineHeight(ln.naturalLineH, lineRule, lineRawTwips, docGrid),
  )

  const spacingDocGrid = tableCellMode ? undefined : docGrid
  const spaceBeforePx = spaceBefore > 0 ? snapSpacingToGrid(spaceBefore, spacingDocGrid) : 0
  const spaceAfterPx = spaceAfter > 0 ? snapSpacingToGrid(spaceAfter, spacingDocGrid) : 0

  const totalHeight = lineHeights.reduce((s, h) => s + h, 0) + spaceBeforePx + spaceAfterPx

  const lineBoxes: LineBox[] = []
  let offset = spaceBeforePx
  for (const h of lineHeights) {
    lineBoxes.push({ offsetInBlock: offset, height: h })
    offset += h
  }

  return {
    lineCount: lineHeights.length,
    lineHeights,
    lineTexts: lines.map((ln) => ln.text),
    lineBoxes,
    spaceBeforePx,
    spaceAfterPx,
    totalHeight,
  }
}

export const FOOTNOTE_SEPARATOR_H = 16

interface HfLineSpacingLike {
  lineRule?: 'auto' | 'atLeast' | 'exact'
  lineRawTwips?: number
  lineSpacing?: number
  spaceBefore?: number
  spaceAfter?: number
}

interface HfRunLike {
  text: string
  font?: string
  sizeHalfPoints?: number
  bold?: boolean
  italic?: boolean

  image?: { heightPx?: number }
}

export function hfHeaderGeom(
  set: { marginTop: number; headerDist?: number },
  legacyBands?: boolean,
): {
  marginTopPx: number
  headerDistPx: number
  legacyBands?: boolean
} {
  const toPx = (twips: number) => (twips / 1440) * 96
  return {
    marginTopPx: toPx(set.marginTop),
    headerDistPx: toPx(set.headerDist ?? 720),
    ...(legacyBands ? { legacyBands: true } : {}),
  }
}

const HF_SIDE_WRAP_SLIVER_PX = 36

function hfSideRoomPx(
  im: { widthPx?: number; posXPx?: number; posH?: string; posHRel?: string },
  columnPx: number,
  marginLeftPx: number | undefined,
): number | null {
  const w = im.widthPx
  if (w == null) return null
  let x: number
  if (!im.posHRel || im.posHRel === 'margin') {
    x =
      im.posXPx ??
      (im.posH === 'center' ? (columnPx - w) / 2 : im.posH === 'right' ? columnPx - w : 0)
  } else if (im.posHRel === 'page' && marginLeftPx != null) {
    x = (im.posXPx ?? 0) - marginLeftPx
  } else return null
  return Math.max(x, columnPx - x - w)
}

type HfPartLike = NonNullable<Parameters<typeof estimateHfHeight>[0]>

function hfFlowParaHeightsPx(part: HfPartLike, contentWidthPx: number): number[] {
  type HfPara = NonNullable<HfPartLike['paras']>[number]
  const paras: HfPara[] = part.paras?.length
    ? part.paras
    : part.text.trim()
      ? part.text.split('\n').map((t) => ({ runs: [{ text: t }] }))
      : []
  const lineH = (runs: HfRunLike[], rich?: HfLineSpacingLike, availWidthPx = contentWidthPx) =>
    computeLineMetrics({
      runs: runs.map((r) => ({
        text: r.text,
        ...(r.font ? { fontFamily: r.font } : {}),
        ...(r.sizeHalfPoints ? { sizeHalfPoints: r.sizeHalfPoints } : {}),
        ...(r.bold ? { bold: true } : {}),
        ...(r.italic ? { italic: true } : {}),
      })),
      availWidthPx,
      ...(rich?.lineRule ? { lineRule: rich.lineRule } : {}),
      ...(rich?.lineRawTwips
        ? { lineRawTwips: rich.lineRawTwips }
        : rich?.lineSpacing
          ? { lineRule: 'auto' as const, lineRawTwips: rich.lineSpacing * 240 }
          : {}),
      ...(rich?.spaceBefore ? { spaceBefore: rich.spaceBefore } : {}),
      ...(rich?.spaceAfter ? { spaceAfter: rich.spaceAfter } : {}),
      defaultFontSizePt: 10.5,
      isEmpty: runs.every((r) => !r.text.trim()),
    }).totalHeight
  const heights: number[] = []
  const flow = paras.filter((p) => !p.boxAnchored)
  const padKey = (p: HfPara | undefined) =>
    p && !p.cells?.length && p.borderPad ? JSON.stringify(p.borderPad) : ''
  for (const [i, p] of flow.entries()) {
    if (p.cells?.length) {

      const declared = (p.row?.heightTwips ?? 0) / 15
      if (declared > 0 && p.row?.heightRule === 'exact') {
        heights.push(declared)
        continue
      }
      heights.push(
        Math.max(
          declared,
          ...p.cells.map((c) =>
            (c.paras.length > 0 ? c.paras : [[]]).reduce((s, runs, k) => {
              const imgH = Math.max(0, ...runs.map((r) => r.image?.heightPx ?? 0))
              return s + Math.max(lineH(runs, c.paraProps?.[k]), imgH)
            }, 0),
          ),
        ),
      )
      continue
    }
    const indentPx = ((p.indentLeft ?? 0) + (p.indentRight ?? 0)) / 15
    const runs =
      p.runs.length === 0 && p.emptyRunSizeHalfPoints
        ? [{ text: '', sizeHalfPoints: p.emptyRunSizeHalfPoints, font: p.emptyRunFontFamily }]
        : p.runs
    const imgH = Math.max(0, ...runs.map((r) => r.image?.heightPx ?? 0))
    let h = Math.max(lineH(runs, p, Math.max(1, contentWidthPx - indentPx)), imgH)

    const key = padKey(p)
    if (key && key !== padKey(flow[i - 1])) h += ((p.borderPad?.t ?? 0) * 96) / 72
    if (key && key !== padKey(flow[i + 1])) h += ((p.borderPad?.b ?? 0) * 96) / 72
    heights.push(h)
  }
  return heights
}

export function estimateHfHeight(
  part:
    | {
        text: string
        paras?: Array<{
          runs: HfRunLike[]

          cells?: Array<{ paras: HfRunLike[][]; paraProps?: Array<HfLineSpacingLike | undefined> }>

          row?: { heightTwips?: number; heightRule?: 'atLeast' | 'exact' }

          boxAnchored?: boolean
          lineRule?: 'auto' | 'atLeast' | 'exact'
          lineRawTwips?: number
          lineSpacing?: number
          spaceBefore?: number
          spaceAfter?: number

          indentLeft?: number
          indentRight?: number

          emptyRunSizeHalfPoints?: number
          emptyRunFontFamily?: string

          borderPad?: Partial<Record<'t' | 'b' | 'l' | 'r', number>>
        }>
      }
    | null
    | undefined,
  contentWidthPx: number,

  images?: Array<{
    heightPx?: number
    widthPx?: number
    floating?: boolean
    behind?: boolean
    wrap?: 'none' | 'square' | 'tight' | 'through' | 'topBottom'
    posXPx?: number
    posYPx?: number
    posH?: 'left' | 'center' | 'right'
    posHRel?: 'page' | 'margin' | 'leftMargin' | 'rightMargin'
    posVRel?: 'page' | 'margin' | 'paragraph' | 'topMargin' | 'bottomMargin'
  }> | null,

  geom?: HfFloorGeom,
): number {
  const inlineImages = (images ?? []).filter((im) => !im.floating && im.heightPx)
  const imagesHeight =
    inlineImages.length > 0 ? Math.max(...inlineImages.map((im) => im.heightPx!)) : 0
  if (!part) return Math.max(imagesHeight, hfAnchorFloorPx([], images, geom, contentWidthPx))
  const heights = hfFlowParaHeightsPx(part, contentWidthPx)
  const height = heights.reduce((a, b) => a + b, 0)
  return Math.max(height + imagesHeight, hfAnchorFloorPx(heights, images, geom, contentWidthPx))
}

export function estimateHfAnchorFloorPx(
  part: HfPartLike | null | undefined,
  contentWidthPx: number,
  images: Parameters<typeof estimateHfHeight>[2],
  geom: Parameters<typeof estimateHfHeight>[3],
): number {
  return hfAnchorFloorPx(
    part ? hfFlowParaHeightsPx(part, contentWidthPx) : [],
    images,
    geom,
    contentWidthPx,
  )
}

type HfFloorImage = NonNullable<Parameters<typeof estimateHfHeight>[2]>[number] & {
  anchorPara?: number
}

interface HfFloorGeom {
  marginTopPx: number
  headerDistPx: number
  marginLeftPx?: number

  legacyBands?: boolean
}

function hfAnchorFloorPx(
  paraHeights: readonly number[],
  images: readonly HfFloorImage[] | null | undefined,
  geom: HfFloorGeom | undefined,
  contentWidthPx = 0,
): number {
  if (!geom) return 0
  let floor = 0
  for (const im of images ?? []) {
    if (!im.floating || im.behind || !im.heightPx) continue
    if (!im.wrap || im.wrap === 'none') continue
    if (im.wrap !== 'topBottom') {
      const room = hfSideRoomPx(im, contentWidthPx, geom.marginLeftPx)
      if (room !== null && room >= HF_SIDE_WRAP_SLIVER_PX) continue
    }
    if (im.posYPx == null || !im.posVRel || im.posVRel === 'bottomMargin') continue

    const top =
      im.posVRel === 'page' || im.posVRel === 'topMargin'
        ? im.posYPx
        : im.posVRel === 'margin'
          ? geom.marginTopPx + im.posYPx
          : geom.headerDistPx + im.posYPx
    const bandTop = (geom.legacyBands ? Math.max(0, top) : top) - geom.headerDistPx
    const bandBottom = bandTop + im.heightPx
    let pushed = 0
    if (im.wrap === 'topBottom' && !geom.legacyBands && paraHeights.length) {
      const at = Math.min(im.anchorPara ?? 0, paraHeights.length - 1)
      const paraTop = paraHeights.slice(0, at).reduce((a, b) => a + b, 0)
      const cutsLine = bandTop < paraTop + paraHeights[at] && bandBottom > paraTop
      let from = bandBottom <= paraTop ? paraHeights.length : cutsLine ? at : at + 1

      let y = paraTop + (cutsLine ? 0 : paraHeights[at])
      while (from < paraHeights.length && y + paraHeights[from] <= bandTop) y += paraHeights[from++]
      pushed = paraHeights.slice(from).reduce((a, b) => a + b, 0)
    }
    floor = Math.max(floor, bandBottom + pushed)
  }
  return floor
}

export interface NoteStyleOpts {
  sizeHalfPoints?: number
  fontFamily?: string
  lineRule?: 'auto' | 'atLeast' | 'exact'
  lineRawTwips?: number
  spaceBeforeTwips?: number
  spaceAfterTwips?: number
}

interface NoteStyleSource {
  styles?: Map<
    string,
    {
      name?: string
      display?: {
        sizeHalfPoints?: number
        font?: string
        lineRule?: 'auto' | 'atLeast' | 'exact'
        lineRawTwips?: number
        spaceBeforeTwips?: number
        spaceAfterTwips?: number
      }
    }
  >
  docDefaults?: {
    sizeHalfPoints?: number
    lineRule?: 'auto' | 'atLeast' | 'exact'
    lineRawTwips?: number
    spaceBeforeTwips?: number
    spaceAfterTwips?: number
  }
}

export function resolveNoteStyle(
  parsed: NoteStyleSource,
  styleId?: string,
  direct?: {
    beforeTwips?: number
    afterTwips?: number
    lineRule?: 'auto' | 'atLeast' | 'exact'
    lineRawTwips?: number
  },
): NoteStyleOpts {
  const style = (styleId ? parsed.styles?.get(styleId) : undefined) ?? parsed.styles?.get('Normal')
  const d = style?.display
  const dd = parsed.docDefaults

  const lineRule = direct?.lineRawTwips ? direct.lineRule : (d?.lineRule ?? dd?.lineRule)
  const lineRawTwips = direct?.lineRawTwips ?? d?.lineRawTwips ?? dd?.lineRawTwips
  return {
    sizeHalfPoints: d?.sizeHalfPoints ?? dd?.sizeHalfPoints ?? 20,
    ...(d?.font ? { fontFamily: d.font } : {}),
    ...(lineRule ? { lineRule } : {}),
    ...(lineRawTwips ? { lineRawTwips } : {}),
    spaceBeforeTwips: direct?.beforeTwips ?? d?.spaceBeforeTwips ?? dd?.spaceBeforeTwips ?? 0,
    spaceAfterTwips: direct?.afterTwips ?? d?.spaceAfterTwips ?? dd?.spaceAfterTwips ?? 0,
  }
}

export interface NoteRunMetrics {
  text: string
  sizeHalfPoints?: number
  bold?: boolean
  italic?: boolean

  fontAscii?: string
}

export function noteRunStyle(
  richParas: NoteRunMetrics[][] | undefined,
): Pick<NoteStyleOpts, 'fontFamily' | 'sizeHalfPoints'> {
  const runs = richParas?.[0]?.filter((r) => r.text.trim()) ?? []
  if (runs.length === 0) return {}
  const font = runs.find((r) => r.fontAscii)?.fontAscii
  const size = Math.max(0, ...runs.map((r) => r.sizeHalfPoints ?? 0))
  return {
    ...(font ? { fontFamily: font } : {}),
    ...(size > 0 ? { sizeHalfPoints: size } : {}),
  }
}

export function estimateFootnoteHeight(
  footnoteText: string,
  contentWidthPx: number,
  docGrid: DocGrid | undefined,
  metrics?: FontMetricsProvider,
  style?: NoteStyleOpts,
  richParas?: NoteRunMetrics[][],
): number {
  const paras: NoteRunMetrics[][] =
    richParas && richParas.length > 0
      ? richParas
      : footnoteText.split('\n').map((t) => [{ text: t }])
  let total = 0
  for (const runs of paras) {
    const nonEmpty = runs
      .filter((r) => r.text)
      .map(({ fontAscii, ...r }) => (fontAscii ? { ...r, fontFamily: fontAscii } : r))
    total += computeLineMetrics({
      runs: nonEmpty,
      availWidthPx: contentWidthPx - 40,
      docGrid,
      defaultFontSizePt: style?.sizeHalfPoints ? style.sizeHalfPoints / 2 : 10,
      ...(style?.fontFamily ? { defaultFontFamily: style.fontFamily } : {}),
      ...(style?.lineRule ? { lineRule: style.lineRule } : {}),
      ...(style?.lineRawTwips ? { lineRawTwips: style.lineRawTwips } : {}),
      ...(style?.spaceBeforeTwips ? { spaceBefore: style.spaceBeforeTwips } : {}),
      ...(style?.spaceAfterTwips ? { spaceAfter: style.spaceAfterTwips } : {}),
      ...(metrics ? { metrics } : {}),
      isEmpty: nonEmpty.every((r) => !r.text.trim()),
    }).totalHeight
  }
  return total
}

export function noteLineHeightPx(docGrid: DocGrid | undefined, style?: NoteStyleOpts): number {
  const sizePt = style?.sizeHalfPoints ? style.sizeHalfPoints / 2 : 10
  const naturalH = sizePt * (96 / 72) * lineHeightFactor(style?.fontFamily ?? DEFAULT_FONT_FAMILY)
  return computeLineHeight(naturalH, style?.lineRule, style?.lineRawTwips, docGrid)
}

export function footnoteLineHeightPx(docGrid: DocGrid | undefined): number {
  return noteLineHeightPx(docGrid)
}
