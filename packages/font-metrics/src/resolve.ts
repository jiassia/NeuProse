export interface FaceMetrics {

  hheaTotal: number
  ascent: number
  descent: number

  xAvg: number | null

  eastAsian: boolean
}

export interface FaceHints {
  altName?: string
  panose?: string
  family?: string
  charset?: string
  csb0?: string
}

export function arabicCodePage(hints: FaceHints | undefined): boolean {
  const bits = parseInt(hints?.csb0 ?? '', 16)
  return Number.isFinite(bits) && (bits & 0x40) !== 0
}

export type FaceSource = 'embedded' | 'installed' | 'system' | 'dfonts' | 'cloud' | 'asset'

export interface StoredFace extends FaceMetrics {
  family: string
  source: FaceSource
}

export interface ResolvedFace {

  family: string
  source: FaceSource

  substituted: boolean

  exception: boolean
  metrics: FaceMetrics
  lineFactor: number

  path: string[]
}

export interface ResolveContext {
  embedded(key: string): FaceMetrics | null
  installed(key: string): StoredFace | null
  wordFace(key: string): StoredFace | null
  hints(key: string): FaceHints | undefined
}

export const faceKey = (name: string): string =>
  name.split(',')[0].replace(/['"]/g, '').normalize('NFKC').toLowerCase().trim()

const round4 = (v: number) => Math.round(v * 1e4) / 1e4

export function lineFactorOf(m: FaceMetrics): number {
  return round4(m.eastAsian ? (m.ascent + m.descent) * 1.3 : m.hheaTotal)
}

const WORD_FIRST = new Set(['symbol', 'wingdings', 'wingdings 2', 'wingdings 3', 'webdings'])

const HAN_RE = /[\u2e80-\u9fff\uf900-\ufaff]/
const HANGUL_RE = /[\uac00-\ud7a3\u1100-\u11ff\u3130-\u318f]/
const KANA_RE = /[\u3040-\u30ff\uff66-\uff9f]/

const localizedName = (key: string) => HAN_RE.test(key) || HANGUL_RE.test(key) || KANA_RE.test(key)
const HAN_REGIONAL_RE = /^(noto|source han) (sans|serif)( cjk)? ?(sc|cn|tc|tw|hk|jp)\b/
const HAN_KR_RE = /^(noto|source han) (sans|serif)( cjk)? ?(kr|k)\b/
const HG_RE = new RegExp(
  '^hg[ps]?(\u6559\u79d1\u66f8\u4f53|\u660e\u671db|\u884c\u66f8\u4f53|\u6b63\u6977\u66f8\u4f53|\u5275\u82f1\u89d2\u30dd\u30c3\u30d7\u4f53|\u5275\u82f1\u30d7\u30ec\u30bc\u30f3\u30b9|\u30b4\u30b7\u30c3\u30afm)|^\u30d2\u30e9\u30ae\u30ce\u89d2\u30b4|biz ud',
)
const ARABIC_RE =
  /naskh|kufi|arabic|amiri|scheherazade|\b(b|xb|ir)[ -]?(mitra|nazanin|titr|lotus|zar|yekan|koodak|roya|badr|homa|traffic|compset)\b|irlotus/
const TAMIL_RE = /tamil|vijaya|inaimathi|^tau[- ]/

const STYLE_SUFFIX_RE = / (?:regular|bold|italic|bold italic|mt)$/

const SUBSTITUTIONS: Array<[RegExp, string]> = [
  [/nanum ?barun ?gothic|\ub098\ub214\ubc14\ub978\uace0\ub515/, 'Batang'],
  [/xiaobiaosong|\u5c0f\u6807\u5b8b/, 'SimSun'],
  [/(kaiti|\u6977\u4f53).*(gb2312|gbk)|dfkai|\u6a19\u6977/, 'Microsoft YaHei'],
  [HAN_REGIONAL_RE, 'SimSun'],
  [HG_RE, 'Yu Gothic'],
  [/dejavu/, 'Verdana'],

  // face they clone, Liberation Mono alone falls through to Calibri
  [/^liberation sans\b/, 'Arial'],
  [/^liberation serif\b/, 'Times New Roman'],
  [/^carlito\b/, 'Calibri'],
  [/^caladea\b/, 'Cambria'],
  [/iranyekan/, 'Arial'],
  [ARABIC_RE, 'Times New Roman'],
  [TAMIL_RE, 'Vijaya'],
]

export function panoseSerif(panose: string | undefined): 'serif' | 'sans' | undefined {
  const hex = panose?.replace(/[^0-9a-f]/gi, '')
  if (!hex || hex.length < 4 || /^0+$/.test(hex)) return undefined
  const b = parseInt(hex.slice(2, 4), 16)
  return b >= 0x0b && b <= 0x0f ? 'sans' : b >= 0x02 && b <= 0x0a ? 'serif' : undefined
}

function substituteFor(key: string, hints: FaceHints | undefined): [string, boolean] {
  if (hints?.charset === '81')
    return [hints.family?.toLowerCase() === 'roman' ? 'Batang' : 'Malgun Gothic', true]
  const alt = hints?.altName && faceKey(hints.altName) !== key ? hints.altName : undefined

  if (hints?.charset === '80' && !alt) return ['Yu Gothic', true]
  if (HAN_KR_RE.test(key))
    return [panoseSerif(hints?.panose) === 'sans' ? 'Malgun Gothic' : 'Batang', true]

  if (alt && ARABIC_RE.test(key) && !ARABIC_RE.test(faceKey(alt))) return [alt, false]

  if (alt && HG_RE.test(key)) return [alt, false]
  for (const [re, target] of SUBSTITUTIONS) if (re.test(key)) return [target, true]
  if (alt) return [alt, false]

  if (arabicCodePage(hints) && hints?.charset !== 'B2') return ['Arial', true]
  if (HAN_RE.test(key)) return ['SimSun', true]

  if (HANGUL_RE.test(key)) return ['Batang', true]
  return [latinFallback(hints), false]
}

function latinFallback(hints: FaceHints | undefined): string {
  if (!hints) return 'Cambria'
  const serif = panoseSerif(hints.panose)
  if (serif === 'serif' || (!serif && hints.family?.toLowerCase() === 'roman')) return 'Cambria'
  return 'Calibri'
}

export function latinSlotSubstitute(name: string, hints: FaceHints | undefined): string {
  const key = faceKey(name)
  const alt = hints?.altName
  if (alt && faceKey(alt) !== key) return alt
  if (!hints && HANGUL_RE.test(key)) return 'SimSun'
  return latinFallback(hints)
}

function batangAltNamed(key: string, hints: FaceHints | undefined): boolean {
  const alt = hints?.altName && faceKey(hints.altName)
  return HANGUL_RE.test(key) && !!alt && /batang|\ubc14\ud0d5/.test(alt)
}

function direct(key: string, display: string, ctx: ResolveContext): StoredFace | null {
  const word = ctx.wordFace(key)
  const embedded = ctx.embedded(key)

  if (embedded && word?.source !== 'dfonts')
    return { ...embedded, family: display, source: 'embedded' }
  if (word && (WORD_FIRST.has(key) || word.eastAsian)) return word
  const installed = localizedName(key) ? null : ctx.installed(key)
  if (installed) return installed.family === key ? { ...installed, family: display } : installed
  return word
}

function styleStripped(key: string, display: string, ctx: ResolveContext): StoredFace | null {
  const base = key.replace(STYLE_SUFFIX_RE, '')
  if (base === key || !base) return null
  return direct(base, display.replace(/ [^ ]+( italic)?$/i, ''), ctx)
}

export function resolveFace(name: string, ctx: ResolveContext): ResolvedFace | null {
  const path: string[] = []
  let key = faceKey(name)
  let display = name.split(',')[0].replace(/['"]/g, '').trim()
  let exception = false
  for (let depth = 0; depth < 4; depth++) {
    path.push(key)
    const hints = ctx.hints(key)
    const found = batangAltNamed(key, hints) ? null : direct(key, display, ctx)
    const stripped = found ? null : styleStripped(key, display, ctx)
    const face = found ?? stripped
    if (face) {
      return {
        family: face.family,
        source: face.source,
        substituted: depth > 0 || !!stripped,
        exception,
        metrics: face,
        lineFactor: lineFactorOf(face),
        path,
      }
    }
    const [target, behavioural] = substituteFor(key, hints)
    const next = faceKey(target)
    if (next === key) return null
    exception ||= behavioural
    key = next
    display = target
  }
  return null
}

export interface WordFacesData {
  faces: Record<string, StoredFace>
  system: Record<string, StoredFace>
}

export function storeContext(
  data: WordFacesData,
  live: {
    installed?: (key: string) => StoredFace | null | undefined
    hints?: (key: string) => FaceHints | undefined
    embedded?: (key: string) => FaceMetrics | null
  } = {},
): ResolveContext {
  return {
    embedded: (key) => live.embedded?.(key) ?? null,

    installed: (key) => {
      const hit = live.installed?.(key)
      return hit === undefined ? (data.system[key] ?? null) : hit
    },
    wordFace: (key) => data.faces[key] ?? null,
    hints: (key) => live.hints?.(key),
  }
}
