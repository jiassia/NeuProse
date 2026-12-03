import type { WorkbookFile } from '../shared/desktop-api'
import carlitoBoldUrl from '@neuprose/ui/fonts/Carlito-Bold.ttf?url'
import carlitoRegularUrl from '@neuprose/ui/fonts/Carlito-Regular.ttf?url'

const GENERIC_FAMILY =
  /(?:^|[\s,])(?:serif|sans-serif|monospace|cursive|fantasy|system-ui|math|ui-serif|ui-sans-serif|ui-monospace|ui-rounded)$/i

const SERIF_INTENT =
  /mincho|明朝|simsun|songti|宋体|宋體|mingliu|明體|細明|kozmin|batang|바탕|myeongjo|명조|roman|playfair|merriweather|\blora\b|georgia|garamond|cambria|constantia|palatino|antiqua|didot|bodoni|baskerville|caslon|goudy|bookman|(?<!sans[-\s])serif/i

const TEXT_DINGBATS_FAMILY = 'Cell Text Dingbats'

const TEXT_DINGBATS_SOURCES = [
  'Segoe UI Symbol',
  'Arial Unicode MS',
  'Zapf Dingbats',
  'Menlo',
] as const
const TEXT_DINGBATS_RANGE =
  'U+2611, U+2660, U+2663, U+2665-2666, U+2702, U+2708-2709, U+270C, U+270F, ' +
  'U+2712, U+2714, U+2716, U+271D, U+2721, U+2733-2734, U+2744, U+2747, U+2763-2764'
const EMOJI_FALLBACK =
  '"Cell Text Dingbats", "Apple Color Emoji", "Segoe UI Emoji", "Noto Color Emoji"'

function segmentFamily(segment: string): string {
  const quoted = /["']([^"']*)["']/.exec(segment)
  if (quoted) return quoted[1]!.trim()
  const tokens = segment.trim().split(/\s+/)
  return tokens[tokens.length - 1] ?? ''
}

function serifIntent(trimmed: string): boolean {
  for (const segment of trimmed.split(',')) {
    const family = segmentFamily(segment)
    if (ALIAS_FAMILY_NAMES.has(family.toLowerCase())) return SERIF_INTENT.test(family)
  }
  return false
}

export function withSansSerifFallback(font: string): string {
  const trimmed = font.trimEnd()
  if (!trimmed) return font
  if (trimmed.endsWith(EMOJI_FALLBACK)) return font
  if (GENERIC_FAMILY.test(trimmed)) return `${trimmed}, ${EMOJI_FALLBACK}`
  return `${trimmed}, ${serifIntent(trimmed) ? 'serif' : 'sans-serif'}, ${EMOJI_FALLBACK}`
}

const canvasScopedFamilies = new Map<string, string>()

const substitutedFamilies = new Set<string>()

export function isSubstitutedCellFamily(family: string): boolean {
  return substitutedFamilies.has(family.toLowerCase())
}

const PASSTHROUGH_FAMILY =
  /^(?:serif|sans-serif|monospace|cursive|fantasy|system-ui|math|ui-serif|ui-sans-serif|ui-monospace|ui-rounded|-apple-system|BlinkMacSystemFont)$/i

export function rewriteScopedFamilies(
  font: string,
  scoped: ReadonlyMap<string, string> = canvasScopedFamilies,
): string {
  if (scoped.size === 0) return font
  const segments = font.split(',')
  const families = segments.map((s) => segmentFamily(s))
  const scopedIdx = families.findIndex((f) => scoped.has(f.toLowerCase()))
  if (scopedIdx === -1) return font

  // stack is a UI measurement mirroring CSS and must fall through natively,

  if (families.some((f, i) => i !== scopedIdx && !PASSTHROUGH_FAMILY.test(f))) return font
  const target = scoped.get(families[scopedIdx]!.toLowerCase())!
  const segment = segments[scopedIdx]!
  const quoted = /["'][^"']*["']/.exec(segment)
  segments[scopedIdx] = quoted
    ? segment.replace(quoted[0], `"${target}"`)
    : segment.replace(/\S+(\s*)$/, `"${target}"$1`)
  return segments.join(',')
}

export interface CellFontAlias {
  readonly family: string

  readonly regular: readonly string[]

  readonly bold?: readonly string[]

  readonly sizeAdjust?: string
  readonly boldSizeAdjust?: string

  readonly skipIfLocal?: readonly string[]

  readonly whenGenuine?: { readonly regular: readonly string[]; readonly bold?: readonly string[] }

  readonly scopeToCanvas?: true

  readonly latin?: {
    readonly regular: readonly string[]
    readonly bold?: readonly string[]
    readonly sizeAdjust?: string
    readonly boldSizeAdjust?: string

    readonly unicodeRange?: string
  }
}

const JP_SANS = ['Hiragino Sans', 'HiraginoSans-W3', 'Hiragino Kaku Gothic ProN'] as const
const JP_SANS_BOLD = ['HiraginoSans-W6', 'Hiragino Sans W6'] as const
const JP_SERIF = ['Hiragino Mincho ProN', 'HiraMinProN-W3'] as const
const JP_SERIF_BOLD = ['HiraMinProN-W6', 'Hiragino Mincho ProN W6'] as const
const YU_GOTHIC = ['Yu Gothic Regular', 'YuGothic-Regular', 'YuGothic Medium', 'YuGo-Medium']
const YU_GOTHIC_BOLD = ['Yu Gothic Bold', 'YuGothic-Bold', 'YuGothic Bold', 'YuGo-Bold']
const YU_MINCHO = ['Yu Mincho Regular', 'YuMincho-Regular', 'YuMincho Medium', 'YuMin-Medium']
const YU_MINCHO_BOLD = ['Yu Mincho Demibold', 'YuMincho-Demibold', 'YuMin-Demibold']
const YU_MINCHO_ALL_BOLD = [...YU_MINCHO_BOLD, ...JP_SERIF_BOLD]
const SONG = ['SimSun', 'Songti SC', 'STSongti-SC-Regular']
const SONG_BOLD = ['STSongti-SC-Bold', 'Songti SC Bold']
const KAI = ['KaiTi', 'Kaiti SC', 'STKaitiSC-Regular', 'STKaiti']
const MING_TC = ['PMingLiU', 'Songti TC', 'Apple LiSung']
const KR_SANS = ['Malgun Gothic', 'Apple SD Gothic Neo', 'AppleGothic']

const CARLITO_SRC = ['Carlito', `url(${carlitoRegularUrl})`]
const CARLITO_BOLD_SRC = ['Carlito Bold', `url(${carlitoBoldUrl})`]

const KR_SANS_BOLD = ['Apple SD Gothic Neo Bold', 'AppleSDGothicNeo-Bold']
const KR_SANS_BOLD_ADJUST = '115.6%'
const MALGUN_ALIAS: Omit<CellFontAlias, 'family'> = {
  regular: ['Malgun Gothic', 'AppleGothic'],
  bold: KR_SANS_BOLD,
  boldSizeAdjust: KR_SANS_BOLD_ADJUST,
  skipIfLocal: ['Malgun Gothic', 'MalgunGothic'],
  latin: {
    regular: ['Helvetica Neue'],
    sizeAdjust: '104%',
    bold: ['Helvetica Neue Bold'],
    boldSizeAdjust: '104.2%',
  },
}
const KR_SERIF = ['Batang', 'AppleMyungjo', 'Nanum Myeongjo']
const TIMES_BOLD = ['Times New Roman Bold', 'TimesNewRomanPS-BoldMT']

type LatinSubFace = NonNullable<CellFontAlias['latin']>

function helveticaLatin(sizeAdjust: string, boldSizeAdjust: string): LatinSubFace {
  return {
    regular: ['Helvetica Neue'],
    sizeAdjust,
    bold: ['Helvetica Neue Bold'],
    boldSizeAdjust,
  }
}

const MS_GOTHIC_LATIN = helveticaLatin('90.9%', '90.1%')

const MS_GOTHIC_MONO_LATIN = helveticaLatin('89.9%', '89.9%')

const YU_GOTHIC_LATIN = helveticaLatin('100.8%', '103.3%')
const YU_GOTHIC_UI_LATIN = helveticaLatin('95.7%', '94.6%')

const MEIRYO_LATIN: LatinSubFace = {
  regular: ['Verdana'],
  sizeAdjust: '97.6%',
  bold: ['Verdana Bold', 'Verdana-Bold'],
  boldSizeAdjust: '95.2%',
}

function jpGothic(
  family: string,
  genuine: readonly string[],
  latin: LatinSubFace,
  genuineBold?: readonly string[],
): CellFontAlias {
  return {
    family,
    regular: [...JP_SANS],
    bold: [...JP_SANS_BOLD],
    skipIfLocal: genuine,
    whenGenuine: genuineBold ? { regular: genuine, bold: genuineBold } : { regular: genuine },
    latin,
  }
}

function jpMincho(family: string, genuine: readonly string[]): CellFontAlias {
  return { family, regular: [...genuine, ...JP_SERIF], bold: [...JP_SERIF_BOLD] }
}

const BIZ_UD_GOTHIC = ['BIZ UDGothic', 'BIZUDGothic-Regular']
const BIZ_UD_GOTHIC_BOLD = ['BIZ UDGothic Bold', 'BIZUDGothic-Bold']
const BIZ_UD_MINCHO = ['BIZ UDMincho', 'BIZUDMincho-Regular']

const HIRAGINO_W7 = ['Hiragino Sans W7', 'HiraginoSans-W7', ...JP_SANS_BOLD]
const HIRAGINO_W8 = ['Hiragino Sans W8', 'HiraginoSans-W8', ...JP_SANS_BOLD]
const HIRAGINO_W9 = ['Hiragino Sans W9', 'HiraginoSans-W9']
const HIRAGINO_MARU = ['Hiragino Maru Gothic ProN', 'HiraMaruProN-W4']

function hgHeavy(
  family: string,
  genuine: string,
  regular: readonly string[],
  bold?: readonly string[],
): CellFontAlias {
  return bold
    ? { family, regular: [genuine, ...regular], bold }
    : { family, regular: [genuine, ...regular] }
}

function krFixedPitch(family: string, genuine: string, serif = false): CellFontAlias {
  const base = {
    family,
    skipIfLocal: [genuine],
    whenGenuine: { regular: [genuine] },
  }
  if (serif) return { ...base, regular: KR_SERIF, latin: { regular: ['Times New Roman'] } }
  return {
    ...base,
    regular: ['AppleGothic', 'Apple SD Gothic Neo'],
    bold: KR_SANS_BOLD,
    boldSizeAdjust: KR_SANS_BOLD_ADJUST,
    latin: MS_GOTHIC_MONO_LATIN,
  }
}

function kozukaMincho(base: string): CellFontAlias[] {
  return [
    jpMincho(`${base}-Regular`, [`${base}-Regular`]),
    jpMincho(`${base}-Medium`, [`${base}-Medium`]),
    { family: `${base}-Bold`, regular: [`${base}-Bold`, ...JP_SERIF_BOLD] },
  ]
}

const THAI_SANS = ['Thonburi']
const THAI_SANS_BOLD = ['Thonburi-Bold', 'Thonburi Bold']

const LATIN_RANGE_EXCLUDING_THAI = 'U+0-DFF, U+E80-2CFF'

interface ThaiAliasMetrics {

  readonly thai: string
  readonly thaiBold: string
  readonly latin: LatinSubFace
}

function thaiAlias(
  family: string,
  skipIfLocal: readonly string[],
  metrics: ThaiAliasMetrics,
): CellFontAlias {
  return {
    family,
    regular: THAI_SANS,
    sizeAdjust: metrics.thai,
    bold: THAI_SANS_BOLD,
    boldSizeAdjust: metrics.thaiBold,
    skipIfLocal,
    latin: { ...metrics.latin, unicodeRange: LATIN_RANGE_EXCLUDING_THAI },
  }
}

const CORDIA_METRICS: ThaiAliasMetrics = {
  thai: '67.3%',
  thaiBold: '74.1%',
  latin: helveticaLatin('65%', '66%'),
}

const ANGSANA_METRICS: ThaiAliasMetrics = {
  thai: '66.8%',
  thaiBold: '66.9%',
  latin: {
    regular: ['Times New Roman'],
    sizeAdjust: '66%',
    bold: TIMES_BOLD,
    boldSizeAdjust: '66%',
  },
}

const SARABUN_METRICS: ThaiAliasMetrics = {
  thai: '64.8%',
  thaiBold: '67.6%',
  latin: helveticaLatin('64.9%', '67.2%'),
}

export const CELL_FONT_ALIASES: readonly CellFontAlias[] = [

  jpGothic('ＭＳ Ｐゴシック', ['MS PGothic', 'MS-PGothic'], MS_GOTHIC_LATIN),
  jpGothic('ＭＳ ゴシック', ['MS Gothic', 'MS-Gothic'], MS_GOTHIC_MONO_LATIN),
  jpGothic('MS PGothic', ['MS PGothic', 'MS-PGothic'], MS_GOTHIC_LATIN),
  jpGothic('MS Gothic', ['MS Gothic', 'MS-Gothic'], MS_GOTHIC_MONO_LATIN),
  jpGothic('MS UI Gothic', ['MS UI Gothic', 'MS-UIGothic'], MS_GOTHIC_LATIN),
  jpGothic('メイリオ', ['Meiryo'], MEIRYO_LATIN, ['Meiryo Bold', 'Meiryo-Bold']),
  jpGothic('Meiryo', ['Meiryo'], MEIRYO_LATIN, ['Meiryo Bold', 'Meiryo-Bold']),
  jpGothic('Meiryo UI', ['Meiryo UI', 'MeiryoUI'], MEIRYO_LATIN, [
    'Meiryo UI Bold',
    'MeiryoUI-Bold',
  ]),

  jpGothic('游ゴシック', ['Yu Gothic', ...YU_GOTHIC], YU_GOTHIC_LATIN, YU_GOTHIC_BOLD),
  jpGothic('游ゴシック体', ['Yu Gothic', ...YU_GOTHIC], YU_GOTHIC_LATIN, YU_GOTHIC_BOLD),
  jpGothic('Yu Gothic', ['Yu Gothic', ...YU_GOTHIC], YU_GOTHIC_LATIN, YU_GOTHIC_BOLD),
  jpGothic(
    'Yu Gothic UI',
    ['Yu Gothic UI', 'YuGothicUI-Regular', ...YU_GOTHIC],
    YU_GOTHIC_UI_LATIN,
    ['Yu Gothic UI Bold', 'YuGothicUI-Bold', ...YU_GOTHIC_BOLD],
  ),

  jpMincho('ＭＳ 明朝', ['MS Mincho']),
  jpMincho('ＭＳ Ｐ明朝', ['MS PMincho']),
  jpMincho('MS Mincho', ['MS Mincho']),
  jpMincho('MS PMincho', ['MS PMincho']),
  { family: '游明朝', regular: [...YU_MINCHO, ...JP_SERIF], bold: YU_MINCHO_ALL_BOLD },
  { family: 'Yu Mincho', regular: [...YU_MINCHO, ...JP_SERIF], bold: YU_MINCHO_ALL_BOLD },
  ...kozukaMincho('KozMinPro'),
  ...kozukaMincho('KozMinPr6N'),

  {
    family: 'BIZ UD\u30b4\u30b7\u30c3\u30af',
    regular: [...BIZ_UD_GOTHIC, ...JP_SANS],
    bold: [...BIZ_UD_GOTHIC_BOLD, ...JP_SANS_BOLD],
  },
  {
    family: 'BIZ UDP\u30b4\u30b7\u30c3\u30af',
    regular: ['BIZ UDPGothic', 'BIZUDPGothic-Regular', ...BIZ_UD_GOTHIC, ...JP_SANS],
    bold: ['BIZ UDPGothic Bold', 'BIZUDPGothic-Bold', ...BIZ_UD_GOTHIC_BOLD, ...JP_SANS_BOLD],
  },
  { family: 'BIZ UD\u660e\u671d', regular: [...BIZ_UD_MINCHO, ...JP_SERIF], bold: JP_SERIF_BOLD },
  {
    family: 'BIZ UDP\u660e\u671d',
    regular: ['BIZ UDPMincho', 'BIZUDPMincho-Regular', ...BIZ_UD_MINCHO, ...JP_SERIF],
    bold: JP_SERIF_BOLD,
  },

  hgHeavy(
    'HGP\u5275\u82f1\u89d2\uff7a\uff9e\uff7c\uff6f\uff78UB',
    'HGPSoeiKakugothicUB',
    HIRAGINO_W8,
    HIRAGINO_W9,
  ),
  hgHeavy(
    'HGS\u5275\u82f1\u89d2\uff7a\uff9e\uff7c\uff6f\uff78UB',
    'HGSSoeiKakugothicUB',
    HIRAGINO_W8,
    HIRAGINO_W9,
  ),
  hgHeavy(
    'HG\u5275\u82f1\u89d2\uff7a\uff9e\uff7c\uff6f\uff78UB',
    'HGSoeiKakugothicUB',
    HIRAGINO_W8,
    HIRAGINO_W9,
  ),

  hgHeavy('HGP\uff7a\uff9e\uff7c\uff6f\uff78E', 'HGPGothicE', HIRAGINO_W7, HIRAGINO_W9),
  hgHeavy('HGS\uff7a\uff9e\uff7c\uff6f\uff78E', 'HGSGothicE', HIRAGINO_W7, HIRAGINO_W9),
  hgHeavy('HG\uff7a\uff9e\uff7c\uff6f\uff78E', 'HGGothicE', HIRAGINO_W7, HIRAGINO_W9),

  hgHeavy('HGP\u660e\u671dE', 'HGPMinchoE', JP_SERIF_BOLD),
  hgHeavy('HGS\u660e\u671dE', 'HGSMinchoE', JP_SERIF_BOLD),
  hgHeavy('HG\u660e\u671dE', 'HGMinchoE', JP_SERIF_BOLD),

  {
    family: 'HG\u4e38\uff7a\uff9e\uff7c\uff6f\uff78M-PRO',
    regular: ['HGMaruGothicMPRO', ...HIRAGINO_MARU, ...JP_SANS],
  },

  { family: '宋体', regular: SONG, bold: SONG_BOLD },
  { family: 'SimSun', regular: SONG, bold: SONG_BOLD },
  { family: 'NSimSun', regular: SONG, bold: SONG_BOLD },
  { family: '黑体', regular: ['SimHei', 'Heiti SC', 'PingFang SC'] },
  { family: 'SimHei', regular: ['SimHei', 'Heiti SC', 'PingFang SC'] },
  { family: '仿宋', regular: ['FangSong', 'STFangsong'] },
  { family: 'FangSong', regular: ['FangSong', 'STFangsong'] },
  { family: '楷体', regular: KAI },
  { family: 'KaiTi', regular: KAI },
  { family: '楷体_GB2312', regular: KAI },

  { family: '新細明體', regular: MING_TC },
  { family: 'PMingLiU', regular: MING_TC },
  { family: '細明體', regular: ['MingLiU', ...MING_TC] },
  { family: 'MingLiU', regular: ['MingLiU', ...MING_TC] },
  { family: '標楷體', regular: ['DFKai-SB', 'BiauKai', 'Kaiti TC', 'Kaiti SC'] },
  { family: 'DFKai-SB', regular: ['DFKai-SB', 'BiauKai', 'Kaiti TC', 'Kaiti SC'] },

  { family: 'Malgun Gothic', ...MALGUN_ALIAS },
  {
    family: '맑은 고딕',
    ...MALGUN_ALIAS,
    whenGenuine: {
      regular: ['Malgun Gothic'],
      bold: ['Malgun Gothic Bold', 'MalgunGothicBold'],
    },
  },
  {
    family: '돋움',
    regular: ['Dotum', 'AppleGothic', 'Apple SD Gothic Neo'],
    bold: ['Dotum Bold', 'Apple SD Gothic Neo Bold', 'AppleSDGothicNeo-Bold'],
  },
  { family: 'Gulim', regular: ['Gulim', 'Dotum', ...KR_SANS] },
  { family: '굴림', regular: ['Gulim', 'Dotum', ...KR_SANS] },
  { family: 'Dotum', regular: ['Dotum', ...KR_SANS] },
  { family: 'Batang', regular: KR_SERIF },
  { family: '바탕', regular: KR_SERIF },
  { family: 'Gungsuh', regular: ['Gungsuh', 'AppleMyungjo'] },
  { family: '궁서', regular: ['Gungsuh', 'AppleMyungjo'] },
  krFixedPitch('GulimChe', 'GulimChe'),
  krFixedPitch('\uad74\ub9bc\uccb4', 'GulimChe'),
  krFixedPitch('DotumChe', 'DotumChe'),
  krFixedPitch('\ub3cb\uc6c0\uccb4', 'DotumChe'),
  krFixedPitch('BatangChe', 'BatangChe', true),
  krFixedPitch('\ubc14\ud0d5\uccb4', 'BatangChe', true),
  { family: 'GungsuhChe', regular: ['GungsuhChe', 'Gungsuh', 'AppleMyungjo'] },
  { family: '\uad81\uc11c\uccb4', regular: ['GungsuhChe', 'Gungsuh', 'AppleMyungjo'] },

  {
    family: 'Cambria',
    regular: ['Cambria', 'Times New Roman', 'Georgia'],
    bold: ['Cambria Bold', ...TIMES_BOLD],
  },
  { family: 'Constantia', regular: ['Constantia', 'Georgia', 'Times New Roman'] },
  {
    family: 'Garamond',
    regular: ['Garamond', 'Times New Roman'],
    bold: ['Garamond Bold', ...TIMES_BOLD],
  },
  { family: 'Palatino Linotype', regular: ['Palatino Linotype', 'Palatino', 'Book Antiqua'] },
  { family: 'Book Antiqua', regular: ['Book Antiqua', 'Palatino'] },

  {
    family: 'Baskerville Old Face',
    regular: ['Baskerville Old Face', 'BaskOldFace', 'Baskerville', 'Times New Roman'],
    bold: ['Baskerville Bold', 'Baskerville-Bold'],
  },
  {
    family: 'Times New Roman',
    regular: ['Times New Roman', 'Times', 'Georgia'],
    bold: TIMES_BOLD,
  },
  { family: 'PT Serif', regular: ['PT Serif', 'Times New Roman', 'Georgia'] },

  {
    family: 'Playfair Display',
    regular: ['Playfair Display', 'Didot', 'Georgia'],
    bold: ['Playfair Display Bold', 'Didot Bold', 'Didot-Bold', 'Georgia Bold'],
  },
  {
    family: 'EB Garamond',
    regular: ['EB Garamond', 'Garamond', 'Times New Roman'],
    bold: ['EB Garamond Bold', 'Garamond Bold', ...TIMES_BOLD],
  },
  {
    family: 'Merriweather',
    regular: ['Merriweather', 'Georgia', 'Times New Roman'],
    bold: ['Merriweather Bold', 'Georgia Bold', ...TIMES_BOLD],
  },
  {
    family: 'Lora',
    regular: ['Lora', 'Georgia', 'Times New Roman'],
    bold: ['Lora Bold', 'Georgia Bold', ...TIMES_BOLD],
  },
  {
    family: 'Libre Baskerville',
    regular: ['Libre Baskerville', 'Baskerville', 'Times New Roman'],
    bold: ['Libre Baskerville Bold', 'Baskerville Bold', 'Baskerville-Bold', ...TIMES_BOLD],
  },
  {
    family: 'Gill Sans MT',
    regular: ['Gill Sans MT', 'GillSansMT', 'Gill Sans', 'GillSans'],
    bold: ['Gill Sans MT Bold', 'GillSansMT-Bold', 'Gill Sans Bold', 'GillSans-Bold'],
  },

  {
    family: 'Bahnschrift',
    regular: ['Helvetica Neue'],
    sizeAdjust: '96.7%',
    bold: ['Helvetica Neue Bold'],
    boldSizeAdjust: '92.7%',
    skipIfLocal: ['Bahnschrift'],
  },
  {
    family: 'Segoe UI',
    regular: ['Helvetica Neue'],
    sizeAdjust: '96.7%',
    bold: ['Helvetica Neue Bold'],
    boldSizeAdjust: '98.3%',
    skipIfLocal: ['Segoe UI', 'SegoeUI'],
    scopeToCanvas: true,
  },
  {
    family: 'Dosis',
    regular: CARLITO_SRC,
    sizeAdjust: '96.3%',
    bold: CARLITO_BOLD_SRC,
    boldSizeAdjust: '99.2%',
    skipIfLocal: ['Dosis', 'Dosis-Regular', 'Dosis Regular'],
  },
  {
    family: 'Aptos Narrow',
    regular: CARLITO_SRC,
    sizeAdjust: '96%',
    bold: CARLITO_BOLD_SRC,
    boldSizeAdjust: '96%',
    skipIfLocal: ['Aptos Narrow', 'AptosNarrow'],
  },

  {
    family: 'Avenir Next LT Pro',
    regular: ['AvenirNextLTPro-Regular', 'Helvetica Neue'],
    bold: ['AvenirNextLTPro-Bold', 'Helvetica Neue Bold'],
  },
  {
    family: 'Avenir Next LT Pro Demi',
    regular: ['AvenirNextLTPro-Demi', 'Helvetica Neue Bold'],
  },
  {
    family: 'Avenir Next LT Pro Light',
    regular: ['AvenirNextLTPro-Lt', 'Helvetica Neue'],
  },

  thaiAlias('Cordia New', ['Cordia New', 'CordiaNew'], CORDIA_METRICS),
  thaiAlias('CordiaUPC', ['CordiaUPC'], CORDIA_METRICS),
  thaiAlias('Angsana New', ['Angsana New', 'AngsanaNew'], ANGSANA_METRICS),
  thaiAlias('AngsanaUPC', ['AngsanaUPC'], ANGSANA_METRICS),
  thaiAlias('TH SarabunPSK', ['TH SarabunPSK', 'THSarabunPSK'], SARABUN_METRICS),
  thaiAlias('TH Sarabun New', ['TH Sarabun New', 'THSarabunNew'], SARABUN_METRICS),
]

const ALIASES_BY_FAMILY: ReadonlyMap<string, CellFontAlias> = new Map(
  CELL_FONT_ALIASES.map((alias) => [alias.family.toLowerCase(), alias]),
)
const ALIAS_FAMILY_NAMES: ReadonlySet<string> = new Set(ALIASES_BY_FAMILY.keys())

const checkedFonts = new Set<string>()

function registerFamiliesOf(font: string): void {
  if (checkedFonts.has(font)) return
  checkedFonts.add(font)
  void registerCellFontAliases(font.split(',').map(segmentFamily))
}

function patchFontSetter(proto: object): void {
  const desc = Object.getOwnPropertyDescriptor(proto, 'font')
  if (!desc?.set || !desc.configurable) return
  const nativeSet = desc.set
  Object.defineProperty(proto, 'font', {
    ...desc,
    set(value: string) {
      const font = String(value)
      registerFamiliesOf(font)
      nativeSet.call(this, withSansSerifFallback(rewriteScopedFamilies(font)))
    },
  })
}

export function installCanvasFontFallback(): void {
  patchFontSetter(CanvasRenderingContext2D.prototype)
  if (typeof OffscreenCanvasRenderingContext2D !== 'undefined')
    patchFontSetter(OffscreenCanvasRenderingContext2D.prototype)
}

const LATIN_RANGE = 'U+0-2CFF'

function faceSrc(items: readonly string[]): string {
  return items.map((n) => (n.includes('(') ? n : `local('${n}')`)).join(', ')
}

function genuineLocalExists(names: readonly string[]): Promise<boolean> {
  const probes = names.map((n) =>
    new FontFace('__neuprose-font-probe', `local('${n}')`).load().then(
      () => true,
      () => false,
    ),
  )
  return Promise.all(probes).then((hits) => hits.some(Boolean))
}

type FontFaceWidthDescriptors = FontFaceDescriptors & { sizeAdjust?: string | undefined }

function addFace(
  family: string,
  src: readonly string[],
  descriptors: FontFaceWidthDescriptors,
  loads: Promise<unknown>[],
): void {
  try {
    const face = new FontFace(family, faceSrc(src), { display: 'block', ...descriptors })
    document.fonts.add(face)
    loads.push(face.load().catch(() => {}))
  } catch {

  }
}

function registerAlias(alias: CellFontAlias, loads: Promise<unknown>[]): void {
  let family = alias.family
  if (alias.scopeToCanvas) {
    family = `__cell-scope ${alias.family}`
    canvasScopedFamilies.set(alias.family.toLowerCase(), family)
  }
  addFace(family, alias.regular, { weight: '400', sizeAdjust: alias.sizeAdjust }, loads)
  if (alias.bold)
    addFace(family, alias.bold, { weight: '700', sizeAdjust: alias.boldSizeAdjust }, loads)
  const latin = alias.latin
  if (!latin) return
  const unicodeRange = latin.unicodeRange ?? LATIN_RANGE
  addFace(
    family,
    latin.regular,
    { weight: '400', sizeAdjust: latin.sizeAdjust, unicodeRange },
    loads,
  )
  if (latin.bold)
    addFace(
      family,
      latin.bold,
      { weight: '700', sizeAdjust: latin.boldSizeAdjust, unicodeRange },
      loads,
    )
}

const registeredAliases = new Map<string, Promise<unknown>>()

export function registerCellFontAliases(families: Iterable<string>): Promise<unknown> {
  const all: Promise<unknown>[] = []
  for (const name of families) {
    const key = name.trim().replace(/^@/, '').toLowerCase()
    const alias = ALIASES_BY_FAMILY.get(key)
    if (!alias) continue
    const inFlight = registeredAliases.get(key)
    if (inFlight) {
      all.push(inFlight)
      continue
    }
    const loads: Promise<unknown>[] = []
    const gated: Promise<unknown>[] = []
    if (alias.skipIfLocal) {
      gated.push(
        genuineLocalExists(alias.skipIfLocal).then((genuine) => {
          const gatedLoads: Promise<unknown>[] = []
          if (genuine) {
            if (alias.whenGenuine)
              registerAlias({ family: alias.family, ...alias.whenGenuine }, gatedLoads)
          } else {
            substitutedFamilies.add(alias.family.toLowerCase())
            registerAlias(alias, gatedLoads)
          }
          return Promise.all(gatedLoads)
        }),
      )
    } else {
      registerAlias(alias, loads)
    }
    const load = Promise.all([...loads, ...gated])
    registeredAliases.set(key, load)
    all.push(load)
  }
  return Promise.all(all)
}

const CELL_FONT_LOAD_TIMEOUT_MS = 3000

export function untilCellFontsLoaded(loads: Promise<unknown>): Promise<unknown> {
  return Promise.race([
    loads,
    new Promise((resolve) => setTimeout(resolve, CELL_FONT_LOAD_TIMEOUT_MS)),
  ])
}

export function registerTextDingbatsFace(): Promise<unknown> {
  const loads: Promise<unknown>[] = []
  addFace(
    TEXT_DINGBATS_FAMILY,
    TEXT_DINGBATS_SOURCES,
    { weight: '400', unicodeRange: TEXT_DINGBATS_RANGE },
    loads,
  )
  return Promise.all(loads)
}

function addFamilies(families: Set<string>, value: string | undefined): void {
  for (const segment of value?.split(',') ?? []) {
    const family = segment
      .trim()
      .replace(/^["']|["']$/g, '')
      .trim()
    if (family) families.add(family)
  }
}

export function workbookFontFamilies(
  file: Pick<WorkbookFile, 'styles' | 'dxfStyles' | 'themeFonts' | 'normalFontName'>,
): Set<string> {
  const families = new Set<string>()
  for (const style of file.styles ?? []) addFamilies(families, style.fontFamily)
  for (const style of file.dxfStyles ?? []) addFamilies(families, style.fontFamily)
  const theme = file.themeFonts
  for (const family of [theme?.major, theme?.minor, theme?.minorEa, file.normalFontName])
    addFamilies(families, family)
  return families
}

export function richRunFamilies(
  cells: Iterable<{ rich?: readonly { family?: string | undefined }[] | undefined }>,
): Set<string> {
  const families = new Set<string>()
  for (const cell of cells) for (const run of cell.rich ?? []) addFamilies(families, run.family)
  return families
}
