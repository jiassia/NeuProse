import { JA_FACE_RE } from './face-info'
import {
  ARABIC_NAME_RE,
  MONO_FONT_RE,
  MONTSERRAT_FAMILY_RE,
  SEGOE_UI_TEXT_RE,
  TAMIL_FONT_RE,
} from '../font-name-patterns'

export const CJK_SERIF = 'Noto Serif CJK SC'
export const CJK_SANS = 'Noto Sans CJK SC'
export const BOX = 'Neuprose Box Drawing'
export const JA_SANS = ['Yu Gothic', 'Neuprose Hiragino Sans', 'Meiryo', 'Noto Sans JP']
export const JA_SERIF = [
  'Yu Mincho',
  'Neuprose Hiragino Mincho',
  'Neuprose MS Mincho',
  'Noto Serif JP',
]
export const KO_SANS = ['Malgun Gothic', 'Neuprose Sans KR', 'Apple SD Gothic Neo', 'Noto Sans KR']
export const KO_SERIF = [
  'Neuprose Batang',
  'Neuprose Serif KR',
  'Neuprose Myungjo',
  'Noto Serif KR',
]

const TC_SANS = ['Microsoft JhengHei', 'PingFang TC', 'Neuprose Heiti TC', 'Noto Sans TC']

const TC_SERIF = [
  'Neuprose MingLiU',
  'Neuprose Fullwidth TC',
  'Neuprose Songti TC',
  'Songti TC',
  'Noto Serif TC',
]
const SC_SANS = ['PingFang SC', 'Microsoft YaHei', CJK_SANS]
const SC_SERIF = ['Neuprose Songti SC', 'STSong', 'SimSun', CJK_SERIF]

export const cssChain = (...families: string[]): string =>
  [...new Set(families)].map((x) => `'${x.replace(/'/g, '')}'`).join(',')

export interface NameContext {

  font: string

  available: boolean

  bundled: boolean

  aliasFace: (font: string) => string | null

  arabicAlt: (nfkc: string) => string | null

  recurse: (font: string) => string
}

type Generic = 'serif' | 'sans-serif' | 'monospace'

interface ChainRule {
  id: string

  when: (f: string, head: string, nfkc: string, n: NameContext) => boolean
  chain: (f: string, head: string, nfkc: string, n: NameContext) => [string[], Generic] | string
}

const KO_NAME_RE =
  /[가-힣ᄀ-ᇿ\u3130-\u318f]|malgun|batang|gulim|dotum|gungsuh|myeongjo|myungjo|nanum|apple (sd )?gothic/i
const TC_NAME_RE =
  /jhenghei|p?mingliu|biaukai|dfkai|kaiu|\u6b63\u9ed1|\u7d30\u660e|\u6a19\u6977|\u860b\u65b9|-\u7e41|\u7e41\u9ad4|pingfang (tc|hk)|(heiti|songti|kaiti) tc/i

export const FACE_CHAIN_RULES: ChainRule[] = [

  {
    id: 'calibri',
    when: (f) => f.includes('calibri'),
    chain: () => [['Carlito GO', 'Calibri Arabic GO', CJK_SANS], 'sans-serif'],
  },

  {
    id: 'aptos',
    when: (f) => f.includes('aptos'),
    chain: (f) => {
      const alias = /mono|serif/.test(f)
        ? 'Carlito GO'
        : f.includes('display')
          ? 'Aptos Display GO'
          : f.includes('narrow')
            ? 'Aptos Narrow GO'
            : 'Aptos GO'
      return [[alias, 'Neuprose PUA Blank', CJK_SANS], 'sans-serif']
    },
  },

  {
    id: 'cambria-math',
    when: (f) => f.includes('cambria') && f.includes('math'),
    chain: () => [
      ['Cambria Math GO', 'STIX Two Math', 'Caladea', 'Liberation Serif', BOX, CJK_SERIF],
      'serif',
    ],
  },

  {
    id: 'math',
    when: (f) => /stix.*math|latin modern math/.test(f),
    chain: () => [['STIX Two Math', 'Caladea', 'Liberation Serif', BOX, CJK_SERIF], 'serif'],
  },
  {
    id: 'cambria',
    when: (f) => f.includes('cambria'),
    chain: () => [['Caladea', BOX, CJK_SERIF], 'serif'],
  },
  {
    id: 'times',
    when: (f) => f.includes('times'),
    chain: () => [['Liberation Serif', BOX, CJK_SERIF], 'serif'],
  },

  {
    id: 'reference-sans',
    when: (f) => f.includes('reference sans'),
    chain: () => [['MS Reference Sans Serif GO', 'Verdana', CJK_SANS], 'sans-serif'],
  },

  {
    id: 'merriweather',
    when: (f) => f.includes('merriweather') && !f.includes('sans'),
    chain: () => [['Merriweather GO', 'Georgia', BOX, CJK_SERIF], 'serif'],
  },

  {
    id: 'palatino',
    when: (f) => f.includes('palatino') || f.includes('book antiqua'),
    chain: () => [['Palatino Linotype', 'Palatino', 'Book Antiqua', BOX, CJK_SERIF], 'serif'],
  },

  {
    id: 'arial',
    when: (f) => f === 'arial' || f.startsWith('arial '),
    chain: () => [['Arial Arabic GO', 'Liberation Sans', CJK_SANS], 'sans-serif'],
  },

  {
    id: 'roboto',
    when: (_f, head) => /^roboto$/.test(head),
    chain: () => [['Roboto GO', CJK_SANS], 'sans-serif'],
  },

  {
    id: 'garamond',
    when: (_f, head) => /^garamond$/.test(head),
    chain: () => [['Garamond GO', BOX, CJK_SERIF], 'serif'],
  },

  {
    id: 'berlin-sans-demi',
    when: (f) => /berlin sans fb demi/.test(f),
    chain: () => [['Berlin Sans FB GO', CJK_SANS], 'sans-serif'],
  },

  {
    id: 'segoe-ui',
    when: (f) => SEGOE_UI_TEXT_RE.test(f),
    chain: () => [['Segoe UI GO', 'Noto Sans CJK GO', 'Neuprose PUA Blank'], 'sans-serif'],
  },

  {
    id: 'consolas',
    when: (f) => f.includes('consolas'),
    chain: () => [['Consolas GO', CJK_SANS], 'monospace'],
  },

  {
    id: 'century-gothic',
    when: (f) => f.includes('century gothic'),
    chain: () => [['Century Gothic GO', CJK_SANS], 'sans-serif'],
  },

  {
    id: 'lucida-handwriting',
    when: (f) => f.includes('lucida handwriting'),
    chain: () => [['Lucida Handwriting GO', CJK_SANS], 'sans-serif'],
  },
  {
    id: 'mono',
    when: (f) => MONO_FONT_RE.test(f),
    chain: () => [['Menlo', 'Courier New', 'Liberation Mono', CJK_SANS], 'monospace'],
  },

  {
    id: 'nunito',
    when: (f) => f.includes('nunito'),
    chain: () => [['Nunito Sans GO', CJK_SANS], 'sans-serif'],
  },

  {
    id: 'poppins',
    when: (f) => f.includes('poppins'),
    chain: () => [['Neuprose Poppins', CJK_SANS], 'sans-serif'],
  },

  {
    id: 'dm-sans',
    when: (f) => f.includes('dm sans'),
    chain: () => [['Neuprose DM Sans', CJK_SANS], 'sans-serif'],
  },

  {
    id: 'montserrat',
    when: (f) => MONTSERRAT_FAMILY_RE.test(f),
    chain: () => [['Montserrat GO', CJK_SANS], 'sans-serif'],
  },

  {
    id: 'new-tai-lue',
    when: (f) => f.includes('new tai lue'),
    chain: () => [['Segoe UI', 'Helvetica', 'Liberation Sans', CJK_SANS], 'sans-serif'],
  },

  {
    id: 'zhongsong',
    when: (f) => f.includes('\u4e2d\u5b8b') || f.includes('zhongsong'),
    chain: () => [['STZhongsong', 'Songti SC', 'STSong', 'SimSun', CJK_SERIF], 'serif'],
  },

  {
    id: 'simsun',
    when: (f) => /simsun|\u5b8b\u4f53|nsimsun/.test(f),
    chain: () => [
      ['Neuprose SimSun Latin', 'Neuprose Songti SC', 'STSong', 'SimSun', CJK_SERIF],
      'serif',
    ],
  },
  {
    id: 'simhei',
    when: (f) =>
      f.includes('simhei') ||
      f.includes('\u9ed1\u4f53') ||
      f.includes('\u7ec6\u9ed1') ||
      f.includes('xihei'),
    chain: () => [['Heiti SC', 'STHeiti', 'SimHei', 'PingFang SC', CJK_SANS], 'sans-serif'],
  },
  {
    id: 'yahei',
    when: (f) => f.includes('yahei') || f.includes('\u96c5\u9ed1'),
    chain: () => [['Microsoft YaHei', 'PingFang SC', CJK_SANS], 'sans-serif'],
  },
  {
    id: 'dengxian',
    when: (f) => f.includes('\u7b49\u7ebf') || f.includes('dengxian'),
    chain: () => [
      ['DengXian GO', 'DengXian', 'PingFang SC', 'Microsoft YaHei', CJK_SANS],
      'sans-serif',
    ],
  },
  {
    id: 'fangsong',
    when: (f) => f.includes('fangsong') || f.includes('\u4eff\u5b8b'),
    chain: () => [['STFangsong', 'FangSong', CJK_SERIF], 'serif'],
  },
  {
    id: 'kaiti',
    when: (f) => f.includes('kaiti') || f.includes('\u6977\u4f53'),
    chain: () => [['STKaiti', 'Kaiti SC', 'KaiTi', CJK_SERIF], 'serif'],
  },
  {
    id: 'lisu',
    when: (f) => f.includes('\u96b6\u4e66') || f.includes('lisu'),
    chain: () => [['Baoli SC', 'LiSu', CJK_SERIF], 'serif'],
  },

  {
    id: 'arabic',
    when: (_f, _h, nfkc) => ARABIC_NAME_RE.test(nfkc),
    chain: (_f, _h, nfkc, n) => {
      const alt = n.arabicAlt(nfkc)
      if (alt) return n.recurse(alt)

      if (/\bdubai\b/i.test(nfkc) && !n.bundled && !n.available)
        return [['Dubai GO', 'Arial', 'Liberation Sans', CJK_SANS], 'sans-serif']

      const sans = /kufi|sans|dubai|segoe/i.test(nfkc) && !n.bundled && n.available

      const compact = /\b(traditional|simplified) arabic\b/i.exec(nfkc)?.[1].toLowerCase()

      const sakkal = /\bsakkal majalla\b/i.test(nfkc)

      const scaled = /^noto (naskh|sans) arabic$/i.test(nfkc.trim())

      const missingSerif = !sans && !compact && !scaled && !sakkal && !n.available
      const latinHead = missingSerif ? ['Times New Roman', 'Liberation Serif'] : []
      const fams = sans
        ? [scaled ? 'Noto Sans Arabic W' : 'Noto Sans Arabic', 'Geeza Pro']
        : [
            ...latinHead,

            ...(missingSerif
              ? ['Naskh Digits GO', 'Noto Naskh Arabic TNR']
              : sakkal
                ? ['Sakkal Majalla GO', 'Sakkal Majalla Latin GO']
                : compact
                  ? [
                      compact === 'traditional' ? 'Noto Naskh Arabic TA' : 'Noto Naskh Arabic SA',

                      'Times Punct GO',
                    ]
                  : [scaled ? 'Noto Naskh Arabic W' : 'Noto Naskh Arabic']),
            'Geeza Pro',
            'Al Bayan',
          ]
      return `${cssChain(...(scaled ? [] : [n.font]), ...fams)},${sans ? 'sans-serif' : 'serif'}`
    },
  },

  {
    id: 'noto-cjk-variant',
    when: (_f, _h, nfkc) =>
      /^(?:noto|source han) (sans|serif)(?: cjk)? ?(jp|kr|k|tc|tw|hk|sc|cn)\b/i.test(nfkc),
    chain: (_f, _h, nfkc) => {
      const m = /^(?:noto|source han) (sans|serif)(?: cjk)? ?(jp|kr|k|tc|tw|hk|sc|cn)\b/i.exec(
        nfkc,
      )!
      const region = m[2].toLowerCase()
      const serif = /serif/i.test(m[1])
      const fams =
        region === 'jp'
          ? serif
            ? JA_SERIF
            : JA_SANS
          : region === 'kr' || region === 'k'
            ? serif
              ? KO_SERIF
              : KO_SANS
            : region === 'sc' || region === 'cn'
              ? serif
                ? SC_SERIF
                : SC_SANS
              : serif
                ? TC_SERIF
                : TC_SANS
      return [fams, serif ? 'serif' : 'sans-serif']
    },
  },
  {
    id: 'japanese',
    when: (_f, _h, nfkc) => JA_FACE_RE.test(nfkc),
    chain: (_f, _h, nfkc, n) => {
      const serif = /mincho|\u660e\u671d/i.test(nfkc)

      if (/meiryo|\u30e1\u30a4\u30ea\u30aa/i.test(nfkc)) {
        const alias = /(meiryo|\u30e1\u30a4\u30ea\u30aa) ?ui/i.test(nfkc)
          ? 'Meiryo UI GO'
          : 'Meiryo GO'
        return [[alias, ...JA_SANS], 'sans-serif']
      }

      const msGothic = /^ms (ui )?(p)?(gothic|\u30b4\u30b7\u30c3\u30af)$/i.exec(nfkc.trim())
      const msMincho = /^ms (mincho|\u660e\u671d)$/i.test(nfkc.trim())
      const msAlias = msMincho
        ? ['MS Mincho GO']
        : !msGothic
          ? []
          : msGothic[1]
            ? ['MS UI Gothic GO', 'MS UI Gothic JA GO']
            : msGothic[2]
              ? ['MS PGothic GO', 'MS PGothic JA GO']
              : ['MS Gothic GO']

      const yu =
        /^(?:yu (?:mincho|gothic)|\u6e38(?:\u660e\u671d|\u30b4\u30b7\u30c3\u30af))(?: (light|regular|medium|bold|demibold))?$/i.exec(
          nfkc.trim(),
        )
      const yuLight = yu?.[1]?.toLowerCase() === 'light'
      const yuAlias =
        yu && !n.available
          ? serif
            ? [yuLight ? 'Yu Mincho Light GO' : 'Yu Mincho GO', 'Yu Mincho Serif GO']
            : [yuLight ? 'Yu Gothic Light GO' : 'Yu Gothic GO', 'Yu Gothic Sans GO']
          : []
      return [
        [...msAlias, ...yuAlias, ...(serif ? JA_SERIF : JA_SANS)],
        serif ? 'serif' : 'sans-serif',
      ]
    },
  },
  {
    id: 'korean',
    when: (_f, _h, nfkc) => KO_NAME_RE.test(nfkc),
    chain: (_f, _h, nfkc) => {

      // ASCII rides the bundled Che face, hangul falls through to the KR chains (GungsuhChe keeps the calligraphic GungSeo hangul)
      if (/(?:batang|gulim|dotum|gungsuh) ?che\b|(?:바탕|굴림|돋움|궁서)체/i.test(nfkc)) {
        const cheGungsuh = /gungsuh|궁서/i.test(nfkc)
        const cheSerif = cheGungsuh || /batang|바탕/i.test(nfkc)
        return [
          [
            'Neuprose Che Latin KR',
            ...(cheGungsuh ? ['GungSeo'] : []),
            ...(cheSerif ? KO_SERIF : KO_SANS),
          ],
          cheSerif ? 'serif' : 'sans-serif',
        ]
      }

      // falls through to the calligraphic GungSeo, then the serif KR chain
      if (/gungsuh|궁서/i.test(nfkc)) return [['Courier New', 'GungSeo', ...KO_SERIF], 'serif']
      const serif = /batang|바탕|myeongjo|myungjo|명조|gungsuh|궁서/i.test(nfkc)
      return [serif ? KO_SERIF : KO_SANS, serif ? 'serif' : 'sans-serif']
    },
  },

  {
    id: 'dfkai',
    when: (f) => /\u6a19\u6977|dfkai/.test(f),
    chain: () => [
      ['Microsoft YaHei', 'Neuprose YaHei Latin', 'PingFang SC', CJK_SANS],
      'sans-serif',
    ],
  },
  {
    id: 'traditional-chinese',
    when: (_f, _h, nfkc) => TC_NAME_RE.test(nfkc),
    chain: (_f, _h, nfkc, n) => {
      const serif =
        /mingliu|\u7d30\u660e|\u6a19\u6977|biaukai|dfkai|kaiu|songti|kaiti|\u5b8b/i.test(nfkc)
      const alias = serif ? n.aliasFace(n.font) : null
      return [
        [...(alias ? [alias] : []), ...(serif ? TC_SERIF : TC_SANS)],
        serif ? 'serif' : 'sans-serif',
      ]
    },
  },

  {
    id: 'ethiopic',
    when: (_f, _h, nfkc) => /nyala|ebrima|abyssinica|ethiopic/i.test(nfkc),
    chain: () => [['Neuprose Ethiopic'], 'sans-serif'],
  },

  {
    id: 'nirmala',
    when: (_f, _h, nfkc) => /nirmala/i.test(nfkc),
    chain: () => [['Neuprose Bengali', 'Kohinoor Bangla', 'Bangla Sangam MN'], 'sans-serif'],
  },

  {
    id: 'latha',
    when: (_f, _h, nfkc) => /latha/i.test(nfkc),
    chain: () => [['Neuprose Tamil', 'InaiMathi', 'Tamil MN', 'Tamil Sangam MN'], 'sans-serif'],
  },
  {
    id: 'tamil',
    when: (_f, _h, nfkc) => TAMIL_FONT_RE.test(nfkc),
    chain: () => [['Vijaya', 'InaiMathi', 'Tamil Sangam MN', 'Tamil MN'], 'sans-serif'],
  },
]

export function namedFaceChain(n: NameContext): { id: string; css: string } | null {
  const f = n.font.toLowerCase()
  const head = f.split(',')[0].replace(/['"]/g, '').trim()
  const nfkc = n.font.normalize('NFKC')
  for (const rule of FACE_CHAIN_RULES) {
    if (!rule.when(f, head, nfkc, n)) continue
    const out = rule.chain(f, head, nfkc, n)
    if (typeof out === 'string') return { id: rule.id, css: out }
    const [fams, generic] = out
    return { id: rule.id, css: `${cssChain(n.font, ...fams)},${generic}` }
  }
  return null
}
