export const SUBSET_PREFIX = /^[A-Z]{6}\+/

const STYLE_WORD =
  /^(regular|bold|italic|oblique|light|medium|semibold|demibold|extrabold|ultrabold|black|heavy|thin|extralight|ultralight|book|roman|normal|plain|w\d+|reg|bd|blk|lt|md|it|ital|obl|demi)$/i

const FOUNDRY_TAG = /^(MT|PS|PSMT)$/

const splitCamel = (s: string): string => s.replace(/([a-z0-9])([A-Z])/g, '$1 $2')

const COMPOUND_FIXUPS: Array<[RegExp, string]> = [[/\bPing Fang\b/g, 'PingFang']]

const VERBATIM_FAMILY_PS_NAMES = new Set([

  'DFKai-SB',
  'KaiU',
  'PMingLiU',
  'PMingLiU-ExtB',
  'MingLiU',
  'MingLiU-ExtB',
  'MingLiU_HKSCS',

  'SimSun',
  'SimSun-ExtB',
  'NSimSun',
  'SimHei',
  'FangSong',
  'FangSong_GB2312',
  'KaiTi',
  'KaiTi_GB2312',
  'DengXian',
  'YouYuan',
  'LiSu',
])

const segmentTokens = (segment: string): string[] =>
  splitCamel(segment)
    .split(' ')
    .filter((t) => t.length > 0 && !FOUNDRY_TAG.test(t))

const BOLD_STYLE = /^(bold|semibold|demibold|extrabold|ultrabold|black|heavy|demi|bd|blk)$/i
const REGULAR_STYLE =
  /^(regular|roman|normal|book|plain|light|thin|extralight|ultralight|medium|reg|lt|md)$/i
const ITALIC_STYLE = /^(italic|oblique|ital|it|obl)$/i

export type PsNameWeight = 'bold' | 'regular' | null

const suffixTokensOf = (psName: string): string[] => {
  const [, ...suffixes] = psName.replace(SUBSET_PREFIX, '').trim().split(/[-,]/)
  return suffixes.flatMap((seg) => splitCamel(seg).split(/[\s.]/)).filter((t) => t.length > 0)
}

export function weightFromPsName(psName: string): PsNameWeight {
  const tokens = suffixTokensOf(psName)
  if (tokens.some((t) => BOLD_STYLE.test(t))) return 'bold'
  const base = psName.replace(SUBSET_PREFIX, '').trim().split(/[-,]/)[0] ?? ''
  const baseTokens = splitCamel(base).split(' ')
  const lastBase = baseTokens[baseTokens.length - 1] ?? ''
  if (baseTokens.length > 1 && BOLD_STYLE.test(lastBase)) return 'bold'
  if (tokens.some((t) => REGULAR_STYLE.test(t))) return 'regular'
  return null
}

export function italicFromPsName(psName: string): boolean {
  return suffixTokensOf(psName).some((t) => ITALIC_STYLE.test(t))
}

export function stripTrailingStyleWords(family: string): string {
  const tokens = family.trim().split(/\s+/)
  while (tokens.length > 1 && STYLE_WORD.test(tokens[tokens.length - 1]!)) tokens.pop()
  return tokens.join(' ')
}

export function familyFromPsName(psName: string): string {
  const name = psName.replace(SUBSET_PREFIX, '').trim()
  if (!name || name.includes(' ')) return name

  if (name === 'DFKaiShu-SB-Estd-BF') return 'DFKai-SB'

  if (VERBATIM_FAMILY_PS_NAMES.has(name)) return name

  const [base = '', ...suffixes] = name.split(/[-,]/)
  const kept = suffixes.filter((seg) => {
    const tokens = segmentTokens(seg)
    return tokens.length > 0 && !tokens.every((t) => STYLE_WORD.test(t))
  })
  let family = [base, ...kept].flatMap(segmentTokens).join(' ')
  for (const [pattern, replacement] of COMPOUND_FIXUPS) {
    family = family.replace(pattern, replacement)
  }
  return family
}
