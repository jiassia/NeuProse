import { formatNumber, type CustomNumberingLevel, type NumberingDef } from '@neuprose/docx-engine'
import { customLevelFromNumberingLevel } from '@neuprose/docx-engine'

export const TWIPS_PER_CM = 567

export function bulletPresetLevels(
  glyph: string,
  extra: Partial<CustomNumberingLevel> = {},
  extraLevel = 0,
): CustomNumberingLevel[] {
  const rotation = [glyph, '○', '■']
  return Array.from({ length: 9 }, (_, i) => ({
    numFmt: 'bullet',
    lvlText: rotation[(((i - extraLevel) % 3) + 3) % 3],
    indentLeft: 720 * (i + 1),
    hanging: 360,
    ...(i === extraLevel ? extra : {}),
  }))
}

export function numberPresetLevels(
  numFmt: string,
  pattern: string,
  extra: Partial<CustomNumberingLevel> = {},
  extraLevel = 0,
): CustomNumberingLevel[] {
  return Array.from({ length: 9 }, (_, i) => ({
    numFmt,
    lvlText: pattern.replace('%1', `%${i + 1}`),
    indentLeft: 720 * (i + 1),
    hanging: 360,
    ...(i === extraLevel ? extra : {}),
  }))
}

export const BULLET_LIBRARY = ['•', '○', '■', '◆', '➢', '✦']

export const NUMBER_LIBRARY: Array<{ numFmt: string; pattern: string }> = [
  { numFmt: 'decimal', pattern: '%1.' },
  { numFmt: 'decimal', pattern: '%1)' },
  { numFmt: 'upperRoman', pattern: '%1.' },
  { numFmt: 'upperLetter', pattern: '%1.' },
  { numFmt: 'lowerLetter', pattern: '%1)' },
  { numFmt: 'lowerRoman', pattern: '%1.' },
  { numFmt: 'chineseCountingThousand', pattern: '%1、' },
  { numFmt: 'decimalEnclosedCircle', pattern: '%1' },
]

const nine = (make: (i: number) => CustomNumberingLevel) =>
  Array.from({ length: 9 }, (_, i) => make(i))
const legal = (i: number) => `${Array.from({ length: i + 1 }, (_, k) => `%${k + 1}`).join('.')}.`
const HEADING_STYLES = Array.from({ length: 9 }, (_, i) => `Heading${i + 1}`)

export const MULTILEVEL_LIBRARY: CustomNumberingLevel[][] = [

  nine((i) => {
    const fmts = ['decimal', 'lowerLetter', 'lowerRoman']
    return { numFmt: fmts[i % 3], lvlText: `%${i + 1})`, indentLeft: 720 * (i + 1), hanging: 360 }
  }),

  nine((i) => ({ numFmt: 'decimal', lvlText: legal(i), indentLeft: 720 * (i + 1), hanging: 432 })),

  bulletPresetLevels('•'),

  nine((i) => {
    if (i === 0)
      return {
        numFmt: 'upperRoman',
        lvlText: 'Article %1.',
        indentLeft: 0,
        hanging: 0,
        suff: 'space',
      }
    if (i === 1)
      return {
        numFmt: 'decimalZero',
        lvlText: 'Section %1.%2',
        indentLeft: 0,
        hanging: 0,
        suff: 'space',
      }
    const fmts = [
      'lowerLetter',
      'lowerRoman',
      'decimal',
      'lowerLetter',
      'lowerRoman',
      'decimal',
      'lowerLetter',
    ]
    return { numFmt: fmts[i - 2], lvlText: `(%${i + 1})`, indentLeft: 720 * (i - 1), hanging: 360 }
  }),

  nine((i) => ({
    numFmt: 'decimal',
    lvlText: legal(i).slice(0, -1),
    indentLeft: 432 * (i + 1),
    hanging: 432 * (i + 1),
    pStyle: HEADING_STYLES[i],
  })),

  nine((i) => {
    const spec = [
      ['upperRoman', '%1.'],
      ['upperLetter', '%2.'],
      ['decimal', '%3.'],
      ['lowerLetter', '%4)'],
      ['decimal', '(%5)'],
      ['lowerLetter', '(%6)'],
      ['lowerRoman', '(%7)'],
      ['lowerLetter', '(%8)'],
      ['lowerRoman', '(%9)'],
    ][i]
    return { numFmt: spec[0], lvlText: spec[1], indentLeft: 720 * (i + 1), hanging: 360 }
  }),

  nine((i) =>
    i === 0
      ? {
          numFmt: 'decimal',
          lvlText: 'Chapter %1',
          indentLeft: 0,
          hanging: 0,
          suff: 'space',
          pStyle: 'Heading1',
        }
      : {
          numFmt: 'none',
          lvlText: '',
          indentLeft: 0,
          hanging: 0,
          suff: 'nothing',
          pStyle: HEADING_STYLES[i],
        },
  ),

  nine((i) => {
    if (i === 0)
      return { numFmt: 'chineseCountingThousand', lvlText: '%1、', indentLeft: 720, hanging: 425 }
    if (i === 1)
      return { numFmt: 'chineseCountingThousand', lvlText: '(%2)', indentLeft: 1440, hanging: 425 }
    return { numFmt: 'decimal', lvlText: `%${i + 1}.`, indentLeft: 720 * (i + 1), hanging: 360 }
  }),
]

export const LIST_NUM_FMTS = [
  'decimal',
  'decimalZero',
  'upperRoman',
  'lowerRoman',
  'upperLetter',
  'lowerLetter',
  'ordinal',
  'cardinalText',
  'ordinalText',
  'decimalEnclosedCircle',
  'decimalEnclosedParen',
  'decimalFullWidth',
  'chineseCounting',
  'chineseCountingThousand',
  'chineseLegalSimplified',
  'ideographTraditional',
  'ideographZodiac',
  'ideographLegalTraditional',
  'ideographEnclosedCircle',
  'japaneseCounting',
  'aiueoFullWidth',
  'irohaFullWidth',
  'koreanDigital',
  'ganada',
  'chosung',
  'russianLower',
  'russianUpper',
  'lowerGreek',
  'upperGreek',
  'none',
] as const

export type ListNumFmt = (typeof LIST_NUM_FMTS)[number]

export function numFmtSample(numFmt: string): string {
  if (numFmt === 'bullet') return '● ○ ■'
  if (numFmt === 'none') return '(none)'
  return `${[1, 2, 3].map((v) => formatNumber(v, numFmt)).join(', ')}, ...`
}

export function previewLevelText(levels: CustomNumberingLevel[], ilvl: number): string {
  const l = levels[ilvl]
  if (!l) return ''
  if (l.numFmt === 'bullet') return l.lvlText
  return l.lvlText.replace(/%(\d)/g, (_, n: string) =>
    formatNumber(
      levels[Number(n) - 1]?.start ?? 1,
      l.isLgl ? 'decimal' : (levels[Number(n) - 1]?.numFmt ?? 'decimal'),
    ),
  )
}

export type ListPresetKind = 'bullets' | 'numbers' | 'multi'

const RECENT_KEY: Record<ListPresetKind, string> = {
  bullets: 'aidocs.list.recent.bullets',
  numbers: 'aidocs.list.recent.numbers',
  multi: 'aidocs.list.recent.multi',
}
const RECENT_MAX = 6

export function recentListPresets(kind: ListPresetKind): CustomNumberingLevel[][] {
  try {
    const raw = localStorage.getItem(RECENT_KEY[kind])
    const parsed: unknown = raw ? JSON.parse(raw) : []
    return Array.isArray(parsed)
      ? parsed.filter((p): p is CustomNumberingLevel[] => Array.isArray(p) && p.length > 0)
      : []
  } catch {
    return []
  }
}

export function presetKey(levels: CustomNumberingLevel[]): string {
  return levels
    .slice(0, 3)
    .map(
      (l) =>
        `${l.numFmt}|${l.customFormat ?? ''}|${l.lvlText}|${l.picBulletId ?? ''}|${l.font ?? ''}`,
    )
    .join('/')
}

export function rememberListPreset(kind: ListPresetKind, levels: CustomNumberingLevel[]): void {
  const key = presetKey(levels)
  const next = [levels, ...recentListPresets(kind).filter((p) => presetKey(p) !== key)].slice(
    0,
    RECENT_MAX,
  )
  try {
    localStorage.setItem(RECENT_KEY[kind], JSON.stringify(next))
  } catch {

  }
}

export function documentListPresets(
  defs: Iterable<NumberingDef>,
): Record<ListPresetKind, CustomNumberingLevel[][]> {
  const out: Record<ListPresetKind, CustomNumberingLevel[][]> = {
    bullets: [],
    numbers: [],
    multi: [],
  }
  const seen: Record<ListPresetKind, Set<string>> = {
    bullets: new Set(),
    numbers: new Set(),
    multi: new Set(),
  }
  for (const def of defs) {
    const ilvls = Object.keys(def.levels)
      .map(Number)
      .sort((a, b) => a - b)
    if (ilvls.length === 0) continue
    const levels = ilvls.map((i) => {
      const l = customLevelFromNumberingLevel(def.levels[i])

      return l
    })
    const first = levels[0]
    const kind: ListPresetKind =
      first.numFmt === 'bullet'
        ? 'bullets'
        : levels.slice(1, 3).some((l) => /%[2-9]/.test(l.lvlText) && /%1/.test(l.lvlText))
          ? 'multi'
          : 'numbers'
    const key = presetKey(levels)
    if (seen[kind].has(key)) continue
    seen[kind].add(key)
    out[kind].push(levels)
  }
  return out
}
