import type { Lang } from '@neuprose/i18n'
import {
  CJK_FAMILY_ALIASES,
  JAPANESE_FAMILIES,
  KOREAN_FAMILIES,
  SIMPLIFIED_CJK_FAMILIES,
  TRADITIONAL_CJK_FAMILIES,
} from '@neuprose/i18n'

const LATIN = [
  'Aptos',
  'Calibri',
  'Calibri Light',
  'Arial',
  'Times New Roman',
  'Georgia',
  'Verdana',
  'Tahoma',
  'Cambria',
  'Garamond',
  'Trebuchet MS',
  'Segoe UI',
  'Courier New',
  'Impact',
]

export const BUILTIN_FONT_FAMILIES: readonly string[] = [
  ...LATIN,
  ...SIMPLIFIED_CJK_FAMILIES,
  ...JAPANESE_FAMILIES,
  ...KOREAN_FAMILIES,
  ...TRADITIONAL_CJK_FAMILIES,
]

export function fontFamiliesFor(lang: Lang): readonly string[] {
  switch (lang) {
    case 'zh':
      return [
        ...SIMPLIFIED_CJK_FAMILIES,
        ...LATIN,
        ...JAPANESE_FAMILIES,
        ...KOREAN_FAMILIES,
        ...TRADITIONAL_CJK_FAMILIES,
      ]
    case 'zh-TW':
      return [
        ...TRADITIONAL_CJK_FAMILIES,
        ...LATIN,
        ...SIMPLIFIED_CJK_FAMILIES,
        ...JAPANESE_FAMILIES,
        ...KOREAN_FAMILIES,
      ]
    case 'ja':
      return [
        ...JAPANESE_FAMILIES,
        ...LATIN,
        ...SIMPLIFIED_CJK_FAMILIES,
        ...KOREAN_FAMILIES,
        ...TRADITIONAL_CJK_FAMILIES,
      ]
    case 'ko':
      return [
        ...KOREAN_FAMILIES,
        ...LATIN,
        ...JAPANESE_FAMILIES,
        ...SIMPLIFIED_CJK_FAMILIES,
        ...TRADITIONAL_CJK_FAMILIES,
      ]
    default:
      return [
        ...LATIN,
        ...JAPANESE_FAMILIES,
        ...SIMPLIFIED_CJK_FAMILIES,
        ...KOREAN_FAMILIES,
        ...TRADITIONAL_CJK_FAMILIES,
      ]
  }
}

const FAMILY_SPELLINGS: ReadonlyMap<string, readonly string[]> = (() => {
  const map = new Map<string, string[]>()
  for (const [key, aliases] of Object.entries(CJK_FAMILY_ALIASES)) {
    const group = [key, ...aliases]
    for (const a of group) {
      const list = map.get(a)
      if (list) {
        for (const b of group) if (b !== a && !list.includes(b)) list.push(b)
      } else {
        map.set(
          a,
          group.filter((b) => b !== a),
        )
      }
    }
  }
  return map
})()

function familySpellings(family: string): readonly string[] {
  return [family, ...(FAMILY_SPELLINGS.get(family) ?? [])]
}

function isPresent(family: string, known: ReadonlySet<string>): boolean {
  return familySpellings(family).some((spelling) => known.has(spelling))
}

export function partitionFontFamilies(
  candidates: readonly string[],
  systemFamilies: readonly string[],
  knownAvailable: readonly string[] = [],
): { builtin: readonly string[]; system: readonly string[] } {

  if (systemFamilies.length === 0) return { builtin: [...candidates], system: [] }
  const known = new Set(systemFamilies)
  for (const f of knownAvailable) known.add(f)
  return {
    builtin: candidates.filter((f) => isPresent(f, known)),
    system: systemFamiliesBesidesCandidates(candidates, systemFamilies),
  }
}

export function systemFamiliesBesidesCandidates(
  candidates: readonly string[],
  systemFamilies: readonly string[],
): readonly string[] {
  const candidateSet = new Set(candidates)
  return systemFamilies.filter((f) => !candidateSet.has(f))
}
