export type SpecialIndent = 'none' | 'firstLine' | 'hanging'

export type SpecialByUnit = 'cm' | 'chars'

export interface SpecialState {
  special: SpecialIndent

  by: number

  unit?: SpecialByUnit
}

export const DEFAULT_SPECIAL_BY = 720

export const DEFAULT_SPECIAL_BY_CHARS = 200

export function specialFromFirstLine(firstLine: unknown, firstLineChars?: unknown): SpecialState {
  const chars = Number(firstLineChars)
  if (Number.isFinite(chars) && chars > 0) return { special: 'firstLine', by: chars, unit: 'chars' }
  const v = Number(firstLine) || 0
  if (v > 0) return { special: 'firstLine', by: v }
  if (v < 0) return { special: 'hanging', by: -v }
  return { special: 'none', by: 0 }
}

export function firstLineFromSpecial({ special, by }: SpecialState): number | null {
  if (special === 'none' || !(by > 0)) return null
  return special === 'hanging' ? -by : by
}

export function specialIndentAttrs(
  { special, by, unit }: SpecialState,
  charUnitTwips: number,
): { indentFirstLine: number | null; indentFirstLineChars: number | null } {
  if (special === 'none' || !(by > 0)) return { indentFirstLine: null, indentFirstLineChars: null }
  if (special === 'hanging') return { indentFirstLine: -by, indentFirstLineChars: null }
  if (unit === 'chars')
    return { indentFirstLineChars: by, indentFirstLine: Math.round((by / 100) * charUnitTwips) }
  return { indentFirstLine: by, indentFirstLineChars: null }
}

export function pickSpecial(prev: SpecialState, special: SpecialIndent): SpecialState {
  if (special === 'none') return { special, by: 0 }
  if (special === 'hanging') {
    if (prev.unit === 'chars') return { special, by: DEFAULT_SPECIAL_BY }
    return { special, by: prev.by > 0 ? prev.by : DEFAULT_SPECIAL_BY }
  }
  const seeded = prev.unit === 'chars' ? DEFAULT_SPECIAL_BY_CHARS : DEFAULT_SPECIAL_BY
  return {
    special,
    by: prev.by > 0 ? prev.by : seeded,
    ...(prev.unit === 'chars' ? { unit: 'chars' as const } : {}),
  }
}

export function pickByUnit(prev: SpecialState, unit: SpecialByUnit): SpecialState {
  if (unit === 'chars')
    return { special: prev.special, by: DEFAULT_SPECIAL_BY_CHARS, unit: 'chars' }
  return { special: prev.special, by: DEFAULT_SPECIAL_BY }
}
