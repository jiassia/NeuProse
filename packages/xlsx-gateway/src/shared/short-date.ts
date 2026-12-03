export const DEFAULT_SHORT_DATE = 'm/d/yyyy'

const PART_TOKENS: Record<string, ((value: string) => string) | undefined> = {
  year: (value) => (value.length === 2 ? 'yy' : 'yyyy'),
  month: (value) => (value.startsWith('0') ? 'mm' : 'm'),
  day: (value) => (value.startsWith('0') ? 'dd' : 'd'),
}

export function shortDatePatternForSystemLocale(systemLocale: string): string {
  try {
    const region = new Intl.Locale(systemLocale).region ?? 'US'

    const language = new Intl.Locale('und', { region }).maximize().language
    const parts = new Intl.DateTimeFormat(`${language}-${region}`, {
      calendar: 'gregory',
      year: 'numeric',
      month: 'numeric',
      day: 'numeric',
    }).formatToParts(new Date(2016, 2, 9))
    const pattern = parts
      .map((part) => PART_TOKENS[part.type]?.(part.value) ?? part.value.replace(/[^./\- ,]/g, ''))
      .join('')
    return /^(?=.*y)(?=.*m)(?=.*d)[ymd./\- ,]+$/.test(pattern) ? pattern : DEFAULT_SHORT_DATE
  } catch {
    return DEFAULT_SHORT_DATE
  }
}

let systemShortDate = DEFAULT_SHORT_DATE

export function setSystemShortDate(pattern: string): void {
  systemShortDate = pattern
}

export function getSystemShortDate(): string {
  return systemShortDate
}

export function shortDateNumFmtId(pattern: string): number | undefined {
  const shortDate = getSystemShortDate()
  if (pattern === shortDate) return 14

  if (pattern === `${shortDate} hh:mm` || pattern === `${shortDate} h:mm`) return 22
  return undefined
}
