export const BUILTIN_NUM_FMTS: Record<string, number> = {
  General: 0,
  '#,##0': 3,
  '#,##0.00': 4,
  '0%': 9,
  '0.00%': 10,
}

export interface ParsedNumber {
  kind: 'number'
  value: number

  numFmt: string
}

export interface ParsedText {
  kind: 'text'
  text: string
}

export type ParsedCell = ParsedNumber | ParsedText

const PLAIN_NUMBER = /^-?(0|[1-9][0-9]*)(\.[0-9]+)?([eE][+-]?[0-9]+)?$/

const GROUPED_NUMBER = /^-?[1-9][0-9]{0,2}(,[0-9]{3})+(\.[0-9]+)?$/

const CURRENCY_PREFIX = /^(-?)([$¥￥€£])\s?(-?[0-9.,]+)$/

const CURRENCY_SUFFIX = /^(-?[0-9.,]+)\s?(元|€|\$)$/

const PERCENT = /^(-?[0-9.,]+)\s?%$/

const MAX_INTEGER_DIGITS = 15

const CURRENCY_FMT: Record<string, { int: string; dec: string }> = {
  $: { int: '"$"#,##0', dec: '"$"#,##0.00' },
  '¥': { int: '"¥"#,##0', dec: '"¥"#,##0.00' },
  '€': { int: '"€"#,##0', dec: '"€"#,##0.00' },
  '£': { int: '"£"#,##0', dec: '"£"#,##0.00' },
  元: { int: '#,##0"元"', dec: '#,##0.00"元"' },
}

function decimalDigits(text: string): number {
  const dot = text.indexOf('.')
  return dot < 0 ? 0 : text.length - dot - 1
}

function significantIntegerDigits(text: string): number {
  return text.replace(/[-,.]/g, '').replace(/^0+/, '').length
}

/**
 * the bare numeric part: plain or comma-grouped decimal. Returns null for
 * anything else — leading zeros, misplaced groups, dates, exponents-with-
 * commas all fall through to text.
 */
function parseBareNumber(text: string): { value: number; grouped: boolean } | null {
  if (PLAIN_NUMBER.test(text)) {

    if (!text.includes('.') && !/[eE]/.test(text)) {
      if (significantIntegerDigits(text) > MAX_INTEGER_DIGITS) return null
    }
    const value = Number(text)
    return Number.isFinite(value) ? { value, grouped: false } : null
  }
  if (GROUPED_NUMBER.test(text)) {
    if (!text.includes('.')) {
      if (significantIntegerDigits(text) > MAX_INTEGER_DIGITS) return null
    }
    const value = Number(text.replaceAll(',', ''))
    return Number.isFinite(value) ? { value, grouped: true } : null
  }
  return null
}

function percentFmt(digits: number): string {
  return digits === 0 ? '0%' : `0.${'0'.repeat(digits)}%`
}

export function parseCellValue(raw: string): ParsedCell {
  const text = raw.trim()
  const asText: ParsedText = { kind: 'text', text: raw }
  if (text === '') return asText

  const bare = parseBareNumber(text)
  if (bare) {

    const dec = /\.([0-9]*0)$/.exec(text)
    return {
      kind: 'number',
      value: bare.value,
      numFmt: bare.grouped
        ? text.includes('.')
          ? '#,##0.00'
          : '#,##0'
        : dec
          ? `0.${'0'.repeat(dec[1]!.length)}`
          : 'General',
    }
  }

  const percent = PERCENT.exec(text)
  if (percent) {
    const num = parseBareNumber(percent[1]!)
    if (num) {

      const digits = Math.min(decimalDigits(percent[1]!) + 2, 100)
      return {
        kind: 'number',
        value: Number((num.value / 100).toFixed(digits)),
        numFmt: percentFmt(decimalDigits(percent[1]!)),
      }
    }
    return asText
  }

  const prefix = CURRENCY_PREFIX.exec(text)
  if (prefix) {

    if (prefix[1] === '-' && prefix[3]!.startsWith('-')) return asText
    const num = parseBareNumber(prefix[3]!)
    if (num) {
      const fmt = CURRENCY_FMT[prefix[2] === '￥' ? '¥' : prefix[2]!]!
      return {
        kind: 'number',
        value: prefix[1] === '-' ? -num.value : num.value,
        numFmt: decimalDigits(prefix[3]!) > 0 ? fmt.dec : fmt.int,
      }
    }
    return asText
  }

  const suffix = CURRENCY_SUFFIX.exec(text)
  if (suffix) {
    const num = parseBareNumber(suffix[1]!)
    if (num) {
      const fmt = CURRENCY_FMT[suffix[2]!]!
      return {
        kind: 'number',
        value: num.value,
        numFmt: decimalDigits(suffix[1]!) > 0 ? fmt.dec : fmt.int,
      }
    }
    return asText
  }

  return asText
}
