import { decodeSymbolText, isSymbolFont, toSymbolPua } from './symbol-fonts'
import type { NumberingDef, NumberingLevel } from './types'

const BULLET_GLYPHS: Record<string, string> = {
  '': '•',
  '': '▪',
  '': '➢',
  '': '❖',
  '': '✓',
  o: '◦',
}

const DEFAULT_BULLETS = ['•', '◦', '▪', '•', '◦', '▪', '•', '◦', '▪']

function toLetters(rawValue: number): string {

  const value = Math.max(1, rawValue)
  const n = ((value - 1) % 26) + 1
  const repeat = Math.floor((value - 1) / 26) + 1
  return String.fromCharCode(64 + n).repeat(repeat)
}

function toGreek(value: number, base: number): string {
  if (value < 1) return String(value)

  const n = ((value - 1) % 24) + 1
  const repeat = Math.floor((value - 1) / 24) + 1

  return String.fromCharCode(base + n - 1 + (n >= 18 ? 1 : 0)).repeat(repeat)
}

const ROMAN: Array<[number, string]> = [
  [1000, 'M'],
  [900, 'CM'],
  [500, 'D'],
  [400, 'CD'],
  [100, 'C'],
  [90, 'XC'],
  [50, 'L'],
  [40, 'XL'],
  [10, 'X'],
  [9, 'IX'],
  [5, 'V'],
  [4, 'IV'],
  [1, 'I'],
]

function toRoman(value: number): string {
  let n = Math.max(1, value)
  let out = ''
  for (const [v, s] of ROMAN) {
    while (n >= v) {
      out += s
      n -= v
    }
  }
  return out
}

const CN_DIGITS = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九']
const CN_UNITS = ['', '\u5341', '\u767e', '\u5343']
const CN_LEGAL_SIMPLIFIED = [
  '\u96f6',
  '\u58f9',
  '\u8d30',
  '\u53c1',
  '\u8086',
  '\u4f0d',
  '\u9646',
  '\u67d2',
  '\u634c',
  '\u7396',
]
const CN_LEGAL_TRADITIONAL = [
  '\u96f6',
  '\u58f9',
  '\u8cb3',
  '\u53c3',
  '\u8086',
  '\u4f0d',
  '\u9678',
  '\u67d2',
  '\u634c',
  '\u7396',
]
const CN_LEGAL_UNITS = ['', '\u62fe', '\u4f70', '\u4edf']

function toCjkCounting(
  value: number,
  digits: string[],
  units: string[],
  dropLeadingOne: boolean,
): string {
  if (value <= 0 || value > 9999) return String(value)
  if (value < 10) return digits[value]
  const zero = digits[0]
  const parts = String(value).split('').map(Number)
  let out = ''
  for (let i = 0; i < parts.length; i++) {
    const d = parts[i]
    const unit = units[parts.length - 1 - i]
    if (d === 0) {
      if (!out.endsWith(zero) && i < parts.length - 1) out += zero
    } else {
      out += digits[d] + unit
    }
  }
  out = out.replace(new RegExp(`${zero}+$`), '')

  return dropLeadingOne ? out.replace(new RegExp(`^${digits[1]}${units[1]}`), units[1]) : out
}

function toChinese(value: number): string {
  return toCjkCounting(value, CN_DIGITS, CN_UNITS, true)
}

function digitWise(value: number, digits: string): string {
  if (value < 0) return String(value)
  const table = Array.from(digits)
  return String(value)
    .split('')
    .map((d) => table[Number(d)])
    .join('')
}

function fromAlphabet(value: number, alphabet: string, fallback = String(value)): string {
  const letters = Array.from(alphabet)
  return value >= 1 && value <= letters.length ? letters[value - 1] : fallback
}

function enclosed(value: number, base: number, count = 20): string {
  return value >= 1 && value <= count ? String.fromCodePoint(base + value - 1) : String(value)
}

const FW_DIGITS = '０１２３４５６７８９'
const IDEOGRAPH_DIGITS = '\u3007\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d'
const AIUEO_FW =
  'アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン'
const AIUEO_HW = 'ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ'
const IROHA_FW =
  'イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセス'
const GANADA = '가나다라마바사아자차카타파하'
const CHOSUNG = 'ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ'
const RUSSIAN_LOWER = 'абвгдежзиклмнопрстуфхцчшщэюя'
const HEAVENLY_STEMS = '\u7532\u4e59\u4e19\u4e01\u620a\u5df1\u5e9a\u8f9b\u58ec\u7678'
const EARTHLY_BRANCHES = '\u5b50\u4e11\u5bc5\u536f\u8fb0\u5df3\u5348\u672a\u7533\u9149\u620c\u4ea5'

const ONES = [
  '',
  'One',
  'Two',
  'Three',
  'Four',
  'Five',
  'Six',
  'Seven',
  'Eight',
  'Nine',
  'Ten',
  'Eleven',
  'Twelve',
  'Thirteen',
  'Fourteen',
  'Fifteen',
  'Sixteen',
  'Seventeen',
  'Eighteen',
  'Nineteen',
]
const TENS = ['', '', 'Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy', 'Eighty', 'Ninety']
const ORDINAL_IRREGULAR: Record<string, string> = {
  One: 'First',
  Two: 'Second',
  Three: 'Third',
  Five: 'Fifth',
  Eight: 'Eighth',
  Nine: 'Ninth',
  Twelve: 'Twelfth',
}

function cardinalWords(value: number): string {
  if (value < 1 || value > 999999) return String(value)
  if (value < 20) return ONES[value]
  if (value < 100) return TENS[Math.floor(value / 10)] + (value % 10 ? `-${ONES[value % 10]}` : '')
  if (value < 1000)
    return `${ONES[Math.floor(value / 100)]} Hundred${value % 100 ? ` ${cardinalWords(value % 100)}` : ''}`
  return `${cardinalWords(Math.floor(value / 1000))} Thousand${value % 1000 ? ` ${cardinalWords(value % 1000)}` : ''}`
}

function ordinalWords(value: number): string {
  const words = cardinalWords(value)
  if (!/[A-Za-z]$/.test(words)) return words
  return words.replace(/[A-Za-z]+$/, (last) => {
    if (ORDINAL_IRREGULAR[last]) return ORDINAL_IRREGULAR[last]
    if (last.endsWith('y')) return `${last.slice(0, -1)}ieth`
    return `${last}th`
  })
}

function ordinalSuffix(value: number): string {
  const mod100 = value % 100
  if (mod100 >= 11 && mod100 <= 13) return `${value}th`
  const suffix = ['th', 'st', 'nd', 'rd'][value % 10] ?? 'th'
  return `${value}${suffix}`
}

export function customEnumItems(format: string): string[] | null {
  const items = format.split(',').map((s) => s.trim())
  while (items.length > 0 && /^(\.{3}|…)?$/.test(items[items.length - 1])) items.pop()
  return items.length >= 2 && items.every(Boolean) ? items : null
}

export function formatNumber(rawValue: number, numFmt: string, customFormat?: string): string {

  const value = Number.isFinite(rawValue) ? Math.min(Math.floor(rawValue), 999_999) : 0
  if (numFmt === 'custom') {
    const items = customFormat ? customEnumItems(customFormat) : null

    return items && value >= 1 ? items[(value - 1) % items.length] : String(value)
  }
  switch (numFmt) {
    case 'decimalZero':
      return value < 10 && value >= 0 ? `0${value}` : String(value)
    case 'lowerLetter':
      return toLetters(value).toLowerCase()
    case 'upperLetter':
      return toLetters(value)
    case 'lowerRoman':
      return toRoman(value).toLowerCase()
    case 'upperRoman':
      return toRoman(value)
    case 'lowerGreek':
      return toGreek(value, 0x3b1)
    case 'upperGreek':
      return toGreek(value, 0x391)
    case 'chineseCounting':
    case 'chineseCountingThousand':
    case 'japaneseCounting':
    case 'taiwaneseCounting':
    case 'taiwaneseCountingThousand':
      return toChinese(value)
    case 'chineseLegalSimplified':
      return toCjkCounting(value, CN_LEGAL_SIMPLIFIED, CN_LEGAL_UNITS, false)
    case 'ideographLegalTraditional':
      return toCjkCounting(value, CN_LEGAL_TRADITIONAL, CN_LEGAL_UNITS, false)
    case 'ideographDigital':
    case 'japaneseDigitalTenThousand':
    case 'taiwaneseDigital':
      return digitWise(value, IDEOGRAPH_DIGITS)
    case 'koreanDigital':
      return digitWise(value, '영일이삼사오육칠팔구')
    case 'koreanDigital2':
      return digitWise(value, IDEOGRAPH_DIGITS)
    case 'decimalFullWidth':
    case 'decimalFullWidth2':
      return digitWise(value, FW_DIGITS)
    case 'thaiNumbers':
      return digitWise(value, '๐๑๒๓๔๕๖๗๘๙')
    case 'hindiNumbers':
      return digitWise(value, '०१२३४५६७८९')
    case 'decimalEnclosedCircle':
    case 'decimalEnclosedCircleChinese':
      return enclosed(value, 0x2460)
    case 'decimalEnclosedParen':
      return enclosed(value, 0x2474)
    case 'decimalEnclosedFullstop':
      return enclosed(value, 0x2488)
    case 'ideographEnclosedCircle':
      return enclosed(value, 0x3280, 10)
    case 'ideographTraditional':
      return fromAlphabet(value, HEAVENLY_STEMS)
    case 'ideographZodiac':
      return fromAlphabet(value, EARTHLY_BRANCHES)
    case 'aiueo':
      return fromAlphabet(value, AIUEO_HW)
    case 'aiueoFullWidth':
      return fromAlphabet(value, AIUEO_FW)
    case 'irohaFullWidth':
      return fromAlphabet(value, IROHA_FW)
    case 'ganada':
      return fromAlphabet(value, GANADA)
    case 'chosung':
      return fromAlphabet(value, CHOSUNG)
    case 'russianLower':
      return fromAlphabet(value, RUSSIAN_LOWER)
    case 'russianUpper':
      return fromAlphabet(value, RUSSIAN_LOWER.toUpperCase())
    case 'ordinal':
      return ordinalSuffix(value)
    case 'cardinalText':
      return cardinalWords(value)
    case 'ordinalText':
      return ordinalWords(value)
    case 'numberInDash':
      return `- ${value} -`
    case 'none':
      return ''
    default:
      return String(value)
  }
}

const ARABIC_FORMATS = new Set(['decimal', 'decimalZero'])

export interface ListItemRef {
  numId: string | null
  ilvl: number

  deleted?: boolean
}

export interface ListMarkerInfo {

  text: string

  symbolChar?: string
  symbolFont?: string

  picBulletSrc?: string

  font?: string

  value?: number
}

const SUBSTITUTE_BULLETS: Record<string, BulletSubstitute> = {
  '\u2022': { glyph: '\u25cf', face: 'Symbol Bullet GO' },
  '\u25cf': { glyph: '\u25cf', face: 'Wingdings Bullet GO' },
}

export interface BulletSubstitute {
  glyph: string
  face: string
}

export function substituteBullet(glyph: string): BulletSubstitute | null {
  return SUBSTITUTE_BULLETS[glyph] ?? null
}

export const SEGOE_UI_SYMBOL_RE = /^segoe ui symbol$/

const SEGOE_FALLBACK_GLYPHS = new Set([
  '\u25b8',
  '\u25b9',
  '\u25c6',
  '\u25c7',
  '\u27a2',
  '\u27a4',
  '\u2714',
  '\u2726',
  '\u2756',
  '\u2605',
  '\u2606',
  '\u2794',
])

const PARTIAL_FALLBACK: Array<[RegExp, string]> = [
  [/calibri|arial|times|cambria|verdana|tahoma/, '\u2713\u2610\u2611'],
  [/calibri|cambria|aptos|verdana/, '\u2023\u25a0\u25ba\u25b2\u25bc\u2043'],
  [/cambria/, '\u25aa\u25ab\u25a1\u25cf\u25e6'],
]

export function markerFallbackFace(glyph: string, face: string): string | null {
  const cps = [...glyph]
  if (cps.length !== 1) return null
  const f = face.trim().toLowerCase()
  if (SEGOE_UI_SYMBOL_RE.test(f) || isSymbolFont(face)) return null
  if (SEGOE_FALLBACK_GLYPHS.has(cps[0])) return 'Segoe UI Symbol'
  return PARTIAL_FALLBACK.some(([re, set]) => re.test(f) && set.includes(cps[0]))
    ? 'Segoe UI Symbol'
    : null
}

function bulletInfo(text: string, level: NumberingLevel): ListMarkerInfo {
  const font = level.font?.trim()
  if (!font || !isSymbolFont(font)) return { text }
  return { text, symbolChar: toSymbolPua(level.lvlText), symbolFont: font }
}

export function computeListMarkerInfos(
  items: ListItemRef[],
  defs: Map<string, NumberingDef>,
): (ListMarkerInfo | null)[] {
  const counters = new Map<string, number[]>()
  const overrideApplied = new Set<string>()
  return items.map((item) => {
    const def = item.numId !== null ? defs.get(item.numId) : undefined
    if (!def) return null
    const lvl = Math.max(0, item.ilvl)
    const level = def.levels[lvl]
    if (!level) return null

    if (level.numFmt === 'bullet') {

      if (level.picBulletId !== undefined) {
        return level.picBulletSrc
          ? { text: '', picBulletSrc: level.picBulletSrc }
          : { text: DEFAULT_BULLETS[0] }
      }

      const decoded = level.font ? decodeSymbolText(level.font, level.lvlText) : null
      const textFont = level.font?.trim()
      if (textFont && !isSymbolFont(textFont) && /^[^\s\uf000-\uf0ff]+$/.test(level.lvlText))
        return { text: level.lvlText, font: textFont }
      const glyph = decoded ?? BULLET_GLYPHS[level.lvlText] ?? level.lvlText

      if (!glyph || /[-]/.test(glyph) || (decoded === null && isSymbolFont(level.font)))
        return bulletInfo(DEFAULT_BULLETS[lvl % 9], level)
      return bulletInfo(glyph, level)
    }

    const live = counters.get(def.abstractNumId) ?? []
    const c = item.deleted ? [...live] : live
    if (!item.deleted) counters.set(def.abstractNumId, c)
    const applied = item.deleted ? new Set(overrideApplied) : overrideApplied

    for (let a = 0; a < lvl; a++) {
      if (c[a] !== undefined) continue
      const aKey = `${def.numId}:${a}`
      if (def.startOverrides[a] !== undefined && !applied.has(aKey)) {
        applied.add(aKey)
        c[a] = def.startOverrides[a]
      } else c[a] = def.levels[a]?.start ?? 1
    }
    const overrideKey = `${def.numId}:${lvl}`
    if (def.startOverrides[lvl] !== undefined && !applied.has(overrideKey)) {
      applied.add(overrideKey)
      c[lvl] = def.startOverrides[lvl]
    } else {
      c[lvl] = (c[lvl] ?? level.start - 1) + 1
    }
    c.length = lvl + 1

    const marker = level.lvlText.replace(/%(\d)/g, (_, d: string) => {
      const refLvl = Number(d) - 1
      const refDef = def.levels[refLvl]
      const value = c[refLvl] ?? refDef?.start ?? 1
      const fmt = refDef?.numFmt ?? 'decimal'
      if (level.isLgl && !ARABIC_FORMATS.has(fmt)) return String(value)
      return formatNumber(value, fmt, refDef?.customFormat)
    })

    return { text: marker, value: c[lvl] }
  })
}

export function computeListValues(items: ListItemRef[], defs: Map<string, NumberingDef>): number[] {
  return computeListMarkerInfos(items, defs).map((m) => m?.value ?? 1)
}

export function computeListMarkers(
  items: ListItemRef[],
  defs: Map<string, NumberingDef>,
): (string | null)[] {
  return computeListMarkerInfos(items, defs).map((m) => m?.text ?? null)
}

export function markerTabAdvance(
  markerStart: number,
  markerWidth: number,
  textIndent: number,
  defaultTab = 720,
  customStops: number[] = [],
): number | null {
  const end = markerStart + markerWidth
  if (markerStart < textIndent && end <= textIndent) {
    const inside = customStops.filter((s) => s > end && s < textIndent).sort((a, b) => a - b)[0]
    return inside === undefined ? null : inside - markerStart
  }
  const custom = customStops.filter((s) => s > end).sort((a, b) => a - b)[0]
  if (custom !== undefined) return custom - markerStart

  if (!(defaultTab > 0)) return markerWidth
  const floor = Math.max(end, ...customStops)
  const stop = (Math.floor(floor / defaultTab) + 1) * defaultTab
  return stop - markerStart
}
