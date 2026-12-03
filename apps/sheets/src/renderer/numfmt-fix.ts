import {
  CellValueType,
  type ICellData,
  InterceptorEffectEnum,
  isDefaultFormat,
  numfmt,
  WrapStrategy,
} from '@univerjs/core'
import { ERROR_TYPE_SET, type ErrorType } from '@univerjs/engine-formula'
import { FontCache, getFontStyleString } from '@univerjs/engine-render'
import { ConditionalFormattingService } from '@univerjs/preset-sheets-conditional-formatting'
import { INTERCEPTOR_POINT, SheetInterceptorService } from '@univerjs/sheets'

import { getWorkbookMdw } from './app-constants'
import { isSubstitutedCellFamily } from './cell-font-fallback'
import type { UniverRuntime } from './univer-state'

export const CELL_INSET_PX = 5

export const HASH_INSET_PX = 1

export function generalCharBudget(columnWidthPx: number): number {
  return Math.max(1, Math.floor((columnWidthPx - CELL_INSET_PX) / getWorkbookMdw()))
}

function toScientific(value: number, decimals: number): string {
  const [mantissa, exponent = '+0'] = value.toExponential(decimals).split('e')
  const sign = exponent.startsWith('-') ? '-' : '+'
  return `${mantissa}E${sign}${exponent.replace(/[+-]/, '').padStart(2, '0')}`
}

export function formatGeneral(value: number, budget: number): string {
  if (!Number.isFinite(value)) return String(value)
  const base = numfmt.format('General', value)
  if (base.length <= budget) return base
  const abs = Math.abs(value)
  const intLen = (abs < 1 ? 1 : Math.floor(Math.log10(abs)) + 1) + (value < 0 ? 1 : 0)

  for (let dec = Math.max(0, Math.min(budget - intLen - 1, 10)); dec >= 0; dec -= 1) {
    let t = value.toFixed(dec)
    if (t.includes('.')) t = t.replace(/0+$/, '').replace(/\.$/, '')
    if (Number(t) === 0 && value !== 0) break
    if (t.length <= budget) return t
  }
  for (let dec = 5; dec > 0; dec -= 1) {
    const t = toScientific(value, dec)
    if (t.length <= budget) return t
  }
  return toScientific(value, 0)
}

const CURRENCY_LCID_TAG = /\[\$([^\]-]+)-[^\]]*\]/g
const EMPTY_CURRENCY_TAG = /\[\$\]/g

function dropEmptyCurrency(pattern: string): string {
  return pattern.replace(EMPTY_CURRENCY_TAG, '')
}

export function hostLocalePattern(pattern: string): string {
  const base = dropEmptyCurrency(pattern)
  const stripped = base.replace(CURRENCY_LCID_TAG, '[$$$1]')
  if (stripped === base) return base
  const type = patternType(base)
  if (type === 'date' || type === 'datetime' || type === 'time') return base
  return stripped
}

function safeFormat(pattern: string, value: number | string): string | null {
  try {
    return numfmt.format(hostLocalePattern(pattern), value, { nbsp: true, throws: false })
  } catch {
    return null
  }
}

export const SHRINK_TO_FIT_KEY = 'shrinkToFit'

export function formatForMeasure(pattern: string | undefined, value: number): string {
  if (pattern === undefined || isDefaultFormat(pattern)) return String(value)
  return safeFormat(pattern, value) ?? String(value)
}

const formatInfoCache = new Map<string, { type: string; maxDecimals: number; scale: number }>()

export function decimalRoundForPattern(pattern: string, value: number): number | null {
  if (!Number.isFinite(value) || pattern.includes(';')) return null
  let info = formatInfoCache.get(pattern)
  if (!info) {
    try {
      info = numfmt.getFormatInfo(pattern) as { type: string; maxDecimals: number; scale: number }
    } catch {
      return null
    }
    formatInfoCache.set(pattern, info)
  }
  if (info.type !== 'number' && info.type !== 'grouped' && info.type !== 'percent') return null
  const decimals = info.maxDecimals
  if (!Number.isInteger(decimals) || decimals < 0 || decimals > 14) return null
  const scaled = value * (info.scale || 1)
  const text = scaled.toPrecision(15)
  if (text.includes('e') || text.includes('E')) return null
  const dot = text.indexOf('.')
  if (dot === -1) return null
  const cut = dot + 1 + decimals
  if (cut >= text.length) return null
  const digit = text.charCodeAt(cut) - 48
  if (digit < 0 || digit > 9) return null
  const truncated = Number(text.slice(0, cut).replace(/\.$/, ''))
  const step = (scaled < 0 ? -1 : 1) * 10 ** -decimals
  const rounded = digit >= 5 ? truncated + step : truncated
  return rounded / (info.scale || 1)
}

function patternSections(pattern: string): string[] {
  const sections: string[] = []
  let current = ''
  let quoted = false
  for (let index = 0; index < pattern.length; index += 1) {
    const character = pattern[index] ?? ''
    if (character === '"') quoted = !quoted
    if (character === ';' && !quoted) {
      sections.push(current)
      current = ''
      continue
    }
    if (character === '\\' && !quoted) {
      current += character + (pattern[index + 1] ?? '')
      index += 1
      continue
    }
    current += character
  }
  sections.push(current)
  return sections
}

export function sectionFillToken(
  section: string,
): { start: number; end: number; fill: string } | null {
  let token: { start: number; end: number; fill: string } | null = null
  for (let index = 0; index < section.length; index += 1) {
    const character = section[index]
    if (character === '"') {
      const end = section.indexOf('"', index + 1)
      if (end === -1) return null
      index = end
      continue
    }
    if (character === '[') {
      const end = section.indexOf(']', index + 1)
      if (end === -1) return null
      index = end
      continue
    }
    if (character === '\\' || character === '_') {
      index += 1
      continue
    }
    if (character === '*') {
      const codePoint = section.codePointAt(index + 1)
      if (codePoint === undefined) break
      const fill = String.fromCodePoint(codePoint)
      token = { start: index, end: index + 1 + fill.length, fill }
      index += fill.length
    }
  }
  return token
}

function fillSentinel(sectionIndex: number): string {
  return String.fromCharCode(0xe000 + sectionIndex)
}

const FILL_SENTINEL_RANGE = /[\uE000-\uE0FF]/g

interface FillRewrite {

  pattern: string

  fills: (string | undefined)[]
}

const fillRewriteCache = new Map<string, FillRewrite | null>()

export function fillRewriteForPattern(pattern: string): FillRewrite | null {
  let rewrite = fillRewriteCache.get(pattern)
  if (rewrite !== undefined) return rewrite
  rewrite = null
  if (pattern.includes('*')) {
    const sections = patternSections(pattern)
    const fills: (string | undefined)[] = []
    const rewritten = sections.map((section, index) => {
      const token = sectionFillToken(section)
      fills.push(token?.fill)
      if (!token) return section
      return `${section.slice(0, token.start)}"${fillSentinel(index)}"${section.slice(token.end)}`
    })
    if (fills.some((fill) => fill !== undefined)) {
      rewrite = { pattern: rewritten.join(';'), fills }
    }
  }
  if (fillRewriteCache.size > 5_000) fillRewriteCache.clear()
  fillRewriteCache.set(pattern, rewrite)
  return rewrite
}

export function fillRepeatCount(
  columnWidthPx: number,
  textWidthPx: number,
  fillWidthPx: number,
): number {
  if (!(fillWidthPx > 0)) return 0
  return Math.max(0, Math.floor((columnWidthPx - CELL_INSET_PX - textWidthPx) / fillWidthPx))
}

export function expandAsteriskFill(
  pattern: string,
  value: number | string,
  columnWidthPx: number,
  measure: (text: string) => number,
): string | null {
  const rewrite = fillRewriteForPattern(pattern)
  if (!rewrite) return null
  const marked = safeFormat(rewrite.pattern, value)
  if (marked === null) return null
  const sentinels = marked.match(FILL_SENTINEL_RANGE)
  if (sentinels === null || sentinels.length !== 1) return null
  const sectionIndex = (sentinels[0] as string).charCodeAt(0) - 0xe000
  const rawFill = rewrite.fills[sectionIndex]
  if (rawFill === undefined) return null
  const at = marked.indexOf(sentinels[0] as string)
  const head = marked.slice(0, at)
  const tail = marked.slice(at + 1)

  if (head + tail !== safeFormat(pattern, value)) return null
  const fill = rawFill === ' ' ? '\u00a0' : rawFill
  const count = fillRepeatCount(columnWidthPx, measure(head + tail), measure(fill))
  if (count <= 0) return null
  return head + fill.repeat(count) + tail
}

const DECIMAL_ONLY_PATTERN = /^(?:#,##)?[#0]*\.(0+)%?$/

export function exponentialDecimalRepair(pattern: string, value: number): string | null {
  if (!Number.isFinite(value) || !/[eE]/.test(String(value))) return null
  const match = DECIMAL_ONLY_PATTERN.exec(pattern)
  if (!match) return null
  const decimals = match[1]?.length ?? 0
  if (decimals === 0 || decimals > 20) return null
  const percent = pattern.endsWith('%')
  const scaled = percent ? value * 100 : value
  if (!Number.isFinite(scaled)) return null
  const text = scaled.toLocaleString('en-US', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
    useGrouping: pattern.includes(','),
  })
  return percent ? `${text}%` : text
}

const NBSP = /\u00a0/g

export const DATE_1904_OFFSET = 1462

const datePatternCache = new Map<string, boolean>()

export function isCalendarDatePattern(pattern: string): boolean {
  let isDate = datePatternCache.get(pattern)
  if (isDate === undefined) {
    try {
      const type = (numfmt.getFormatInfo(dropEmptyCurrency(pattern)) as { type?: string }).type
      isDate = type === 'date' || type === 'datetime'
    } catch {
      isDate = false
    }
    datePatternCache.set(pattern, isDate)
  }
  return isDate
}

const patternTypeCache = new Map<string, string>()

export function patternType(pattern: string): string {
  let type = patternTypeCache.get(pattern)
  if (type === undefined) {
    try {
      type =
        (numfmt.getFormatInfo(dropEmptyCurrency(pattern)) as { type?: string }).type ?? 'unknown'
    } catch {
      type = 'unknown'
    }
    patternTypeCache.set(pattern, type)
  }
  return type
}

export function overflowHashes(
  display: string,
  columnWidthPx: number,
  measure: (text: string) => number,
  scale = 1,
  calibrated = scale !== 1,
): string | null {
  if (display === '') return null
  const available = columnWidthPx - HASH_INSET_PX

  const fits = calibrated
    ? gdiWidth(display, measure, scale) <= available
    : measure(display) * scale <= available * 1.05
  if (fits) return null
  return hashFill(columnWidthPx, measure)
}

export function gdiWidth(display: string, measure: (text: string) => number, scale = 1): number {
  let total = 0
  for (const glyph of display) total += Math.round(measure(glyph) * scale)
  return total
}

export function hasGdiDigitCalibration(family: string | undefined): boolean {
  return family !== undefined && SUBSTITUTED_DIGIT_PER_PT[family] !== undefined
}

interface MergedSpanSheet {

  getMergedCell(
    row: number,
    col: number,
  ): { startColumn: number; endColumn: number } | null | undefined | void
  getColumnWidth(col: number): number
  getColVisible(col: number): boolean
}

export function mergedSpanWidth(sheet: MergedSpanSheet, row: number, col: number): number | null {
  const merged = sheet.getMergedCell(row, col)
  if (!merged) return null
  let total = 0
  for (let col2 = merged.startColumn; col2 <= merged.endColumn; col2 += 1) {
    if (sheet.getColVisible(col2)) total += sheet.getColumnWidth(col2)
  }
  return total
}

export function hashFill(columnWidthPx: number, measure: (text: string) => number): string | null {
  const hashWidth = measure('#')
  if (!(hashWidth > 0)) return null
  return '#'.repeat(Math.max(1, Math.floor((columnWidthPx - CELL_INSET_PX) / hashWidth)))
}

export const EXCEL_DIGIT_PER_PT: Record<string, number> = {
  Calibri: 7 / 11,
  Verdana: 8 / 10,

  'Malgun Gothic': 7 / 11,
  '맑은 고딕': 7 / 11,

  'Aptos Narrow': 8 / 11,

  'ＭＳ Ｐゴシック': 8 / 11,
  'MS PGothic': 8 / 11,
  'ＭＳ ゴシック': 8 / 11,
  'MS Gothic': 8 / 11,
  'ＭＳ Ｐ明朝': 8 / 11,
  'MS PMincho': 8 / 11,
  'ＭＳ 明朝': 8 / 11,
  'MS Mincho': 8 / 11,

  メイリオ: 9 / 11,
  Meiryo: 9 / 11,
  'Meiryo UI': 9 / 11,

  宋体: 8 / 11,
  SimSun: 8 / 11,
  NSimSun: 8 / 11,
  新細明體: 8 / 11,
  PMingLiU: 8 / 11,
  細明體: 8 / 11,
  MingLiU: 8 / 11,
}

const ALIAS_SUBSTITUTED = new Set(['Malgun Gothic', '맑은 고딕', 'Aptos Narrow'])

const SUBSTITUTED_DIGIT_PER_PT: Record<string, number> = {
  'ＭＳ Ｐゴシック': 0.5 * (4 / 3),
  'MS PGothic': 0.5 * (4 / 3),
  'ＭＳ ゴシック': 0.5 * (4 / 3),
  'MS Gothic': 0.5 * (4 / 3),
  'MS UI Gothic': 0.5 * (4 / 3),
  游ゴシック: 0.556 * (4 / 3),
  游ゴシック体: 0.556 * (4 / 3),
  'Yu Gothic': 0.556 * (4 / 3),
  'Yu Gothic UI': 0.539 * (4 / 3),
  メイリオ: 0.621 * (4 / 3),
  Meiryo: 0.621 * (4 / 3),
  'Meiryo UI': 0.621 * (4 / 3),
  'Cordia New': (4 / 11) * (4 / 3),
  CordiaUPC: (4 / 11) * (4 / 3),
  'Angsana New': 0.33 * (4 / 3),
  AngsanaUPC: 0.33 * (4 / 3),
  'TH SarabunPSK': 0.362 * (4 / 3),
  'TH Sarabun New': 0.362 * (4 / 3),
}

const fontAvailabilityCache = new Map<string, boolean>()

export function fontAvailable(family: string): boolean {
  let known = fontAvailabilityCache.get(family)
  if (known === undefined) {
    known = false
    try {
      const context =
        typeof document === 'undefined' ? null : document.createElement('canvas').getContext('2d')
      if (context) {
        const width = (font: string): number => {
          context.font = `16px ${font}`
          return context.measureText('01mWi').width
        }
        known =
          width(`"${family}", monospace`) !== width('monospace') ||
          width(`"${family}", serif`) !== width('serif')
      }
    } catch {
      known = false
    }
    fontAvailabilityCache.set(family, known)
  }
  return known
}

export function excelWidthScale(
  family: string | undefined,
  sizePt: number,
  measureDigit: () => number,
  substituteActive?: boolean,
): number {
  if (!family) return 1

  const substitutedPerPt = SUBSTITUTED_DIGIT_PER_PT[family]
  const perPt = substitutedPerPt ?? EXCEL_DIGIT_PER_PT[family]
  if (perPt === undefined) return 1

  if (!ALIAS_SUBSTITUTED.has(family) && substitutedPerPt === undefined && fontAvailable(family)) {
    return 1
  }
  const digit = measureDigit()
  if (!(digit > 0)) return 1
  const scale = (perPt * sizePt) / digit

  return (substituteActive ?? isSubstitutedCellFamily(family)) ? scale : Math.min(1, scale)
}

export function fixFormattedValue(
  rawPattern: string,
  raw: string | number,
  displayed: string | number | boolean | undefined,
): string | null {
  const pattern = dropEmptyCurrency(rawPattern)
  if (typeof raw === 'string') {

    const text = safeFormat(pattern, raw) ?? raw
    return text !== String(displayed ?? '') ? text : null
  }
  const text = safeFormat(pattern, raw)
  if (text === null) return null

  if (text === '') return displayed === '' ? null : ''
  const repaired = exponentialDecimalRepair(pattern, raw)
  if (repaired !== null) {
    return repaired === String(displayed ?? '') ? null : repaired
  }

  const adjusted = decimalRoundForPattern(pattern, raw)
  if (adjusted !== null && adjusted !== raw) {
    const rounded = safeFormat(pattern, adjusted)
    if (rounded !== null && rounded !== '' && rounded !== text) return rounded
  }
  if (
    typeof displayed === 'string' &&
    text !== displayed &&
    text.replace(NBSP, ' ') === displayed
  ) {
    return text
  }

  if (hostLocalePattern(rawPattern) !== rawPattern && text !== String(displayed ?? '')) return text
  return null
}

const JA_FONT_FAMILY =
  /(?:ＭＳ|MS)\s*(?:UI\s+)?[PＰ]?\s*(?:ゴシック|明朝|Gothic|Mincho)|Meiryo|メイリオ|Yu\s?(?:Gothic|Mincho)|游ゴシック|游明朝|Hiragino|ヒラギノ|BIZ\s?UD|Noto\s(?:Sans|Serif)\s(?:JP|CJK\s?JP)/i

const JA_LOCALE_TAG = /\[\$[^\]]*-411\]/

const LEGACY_0X5C_CURRENCY = /\[\$\\-([0-9A-Fa-f]{1,8})\]/

export function yenLiteralDisplay(
  pattern: string,
  displayed: string,
  fontFamily: string | undefined,
): string | null {
  if (!displayed.includes('\\')) return null
  const token = LEGACY_0X5C_CURRENCY.exec(pattern)
  if (token) {

    const primary = parseInt(token[1] ?? '', 16) & 0x3ff
    if (primary === 0x11) return displayed.replaceAll('\\', '¥')
    if (primary === 0x12) return displayed.replaceAll('\\', '₩')
  }
  if (!pattern.includes('"\\"')) return null
  if (!JA_LOCALE_TAG.test(pattern) && !(fontFamily && JA_FONT_FAMILY.test(fontFamily))) return null
  return displayed.replaceAll('\\', '¥')
}

export function nonTextDisplayLabel(cell: Pick<ICellData, 'v' | 't'>): string | null {
  if (cell.t === CellValueType.BOOLEAN) return cell.v === 0 || cell.v === false ? 'FALSE' : 'TRUE'
  if (typeof cell.v === 'string' && ERROR_TYPE_SET.has(cell.v as ErrorType)) return cell.v
  return null
}

export function installNumberFormatFix(
  runtime: UniverRuntime,
  isDate1904?: () => boolean,
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const interceptorService = injector.get(SheetInterceptorService)
  const cfService = injector.get(ConditionalFormattingService)
  const cache = new Map<string, string | null>()

  const yenFix = interceptorService.intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
    priority: 9.4,
    effect: InterceptorEffectEnum.Value,
    handler: (cell, location, next) => {
      if (
        !cell ||
        cell.t !== CellValueType.NUMBER ||
        typeof cell.v !== 'string' ||
        !cell.v.includes('\\')
      ) {
        return next(cell)
      }
      const style = location.workbook.getStyles().getStyleByCell(cell)
      const pattern = style?.n?.pattern
      if (typeof pattern !== 'string') return next(cell)
      const swapped = yenLiteralDisplay(pattern, cell.v, style?.ff ?? undefined)
      return swapped === null ? next(cell) : next({ ...cell, v: swapped })
    },
  })
  const valueFix = interceptorService.intercept(INTERCEPTOR_POINT.CELL_CONTENT, {

    priority: 9.5,
    effect: InterceptorEffectEnum.Value,
    handler: (cell, location, next) => {
      if (!cell || cell.p != null) return next(cell)
      const nonTextLabel = nonTextDisplayLabel(cell)
      if (nonTextLabel !== null) {

        const style = location.workbook.getStyles().getStyleByCell(cell)
        if (
          style?.tb !== WrapStrategy.WRAP &&
          !style?.tr?.a &&
          !style?.tr?.v &&
          !location.worksheet.getMergedCell(location.row, location.col)
        ) {
          const fontString = getFontStyleString(style ?? undefined).fontString
          const measure = (text: string) => FontCache.getMeasureText(text, fontString).width
          const hashes = overflowHashes(
            nonTextLabel,
            location.worksheet.getColumnWidth(location.col),
            measure,
            excelWidthScale(style?.ff ?? undefined, style?.fs ?? 11, () => measure('0')),
            hasGdiDigitCalibration(style?.ff ?? undefined),
          )
          if (hashes !== null) return next({ ...cell, v: hashes, t: CellValueType.NUMBER })
        }
        return next(cell)
      }
      if (cell.t === CellValueType.FORCE_STRING) {
        return next(cell)
      }
      const rawValue = location.rawData?.v
      if (rawValue === undefined || rawValue === null || typeof rawValue === 'boolean') {
        return next(cell)
      }

      if (
        typeof rawValue === 'string' &&
        ERROR_TYPE_SET.has(rawValue as ErrorType) &&
        cell.v !== rawValue
      ) {
        return next(cell)
      }

      const raw =
        typeof rawValue === 'string' &&
        location.rawData?.t === CellValueType.NUMBER &&
        Number.isFinite(Number(rawValue))
          ? Number(rawValue)
          : rawValue
      const style = location.workbook.getStyles().getStyleByCell(cell)
      const pattern = style?.n?.pattern

      const cfPattern = cfService.composeStyle(
        location.unitId,
        location.subUnitId,
        location.row,
        location.col,
      )?.style?.n?.pattern

      const date1904 =
        isDate1904?.() === true &&
        typeof raw === 'number' &&
        location.rawData?.f == null &&
        location.rawData?.si == null

      const maybeHash = <T extends typeof cell>(outCell: T, patternUsed: unknown): T => {
        if (typeof raw !== 'number' || typeof patternUsed !== 'string') return outCell
        if (isDefaultFormat(patternUsed)) return outCell
        const type = patternType(patternUsed)
        if (type === 'text' || type === 'unknown') return outCell
        if (style?.tb === WrapStrategy.WRAP || style?.tr?.a || style?.tr?.v) return outCell
        if (location.rawData?.custom?.[SHRINK_TO_FIT_KEY] === true) return outCell
        const fontString = getFontStyleString(style ?? undefined).fontString
        const measure = (text: string) => FontCache.getMeasureText(text, fontString).width
        const width =
          mergedSpanWidth(location.worksheet, location.row, location.col) ??
          location.worksheet.getColumnWidth(location.col)
        const negativeDate =
          raw < 0 && !date1904 && (type === 'date' || type === 'datetime' || type === 'time')
        const hashes = negativeDate
          ? hashFill(width, measure)
          : overflowHashes(
              String(outCell.v ?? ''),
              width,
              measure,
              excelWidthScale(style?.ff ?? undefined, style?.fs ?? 11, () => measure('0')),
              hasGdiDigitCalibration(style?.ff ?? undefined),
            )
        if (hashes === null) return outCell
        return { ...outCell, v: hashes, t: CellValueType.NUMBER }
      }
      if (cfPattern !== undefined && !isDefaultFormat(cfPattern)) {
        const cfValue =
          date1904 && isCalendarDatePattern(cfPattern) ? (raw as number) + DATE_1904_OFFSET : raw
        const key = `CF ${cfPattern} ${cfValue}`
        let text = cache.get(key)
        if (text === undefined) {
          text = safeFormat(cfPattern, cfValue)
          if (cache.size > 50_000) cache.clear()
          cache.set(key, text)
        }
        if (text !== null && text !== String(cell.v)) {
          return next(
            maybeHash(
              {
                ...cell,
                v: text,
                t: typeof raw === 'string' ? CellValueType.STRING : CellValueType.NUMBER,
              },
              cfPattern,
            ),
          )
        }
        return next(maybeHash(cell, cfPattern))
      }
      if (isDefaultFormat(pattern)) {
        if (cell.t !== CellValueType.NUMBER || typeof raw !== 'number') return next(cell)
        const budget = generalCharBudget(
          mergedSpanWidth(location.worksheet, location.row, location.col) ??
            location.worksheet.getColumnWidth(location.col),
        )
        const key = `G ${raw} ${budget}`
        let text = cache.get(key)
        if (text === undefined) {
          text = formatGeneral(raw, budget)
          if (cache.size > 50_000) cache.clear()
          cache.set(key, text)
        }
        if (text === null || text === String(cell.v)) return next(cell)
        return next({ ...cell, v: text, t: CellValueType.NUMBER })
      }
      if (date1904 && isCalendarDatePattern(pattern as string)) {
        const key = `1904 ${pattern} ${raw}`
        let text = cache.get(key)
        if (text === undefined) {
          text = safeFormat(pattern as string, (raw as number) + DATE_1904_OFFSET)
          if (cache.size > 50_000) cache.clear()
          cache.set(key, text)
        }
        if (text === null || text === String(cell.v)) return next(maybeHash(cell, pattern))
        return next(maybeHash({ ...cell, v: text, t: CellValueType.NUMBER }, pattern))
      }

      if (
        typeof pattern === 'string' &&
        pattern.includes('*') &&
        (typeof raw === 'number' ||
          (typeof raw === 'string' && !ERROR_TYPE_SET.has(raw as ErrorType))) &&
        style?.tb !== WrapStrategy.WRAP &&
        !style?.tr?.a &&
        !style?.tr?.v
      ) {
        const fontString = getFontStyleString(style ?? undefined).fontString
        const measure = (text: string) => FontCache.getMeasureText(text, fontString).width
        const width =
          mergedSpanWidth(location.worksheet, location.row, location.col) ??
          location.worksheet.getColumnWidth(location.col)

        const key = `* ${typeof raw} ${pattern} ${raw} ${width} ${fontString}`
        let expanded = cache.get(key)
        if (expanded === undefined) {
          expanded = expandAsteriskFill(pattern, raw, width, measure)
          if (cache.size > 50_000) cache.clear()
          cache.set(key, expanded)
        }
        if (expanded !== null && expanded !== String(cell.v)) {

          return next({
            ...cell,
            v: expanded,
            t: typeof raw === 'string' ? CellValueType.STRING : CellValueType.NUMBER,
          })
        }
      }
      const key = `${pattern} ${raw} ${cell.v}`
      let text = cache.get(key)
      if (text === undefined) {
        text = fixFormattedValue(pattern as string, raw, cell.v ?? undefined)
        if (cache.size > 50_000) cache.clear()
        cache.set(key, text)
      }
      if (text === null) return next(maybeHash(cell, pattern))
      return next(
        maybeHash(
          {
            ...cell,
            v: text,
            t: typeof raw === 'string' ? CellValueType.STRING : CellValueType.NUMBER,
          },
          pattern,
        ),
      )
    },
  })
  return {
    dispose() {
      valueFix.dispose()
      yenFix.dispose()
    },
  }
}
