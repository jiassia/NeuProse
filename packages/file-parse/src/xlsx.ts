import JSZip from 'jszip'
import { parseAddress } from '@neuprose/xlsx-gateway/domain/cell-address'
import { offsetFormulaRefs } from '@neuprose/xlsx-gateway/domain/formula-shift'
import { assertZipInflatesWithinLimits, assertZipWithinLimits } from '@neuprose/docx-engine'
import { resolveTarget } from './opc'
import { XMLParser } from 'fast-xml-parser'
import {
  builtinDateFormat,
  classifyFormatCode,
  formatSerial,
  type DateFormatParts,
} from './xlsx-dates'
import { decodeXlsxEscapes } from '@neuprose/xlsx-gateway/gateway/xlsx-escapes'

function stripNamespacePrefix(name: string): string {
  const separator = name.indexOf(':')
  return separator < 0 ? name : name.slice(separator + 1)
}

const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
  removeNSPrefix: false,
  transformTagName: stripNamespacePrefix,

  attributeValueProcessor: (_name, value) => value.trim(),
})

function asArray<T>(value: T | T[] | undefined): T[] {
  if (value === undefined || value === null) return []
  return Array.isArray(value) ? value : [value]
}

function relationshipId(node: Record<string, unknown>): string {
  const qualified = Object.entries(node).find(([key]) => /^@_[^:]+:id$/.test(key))
  return String(qualified?.[1] ?? node['@_id'] ?? '')
}

function textOf(node: unknown): string {
  if (node == null) return ''
  if (typeof node === 'object' && !Array.isArray(node)) {
    return textOf((node as Record<string, unknown>)['#text'])
  }
  return String(node)
}

function sharedStringText(si: Record<string, unknown>): string {
  let out = ''
  for (const key of Object.keys(si)) {
    if (key === 't') {
      for (const node of asArray(si[key] as unknown)) out += decodeXlsxEscapes(textOf(node))
    } else if (key === 'r') {
      for (const run of asArray(si[key] as unknown)) {
        const r = run as Record<string, unknown>
        for (const node of asArray(r['t'] as unknown)) out += decodeXlsxEscapes(textOf(node))
      }
    }
  }
  return out
}

function columnIndex(cellRef: string): number {
  let index = 0
  let letters = 0
  for (const ch of cellRef.toUpperCase()) {
    if (ch < 'A' || ch > 'Z') break
    letters += 1
    index = index * 26 + (ch.charCodeAt(0) - 64)
  }
  if (letters === 0) return -1
  return index - 1
}

interface Cell {
  '@_r'?: string
  '@_t'?: string
  '@_s'?: string
  v?: unknown
  f?: unknown
  is?: Record<string, unknown>
}

type SharedFormulas = Map<string, { formula: string; ref: string | undefined }>

function sharedIndex(cell: Cell): string | undefined {
  const si =
    typeof cell.f === 'object' && cell.f !== null
      ? (cell.f as Record<string, unknown>)['@_si']
      : undefined
  return si === undefined ? undefined : String(si)
}

function recordSharedFormula(cell: Cell, sharedFormulas: SharedFormulas): void {
  const si = sharedIndex(cell)
  const own = textOf(cell.f).trim()
  if (si !== undefined && own) sharedFormulas.set(si, { formula: own, ref: cell['@_r'] })
}

function formulaText(cell: Cell, sharedFormulas: SharedFormulas): string {
  const si = sharedIndex(cell)
  const own = textOf(cell.f).trim()
  const master = si !== undefined ? sharedFormulas.get(si) : undefined
  let text = own || master?.formula || ''
  const ref = cell['@_r']
  if (
    !own &&
    master?.ref &&
    ref &&
    [master.ref, ref].every((address) => /^\$?[A-Z]+\$?[1-9]\d*$/i.test(address))
  ) {
    const source = parseAddress(master.ref.toUpperCase())
    const target = parseAddress(ref.toUpperCase())
    text = offsetFormulaRefs(master.formula, target.row - source.row, target.column - source.column)
  }
  return text ? `=${text}` : ''
}

type DateStyles = Map<number, DateFormatParts>

async function loadDateStyles(zip: JSZip, path: string): Promise<DateStyles> {
  const styles: DateStyles = new Map()
  const xml = await zipText(zip, path)
  if (!xml) return styles
  const sheet = (parser.parse(xml) as Record<string, any>).styleSheet
  const custom = new Map<number, DateFormatParts | null>()
  for (const fmt of asArray(sheet?.numFmts?.numFmt) as Array<Record<string, unknown>>) {
    const id = Number(fmt['@_numFmtId'])
    if (Number.isInteger(id)) custom.set(id, classifyFormatCode(String(fmt['@_formatCode'] ?? '')))
  }
  const xfs = asArray(sheet?.cellXfs?.xf) as Array<Record<string, unknown>>
  xfs.forEach((xf, index) => {
    const id = Number(xf['@_numFmtId'] ?? 0)
    const parts = custom.has(id) ? custom.get(id) : builtinDateFormat(id)
    if (parts) styles.set(index, parts)
  })
  return styles
}

function isDate1904(workbook: Record<string, any>): boolean {
  const flag = String(workbook.workbook?.workbookPr?.['@_date1904'] ?? '')
    .trim()
    .toLowerCase()
  return flag === '1' || flag === 'true'
}

function cellText(
  cell: Cell,
  shared: string[],
  dates: DateStyles,
  date1904: boolean,
  sharedFormulas: SharedFormulas,
): string {
  const type = cell['@_t'] ?? ''
  if (type === 'inlineStr') return cell.is ? sharedStringText(cell.is) : ''
  if (cell.f !== undefined) {
    if (textOf(cell.v).trim() === '') return formulaText(cell, sharedFormulas)
  }

  const value = textOf(cell.v)
  if ((type === '' || type === 'n') && cell['@_s'] !== undefined) {
    const parts = dates.get(Number(cell['@_s']))
    if (parts && value.trim() !== '') {
      const rendered = formatSerial(Number(value), parts, date1904)
      if (rendered !== null) return rendered
    }
  }
  if (type === 's') {

    const trimmed = value.trim()
    if (trimmed === '') return ''
    const index = Number(trimmed)
    if (!Number.isInteger(index) || index < 0 || index >= shared.length) return ''
    return shared[index] ?? ''
  }
  if (type === 'b') return value.trim() === '1' ? 'TRUE' : 'FALSE'
  if (type === 'str') return decodeXlsxEscapes(value)
  return value
}

async function zipText(zip: JSZip, path: string): Promise<string | undefined> {
  const file = zip.file(path)
  return file ? file.async('text') : undefined
}

interface ZipPrefix {
  text: string
  truncated: boolean
}

interface JSZipStream {
  on(event: 'data', cb: (chunk: Uint8Array) => void): JSZipStream
  on(event: 'end', cb: () => void): JSZipStream
  on(event: 'error', cb: (err: Error) => void): JSZipStream
  pause(): void
  resume(): void
}

function zipTextPrefix(zip: JSZip, path: string, maxBytes: number): Promise<ZipPrefix | undefined> {
  const file = zip.file(path)
  if (!file) return Promise.resolve(undefined)
  if (!Number.isFinite(maxBytes))
    return file.async('text').then((text) => ({ text, truncated: false }))
  return new Promise((resolve, reject) => {
    const chunks: Uint8Array[] = []
    let size = 0
    let settled = false
    const finish = (truncated: boolean): void => {
      if (settled) return
      settled = true
      const buf = new Uint8Array(size)
      let offset = 0
      for (const chunk of chunks) {
        buf.set(chunk, offset)
        offset += chunk.length
      }
      resolve({ text: new TextDecoder().decode(buf), truncated })
    }
    const stream = (
      file as unknown as { internalStream(type: 'uint8array'): JSZipStream }
    ).internalStream('uint8array')
    stream.on('data', (chunk: Uint8Array) => {
      if (settled) return
      chunks.push(chunk)
      size += chunk.length
      if (size >= maxBytes) {
        stream.pause()
        finish(true)
      }
    })
    stream.on('end', () => finish(false))
    stream.on('error', (err: Error) => {
      if (!settled) {
        settled = true
        reject(err)
      }
    })
    stream.resume()
  })
}

export const MAX_XLSX_COLS = 16_384

const MAX_EMPTY_RUN = 8

function joinRowCells(cells: readonly string[]): string {
  const out: string[] = []
  let run = 0
  for (const cell of cells) {
    if (cell === '') {
      run += 1
      continue
    }
    if (run > MAX_EMPTY_RUN) out.push(`(${run} empty)`)
    else for (; run > 0; run -= 1) out.push('')
    run = 0
    out.push(cell)
  }
  return out.join(' | ')
}

export interface XlsxTextOptions {

  maxChars?: number
}

const XML_BYTES_PER_TEXT_CHAR = 8
const XML_CLIP_SLACK = 256 * 1024
const EMPTY_SHEET_XML = '<worksheet><sheetData/></worksheet>'

export function sheetXmlByteLimit(budgetChars: number): number {
  return budgetChars * XML_BYTES_PER_TEXT_CHAR + XML_CLIP_SLACK
}

const ROW_END_RE = /<\/([\w.-]+:)?row>/g
const SHEET_DATA_RE = /<([\w.-]+:)?sheetData[\s>]/

export function clipSheetXml(xml: string, budgetChars: number, truncated = false): string {
  const limit = sheetXmlByteLimit(budgetChars)
  if (!truncated && xml.length <= limit) return xml
  const head = xml.slice(0, limit)
  let last: RegExpExecArray | null = null
  for (const m of head.matchAll(ROW_END_RE)) last = m
  const dataAt = SHEET_DATA_RE.exec(head)?.index ?? -1
  if (!last || dataAt < 0 || last.index < dataAt) return truncated ? EMPTY_SHEET_XML : xml
  const ns = last[1] ?? ''
  return `${head.slice(0, last.index + last[0].length)}</${ns}sheetData></${ns}worksheet>`
}

export async function xlsxToText(bytes: Uint8Array, opts: XlsxTextOptions = {}): Promise<string> {
  const maxChars = opts.maxChars ?? Infinity
  let used = 0

  await assertZipInflatesWithinLimits(bytes)
  const zip = await JSZip.loadAsync(bytes)
  assertZipWithinLimits(zip)
  const workbookXml = await zipText(zip, 'xl/workbook.xml')
  if (!workbookXml) throw new Error('Invalid xlsx: missing xl/workbook.xml')

  const workbook = parser.parse(workbookXml) as Record<string, any>
  const sheets = asArray(workbook.workbook?.sheets?.sheet) as Array<Record<string, unknown>>
  const date1904 = isDate1904(workbook)

  const relsXml = await zipText(zip, 'xl/_rels/workbook.xml.rels')
  const relTargets = new Map<string, string>()
  let stylesPath = 'xl/styles.xml'
  let sharedStringsPath = 'xl/sharedStrings.xml'
  if (relsXml) {
    const rels = parser.parse(relsXml) as Record<string, any>
    for (const rel of asArray(rels.Relationships?.Relationship) as Array<Record<string, unknown>>) {
      const id = String(rel['@_Id'] ?? '')
      const target = String(rel['@_Target'] ?? '')
      const resolved = target.trim() === '' ? '' : resolveTarget('xl/workbook.xml', target)
      if (id !== '' && resolved !== '') relTargets.set(id, resolved)
      if (resolved && String(rel['@_TargetMode'] ?? '').toLowerCase() !== 'external') {
        const type = String(rel['@_Type'] ?? '')
        if (type.endsWith('/styles')) stylesPath = resolved
        if (type.endsWith('/sharedStrings')) sharedStringsPath = resolved
      }
    }
  }

  const dateStyles = await loadDateStyles(zip, stylesPath)
  const shared: string[] = []
  const sharedXml = await zipText(zip, sharedStringsPath)
  if (sharedXml) {
    const sst = parser.parse(sharedXml) as Record<string, any>
    for (const si of asArray(sst.sst?.si) as Array<Record<string, unknown>>) {
      shared.push(sharedStringText(si))
    }
  }

  const sections: string[] = []
  let sheetsWithData = 0
  let imageOnlySheets = 0
  for (const sheet of sheets) {
    if (used >= maxChars) break
    const path = relTargets.get(relationshipId(sheet))
    const budget = maxChars - used
    const raw = path ? await zipTextPrefix(zip, path, sheetXmlByteLimit(budget)) : undefined
    if (!raw?.text) continue
    const sheetXml =
      maxChars === Infinity ? raw.text : clipSheetXml(raw.text, budget, raw.truncated)
    const worksheet = parser.parse(sheetXml) as Record<string, any>
    const lines: string[] = [`# ${String(sheet['@_name'] ?? '')}`]
    let sheetChars = lines[0].length
    const rows = asArray(worksheet.worksheet?.sheetData?.row) as Array<Record<string, unknown>>
    let hasData = false
    const sharedFormulas: SharedFormulas = new Map()
    for (const row of rows) {
      for (const cell of asArray(row.c as Cell | Cell[])) recordSharedFormula(cell, sharedFormulas)
    }
    for (const row of rows) {

      const slots: string[][] = []
      for (const cell of asArray(row.c as Cell | Cell[])) {
        const text = cellText(cell, shared, dateStyles, date1904, sharedFormulas)
        const ref = cell['@_r']

        const col = ref ? columnIndex(ref) : slots.length
        const target = col >= 0 && col < MAX_XLSX_COLS ? col : slots.length

        const slot = slots[target]
        if (!slot) slots[target] = [text]
        else if (slot[slot.length - 1] === '') slot[slot.length - 1] = text
        else slot.push(text)
        if (text.trim()) hasData = true
      }
      const cells: string[] = []
      for (let i = 0; i < slots.length; i++) {
        const slot = slots[i]
        if (!slot) cells.push('')
        else for (let j = slot.length - 1; j >= 0; j--) cells.push(slot[j])
      }
      const line = joinRowCells(cells)
      lines.push(line)
      sheetChars += line.length + 1
      if (used + sheetChars >= maxChars) break
    }
    used += sheetChars
    if (hasData) sheetsWithData += 1
    else if (path && worksheet.worksheet?.drawing) {
      imageOnlySheets += 1
      const pictures = await countDrawingPictures(zip, path, worksheet.worksheet.drawing)
      lines.push(
        pictures > 0
          ? `[image-only sheet: ${pictures} image${pictures === 1 ? '' : 's'}, no cell data]`
          : '[image-only sheet: a drawing but no cell data]',
      )
    }
    sections.push(lines.join('\n'))
  }
  if (sheets.length > 0 && sections.length === 0) {
    throw new Error(
      relsXml === undefined
        ? `Invalid xlsx: xl/_rels/workbook.xml.rels is missing, so none of the ` +
            `${sheets.length} declared sheet${sheets.length === 1 ? '' : 's'} can be resolved`
        : `Invalid xlsx: no sheet relationship in xl/_rels/workbook.xml.rels resolves to a ` +
            `readable worksheet part (${sheets.length} declared)`,
    )
  }
  const body = sections.join('\n\n')
  if (sheetsWithData > 0 || imageOnlySheets === 0) return body
  const n = sections.length
  return `[No extractable text: none of the ${n} sheet${n === 1 ? '' : 's'} holds cell data; the content is in embedded images, which this extraction does not read.]\n\n${body}`
}

function countElements(value: unknown, name: string): number {
  if (Array.isArray(value)) return value.reduce((n, item) => n + countElements(item, name), 0)
  if (value === null || typeof value !== 'object') return 0
  return Object.entries(value).reduce((n, [key, child]) => {
    const matches = key === name ? (Array.isArray(child) ? child.length : 1) : 0
    return n + matches + countElements(child, name)
  }, 0)
}

async function countDrawingPictures(
  zip: JSZip,
  sheetPath: string,
  drawing: Record<string, unknown>,
): Promise<number> {
  const relsPath = sheetPath.replace(/([^/]+)$/, '_rels/$1.rels')
  const relsXml = await zipText(zip, relsPath)
  if (!relsXml) return 0
  const rels = parser.parse(relsXml) as Record<string, any>
  const wanted = relationshipId(drawing)
  for (const rel of asArray(rels.Relationships?.Relationship) as Array<Record<string, unknown>>) {
    if (String(rel['@_Id'] ?? '') !== wanted) continue
    const drawingXml = await zipText(zip, resolveTarget(sheetPath, String(rel['@_Target'] ?? '')))
    return drawingXml ? countElements(parser.parse(drawingXml), 'pic') : 0
  }
  return 0
}
