import { encodeXlsxEscapes } from './xlsx-escapes'

const DELIMITERS = [',', ';', '\t'] as const

export const MAX_CSV_ROWS = 1_048_576
export const MAX_CSV_COLS = 16_384

const LEGACY_CHARSETS = ['gb18030', 'shift_jis', 'big5', 'euc-kr', 'windows-1252'] as const

function decode(bytes: Uint8Array, charset: string, fatal = false): string | null {
  try {
    return new TextDecoder(charset, { fatal }).decode(bytes)
  } catch {
    return null
  }
}

function score(text: string): number {
  let value = 0
  for (const character of text) {
    const code = character.codePointAt(0) ?? 0
    if (character === '�') value -= 20
    else if (code < 0x20 && character !== '\n' && character !== '\r' && character !== '\t')
      value -= 10
    else if (code < 0x7f) value += 1

    else if (code >= 0xff61 && code <= 0xff9f) value -= 2
    else if (
      (code >= 0x3000 && code <= 0x9fff) ||
      (code >= 0xac00 && code <= 0xd7af) ||
      (code >= 0xff00 && code <= 0xffef)
    )
      value += 2
  }
  return value
}

function sniffUtf16WithoutBom(bytes: Uint8Array): 'utf-16le' | 'utf-16be' | null {
  const sample = bytes.subarray(0, Math.min(bytes.length, 1024))
  let pairs = 0
  let evenNul = 0
  let oddNul = 0
  for (let i = 0; i + 1 < sample.length; i += 2) {
    pairs += 1
    if (sample[i] === 0) evenNul += 1
    if (sample[i + 1] === 0) oddNul += 1
  }
  if (pairs < 2) return null
  if ((evenNul + oddNul) / (pairs * 2) < 0.05) return null
  return oddNul >= evenNul ? 'utf-16le' : 'utf-16be'
}

export function decodeCsvBuffer(bytes: Uint8Array, preferred?: string): string {
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return decode(bytes.subarray(3), 'utf-8') ?? ''
  }
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return decode(bytes.subarray(2), 'utf-16le') ?? ''
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return decode(bytes.subarray(2), 'utf-16be') ?? ''
  const bomless = sniffUtf16WithoutBom(bytes)
  if (bomless) return decode(bytes, bomless) ?? ''

  const utf8 = decode(bytes, 'utf-8', true)
  if (utf8 !== null) return utf8

  let best = decode(bytes, 'utf-8') ?? ''
  let bestScore = score(best)
  const utf16 = ['utf-16le', 'utf-16be'] as const
  const candidates = preferred ? [preferred, ...LEGACY_CHARSETS] : LEGACY_CHARSETS

  for (const charset of [...utf16, ...candidates]) {
    const candidate = decode(bytes, charset)
    if (candidate === null) continue
    const candidateScore = score(candidate)
    if (candidateScore > bestScore) {
      best = candidate
      bestScore = candidateScore
    }
  }
  return best
}

const SEP_DECLARATION = /^\uFEFF?sep=(.)\r?\n/i

export function splitSepDeclaration(text: string): { text: string; delimiter?: string } {
  const match = SEP_DECLARATION.exec(text)
  if (!match) return { text }
  return { text: text.slice(match[0].length), delimiter: match[1]! }
}

export function sniffDelimiter(input: string): string {
  const { text, delimiter } = splitSepDeclaration(input)
  if (delimiter !== undefined) return delimiter
  const sample = text
    .slice(0, 64 * 1024)
    .split(/\r?\n/)
    .slice(0, 20)
  const counts = new Map<string, number>(DELIMITERS.map((d) => [d, 0]))

  let quoted = false
  for (const line of sample) {
    for (let index = 0; index < line.length; index += 1) {
      const character = line[index]
      if (character === undefined) continue
      if (character === '"') {

        if (quoted && line[index + 1] === '"') {
          index += 1
        } else {
          quoted = !quoted
        }
      } else if (!quoted && counts.has(character)) {
        counts.set(character, (counts.get(character) ?? 0) + 1)
      }
    }
  }
  let best: string = DELIMITERS[0]
  let bestCount = -1
  for (const delimiter of DELIMITERS) {
    const count = counts.get(delimiter) ?? 0
    if (count > bestCount) {
      best = delimiter
      bestCount = count
    }
  }
  return best
}

export type CsvImportPhase = 'read' | 'write'

export interface CsvImportProgress {
  readonly phase: CsvImportPhase

  readonly fraction: number
}

export interface CsvImportOptions {

  readonly onProgress?: (progress: CsvImportProgress) => void

  readonly signal?: AbortSignal
}

const PROGRESS_INTERVAL = 256 * 1024

export function* csvRows(
  input: string,
  delimiter: string,
  options?: { readonly onOffset?: (chars: number) => void; readonly signal?: AbortSignal },
): Generator<string[]> {
  const stripped = splitSepDeclaration(input).text
  const text = stripped.startsWith('﻿') ? stripped.slice(1) : stripped

  options?.signal?.throwIfAborted()
  const fail = (msg: string): never => {
    throw new Error(`CSV import rejected: ${msg}`)
  }
  let row: string[] = []
  let field = ''

  let held: string[][] = []
  let rows = 0
  const pushField = (): void => {
    row.push(field)
    if (row.length > MAX_CSV_COLS) fail(`too many columns (cap ${MAX_CSV_COLS})`)
    field = ''
  }
  let quoted = false
  let nextReport = PROGRESS_INTERVAL
  for (let index = 0; index < text.length; index += 1) {
    if (index >= nextReport) {
      options?.signal?.throwIfAborted()
      options?.onOffset?.(index)
      nextReport = index + PROGRESS_INTERVAL
    }
    const character = text[index]
    if (quoted) {
      if (character === '"') {
        if (text[index + 1] === '"') {
          field += '"'
          index += 1
        } else {
          quoted = false
        }
      } else if (character === '\r') {
        if (text[index + 1] === '\n') index += 1
        field += '\n'
      } else {
        field += character
      }
      continue
    }
    if (character === '"' && field === '') {
      quoted = true
    } else if (character === delimiter) {
      pushField()
    } else if (character === '\n' || character === '\r') {
      if (character === '\r' && text[index + 1] === '\n') index += 1
      pushField()
      rows += 1
      if (rows > MAX_CSV_ROWS) fail(`too many rows (cap ${MAX_CSV_ROWS})`)
      const finished = row
      row = []
      if (finished.every((cell) => cell === '')) {
        held.push(finished)
        continue
      }
      for (const pending of held) yield pending
      held = []
      yield finished
    } else {
      field += character
    }
  }
  if (field !== '' || row.length > 0) {
    pushField()
    rows += 1
    if (rows > MAX_CSV_ROWS) fail(`too many rows (cap ${MAX_CSV_ROWS})`)
    const finished = row

    if (!finished.every((cell) => cell === '')) {
      for (const pending of held) yield pending
      yield finished
    }
  }
}

export function parseCsv(input: string, delimiter = sniffDelimiter(input)): string[][] {
  return [...csvRows(input, delimiter)]
}

export function isNumericCell(value: string): boolean {
  if (!/^-?(?:(?:0|[1-9][0-9]*)(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?$/.test(value))
    return false
  if (!/[.eE]/.test(value) && value.replace(/^-/, '').length > 15) return false
  return Number.isFinite(Number(value))
}

export function escapeXml(value: string): string {
  return value
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
}

function columnLabel(column: number): string {
  let label = ''
  let remaining = column + 1
  while (remaining > 0) {
    remaining -= 1
    label = String.fromCharCode(65 + (remaining % 26)) + label
    remaining = Math.floor(remaining / 26)
  }
  return label
}

export interface CsvGridShape {
  readonly rows: number
  readonly columns: number
}

function noteColumn(columns: number, row: readonly string[]): number {
  for (let index = row.length - 1; index >= 0; index -= 1) {
    if (row[index] !== '') return Math.max(columns, index + 1)
  }
  return columns
}

function shapeOfRows(rows: readonly (readonly string[])[]): CsvGridShape {
  let columns = 1
  for (const row of rows) columns = noteColumn(columns, row)
  return { rows: rows.length, columns }
}

export function csvGridShape(
  input: string,
  delimiter: string,
  options?: CsvImportOptions,
): CsvGridShape {
  let rows = 0
  let columns = 1
  const total = Math.max(input.length, 1)
  const scan = {
    onOffset: (chars: number) => options?.onProgress?.({ phase: 'read', fraction: chars / total }),
    ...(options?.signal ? { signal: options.signal } : {}),
  }
  for (const row of csvRows(input, delimiter, scan)) {
    rows += 1
    columns = noteColumn(columns, row)
  }
  options?.onProgress?.({ phase: 'read', fraction: 1 })
  return { rows, columns }
}

export function* worksheetXmlChunks(
  rows: Iterable<readonly string[]>,
  shape: CsvGridShape,
  options?: { readonly onRow?: (rowsWritten: number) => void },
): Generator<string> {
  yield '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
  yield '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
  const lastColumn = columnLabel(Math.max(shape.columns, 1) - 1)
  yield `<dimension ref="A1:${lastColumn}${Math.max(shape.rows, 1)}"/>`
  yield '<sheetData>'
  let rowIndex = 0
  for (const row of rows) {
    const cells: string[] = []
    row.forEach((value, columnIndex) => {
      if (value === '') return
      const reference = `${columnLabel(columnIndex)}${rowIndex + 1}`
      cells.push(
        isNumericCell(value)
          ? `<c r="${reference}"><v>${Number(value)}</v></c>`
          : `<c r="${reference}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(encodeXlsxEscapes(value))}</t></is></c>`,
      )
    })
    if (cells.length > 0) yield `<row r="${rowIndex + 1}">${cells.join('')}</row>`
    rowIndex += 1
    options?.onRow?.(rowIndex)
  }
  yield '</sheetData></worksheet>'
}

export function buildWorksheetXml(rows: readonly (readonly string[])[]): string {
  return [...worksheetXmlChunks(rows, shapeOfRows(rows))].join('')
}

export function resolveImportDelimiter(csvText: string): string {
  const declared = splitSepDeclaration(csvText).delimiter
  if (declared !== undefined) return declared
  const sniffed = sniffDelimiter(csvText)
  if (sniffed === ',') return sniffed
  const sniffedRows = parseCsv(csvText, sniffed)
  if (sniffedRows.length === 0 || sniffedRows[0]!.length !== 1) return sniffed
  if (bodyRowsAgreeOnWidth(sniffedRows.slice(1))) return sniffed
  if (parseCsv(csvText, ',').every((row) => row.length === 1)) return ','
  return sniffed
}

const TABLE_WIDTH_AGREEMENT = 0.6

function bodyRowsAgreeOnWidth(rows: readonly (readonly string[])[]): boolean {
  const widths = new Map<number, number>()
  for (const row of rows)
    if (row.length > 1) widths.set(row.length, (widths.get(row.length) ?? 0) + 1)
  const dominant = Math.max(0, ...widths.values())
  return dominant >= 2 && dominant >= rows.length * TABLE_WIDTH_AGREEMENT
}
