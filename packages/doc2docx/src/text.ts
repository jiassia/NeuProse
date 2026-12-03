import { LegacyDocError } from './errors'
import type { PieceTable } from './clx'

export interface LegacyDocText {

  rawText: string

  text: string

  paragraphs: string[]
}

const CP1252_HIGH: Record<number, string> = {
  0x80: '\u20ac',
  0x82: '\u201a',
  0x83: '\u0192',
  0x84: '\u201e',
  0x85: '\u2026',
  0x86: '\u2020',
  0x87: '\u2021',
  0x88: '\u02c6',
  0x89: '\u2030',
  0x8a: '\u0160',
  0x8b: '\u2039',
  0x8c: '\u0152',
  0x8e: '\u017d',
  0x91: '\u2018',
  0x92: '\u2019',
  0x93: '\u201c',
  0x94: '\u201d',
  0x95: '\u2022',
  0x96: '\u2013',
  0x97: '\u2014',
  0x98: '\u02dc',
  0x99: '\u2122',
  0x9a: '\u0161',
  0x9b: '\u203a',
  0x9c: '\u0153',
  0x9e: '\u017e',
  0x9f: '\u0178',
}

const REPLACEMENT = '\ufffd'

function decodeCompressed(bytes: Uint8Array): string {
  const chunks: string[] = []
  for (const byte of bytes) {
    if (byte < 0x80) chunks.push(String.fromCharCode(byte))
    else if (byte < 0xa0) chunks.push(CP1252_HIGH[byte] ?? REPLACEMENT)
    else chunks.push(String.fromCharCode(byte))
  }
  return chunks.join('')
}

function decodeUtf16Le(bytes: Uint8Array): string {
  const units: number[] = []
  for (let offset = 0; offset + 1 < bytes.length; offset += 2)
    units.push(bytes[offset]! | (bytes[offset + 1]! << 8))
  const chunks: string[] = []
  for (let offset = 0; offset < units.length; offset += 4096)
    chunks.push(String.fromCharCode(...units.slice(offset, offset + 4096)))
  return chunks.join('')
}

const FIELD_INSTRUCTION_START = '\u0013'
const FIELD_SEPARATOR = '\u0014'
const FIELD_END = '\u0015'

export interface WordControlMapper {

  map(text: string): string
}

export function createWordControlMapper(): WordControlMapper {
  const fields: Array<'instruction' | 'result'> = []
  return {
    map(text: string): string {
      let out = ''
      for (const char of text) {
        if (char === FIELD_INSTRUCTION_START) {
          fields.push('instruction')
          continue
        }
        if (char === FIELD_SEPARATOR) {
          if (fields.length > 0) fields[fields.length - 1] = 'result'
          continue
        }
        if (char === FIELD_END) {
          fields.pop()
          continue
        }
        if (fields.includes('instruction')) continue
        switch (char) {
          case '\t':
          case '\n':
            out += char
            break
          case '\u0007':
            out += '\t'
            break
          case '\u000b':
            out += '\n'
            break
          case '\u000c':
            out += '\f'
            break
          case '\u001e':
            out += '-'
            break
          case '\u001f':
          case '\u0001':
          case '\u0002':
          case '\u0005':
          case '\u0008':
            break
          default:
            if (char.charCodeAt(0) < 0x20) break
            out += char
        }
      }
      return out
    },
  }
}

export function mapWordControlChars(paragraph: string): string {
  return createWordControlMapper().map(paragraph)
}

export function extractBodyText(
  wordDocument: Uint8Array,
  pieceTable: PieceTable,
  ccpText: number,
): LegacyDocText {
  const chunks: string[] = []
  let remaining = ccpText
  for (const piece of pieceTable.pieces) {
    if (remaining <= 0) break
    const chars = Math.min(piece.cpEnd - piece.cpStart, remaining)
    if (chars <= 0) continue
    if (piece.compressed) {
      chunks.push(decodeCompressed(wordDocument.subarray(piece.fc, piece.fc + chars)))
    } else {
      chunks.push(decodeUtf16Le(wordDocument.subarray(piece.fc, piece.fc + chars * 2)))
    }
    remaining -= chars
  }
  if (remaining > 0)
    throw new LegacyDocError(
      'bad_piece_table',
      `the piece table covers ${ccpText - remaining} of the ${ccpText} body characters`,
    )
  return textFromRaw(chunks.join(''))
}

export function textFromRaw(rawText: string): LegacyDocText {
  const paragraphs = rawText.split('\r').map(mapWordControlChars)
  return { rawText, text: paragraphs.join('\n'), paragraphs }
}

export function normalizeSectionMarks(rawText: string, sectionEndCps: number[]): string {
  let out = rawText
  for (const cp of sectionEndCps) {
    if (cp <= 0 || cp > out.length || out[cp - 1] !== '\u000c') continue
    out = out.slice(0, cp - 1) + '\r' + out.slice(cp)
  }
  return out
}

export function decodeWordDocumentRange(
  wordDocument: Uint8Array,
  pieceTable: PieceTable,
  cpStart: number,
  cpEnd: number,
): string {
  const total = pieceTable.cps.at(-1) ?? 0
  if (!Number.isInteger(cpStart) || !Number.isInteger(cpEnd) || cpStart < 0 || cpEnd < cpStart)
    throw new LegacyDocError('bad_piece_table', `the text range ${cpStart}..${cpEnd} is invalid`)
  if (cpEnd > total)
    throw new LegacyDocError(
      'bad_piece_table',
      `the text range ${cpStart}..${cpEnd} lies outside the document's ${total} characters`,
    )
  const chunks: string[] = []
  for (const piece of pieceTable.pieces) {
    const width = piece.compressed ? 1 : 2
    const start = Math.max(cpStart, piece.cpStart)
    const end = Math.min(cpEnd, piece.cpEnd)
    if (end <= start) continue
    const byteStart = piece.fc + (start - piece.cpStart) * width
    const byteEnd = byteStart + (end - start) * width
    if (byteEnd > wordDocument.length)
      throw new LegacyDocError(
        'bad_piece_table',
        `the text range ${cpStart}..${cpEnd} points outside the WordDocument stream`,
      )
    chunks.push(
      piece.compressed
        ? decodeCompressed(wordDocument.subarray(byteStart, byteEnd))
        : decodeUtf16Le(wordDocument.subarray(byteStart, byteEnd)),
    )
  }
  return chunks.join('')
}
