import { LegacyPptError } from './errors'

export const RECORD_HEADER = 8

export interface PptRecord {

  version: number

  instance: number
  type: number

  length: number

  offset: number
}

export const PPT_TYPES = {
  documentContainer: 0x03e8,
  documentAtom: 0x03e9,
  endDocument: 0x03ea,
  slideContainer: 0x03ee,
  slideAtom: 0x03ef,
  notesContainer: 0x03f0,
  slidePersistAtom: 0x03f3,
  mainMasterContainer: 0x03f8,
  textHeaderAtom: 0x0f9f,
  textCharsAtom: 0x0fa0,
  textBytesAtom: 0x0fa8,
  slideListWithText: 0x0ff0,
  userEditAtom: 0x0ff5,
  currentUserAtom: 0x0ff6,
  persistPtrIncrementalBlock: 0x1772,

  escherClientTextbox: 0xf00d,
} as const

export function* walkRecords(
  stream: Uint8Array,
  from = 0,
  to = stream.length,
): Generator<PptRecord> {
  let at = from
  while (at + RECORD_HEADER <= to) {
    const head = stream[at]! | (stream[at + 1]! << 8)
    const type = stream[at + 2]! | (stream[at + 3]! << 8)
    const v = new DataView(stream.buffer, stream.byteOffset + at + 4, 4)
    const length = v.getUint32(0, true)
    const offset = at + RECORD_HEADER
    if (offset + length > to) {
      throw new LegacyPptError('truncated', `record ${type.toString(16)} claims ${length} bytes`)
    }
    yield { version: head & 0x000f, instance: head >> 4, type, length, offset }
    at = offset + length
  }
}

export function payloadOf(stream: Uint8Array, record: PptRecord): Uint8Array {
  return stream.subarray(record.offset, record.offset + record.length)
}

export function isRecordContainer(record: PptRecord): boolean {
  return record.version === 0xf || record.type === PPT_TYPES.escherClientTextbox
}

export function decodeTextChars(payload: Uint8Array): string {
  const text = Buffer.from(payload.buffer, payload.byteOffset, payload.length).toString('utf16le')
  return normalizeRunes(text)
}

export function decodeTextBytes(payload: Uint8Array): string {
  const text = Buffer.from(payload.buffer, payload.byteOffset, payload.length).toString('latin1')
  return normalizeRunes(text)
}

const CP1252_SPECIALS: Record<string, string> = {
  '\u0091': '\u2018',
  '\u0092': '\u2019',
  '\u0093': '\u201c',
  '\u0094': '\u201d',
  '\u0095': '\u2022',
  '\u0096': '\u2013',
  '\u0097': '\u2014',
}

function normalizeRunes(text: string): string {
  return [...text]
    .map((ch) => {
      if (ch === '\u000b') return '\n'

      if (ch === '\u001e' || ch === '\u001f') return ' '
      return CP1252_SPECIALS[ch] ?? ch
    })
    .join('')
    .replace(/\r\n?/g, '\n')
}
