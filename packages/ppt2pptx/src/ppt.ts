import { LegacyPptError } from './errors'
import {
  PPT_TYPES,
  type PptRecord,
  decodeTextBytes,
  decodeTextChars,
  isRecordContainer,
  payloadOf,
  walkRecords,
} from './records'

const MAX_SLIDES = 4096

const MAX_RECORD_DEPTH = 64

const MAX_EDIT_CHAIN = 1024

const MAX_TEXT_SEQUENCES = 100_000

const DEFAULT_SLIDE_WIDTH = 5760
const DEFAULT_SLIDE_HEIGHT = 4320
const MAX_SLIDE_MASTER_UNITS = 1_000_000

const CURRENT_USER_TOKEN = 0xe391c05f

export const ENCRYPTED_CURRENT_USER_TOKEN = 0xf3d1c4df

export interface PptSlideText {

  kind: number
  text: string
}

export interface PptSlide {
  textSequences: PptSlideText[]
}

export interface PptPresentation {
  slides: PptSlide[]

  slideWidth: number
  slideHeight: number
}

export interface PersistChain {
  directory: Map<number, number>

  docPersistId: number | null
}

export interface CurrentUserInfo {
  headerToken: number
  editOffset: number | null
}

export function currentUserInfo(currentUser: Uint8Array): CurrentUserInfo | null {
  for (const record of walkRecords(currentUser)) {
    if (record.type !== PPT_TYPES.currentUserAtom) continue
    const payload = payloadOf(currentUser, record)
    if (payload.length < 12) return { headerToken: 0, editOffset: null }
    const view = viewOf(payload)
    return {
      headerToken: view.getUint32(4, true),
      editOffset: view.getUint32(8, true) || null,
    }
  }
  return null
}

export function buildPersistChain(
  document: Uint8Array,
  currentUser: Uint8Array | null,
): PersistChain {
  const directory = new Map<number, number>()
  let docPersistId: number | null = null
  const info = currentUser ? currentUserInfo(currentUser) : null
  if (!info || info.headerToken !== CURRENT_USER_TOKEN || info.editOffset === null) {
    return { directory, docPersistId }
  }
  let editOffset: number | null = info.editOffset
  for (let edits = 0; editOffset !== null && edits < MAX_EDIT_CHAIN; edits++) {
    const edit = recordAt(document, editOffset)
    if (!edit || edit.type !== PPT_TYPES.userEditAtom || edit.length < 28) {

      if (edits === 0) throw new LegacyPptError('bad_persist', `no UserEditAtom at ${editOffset}`)
      break
    }
    const view = viewOf(payloadOf(document, edit))
    if (edits === 0) {
      const docRef = view.getUint32(16, true)
      if (docRef > 0) docPersistId = docRef
    }
    readPersistDirectory(document, view.getUint32(12, true), directory)
    editOffset = view.getUint32(8, true) || null
  }
  return { directory, docPersistId }
}

function readPersistDirectory(
  document: Uint8Array,
  offset: number,
  directory: Map<number, number>,
): void {
  let at = offset
  for (let blocks = 0; blocks < MAX_EDIT_CHAIN; blocks++) {
    const record = recordAt(document, at)
    if (!record || record.type !== PPT_TYPES.persistPtrIncrementalBlock) return
    const payload = payloadOf(document, record)
    const view = viewOf(payload)
    let cursor = 0
    while (cursor + 4 <= payload.length) {
      const header = view.getUint32(cursor, true)
      cursor += 4
      const persistId = header & 0xfffff
      const count = header >>> 20
      if (count === 0 || cursor + count * 4 > payload.length) {
        throw new LegacyPptError('bad_persist', 'a persist directory entry runs off its block')
      }
      for (let index = 0; index < count; index++) {
        const streamOffset = view.getUint32(cursor, true)
        cursor += 4
        const id = persistId + index

        if (streamOffset < document.length && !directory.has(id)) {
          directory.set(id, streamOffset)
        }
      }
    }

    at = record.offset + record.length
  }
}

export function parsePptPresentation(
  document: Uint8Array,
  currentUser: Uint8Array | null,
): PptPresentation {
  const { directory, docPersistId } = buildPersistChain(document, currentUser)
  const chained = directory.size > 0
  const at = (persistId: number): PptRecord | null => {
    const offset = directory.get(persistId)
    return offset === undefined ? null : recordAt(document, offset)
  }

  let documentRecord: PptRecord | null = null
  if (docPersistId !== null) {
    documentRecord = at(docPersistId)
    if (!documentRecord || documentRecord.type !== PPT_TYPES.documentContainer) {
      throw new LegacyPptError(
        'bad_persist',
        `docPersistIdRef ${docPersistId} is not a DocumentContainer`,
      )
    }
  } else if (!chained) {

    for (const record of walkRecords(document)) {
      if (record.type === PPT_TYPES.documentContainer) {
        documentRecord = record
        break
      }
    }
  }
  if (!documentRecord) throw new LegacyPptError('corrupt', 'no DocumentContainer')

  const children = [
    ...walkRecords(document, documentRecord.offset, documentRecord.offset + documentRecord.length),
  ]

  let slideWidth = DEFAULT_SLIDE_WIDTH
  let slideHeight = DEFAULT_SLIDE_HEIGHT
  for (const record of children) {
    if (record.type !== PPT_TYPES.documentAtom || record.length < 8) continue
    const view = viewOf(payloadOf(document, record))
    const cx = view.getUint32(0, true)
    const cy = view.getUint32(4, true)
    if (cx > 0 && cy > 0 && cx <= MAX_SLIDE_MASTER_UNITS && cy <= MAX_SLIDE_MASTER_UNITS) {
      slideWidth = cx
      slideHeight = cy
    }
  }

  const slideEntries: { persistIdRef: number; outline: PptSlideText[] }[] = []
  for (const record of children) {
    if (record.type !== PPT_TYPES.slideListWithText || record.instance !== 0) continue
    let entry: { persistIdRef: number; outline: PptSlideText[] } | null = null
    let pendingKind: number | null = null
    for (const inner of walkRecords(document, record.offset, record.offset + record.length)) {
      if (inner.type === PPT_TYPES.slidePersistAtom) {
        if (inner.length < 4) continue
        const persistIdRef = viewOf(payloadOf(document, inner)).getUint32(0, true)
        entry = { persistIdRef, outline: [] }
        slideEntries.push(entry)
        pendingKind = null
        continue
      }
      if (inner.type === PPT_TYPES.textHeaderAtom) {
        pendingKind = textKindOf(document, inner)
        continue
      }
      if (inner.type !== PPT_TYPES.textCharsAtom && inner.type !== PPT_TYPES.textBytesAtom) continue
      if (!entry || pendingKind === null) continue
      entry.outline.push({ kind: pendingKind, text: textOf(document, inner) })
      pendingKind = null
    }
  }
  if (slideEntries.length > MAX_SLIDES) {
    throw new LegacyPptError('limits_exceeded', `more than ${MAX_SLIDES} slides`)
  }

  const slides: PptSlide[] = []
  if (chained && slideEntries.length > 0) {
    for (const entry of slideEntries) {
      const record = at(entry.persistIdRef)
      if (!record || record.type !== PPT_TYPES.slideContainer) {
        throw new LegacyPptError('bad_slide', `persist id ${entry.persistIdRef}`)
      }
      slides.push(parseSlide(document, record, entry.outline))
    }
  } else {

    const containers: PptRecord[] = []
    if (chained) {
      for (const offset of directory.values()) {
        const record = recordAt(document, offset)
        if (record?.type === PPT_TYPES.slideContainer) containers.push(record)
      }
    } else {
      for (const record of walkRecords(document)) {
        if (record.type === PPT_TYPES.slideContainer) containers.push(record)
      }
    }
    containers.sort((a, b) => a.offset - b.offset)
    if (containers.length > MAX_SLIDES) {
      throw new LegacyPptError('limits_exceeded', `more than ${MAX_SLIDES} slides`)
    }
    for (const [index, record] of containers.entries()) {

      const outline =
        !chained && slideEntries.length === containers.length ? slideEntries[index]!.outline : []
      slides.push(parseSlide(document, record, outline))
    }
  }
  return { slides, slideWidth, slideHeight }
}

function parseSlide(
  document: Uint8Array,
  slideRecord: PptRecord,
  outline: readonly PptSlideText[],
): PptSlide {
  const textSequences: PptSlideText[] = []
  const push = (sequence: PptSlideText): void => {
    if (sequence.text.trim().length === 0) return
    if (textSequences.length >= MAX_TEXT_SEQUENCES) {
      throw new LegacyPptError(
        'limits_exceeded',
        `more than ${MAX_TEXT_SEQUENCES} text sequences on one slide`,
      )
    }
    textSequences.push(sequence)
  }
  for (const sequence of outline) push(sequence)
  for (const sequence of textBoxesOf(document, slideRecord)) push(sequence)
  return { textSequences }
}

function textBoxesOf(document: Uint8Array, slideRecord: PptRecord): PptSlideText[] {
  const out: PptSlideText[] = []
  collectTextBoxes(document, slideRecord.offset, slideRecord.offset + slideRecord.length, 0, out)
  return out
}

function collectTextBoxes(
  document: Uint8Array,
  from: number,
  to: number,
  depth: number,
  out: PptSlideText[],
): void {
  if (depth > MAX_RECORD_DEPTH) return
  for (const record of walkRecords(document, from, to)) {
    if (record.type === PPT_TYPES.escherClientTextbox) {
      const text = textOfTextbox(document, record)
      if (text) out.push(text)
      continue
    }
    if (isRecordContainer(record)) {
      collectTextBoxes(document, record.offset, record.offset + record.length, depth + 1, out)
    }
  }
}

function textOfTextbox(document: Uint8Array, record: PptRecord): PptSlideText | null {
  let kind = 4
  let text: string | null = null
  for (const inner of walkRecords(document, record.offset, record.offset + record.length)) {
    if (inner.type === PPT_TYPES.textHeaderAtom) {
      kind = textKindOf(document, inner) ?? kind
      continue
    }
    if (inner.type !== PPT_TYPES.textCharsAtom && inner.type !== PPT_TYPES.textBytesAtom) continue
    text = textOf(document, inner)
  }
  return text === null ? null : { kind, text }
}

function textKindOf(document: Uint8Array, record: PptRecord): number | null {
  const payload = payloadOf(document, record)
  if (payload.length < 4) return null
  return viewOf(payload).getInt32(0, true)
}

function textOf(document: Uint8Array, record: PptRecord): string {
  const payload = payloadOf(document, record)
  return record.type === PPT_TYPES.textCharsAtom
    ? decodeTextChars(payload)
    : decodeTextBytes(payload)
}

function viewOf(payload: Uint8Array): DataView {
  return new DataView(payload.buffer, payload.byteOffset, payload.byteLength)
}

function recordAt(stream: Uint8Array, offset: number): PptRecord | null {
  if (offset < 0 || offset + 8 > stream.length) return null
  const head = stream[offset]! | (stream[offset + 1]! << 8)
  const type = stream[offset + 2]! | (stream[offset + 3]! << 8)
  const length = viewOf(stream.subarray(offset + 4, offset + 8)).getUint32(0, true)
  if (offset + 8 + length > stream.length) return null
  return { version: head & 0x000f, instance: head >> 4, type, length, offset: offset + 8 }
}
