import JSZip from 'jszip'
import { assertDeclaredSizesWithinLimits, assertZipInflatesWithinLimits } from '@neuprose/zip-gate'
import {
  dedupeStyleRefs,
  hasDuplicateStyleRefs,
  hasUniversalMeasures,
  needsOoxmlNormalization,
  normalizeOoxmlXml,
} from './ooxml-normalize'

export {
  assertDeclaredSizesWithinLimits,
  assertZipInflatesWithinLimits,
  type DeclaredPart,
  type ZipLimits,
} from '@neuprose/zip-gate'
export { DEFAULT_ZIP_LIMITS as DOCX_ZIP_LIMITS } from '@neuprose/zip-gate'

const EOCD_SIG = 0x06054b50
const CENTRAL_SIG = 0x02014b50
const UNICODE_PATH_ID = 0x7075

function neutralizeUnicodePathFields(bytes: Uint8Array): Uint8Array {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  let eocd = -1
  const stop = Math.max(0, bytes.length - 22 - 0xffff)
  for (let i = bytes.length - 22; i >= stop; i--) {
    if (view.getUint32(i, true) === EOCD_SIG) {
      eocd = i
      break
    }
  }
  if (eocd < 0) return bytes
  const count = view.getUint16(eocd + 10, true)
  const cdOffset = view.getUint32(eocd + 16, true)
  if (count === 0xffff || cdOffset === 0xffffffff) return bytes
  let out: Uint8Array | null = null
  let p = cdOffset
  for (let i = 0; i < count; i++) {
    if (p + 46 > bytes.length || view.getUint32(p, true) !== CENTRAL_SIG) return out ?? bytes
    const nameLen = view.getUint16(p + 28, true)
    const extraLen = view.getUint16(p + 30, true)
    const commentLen = view.getUint16(p + 32, true)
    let q = p + 46 + nameLen
    const extraEnd = Math.min(q + extraLen, bytes.length)
    while (q + 4 <= extraEnd) {
      const fieldId = view.getUint16(q, true)
      const fieldLen = view.getUint16(q + 2, true)
      if (fieldId === UNICODE_PATH_ID) {
        out ??= new Uint8Array(bytes)
        out[q] = 0xff
        out[q + 1] = 0xff
      }
      q += 4 + fieldLen
    }
    p += 46 + nameLen + extraLen + commentLen
  }
  return out ?? bytes
}

export function assertZipWithinLimits(zip: JSZip): void {
  const files = Object.values(zip.files).filter((f) => !f.dir)
  assertDeclaredSizesWithinLimits(
    files.map((file) => ({
      name: file.name,
      usize:
        (file as unknown as { _data?: { uncompressedSize?: number } })._data?.uncompressedSize ?? 0,
    })),
  )
}

const WORD_PART_RE = /^word\/[^/]+\.xml$/i

const STORY_PART_RE =
  /^word\/(?:document|header\d*|footer\d*|footnotes|endnotes|comments\w*|glossary\/document)\.xml$/i

const NORMALIZE_GATE_PARTS = ['word/document.xml', 'word/_rels/document.xml.rels', '_rels/.rels']

async function normalizeOoxmlParts(zip: JSZip): Promise<void> {
  let needed = false
  for (const path of NORMALIZE_GATE_PARTS) {
    const file = zip.file(path)
    if (file && needsOoxmlNormalization(await file.async('string'))) {
      needed = true
      break
    }
  }
  for (const file of Object.values(zip.files)) {
    if (file.dir) continue
    const story = STORY_PART_RE.test(file.name)
    const wordPart = WORD_PART_RE.test(file.name)
    if (!story && !wordPart && (!needed || !/\.(xml|rels)$/i.test(file.name))) continue
    let xml = await file.async('string')
    const original = xml
    if ((needed || hasUniversalMeasures(xml)) && needsOoxmlNormalization(xml)) {
      xml = normalizeOoxmlXml(xml)
    }
    if (story && hasDuplicateStyleRefs(xml)) xml = dedupeStyleRefs(xml)
    if (xml !== original) zip.file(file.name, xml)
  }
}

export async function loadDocxZip(bytes: Uint8Array): Promise<JSZip> {
  const prepared = neutralizeUnicodePathFields(bytes)

  await assertZipInflatesWithinLimits(prepared)
  const zip = await JSZip.loadAsync(prepared)
  assertZipWithinLimits(zip)
  await normalizeOoxmlParts(zip)
  return zip
}
