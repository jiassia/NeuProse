import { PDFDocument, StandardFonts, type PDFEmbeddedPage, type PDFFont } from 'pdf-lib'
import { findFontCovering } from './font-locate'

export const MEASURE_LABEL_SIZE = 9
export type MeasureLabel =
  | { kind: 'standard'; text: string; font: PDFFont }
  | { kind: 'embedded'; page: PDFEmbeddedPage; bottom: number }

function permitsFontSubset(bytes: Buffer): boolean {
  if (bytes.length < 12) return false
  const count = bytes.readUInt16BE(4)
  for (let index = 0; index < count; index += 1) {
    const record = 12 + index * 16
    if (record + 16 > bytes.length) return false
    if (bytes.toString('ascii', record, record + 4) !== 'OS/2') continue
    const offset = bytes.readUInt32BE(record + 8)
    if (bytes.readUInt32BE(record + 12) < 10 || offset + 10 > bytes.length) return false
    const embeddingFlags = bytes.readUInt16BE(offset + 8)
    // fsType disallows a vector subset for restricted, no-subsetting and bitmap-only fonts.
    return (embeddingFlags & 0x0302) === 0
  }
  return false
}

export function createMeasureLabelWriter(doc: PDFDocument) {
  let standard: PDFFont | undefined
  const forms = new Map<string, MeasureLabel>()

  return async (text: string, color: [number, number, number]): Promise<MeasureLabel> => {
    standard ??= await doc.embedFont(StandardFonts.Helvetica)
    const chars = new Set(standard.getCharacterSet())
    if ([...text].every((char) => chars.has(char.codePointAt(0)!))) {
      return { kind: 'standard', text, font: standard }
    }

    const key = `${color.join(',')}:${text}`
    const existing = forms.get(key)
    if (existing) return existing

    const bytes = findFontCovering(text)
    if (bytes && permitsFontSubset(bytes)) {
      const { createTextAppearance } = await import('./text-edit')
      const result = await createTextAppearance(bytes, text, MEASURE_LABEL_SIZE,
        color.map((value) => Math.round(value * 255)) as [number, number, number])
      const source = await PDFDocument.load(result.bytes)
      const [left, bottom, right, top] = result.bounds
      const page = await doc.embedPage(source.getPage(0), {
        left: left - 1, bottom: bottom - 1, right: right + 1, top: top + 1,
      })
      const form: MeasureLabel = { kind: 'embedded', page, bottom: bottom - 1 }
      forms.set(key, form)
      return form
    }

    // The annotation's Contents retains the full text when the system lacks an embeddable face.
    const fallback = [...text].map((char) => chars.has(char.codePointAt(0)!) ? char : '?').join('')
    return { kind: 'standard', text: fallback, font: standard }
  }
}
