import { PDFDocument } from 'pdf-lib'

const A4_SIZE: [number, number] = [595.28, 841.89]

export async function blankPdfBuffer(): Promise<Buffer> {
  const doc = await PDFDocument.create()
  doc.addPage(A4_SIZE)
  return Buffer.from(await doc.save())
}
