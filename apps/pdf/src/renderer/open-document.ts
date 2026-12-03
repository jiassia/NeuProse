import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs'
import { DOC_OPTS } from './view-config'

export function loadPdfForView(bytes: Uint8Array, password?: string) {

  return getDocument({ data: bytes.slice(), password, ...DOC_OPTS })
}
