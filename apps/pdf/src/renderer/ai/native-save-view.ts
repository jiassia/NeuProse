import type { PDFDocumentProxy } from 'pdfjs-dist'
import { loadPdfForView } from '../open-document'
import { buildFormCatalog, documentFormFeatures } from '../form-catalog'
import { probePageGeometry } from '../page-probe'
import { buildHeadingOutline } from '../heading-outline'
import type { OutlineNode } from '../OutlinePanel'
import type { StaticFormFillRecord } from '../../shared/ipc'
import type { PdfSaveStageInput } from './native-save'

export async function stagePdfNativeView(input: PdfSaveStageInput) {
  const task = loadPdfForView(input.bytes, input.password)
  let doc: PDFDocumentProxy | undefined
  try {
    doc = await task.promise
    const info = (await doc.getMetadata()).info as {
      EncryptFilterName?: string | null
      IsXFAPresent?: boolean
      Title?: string
      Author?: string
      Subject?: string
      Keywords?: string
    }
    const probe = await probePageGeometry(doc)
    if (probe.failures.length)
      throw new Error(`SAVE_REOPEN_FAILED: PDF.js could not reopen page ${probe.failures[0]!.page}`)
    const formCatalog = await buildFormCatalog(doc)
    const attachments = new Map<string, number>(),
      attachmentBytes = new Map<string, string>()
    for (const [name, file] of (await doc.getAttachments()) ?? new Map()) {
      const content = file.content ?? (await doc.getAttachmentContent(name))
      attachments.set(name, content?.byteLength ?? 0)
      if (content) {
        let text = ''
        for (let index = 0; index < content.length; index += 0x8000)
          text += String.fromCharCode(...content.subarray(index, index + 0x8000))
        attachmentBytes.set(name, btoa(text))
      }
    }
    const embedded = await doc.getOutline()
    const outline = embedded?.length
      ? (embedded as OutlineNode[])
      : await buildHeadingOutline(doc, () => false).catch(() => null)
    return {
      doc,
      pageGeometry: probe.pages,
      formCatalog,
      attachments,
      attachmentBytes,
      sourceBytes: Uint8Array.from(input.bytes),
      byteLength: input.bytes.byteLength,
      docInfo: {
        title: info.Title ?? '',
        author: info.Author ?? '',
        subject: info.Subject ?? '',
        keywords: info.Keywords ?? '',
      },
      formFeatures: documentFormFeatures(info, input.bytes),
      outline,
      outlineGenerated: !embedded?.length && outline !== null,
      staticFormFills: structuredClone(
        input.nativeReceipt.staticFormFills ?? [],
      ) as StaticFormFillRecord[],
      password: input.password,
    }
  } catch (error) {
    void task.destroy()
    throw error
  }
}
export type PdfStagedNativeView = Awaited<ReturnType<typeof stagePdfNativeView>>
