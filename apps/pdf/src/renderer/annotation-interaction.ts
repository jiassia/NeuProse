export interface PdfNoteDraft {
  origIdx: number
  at: [number, number]
  text: string
}

export function noteDraftBlocksSave(draft: PdfNoteDraft | null): boolean {
  return Boolean(draft?.text?.trim())
}

/** An unrelated click can dismiss an empty placement, but never typed content. */
export function dismissEmptyNoteDraft(draft: PdfNoteDraft | null): PdfNoteDraft | null {
  return noteDraftBlocksSave(draft) ? draft : null
}

export function placeNoteDraft(
  current: PdfNoteDraft | null,
  origIdx: number,
  at: [number, number],
): PdfNoteDraft {
  return current && noteDraftBlocksSave(current) ? current : { origIdx, at, text: '' }
}

/** Arming is only consumed by a drag begun in the real PDF text/OCR layer. */
export function canStartHighlight(target: EventTarget | null, button: number): boolean {
  return button === 0 && target instanceof Element &&
    target.closest('.pdf-page .textLayer, .pdf-page .pdf-ocr-layer') !== null
}
