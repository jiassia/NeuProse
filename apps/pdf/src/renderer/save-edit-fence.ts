/**
 * A close acknowledgement must still describe the edit generation actually
 * submitted, not just a render snapshot taken before the async disk write.
 */
export function createPdfSaveEditFence() {
  let generation = 0
  return {
    changed: () => { generation++ },
    capture: () => generation,
    canClose: (submitted: number, hasUnsavedDraftOrAttachment: boolean) =>
      generation === submitted && !hasUnsavedDraftOrAttachment,
  }
}
