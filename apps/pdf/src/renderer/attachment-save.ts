export interface AttachmentChanges {
  add: { name: string; bytesBase64: string }[]
  remove: string[]
}

export const noAttachmentChanges = (): AttachmentChanges => ({ add: [], remove: [] })

// Rebase the *latest intent*, not just the additions. In particular, undoing
// a submitted removal while writing must restore the original attachment.
export function rebaseAttachments(
  original: ReadonlyMap<string, string>,
  submitted: AttachmentChanges,
  latest: AttachmentChanges,
): AttachmentChanges {
  if (submitted === latest) return noAttachmentChanges()
  if (!submitted.add.length && !submitted.remove.length) return latest
  const affected = new Set([...submitted.remove, ...submitted.add.map((a) => a.name)])
  const remaining = {
    add: latest.add.filter((a) => !affected.has(a.name)),
    remove: latest.remove.filter((name) => !affected.has(name)),
  }
  const contents = (changes: AttachmentChanges) => {
    const result = new Map(original)
    for (const name of changes.remove) result.delete(name)
    for (const a of changes.add) result.set(a.name, a.bytesBase64)
    return result
  }
  const disk = contents(submitted), desired = contents(latest)
  for (const name of affected) {
    const after = desired.get(name)
    if (disk.get(name) === after) continue
    if (disk.has(name)) remaining.remove.push(name)
    if (after !== undefined) remaining.add.push({ name, bytesBase64: after })
  }
  return remaining
}
