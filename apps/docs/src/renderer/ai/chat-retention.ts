export const MAX_ROLLBACK_SNAPSHOTS = 5

export const MAX_CHAT_ENTRIES = 60

export function boundChatHistory<T extends { snapshot?: unknown }>(entries: readonly T[]): T[] {
  const kept =
    entries.length > MAX_CHAT_ENTRIES ? entries.slice(entries.length - MAX_CHAT_ENTRIES) : entries

  let keptSnapshots = 0
  let released = false
  const out: T[] = new Array(kept.length)
  for (let i = kept.length - 1; i >= 0; i--) {
    const entry = kept[i]!
    if (entry.snapshot !== undefined) {
      keptSnapshots++
      if (keptSnapshots > MAX_ROLLBACK_SNAPSHOTS) {

        out[i] = { ...entry, snapshot: undefined } as T
        released = true
        continue
      }
    }
    out[i] = entry
  }
  if (released || kept !== entries) return out
  return entries as T[]
}
