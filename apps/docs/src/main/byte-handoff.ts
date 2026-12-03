import { randomUUID } from 'node:crypto'
import { LAZY_MEDIA_SCHEME } from '@neuprose/docx-engine/lazy-media'

const HANDOFF_HOST = 'handoff'

const HANDOFF_TTL_MS = 60_000

const MAX_PENDING_HANDOFFS = 8

const MAX_PENDING_HANDOFF_BYTES = 1024 * 1024 * 1024

const pending = new Map<string, { bytes: Buffer; timer: ReturnType<typeof setTimeout> }>()
let pendingBytes = 0

function dropPending(token: string): void {
  const entry = pending.get(token)
  if (!entry) return
  clearTimeout(entry.timer)
  pending.delete(token)
  pendingBytes -= entry.bytes.length
}

function evictFor(bytes: Buffer): void {
  while (
    pending.size + 1 > MAX_PENDING_HANDOFFS ||
    pendingBytes + bytes.length > MAX_PENDING_HANDOFF_BYTES
  ) {
    const oldest = pending.keys().next()
    if (oldest.done) return
    dropPending(oldest.value)
  }
}

export function handOffBytes(bytes: Buffer): string {
  evictFor(bytes)
  const token = randomUUID()
  const timer = setTimeout(() => dropPending(token), HANDOFF_TTL_MS)
  timer.unref?.()
  pending.set(token, { bytes, timer })
  pendingBytes += bytes.length
  return `${LAZY_MEDIA_SCHEME}://${HANDOFF_HOST}/${token}`
}

export function takeHandoff(url: string): Buffer | null {
  const prefix = `${LAZY_MEDIA_SCHEME}://${HANDOFF_HOST}/`
  if (!url.startsWith(prefix)) return null
  const token = url.slice(prefix.length)
  const entry = pending.get(token)
  if (!entry) return null
  dropPending(token)
  return entry.bytes
}

export function pendingHandoffCount(): number {
  return pending.size
}
