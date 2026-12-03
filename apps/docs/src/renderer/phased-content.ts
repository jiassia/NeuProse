import type { PmNode } from './editor/convert'

export interface PhasedContentHost {

  setContent(doc: PmNode): void

  appendNodes(nodes: PmNode[]): void
  isDestroyed(): boolean
  resetHistory(): void

  setLoading(loading: boolean): void
  getDirty(): boolean
  setDirty(dirty: boolean): void
}

export const PHASED_CONTENT_SETTLED_EVENT = 'neuprose:phased-content-settled'

export const PHASE1_BLOCKS = 64

export const PHASE_CHUNK_BLOCKS = 128

export const PHASED_MIN_BLOCKS = 192

let token = 0
let settled: Promise<void> = Promise.resolve()

let cancelPending: (() => void) | null = null

export function waitForFullContent(): Promise<void> {
  return settled
}

export function isPhasedContentPending(): boolean {
  return cancelPending !== null
}

export function cancelPhasedContent(): void {
  token++
  cancelPending?.()
  cancelPending = null
}

export const PAINTED_FRAME_FALLBACK_MS = 80
const nextPaintedFrame = (cb: () => void): void => {
  let done = false
  let raf2 = 0
  const fire = (): void => {
    if (done) return
    done = true
    clearTimeout(timer)
    cancelAnimationFrame(raf1)
    cancelAnimationFrame(raf2)
    cb()
  }
  const raf1 = requestAnimationFrame(() => {
    raf2 = requestAnimationFrame(fire)
  })
  const timer = setTimeout(fire, PAINTED_FRAME_FALLBACK_MS)
}

export function setContentPhased(
  host: PhasedContentHost,
  pmDoc: PmNode,
  schedule: (cb: () => void) => void = nextPaintedFrame,
): void {
  cancelPhasedContent()
  const content = pmDoc.content ?? []
  const my = ++token
  if (content.length <= PHASED_MIN_BLOCKS) {
    host.setContent(pmDoc)
    return
  }
  host.setContent({ ...pmDoc, content: content.slice(0, PHASE1_BLOCKS) })
  let settle!: () => void
  settled = new Promise<void>((resolve) => (settle = resolve))
  host.setLoading(true)
  cancelPending = () => {
    host.setLoading(false)
    settle()
  }
  let index = PHASE1_BLOCKS

  let remounted = false
  const finish = () => {
    if (my !== token) return

    if (!host.isDestroyed() && (remounted || !host.getDirty())) host.resetHistory()
    cancelPending = null
    host.setLoading(false)
    settle()
    if (typeof document !== 'undefined')
      document.dispatchEvent(new Event(PHASED_CONTENT_SETTLED_EVENT))
  }
  const appendChunk = () => {
    if (my !== token) return
    if (host.isDestroyed()) return finish()
    const chunk = content.slice(index, index + PHASE_CHUNK_BLOCKS)
    index += chunk.length
    const wasDirty = host.getDirty()
    try {
      host.appendNodes(chunk)
    } catch {

      remounted = true
      try {
        host.setContent(pmDoc)
      } catch {

      }
      host.setDirty(wasDirty)
      return finish()
    }
    host.setDirty(wasDirty)
    if (index < content.length) schedule(appendChunk)
    else finish()
  }
  schedule(appendChunk)
}
