import { createHash } from 'node:crypto'
import { commitSaved, type OpenedPptx } from '@neuprose/pptx-engine'
import type { Session } from './session-state'

function revision(session: Session): string {
  const hash = createHash('sha256')
  hash.update(JSON.stringify({ generation: session.agentRevision ?? 0, deck: session.opened.deck }))
  for (const [path, bytes] of [...session.opened.archive.entries].sort(([a], [b]) =>
    a.localeCompare(b),
  )) {
    hash.update(`${path.length}:${path}:${bytes.byteLength}:`)
    hash.update(bytes)
  }
  return hash.digest('hex')
}

export function captureSlidesSaveSnapshot(session: Session): {
  opened: OpenedPptx
  finish(): { stillDirty: boolean }
} {
  const capturedRevision = revision(session)
  const archive = Object.create(
    Object.getPrototypeOf(session.opened.archive),
  ) as OpenedPptx['archive']
  Object.assign(archive, {
    entries: new Map(
      [...session.opened.archive.entries].map(([path, bytes]) => [path, new Uint8Array(bytes)]),
    ),
    originalHash: session.opened.archive.originalHash,
  })
  const opened: OpenedPptx = { deck: structuredClone(session.opened.deck), archive }
  return {
    opened,
    finish() {
      if (revision(session) !== capturedRevision) return { stillDirty: true }
      commitSaved(session.opened)
      session.metaDirty = false
      return { stillDirty: false }
    },
  }
}
