import type { RuntimeRun, RunAttachments } from '../../../../packages/agent-runtime/src/index'
import type { ConversationIndex } from '@neuprose/project-store'
import type { createAgentContextResources } from './agent-context-resources'

type Resources = Pick<ReturnType<typeof createAgentContextResources>, 'presentation' | 'readResource' | 'readImage'>

const imageTypes = new Set(['image/png', 'image/jpeg', 'image/gif', 'image/webp'])

export async function collectRunAttachments(
  run: RuntimeRun,
  index: Pick<ConversationIndex, 'listReferences'>,
  resources: Resources,
  vision: boolean,
  signal: AbortSignal,
): Promise<RunAttachments | undefined> {
  if (run.entryChannel !== 'sidebar' || run.options?.researchPresentation) return
  const current = () => index.listReferences(run.scope).flatMap(ref => {
    if (!ref.canRead || ref.status !== 'active' || ref.providerDisclosure !== 'allowed-by-task-policy') return []
    const item = resources.presentation(run.scope, ref)
    return item?.runId === run.runId ? [{ ...item, referenceId: ref.referenceId }] : []
  })
  const files = current()
  if (!files.length) return
  const entries: RunAttachments['entries'] = []
  let textLeft = 12_000
  for (const file of files) {
    signal.throwIfAborted()
    const { referenceId, size, image } = file
    const name = file.name.split(/[\\/]/).pop()!.replace(/[\p{Cc}\p{Cf}]/gu, '').slice(0, 96)
    const entry: RunAttachments['entries'][number] = { referenceId, name, size, kind: image ? 'image' : 'file' }
    entries.push(entry)
    if (image) {
      entry.status = vision ? 'pending-image' : 'text-only'
      continue
    }
    if (!textLeft) { entry.status = 'paged'; continue }
    try {
      const page = await resources.readResource(run.scope, referenceId, 0, 4096)
      entry.status = page.parseStatus
      entry.textLength = page.totalLength
      if (page.parseStatus !== 'ready') continue
      const length = Buffer.byteLength(JSON.stringify(page.text))
      if (/data:image\/[^,]+;base64,/i.test(page.text)) {
        entry.status = 'embedded-image-data'
        continue
      }
      if (!page.complete || length > textLeft) {
        entry.status = 'paged'
        continue
      }
      entry.text = page.text
      textLeft -= length
    } catch {
      // Never pass filesystem exceptions or private storage paths into model input.
      entry.status = 'unavailable'
    }
  }
  signal.throwIfAborted()
  // A user can remove a reference while another file is being read.
  const allowed = new Set(current().map(file => file.referenceId))
  const kept = entries.filter(entry => allowed.has(entry.referenceId))
  if (!kept.length) return
  // Keep pixels out of host.start. Resolve one verified snapshot per worker request.
  const images = new Map(kept.filter(entry => entry.status === 'pending-image')
    .map(entry => [entry.referenceId, entry.size]))
  return {
    entries: kept, omitted: 0,
    canDisclose() {
      const active = new Set(index.listReferences(run.scope)
        .filter(ref => ref.status === 'active' && ref.canRead && ref.providerDisclosure === 'allowed-by-task-policy')
        .map(ref => ref.referenceId))
      return kept.every(entry => active.has(entry.referenceId))
    },
    async readImage(referenceId) {
      const size = images.get(referenceId)
      if (size === undefined || signal.aborted) return
      try {
        const { bytes, mime } = await resources.readImage(run.scope, referenceId)
        if (signal.aborted || !imageTypes.has(mime) || bytes.byteLength !== size) return
        return { mime, data: Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString('base64') }
      } catch { return }
    },
  }
}
