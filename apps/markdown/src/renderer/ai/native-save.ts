import type { AgentNativeSaveAdapter } from '../../../../../packages/electron-utils/src/agent-workspace-save-wire'
import { AgentWorkspaceAuthorityError } from '../../../../../packages/electron-utils/src/agent-workspace-wire'

export interface MarkdownSaveSnapshot {
  source: string
  nativeDocument: unknown
  imageSources: readonly string[]
  mode: string
  identity: string
  path: string | null
}
interface SaveCapture extends MarkdownSaveSnapshot {
  revision: string
  sha256: string
  captureId: string
}
export interface MarkdownSaveDependencies {
  currentRevision(): string
  snapshot(): MarkdownSaveSnapshot
  dirty(): boolean
  acknowledge(snapshot: MarkdownSaveSnapshot, snapshotMatchesLive: boolean): void
  reserve?(): () => void
}

export function createMarkdownSaveAdapter(deps: MarkdownSaveDependencies): AgentNativeSaveAdapter {
  const captures = new Map<string, SaveCapture>()
  type Reservation = {
    runId: string | undefined
    release: () => void
    closed: boolean
    revoked: boolean
  }
  const pending = new Set<Reservation>(),
    reservations = new Map<string, Reservation>()
  const release = (reservation: Reservation) => {
    if (!reservation.closed) {
      reservation.closed = true
      reservation.release()
    }
  }
  const revoke = (runId?: string) => {
    for (const reservation of [...pending, ...reservations.values()])
      if (runId === undefined || reservation.runId === runId) {
        reservation.revoked = true
        release(reservation)
      }
    for (const [id, reservation] of reservations)
      if (reservation.revoked) {
        captures.delete(id)
        reservations.delete(id)
      }
  }
  return {
    async capture(request) {
      const revision = deps.currentRevision()
      if (request.guard && request.guard.expectedRevision !== revision)
        throw new AgentWorkspaceAuthorityError(
          'REVISION_CONFLICT',
          'Save proposal no longer matches the native document',
        )
      const snapshot = structuredClone(deps.snapshot())
      if (!snapshot.path)
        return { status: 'needs-path', reason: '请先通过原生保存界面选择文档路径。' }
      if (snapshot.source.length > 8_000_000)
        throw new AgentWorkspaceAuthorityError(
          'PAYLOAD_LIMIT',
          'Markdown save exceeds the native source budget',
        )
      const reservation: Reservation = {
        runId: request.guard?.runId ?? request.params.save?.runId,
        release: deps.reserve?.() ?? (() => {}),
        closed: false,
        revoked: false,
      }
      pending.add(reservation)
      try {
        const bytes = new TextEncoder().encode(snapshot.source)
        const sha256 = Array.from(
          new Uint8Array(await crypto.subtle.digest('SHA-256', bytes)),
          (byte) => byte.toString(16).padStart(2, '0'),
        ).join('')
        if (reservation.revoked)
          throw new AgentWorkspaceAuthorityError(
            'WRITE_EPOCH_REVOKED',
            'Save preparation was revoked',
          )
        const current = deps.snapshot()
        if (snapshot.identity !== current.identity || snapshot.path !== current.path)
          throw new AgentWorkspaceAuthorityError(
            'HOST_EPOCH_STALE',
            'Document changed while preparing its save snapshot',
          )
        if (captures.size >= 16)
          throw new AgentWorkspaceAuthorityError(
            'PAYLOAD_LIMIT',
            'Too many native save captures await acknowledgement',
          )
        const captureId = crypto.randomUUID()
        captures.set(captureId, { ...snapshot, revision, sha256, captureId })
        reservations.set(captureId, reservation)
        return {
          status: 'captured',
          captureId,
          revision,
          nativePayload: {
            text: snapshot.source,
            imageSources: [...snapshot.imageSources],
            mode: snapshot.mode,
            path: snapshot.path,
            sha256,
          },
        }
      } catch (error) {
        release(reservation)
        throw error
      } finally {
        pending.delete(reservation)
      }
    },
    state(captureId) {
      return {
        captureId,
        currentRevision: deps.currentRevision(),
        captureAvailable: captures.has(captureId),
        dirty: deps.dirty(),
      }
    },
    acknowledge(input) {
      const captured = captures.get(input.captureId)
      if (!captured)
        throw new AgentWorkspaceAuthorityError(
          'CAPABILITY_DENIED',
          'Native save capture is no longer available',
        )
      if (
        input.savedRevision !== captured.revision ||
        input.serializedSha256.toLowerCase() !== captured.sha256
      )
        throw new AgentWorkspaceAuthorityError(
          'COMMIT_OUTCOME_UNKNOWN',
          'Saved bytes do not match the captured native source',
        )
      const currentRevision = deps.currentRevision(),
        current = deps.snapshot()
      if (current.identity !== captured.identity || current.path !== captured.path)
        throw new AgentWorkspaceAuthorityError(
          'HOST_EPOCH_STALE',
          'Save acknowledgement belongs to another document',
        )
      const receipt = input.nativeReceipt as { path?: unknown } | null
      if (!receipt || receipt.path !== captured.path)
        throw new AgentWorkspaceAuthorityError(
          'COMMIT_OUTCOME_UNKNOWN',
          'Native save receipt belongs to another path',
        )
      const snapshotMatchesLive =
        currentRevision === captured.revision &&
        current.source === captured.source &&
        current.mode === captured.mode &&
        JSON.stringify(current.nativeDocument) === JSON.stringify(captured.nativeDocument)
      deps.acknowledge(captured, snapshotMatchesLive)
      captures.delete(input.captureId)
      return {
        captureId: input.captureId,
        savedRevision: captured.revision,
        currentRevision: deps.currentRevision(),
        stillDirty: !snapshotMatchesLive || deps.dirty(),
        snapshotMatchesLive,
      }
    },
    discard(captureId) {
      captures.delete(captureId)
      const reservation = reservations.get(captureId)
      if (reservation) release(reservation)
      reservations.delete(captureId)
    },
    revoke,
    dispose: () => revoke(),
  }
}
