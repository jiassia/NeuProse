import type { SavePdfRequest } from '../../shared/ipc'
import type {
  AgentNativeSaveAdapter,
  AgentNativeSaveAcknowledgement,
} from '../../../../../packages/electron-utils/src/agent-workspace-save-wire'
import { AgentWorkspaceAuthorityError } from '../../../../../packages/electron-utils/src/agent-workspace-wire'

export interface PdfNativeSaveSnapshot {
  path: string

  document: object | null
  request: SavePdfRequest

  fingerprint: string
  dirty: boolean
  canSave: boolean
}
export interface PdfSaveStageInput {
  bytes: Uint8Array
  password?: string
  nativeReceipt: Record<string, unknown>
}
export interface PdfNativeSaveDependencies<Staged> {
  current(): PdfNativeSaveSnapshot
  revision(): string
  busy(): boolean
  flush(): void

  reserve(): (saved: boolean) => void
  stage(input: PdfSaveStageInput): Promise<Staged>
  stageDetails?(staged: Staged): Record<string, unknown>
  adopt(staged: Staged, captured: PdfNativeSaveSnapshot, serializedSha256: string): void
  destroy(staged: Staged): void
  digest?(bytes: Uint8Array): Promise<string>
}
export async function pdfBytesSha256(bytes: Uint8Array): Promise<string> {
  const result = await crypto.subtle.digest('SHA-256', Uint8Array.from(bytes).buffer)
  return [...new Uint8Array(result)].map((value) => value.toString(16).padStart(2, '0')).join('')
}
function fail(code: string, message: string): never {
  throw new AgentWorkspaceAuthorityError(code, message)
}

export function createPdfNativeSave<Staged>(
  deps: PdfNativeSaveDependencies<Staged>,
): AgentNativeSaveAdapter {
  interface Capture {
    runId: string
    revision: string
    snapshot: PdfNativeSaveSnapshot
    release(saved: boolean): void
    staged?: Staged
    stageToken?: string
    serializedSha256?: string
    adopted: boolean
    acknowledged?: AgentNativeSaveAcknowledgement
  }
  const captures = new Map<string, Capture>(),
    revoked = new Set<string>()
  let disposed = false
  const current = () => {
    if (disposed) fail('DOCUMENT_CLOSED', 'The PDF native save adapter is disposed')
    return deps.current()
  }
  const assertCapture = (captureId: string) => {
    const now = current(),
      capture = captures.get(captureId)
    if (
      !capture ||
      revoked.has(capture.runId) ||
      now.path !== capture.snapshot.path ||
      (!capture.adopted && now.document !== capture.snapshot.document)
    )
      fail(
        'SAVE_CAPTURE_EXPIRED',
        'The PDF native save snapshot no longer belongs to this live document',
      )
    return capture
  }
  const discard = (captureId: string) => {
    const capture = captures.get(captureId)
    if (!capture) return
    captures.delete(captureId)
    try {
      if (capture.staged && !capture.adopted) deps.destroy(capture.staged)
    } finally {
      capture.release(
        capture.acknowledged?.snapshotMatchesLive === true && !capture.acknowledged.stillDirty,
      )
    }
  }
  return {
    capture(request) {
      const runId = request.params.save?.runId ?? request.guard?.runId
      if (!runId || revoked.has(runId))
        fail('WRITE_EPOCH_REVOKED', 'The PDF save requires its active host task identity')
      const initial = current()
      if (!initial.path)
        return { status: 'needs-path', reason: 'The PDF document requires an authorized save path' }
      if (!initial.document || !initial.canSave)
        fail('CAPABILITY_DENIED', 'The PDF is not currently editable for saving')
      if (deps.busy() || captures.size) fail('SAVE_BUSY', 'Another PDF native save is in progress')
      const release = deps.reserve()
      try {
        deps.flush()
        const snapshot = current()
        if (!snapshot.document || snapshot.path !== initial.path || !snapshot.canSave)
          fail('HANDLE_STALE', 'The PDF native save target changed while committing active drafts')
        const revision = deps.revision()
        if (request.guard && request.guard.expectedRevision !== revision)
          fail('REVISION_CONFLICT', 'The PDF changed before native save capture')
        if (snapshot.request.redactions?.length)
          fail(
            'CAPABILITY_DENIED',
            'Permanent PDF redaction requires its existing native Save As flow',
          )
        const nativePayload = structuredClone(snapshot.request)
        const captureId = crypto.randomUUID()
        captures.set(captureId, {
          runId,
          revision,
          snapshot: { ...snapshot, request: nativePayload },
          release,
          adopted: false,
        })
        return {
          status: 'captured',
          captureId,
          revision,
          nativePayload: structuredClone(nativePayload),
        }
      } catch (error) {
        release(false)
        throw error
      }
    },
    state(captureId) {
      const now = current(),
        capture = captures.get(captureId)
      return {
        captureId,
        currentRevision: deps.revision(),
        captureAvailable:
          !!capture &&
          !revoked.has(capture.runId) &&
          capture.snapshot.path === now.path &&
          (capture.adopted || capture.snapshot.document === now.document),
        dirty: now.dirty,
      }
    },
    async prepareAcknowledgement(input) {
      const capture = assertCapture(input.captureId)
      if (capture.serializedSha256) {
        if (capture.serializedSha256 !== input.serializedSha256)
          fail('IDEMPOTENCY_MISMATCH', 'The staged PDF serialization changed')
        return {
          ...(capture.staged ? deps.stageDetails?.(capture.staged) : {}),
          captureId: input.captureId,
          stagedToken: capture.stageToken,
          serializedSha256: input.serializedSha256,
          opened: true,
        }
      }
      const receipt = input.nativeReceipt as Record<string, unknown> | undefined
      if (
        !receipt ||
        receipt.path !== capture.snapshot.path ||
        !ArrayBuffer.isView(receipt.bytes) ||
        Object.prototype.toString.call(receipt.bytes) !== '[object Uint8Array]' ||
        !receipt.bytes.byteLength ||
        receipt.bytes.byteLength > 512 * 1024 * 1024 ||
        (receipt.password !== undefined && typeof receipt.password !== 'string')
      )
        fail(
          'INVALID_SAVE_RECEIPT',
          'PDF staging requires its exact native serialized bytes and bound path',
        )
      const bytes = Uint8Array.from(receipt.bytes as Uint8Array)
      const digest = await (deps.digest ?? pdfBytesSha256)(bytes)
      assertCapture(input.captureId)
      if (digest !== input.serializedSha256)
        fail(
          'INVALID_SAVE_RECEIPT',
          'PDF staged bytes do not match the native serialization digest',
        )
      const staged = await deps.stage({
        bytes,
        ...(typeof receipt.password === 'string' ? { password: receipt.password } : {}),
        nativeReceipt: receipt,
      })
      try {
        assertCapture(input.captureId)
      } catch (error) {
        deps.destroy(staged)
        throw error
      }
      capture.staged = staged
      capture.stageToken = crypto.randomUUID()
      capture.serializedSha256 = digest
      return {
        ...deps.stageDetails?.(staged),
        captureId: input.captureId,
        stagedToken: capture.stageToken,
        serializedSha256: digest,
        opened: true,
      }
    },
    acknowledge(input) {
      const capture = assertCapture(input.captureId),
        receipt = input.nativeReceipt as Record<string, unknown> | undefined
      if (
        input.savedRevision !== capture.revision ||
        input.serializedSha256 !== capture.serializedSha256 ||
        !capture.staged ||
        !receipt ||
        receipt.path !== capture.snapshot.path ||
        receipt.stagedToken !== capture.stageToken
      )
        fail(
          'INVALID_SAVE_RECEIPT',
          'The PDF save lacks the matching native and PDF.js staged reopen proof',
        )
      if (capture.acknowledged)
        return {
          ...capture.acknowledged,
          currentRevision: deps.revision(),
          stillDirty: current().dirty || !capture.acknowledged.snapshotMatchesLive,
        }
      const now = current(),
        snapshotMatchesLive =
          now.document === capture.snapshot.document &&
          now.fingerprint === capture.snapshot.fingerprint
      if (snapshotMatchesLive) {

        deps.adopt(capture.staged, capture.snapshot, input.serializedSha256)
        capture.adopted = true
      }
      const result = {
        captureId: input.captureId,
        savedRevision: input.savedRevision,
        currentRevision: deps.revision(),
        stillDirty: !snapshotMatchesLive || current().dirty,
        snapshotMatchesLive,
      }
      capture.acknowledged = result
      return result
    },
    discard,
    revoke(runId) {
      if (runId) revoked.add(runId)
      for (const [captureId, capture] of captures)
        if (!runId || capture.runId === runId) {
          revoked.add(capture.runId)
          discard(captureId)
        }
    },
    dispose() {
      if (disposed) return
      disposed = true
      for (const captureId of captures.keys()) discard(captureId)
      revoked.clear()
    },
  }
}
