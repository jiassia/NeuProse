import type { ParsedDocFull } from '@neuprose/docx-engine'
import { canonicalNativeFingerprint } from '../../../../../packages/electron-utils/src/agent-workspace-checkpoint-wire'
import type {
  AgentNativeSaveAdapter,
  AgentNativeSaveAcknowledgement,
} from '../../../../../packages/electron-utils/src/agent-workspace-save-wire'
import { AgentWorkspaceAuthorityError } from '../../../../../packages/electron-utils/src/agent-workspace-wire'
import { acknowledgeDocSaveSnapshot, buildDocBytes, type FileActionContext } from '../file-actions'
import { isDocDirty } from '../doc-dirty'
import type { PmNode } from '../editor/convert'
import { createDocsNativeCheckpoint } from './native-checkpoint'

export function createDocsNativeSave(deps: {
  getContext(): FileActionContext
  assertCurrent(): unknown
  revision(): string
  canSave(): boolean
  saveIntentRevision?(): number
  commitSync<T>(action: () => T): T
}) {
  const checkpoint = createDocsNativeCheckpoint(deps)
  const captures = new Map<
    string,
    {
      revision: string
      fingerprint: string
      path: string
      acknowledged?: AgentNativeSaveAcknowledgement
      receiptHash?: string
      saveIntentRevision: number
      runId: string
    }
  >()
  const revokedRuns = new Set<string>()
  let disposed = false
  function fail(code: string, message: string): never {
    throw new AgentWorkspaceAuthorityError(code, message)
  }
  const current = () => {
    if (disposed) fail('DOCUMENT_CLOSED', 'The Word native save adapter was disposed')
    deps.assertCurrent()
    return deps.getContext()
  }
  const adapter: AgentNativeSaveAdapter = {
    async capture(request) {
      const runId = request.guard?.runId ?? request.params.save?.runId
      if (!runId)
        fail('CAPABILITY_DENIED', 'The Word save snapshot requires its trusted run identity')
      const assertRun = () => {
        if (disposed || revokedRuns.has(runId))
          fail('WRITE_EPOCH_REVOKED', 'The Word native save capture was cancelled')
      }
      assertRun()
      let context = current()
      if (!context.doc?.filePath)
        return {
          status: 'needs-path',
          reason: 'The Word document requires an authorized save path',
        }
      if (!deps.canSave()) fail('CAPABILITY_DENIED', 'The Word document is not editable for saving')
      if (context.saveInFlightRef.current)
        fail('SAVE_BUSY', 'A Word document save is already in progress')
      if (context.settleFontSettings) await context.settleFontSettings()
      assertRun()
      deps.commitSync(() => {
        window.dispatchEvent(new Event('ai-docs-commit-tables'))
      })
      context = current()
      if (!deps.canSave()) fail('CAPABILITY_DENIED', 'The Word document save permission changed')
      if (request.guard && request.guard.expectedRevision !== deps.revision())
        fail('REVISION_CONFLICT', 'The Word document changed before save capture')
      if (captures.size >= 32) fail('PAYLOAD_LIMIT', 'Too many unresolved Word save snapshots')
      const captured = checkpoint.capture()
      const revision = deps.revision(),
        path = context.doc!.filePath!,
        saveIntentRevision = deps.saveIntentRevision?.() ?? 0
      const frozen = {
        ...context,
        ...captured.state.side,
        doc: {
          ...captured.state.doc,
          parsed: {
            ...captured.state.doc.parsed,
            internal: {
              ...captured.state.doc.parsed.internal,
              originalBytes: new Uint8Array(captured.state.doc.parsed.internal.originalBytes),
            },
          },
        },
        settleFontSettings: undefined,
      } as FileActionContext
      const bytes = await buildDocBytes(frozen, captured.state.body as PmNode)
      assertRun()
      current()
      if (!bytes)
        fail('SAVE_PREPARATION_FAILED', 'The complete Word document could not be serialized')
      if (bytes.byteLength > 256 * 1024 * 1024)
        fail('PAYLOAD_LIMIT', 'The serialized Word document exceeds the save limit')
      const captureId = crypto.randomUUID()
      captures.set(captureId, {
        revision,
        path,
        fingerprint: canonicalNativeFingerprint(captured.fingerprint),
        saveIntentRevision,
        runId,
      })
      return {
        status: 'captured',
        captureId,
        revision,
        nativePayload: { bytes: new Uint8Array(bytes) },
      }
    },
    state(captureId) {
      const context = current(),
        capture = captures.get(captureId)
      return {
        captureId,
        currentRevision: deps.revision(),
        captureAvailable: !!capture && capture.path === context.doc?.filePath,
        dirty: isDocDirty(context),
      }
    },
    acknowledge(input) {
      const context = current(),
        capture = captures.get(input.captureId)
      if (!capture || capture.path !== context.doc?.filePath)
        fail('HANDLE_STALE', 'The Word save snapshot belongs to another document path')
      if (input.savedRevision !== capture.revision)
        fail('INVALID_SAVE_RECEIPT', 'The saved Word revision does not match its captured snapshot')
      if (capture.acknowledged) {
        if (capture.receiptHash !== input.serializedSha256)
          fail('IDEMPOTENCY_MISMATCH', 'The Word save receipt changed')
        return {
          ...capture.acknowledged,
          currentRevision: deps.revision(),
          stillDirty: isDocDirty(context),
        }
      }
      const receipt = input.nativeReceipt as
        { path?: unknown; reparsed?: ParsedDocFull; passwordIntentPending?: unknown } | undefined
      if (
        !receipt ||
        receipt.path !== capture.path ||
        !receipt.reparsed?.internal?.originalBytes?.byteLength
      )
        fail('INVALID_SAVE_RECEIPT', 'The saved Word file has no verified native reopen snapshot')
      const snapshotMatchesLive =
        capture.fingerprint === canonicalNativeFingerprint(checkpoint.capture().fingerprint) &&
        capture.saveIntentRevision === (deps.saveIntentRevision?.() ?? 0)
      let stillDirty = true
      if (snapshotMatchesLive && receipt.passwordIntentPending !== true) {
        deps.commitSync(() => {
          current()
          if (capture.fingerprint !== canonicalNativeFingerprint(checkpoint.capture().fingerprint))
            fail('REVISION_CONFLICT', 'The Word document changed before save acknowledgement')
          acknowledgeDocSaveSnapshot(deps.getContext(), receipt.reparsed!, capture.path, {
            notify: false,
            auto: true,
          })
          deps.getContext().saveIncompleteRef.current = false
        })
        stillDirty = isDocDirty(deps.getContext())
      } else {
        context.saveIncompleteRef.current = true
        context.dirtyRef.current = true
      }
      const result = {
        captureId: input.captureId,
        savedRevision: input.savedRevision,
        currentRevision: deps.revision(),
        stillDirty,
        snapshotMatchesLive,
      }
      capture.receiptHash = input.serializedSha256
      capture.acknowledged = result
      return result
    },
    discard(captureId) {
      captures.delete(captureId)
    },
    revoke(runId) {
      if (!runId) return
      revokedRuns.add(runId)
      for (const [captureId, capture] of captures)
        if (capture.runId === runId) captures.delete(captureId)
    },
    dispose() {
      disposed = true
      captures.clear()
      revokedRuns.clear()
    },
  }
  return {
    adapter,
    dispose() {
      adapter.dispose?.()
    },
  }
}
