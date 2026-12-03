import type { AgentNativeSaveAdapter } from '@neuprose/electron-utils/agent-workspace-save-wire'
import { AgentWorkspaceAuthorityError } from '@neuprose/electron-utils/agent-workspace-wire'

interface NativeSaveView {
  identity: object
  revision: string
  payload: unknown
  dirty: boolean
  editing?: boolean
  needsPath?: string
}
const fingerprint = (value: unknown) => JSON.stringify(value)
export function createSheetsNativeSaveAdapter(deps: {
  current(): NativeSaveView
  reserve(): () => void
  saved(snapshotMatchesLive: boolean): void
}): AgentNativeSaveAdapter & { isDirty(): boolean | undefined } {
  const captures = new Map<
    string,
    { runId: string; view: NativeSaveView; fingerprint: string; release(): void }
  >()
  let disposed = false
  let savedBaseline: { identity: object; revision: string; fingerprint: string } | undefined

  const isDirty = (view?: NativeSaveView): boolean | undefined => {
    if (!savedBaseline) return undefined
    const current = view ?? deps.current()
    if (savedBaseline.identity !== current.identity) return undefined
    return (
      current.editing === true ||
      savedBaseline.revision !== current.revision ||
      savedBaseline.fingerprint !== fingerprint(current.payload)
    )
  }
  const discard = (id: string) => {
    const captured = captures.get(id)
    if (captured) {
      captures.delete(id)
      captured.release()
    }
  }
  const requireCapture = (id: string) => {
    const entry = captures.get(id)
    if (!entry || disposed)
      throw new AgentWorkspaceAuthorityError(
        'SAVE_CAPTURE_EXPIRED',
        'The workbook save snapshot is no longer available',
      )
    return entry
  }
  return {
    isDirty,
    capture(request) {
      if (disposed)
        throw new AgentWorkspaceAuthorityError(
          'DOCUMENT_CLOSED',
          'Workbook save authority is disposed',
        )
      const runId = request.params.save?.runId
      if (!runId)
        throw new AgentWorkspaceAuthorityError(
          'INVALID_ARGUMENT',
          'Native save capture requires its host run identity',
        )
      const release = deps.reserve()
      try {
        const view = deps.current()
        if (view.needsPath) {
          release()
          return { status: 'needs-path', reason: view.needsPath }
        }
        if (view.editing)
          throw new AgentWorkspaceAuthorityError(
            'REVISION_CONFLICT',
            'Finish the active cell edit before capturing a workbook save',
          )
        const snapshot = { ...view, payload: structuredClone(view.payload) }
        const captureId = crypto.randomUUID()
        captures.set(captureId, {
          runId,
          view: snapshot,
          fingerprint: fingerprint(snapshot.payload),
          release,
        })
        return {
          status: 'captured',
          captureId,
          revision: snapshot.revision,
          nativePayload: structuredClone(snapshot.payload),
        }
      } catch (error) {
        release()
        throw error
      }
    },
    state(captureId) {
      const current = deps.current(),
        captured = captures.get(captureId)
      return {
        captureId,
        currentRevision: current.revision,
        captureAvailable: !disposed && !!captured && current.identity === captured.view.identity,
        dirty: current.editing === true || (isDirty(current) ?? current.dirty),
      }
    },
    acknowledge(input) {
      const captured = requireCapture(input.captureId),
        current = deps.current()
      const receipt = input.nativeReceipt as {
        kind?: unknown
        captureId?: unknown
        revision?: unknown
        serializedSha256?: unknown
        snapshotBaseRetained?: unknown
      } | null
      if (
        input.savedRevision !== captured.view.revision ||
        current.identity !== captured.view.identity ||
        receipt?.kind !== 'sheets-native-save' ||
        receipt.captureId !== input.captureId ||
        receipt.revision !== input.savedRevision ||
        receipt.serializedSha256 !== input.serializedSha256 ||
        receipt.snapshotBaseRetained !== true
      )
        throw new AgentWorkspaceAuthorityError(
          'INVALID_SAVE_RECEIPT',
          'Native workbook save proof does not match its captured snapshot',
        )
      const matches =
        !current.editing &&
        current.revision === captured.view.revision &&
        captured.fingerprint === fingerprint(current.payload)
      savedBaseline = {
        identity: current.identity,
        revision: captured.view.revision,
        fingerprint: captured.fingerprint,
      }

      deps.saved(matches)
      return {
        captureId: input.captureId,
        savedRevision: input.savedRevision,
        currentRevision: current.revision,
        stillDirty: !matches,
        snapshotMatchesLive: matches,
      }
    },
    discard,
    revoke(runId) {
      for (const [id, captured] of captures)
        if (runId === undefined || captured.runId === runId) discard(id)
    },
    dispose() {
      disposed = true
      for (const id of captures.keys()) discard(id)
    },
  }
}
