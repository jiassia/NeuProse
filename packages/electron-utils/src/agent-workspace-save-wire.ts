import type { AgentWorkspaceRequest, AgentWorkspaceResult } from './agent-workspace-wire'

export interface AgentNativeSaveCapture {
  status: 'captured'
  captureId: string
  revision: string

  nativePayload: unknown
}
export interface AgentNativeSaveNeedsPath {
  status: 'needs-path'
  reason: string
}
export interface AgentNativeSaveState {
  captureId: string
  currentRevision: string
  captureAvailable: boolean
  dirty: boolean
}
export interface AgentNativeSaveAcknowledgement {
  captureId: string
  savedRevision: string
  currentRevision: string
  stillDirty: boolean

  snapshotMatchesLive: boolean

  beforeAcknowledgementRevision?: string
}
export interface AgentNativeSaveAdapter {

  capture(
    request: AgentWorkspaceRequest,
  ):
    | AgentNativeSaveCapture
    | AgentNativeSaveNeedsPath
    | Promise<AgentNativeSaveCapture | AgentNativeSaveNeedsPath>
  state(captureId: string): AgentNativeSaveState

  prepareAcknowledgement?(
    input: { captureId: string; serializedSha256: string; nativeReceipt: unknown },
    request: AgentWorkspaceRequest,
  ): unknown | Promise<unknown>

  acknowledge(input: {
    captureId: string
    savedRevision: string
    serializedSha256: string
    nativeReceipt: unknown
  }): AgentNativeSaveAcknowledgement
  discard?(captureId: string): void
  revoke?(runId?: string): void
  dispose?(): void
}
export interface AgentNativeSaveRequest {

  runId?: string
  captureId?: string
  savedRevision?: string
  serializedSha256?: string
  nativeReceipt?: unknown
}

export async function handleNativeSaveRequest(
  request: AgentWorkspaceRequest,
  adapter: AgentNativeSaveAdapter | undefined,
  currentRevision: () => string,
  assertBinding: () => void,
): Promise<AgentWorkspaceResult | undefined> {
  if (
    ![
      'save-capture',
      'save-stage',
      'save-state',
      'save-ack',
      'save-discard',
      'save-revoke',
    ].includes(request.method)
  )
    return undefined
  if (!adapter) throw new Error('CAPABILITY_UNSUPPORTED: native save adapter is not registered')
  assertBinding()
  const input = request.params.save ?? {}
  if (request.method === 'save-revoke') {
    if (typeof input.runId !== 'string' || !input.runId || input.runId.length > 512)
      throw new Error('INVALID_ARGUMENT: native save revoke requires its host task identity')
    adapter.revoke?.(input.runId)
    return { revision: currentRevision(), value: { revoked: true, runId: input.runId } }
  }
  if (request.method === 'save-capture') {
    const capture = await adapter.capture(request)
    assertBinding()
    if (capture.status === 'captured' && (!capture.captureId || !capture.revision))
      throw new Error('INVALID_SAVE_CAPTURE: missing native save identity')
    return { revision: currentRevision(), value: capture }
  }
  if (typeof input.captureId !== 'string' || !input.captureId || input.captureId.length > 512)
    throw new Error('INVALID_ARGUMENT: native save capture identity is required')
  if (request.method === 'save-stage') {
    if (!adapter.prepareAcknowledgement || !/^[a-f0-9]{64}$/i.test(input.serializedSha256 ?? ''))
      throw new Error('CAPABILITY_UNSUPPORTED: native asynchronous save reopen is unavailable')
    const value = await adapter.prepareAcknowledgement(
      {
        captureId: input.captureId,
        serializedSha256: input.serializedSha256!,
        nativeReceipt: input.nativeReceipt,
      },
      request,
    )
    assertBinding()
    return { revision: currentRevision(), value }
  }
  if (request.method === 'save-state')
    return { revision: currentRevision(), value: adapter.state(input.captureId) }
  if (request.method === 'save-discard') {
    adapter.discard?.(input.captureId)
    return { revision: currentRevision(), value: { discarded: true } }
  }
  if (!input.savedRevision || !/^[a-f0-9]{64}$/i.test(input.serializedSha256 ?? ''))
    throw new Error('INVALID_ARGUMENT: native save commit proof is incomplete')
  if (['AsyncFunction', 'AsyncGeneratorFunction'].includes(adapter.acknowledge.constructor.name))
    throw new Error('INVALID_ARGUMENT: native save acknowledgement must be synchronous')
  const beforeAcknowledgementRevision = currentRevision()
  const result = adapter.acknowledge({
    captureId: input.captureId,
    savedRevision: input.savedRevision,
    serializedSha256: input.serializedSha256!,
    nativeReceipt: input.nativeReceipt,
  })
  if (result && typeof (result as unknown as { then?: unknown }).then === 'function')
    throw new Error('INVALID_ARGUMENT: native save acknowledgement returned a Promise')
  assertBinding()
  return { revision: currentRevision(), value: { ...result, beforeAcknowledgementRevision } }
}
