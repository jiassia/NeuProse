import {
  captureNativeCheckpoint,
  canonicalNativeFingerprint,
  type AgentNativeCheckpointAdapter,
  type AgentNativeCheckpointEnvelope,
  type AgentNativeCheckpointCurrent,
  type AgentNativeCheckpointRecovery,
  type AgentNativeCheckpointReceipt,
} from './agent-workspace-checkpoint-wire'
export type {
  AgentNativeCheckpointAdapter,
  AgentNativeCheckpointEnvelope,
  AgentNativeCheckpointCurrent,
  AgentNativeCheckpointRecovery,
  AgentNativeCheckpointReceipt,
} from './agent-workspace-checkpoint-wire'
export type AgentDocumentKind = 'docs' | 'slides' | 'sheets' | 'markdown' | 'pdf' | 'latex'
export type AgentCompileState = 'idle' | 'pending-debounce' | 'compiling' | 'ready' | 'failed'
export interface AgentVisualPageInfo {
  pageNumber: number
  separatedHeading?: string
  widthPt?: number
  heightPt?: number
  label?: string
}
export interface AgentVisualRenderStatus {
  documentKind: AgentDocumentKind
  revision: string
  pageCount: number
  renderer?: 'microsoft-word'
  dirty?: boolean
  stalePreview?: boolean
  compileState?: AgentCompileState
  note?: string
  pages?: AgentVisualPageInfo[]
}
export interface AgentVisualCaptureRequest {
  pages?: number[]
  dpi?: number
  annotated?: boolean
}
export interface AgentVisualCapturedPage {
  pageNumber: number
  widthPx: number
  heightPx: number
  pngBase64: string
  label?: string
  annotations?: unknown[]
  note?: string
}
export interface AgentVisualCaptureResult {
  documentKind: AgentDocumentKind
  revision: string
  pageCount: number
  renderer?: 'microsoft-word'
  stalePreview?: boolean
  compileState?: AgentCompileState
  note?: string
  pages: AgentVisualCapturedPage[]
}
export interface AgentWorkspaceBinding {
  documentId: string
  workspaceId: string
  hostEpoch: number
  kind: AgentDocumentKind
}
export interface AgentWorkspaceGuard {
  runId: string
  leaseId: string
  writeEpoch: number
  expectedRevision: string
  operationId: string
}
export interface AgentWorkspaceRequest {
  requestId: string
  method:
    | 'snapshot'
    | 'read'
    | 'apply'
    | 'visual-status'
    | 'visual-capture'
    | 'compile'
    | 'fence'
    | 'receipt'
    | 'checkpoint'
    | 'restore-checkpoint'
    | 'save-capture'
    | 'save-stage'
    | 'save-state'
    | 'save-ack'
    | 'save-discard'
    | 'save-revoke'
  binding: AgentWorkspaceBinding
  params: {
    tool?: string
    input?: unknown
    operationId?: string
    recovery?: AgentNativeCheckpointRecovery
    save?: import('./agent-workspace-save-wire').AgentNativeSaveRequest
    visual?: AgentVisualCaptureRequest
    compile?: { waitOnly?: boolean; timeoutMs?: number }
  }
  guard?: AgentWorkspaceGuard
}
export interface AgentWorkspaceResult {
  revision: string
  value: unknown

  nativeCheckpoint?: AgentNativeCheckpointEnvelope
  nativeState?: AgentNativeCheckpointCurrent
  checkpointReceipt?: AgentNativeCheckpointReceipt
}

export interface AgentWorkspaceHandlerFailure {
  kind: 'agent-workspace-handler-error'
  error: {
    code: string
    message: string
    currentRevision?: string
    sideEffect: 'none' | 'may-have-occurred'
  }
}
export type AgentWorkspaceHandlerReply = AgentWorkspaceResult | AgentWorkspaceHandlerFailure
export interface AgentWorkspaceTool {
  name: string
  description: string
  inputSchema: Record<string, unknown>
  effect: 'read' | 'write'

  capturesLiveState?: boolean
}
export interface AgentWorkspaceApi {
  onRequest(
    handler: (
      request: AgentWorkspaceRequest,
    ) => AgentWorkspaceHandlerReply | Promise<AgentWorkspaceHandlerReply>,
    dispose?: () => void,
  ): () => void
}
export const AGENT_WORKSPACE_CHANNELS = {
  request: 'agent-workspace:request',
  response: 'agent-workspace:response',
  ready: 'agent-workspace:ready',
  probeReady: 'agent-workspace:probe-ready',
} as const

export class AgentWorkspaceAuthorityError extends Error {
  constructor(
    readonly code: string,
    message: string,
    readonly sideEffect: 'none' | 'may-have-occurred' = 'none',
    readonly currentRevision?: string,
  ) {
    super(`${code}: ${message}`)
    this.name = 'AgentWorkspaceAuthorityError'
  }
}
function reject(code: string, message: string): never {
  throw new AgentWorkspaceAuthorityError(code, message)
}

export class AgentWorkspaceGate {
  private binding?: AgentWorkspaceBinding
  private fenced = new Set<string>()
  private leases = new Map<string, { leaseId: string; writeEpoch: number }>()
  private revokedEpochs = new Map<string, number>()
  private receipts = new Map<
    string,
    { canonical: string; result?: AgentWorkspaceResult; unknown: boolean }
  >()

  constructor(
    private readonly currentRevision: () => string,
    private readonly checkpoint?: AgentNativeCheckpointAdapter,
  ) {}

  receipt(operationId: string): AgentWorkspaceResult {
    const entry = this.receipts.get(operationId)
    return {
      revision: this.currentRevision(),
      value: entry
        ? {
            status: entry.result && !entry.unknown ? 'committed' : 'unknown',
            durability: 'memory-only',
            ...(entry.result ? { result: entry.result } : {}),
          }
        : {
            status: 'unknown',
            durability: 'memory-only',
            reason: 'No in-memory record is not proof that an earlier process did not commit',
          },
    }
  }

  private bind(request: AgentWorkspaceRequest): void {
    const next = request.binding
    if (!this.binding) this.binding = { ...next }
    if (
      this.binding.documentId !== next.documentId ||
      this.binding.workspaceId !== next.workspaceId ||
      this.binding.hostEpoch !== next.hostEpoch
    ) {
      reject('HOST_EPOCH_STALE', 'editor binding changed; rebind the authority')
    }
  }

  fence(request: AgentWorkspaceRequest): AgentWorkspaceResult {
    this.bind(request)
    if (!request.guard) reject('INVALID_ARGUMENT', 'missing fence guard')
    this.fenced.add(request.guard.leaseId)
    this.revokedEpochs.set(
      request.guard.runId,
      Math.max(this.revokedEpochs.get(request.guard.runId) ?? 0, request.guard.writeEpoch),
    )
    this.leases.delete(request.guard.runId)
    return { revision: this.currentRevision(), value: { fenced: true } }
  }

  apply(request: AgentWorkspaceRequest, mutate: () => unknown): AgentWorkspaceResult {
    this.bind(request)
    const guard = request.guard
    if (!guard) reject('CAPABILITY_DENIED', 'missing host write guard')
    if (
      mutate.constructor.name === 'AsyncFunction' ||
      mutate.constructor.name === 'AsyncGeneratorFunction'
    )
      reject('INVALID_ARGUMENT', 'asynchronous authority mutations are forbidden')
    if (this.fenced.has(guard.leaseId)) reject('WRITE_EPOCH_REVOKED', 'lease fenced')
    if (guard.writeEpoch <= (this.revokedEpochs.get(guard.runId) ?? 0))
      reject('WRITE_EPOCH_REVOKED', 'run epoch fenced')
    const lease = this.leases.get(guard.runId)
    if (lease && (lease.leaseId !== guard.leaseId || lease.writeEpoch !== guard.writeEpoch))
      reject('WRITE_EPOCH_REVOKED', 'stale lease')
    this.leases.set(guard.runId, { leaseId: guard.leaseId, writeEpoch: guard.writeEpoch })
    const canonical = JSON.stringify({
      binding: request.binding,
      params:
        request.method === 'restore-checkpoint'
          ? {
              checkpointId: request.params.recovery?.checkpointId,
              adapterVersion: request.params.recovery?.adapterVersion,
              nativeStateHash: request.params.recovery?.nativeStateHash,
              expectedFingerprintHash: request.params.recovery?.expectedFingerprintHash,
            }
          : request.params,
      guard,
    })
    const prior = this.receipts.get(guard.operationId)
    if (prior) {
      if (prior.canonical !== canonical) reject('IDEMPOTENCY_MISMATCH', 'operation payload changed')
      if (prior.unknown || !prior.result)
        throw new AgentWorkspaceAuthorityError(
          'COMMIT_OUTCOME_UNKNOWN',
          'operation must be reconciled before retrying',
          'may-have-occurred',
        )
      return prior.result
    }
    const currentRevision = this.currentRevision()
    if (guard.expectedRevision !== currentRevision)
      throw new AgentWorkspaceAuthorityError('REVISION_CONFLICT', 'live document changed', 'none', currentRevision)
    let beforeNative: AgentNativeCheckpointCurrent | undefined
    if (this.checkpoint) {
      try {
        beforeNative = captureNativeCheckpoint(this.checkpoint)
      } catch (error) {
        throw new AgentWorkspaceAuthorityError(
          'CHECKPOINT_INCOMPLETE',
          error instanceof Error ? error.message : 'Complete native state is unavailable',
        )
      }
      const capturedRevision = this.currentRevision()
      if (guard.expectedRevision !== capturedRevision)
        throw new AgentWorkspaceAuthorityError('REVISION_CONFLICT', 'native state changed during checkpoint capture', 'none', capturedRevision)
    }
    if (this.receipts.size >= 10_000) reject('PAYLOAD_LIMIT', 'authority receipt journal is full')
    this.receipts.set(guard.operationId, { canonical, unknown: true })

    let value: unknown
    let nativeCheckpoint: AgentNativeCheckpointEnvelope | undefined
    try {
      value = mutate()
      if (value && typeof (value as { then?: unknown }).then === 'function')
        throw new Error('INTERNAL_ERROR: authority mutations must be synchronous')
      if (this.checkpoint && beforeNative) {
        const revision = this.currentRevision(),
          afterNative = captureNativeCheckpoint(this.checkpoint)
        if (this.currentRevision() !== revision)
          throw new Error('CHECKPOINT_INCOMPLETE: capture changed the native author state')
        nativeCheckpoint = {
          schemaVersion: 1,
          adapterVersion: this.checkpoint.adapterVersion,
          kind: request.binding.kind,
          components: [...this.checkpoint.components],
          complete: true,
          previousRevision: guard.expectedRevision,
          revision,
          beforeFingerprint: beforeNative.fingerprint,
          afterFingerprint: afterNative.fingerprint,
          state: afterNative.state,
        }
      }
    } catch {
      // 已进入同步提交，回调即使自报无副作用也不能证明未部分写入。
      // 可重试的业务校验应在 prepare 阶段完成。
      throw new AgentWorkspaceAuthorityError(
        'COMMIT_OUTCOME_UNKNOWN',
        'native transaction did not produce a receipt',
        'may-have-occurred',
      )
    }
    const result: AgentWorkspaceResult = {
      revision: this.currentRevision(),
      value,
      ...(nativeCheckpoint ? { nativeCheckpoint } : {}),
    }
    this.receipts.set(guard.operationId, { canonical, result, unknown: false })
    return result
  }
}

export function handleNativeCheckpointRequest(
  request: AgentWorkspaceRequest,
  gate: AgentWorkspaceGate,
  adapter: AgentNativeCheckpointAdapter | undefined,
  currentRevision: () => string,
): AgentWorkspaceResult | undefined {
  if (request.method !== 'checkpoint' && request.method !== 'restore-checkpoint') return undefined
  if (!adapter)
    throw new AgentWorkspaceAuthorityError(
      'CHECKPOINT_INCOMPLETE',
      'This native editor has no complete checkpoint adapter',
    )
  const revision = currentRevision(),
    current = captureNativeCheckpoint(adapter)
  if (currentRevision() !== revision)
    throw new AgentWorkspaceAuthorityError(
      'REVISION_CONFLICT',
      'Native state changed during recovery inspection',
    )
  if (request.method === 'checkpoint')
    return {
      revision,
      value: {
        adapterVersion: adapter.adapterVersion,
        components: [...adapter.components],
        complete: true,
      },
      nativeState: current,
    }
  const recovery = request.params.recovery
  if (
    !recovery ||
    typeof recovery.checkpointId !== 'string' ||
    !recovery.checkpointId ||
    recovery.adapterVersion !== adapter.adapterVersion ||
    !/^[a-f0-9]{64}$/.test(recovery.nativeStateHash) ||
    !/^[a-f0-9]{64}$/.test(recovery.expectedFingerprintHash)
  )
    throw new AgentWorkspaceAuthorityError(
      'CHECKPOINT_VERSION_UNSUPPORTED',
      'Recovery requires an exact compatible native adapter and host snapshot proof',
    )
  if (
    canonicalNativeFingerprint(current.fingerprint) !==
    canonicalNativeFingerprint(recovery.expectedFingerprint)
  )
    throw new AgentWorkspaceAuthorityError(
      'REVISION_CONFLICT',
      'Current native content differs from the explicitly inspected recovery baseline',
    )
  const state = structuredClone(recovery.state)
  adapter.validate?.(state)
  return gate.apply(request, () => {
    adapter.restore(state)
    return { restored: true, sourceCheckpointId: recovery.checkpointId, previousRevision: revision }
  })
}
