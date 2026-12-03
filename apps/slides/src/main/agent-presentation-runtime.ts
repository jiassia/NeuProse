import {
  PresentationLifecycle,
  createPresentationToolset,
  type PresentationContext,
  type PresentationDraft,
  type PresentationSaveReceipt,
  type PresentationToolCallbacks,
  type PresentationControlStore,
  type PresentationOperationEvidence,
  type PresentationSavedCompletionEvidence,
  type PresentationLifecycleHost,
} from '@neuprose/pipelines/slides'
import {
  RuntimeError,
  type RuntimeToolContext,
  type RuntimeToolDefinition,
} from '../../../../packages/agent-runtime/src/types'
import type { AgentWorkspaceBinding } from '../../../../packages/electron-utils/src/agent-workspace-wire'
import {
  createNativePresentationHost,
  type NativePresentationHostOptions,
} from './agent-presentation-host'

export function createLedgerPresentationControlStore(control: {
  getControl<T>(collection: string, key: string): T | undefined
  putControl<T>(collection: string, key: string, value: T): void
}): PresentationControlStore {
  type State = Record<string, Record<string, unknown>>
  let state = control.getControl<State>('presentation-control', 'state-v1') ?? {}
  let depth = 0
  const flush = () => control.putControl('presentation-control', 'state-v1', state)
  return {
    get<T>(collection: string, id: string): T | undefined {
      return structuredClone(state[collection]?.[id]) as T | undefined
    },
    list<T>(collection: string): readonly T[] {
      return Object.values(state[collection] ?? {}).map((value) => structuredClone(value) as T)
    },
    put<T>(collection: string, id: string, value: T): void {
      const before = state
      state = {
        ...state,
        [collection]: { ...(state[collection] ?? {}), [id]: structuredClone(value) },
      }
      if (!depth)
        try {
          flush()
        } catch (error) {
          state = before
          throw error
        }
    },
    transaction<T>(action: () => T): T {
      const before = state
      depth++
      try {
        const result = action()
        if (result && typeof (result as { then?: unknown }).then === 'function')
          throw new Error('INVALID_ARGUMENT: lifecycle control transactions must be synchronous')
        if (depth === 1) flush()
        return result
      } catch (error) {
        state = before
        throw error
      } finally {
        depth--
      }
    },
  }
}

export interface SlidesPresentationRuntimeOptions extends NativePresentationHostOptions {
  binding: AgentWorkspaceBinding
  callbacks?: Partial<PresentationToolCallbacks<RuntimeToolContext>>

  progressiveNativeCompile?(runId: string): boolean

  requiresSavedArtifact?(runId: string): boolean

  authorizeVerification?(context: PresentationContext): void

  savePolicy?(runtime: RuntimeToolContext): 'current-native' | 'pipeline-required' | 'unknown'

  saveCurrentNative?(runtime: RuntimeToolContext): Promise<unknown>

  saveTargetRevisionRejected?(event: {
    context: PresentationContext
    runtime: RuntimeToolContext
    workspaceId: string
    destinationResourceId: string
    expectedRevision: string
    actualRevision: string
    draft: PresentationDraft
  }): void
  publishAdmissionRejected?: PresentationLifecycleHost['publishAdmissionRejected']
  publishAdmissionAccepted?: PresentationLifecycleHost['publishAdmissionAccepted']
}

export function presentationOperationKey(runtime: Pick<RuntimeToolContext, 'actor' | 'sessionId' | 'toolCallId'>): string {
  if (!runtime.toolCallId || runtime.toolCallId.includes('\0'))
    throw new Error('CAPABILITY_DENIED: invalid runtime tool call identity')
  return runtime.actor === 'root-coordinator'
    ? runtime.toolCallId
    : `\0${JSON.stringify([runtime.sessionId, runtime.toolCallId])}`
}

export function createSlidesPresentationRuntime(options: SlidesPresentationRuntimeOptions): {
  tools: RuntimeToolDefinition[]
  lifecycle: PresentationLifecycle
  readOperationEvidence(context: PresentationContext, method: string, input: unknown): PresentationOperationEvidence
  readSavedCompletion(context: PresentationContext, draftId: string): Promise<PresentationSavedCompletionEvidence>
  verifyRun(
    runId: string,
  ): Promise<{ status: 'completed' | 'partial'; detail?: string; errorCode?: string }>
  fenceRun(runId: string): Promise<{ state: 'revoked' | 'unknown' }>
  settleRun(runId: string): Promise<{ state: 'revoked' | 'unknown' }>
} {
  const contexts = new Map<string, Map<string, PresentationContext>>()
  const stopped = new Set<string>()
  const attempted = new Set<string>()
  const host = createNativePresentationHost(options)
  const lifecycle = new PresentationLifecycle({
    ...host,
    publishAdmissionRejected: options.publishAdmissionRejected,
    publishAdmissionAccepted: options.publishAdmissionAccepted,
  })
  const receiptVerifier = new PresentationLifecycle({
    ...host,
    authorize(context, action) {
      if (action !== 'operation_status')
        throw new Error('CAPABILITY_DENIED: completion verification is receipt-read-only')
      if (stopped.has(context.runId) || lifecycle.cancellationState(context.rootTaskId))
        throw new Error('WRITE_EPOCH_REVOKED: presentation task stopped')
      if (options.authorizeVerification) options.authorizeVerification(context)
      else host.authorize(context, action)
    },
  })
  const bindContext = (runtime: RuntimeToolContext): PresentationContext => {
    if (
      runtime.scope.documentId !== options.binding.documentId ||
      runtime.workspaceId !== options.binding.workspaceId ||
      runtime.documentKind !== options.binding.kind
    )
      throw new Error('CAPABILITY_DENIED: presentation runtime belongs to another workspace')
    if (!runtime.toolCallId || runtime.toolCallId.includes('\0'))
      throw new Error('CAPABILITY_DENIED: a stable runtime tool call identity is required')
    if (!runtime.sessionId || !runtime.rootSessionId ||
      (runtime.actor === 'root-coordinator' && runtime.sessionId !== runtime.rootSessionId) ||
      (runtime.actor === 'subagent' && runtime.sessionId === runtime.rootSessionId) ||
      !['root-coordinator', 'subagent'].includes(runtime.actor))
      throw new Error('CAPABILITY_DENIED: presentation session identity is invalid')
    if (runtime.signal.aborted || stopped.has(runtime.runId))
      throw new Error('WRITE_EPOCH_REVOKED: presentation task stopped')
    const context: PresentationContext = {
      taskId: runtime.actor === 'root-coordinator' ? runtime.runId : runtime.sessionId,
      rootTaskId: runtime.runId,
      runId: runtime.runId,
      actor: runtime.actor,
      authorizationBindingId: `${options.binding.workspaceId}:${options.binding.hostEpoch}`,
      operationKey: presentationOperationKey(runtime),
    }
    if (runtime.actor === 'root-coordinator') {
      const runContexts = contexts.get(runtime.runId) ?? new Map<string, PresentationContext>()
      runContexts.set(context.operationKey, context)
      contexts.set(runtime.runId, runContexts)
    }
    return context
  }
  const pipelineTools = createPresentationToolset<RuntimeToolContext>({
    lifecycle,
    bindContext,
    ...(options.progressiveNativeCompile
      ? { progressiveNativeCompile: options.progressiveNativeCompile }
      : {}),
    authorize(context, tool, _input, runtime) {
      if (runtime.signal.aborted || stopped.has(runtime.runId))
        throw new Error('WRITE_EPOCH_REVOKED: presentation task stopped')
      if (runtime.actor === 'root-coordinator' && (tool.startsWith('ppt_') || tool === 'office_save'))
        attempted.add(context.runId)
      host.authorize(context, tool)
    },
    callbacks: options.callbacks,
    async resolveTarget(context, workspaceId, runtime, expectedRevision, destinationResourceId) {
      if (
        runtime.scope.documentId !== options.binding.documentId ||
        runtime.workspaceId !== options.binding.workspaceId
      )
        throw new RuntimeError('CAPABILITY_DENIED', 'Runtime source binding changed')
      const drafts = options.store
        .list<PresentationDraft>('drafts')
        .filter(
          (draft) =>
            draft.rootTaskId === context.rootTaskId && draft.targetWorkspaceId === workspaceId,
        )
      if (drafts.length === 0)
        throw new RuntimeError(
          'TARGET_REQUIRED',
          'No pipeline draft exists for this task and workspace; create and verify one before saving',
        )
      if (drafts.length !== 1)
        throw new RuntimeError(
          'TARGET_REQUIRED',
          'Multiple pipeline drafts match this task and workspace; one unambiguous draft is required',
        )
      const session = options.resolveTarget(context, workspaceId)
      const { slidesAuthorityRevision } = await import('./agent-workspace')
      const revision = slidesAuthorityRevision(session)
      if (expectedRevision !== undefined && expectedRevision !== revision) {

        if (destinationResourceId && context.actor === 'root-coordinator') {
          try {
            options.saveTargetRevisionRejected?.({
              context, runtime, workspaceId, destinationResourceId,
              expectedRevision, actualRevision: revision, draft: drafts[0]!,
            })
          } catch {

          }
        }
        throw new RuntimeError(
          'REVISION_CONFLICT',
          'Save request does not identify the live native revision',
        )
      }
      return { draftId: drafts[0]!.draftId, revision: drafts[0]!.revision, baseRevision: revision }
    },
  })
  const tools = pipelineTools.map(tool => tool.name !== 'office_save' || !options.savePolicy ? tool : {
    ...tool,
    async execute(input: Record<string, unknown>, runtime: RuntimeToolContext) {
      const context = bindContext(runtime)
      const policy = options.savePolicy!(runtime)
      if (policy === 'unknown')
        throw new RuntimeError(
          'SAVE_POLICY_UNKNOWN',
          'The original task does not explicitly authorize current native presentation saving',
        )
      if (policy === 'pipeline-required') return tool.execute(input, runtime)
      if (policy !== 'current-native')
        throw new RuntimeError(
          'SAVE_POLICY_UNKNOWN',
          'The host presentation save policy is unavailable',
        )
      if (!input || typeof input !== 'object' || Array.isArray(input) || Object.keys(input).length)
        throw new RuntimeError(
          'INVALID_ARGUMENT',
          'Ordinary current native presentation saving accepts only {}',
        )
      if (!options.saveCurrentNative)
        throw new RuntimeError(
          'CAPABILITY_UNSUPPORTED',
          'The current native presentation save broker is unavailable',
        )
      host.authorize(context, 'office_save_current_native')
      return options.saveCurrentNative(runtime)
    },
  })
  return {
    tools,
    lifecycle,
    readOperationEvidence(context, method, input) {
      if (context.authorizationBindingId !== `${options.binding.workspaceId}:${options.binding.hostEpoch}` ||
        context.taskId !== context.runId || context.rootTaskId !== context.runId || context.actor !== 'root-coordinator')
        throw new Error('CAPABILITY_DENIED: receipt evidence belongs to another presentation binding')
      return receiptVerifier.readOperationEvidence(context, method, input)
    },
    async readSavedCompletion(context, draftId) {
      if (context.authorizationBindingId !== `${options.binding.workspaceId}:${options.binding.hostEpoch}` ||
        context.taskId !== context.runId || context.rootTaskId !== context.runId || context.actor !== 'root-coordinator')
        throw new Error('CAPABILITY_DENIED: completion evidence belongs to another presentation binding')
      return receiptVerifier.readSavedCompletion(context, draftId)
    },
    async verifyRun(runId) {
      if (stopped.has(runId) || lifecycle.cancellationState(runId))
        return {
          status: 'partial',
          detail: 'PPT 完成核验权限已结束。',
          errorCode: 'WRITE_EPOCH_REVOKED',
        }
      const runContexts = contexts.get(runId)
      for (const context of runContexts?.values() ?? []) {
        try {
          const operation = receiptVerifier.operationStatus(context)
          if (operation?.state === 'pending' || operation?.state === 'unknown')
            return { status: 'partial', detail: 'PPT 编译、发布或保存仍有未决操作，须先核对收据。' }
        } catch (error) {
          const errorCode =
            error && typeof error === 'object' && 'code' in error && typeof error.code === 'string'
              ? error.code
              : error instanceof Error
                ? (/^[A-Z][A-Z0-9_]+(?=:|$)/.exec(error.message)?.[0] ?? 'PPT_RECEIPT_UNAVAILABLE')
                : 'PPT_RECEIPT_UNAVAILABLE'
          return { status: 'partial', detail: `PPT 操作收据不可用：${errorCode}。`, errorCode }
        }
      }
      const drafts = options.store
        .list<PresentationDraft>('drafts')
        .filter((draft) => draft.rootTaskId === runId)
      if (attempted.has(runId) && !drafts.length)
        return { status: 'partial', detail: 'PPT 任务尚未形成可验证的原生草稿。' }
      for (const draft of drafts) {
        if (
          draft.state !== 'ready' ||
          !draft.readyReceiptId ||
          !draft.subject ||
          draft.subject.draftRevision !== draft.revision
        )
          return { status: 'partial', detail: 'PPT 草稿尚未通过当前版本的全部必需检查。' }
        if (options.requiresSavedArtifact?.(runId)) {
          const saved = options.store
            .list<PresentationSaveReceipt>('save-receipts')
            .some(
              (receipt) =>
                receipt.draftId === draft.draftId &&
                receipt.savedDraftRevision === draft.revision &&
                receipt.reopenedSuccessfully,
            )
          if (!saved)
            return { status: 'partial', detail: 'PPT 已具备预览稿，尚无当前版本的文件保存收据。' }
        }
      }
      return { status: 'completed' }
    },
    async fenceRun(runId) {

      stopped.add(runId)
      const context = contexts.get(runId)?.values().next().value as PresentationContext | undefined
      if (!context) return { state: 'revoked' }
      try {
        await lifecycle.cancel({ ...context, operationKey: `host-fence:${runId}` })
        host.releaseRun(runId)
        contexts.delete(runId)
        return { state: 'revoked' }
      } catch {
        return { state: 'unknown' }
      }
    },
    async settleRun(runId) {
      stopped.add(runId)
      const context = contexts.get(runId)?.values().next().value as PresentationContext | undefined
      if (!context) return { state: 'revoked' }
      try {
        const drafts = options.store
          .list<PresentationDraft>('drafts')
          .filter((draft) => draft.rootTaskId === runId)

        await host.fence(context, drafts)
        host.releaseRun(runId)
        contexts.delete(runId)
        return { state: 'revoked' }
      } catch {
        return { state: 'unknown' }
      }
    },
  }
}
