import { createHash, randomUUID } from 'node:crypto'
import {
  closeSync,
  existsSync,
  fsyncSync,
  linkSync,
  lstatSync,
  openSync,
  readFileSync,
  renameSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { basename, dirname, extname, isAbsolute, join } from 'node:path'
import type { WebContents } from 'electron'
import {
  RuntimeError,
  type ConversationScope,
  type ResolvedScope,
  type RuntimeToolContext,
  type RuntimeToolDefinition,
} from '../../../../packages/agent-runtime/src/types'
import type {
  AgentWorkspaceBinding,
  AgentWorkspaceRequest,
  AgentWorkspaceResult,
} from '../../../../packages/electron-utils/src/agent-workspace-wire'
import type { AgentWorkspaceSaveRevisionProof } from '../../../../packages/electron-utils/src/agent-workspace-main'
import type {
  AgentNativeSaveAcknowledgement,
  AgentNativeSaveCapture,
  AgentNativeSaveNeedsPath,
  AgentNativeSaveState,
} from '../../../../packages/electron-utils/src/agent-workspace-save-wire'
import type {
  PrepareAgentNativeSave,
  PreparedAgentNativeSave,
  AgentNativeSaveValidation,
} from '../../../../packages/electron-utils/src/agent-native-save-main'

const sha = (bytes: Uint8Array | string) => createHash('sha256').update(bytes).digest('hex')
const MAX_SAVE_BYTES = 512 * 1024 * 1024
function fail(code: string, message: string): never {
  throw new RuntimeError(code, message)
}
const sameBinding = (a: AgentWorkspaceBinding | undefined, b: AgentWorkspaceBinding) =>
  !!a &&
  a.documentId === b.documentId &&
  a.workspaceId === b.workspaceId &&
  a.hostEpoch === b.hostEpoch &&
  a.kind === b.kind
export interface AgentSaveReceipt {
  operationId: string
  state: 'saved'
  documentId: string
  workspaceId: string

  filePath?: string
  savedRevision: string
  currentRevision: string
  stillDirty: boolean
  serializedSha256: string
  byteLength: number
  reopen: AgentNativeSaveValidation
  nativeAcknowledged: boolean
}
export interface AgentSaveOperation {
  operationId: string
  canonical: string
  runId: string
  binding: AgentWorkspaceBinding
  status: 'pending' | 'committed' | 'failed' | 'unknown' | 'needs-path'
  savedRevision?: string
  serializedSha256?: string

  stagedPath?: string
  receipt?: AgentSaveReceipt
  error?: string
}
export interface AgentSaveTarget {
  wc: WebContents
  binding: AgentWorkspaceBinding
  prepare: PrepareAgentNativeSave
}
export interface AgentSaveServiceOptions {
  ledger: {
    getControl<T>(collection: string, key: string): T | undefined
    putControl<T>(collection: string, key: string, value: T): void
  }
  authorizeRun(runId: string): boolean
  resolveTarget(context: RuntimeToolContext): AgentSaveTarget | Promise<AgentSaveTarget>
  currentBinding(wc: WebContents): AgentWorkspaceBinding | undefined

  prepareRevisionTransition?(
    context: RuntimeToolContext,
    target: AgentSaveTarget,
  ): ((proof: AgentWorkspaceSaveRevisionProof) => boolean) | undefined

  recordSavedIdentity?(
    context: RuntimeToolContext,
    binding: AgentWorkspaceBinding,
    path: string,
  ): void
  request(
    wc: WebContents,
    method: AgentWorkspaceRequest['method'],
    params: AgentWorkspaceRequest['params'],
  ): Promise<AgentWorkspaceResult>
  registerFence(
    wc: WebContents,
    key: string,
    fence: () => Promise<{ state: 'revoked' | 'unknown' }>,
  ): () => void
}

export function createAgentSaveService(options: AgentSaveServiceOptions) {
  const runs = new Map<
    string,
    {
      controller: AbortController
      pending: Set<Promise<unknown>>
      unknown: boolean
      unregister: Set<() => void>
      targets: Set<AgentSaveTarget>
    }
  >()
  const activeCalls = new Map<string, Promise<unknown>>()
  const targets = new Set<string>()
  const getRun = (runId: string) => {
    let run = runs.get(runId)
    if (!run) {
      run = {
        controller: new AbortController(),
        pending: new Set(),
        unknown: false,
        unregister: new Set(),
        targets: new Set(),
      }
      runs.set(runId, run)
    }
    return run
  }
  const put = (record: AgentSaveOperation) => {
    const index = options.ledger.getControl<{ operationIds: string[] }>(
      'native-save-runs',
      record.runId,
    ) ?? { operationIds: [] }
    if (!index.operationIds.includes(record.operationId)) {
      index.operationIds.push(record.operationId)

      options.ledger.putControl('native-save-runs', record.runId, index)
    }
    options.ledger.putControl('native-save-operations', record.operationId, structuredClone(record))
  }
  const durableUnknown = (runId: string) =>
    (
      options.ledger.getControl<{ operationIds: string[] }>('native-save-runs', runId)
        ?.operationIds ?? []
    ).some((id) => {
      const operation = options.ledger.getControl<AgentSaveOperation>('native-save-operations', id)
      return (
        !operation ||
        operation.status === 'unknown' ||
        (operation.status === 'pending' && !activeCalls.has(id))
      )
    })
  const durableAttention = (runId: string) => {
    const ids =
      options.ledger.getControl<{ operationIds: string[] }>('native-save-runs', runId)
        ?.operationIds ?? []
    const latest = ids.length
      ? options.ledger.getControl<AgentSaveOperation>('native-save-operations', ids[ids.length - 1])
      : undefined
    return (
      !!latest &&
      (latest.status === 'failed' ||
        latest.status === 'needs-path' ||
        (latest.status === 'committed' &&
          (!!latest.error || latest.receipt?.nativeAcknowledged !== true)))
    )
  }
  const assertActive = (
    context: RuntimeToolContext,
    target: AgentSaveTarget,
    signal: AbortSignal,
  ) => {
    if (signal.aborted || !options.authorizeRun(context.runId))
      fail('WRITE_EPOCH_REVOKED', 'Native save task is cancelled or no longer authorized')
    if (target.wc.isDestroyed() || !sameBinding(options.currentBinding(target.wc), target.binding))
      fail('DOCUMENT_CLOSED', 'Native save binding changed')
    if (
      target.binding.documentId !== context.documentId ||
      target.binding.workspaceId !== context.workspaceId ||
      target.binding.kind !== context.documentKind
    )
      fail('CAPABILITY_DENIED', 'Native save target is outside the current document')
  }
  async function perform(
    context: RuntimeToolContext,
    operationId: string,
    target: AgentSaveTarget,
    signal: AbortSignal,
    record: AgentSaveOperation,
  ) {
    let capture: AgentNativeSaveCapture | undefined,
      prepared: PreparedAgentNativeSave | undefined,
      temp: string | undefined
    let committed = false,
      commitAttempted = false,
      lockedPath: string | undefined
    try {
      assertActive(context, target, signal)
      const advanceRevision = options.prepareRevisionTransition?.(context, target)
      const captured = (
        await options.request(target.wc, 'save-capture', { save: { runId: context.runId } })
      ).value as AgentNativeSaveCapture | AgentNativeSaveNeedsPath
      if (
        captured?.status === 'captured' &&
        typeof captured.captureId === 'string' &&
        captured.captureId &&
        captured.captureId.length <= 512
      )
        capture = captured
      assertActive(context, target, signal)
      if (captured?.status === 'needs-path') {
        record.status = 'needs-path'
        put(record)
        return { state: 'needs-path', operationId, reason: captured.reason, saved: false }
      }
      if (
        !captured ||
        captured.status !== 'captured' ||
        typeof captured.captureId !== 'string' ||
        !captured.captureId ||
        captured.captureId.length > 512 ||
        typeof captured.revision !== 'string' ||
        !captured.revision ||
        captured.revision.length > 512
      )
        fail(
          'INVALID_SAVE_CAPTURE',
          'Native serializer did not return an exact revision-bound snapshot',
        )
      capture = captured
      record.savedRevision = capture.revision
      put(record)
      prepared = await target.prepare(capture, signal)
      assertActive(context, target, signal)
      if (
        !prepared ||
        !isAbsolute(prepared.targetPath) ||
        !(prepared.bytes instanceof Uint8Array) ||
        !prepared.bytes.byteLength ||
        prepared.bytes.byteLength > MAX_SAVE_BYTES ||
        (prepared.expectedFileSha256 !== null &&
          !/^[a-f0-9]{64}$/i.test(prepared.expectedFileSha256)) ||
        (prepared.expectedFileSha256 === null && target.binding.kind !== 'slides')
      )
        fail(
          'INVALID_SAVE_CAPTURE',
          'Native save preparation is incomplete or exceeds its byte budget',
        )
      if (
        ['AsyncFunction', 'AsyncGeneratorFunction'].includes(
          prepared.assertCurrent.constructor.name,
        ) ||
        ['AsyncFunction', 'AsyncGeneratorFunction'].includes(prepared.commitNative.constructor.name)
      )
        fail('INVALID_SAVE_ADAPTER', 'Final native save checks and bookkeeping must be synchronous')
      lockedPath =
        process.platform === 'win32' ? prepared.targetPath.toLowerCase() : prepared.targetPath
      if (targets.has(lockedPath))
        fail('SAVE_BUSY', 'Another native save is committing this document')
      targets.add(lockedPath)
      const firstSave = prepared.expectedFileSha256 === null
      let mode = 0o600
      if (!firstSave) {
        const info = lstatSync(prepared.targetPath)
        if (!info.isFile() || info.isSymbolicLink())
          fail('SAVE_TARGET_UNAVAILABLE', 'The bound save target is not an ordinary existing file')
        if (sha(readFileSync(prepared.targetPath)) !== prepared.expectedFileSha256)
          fail('EXTERNAL_MODIFICATION', 'The opened document changed on disk')
        mode = info.mode & 0o777
      }
      prepared.assertCurrent()
      const bytes = Uint8Array.from(prepared.bytes),
        serializedSha256 = sha(bytes)
      record.serializedSha256 = serializedSha256
      put(record)
      temp = join(
        dirname(prepared.targetPath),
        `${basename(prepared.targetPath)}.${randomUUID()}.agent-save${extname(prepared.targetPath)}`,
      )
      record.stagedPath = temp
      put(record)
      const fd = openSync(temp, 'wx', mode)
      try {
        writeFileSync(fd, bytes)
        fsyncSync(fd)
      } finally {
        closeSync(fd)
      }
      const validation = await prepared.reopenStaged(temp)
      assertActive(context, target, signal)
      const expectedFormat = (
        { docs: 'docx', sheets: 'xlsx', markdown: 'markdown', pdf: 'pdf', slides: 'pptx' } as Record<string, string>
      )[target.binding.kind]
      if (
        !validation ||
        validation.opened !== true ||
        validation.format !== expectedFormat ||
        sha(readFileSync(temp)) !== serializedSha256
      )
        fail('SAVE_REOPEN_FAILED', 'Native reader did not verify the exact staged document')
      const state = (
        await options.request(target.wc, 'save-state', { save: { captureId: capture.captureId } })
      ).value as AgentNativeSaveState
      assertActive(context, target, signal)
      if (
        !state ||
        state.captureId !== capture.captureId ||
        state.captureAvailable !== true ||
        typeof state.currentRevision !== 'string' ||
        !state.currentRevision ||
        state.currentRevision.length > 512
      )
        fail('SAVE_CAPTURE_EXPIRED', 'The native snapshot no longer belongs to this editor')

      prepared.assertCurrent()
      if (!firstSave && sha(readFileSync(prepared.targetPath)) !== prepared.expectedFileSha256)
        fail('EXTERNAL_MODIFICATION', 'The save target changed before commit')
      assertActive(context, target, signal)
      commitAttempted = true
      if (firstSave) {
        try {

          linkSync(temp, prepared.targetPath)
        } catch (error) {
          if ((error as NodeJS.ErrnoException)?.code === 'EEXIST') {
            commitAttempted = false
            fail('SAVE_TARGET_EXISTS', 'The new presentation location already exists')
          }
          throw error
        }
        committed = true
        try {
          unlinkSync(temp)
          temp = undefined
          delete record.stagedPath
        } catch {

        }
      } else {
        renameSync(temp, prepared.targetPath)
        temp = undefined
        delete record.stagedPath
        committed = true
      }
      const nativeReceipt = prepared.commitNative({ serializedSha256, validation })
      if (nativeReceipt && typeof (nativeReceipt as { then?: unknown }).then === 'function')
        fail('INVALID_SAVE_ADAPTER', 'Native commit bookkeeping returned a Promise')
      const receipt: AgentSaveReceipt = {
        operationId,
        state: 'saved',
        documentId: target.binding.documentId,
        workspaceId: target.binding.workspaceId,
        ...(firstSave ? { filePath: prepared.targetPath } : {}),
        savedRevision: capture.revision,
        currentRevision: state.currentRevision,
        stillDirty: true,
        serializedSha256,
        byteLength: bytes.byteLength,
        reopen: validation,
        nativeAcknowledged: false,
      }
      record.status = 'committed'
      record.receipt = receipt
      put(record)
      if (sha(readFileSync(prepared.targetPath)) !== serializedSha256)
        fail('COMMIT_OUTCOME_UNKNOWN', 'The persisted file changed immediately after commit')
      const identityResult: unknown = options.recordSavedIdentity?.(
        context,
        target.binding,
        prepared.targetPath,
      )
      if (identityResult && typeof (identityResult as { then?: unknown }).then === 'function')
        fail('INVALID_SAVE_ADAPTER', 'Saved identity bookkeeping returned a Promise')
      await prepared.afterCommit?.()
      let revisionProof: AgentWorkspaceSaveRevisionProof | undefined
      if (
        !target.wc.isDestroyed() &&
        sameBinding(options.currentBinding(target.wc), target.binding)
      ) {
        const acknowledgementResult = await options.request(target.wc, 'save-ack', {
          save: {
            captureId: capture.captureId,
            savedRevision: capture.revision,
            serializedSha256,
            nativeReceipt,
          },
        })
        const acknowledgement = acknowledgementResult.value as AgentNativeSaveAcknowledgement
        if (
          !acknowledgement ||
          acknowledgement.captureId !== capture.captureId ||
          acknowledgement.savedRevision !== capture.revision ||
          typeof acknowledgement.stillDirty !== 'boolean' ||
          typeof acknowledgement.snapshotMatchesLive !== 'boolean' ||
          typeof acknowledgement.currentRevision !== 'string' ||
          !acknowledgement.currentRevision ||
          acknowledgement.currentRevision.length > 512 ||
          (!acknowledgement.stillDirty && !acknowledgement.snapshotMatchesLive)
        )
          fail(
            'INVALID_SAVE_RECEIPT',
            'Native save acknowledgement is inconsistent with its captured revision',
          )
        receipt.currentRevision = acknowledgement.currentRevision
        receipt.stillDirty = acknowledgement.stillDirty || !acknowledgement.snapshotMatchesLive
        receipt.nativeAcknowledged = true
        const finalPath = await prepared.afterAcknowledgement?.()
        if (finalPath !== undefined) {
          if (!firstSave || !isAbsolute(finalPath) || sha(readFileSync(finalPath)) !== serializedSha256)
            fail('COMMIT_OUTCOME_UNKNOWN', 'The final saved presentation location could not be verified')
          receipt.filePath = finalPath
          if (finalPath !== prepared.targetPath) {
            const updated: unknown = options.recordSavedIdentity?.(context, target.binding, finalPath)
            if (updated && typeof (updated as { then?: unknown }).then === 'function')
              fail('INVALID_SAVE_ADAPTER', 'Saved identity bookkeeping returned a Promise')
          }
        }
        if (acknowledgementResult.revision === acknowledgement.currentRevision)
          revisionProof = {
            savedRevision: capture.revision,
            beforeAcknowledgementRevision:
              state.currentRevision === capture.revision
                ? acknowledgement.beforeAcknowledgementRevision
                : undefined,
            currentRevision: acknowledgement.currentRevision,
            nativeAcknowledged: receipt.nativeAcknowledged,
            snapshotMatchesLive: acknowledgement.snapshotMatchesLive,
            stillDirty: receipt.stillDirty,
          }
      }
      record.receipt = receipt
      put(record)
      if (advanceRevision && revisionProof && !signal.aborted && options.authorizeRun(context.runId))
        advanceRevision(revisionProof)
      return structuredClone(receipt)
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error)
      const code =
        error && typeof error === 'object' && 'code' in error
          ? String(error.code)
          : message.split(':')[0]
      if (committed) {
        if (record.receipt && code !== 'COMMIT_OUTCOME_UNKNOWN') {
          record.receipt.stillDirty = true
          record.status = 'committed'
          record.error = message
          put(record)
          return structuredClone(record.receipt)
        }
        record.status = 'unknown'
        getRun(context.runId).unknown = true
      } else {
        record.status = commitAttempted ? 'unknown' : 'failed'
        if (commitAttempted) getRun(context.runId).unknown = true
      }
      record.error = message
      put(record)
      throw error
    } finally {
      if (lockedPath) targets.delete(lockedPath)
      if (temp && record.status !== 'unknown' && existsSync(temp)) {
        try {
          unlinkSync(temp)
        } catch {

        }
      }
      try {
        await prepared?.discard?.()
      } catch {

      }
      if (capture && !target.wc.isDestroyed()) {
        try {
          await options.request(target.wc, 'save-discard', {
            save: { captureId: capture.captureId },
          })
        } catch {

        }
      }
    }
  }
  async function save(context: RuntimeToolContext): Promise<unknown> {
    if (!context.toolCallId)
      fail('INVALID_ARGUMENT', 'Native save requires a stable runtime tool call identity')
    const target = await options.resolveTarget(context),
      run = getRun(context.runId)
    const signal = AbortSignal.any([context.signal, run.controller.signal])
    assertActive(context, target, signal)
    run.targets.add(target)
    const operationId = `save_${sha(JSON.stringify([context.scope.accountScope, context.scope.documentId, context.scope.workspaceId, context.scope.conversationId, context.runId, context.toolCallId]))}`
    const canonical = JSON.stringify([
      target.binding.documentId,
      target.binding.workspaceId,
      target.binding.hostEpoch,
      target.binding.kind,
      context.runId,
      context.toolCallId,
    ])
    const previous = options.ledger.getControl<AgentSaveOperation>(
      'native-save-operations',
      operationId,
    )
    if (previous) {
      if (previous.canonical !== canonical)
        fail('IDEMPOTENCY_MISMATCH', 'Native save tool call changed its bound document')
      const running = activeCalls.get(operationId)
      if (running) return running
      if (previous.status === 'committed' && previous.receipt)
        return structuredClone(previous.receipt)
      if (previous.status === 'needs-path')
        return { state: 'needs-path', operationId, saved: false }
      fail(
        previous.status === 'pending' || previous.status === 'unknown'
          ? 'COMMIT_OUTCOME_UNKNOWN'
          : 'SAVE_PREVIOUSLY_FAILED',
        'The existing save operation must be inspected; it will not be replayed',
      )
    }
    if (run.unknown || durableUnknown(context.runId))
      fail(
        'COMMIT_OUTCOME_UNKNOWN',
        'An earlier native save must be reconciled before admitting another save',
      )
    const unregister = options.registerFence(target.wc, `native-save:${operationId}`, () =>
      fenceRun(context.runId),
    )
    run.unregister.add(unregister)
    const record: AgentSaveOperation = {
      operationId,
      canonical,
      runId: context.runId,
      binding: { ...target.binding },
      status: 'pending',
    }
    put(record)
    const pending = perform(context, operationId, target, signal, record)
    activeCalls.set(operationId, pending)
    run.pending.add(pending)
    try {
      return await pending
    } finally {
      activeCalls.delete(operationId)
      run.pending.delete(pending)
      unregister()
      run.unregister.delete(unregister)
    }
  }
  async function fenceRun(runId: string): Promise<{ state: 'revoked' | 'unknown' }> {
    const run = getRun(runId)
    run.controller.abort()
    const revocations = [...run.targets]
      .filter(
        (target) =>
          !target.wc.isDestroyed() &&
          sameBinding(options.currentBinding(target.wc), target.binding),
      )
      .map((target) => options.request(target.wc, 'save-revoke', { save: { runId } }))
    await Promise.allSettled([...revocations, ...run.pending])
    run.targets.clear()
    return { state: run.unknown || durableUnknown(runId) ? 'unknown' : 'revoked' }
  }
  function tools(_scope?: ResolvedScope | ConversationScope): RuntimeToolDefinition[] {
    return [
      {
        name: 'office_save',
        description:
          'Save the exact current native document snapshot. An untitled presentation receives a new file in the configured default folder; other documents without a chosen file return needs-path. Returns the saved native revision and whether newer edits remain unsaved.',
        effect: 'write',
        inputSchema: { type: 'object', additionalProperties: false, properties: {} },
        async execute(input, context) {
          if (
            !input ||
            typeof input !== 'object' ||
            Array.isArray(input) ||
            Object.keys(input).length
          )
            fail('INVALID_ARGUMENT', 'office_save accepts no path or other model arguments')
          return save(context)
        },
      },
    ]
  }
  return {
    tools,
    save,
    fenceRun,
    verifyRun(runId: string) {
      const run = runs.get(runId)
      return {
        status:
          run?.unknown || durableUnknown(runId) || durableAttention(runId)
            ? ('needs-attention' as const)
            : run?.pending.size
              ? ('running' as const)
              : ('completed' as const),
      }
    },
    async close() {
      await Promise.all([...runs.keys()].map(fenceRun))
    },
  }
}
