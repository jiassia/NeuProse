import { ipcMain } from 'electron'
import type { IpcMainEvent, WebContents } from 'electron'
import { randomUUID } from 'node:crypto'
import {
  AgentWorkspaceCheckpointStore,
  type AgentCheckpointScope,
  type AgentCheckpointLoaded,
  type AgentCheckpointSummary,
} from './agent-workspace-checkpoint'
import {
  canonicalWorkspaceInput,
  type AgentWorkspaceJournal,
  type AgentWorkspaceOperationRecord,
} from './agent-workspace-journal'
import {
  AGENT_WORKSPACE_CHANNELS,
  AgentWorkspaceAuthorityError,
  type AgentWorkspaceBinding,
  type AgentWorkspaceGuard,
  type AgentWorkspaceRequest,
  type AgentWorkspaceResult,
  type AgentWorkspaceTool,
} from './agent-workspace-wire'

export interface AgentWorkspaceRunContext {
  scope: { accountScope: string; documentId: string; conversationId: string }
  runId: string
  sessionId: string
  workspaceId: string
  signal: AbortSignal

  toolCallId?: string
}

export type AgentWorkspaceRunIdentity = Pick<
  AgentWorkspaceRunContext,
  'scope' | 'runId' | 'workspaceId' | 'signal'
>
type Handler = (
  request: AgentWorkspaceRequest,
) => AgentWorkspaceResult | Promise<AgentWorkspaceResult>
interface BoundRun {
  scope: AgentCheckpointScope
  guard: AgentWorkspaceGuard
  closed: boolean
  unknown: boolean
  fencePending: boolean
  operationSequence: number
  pendingOperations: number
  operations: Map<string, AgentWorkspaceOperationRecord>
}
interface BoundAuthority {
  wc: WebContents
  binding: AgentWorkspaceBinding
  accepting: boolean
  handler?: Handler
  runs: Map<string, BoundRun>
}
const authorities = new Map<number, BoundAuthority>()
const authorityHistory = new WeakMap<WebContents, BoundAuthority>()
const nativeRunAuthorities = new Map<string, BoundAuthority>()
function sameAuthority(a: BoundAuthority, b: BoundAuthority): boolean {
  return (
    !!a.handler &&
    a.handler === b.handler &&
    a.binding.documentId === b.binding.documentId &&
    a.binding.workspaceId === b.binding.workspaceId &&
    a.binding.hostEpoch === b.binding.hostEpoch &&
    a.binding.kind === b.binding.kind
  )
}
function liveNativePeer(authority: BoundAuthority): BoundAuthority | undefined {
  return [...authorities.values()].find(
    (peer) =>
      peer !== authority &&
      !peer.wc.isDestroyed() &&
      peer.accepting &&
      sameAuthority(authority, peer),
  )
}

export function agentWorkspacesShareAuthority(first: WebContents, second: WebContents): boolean {
  const a = authorities.get(first.id) ?? authorityHistory.get(first)
  const b = authorities.get(second.id) ?? authorityHistory.get(second)
  return !!a && !!b && sameAuthority(a, b)
}

export function detachAgentWorkspaceView(wc: WebContents): boolean {
  const authority = authorities.get(wc.id)
  const peer = authority && liveNativePeer(authority)
  if (!authority || !peer) return false
  const hooks = lifecycleFences.get(wc.id)
  if (hooks) {
    const target = lifecycleFences.get(peer.wc.id) ?? new Map()
    for (const [key, hook] of hooks) {
      if (target.has(key) && target.get(key) !== hook) return false
    }
    for (const [key, hook] of hooks) target.set(key, hook)
    lifecycleFences.set(peer.wc.id, target)
    lifecycleFences.delete(wc.id)
  }
  authorities.delete(wc.id)
  return true
}
const observedContents = new WeakSet<WebContents>()
const runFaults = new Map<string, string>()
const lifecycleFences = new Map<
  number,
  Map<string, () => Promise<{ state: 'revoked' | 'unknown' }>>
>()
const observedFenceContents = new WeakSet<WebContents>()
const rendererReady = new Map<number, unknown>()
const rendererDisposers = new Map<number, () => void>()
const readyWaiters = new Map<
  string,
  {
    senderId: number
    frame: unknown
    method: AgentWorkspaceRequest['method']
    resolve(terminated: boolean): void
    reject(error: Error): void
    timer: ReturnType<typeof setTimeout>
  }
>()
const pending = new Map<
  string,
  {
    senderId: number
    frame: unknown
    method: AgentWorkspaceRequest['method']
    resolve: (result: AgentWorkspaceResult) => void
    reject: (error: Error) => void
    timer: ReturnType<typeof setTimeout>
  }
>()
let installed = false
let operationJournal: AgentWorkspaceJournal | undefined
let nativeCheckpoints: AgentWorkspaceCheckpointStore | undefined

export function configureAgentWorkspaceJournal(journal: AgentWorkspaceJournal): void {
  operationJournal = journal
}

export function configureAgentWorkspaceCheckpoints(
  store: string | AgentWorkspaceCheckpointStore | undefined,
): void {
  nativeCheckpoints = typeof store === 'string' ? new AgentWorkspaceCheckpointStore(store) : store
}

const checkpointScope = (context: AgentWorkspaceRunIdentity): AgentCheckpointScope => ({
  ...context.scope,
  workspaceId: context.workspaceId,
})
const sameCheckpointScope = (a: AgentCheckpointScope, b: AgentCheckpointScope) =>
  a.accountScope === b.accountScope &&
  a.documentId === b.documentId &&
  a.workspaceId === b.workspaceId &&
  a.conversationId === b.conversationId

function publicWorkspaceResult(result: AgentWorkspaceResult): AgentWorkspaceResult {
  return {
    revision: result.revision,
    value: result.value,
    ...(result.checkpointReceipt ? { checkpointReceipt: result.checkpointReceipt } : {}),
  }
}
async function persistNativeOperation(
  operation: AgentWorkspaceOperationRecord,
  result: AgentWorkspaceResult,
): Promise<AgentWorkspaceResult> {
  if (!nativeCheckpoints) return publicWorkspaceResult(result)
  if (!operation.scope || !result.nativeCheckpoint)
    throw new Error('COMMIT_OUTCOME_UNKNOWN: complete native checkpoint was not returned')
  const checkpointReceipt = await nativeCheckpoints.persist({
    scope: operation.scope,
    binding: operation.binding,
    guard: operation.guard,
    canonical: operation.canonical,
    result,
    nativeCheckpoint: result.nativeCheckpoint,
  })
  return { ...publicWorkspaceResult(result), checkpointReceipt }
}

export function registerAgentWorkspaceLifecycleFence(
  wc: WebContents,
  key: string,
  fence: () => Promise<{ state: 'revoked' | 'unknown' }>,
): () => void {
  if (!key || key.length > 512)
    throw new Error('INVALID_ARGUMENT: lifecycle fence identity is required')
  const hooks = lifecycleFences.get(wc.id) ?? new Map()
  if (hooks.size >= 256 && !hooks.has(key))
    throw new Error('PAYLOAD_LIMIT: too many target lifecycle fences')
  hooks.set(key, fence)
  lifecycleFences.set(wc.id, hooks)
  if (!observedFenceContents.has(wc)) {
    observedFenceContents.add(wc)
    wc.once('destroyed', () => {
      if (!detachAgentWorkspaceView(wc)) lifecycleFences.delete(wc.id)
    })
  }
  return () => {
    for (const registered of lifecycleFences.values())
      if (registered.get(key) === fence) registered.delete(key)
  }
}

function validResult(value: unknown): value is AgentWorkspaceResult {
  return (
    !!value &&
    typeof value === 'object' &&
    typeof (value as AgentWorkspaceResult).revision === 'string' &&
    (value as AgentWorkspaceResult).revision.length <= 512 &&
    Object.hasOwn(value, 'value')
  )
}

export function registerAgentWorkspaceIpc(): void {
  if (installed) return
  installed = true
  ipcMain.on(AGENT_WORKSPACE_CHANNELS.ready, (event: IpcMainEvent, value: unknown) => {
    if (event.senderFrame !== event.sender.mainFrame || !value || typeof value !== 'object') return
    const state = value as { ready?: unknown; disposed?: unknown }
    if (typeof state.ready !== 'boolean') return
    if (!state.ready) {
      rendererReady.delete(event.sender.id)
      if (state.disposed === true) rendererDisposers.get(event.sender.id)?.()
      return
    }
    rendererReady.set(event.sender.id, event.senderFrame)
    for (const [id, waiter] of readyWaiters)
      if (waiter.senderId === event.sender.id && waiter.frame === event.senderFrame) {
        clearTimeout(waiter.timer)
        readyWaiters.delete(id)
        waiter.resolve(false)
      }
  })
  ipcMain.on(AGENT_WORKSPACE_CHANNELS.response, (event: IpcMainEvent, response: unknown) => {
    if (!response || typeof response !== 'object') return
    const item = response as {
      requestId?: unknown
      ok?: unknown
      result?: unknown
      error?: unknown
    }
    if (typeof item.requestId !== 'string') return
    const waiter = pending.get(item.requestId)
    if (
      !waiter ||
      event.sender.id !== waiter.senderId ||
      event.senderFrame !== waiter.frame ||
      event.senderFrame !== event.sender.mainFrame
    )
      return
    pending.delete(item.requestId)
    clearTimeout(waiter.timer)
    if (item.ok === true && validResult(item.result)) waiter.resolve(item.result)
    else {
      const error =
        item.error && typeof item.error === 'object'
          ? (item.error as { code?: unknown; message?: unknown; sideEffect?: unknown; currentRevision?: unknown })
          : undefined
      const message =
        typeof error?.message === 'string'
          ? error.message.slice(0, 2000)
          : typeof item.error === 'string'
            ? item.error.slice(0, 2000)
            : 'INVALID_ARGUMENT: invalid authority response'
      const failure = new Error(message) as Error & {
        code: string
        currentRevision?: string
        sideEffect: 'none' | 'may-have-occurred'
      }
      failure.code =
        typeof error?.code === 'string' && /^[A-Z][A-Z0-9_]{0,63}$/.test(error.code)
          ? error.code
          : 'INTERNAL_ERROR'
      failure.sideEffect = error?.sideEffect === 'none' ? 'none' : 'may-have-occurred'
      if (failure.code === 'REVISION_CONFLICT' && typeof error?.currentRevision === 'string' && error.currentRevision.length <= 512)
        failure.currentRevision = error.currentRevision
      waiter.reject(failure)
    }
  })
}

export function bindAgentWorkspace(
  wc: WebContents,
  binding: AgentWorkspaceBinding,
  handler?: Handler,
): void {
  const prior = authorities.get(wc.id)
  if (
    prior &&
    prior.binding.documentId === binding.documentId &&
    prior.binding.workspaceId === binding.workspaceId &&
    prior.binding.hostEpoch === binding.hostEpoch
  ) {
    if ([...prior.runs.values()].some((run) => run.fencePending))
      throw new Error('FENCE_PENDING: previous authority barrier is unresolved')
    if (handler) prior.handler = handler
    if ([...prior.runs.values()].every((run) => run.closed && !run.fencePending))
      prior.accepting = true
    return
  }
  if (
    prior &&
    [...prior.runs.values()].some((run) => !run.closed || run.fencePending) &&
    !detachAgentWorkspaceView(wc)
  )
    throw new Error('FENCE_PENDING: close active write leases before rebinding')
  const shared =
    handler &&
    [...authorities.values()].find(
      (peer) =>
        peer.handler === handler &&
        peer.binding.documentId === binding.documentId &&
        peer.binding.workspaceId === binding.workspaceId &&
        peer.binding.hostEpoch === binding.hostEpoch &&
        peer.binding.kind === binding.kind,
    )
  const next: BoundAuthority = {
    wc,
    binding: { ...binding },
    accepting: true,
    ...(handler ? { handler } : {}),
    runs: shared ? shared.runs : new Map(),
  }
  authorities.set(wc.id, next)
  authorityHistory.set(wc, next)
  if (observedContents.has(wc)) return
  observedContents.add(wc)
  let navigationAuthority: BoundAuthority | undefined
  wc.on('did-start-navigation', (_event, _url, inPlace, mainFrame) => {
    if (!mainFrame || inPlace) return
    navigationAuthority = authorities.get(wc.id)
    rendererReady.delete(wc.id)
    if (!detachAgentWorkspaceView(wc)) void fenceAgentWorkspaceAuthority(wc)
  })
  const terminateRemoteAuthority = (authority: BoundAuthority | undefined) => {
    if (!authority || authority.handler) return
    authority.accepting = false
    for (const [runId, run] of authority.runs) {
      if (!run.closed || run.fencePending) {
        run.closed = true
        run.fencePending = false
        run.unknown = true
        runFaults.set(
          runId,
          'The renderer authority terminated; native outcomes require reconciliation',
        )
      }
    }
    for (const [id, waiter] of pending)
      if (waiter.senderId === wc.id) {
        clearTimeout(waiter.timer)
        pending.delete(id)
        if (waiter.method === 'fence')
          waiter.resolve({
            revision: '',
            value: { fenced: true, authorityTerminated: true, earlierOutcomes: 'unknown' },
          })
        else
          waiter.reject(
            new Error('COMMIT_OUTCOME_UNKNOWN: previous renderer execution context terminated'),
          )
      }
    for (const [id, waiter] of readyWaiters)
      if (waiter.senderId === wc.id) {
        clearTimeout(waiter.timer)
        readyWaiters.delete(id)
        if (waiter.method === 'fence') waiter.resolve(true)
        else
          waiter.reject(
            new AgentWorkspaceAuthorityError(
              'HOST_EPOCH_STALE',
              'Previous renderer execution context terminated before its read was dispatched',
            ),
          )
      }
  }
  rendererDisposers.set(wc.id, () => terminateRemoteAuthority(authorities.get(wc.id)))
  wc.on('did-frame-finish-load', (_event, mainFrame) => {
    if (!mainFrame || !navigationAuthority) return

    terminateRemoteAuthority(navigationAuthority)
    navigationAuthority = undefined
  })
  wc.on('render-process-gone', () => {
    rendererReady.delete(wc.id)
    const authority = authorities.get(wc.id)
    if (authority?.handler) {
      if (!detachAgentWorkspaceView(wc)) void fenceAgentWorkspaceAuthority(wc)
    } else terminateRemoteAuthority(authority)
  })
  wc.once('destroyed', () => {
    const authority = authorities.get(wc.id)
    const detached = detachAgentWorkspaceView(wc)
    terminateRemoteAuthority(authority)
    for (const [runId, run] of detached ? [] : (authority?.runs ?? []))
      if (!run.closed || run.fencePending)
        runFaults.set(runId, 'The document authority closed before its write barrier settled')
    authorities.delete(wc.id)
    rendererReady.delete(wc.id)
    rendererDisposers.delete(wc.id)
    for (const [id, waiter] of readyWaiters)
      if (waiter.senderId === wc.id) {
        clearTimeout(waiter.timer)
        readyWaiters.delete(id)
        waiter.reject(new Error('DOCUMENT_CLOSED: editor closed before becoming ready'))
      }
    for (const [id, waiter] of pending)
      if (waiter.senderId === wc.id) {
        clearTimeout(waiter.timer)
        pending.delete(id)
        waiter.reject(new Error('COMMIT_OUTCOME_UNKNOWN: editor process closed'))
      }
  })
}

export function agentWorkspaceBinding(wc: WebContents): AgentWorkspaceBinding | undefined {
  const binding = authorities.get(wc.id)?.binding
  return binding ? { ...binding } : undefined
}

export async function callAgentWorkspace(
  wc: WebContents,
  method: AgentWorkspaceRequest['method'],
  params: AgentWorkspaceRequest['params'],
  guard?: AgentWorkspaceGuard,
  options?: { timeoutMs?: number },
): Promise<AgentWorkspaceResult> {
  const timeoutMs = options?.timeoutMs ?? 30_000
  if (!Number.isSafeInteger(timeoutMs) || timeoutMs < 1 || timeoutMs > 150_000)
    throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'timeoutMs must be between 1 and 150000')
  const authority = authorities.get(wc.id)
  if (!authority || wc.isDestroyed()) throw new Error('HOST_UNAVAILABLE: no live editor authority')
  const request: AgentWorkspaceRequest = {
    requestId: randomUUID(),
    method,
    binding: { ...authority.binding },
    params,
    ...(guard ? { guard: { ...guard } } : {}),
  }
  const timeoutError = () => new Error(
    method === 'apply' || method === 'restore-checkpoint'
      ? 'COMMIT_OUTCOME_UNKNOWN: query the operation before retrying'
      : 'HOST_UNAVAILABLE: authority response timed out',
  )
  if (authority.handler) {
    const result = authority.handler(request)
    if (!(result && typeof (result as Promise<AgentWorkspaceResult>).then === 'function')) return result
    let timer: ReturnType<typeof setTimeout> | undefined
    try {
      return await Promise.race([
        result,
        new Promise<never>((_, reject) => { timer = setTimeout(() => reject(timeoutError()), timeoutMs) }),
      ])
    } finally { clearTimeout(timer) }
  }
  const deadline = Date.now() + timeoutMs
  if (rendererReady.get(wc.id) !== wc.mainFrame) {
    if (pending.size + readyWaiters.size >= 256)
      throw new Error('PAYLOAD_LIMIT: authority request queue is full')
    const terminated = await new Promise<boolean>((resolve, reject) => {
      const timer = setTimeout(
        () => {
          readyWaiters.delete(request.requestId)
          reject(
            new AgentWorkspaceAuthorityError(
              'HOST_UNAVAILABLE',
              `Live editor authority did not become ready within ${timeoutMs / 1000} seconds`,
            ),
          )
        },
        Math.max(1, deadline - Date.now()),
      )
      readyWaiters.set(request.requestId, {
        senderId: wc.id,
        frame: wc.mainFrame,
        method,
        resolve,
        reject,
        timer,
      })
      wc.send(AGENT_WORKSPACE_CHANNELS.probeReady)
    })
    if (terminated && method === 'fence')
      return {
        revision: '',
        value: { fenced: true, authorityTerminated: true, earlierOutcomes: 'unknown' },
      }
    if (authorities.get(wc.id) !== authority || wc.isDestroyed())
      throw new AgentWorkspaceAuthorityError(
        'HOST_EPOCH_STALE',
        'Document authority changed while waiting for readiness',
      )
  }
  if (pending.size + readyWaiters.size >= 256)
    throw new Error('PAYLOAD_LIMIT: authority request queue is full')
  return new Promise((resolve, reject) => {
    const timer = setTimeout(
      () => {
        pending.delete(request.requestId)
        reject(timeoutError())
      },
      Math.max(1, deadline - Date.now()),
    )
    pending.set(request.requestId, {
      senderId: wc.id,
      frame: wc.mainFrame,
      method,
      resolve,
      reject,
      timer,
    })
    wc.send(AGENT_WORKSPACE_CHANNELS.request, request)
  })
}

function boundRun(wc: WebContents, context: AgentWorkspaceRunIdentity) {
  let authority = authorities.get(wc.id)
  if (
    !authority ||
    wc.isDestroyed() ||
    authority.binding.documentId !== context.scope.documentId ||
    authority.binding.workspaceId !== context.workspaceId
  ) {
    const original = nativeRunAuthorities.get(context.runId) ?? authorityHistory.get(wc)
    authority = original && liveNativePeer(original)
  }
  if (
    !authority ||
    authority.binding.documentId !== context.scope.documentId ||
    authority.binding.workspaceId !== context.workspaceId
  )
    throw new Error('CAPABILITY_DENIED: run is not bound to this document')
  return authority
}

export interface AgentWorkspaceSaveRevisionProof {
  savedRevision: string
  beforeAcknowledgementRevision: string | undefined
  currentRevision: string
  nativeAcknowledged: boolean
  snapshotMatchesLive: boolean
  stillDirty: boolean
}

export function prepareAgentWorkspaceSaveRevision(
  wc: WebContents,
  context: AgentWorkspaceRunIdentity,
  binding: AgentWorkspaceBinding,
): ((proof: AgentWorkspaceSaveRevisionProof) => boolean) | undefined {
  const authority = authorities.get(wc.id)
  const scope = checkpointScope(context)
  const run = authority?.runs.get(context.runId)
  if (
    !authority ||
    !authority.accepting ||
    wc.isDestroyed() ||
    context.signal.aborted ||
    !run ||
    run.closed ||
    run.unknown ||
    run.fencePending ||
    run.pendingOperations !== 0 ||
    !sameCheckpointScope(run.scope, scope) ||
    authority.binding.documentId !== binding.documentId ||
    authority.binding.workspaceId !== binding.workspaceId ||
    authority.binding.hostEpoch !== binding.hostEpoch ||
    authority.binding.kind !== binding.kind ||
    binding.documentId !== scope.documentId ||
    binding.workspaceId !== scope.workspaceId
  )
    return undefined
  const guard = { ...run.guard }
  const sequence = run.operationSequence
  const handler = authority.handler
  const frame = wc.mainFrame
  return (proof) => {
    if (
      authorities.get(wc.id) !== authority ||
      authority.runs.get(context.runId) !== run ||
      !authority.accepting ||
      authority.handler !== handler ||
      wc.mainFrame !== frame ||
      wc.isDestroyed() ||
      context.signal.aborted ||
      run.closed ||
      run.unknown ||
      run.fencePending ||
      run.pendingOperations !== 0 ||
      run.operationSequence !== sequence ||
      !sameCheckpointScope(run.scope, scope) ||
      authority.binding.documentId !== binding.documentId ||
      authority.binding.workspaceId !== binding.workspaceId ||
      authority.binding.hostEpoch !== binding.hostEpoch ||
      authority.binding.kind !== binding.kind ||
      run.guard.runId !== guard.runId ||
      run.guard.leaseId !== guard.leaseId ||
      run.guard.writeEpoch !== guard.writeEpoch ||
      run.guard.expectedRevision !== guard.expectedRevision ||
      proof.savedRevision !== guard.expectedRevision ||
      proof.beforeAcknowledgementRevision !== proof.savedRevision ||
      proof.nativeAcknowledged !== true ||
      proof.snapshotMatchesLive !== true ||
      proof.stillDirty !== false ||
      typeof proof.currentRevision !== 'string' ||
      !proof.currentRevision ||
      proof.currentRevision.length > 512
    )
      return false
    run.guard.expectedRevision = proof.currentRevision
    run.operationSequence++
    return true
  }
}

function modelWorkspaceValue(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(modelWorkspaceValue)
  if (!value || typeof value !== 'object') return value
  const object = value as Record<string, unknown>
  const originalAsset =
    typeof object.resourceId === 'string' &&
    typeof object.sha256 === 'string' &&
    typeof object.bytesBase64 === 'string' &&
    !!object.semanticSource
  return Object.fromEntries(
    Object.entries(object)
      .filter(
        ([key]) =>
          key !== 'nativeCheckpoint' &&
          key !== 'nativeState' &&
          (!originalAsset || key !== 'bytesBase64'),
      )
      .map(([key, item]) => [key, modelWorkspaceValue(item)]),
  )
}

function modelWorkspaceResult(result: AgentWorkspaceResult): unknown {
  const value = modelWorkspaceValue(result.value)
  if (!result.checkpointReceipt) return value
  const receipt = structuredClone(result.checkpointReceipt)
  const proof = {
    checkpointReceipt: receipt,
    operationId: receipt.operationId,
    receiptId: receipt.checkpointId,
    revision: result.revision,
    durability: receipt.durability,
  }
  return value && typeof value === 'object' && !Array.isArray(value)
    ? { ...value, ...proof }
    : { value, ...proof }
}

export async function agentWorkspaceTools(wc: WebContents, context: AgentWorkspaceRunContext) {
  const authority = boundRun(wc, context)
  if (!authority.accepting)
    throw new Error('DOCUMENT_CLOSED: live authority is replacing its document')
  const snapshot = await callAgentWorkspace(authority.wc, 'snapshot', {})
  if (!authority.accepting)
    throw new Error('DOCUMENT_CLOSED: live authority changed while reading its snapshot')
  const value = snapshot.value as {
    tools?: AgentWorkspaceTool[]
    checkpointSpec?: { adapterVersion?: string; components?: unknown[]; restorable?: boolean }
  } | null
  const checkpointCapable =
    !!value?.checkpointSpec?.adapterVersion &&
    Array.isArray(value.checkpointSpec.components) &&
    value.checkpointSpec.components.length > 0 &&
    value.checkpointSpec.restorable === true
  const definitions = Array.isArray(value?.tools) ? value.tools : []
  if (definitions.length > 256) throw new Error('PAYLOAD_LIMIT: too many workspace tools')
  const names = new Set<string>()
  const run = authority.runs.get(context.runId) ?? {
    scope: checkpointScope(context),
    guard: {
      runId: context.runId,
      leaseId: randomUUID(),
      writeEpoch: 1,
      expectedRevision: snapshot.revision,
      operationId: '',
    },
    closed: false,
    unknown: false,
    fencePending: false,
    operationSequence: 0,
    pendingOperations: 0,
    operations: new Map(),
  }
  if (!sameCheckpointScope(run.scope, checkpointScope(context)))
    throw new Error('CAPABILITY_DENIED: run belongs to another conversation')
  authority.runs.set(context.runId, run)
  if (authority.handler) nativeRunAuthorities.set(context.runId, authority)
  return definitions.map((tool) => {
    if (
      !tool ||
      !/^[A-Za-z][A-Za-z0-9_.-]{0,127}$/.test(tool.name) ||
      names.has(tool.name) ||
      typeof tool.description !== 'string' ||
      !tool.inputSchema ||
      typeof tool.inputSchema !== 'object' ||
      !['read', 'write'].includes(tool.effect)
    )
      throw new Error('INVALID_ARGUMENT: invalid workspace tool registration')
    names.add(tool.name)
    return {
      ...tool,
      execute: async (input: unknown, executionContext: AgentWorkspaceRunContext = context) => {
        const current =
          authorities.get(authority.wc.id) === authority && !authority.wc.isDestroyed()
            ? authority
            : liveNativePeer(authority)
        if (
          !current ||
          current.binding.documentId !== executionContext.scope.documentId ||
          current.binding.workspaceId !== executionContext.workspaceId
        )
          throw new Error('CAPABILITY_DENIED: original native authority is unavailable')
        if (!current.accepting)
          throw new Error('DOCUMENT_CLOSED: live authority admission is closed')
        if (
          executionContext.runId !== context.runId ||
          executionContext.scope.conversationId !== context.scope.conversationId ||
          executionContext.scope.accountScope !== context.scope.accountScope
        )
          throw new Error('CAPABILITY_DENIED: tool belongs to another run')
        if (run.closed || executionContext.signal.aborted)
          throw new Error('WRITE_EPOCH_REVOKED: run closed')
        if (run.unknown && tool.effect === 'write')
          throw new Error('COMMIT_OUTCOME_UNKNOWN: reconcile the previous operation')
        if (tool.effect === 'write' && nativeCheckpoints && !checkpointCapable)
          throw new AgentWorkspaceAuthorityError(
            'CHECKPOINT_INCOMPLETE',
            'This authority has no complete native checkpoint adapter',
          )
        if (
          tool.effect === 'write' &&
          (!executionContext.toolCallId || executionContext.toolCallId.length > 512)
        )
          throw new Error(
            'CAPABILITY_DENIED: stable runtime tool call identity is required for writes',
          )
        const operationId = `${context.runId}:${executionContext.toolCallId ?? randomUUID()}`
        const canonical = canonicalWorkspaceInput({ tool: tool.name, input })
        const guard = { ...run.guard, operationId }
        let operation: AgentWorkspaceOperationRecord | undefined
        if (tool.effect === 'write') {
          if (!operationJournal)
            throw new Error('HOST_UNAVAILABLE: durable operation journal is not configured')
          const memory = run.operations.get(operationId)
          const prior = memory ?? operationJournal.get(operationId)
          if (prior) {
            if (
              prior.canonical !== canonical ||
              prior.binding.documentId !== authority.binding.documentId ||
              prior.binding.workspaceId !== authority.binding.workspaceId ||
              (prior.scope && !sameCheckpointScope(prior.scope, checkpointScope(context)))
            )
              throw new Error('IDEMPOTENCY_MISMATCH: operation payload or target changed')
            if (prior.state === 'committed' && prior.result && memory)
              return modelWorkspaceResult(prior.result)
            if (prior.state === 'rejected')
              throw new AgentWorkspaceAuthorityError(
                'DATA_INVALID',
                prior.error ?? 'Operation was rejected before application',
              )

            run.unknown = true
            throw new Error(
              'COMMIT_OUTCOME_UNKNOWN: existing operation requires native receipt reconciliation',
            )
          }
          if (run.operations.size >= 10_000)
            throw new Error('PAYLOAD_LIMIT: run operation budget exhausted')
          operation = {
            operationId,
            canonical,
            binding: { ...authority.binding },
            guard,
            state: 'intent',
            scope: checkpointScope(context),
          }
          operationJournal.put(operation)
          run.operations.set(operationId, operation)
        }
        run.operationSequence++
        run.pendingOperations++
        try {
          let result = await callAgentWorkspace(
            current.wc,
            tool.effect === 'write' ? 'apply' : 'read',
            { tool: tool.name, input },
            guard,
          )
          if (operation) {
            result = await persistNativeOperation(operation, result)
            operation = { ...operation, state: 'committed', result }
            try {
              operationJournal!.put(operation)
            } catch {
              run.unknown = true
              throw new Error(
                'COMMIT_OUTCOME_UNKNOWN: native operation completed but control receipt persistence failed',
              )
            }
            run.operations.set(operationId, operation)
          }
          if (tool.effect === 'write' || tool.capturesLiveState === true)
            run.guard.expectedRevision = result.revision
          return modelWorkspaceResult(result)
        } catch (error) {
          const noEffect =
            error &&
            typeof error === 'object' &&
            (error as { sideEffect?: unknown }).sideEffect === 'none'
          if (operation) {
            const failed = {
              ...operation,
              state: noEffect ? ('rejected' as const) : ('unknown' as const),
              ...(noEffect
                ? { error: error instanceof Error ? error.message : 'Operation rejected' }
                : {}),
            }
            try {
              operationJournal!.put(failed)
            } catch {

            }
            run.operations.set(operationId, failed)
          }
          if (
            (operation && !noEffect) ||
            (error instanceof Error && error.message.startsWith('COMMIT_OUTCOME_UNKNOWN'))
          ) {
            run.unknown = true
            runFaults.set(context.runId, 'A native document operation has an unknown result')
          }
          throw error
        } finally {
          run.pendingOperations--
        }
      },
    }
  })
}

export interface AgentWorkspaceCheckpointInspection {
  status: 'already-applied' | 'base-matches' | 'conflict' | 'unsupported' | 'unknown'
  checkpointId?: string
  receipt?: AgentWorkspaceResult['checkpointReceipt']
  currentRevision: string
  currentFingerprint?: string
  reason?: string
}

function recoveryAuthority(wc: WebContents, context: AgentWorkspaceRunContext) {
  const authority = boundRun(wc, context)
  if (!authority.accepting || authority.wc.isDestroyed() || context.signal.aborted)
    throw new Error('DOCUMENT_CLOSED: native checkpoint inspection requires a live authority')
  if (!nativeCheckpoints || !operationJournal)
    throw new Error('HOST_UNAVAILABLE: native checkpoint persistence is not configured')
  return authority
}
function assertRecoveryAuthority(authority: BoundAuthority, context: AgentWorkspaceRunContext) {
  if (
    !authority.accepting ||
    authority.wc.isDestroyed() ||
    context.signal.aborted ||
    authorities.get(authority.wc.id) !== authority
  )
    throw new AgentWorkspaceAuthorityError(
      'HOST_EPOCH_STALE',
      'Native authority changed during checkpoint recovery',
    )
}

export async function listAgentWorkspaceCheckpoints(
  wc: WebContents,
  context: AgentWorkspaceRunContext,
): Promise<AgentCheckpointSummary[]> {
  const authority = recoveryAuthority(wc, context)
  const results = await nativeCheckpoints!.list(checkpointScope(context))
  assertRecoveryAuthority(authority, context)
  return results
}

export async function reconcileAgentWorkspaceCheckpoint(
  wc: WebContents,
  context: AgentWorkspaceRunContext,
  input: { operationId?: string; checkpointId?: string },
): Promise<AgentWorkspaceCheckpointInspection> {
  const authority = recoveryAuthority(wc, context),
    scope = checkpointScope(context)
  if ((!input.operationId && !input.checkpointId) || (input.operationId && input.checkpointId))
    throw new Error('INVALID_ARGUMENT: inspect exactly one operation or checkpoint identity')
  let checkpoint: AgentCheckpointLoaded | undefined
  if (input.checkpointId) {
    try {
      checkpoint = await nativeCheckpoints!.get(scope, input.checkpointId)
    } catch (error) {
      if (error instanceof Error && error.message.startsWith('CAPABILITY_DENIED')) throw error
      return {
        status:
          error instanceof Error && error.message.startsWith('CHECKPOINT_VERSION_UNSUPPORTED')
            ? 'unsupported'
            : 'unknown',
        currentRevision: '',
        reason:
          error instanceof Error
            ? (error.message.split(':')[0] ?? 'CHECKPOINT_UNKNOWN')
            : 'CHECKPOINT_UNKNOWN',
      }
    }
  } else {
    const operation = operationJournal!.get(input.operationId!)
    if (!operation?.scope)
      return { status: 'unknown', currentRevision: '', reason: 'CHECKPOINT_SCOPE_UNPROVEN' }
    if (
      !sameCheckpointScope(operation.scope, scope) ||
      operation.binding.kind !== authority.binding.kind
    )
      throw new Error('CAPABILITY_DENIED: operation belongs to another document or conversation')
    try {
      checkpoint = await nativeCheckpoints!.findOperation(scope, input.operationId!)
    } catch (error) {
      if (error instanceof Error && error.message.startsWith('CAPABILITY_DENIED')) throw error
      return {
        status: 'unknown',
        currentRevision: '',
        reason:
          error instanceof Error
            ? (error.message.split(':')[0] ?? 'CHECKPOINT_UNKNOWN')
            : 'CHECKPOINT_UNKNOWN',
      }
    }
    if (!checkpoint) {

      assertRecoveryAuthority(authority, context)
      const receipt = await callAgentWorkspace(authority.wc, 'receipt', {
        operationId: input.operationId!,
      })
      assertRecoveryAuthority(authority, context)
      const memory = receipt.value as { status?: string; result?: AgentWorkspaceResult } | undefined
      if (memory?.status === 'committed' && memory.result?.nativeCheckpoint) {
        const result = await persistNativeOperation(operation, memory.result)
        const repaired = { ...operation, state: 'committed' as const, result }
        operationJournal!.put(repaired)
        authority.runs.get(operation.guard.runId)?.operations.set(operation.operationId, repaired)
        checkpoint = await nativeCheckpoints!.findOperation(scope, input.operationId!)
      }
    }
  }
  if (!checkpoint)
    return { status: 'unknown', currentRevision: '', reason: 'CHECKPOINT_NATIVE_STATE_UNPROVEN' }
  if (checkpoint.binding.kind !== authority.binding.kind)
    throw new Error('CAPABILITY_DENIED: checkpoint belongs to another native document kind')
  assertRecoveryAuthority(authority, context)
  const current = await callAgentWorkspace(authority.wc, 'checkpoint', {})
  assertRecoveryAuthority(authority, context)
  if (!current.nativeState)
    return {
      status: 'unsupported',
      currentRevision: current.revision,
      reason: 'CHECKPOINT_INCOMPLETE',
    }
  const inspection = await nativeCheckpoints!.inspect(scope, checkpoint.receipt.checkpointId, {
    adapterVersion: current.nativeState.adapterVersion,
    fingerprint: current.nativeState.fingerprint,
    revision: current.revision,
  })
  assertRecoveryAuthority(authority, context)
  if (inspection.status === 'already-applied') {
    const operationId = checkpoint.receipt.operationId
    const original = operationJournal!.get(operationId)
    if (original?.scope && sameCheckpointScope(original.scope, scope)) {
      const committed = {
        ...original,
        state: 'committed' as const,
        result: { ...checkpoint.result, checkpointReceipt: checkpoint.receipt },
      }
      operationJournal!.put(committed)
      for (const peer of authorities.values()) {
        if (peer !== authority && !sameAuthority(peer, authority)) continue
        const run = peer.runs.get(original.guard.runId)
        if (!run) continue
        run.operations.set(operationId, committed)
        run.guard.expectedRevision = current.revision
        run.operationSequence++
        run.unknown = [...run.operations.values()].some(
          (op) => op.state === 'unknown' || op.state === 'intent',
        )
        if (
          !run.unknown &&
          !run.fencePending &&
          [
            'A native document operation has an unknown result',
            'A native checkpoint restoration has an unknown result',
          ].includes(runFaults.get(original.guard.runId) ?? '')
        )
          runFaults.delete(original.guard.runId)
      }
    }
  }
  return { ...inspection, checkpointId: checkpoint.receipt.checkpointId }
}

export async function restoreAgentWorkspaceCheckpoint(
  wc: WebContents,
  context: AgentWorkspaceRunContext,
  input: { checkpointId: string; expectedFingerprintHash: string },
): Promise<AgentWorkspaceResult> {
  const authority = recoveryAuthority(wc, context),
    scope = checkpointScope(context)
  const checkpoint = await nativeCheckpoints!.get(scope, input.checkpointId)
  if (checkpoint.binding.kind !== authority.binding.kind)
    throw new Error('CAPABILITY_DENIED: checkpoint belongs to another native document kind')
  assertRecoveryAuthority(authority, context)
  const current = await callAgentWorkspace(authority.wc, 'checkpoint', {})
  assertRecoveryAuthority(authority, context)
  if (!current.nativeState)
    throw new Error('CHECKPOINT_INCOMPLETE: complete current native state is unavailable')
  const inspection = await nativeCheckpoints!.inspect(scope, input.checkpointId, {
    adapterVersion: current.nativeState.adapterVersion,
    fingerprint: current.nativeState.fingerprint,
    revision: current.revision,
  })
  assertRecoveryAuthority(authority, context)
  if (
    !/^[a-f0-9]{64}$/.test(input.expectedFingerprintHash) ||
    inspection.currentFingerprint !== input.expectedFingerprintHash
  )
    throw new AgentWorkspaceAuthorityError(
      'REVISION_CONFLICT',
      'Native recovery baseline changed after inspection',
    )
  if (inspection.status === 'already-applied')
    return {
      revision: current.revision,
      value: { restored: false, alreadyApplied: true },
      checkpointReceipt: checkpoint.receipt,
    }
  if (inspection.status !== 'base-matches')
    throw new AgentWorkspaceAuthorityError(
      'REVISION_CONFLICT',
      'Native content no longer matches the checkpoint base',
    )
  assertRecoveryAuthority(authority, context)
  const runId = `checkpoint-restore:${randomUUID()}`
  const guard: AgentWorkspaceGuard = {
    runId,
    leaseId: randomUUID(),
    operationId: `${runId}:restore`,
    writeEpoch: 1,
    expectedRevision: current.revision,
  }
  const operation: AgentWorkspaceOperationRecord = {
    operationId: guard.operationId,
    canonical: canonicalWorkspaceInput({
      restoreCheckpoint: input.checkpointId,
      expectedFingerprintHash: input.expectedFingerprintHash,
    }),
    binding: { ...authority.binding },
    guard,
    scope,
    state: 'intent',
  }
  const run = {
    scope,
    guard,
    closed: false,
    unknown: false,
    fencePending: false,
    operationSequence: 0,
    pendingOperations: 0,
    operations: new Map([[operation.operationId, operation]]),
  }
  authority.runs.set(runId, run)
  if (authority.handler) nativeRunAuthorities.set(runId, authority)
  let committed = false
  try {
    operationJournal!.put(operation)
    const nativeResult = await callAgentWorkspace(
      authority.wc,
      'restore-checkpoint',
      {
        recovery: {
          checkpointId: input.checkpointId,
          adapterVersion: checkpoint.capture.adapterVersion,
          nativeStateHash: checkpoint.receipt.nativeStateHash,
          expectedFingerprintHash: input.expectedFingerprintHash,
          expectedFingerprint: current.nativeState.fingerprint,
          state: checkpoint.capture.state,
        },
      },
      guard,
    )
    const result = await persistNativeOperation(operation, nativeResult)
    const record = { ...operation, state: 'committed' as const, result }
    operationJournal!.put(record)
    run.operations.set(operation.operationId, record)
    committed = true
    return result
  } catch (error) {
    const noEffect =
      !!error &&
      typeof error === 'object' &&
      (error as { sideEffect?: unknown }).sideEffect === 'none'
    const failed = {
      ...operation,
      state: noEffect ? ('rejected' as const) : ('unknown' as const),
      ...(noEffect ? { error: error instanceof Error ? error.message : 'Recovery rejected' } : {}),
    }
    run.operations.set(operation.operationId, failed)
    if (!noEffect) {
      run.unknown = true
      runFaults.set(runId, 'A native checkpoint restoration has an unknown result')
    }
    try {
      operationJournal!.put(failed)
    } catch {

    }
    throw error
  } finally {

    run.closed = true
    run.fencePending = true
    try {
      const result = await callAgentWorkspace(authority.wc, 'fence', {}, guard)
      if (
        !result.value ||
        typeof result.value !== 'object' ||
        (result.value as { fenced?: unknown }).fenced !== true
      )
        // eslint-disable-next-line no-unsafe-finally -- A failed cleanup or fence must be reported to the caller.
        throw new Error('FENCE_PENDING: recovery authority did not revoke its lease')
      run.fencePending = false
    } catch {
      run.unknown = true
      runFaults.set(runId, 'A native checkpoint restoration fence is unresolved')
      if (committed)
        // eslint-disable-next-line no-unsafe-finally -- A failed cleanup or fence must be reported to the caller.
        throw new Error(
          'COMMIT_OUTCOME_UNKNOWN: native checkpoint restored but lease revocation is unresolved',
        )
    }
  }
}

export async function fenceAgentWorkspaceRun(
  wc: WebContents,
  context: AgentWorkspaceRunIdentity,
): Promise<AgentWorkspaceResult> {
  const authority = boundRun(wc, context)
  let run = authority.runs.get(context.runId)
  const noLeaseIssued = !run
  if (!run) {

    run = {
      scope: checkpointScope(context),
      guard: {
        runId: context.runId,
        leaseId: randomUUID(),
        writeEpoch: 1,
        expectedRevision: '',
        operationId: '',
      },
      closed: true,
      unknown: false,
      fencePending: false,
      operationSequence: 0,
      pendingOperations: 0,
      operations: new Map(),
    }
    authority.runs.set(context.runId, run)
  }
  run.closed = true
  run.fencePending = true
  const result = await callAgentWorkspace(authority.wc, 'fence', {}, run.guard)
  if (!(
    result.value &&
    typeof result.value === 'object' &&
    (result.value as { fenced?: unknown }).fenced === true
  ))
    throw new Error('FENCE_PENDING: authority did not acknowledge write revocation')
  run.fencePending = false
  return noLeaseIssued
    ? { ...result, value: { ...(result.value as object), noLeaseIssued: true } }
    : result
}

export function verifyAgentWorkspaceRun(runId: string): {
  status: 'completed' | 'partial'
  detail?: string
  operationIds: string[]
} {
  const unknownAuthority = [...authorities.values()].some((authority) => {
    const run = authority.runs.get(runId)
    return run?.unknown || run?.fencePending
  })
  const operations = [
    ...new Set(
      [...authorities.values()].flatMap((authority) => [
        ...(authority.runs.get(runId)?.operations.values() ?? []),
      ]),
    ),
  ]
  const unresolved = operations.filter(
    (operation) => operation.state === 'intent' || operation.state === 'unknown',
  )
  return unresolved.length || unknownAuthority || runFaults.has(runId)
    ? {
        status: 'partial',
        detail: '文档提交仍有未决意图或未知收据，不能声明任务完成。',
        operationIds: unresolved.map((operation) => operation.operationId),
      }
    : { status: 'completed', operationIds: operations.map((operation) => operation.operationId) }
}

export async function fenceAgentWorkspaceAuthority(
  wc: WebContents,
): Promise<{ state: 'revoked' | 'unknown'; runIds: string[] }> {
  const authority = authorities.get(wc.id)
  if (authority) authority.accepting = false
  for (const [id, waiter] of readyWaiters)
    if (waiter.senderId === wc.id && waiter.method !== 'fence') {
      clearTimeout(waiter.timer)
      readyWaiters.delete(id)
      waiter.reject(
        new AgentWorkspaceAuthorityError(
          'HOST_EPOCH_STALE',
          'Document lifecycle changed before the editor became ready',
        ),
      )
    }
  const external = await Promise.allSettled(
    [...(lifecycleFences.get(wc.id)?.values() ?? [])].map((fence) => fence()),
  )
  const externalAcknowledged = external.every(
    (outcome) => outcome.status === 'fulfilled' && outcome.value.state === 'revoked',
  )
  if (!authority) return { state: externalAcknowledged ? 'revoked' : 'unknown', runIds: [] }
  const runs = [...authority.runs.entries()].filter(([, run]) => !run.closed || run.fencePending)
  for (const [, run] of runs) {
    run.closed = true
    run.fencePending = true
  }
  for (const [runId] of runs) runFaults.set(runId, 'The document lifecycle interrupted this run')
  let acknowledged = externalAcknowledged
  for (const [, run] of runs) {
    try {
      const response = await callAgentWorkspace(wc, 'fence', {}, run.guard)
      if (
        !response.value ||
        typeof response.value !== 'object' ||
        (response.value as { fenced?: unknown }).fenced !== true
      ) {
        acknowledged = false
        run.unknown = true
      } else run.fencePending = false
    } catch {
      acknowledged = false
      run.unknown = true
    }
  }
  return { state: acknowledged ? 'revoked' : 'unknown', runIds: runs.map(([runId]) => runId) }
}

export async function requireAgentWorkspaceFence(wc: WebContents): Promise<void> {
  const result = await fenceAgentWorkspaceAuthority(wc)
  if (result.state !== 'revoked')
    throw new Error('FENCE_PENDING: live editor did not confirm all document write barriers')
}
