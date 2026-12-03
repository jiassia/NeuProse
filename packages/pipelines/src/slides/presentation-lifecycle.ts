import { createHash, randomUUID } from 'node:crypto'
import { types as nodeTypes } from 'node:util'

export type PresentationJson =
  null | boolean | number | string | PresentationJson[] | { [key: string]: PresentationJson }
export interface PresentationContext {
  readonly taskId: string
  readonly rootTaskId: string
  readonly runId: string
  readonly actor: 'root-coordinator' | 'subagent'
  readonly authorizationBindingId: string
  readonly operationKey: string
}
export interface PresentationControlStore {
  get<T>(collection: string, id: string): T | undefined
  put<T>(collection: string, id: string, value: T): void
  list<T>(collection: string): readonly T[]

  transaction<T>(action: () => T): T
}

export class MemoryPresentationControlStore implements PresentationControlStore {
  private records = new Map<string, unknown>()
  get<T>(collection: string, id: string): T | undefined {
    return structuredClone(this.records.get(`${collection}:${id}`)) as T | undefined
  }
  put<T>(collection: string, id: string, value: T): void {
    this.records.set(`${collection}:${id}`, structuredClone(value))
  }
  list<T>(collection: string): readonly T[] {
    return [...this.records]
      .filter(([key]) => key.startsWith(`${collection}:`))
      .map(([, value]) => structuredClone(value) as T)
  }
  transaction<T>(action: () => T): T {
    const before = structuredClone(this.records)
    try {
      return action()
    } catch (error) {
      this.records = before
      throw error
    }
  }
}
export class PresentationLifecycleError extends Error {
  constructor(
    readonly code: string,
    message: string,
  ) {
    super(`${code}: ${message}`)
    this.name = 'PresentationLifecycleError'
  }
}
function fail(code: string, message: string): never {
  throw new PresentationLifecycleError(code, message)
}
function copy<T>(value: T): T {
  return structuredClone(value)
}
function hash(value: unknown): string {
  return createHash('sha256').update(canonical(value)).digest('hex')
}
function canonical(value: unknown): string {
  const seen = new Set<object>()
  let remainingBytes = 8_000_000
  let remainingNodes = 200_000
  const token = (text: string): string => {
    remainingBytes -= Buffer.byteLength(text)
    if (remainingBytes < 0) fail('JSON_LIMIT', 'JSON exceeds 8 MB')
    return text
  }
  const string = (text: string): string => {

    if (text.length > remainingBytes) fail('JSON_LIMIT', 'JSON exceeds 8 MB')
    return token(JSON.stringify(text))
  }
  const walk = (item: unknown, depth: number): string => {
    if (depth > 40 || --remainingNodes < 0)
      fail('JSON_LIMIT', 'JSON exceeds its depth or node budget')
    if (item === null || typeof item === 'boolean') return token(JSON.stringify(item))
    if (typeof item === 'string') return string(item)
    if (typeof item === 'number') {
      if (!Number.isFinite(item)) fail('INVALID_JSON', 'Numbers must be finite')
      return token(JSON.stringify(item))
    }
    if (typeof item !== 'object' || !item)
      fail('INVALID_JSON', 'Only pure JSON values are accepted')

    if (nodeTypes.isProxy(item)) fail('INVALID_JSON', 'Proxies are not pure JSON')
    if (seen.has(item)) fail('INVALID_JSON', 'Circular JSON is not accepted')
    const array = Array.isArray(item)
    if (
      !array &&
      Object.getPrototypeOf(item) !== Object.prototype &&
      Object.getPrototypeOf(item) !== null
    )
      fail('INVALID_JSON', 'Only plain JSON objects are accepted')
    const keys = Reflect.ownKeys(item)
    if (keys.length > remainingNodes + 1) fail('JSON_LIMIT', 'JSON exceeds its node budget')
    if (keys.some((key) => typeof key !== 'string'))
      fail('INVALID_JSON', 'Symbol properties are not pure JSON')
    const descriptors = Object.getOwnPropertyDescriptors(item)
    for (const key of keys) {
      const descriptor = descriptors[key as string]!
      if (!('value' in descriptor)) fail('INVALID_JSON', 'JSON accessors are not accepted')
      if (!descriptor.enumerable && !(array && key === 'length'))
        fail('INVALID_JSON', 'Hidden properties are not pure JSON')
    }
    seen.add(item)
    let result: string
    if (array) {
      const length = descriptors.length!.value as number
      if (length > remainingNodes) fail('JSON_LIMIT', 'JSON array exceeds its node budget')
      if (
        keys.length !== length + 1 ||
        keys.some((key) => key !== 'length' && !/^(0|[1-9][0-9]*)$/.test(key as string))
      )
        fail('INVALID_JSON', 'Sparse arrays and array properties are not pure JSON')
      const parts: string[] = []
      token('[')
      for (let index = 0; index < length; index++) {
        const descriptor = descriptors[String(index)]
        if (!descriptor) fail('INVALID_JSON', 'Sparse arrays are not pure JSON')
        if (index) token(',')
        parts.push(walk(descriptor.value, depth + 1))
      }
      token(']')
      result = `[${parts.join(',')}]`
    } else {
      const parts: string[] = []
      token('{')
      for (const key of (keys as string[]).sort()) {
        if (parts.length) token(',')
        const encodedKey = string(key)
        token(':')
        parts.push(`${encodedKey}:${walk(descriptors[key]!.value, depth + 1)}`)
      }
      token('}')
      result = `{${parts.join(',')}}`
    }
    seen.delete(item)
    return result
  }
  return walk(value, 0)
}
function exactIds(actual: readonly string[], expected: readonly string[]): boolean {
  return actual.length === expected.length && actual.every((id, index) => id === expected[index])
}
function ids(values: readonly string[], allowed: readonly string[], label: string): string[] {
  if (
    !Array.isArray(values) ||
    !values.length ||
    new Set(values).size !== values.length ||
    values.some((id) => typeof id !== 'string' || !allowed.includes(id))
  )
    fail('INVALID_SCOPE', `${label} must be a nonempty set of known slide IDs`)
  return [...values]
}
function sha(value: string, label: string): void {
  if (!/^[a-f0-9]{64}$/.test(value)) fail('INVALID_HOST_RESULT', `${label} must be SHA-256`)
}

export interface PresentationPolicy {
  readonly requiredCheckIds: readonly string[]
}
export interface VerifiedPresentationPlan {
  readonly plan: PresentationJson
  readonly ledger: PresentationJson
  readonly ledgerId: string
  readonly ledgerRevision: number
  readonly orderedSlideIds: readonly string[]
  readonly policy: PresentationPolicy
  readonly capabilityHash: string
}
export interface RegisteredPresentationPlan extends VerifiedPresentationPlan {
  readonly planId: string
  readonly rootTaskId: string
  readonly planHash: string
  readonly ledgerHash: string
  readonly policyHash: string
}
export interface PresentationPlanRef {
  readonly planId: string
  readonly planHash: string
  readonly ledgerId: string
  readonly ledgerRevision: number
  readonly ledgerHash: string
  readonly policyHash: string
  readonly capabilityHash: string
}
export interface NativePresentationFingerprint {
  readonly nativeArtifactHash: string
  readonly assetManifestHash: string
  readonly fontManifestHash: string
  readonly compilerVersion: string
  readonly rendererVersion: string
  readonly capabilityHash: string
}
export interface PresentationSubject extends NativePresentationFingerprint {
  readonly draftId: string
  readonly draftRevision: number
  readonly sceneHash: string
  readonly ledgerHash: string
  readonly planHash: string
  readonly policyHash: string
}
export type PresentationDraftState =
  'created' | 'compiling' | 'preview' | 'verifying' | 'ready' | 'partial' | 'cancelled'
export interface PresentationDraft {
  readonly draftId: string
  readonly rootTaskId: string
  readonly planId: string
  readonly plan: PresentationPlanRef
  readonly revision: number
  readonly state: PresentationDraftState
  readonly mode: 'new' | 'modify'
  readonly targetWorkspaceId: string
  readonly baseRevision?: string
  readonly nativeRef: string
  readonly orderedSlideIds: readonly string[]
  readonly compiledSlideIds: readonly string[]
  readonly visibleSlideIds: readonly string[]
  readonly subject?: PresentationSubject

  readonly pageDependencyHashes?: Readonly<Record<string, string>>
  readonly readyReceiptId?: string
  readonly publishedRevision?: number
}
export type PresentationCheckScope =
  { readonly kind: 'pages'; readonly slideIds: readonly string[] } | { readonly kind: 'deck' }
export interface PresentationCheck {
  readonly id: string
  readonly status: 'passed' | 'failed' | 'not-run' | 'unavailable' | 'not-applicable'
  readonly coveredSlideIds: readonly string[]
  readonly detail?: string
}
export interface PresentationAttestation {
  readonly attestationId: string
  readonly receiptResourceId: string
  readonly issuedBy: 'host-verifier'
  readonly scope: PresentationCheckScope
  readonly subject: PresentationSubject
  readonly coveredSlideIds: readonly string[]
  readonly checks: readonly PresentationCheck[]
  readonly unresolvedRequirementIds: readonly string[]
  readonly requiredCheckIds: readonly string[]
  readonly status: 'passed' | 'failed' | 'incomplete'
  readonly createdAt: string
}
export interface CompiledPresentation {

  readonly nativeRef: string
  readonly fingerprint: NativePresentationFingerprint
  readonly orderedSlideIds: readonly string[]
  readonly compiledSlideIds: readonly string[]
  readonly pageDependencyHashes?: Readonly<Record<string, string>>
  readonly objectMap: readonly {
    readonly slideId: string
    readonly semanticId: string
    readonly nativeId: string
  }[]
  readonly warnings: readonly {
    readonly code: string
    readonly message: string
    readonly slideId?: string
    readonly elementId?: string
  }[]
}
export interface PresentationCompileResult {
  readonly draft: PresentationDraft
  readonly subject: PresentationSubject
  readonly objectMap: CompiledPresentation['objectMap']
  readonly warnings: CompiledPresentation['warnings']
  readonly stageOnly: true
}

export interface PresentationCompileDeferred {
  readonly state: 'needs-sequential-compile'
  readonly draftId: string
  readonly expectedDraftRevision: string
  readonly sceneResourceId: string
  readonly deferredSlideIds: readonly string[]
  readonly nextSlideId: string
  readonly next: string
}
const PROGRESSIVE_NATIVE_BATCH_SIZE = 8
export interface PresentationSaveReceipt {
  readonly saveId: string
  readonly workspaceId: string
  readonly draftId: string
  readonly savedRevision: string
  readonly savedDraftRevision: number
  readonly destinationResourceId: string
  readonly fileHash: string
  readonly savedAt: string
  readonly stillDirty: boolean
  readonly reopenedSuccessfully: true
  readonly operationKey: string
}

export interface PresentationPublishAdmissionBase {
  readonly context: PresentationContext
  readonly operationId: string
  readonly digest: string
  readonly draft: PresentationDraft
  readonly subject: PresentationSubject
  readonly slideIds: readonly string[]
  readonly validationReceiptId: string
}
export interface PresentationPublishAdmissionRejected extends PresentationPublishAdmissionBase {
  readonly phase: 'new-publish-page-check'
  readonly effect: 'none'
  readonly code: 'INVALID_ATTESTATION'
}
export interface PresentationPublishAdmissionAccepted extends PresentationPublishAdmissionBase {
  readonly phase: 'new-publish-committed'
  readonly effect: 'committed'
  readonly fresh: true
  readonly commitId: string
  readonly targetRevision: string
}

export interface PresentationLifecycleHost {
  readonly store: PresentationControlStore

  readonly maxRepairRounds?: number
  currentPageDependencyHashes?(
    context: PresentationContext,
    draft: PresentationDraft,
  ): Readonly<Record<string, string>>
  authorize(context: PresentationContext, action: string, draft?: PresentationDraft): void
  verifyPlan(
    context: PresentationContext,
    proposal: PresentationJson,
  ): Promise<VerifiedPresentationPlan>
  createNativeDraft(
    context: PresentationContext,
    input: {
      draftId: string
      plan: RegisteredPresentationPlan
      mode: 'new' | 'modify'
      targetWorkspaceId?: string
      baseRevision?: string
    },
  ): Promise<{ nativeRef: string; targetWorkspaceId: string }>
  compile(
    context: PresentationContext,
    input: {
      draft: PresentationDraft
      plan: RegisteredPresentationPlan
      scene: PresentationJson
      targetSlideIds: readonly string[]
    },
  ): Promise<CompiledPresentation>

  prepareCompile?(
    context: PresentationContext,
    input: Parameters<PresentationLifecycleHost['compile']>[1],
  ): Promise<{
    pageDependencyHashes: Readonly<Record<string, string>>
    execute(): Promise<CompiledPresentation>
  }>
  fingerprint(nativeRef: string): Promise<NativePresentationFingerprint>
  verify(
    context: PresentationContext,
    input: {
      draft: PresentationDraft
      plan: RegisteredPresentationPlan
      subject: PresentationSubject
      scope: PresentationCheckScope
    },
  ): Promise<{
    checks: readonly PresentationCheck[]
    coveredSlideIds: readonly string[]
    orderedSlideIds: readonly string[]
    unresolvedRequirementIds: readonly string[]
    repairPageObservations?: readonly PresentationRepairPageObservation[]
  }>

  preparePublish(
    context: PresentationContext,
    input: { draft: PresentationDraft; subject: PresentationSubject; slideIds: readonly string[] },
  ): Promise<{
    fingerprint(): NativePresentationFingerprint
    commit(): { commitId: string; targetRevision: string }
  }>

  prepareSave(
    context: PresentationContext,
    input: {
      draft: PresentationDraft
      subject: PresentationSubject
      destinationResourceId: string
    },
  ): Promise<{
    commit(): {
      fileHash: string
      reopenedSuccessfully: true
      savedRevision: string
      stillDirty: boolean
    }
  }>

  fence(context: PresentationContext, drafts: readonly PresentationDraft[]): Promise<void>

  publishAdmissionRejected?(event: PresentationPublishAdmissionRejected): void
  publishAdmissionAccepted?(event: PresentationPublishAdmissionAccepted): void
}
interface JsonResource {
  resourceId: string
  taskId: string
  rootTaskId: string
  kind: string
  sha256: string
  content: PresentationJson
}
export interface PresentationJsonResourceView {
  readonly resourceId: string
  readonly kind: string
  readonly sha256: string
  readonly content: PresentationJson
}
interface Operation {
  id: string
  digest: string
  state: 'pending' | 'committed' | 'failed' | 'unknown'
  result?: unknown
  error?: string
}

export interface PresentationDraftTargetBinding {
  readonly workspaceId: string

  readonly authorityId: string

  assertReusable(draft: PresentationDraft): void
}
type PresentationDraftTargetResolver = (
  context: PresentationContext,
  input: {
    plan: RegisteredPresentationPlan
    mode: 'new' | 'modify'
    targetWorkspaceId?: string
    baseRevision?: string
  },
) => PresentationDraftTargetBinding | undefined
interface DraftTargetReservation {
  version: 1
  rootTaskId: string
  authorizationBindingId: string
  workspaceId: string
  authorityId: string
  planId: string
  mode: 'new' | 'modify'
  baseRevision?: string
  operationId: string
  operationDigest: string
}
export interface PresentationOperationEvidence {
  readonly operationId: string
  readonly digest: string
  readonly state: Operation['state'] | 'absent'
  readonly result?: unknown
}
export interface PresentationSavedCompletionEvidence {
  readonly draft: PresentationDraft
  readonly plan: RegisteredPresentationPlan
  readonly attestation: PresentationAttestation
  readonly finalization: { receiptId: string; operationId: string; attestationId: string }
  readonly save: PresentationSaveReceipt
}
interface Finalization {
  receiptId: string
  subject: PresentationSubject
  attestationId: string
  operationId: string
  consumedBy?: string
}

interface PresentationRepairScope {
  rootTaskId: string
  maxRepairRounds: number
  originalSlideIds: readonly string[]
  slideIndices: Readonly<Record<string, number>>
}
interface PresentationRepairFailure {
  dependencyHash: string
  draftId: string
  revision: number
  nativeRef: string
  checkIds: readonly string[]
}
interface PresentationRepairPage {
  rootTaskId: string
  pageIndex: number
  completedRounds: number
  failure?: PresentationRepairFailure
  failures: readonly PresentationRepairFailure[]

  unresolvedCheckIds?: readonly string[]
  observations?: {
    draftId: string
    revision: number
    nativeRef: string
    dependencyHash: string
    checks: Readonly<Record<string, 'passed' | 'failed'>>
  }
  rounds: readonly {
    beforeHash: string
    afterHash: string
    operationId: string
    draftId: string
    revision: number
    nativeRef: string
    status: 'passed' | 'failed'
  }[]
  pending?: {
    beforeHash: string
    candidateHash: string
    operationId: string
    draftId: string
    revision: number
    nativeRef?: string
    checkIds?: readonly string[]
  }
}

export interface PresentationRepairPageObservation {
  readonly slideId: string
  readonly checks: readonly {
    readonly id: string
    readonly status: PresentationCheck['status']
  }[]
}

export class PresentationLifecycle {
  private draftTargetResolver?: PresentationDraftTargetResolver

  constructor(private readonly host: PresentationLifecycleHost) {
    if (
      host.maxRepairRounds !== undefined &&
      (!Number.isSafeInteger(host.maxRepairRounds) || host.maxRepairRounds < 0)
    )
      fail('INVALID_POLICY', 'Host maxRepairRounds must be a nonnegative safe integer')
    for (const name of ['publishAdmissionRejected', 'publishAdmissionAccepted'] as const) {
      const callback = host[name]
      if (
        callback !== undefined &&
        (typeof callback !== 'function' ||
          ['AsyncFunction', 'AsyncGeneratorFunction', 'GeneratorFunction'].includes(
            callback.constructor.name,
          ))
      )
        fail('INVALID_HOST_RESULT', `${name} must be a synchronous void callback`)
    }
  }

  setDraftTargetResolver(resolver: PresentationDraftTargetResolver): void {
    if (this.draftTargetResolver || typeof resolver !== 'function')
      fail('INVALID_HOST_RESULT', 'Draft target resolver must be installed once by the host')
    this.draftTargetResolver = resolver
  }

  private repairScope(
    context: PresentationContext,
    plan: RegisteredPresentationPlan,
  ): PresentationRepairScope {
    const previous = this.host.store.get<PresentationRepairScope>(
      'presentation-repair-scopes',
      context.rootTaskId,
    )
    if (previous) {
      const slideIndices = { ...previous.slideIndices }
      for (const [index, slideId] of plan.orderedSlideIds.entries())
        if (!Object.hasOwn(slideIndices, slideId)) slideIndices[slideId] = index
      if (
        new Set(plan.orderedSlideIds.map((slideId) => slideIndices[slideId])).size !==
        plan.orderedSlideIds.length
      )
        fail(
          'INVALID_PLAN',
          'Replacement plan page identities conflict with the fixed task repair scope',
        )
      if (canonical(slideIndices) !== canonical(previous.slideIndices)) {
        const next = { ...previous, slideIndices }
        this.host.store.put('presentation-repair-scopes', context.rootTaskId, next)
        return next
      }
      return previous
    }
    const scope: PresentationRepairScope = {
      rootTaskId: context.rootTaskId,
      maxRepairRounds: this.host.maxRepairRounds ?? 2,
      originalSlideIds: [...plan.orderedSlideIds],
      slideIndices: Object.fromEntries(
        plan.orderedSlideIds.map((slideId, index) => [slideId, index]),
      ),
    }
    this.host.store.put('presentation-repair-scopes', context.rootTaskId, scope)
    return scope
  }

  private repairPageKey(
    context: PresentationContext,
    plan: RegisteredPresentationPlan,
    slideId: string,
  ): string {
    if (!plan.orderedSlideIds.includes(slideId))
      fail('INVALID_SCOPE', 'Repair evidence must identify a planned page')
    const pageIndex = this.repairScope(context, plan).slideIndices[slideId]!

    return hash([context.rootTaskId, pageIndex])
  }

  private reserveRepair(
    context: PresentationContext,
    draft: PresentationDraft,
    plan: RegisteredPresentationPlan,
    pageHashes: Readonly<Record<string, string>>,
    operationId: string,
  ): void {
    const scope = this.repairScope(context, plan)
    const updates: [string, PresentationRepairPage][] = []
    for (const [slideId, dependencyHash] of Object.entries(pageHashes)) {
      sha(dependencyHash, `Page ${slideId} dependency hash`)
      const key = this.repairPageKey(context, plan, slideId)
      const page = this.host.store.get<PresentationRepairPage>('presentation-repair-pages', key)
      if (!page) continue
      if (page.pending) {
        const prior = this.host.store.get<Operation>('operations', page.pending.operationId)
        if (prior?.state !== 'committed' || !page.pending.nativeRef)
          fail(
            'RECONCILIATION_REQUIRED',
            `Page ${slideId} has an unresolved repair operation; draft ${page.pending.draftId} is retained`,
          )
      }
      if (!page.pending && (!page.failure || page.failure.dependencyHash === dependencyHash))
        continue
      if (!page.pending && page.completedRounds >= scope.maxRepairRounds)
        fail(
          'BUDGET_EXCEEDED',
          `Page ${slideId} exhausted its QA repair budget; used=${page.completedRounds}; max=${scope.maxRepairRounds}; retainedDraftId=${draft.draftId}; failedDraftId=${page.failure!.draftId}`,
        )
      updates.push([
        key,
        {
          ...page,
          pending: {
            beforeHash: page.pending?.beforeHash ?? page.failure!.dependencyHash,
            candidateHash: dependencyHash,
            operationId,
            draftId: draft.draftId,
            revision: draft.revision + 1,
            checkIds: [
              ...new Set([
                ...(page.pending?.checkIds ?? page.failure?.checkIds ?? []),
                ...(page.unresolvedCheckIds ?? []),
              ]),
            ],
          },
        },
      ])
    }
    this.host.store.transaction(() => {
      for (const [key, page] of updates) this.host.store.put('presentation-repair-pages', key, page)
    })
  }

  private commitRepair(
    context: PresentationContext,
    draft: PresentationDraft,
    plan: RegisteredPresentationPlan,
    operationId: string,
  ): void {
    for (const slideId of Object.keys(draft.pageDependencyHashes ?? {})) {
      const key = this.repairPageKey(context, plan, slideId)
      const page = this.host.store.get<PresentationRepairPage>('presentation-repair-pages', key)
      if (page?.pending?.operationId === operationId)
        this.host.store.put('presentation-repair-pages', key, {
          ...page,
          pending: { ...page.pending, nativeRef: draft.nativeRef, revision: draft.revision },
        })
    }
  }

  recordRepairEvidence(
    context: PresentationContext,
    draftId: string,
    expectedRevision: number,
    nativeRef: string,
    observations: readonly PresentationRepairPageObservation[],
  ): void {
    this.coordinator(context)
    const draft = this.draft(context, draftId, expectedRevision)
    if (!draft.subject || draft.nativeRef !== nativeRef)
      fail('QA_STALE', 'Repair evidence does not identify the current compiled native subject')
    const plan = this.plan(context, draft.planId)
    const currentHashes = this.host.currentPageDependencyHashes?.(context, draft)
    this.repairScope(context, plan)
    this.host.store.transaction(() => {
      for (const observation of observations) {
        const dependencyHash = draft.pageDependencyHashes?.[observation.slideId]

        if (!dependencyHash) continue
        if (currentHashes && currentHashes[observation.slideId] !== dependencyHash)
          fail('QA_STALE', 'Actual page dependencies changed before repair QA was recorded')
        const key = this.repairPageKey(context, plan, observation.slideId)
        const previous = this.host.store.get<PresentationRepairPage>(
          'presentation-repair-pages',
          key,
        )
        const page: PresentationRepairPage = previous ?? {
          rootTaskId: context.rootTaskId,
          pageIndex: this.repairScope(context, plan).slideIndices[observation.slideId]!,
          completedRounds: 0,
          failures: [],
          rounds: [],
        }
        const checks = observation.checks.filter((check) =>
          plan.policy.requiredCheckIds.includes(check.id),
        )
        const incomingFailedIds = [
          ...new Set(checks.filter((check) => check.status === 'failed').map((check) => check.id)),
        ]
        if (!previous && !incomingFailedIds.length) continue
        const pending = page.pending
        if (pending) {
          const operation = this.host.store.get<Operation>('operations', pending.operationId)
          if (operation?.state !== 'committed' || !pending.nativeRef)
            fail(
              'RECONCILIATION_REQUIRED',
              `Page ${observation.slideId} repair must be reconciled before QA settlement`,
            )
          if (
            pending.draftId !== draftId ||
            pending.revision !== expectedRevision ||
            pending.nativeRef !== nativeRef ||
            pending.candidateHash !== dependencyHash
          )
            fail('QA_STALE', 'Repair QA is not bound to the latest changed native subject')
        }
        const sameSubject =
          page.observations?.draftId === draftId &&
          page.observations.revision === expectedRevision &&
          page.observations.nativeRef === nativeRef &&
          page.observations.dependencyHash === dependencyHash
        const observedChecks: Record<string, 'passed' | 'failed'> = sameSubject
          ? { ...page.observations!.checks }
          : {}
        const unresolved = new Set(page.unresolvedCheckIds ?? page.failure?.checkIds ?? [])
        for (const check of checks) {
          if (check.status !== 'passed' && check.status !== 'failed') continue
          observedChecks[check.id] = check.status
          if (check.status === 'failed') unresolved.add(check.id)
          else unresolved.delete(check.id)
        }
        const pendingChecks = [
          ...new Set([
            ...(pending?.checkIds ?? page.failure?.checkIds ?? []),
            ...incomingFailedIds,
          ]),
        ]
        const reviewed = pendingChecks.every((id) => Object.hasOwn(observedChecks, id))
        const completed = !!pending && pending.beforeHash !== dependencyHash && reviewed
        const failedIds = Object.entries(observedChecks)
          .filter(([, status]) => status === 'failed')
          .map(([id]) => id)
        const observedFailure: PresentationRepairFailure | undefined = failedIds.length
          ? {
              dependencyHash,
              draftId,
              revision: expectedRevision,
              nativeRef,
              checkIds: failedIds,
            }
          : undefined

        const failure =
          observedFailure ??
          (unresolved.size
            ? ([...page.failures]
                .reverse()
                .find((item) => item.checkIds.some((id) => unresolved.has(id))) ?? page.failure)
            : undefined)
        const duplicateFailure =
          observedFailure &&
          page.failures.some(
            (item) =>
              item.draftId === draftId &&
              item.revision === expectedRevision &&
              item.nativeRef === nativeRef &&
              canonical(item.checkIds) === canonical(failedIds),
          )
        const { failure: _previousFailure, pending: _previousPending, ...retained } = page
        const nextPending = completed
          ? undefined
          : pending
            ? { ...pending, checkIds: pendingChecks }
            : undefined
        const next: PresentationRepairPage = {
          ...retained,
          completedRounds: page.completedRounds + (completed ? 1 : 0),
          ...(failure !== undefined ? { failure } : {}),
          failures:
            observedFailure && !duplicateFailure
              ? [...page.failures, observedFailure]
              : page.failures,
          unresolvedCheckIds: [...unresolved],
          observations: {
            draftId,
            revision: expectedRevision,
            nativeRef,
            dependencyHash,
            checks: observedChecks,
          },
          rounds: completed
            ? [
                ...page.rounds,
                {
                  beforeHash: pending!.beforeHash,
                  afterHash: dependencyHash,
                  operationId: pending!.operationId,
                  draftId,
                  revision: expectedRevision,
                  nativeRef,
                  status: failedIds.length ? 'failed' : 'passed',
                },
              ]
            : page.rounds,
          ...(nextPending !== undefined ? { pending: nextPending } : {}),
        }
        this.host.store.put('presentation-repair-pages', key, next)
      }
    })
  }

  private notifyPublication<T>(callback: ((event: T) => void) | undefined, event: T): void {
    if (!callback) return
    const result: unknown = callback(copy(event))
    if (result && typeof (result as { then?: unknown }).then === 'function')
      fail('INVALID_HOST_RESULT', 'Publication admission callback returned a Promise')
  }

  private authorize(
    context: PresentationContext,
    action: string,
    draft?: PresentationDraft,
    stopping = false,
  ): void {
    if (
      !context.taskId ||
      !context.rootTaskId ||
      !context.runId ||
      !context.operationKey ||
      !context.authorizationBindingId ||
      !['root-coordinator', 'subagent'].includes(context.actor)
    )
      fail('INVALID_CONTEXT', 'Trusted task/run/authorization context is required')
    this.host.authorize(context, action, draft)
    if (!stopping && this.host.store.get<string>('task-stops', context.rootTaskId))
      fail('TASK_STOPPING', 'Task admission is closed')
  }
  private coordinator(context: PresentationContext): void {
    if (context.actor !== 'root-coordinator')
      fail(
        'COORDINATOR_REQUIRED',
        'Subagents may create proposal resources but cannot publish or mutate a target draft',
      )
  }
  private draft(
    context: PresentationContext,
    draftId: string,
    revision?: number,
  ): PresentationDraft {
    const draft = this.host.store.get<PresentationDraft>('drafts', draftId)
    if (!draft || draft.rootTaskId !== context.rootTaskId)
      fail('RESOURCE_NOT_FOUND', 'Draft is outside this task')
    this.authorize(context, 'draft', draft)
    if (revision !== undefined && draft.revision !== revision)
      fail(
        'REVISION_CONFLICT',
        `Expected draft revision ${revision}; current revision is ${draft.revision}`,
      )
    if (draft.state === 'cancelled') fail('TASK_STOPPING', 'Draft is cancelled')
    return draft
  }
  private plan(context: PresentationContext, planId: string): RegisteredPresentationPlan {
    const plan = this.host.store.get<RegisteredPresentationPlan>('plans', planId)
    if (!plan || plan.planId !== planId || plan.rootTaskId !== context.rootTaskId)
      fail('RESOURCE_NOT_FOUND', 'Plan is outside this task')
    if (
      hash(plan.plan) !== plan.planHash ||
      hash(plan.ledger) !== plan.ledgerHash ||
      hash(plan.policy) !== plan.policyHash
    )
      fail('RESOURCE_CORRUPT', 'Stored plan, ledger or policy no longer matches its fixed hash')
    return plan
  }
  private resource(context: PresentationContext, resourceId: string): JsonResource {
    const resource = this.host.store.get<JsonResource>('resources', resourceId)
    if (
      !resource ||
      resource.resourceId !== resourceId ||
      resource.rootTaskId !== context.rootTaskId ||
      (resource.taskId !== context.taskId && context.actor !== 'root-coordinator')
    )
      fail('RESOURCE_NOT_FOUND', 'JSON resource is outside this task')
    if (hash(resource.content) !== resource.sha256)
      fail('RESOURCE_CORRUPT', 'Stored JSON resource no longer matches its fixed hash')
    return resource
  }
  private subject(
    draft: PresentationDraft,
    plan: RegisteredPresentationPlan,
    fingerprint: NativePresentationFingerprint,
    sceneHash: string,
  ): PresentationSubject {
    for (const name of [
      'nativeArtifactHash',
      'assetManifestHash',
      'fontManifestHash',
      'capabilityHash',
    ] as const)
      sha(fingerprint[name], name)
    if (
      !fingerprint.compilerVersion ||
      !fingerprint.rendererVersion ||
      fingerprint.capabilityHash !== plan.capabilityHash
    )
      fail('CAPABILITY_CHANGED', 'Compiler capability differs from the fixed plan')
    return {
      ...copy(fingerprint),
      draftId: draft.draftId,
      draftRevision: draft.revision,
      sceneHash,
      ledgerHash: plan.ledgerHash,
      planHash: plan.planHash,
      policyHash: plan.policyHash,
    }
  }
  private assertFingerprint(
    draft: PresentationDraft,
    fingerprint: NativePresentationFingerprint,
  ): PresentationSubject {
    if (!draft.subject) fail('NOT_COMPILED', 'Draft has no current compiled native artifact')
    const current = this.subject(
      draft,
      this.host.store.get<RegisteredPresentationPlan>('plans', draft.planId)!,
      fingerprint,
      draft.subject.sceneHash,
    )
    if (hash(current) !== hash(draft.subject))
      fail(
        'STALE_ATTESTATION',
        'Native content, fonts, assets, capabilities or compiler dependencies changed',
      )
    return current
  }
  private async operation<T>(
    context: PresentationContext,
    method: string,
    input: unknown,
    effect: (markEffect: () => void, operationId: string) => Promise<T>,
    stopping = false,
  ): Promise<T> {

    const id = hash([context.rootTaskId, context.taskId, context.operationKey])
    const digest = hash([method, input])
    const prior = this.host.store.get<Operation>('operations', id)
    if (prior) {
      this.host.authorize(context, method)
      if (prior.digest !== digest)
        fail('IDEMPOTENCY_CONFLICT', 'Operation key already identifies a different request')
      if (prior.state === 'committed') return copy(prior.result) as T
      fail(
        prior.state === 'unknown' || prior.state === 'pending'
          ? 'RECONCILIATION_REQUIRED'
          : 'OPERATION_FAILED',
        prior.error ?? 'Prior dispatch must be reconciled; it will not be replayed',
      )
    }
    this.authorize(context, method, undefined, stopping)
    this.host.store.transaction(() =>
      this.host.store.put<Operation>('operations', id, { id, digest, state: 'pending' }),
    )
    let externalEffect = false
    try {
      const result = await effect(() => {
        externalEffect = true
      }, id)
      this.host.store.transaction(() =>
        this.host.store.put<Operation>('operations', id, {
          id,
          digest,
          state: 'committed',
          result: copy(result),
        }),
      )
      return copy(result)
    } catch (error) {
      this.host.store.transaction(() =>
        this.host.store.put<Operation>('operations', id, {
          id,
          digest,
          state: externalEffect ? 'unknown' : 'failed',
          error: error instanceof Error ? error.message : String(error),
        }),
      )
      throw error
    }
  }

  putJson(
    context: PresentationContext,
    kind: 'plan-proposal' | 'ledger-proposal' | 'scene' | 'scene-patch' | 'object-plan' | 'review',
    content: PresentationJson,
  ): Promise<{ resourceId: string; sha256: string; provisional: true }> {
    return this.operation(context, 'draft_put_json', { kind, content }, async () => {
      if (
        ![
          'plan-proposal',
          'ledger-proposal',
          'scene',
          'scene-patch',
          'object-plan',
          'review',
        ].includes(kind)
      )
        fail('INVALID_RESOURCE_KIND', 'Unknown provisional resource kind')
      if (!content || typeof content !== 'object' || Array.isArray(content))
        fail('INVALID_JSON', 'Resource content must be a JSON object')
      const encoded = canonical(content)
      if (Buffer.byteLength(encoded) > 8_000_000) fail('JSON_LIMIT', 'JSON resource exceeds 8 MB')
      const resource: JsonResource = {
        resourceId: randomUUID(),
        taskId: context.taskId,
        rootTaskId: context.rootTaskId,
        kind,
        content: copy(content),
        sha256: hash(content),
      }
      this.host.store.put('resources', resource.resourceId, resource)
      return {
        resourceId: resource.resourceId,
        sha256: resource.sha256,
        provisional: true as const,
      }
    })
  }

  registerPlan(
    context: PresentationContext,
    proposalResourceId: string,
  ): Promise<RegisteredPresentationPlan> {
    return this.operation(context, 'ppt_register_plan', { proposalResourceId }, async () => {
      this.coordinator(context)
      const proposal = this.resource(context, proposalResourceId)
      if (proposal.kind !== 'plan-proposal')
        fail('INVALID_RESOURCE_KIND', 'Plan registration requires a plan-proposal resource')
      const verified = await this.host.verifyPlan(copy(context), copy(proposal.content))
      this.authorize(context, 'ppt_register_plan')
      if (
        !verified.orderedSlideIds.length ||
        verified.orderedSlideIds.length > 200 ||
        new Set(verified.orderedSlideIds).size !== verified.orderedSlideIds.length ||
        verified.orderedSlideIds.some((id) => !/^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$/.test(id))
      )
        fail('INVALID_PLAN', 'Plan must fix 1..200 unique slide IDs')
      if (
        !verified.ledgerId ||
        !Number.isInteger(verified.ledgerRevision) ||
        verified.ledgerRevision < 1
      )
        fail('INVALID_PLAN', 'Verified ledger identity and revision are required')
      if (
        !verified.policy.requiredCheckIds.length ||
        new Set(verified.policy.requiredCheckIds).size !== verified.policy.requiredCheckIds.length
      )
        fail('INVALID_POLICY', 'Host policy must fix unique required checks')
      sha(verified.capabilityHash, 'capabilityHash')
      const plan: RegisteredPresentationPlan = {
        ...copy(verified),
        planId: randomUUID(),
        rootTaskId: context.rootTaskId,
        planHash: hash(verified.plan),
        ledgerHash: hash(verified.ledger),
        policyHash: hash(verified.policy),
      }
      this.host.store.transaction(() => {
        this.repairScope(context, plan)
        this.host.store.put('plans', plan.planId, plan)
      })
      return plan
    })
  }

  createDraft(
    context: PresentationContext,
    planId: string,
    input: { mode: 'new' | 'modify'; targetWorkspaceId?: string; baseRevision?: string },
  ): Promise<PresentationDraft> {
    return this.operation(context, 'ppt_create_draft', { planId, ...input }, async (markEffect, operationId) => {
      this.coordinator(context)
      if (input.mode !== 'new' && input.mode !== 'modify')
        fail('INVALID_MODE', 'Draft mode must be new or modify')
      if (input.mode === 'modify' && (!input.targetWorkspaceId || !input.baseRevision))
        fail('INVALID_TARGET', 'Modify mode requires the live target identity and base revision')
      const plan = this.plan(context, planId)
      const matchesPlan = (ref: PresentationPlanRef | undefined) => !!ref &&
        ref.planId === plan.planId && ref.planHash === plan.planHash &&
        ref.ledgerId === plan.ledgerId && ref.ledgerRevision === plan.ledgerRevision &&
        ref.ledgerHash === plan.ledgerHash && ref.policyHash === plan.policyHash &&
        ref.capabilityHash === plan.capabilityHash
      const target = this.draftTargetResolver?.(copy(context), { plan: copy(plan), ...copy(input) })
      if (!target && this.draftTargetResolver) {

        const possibleTargets = this.host.store.list<DraftTargetReservation>('presentation-draft-targets')
          .filter((entry) => entry.rootTaskId === context.rootTaskId &&
            (input.mode === 'new' || entry.workspaceId === input.targetWorkspaceId))
        for (const reservation of possibleTargets) {
          const owner = this.host.store.get<Operation>('operations', reservation.operationId)
          if (reservation.version !== 1 || !reservation.workspaceId || !reservation.authorizationBindingId ||
              !owner || owner.id !== reservation.operationId || owner.digest !== reservation.operationDigest ||
              !['failed', 'committed'].includes(owner.state))
            fail('RECONCILIATION_REQUIRED', 'A possible draft target has an unresolved creation operation')
          if (owner.state === 'committed')
            fail('TARGET_CONFLICT', 'The host could not establish a distinct target for another draft')
        }
      }
      if (target) {
        if (!target.workspaceId || !target.authorityId || typeof target.assertReusable !== 'function')
          fail('INVALID_HOST_RESULT', 'The host draft target binding is incomplete')
        if (input.targetWorkspaceId && input.targetWorkspaceId !== target.workspaceId)
          fail('TARGET_CONFLICT', 'The requested target differs from the host-authorized draft target')
        const targetKey = hash([context.rootTaskId, target.workspaceId])
        const operationDigest = hash(['ppt_create_draft', { planId, ...input }])
        const reused = this.host.store.transaction(() => {
          this.authorize(context, 'ppt_create_draft')
          const reservation = this.host.store.get<DraftTargetReservation>(
            'presentation-draft-targets', targetKey,
          )
          const matching = this.host.store.list<PresentationDraft>('drafts').filter(
            (draft) => draft.rootTaskId === context.rootTaskId && draft.targetWorkspaceId === target.workspaceId,
          )
          const reserve = () => this.host.store.put<DraftTargetReservation>(
            'presentation-draft-targets', targetKey, {
              version: 1,
              rootTaskId: context.rootTaskId,
              authorizationBindingId: context.authorizationBindingId,
              workspaceId: target.workspaceId,
              authorityId: target.authorityId,
              planId,
              mode: input.mode,
              ...(input.baseRevision ? { baseRevision: input.baseRevision } : {}),
              operationId,
              operationDigest,
            },
          )
          if (!reservation) {
            if (matching.length)
              fail('RECONCILIATION_REQUIRED', 'Existing drafts lack a proven creation reservation for this target')
            reserve()
            return undefined
          }
          if (reservation.version !== 1 || reservation.rootTaskId !== context.rootTaskId ||
              reservation.workspaceId !== target.workspaceId ||
              reservation.authorizationBindingId !== context.authorizationBindingId)
            fail('TARGET_CONFLICT', 'This target is already bound to another presentation authority')
          const owner = this.host.store.get<Operation>('operations', reservation.operationId)
          if (!owner || owner.id !== reservation.operationId || owner.digest !== reservation.operationDigest)
            fail('RECONCILIATION_REQUIRED', 'The target creation operation has no matching durable receipt')
          if (owner.state === 'pending' || owner.state === 'unknown')
            fail('RECONCILIATION_REQUIRED', 'The target creation operation is still pending or has an unknown outcome')
          if (owner.state === 'failed') {
            if (matching.length)
              fail('RECONCILIATION_REQUIRED', 'A failed creation has unexpected drafts for this target')
            reserve()
            return undefined
          }
          if (owner.state !== 'committed')
            fail('RECONCILIATION_REQUIRED', 'The target creation outcome cannot be verified')
          if (reservation.authorityId !== target.authorityId || reservation.planId !== planId ||
              reservation.mode !== input.mode || reservation.baseRevision !== input.baseRevision)
            fail('TARGET_CONFLICT', 'The target already belongs to a different approved draft or plan')
          const created = owner.result as PresentationDraft | undefined
          if (!created || created.rootTaskId !== context.rootTaskId || created.planId !== planId ||
              created.mode !== input.mode || created.targetWorkspaceId !== target.workspaceId ||
              created.revision !== 0 || created.state !== 'created' ||
              !matchesPlan(created.plan) ||
              matching.length !== 1 || matching[0]?.draftId !== created.draftId)
            fail('RECONCILIATION_REQUIRED', 'The target draft does not match its original creation receipt')
          const current = this.draft(context, created.draftId)
          if (current.planId !== planId || current.mode !== input.mode ||
              current.targetWorkspaceId !== target.workspaceId || !matchesPlan(current.plan))
            fail('RECONCILIATION_REQUIRED', 'The current draft no longer matches its approved plan and target')
          const checked: unknown = target.assertReusable(copy(current))
          if (checked && typeof (checked as { then?: unknown }).then === 'function')
            fail('INVALID_HOST_RESULT', 'Draft reuse validation must be synchronous')
          return current
        })
        if (reused) return reused
      }
      const draftId = randomUUID()
      markEffect()
      const native = await this.host.createNativeDraft(copy(context), {
        draftId,
        plan: copy(plan),
        ...copy(input),
      })
      this.authorize(context, 'ppt_create_draft')
      if (!native.nativeRef || !native.targetWorkspaceId)
        fail('INVALID_HOST_RESULT', 'Native draft identity is missing')
      if (target && native.targetWorkspaceId !== target.workspaceId)
        fail('INVALID_HOST_RESULT', 'The native host returned a different target than the reserved workspace')
      const draft: PresentationDraft = {
        draftId,
        rootTaskId: context.rootTaskId,
        planId,
        plan: {
          planId: plan.planId,
          planHash: plan.planHash,
          ledgerId: plan.ledgerId,
          ledgerRevision: plan.ledgerRevision,
          ledgerHash: plan.ledgerHash,
          policyHash: plan.policyHash,
          capabilityHash: plan.capabilityHash,
        },
        revision: 0,
        state: 'created',
        mode: input.mode,
        targetWorkspaceId: native.targetWorkspaceId,
        ...(input.baseRevision ? { baseRevision: input.baseRevision } : {}),
        nativeRef: native.nativeRef,
        orderedSlideIds: [...plan.orderedSlideIds],
        compiledSlideIds: [],
        visibleSlideIds: [],
      }
      this.host.store.put('drafts', draftId, draft)
      return draft
    })
  }

  compile(
    context: PresentationContext,
    draftId: string,
    expectedRevision: number,
    sceneResourceId: string,
    targetSlideIds: readonly string[],
  ): Promise<PresentationCompileResult>
  compile(
    context: PresentationContext,
    draftId: string,
    expectedRevision: number,
    sceneResourceId: string,
    targetSlideIds: readonly string[],
    options: { readonly deferInitialBatch: true },
  ): Promise<PresentationCompileResult | PresentationCompileDeferred>
  compile(
    context: PresentationContext,
    draftId: string,
    expectedRevision: number,
    sceneResourceId: string,
    targetSlideIds: readonly string[],
    options?: { readonly deferInitialBatch: true },
  ): Promise<PresentationCompileResult | PresentationCompileDeferred> {
    const operation = this.operation<PresentationCompileResult | PresentationCompileDeferred>(
      context,
      'ppt_compile_scene',
      { draftId, expectedRevision, sceneResourceId, targetSlideIds },
      async (markEffect, operationId) => {
        this.coordinator(context)
        const draft = this.draft(context, draftId, expectedRevision)
        const plan = this.plan(context, draft.planId)
        const targets = ids(targetSlideIds, plan.orderedSlideIds, 'Compile targets')
        const resource = this.resource(context, sceneResourceId)
        if (resource.kind !== 'scene')
          fail(
            'INVALID_RESOURCE_KIND',
            'Compilation requires a complete scene resource; use ppt_patch_scene for a scene-patch resource',
          )
        const nextUncompiled = targets.find((id) => !draft.compiledSlideIds.includes(id))
        const firstCompile = draft.compiledSlideIds.length === 0
        if (
          options?.deferInitialBatch === true &&
          draft.mode === 'new' &&
          nextUncompiled &&
          (!draft.subject || draft.subject.sceneHash === resource.sha256) &&
          (firstCompile ? targets.length > 1 : targets.length > PROGRESSIVE_NATIVE_BATCH_SIZE)
        ) {
          return {
            state: 'needs-sequential-compile',
            draftId,
            expectedDraftRevision: String(draft.revision),
            sceneResourceId,
            deferredSlideIds: targets,
            nextSlideId: nextUncompiled,
            next: firstCompile
              ? `No pages were compiled or validated by this call. Compile nextSlideId alone with this sceneResourceId and expectedDraftRevision, then compile the remaining deferredSlideIds in sequential groups of at most ${PROGRESSIVE_NATIVE_BATCH_SIZE}, using each returned draft revision for the next group. Revalidate and remeasure the complete Scene as needed.`
              : `No pages were compiled or validated by this call. Compile all deferredSlideIds in sequential groups of at most ${PROGRESSIVE_NATIVE_BATCH_SIZE} with this sceneResourceId, starting at expectedDraftRevision and using each returned draft revision for the next group. Revalidate and remeasure the complete Scene as needed.`,
          }
        }
        const input = {
          draft: copy(draft),
          plan: copy(plan),
          scene: copy(resource.content),
          targetSlideIds: targets,
        }
        const prepared = await this.host.prepareCompile?.(copy(context), input)
        this.draft(context, draftId, expectedRevision)
        if (prepared)
          this.reserveRepair(context, draft, plan, prepared.pageDependencyHashes, operationId)
        else if (
          this.host.store
            .list<PresentationRepairPage>('presentation-repair-pages')
            .some(
              (page) => page.rootTaskId === context.rootTaskId && (page.failure || page.pending),
            )
        )
          fail('INVALID_HOST_RESULT', 'Repair compilation requires host effective page preflight')
        markEffect()
        const compiled = prepared
          ? await prepared.execute()
          : await this.host.compile(copy(context), input)
        if (
          prepared &&
          canonical(compiled.pageDependencyHashes) !== canonical(prepared.pageDependencyHashes)
        )
          fail(
            'INVALID_HOST_RESULT',
            'Compiled page dependencies differ from their admitted preflight',
          )
        this.draft(context, draftId, expectedRevision)
        if (!compiled.nativeRef || !exactIds(compiled.orderedSlideIds, plan.orderedSlideIds))
          fail('PAGE_ORDER_MISMATCH', 'Native page count and order must match the fixed plan')
        const compiledIds = ids(compiled.compiledSlideIds, plan.orderedSlideIds, 'Compiled pages')
        if (
          targets.some((id) => !compiledIds.includes(id)) ||
          compiledIds.some((id) => !targets.includes(id))
        )
          fail('INCOMPLETE_COMPILATION', 'Compiler must change exactly the requested pages')
        const {
          subject: _subject,
          readyReceiptId: _ready,
          publishedRevision: _published,
          ...unverified
        } = draft
        const next: PresentationDraft = {
          ...unverified,
          nativeRef: compiled.nativeRef,
          revision: draft.revision + 1,
          state: 'partial',
          compiledSlideIds: [...new Set([...draft.compiledSlideIds, ...compiledIds])],
          ...(compiled.pageDependencyHashes
            ? { pageDependencyHashes: copy(compiled.pageDependencyHashes) }
            : {}),
        }
        const subject = this.subject(next, plan, compiled.fingerprint, resource.sha256)
        const complete = { ...next, subject }
        this.host.store.transaction(() => {
          this.host.store.put('drafts', draftId, complete)
          this.commitRepair(context, complete, plan, operationId)
        })
        return {
          draft: complete,
          subject,
          objectMap: compiled.objectMap,
          warnings: compiled.warnings,
          stageOnly: true as const,
        }
      },
    )
    if (options) return operation

    return operation.then((result) => {
      if ('state' in result)
        fail('IDEMPOTENCY_CONFLICT', 'The operation key already identifies a deferred compilation')
      return result
    })
  }

  check(
    context: PresentationContext,
    draftId: string,
    expectedRevision: number,
    scope: PresentationCheckScope,
  ): Promise<PresentationAttestation> {
    return this.operation(context, 'ppt_check', { draftId, expectedRevision, scope }, async () => {
      this.coordinator(context)
      const draft = this.draft(context, draftId, expectedRevision)
      const plan = this.plan(context, draft.planId)
      if (!scope || (scope.kind !== 'deck' && scope.kind !== 'pages'))
        fail('INVALID_SCOPE', 'Check scope must be deck or pages')
      const pages =
        scope.kind === 'deck'
          ? [...plan.orderedSlideIds]
          : ids(scope.slideIds, plan.orderedSlideIds, 'Check pages')
      if (pages.some((id) => !draft.compiledSlideIds.includes(id)))
        fail('NOT_COMPILED', 'Every checked page must have a native compiled version')
      const subject = this.assertFingerprint(draft, await this.host.fingerprint(draft.nativeRef))
      const result = await this.host.verify(copy(context), {
        draft: copy(draft),
        plan: copy(plan),
        subject: copy(subject),
        scope: copy(scope),
      })
      this.assertFingerprint(draft, await this.host.fingerprint(draft.nativeRef))
      this.draft(context, draftId, expectedRevision)
      if (!exactIds(result.orderedSlideIds, plan.orderedSlideIds))
        fail('PAGE_ORDER_MISMATCH', 'Verifier observed a different page count or order')
      const covered = ids(result.coveredSlideIds, plan.orderedSlideIds, 'Verifier coverage')
      if (pages.some((id) => !covered.includes(id)))
        fail('INCOMPLETE_CHECK', 'Verifier did not inspect all requested pages')
      if (new Set(result.checks.map((check) => check.id)).size !== result.checks.length)
        fail('INVALID_HOST_RESULT', 'Verifier returned duplicate check IDs')
      const required = [...plan.policy.requiredCheckIds]
      const requiredPassed = required.every((id) =>
        result.checks.some(
          (check) =>
            check.id === id &&
            check.status === 'passed' &&
            pages.every((page) => check.coveredSlideIds.includes(page)),
        ),
      )
      const status =
        result.checks.some((check) => required.includes(check.id) && check.status === 'failed') ||
        result.unresolvedRequirementIds.length
          ? 'failed'
          : requiredPassed
            ? 'passed'
            : 'incomplete'
      const attestation: PresentationAttestation = {
        attestationId: randomUUID(),
        receiptResourceId: randomUUID(),
        issuedBy: 'host-verifier',
        scope: copy(scope),
        subject,
        coveredSlideIds: pages,
        checks: copy(result.checks),
        unresolvedRequirementIds: [...result.unresolvedRequirementIds],
        requiredCheckIds: required,
        status,
        createdAt: new Date().toISOString(),
      }
      this.host.store.transaction(() => {
        this.host.store.put('attestations', attestation.attestationId, attestation)
        this.host.store.put(
          'check-receipts',
          attestation.receiptResourceId,
          attestation.attestationId,
        )
        if (result.repairPageObservations)
          this.recordRepairEvidence(
            context,
            draftId,
            expectedRevision,
            draft.nativeRef,
            result.repairPageObservations,
          )
      })
      return attestation
    })
  }

  finalize(
    context: PresentationContext,
    draftId: string,
    expectedRevision: number,
    attestationId: string,
  ): Promise<{ draft: PresentationDraft; receiptId: string }> {
    return this.operation(
      context,
      'ppt_finalize',
      { draftId, expectedRevision, attestationId },
      async (_, operationId) => {
        this.coordinator(context)
        const draft = this.draft(context, draftId, expectedRevision)
        this.assertFingerprint(draft, await this.host.fingerprint(draft.nativeRef))
        this.draft(context, draftId, expectedRevision)
        const attestation = this.host.store.get<PresentationAttestation>(
          'attestations',
          attestationId,
        )
        if (
          !attestation ||
          attestation.scope.kind !== 'deck' ||
          attestation.status !== 'passed' ||
          hash(attestation.subject) !== hash(draft.subject)
        ) {
          let message = 'Finalization requires a current host-issued whole-deck proof'
          if (
            attestation &&
            attestation.scope.kind === 'deck' &&
            hash(attestation.subject) === hash(draft.subject)
          ) {
            const failedRequiredCheckIds = attestation.requiredCheckIds.filter((id) =>
                attestation.checks.some((check) => check.id === id && check.status === 'failed'),
              ),
              notRunRequiredCheckIds = attestation.requiredCheckIds.filter((id) =>
                attestation.checks.some((check) => check.id === id && check.status === 'not-run'),
              )
            message = `The current whole-deck proof cannot finalize this draft because required checks or requirements have not passed; status=${attestation.status}; failedRequiredCheckIds=${JSON.stringify(failedRequiredCheckIds)}; notRunRequiredCheckIds=${JSON.stringify(notRunRequiredCheckIds)}; unresolvedRequirementIds=${JSON.stringify(attestation.unresolvedRequirementIds)}. Resolve the reported failures and requirements, then rerun the whole-deck host check for this native revision and use its passed attestationId.`
          }
          fail('INVALID_ATTESTATION', message)
        }
        if (
          attestation.unresolvedRequirementIds.length ||
          !exactIds(draft.orderedSlideIds, this.plan(context, draft.planId).orderedSlideIds) ||
          draft.compiledSlideIds.length !== draft.orderedSlideIds.length
        )
          fail('INCOMPLETE_DECK', 'Draft does not meet its fixed plan')
        const consumed = this.host.store.get<string>('finalized-attestations', attestationId)
        if (consumed && consumed !== operationId)
          fail(
            'ATTESTATION_CONSUMED',
            'Quality proof already belongs to another finalization operation',
          )
        const receiptId = randomUUID()
        const ready: PresentationDraft = { ...draft, state: 'ready', readyReceiptId: receiptId }
        this.host.store.transaction(() => {
          this.host.store.put('finalized-attestations', attestationId, operationId)
          this.host.store.put<Finalization>('finalizations', receiptId, {
            receiptId,
            subject: copy(draft.subject!),
            attestationId,
            operationId,
          })
          this.host.store.put('drafts', draftId, ready)
        })
        return { draft: ready, receiptId }
      },
    )
  }

  publish(
    context: PresentationContext,
    draftId: string,
    expectedRevision: number,
    slideIds: readonly string[],
    validationReceiptId: string,
  ): Promise<{ draft: PresentationDraft; receipt: { commitId: string; targetRevision: string } }> {
    const operationInput = { draftId, expectedRevision, slideIds, validationReceiptId }
    return this.operation(
      context,
      'ppt_publish_draft',
      operationInput,
      async (markEffect, operationId) => {
        this.coordinator(context)
        const draft = this.draft(context, draftId, expectedRevision)
        const pages = ids(slideIds, draft.orderedSlideIds, 'Publish pages')
        const subject = this.assertFingerprint(draft, await this.host.fingerprint(draft.nativeRef))
        let finalization: Finalization | undefined
        if (draft.mode === 'modify') {
          finalization = this.host.store.get<Finalization>('finalizations', validationReceiptId)
          if (
            !finalization ||
            draft.readyReceiptId !== validationReceiptId ||
            hash(finalization.subject) !== hash(subject) ||
            (finalization.consumedBy && finalization.consumedBy !== operationId)
          )
            fail(
              'INVALID_ATTESTATION',
              'Existing-document publication requires its unconsumed finalization receipt',
            )
        } else {

          this.draft(context, draftId, expectedRevision)
          const proofId = this.host.store.get<string>('check-receipts', validationReceiptId)
          const proof = proofId
            ? this.host.store.get<PresentationAttestation>('attestations', proofId)
            : undefined
          if (
            !proof ||
            proof.status !== 'passed' ||
            hash(proof.subject) !== hash(subject) ||
            pages.some((id) => !proof.coveredSlideIds.includes(id)) ||
            !proof.requiredCheckIds.every((checkId) =>
              proof.checks.some(
                (check) =>
                  check.id === checkId &&
                  check.status === 'passed' &&
                  pages.every((id) => check.coveredSlideIds.includes(id)),
              ),
            )
          ) {
            const operation = this.readOperationEvidence(
              context,
              'ppt_publish_draft',
              operationInput,
            )
            this.notifyPublication(this.host.publishAdmissionRejected, {
              context,
              operationId,
              digest: operation.digest,
              draft,
              subject,
              slideIds: pages,
              validationReceiptId,
              phase: 'new-publish-page-check',
              effect: 'none',
              code: 'INVALID_ATTESTATION',
            })
            fail('INVALID_ATTESTATION', 'Preview requires a current host page-check receipt')
          }
        }
        const prepared = await this.host.preparePublish(copy(context), {
          draft: copy(draft),
          subject: copy(subject),
          slideIds: pages,
        })

        this.draft(context, draftId, expectedRevision)
        this.assertFingerprint(draft, prepared.fingerprint())
        markEffect()
        const receipt = prepared.commit()
        if (!receipt.commitId || !receipt.targetRevision)
          fail('INVALID_HOST_RESULT', 'Native publication must return its actual commit receipt')
        const published: PresentationDraft = {
          ...draft,
          state: draft.state === 'ready' ? 'ready' : 'preview',
          visibleSlideIds: draft.orderedSlideIds.filter(
            (id) => draft.visibleSlideIds.includes(id) || pages.includes(id),
          ),
          publishedRevision: draft.revision,
        }
        this.host.store.transaction(() => {
          this.host.store.put('drafts', draftId, published)
          if (finalization)
            this.host.store.put('finalizations', validationReceiptId, {
              ...finalization,
              consumedBy: operationId,
            })
        })
        if (draft.mode === 'new') {
          const operation = this.readOperationEvidence(context, 'ppt_publish_draft', operationInput)
          this.notifyPublication(this.host.publishAdmissionAccepted, {
            context,
            operationId,
            digest: operation.digest,
            draft: published,
            subject,
            slideIds: pages,
            validationReceiptId,
            phase: 'new-publish-committed',
            effect: 'committed',
            fresh: true,
            commitId: receipt.commitId,
            targetRevision: receipt.targetRevision,
          })
        }
        return { draft: published, receipt }
      },
    )
  }

  save(
    context: PresentationContext,
    draftId: string,
    expectedRevision: number,
    destinationResourceId: string,
  ): Promise<PresentationSaveReceipt> {
    return this.operation(
      context,
      'office_save',
      { draftId, expectedRevision, destinationResourceId },
      async (markEffect) => {
        this.coordinator(context)
        const draft = this.draft(context, draftId, expectedRevision)
        if (draft.state !== 'ready' || !draft.readyReceiptId)
          fail('NOT_READY', 'A checked and finalized native revision is required before delivery')
        if (draft.mode === 'modify' && draft.publishedRevision !== draft.revision)
          fail(
            'NOT_PUBLISHED',
            'Existing-document modifications must be committed to the live target before saving',
          )
        if (!destinationResourceId || /[\\/]/.test(destinationResourceId))
          fail('INVALID_DESTINATION', 'Save accepts an authorized resource identity, not a path')
        const subject = this.assertFingerprint(draft, await this.host.fingerprint(draft.nativeRef))
        const prepared = await this.host.prepareSave(copy(context), {
          draft: copy(draft),
          subject: copy(subject),
          destinationResourceId,
        })

        this.authorize(context, 'office_save', draft)
        markEffect()
        const saved = prepared.commit()
        sha(saved.fileHash, 'saved fileHash')
        if (saved.reopenedSuccessfully !== true)
          fail('SAVE_VALIDATION_FAILED', 'Saved artifact did not successfully reopen')
        if (
          !saved.savedRevision ||
          typeof saved.savedRevision !== 'string' ||
          typeof saved.stillDirty !== 'boolean'
        )
          fail(
            'INVALID_HOST_RESULT',
            'Save must return its native document revision and current dirty state',
          )
        const current = this.host.store.get<PresentationDraft>('drafts', draftId)
        const receipt: PresentationSaveReceipt = {
          saveId: randomUUID(),
          workspaceId: draft.targetWorkspaceId,
          draftId,
          savedRevision: saved.savedRevision,
          savedDraftRevision: draft.revision,
          destinationResourceId,
          fileHash: saved.fileHash,
          savedAt: new Date().toISOString(),
          stillDirty: saved.stillDirty || current?.revision !== draft.revision,
          reopenedSuccessfully: true,
          operationKey: context.operationKey,
        }
        this.host.store.put('save-receipts', receipt.saveId, receipt)
        return receipt
      },
    )
  }

  invalidate(draftId: string): PresentationDraft {
    return this.host.store.transaction(() => {
      const draft = this.host.store.get<PresentationDraft>('drafts', draftId)
      if (!draft) fail('RESOURCE_NOT_FOUND', 'Unknown draft')
      const {
        subject: _subject,
        readyReceiptId: _ready,
        publishedRevision: _published,
        ...unverified
      } = draft
      const next: PresentationDraft = {
        ...unverified,
        revision: draft.revision + 1,
        state: draft.state === 'cancelled' ? 'cancelled' : 'partial',
      }
      this.host.store.put('drafts', draftId, next)
      return next
    })
  }

  cancel(
    context: PresentationContext,
  ): Promise<{ state: 'cancelled'; draftIds: readonly string[] }> {
    return this.operation(
      context,
      'cancel',
      {},
      async (markEffect) => {
        this.coordinator(context)
        this.host.store.put('task-stops', context.rootTaskId, 'stopping')
        const drafts = this.host.store
          .list<PresentationDraft>('drafts')
          .filter((draft) => draft.rootTaskId === context.rootTaskId)
        markEffect()
        await this.host.fence(copy(context), copy(drafts))
        this.host.store.transaction(() => {
          this.host.store.put('task-stops', context.rootTaskId, 'cancelled')
          for (const draft of drafts) {
            const current = this.host.store.get<PresentationDraft>('drafts', draft.draftId)!
            const { readyReceiptId: _ready, ...unready } = current
            const cancelled: PresentationDraft = {
              ...unready,
              state: 'cancelled',
            }
            this.host.store.put('drafts', draft.draftId, cancelled)
          }
        })
        return { state: 'cancelled' as const, draftIds: drafts.map((draft) => draft.draftId) }
      },
      true,
    )
  }

  getDraft(context: PresentationContext, draftId: string): PresentationDraft {
    const draft = this.host.store.get<PresentationDraft>('drafts', draftId)
    if (!draft || draft.rootTaskId !== context.rootTaskId)
      fail('RESOURCE_NOT_FOUND', 'Draft is outside this task')
    this.authorize(context, 'get_draft', draft, true)
    return copy(draft)
  }
  listActiveDrafts(context: PresentationContext): PresentationDraft[] {
    this.authorize(context, 'list_drafts', undefined, true)
    return this.host.store
      .list<PresentationDraft>('drafts')
      .filter((draft) => draft.rootTaskId === context.rootTaskId && draft.state !== 'cancelled')
      .map((draft) => copy(draft))
  }
  getPlan(context: PresentationContext, planId: string): RegisteredPresentationPlan {
    this.authorize(context, 'get_plan', undefined, true)
    return copy(this.plan(context, planId))
  }
  readJson(context: PresentationContext, resourceId: string): PresentationJsonResourceView {
    this.authorize(context, 'read_json', undefined, true)
    const resource = this.resource(context, resourceId)
    return copy({
      resourceId: resource.resourceId,
      kind: resource.kind,
      sha256: resource.sha256,
      content: resource.content,
    })
  }

  readOperationEvidence(
    context: PresentationContext,
    method: string,
    input: unknown,
  ): PresentationOperationEvidence {
    this.authorize(context, 'operation_status', undefined, true)
    const operationId = hash([context.rootTaskId, context.taskId, context.operationKey])
    const digest = hash([method, input])
    const record = this.host.store.get<Operation>('operations', operationId)
    if (record && (record.id !== operationId || record.digest !== digest))
      fail('RESOURCE_CORRUPT', 'Operation identity or input digest no longer matches its receipt')
    return copy({
      operationId,
      digest,
      state: record?.state ?? 'absent',
      ...(record?.result !== undefined ? { result: record.result } : {}),
    })
  }

  async readSavedCompletion(
    context: PresentationContext,
    draftId: string,
  ): Promise<PresentationSavedCompletionEvidence> {
    this.authorize(context, 'operation_status', undefined, true)
    const draft = this.host.store.get<PresentationDraft>('drafts', draftId)
    if (!draft || draft.rootTaskId !== context.rootTaskId)
      fail('RESOURCE_NOT_FOUND', 'Completion draft is outside this task')
    if (draft.state !== 'ready' || !draft.subject || !draft.readyReceiptId)
      fail('NOT_READY', 'Completion requires a current finalized native draft')
    const plan = this.plan(context, draft.planId)
    const subject = this.assertFingerprint(draft, await this.host.fingerprint(draft.nativeRef))
    const finalization = this.host.store.get<Finalization>('finalizations', draft.readyReceiptId)
    if (
      !finalization ||
      finalization.receiptId !== draft.readyReceiptId ||
      hash(finalization.subject) !== hash(subject)
    )
      fail(
        'INVALID_ATTESTATION',
        'Completion finalization does not match the current native subject',
      )
    const attestation = this.host.store.get<PresentationAttestation>(
      'attestations',
      finalization.attestationId,
    )
    if (
      !attestation ||
      attestation.issuedBy !== 'host-verifier' ||
      attestation.scope.kind !== 'deck' ||
      attestation.status !== 'passed' ||
      hash(attestation.subject) !== hash(subject) ||
      attestation.unresolvedRequirementIds.length ||
      !exactIds(attestation.coveredSlideIds, plan.orderedSlideIds) ||
      !exactIds(attestation.requiredCheckIds, plan.policy.requiredCheckIds) ||
      plan.policy.requiredCheckIds.some(
        (checkId) =>
          !attestation.checks.some(
            (check) =>
              check.id === checkId &&
              check.status === 'passed' &&
              plan.orderedSlideIds.every((slideId) => check.coveredSlideIds.includes(slideId)),
          ),
      )
    )
      fail('INVALID_ATTESTATION', 'Completion requires the current whole-deck host QA policy')
    const finalized = this.host.store.get<Operation>('operations', finalization.operationId)
    if (
      !finalized ||
      finalized.id !== finalization.operationId ||
      finalized.state !== 'committed' ||
      finalized.digest !==
        hash([
          'ppt_finalize',
          { draftId, expectedRevision: draft.revision, attestationId: attestation.attestationId },
        ]) ||
      (finalized.result as { receiptId?: string } | undefined)?.receiptId !== draft.readyReceiptId
    )
      fail('INVALID_ATTESTATION', 'Completion has no matching committed finalization operation')
    const save = this.host.store
      .list<PresentationSaveReceipt>('save-receipts')
      .find(
        (receipt) =>
          receipt.draftId === draftId &&
          receipt.savedDraftRevision === draft.revision &&
          receipt.workspaceId === draft.targetWorkspaceId &&
          receipt.reopenedSuccessfully === true &&
          receipt.stillDirty === false,
      )
    if (!save) fail('NOT_SAVED', 'Completion has no current reopened native save receipt')
    const saved = this.readOperationEvidence(
      { ...context, operationKey: save.operationKey },
      'office_save',
      {
        draftId,
        expectedRevision: draft.revision,
        destinationResourceId: save.destinationResourceId,
      },
    )
    if (
      saved.state !== 'committed' ||
      (saved.result as PresentationSaveReceipt | undefined)?.saveId !== save.saveId ||
      hash(saved.result) !== hash(save)
    )
      fail('SAVE_CONFLICT', 'Completion save receipt does not match a committed operation')
    this.authorize(context, 'operation_status', undefined, true)
    if (hash(this.host.store.get<PresentationDraft>('drafts', draftId)) !== hash(draft))
      fail('REVISION_CONFLICT', 'Completion draft changed during evidence reading')
    return copy({
      draft,
      plan,
      attestation,
      finalization: {
        receiptId: finalization.receiptId,
        operationId: finalization.operationId,
        attestationId: finalization.attestationId,
      },
      save,
    })
  }

  operationStatus(
    context: PresentationContext,
  ): { state: Operation['state']; result?: unknown; error?: string } | undefined {
    this.authorize(context, 'operation_status', undefined, true)
    const record = this.host.store.get<Operation>(
      'operations',
      hash([context.rootTaskId, context.taskId, context.operationKey]),
    )
    return record
      ? copy({
          state: record.state,
          ...(record.result !== undefined ? { result: record.result } : {}),
          ...(record.error ? { error: record.error } : {}),
        })
      : undefined
  }
  cancellationState(rootTaskId: string): 'stopping' | 'cancelled' | undefined {
    return this.host.store.get('task-stops', rootTaskId)
  }
}
