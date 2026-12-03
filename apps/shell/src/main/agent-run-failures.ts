import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { isDeepStrictEqual, types as nodeTypes } from 'node:util'
import type { ControlLedger } from '../../../../packages/agent-runtime/src/ledger'
import type { AgentWorkspaceOperationRecord } from '../../../../packages/electron-utils/src/agent-workspace-journal'
import type { AgentWorkspaceBinding } from '../../../../packages/electron-utils/src/agent-workspace-wire'
import type {
  PresentationAttestation,
  PresentationDraft,
  PresentationSaveReceipt,
  RegisteredPresentationPlan,
} from '../../../../packages/pipelines/src/slides/presentation-lifecycle'
import {
  PRESENTATION_DRAFT_RECOVERY_PROOFS,
  PRESENTATION_IMAGE2PPT_RECOVERY_PROOFS,
  PRESENTATION_PLAN_RECOVERY_PROOFS,
  PRESENTATION_PUBLISH_RECOVERY_PROOFS,
  PRESENTATION_NATIVE_SAMPLE_RECOVERY_PROOFS,
  PRESENTATION_NATIVE_SAMPLE_REJECTIONS,
  PRESENTATION_NATIVE_SAMPLE_APPROVALS,
  PRESENTATION_COMPILE_ATTEMPTS,
  PRESENTATION_COMPILE_RECOVERY_PROOFS,
  PRESENTATION_SAVE_REVISION_REJECTIONS,
  PRESENTATION_SAVE_RECOVERY_PROOFS,
  isImage2PptAdmissionFailureCode,
  isImage2PptAdmissionToolName,
  type PresentationDraftCompleted,
  type PresentationFailureCandidate,
  type PresentationImage2PptCompleted,
  type PresentationRecoveryProof,
  type NativeSampleRejectionReceipt,
  type NativeSampleApprovalReceipt,
  type PresentationCompileAttempt,
  type PresentationCompileRecoveryProof,
  type PresentationSaveRevisionRejection,
  type PresentationSaveRecoveryProof,
} from './agent-presentation-failure-proof'

interface CallIdentity {
  runId: string
  toolCallId: string
  workspaceId: string
  scope: { accountScope: string; documentId: string; conversationId: string }
}

export interface AgentRunCallTicket extends CallIdentity {
  beginSequence: number

  newNativeOperation?: boolean

  newPresentationOperation?: boolean

  binding?: AgentWorkspaceBinding

  toolName?: string
}

type OperationIdentity = Pick<
  AgentWorkspaceOperationRecord,
  'operationId' | 'canonical' | 'binding' | 'guard' | 'scope'
>

interface FailureRecord {
  code: string
  documentRecoveryReason?: string
  ticket: AgentRunCallTicket
  sequence: number

  rejected?: OperationIdentity

  draftResourceRejection?: { kind: string; contentHash: string }
  resolvedBy?: { operationId: string; readToolCallId?: string; sequence: number }
  resolvedByPresentation?: {
    authority?: PresentationFailureCandidate['authority']
    proofId: string
    operationId: string
    toolCallId: string
    sequence: number
  }
}

interface NativeReadRecord {
  ticket: AgentRunCallTicket
  binding: AgentWorkspaceBinding
  sequence: number
}

interface FailureAudit {
  version: 2
  sequence: number
  unknown: boolean
  legacyFailures: string[]
  calls: AgentRunCallTicket[]
  failures: FailureRecord[]
  nativeReads: NativeReadRecord[]
}

interface CheckSummary {
  unknown?: boolean
  failures?: string[]
}

const sameScope = (a: CallIdentity, b: CallIdentity) =>
  a.runId === b.runId &&
  a.workspaceId === b.workspaceId &&
  a.scope.accountScope === b.scope.accountScope &&
  a.scope.documentId === b.scope.documentId &&
  a.scope.conversationId === b.scope.conversationId

const sameBinding = (a: AgentWorkspaceBinding, b: AgentWorkspaceBinding) =>
  a.documentId === b.documentId &&
  a.workspaceId === b.workspaceId &&
  a.kind === b.kind &&
  a.hostEpoch === b.hostEpoch

const revisionKeys = new Set(['revision', 'structureRevision', 'geometryRevision', 'expectedRevision'])
function retryInput(canonical: string): { tool: string; input: Record<string, unknown> } | undefined {
  try {
    const obj = JSON.parse(canonical, (key, value) => revisionKeys.has(key) ? undefined : value)
    if (typeof obj?.tool === 'string' && obj.input && typeof obj.input === 'object' && !Array.isArray(obj.input)) return obj
  } catch { /* 旧日志缺少可比较的参数，不视为重试证明。 */ }
  return undefined
}
export function sameRetryTarget(a: string, b: string, revisionConflict: boolean): boolean {
  if (a === b) return true
  const left = retryInput(a), right = retryInput(b)
  if (!left || !right) return false
  if (revisionConflict) return isDeepStrictEqual(left, right)
  // 只有操作类别与明确的定位参数相同，才可将另一写工具的提交作为更正证据。
  const families: Record<string, string> = { slides_adjust_element_box:'box', slides_set_element_box:'box', sheets_fill_range:'cells', patch_cells:'cells', format_cells:'format', sheets_format_range:'format' }
  const selectors = new Set(['sheetId','range','address','row','col','startRow','startCol','endRow','endCol','slideId','elementId','pageNumber','blockIndex','target','path'])
  const locators = (obj: Record<string, unknown>) => Object.fromEntries(Object.entries(obj).filter(([k]) => selectors.has(k)))
  if (left.tool !== right.tool && (!families[left.tool] || families[left.tool] !== families[right.tool])) return false
  if (isDeepStrictEqual(left.input,right.input)) return true
  const l = locators(left.input), r = locators(right.input)
  return Object.keys(l).some(k => !['sheetId','slideId'].includes(k)) && isDeepStrictEqual(l,r) && !Object.values(left.input).some(Array.isArray) && !Object.values(right.input).some(Array.isArray)
}
function jsonHash(value: unknown): string | undefined {
  const seen = new Set<object>()
  let nodes = 0
  let bytes = 0
  const token = (text: string) => {
    bytes += Buffer.byteLength(text)
    if (bytes > 8_000_000) throw new Error('JSON byte limit')
    return text
  }
  const encode = (item: unknown, depth: number): string => {
    if (depth > 32 || ++nodes > 200_000) throw new Error('JSON node limit')
    if (item === null || typeof item === 'boolean') return token(JSON.stringify(item))
    if (typeof item === 'number') {
      if (!Number.isFinite(item)) throw new Error('Non-finite number')
      return token(JSON.stringify(item))
    }
    if (typeof item === 'string') {
      if (item.length > 8_000_000 - bytes) throw new Error('JSON byte limit')
      return token(JSON.stringify(item))
    }
    if (!item || typeof item !== 'object' || nodeTypes.isProxy(item) || seen.has(item))
      throw new Error('Invalid JSON value')
    const array = Array.isArray(item)
    const prototype = Object.getPrototypeOf(item)
    if (array ? prototype !== Array.prototype : prototype !== Object.prototype && prototype !== null)
      throw new Error('Non-plain JSON value')
    const descriptors = Object.getOwnPropertyDescriptors(item)
    const keys = Reflect.ownKeys(descriptors)
    if (keys.some((key) => typeof key !== 'string')) throw new Error('Symbol property')
    for (const key of keys as string[]) {
      const descriptor = descriptors[key]!
      if (!('value' in descriptor) || (!descriptor.enumerable && !(array && key === 'length')))
        throw new Error('Non-data JSON property')
    }
    seen.add(item)
    let encoded: string
    if (array) {
      const length = descriptors.length!.value as number
      if (!Number.isSafeInteger(length) || length < 0 || length > 200_000 || keys.length !== length + 1)
        throw new Error('Sparse JSON array')
      const parts: string[] = []
      for (let index = 0; index < length; index++) {
        const descriptor = descriptors[String(index)]
        if (!descriptor) throw new Error('Sparse JSON array')
        parts.push(encode(descriptor.value, depth + 1))
      }
      token('[' + ','.repeat(Math.max(0, length - 1)) + ']')
      encoded = `[${parts.join(',')}]`
    } else {
      const parts = (keys as string[]).sort().map((key) => {
        if (key.length > 8_000_000 - bytes) throw new Error('JSON byte limit')
        return `${token(JSON.stringify(key))}:${encode(descriptors[key]!.value, depth + 1)}`
      })
      token('{' + ':'.repeat(parts.length) + ','.repeat(Math.max(0, parts.length - 1)) + '}')
      encoded = `{${parts.join(',')}}`
    }
    seen.delete(item)
    return encoded
  }
  try {
    return createHash('sha256').update(encode(value, 0)).digest('hex')
  } catch {
    return undefined
  }
}

const DRAFT_RESOURCE_KINDS = new Set(['plan-proposal', 'ledger-proposal', 'scene-patch', 'object-plan', 'review'])
function draftResourceInput(input: unknown, rejected: boolean): { kind: string; contentHash: string } | undefined {
  if (!input || typeof input !== 'object' || Array.isArray(input) || nodeTypes.isProxy(input)) return undefined
  const prototype = Object.getPrototypeOf(input)
  if (prototype !== Object.prototype && prototype !== null) return undefined
  const descriptors = Object.getOwnPropertyDescriptors(input)
  const keys = Reflect.ownKeys(descriptors)
  const expected = rejected ? ['kind', 'content', 'draftId'] : ['kind', 'content']
  if (keys.length !== expected.length || expected.some((key) => !keys.includes(key)) ||
      keys.some((key) => typeof key !== 'string' || !descriptors[key]?.enumerable || !('value' in descriptors[key]!)))
    return undefined
  const kind = descriptors.kind!.value
  const content = descriptors.content!.value
  if (typeof kind !== 'string' || !DRAFT_RESOURCE_KINDS.has(kind) ||
      !content || typeof content !== 'object' || Array.isArray(content) ||
      (rejected && typeof descriptors.draftId!.value !== 'string')) return undefined
  const contentHash = jsonHash(content)
  return contentHash ? { kind, contentHash } : undefined
}

function operationMatches(operation: AgentWorkspaceOperationRecord, ticket: AgentRunCallTicket) {
  const scope = operation.scope
  return (
    operation.operationId === `${ticket.runId}:${ticket.toolCallId}` &&
    operation.guard.operationId === operation.operationId &&
    operation.guard.runId === ticket.runId &&
    operation.binding.documentId === ticket.scope.documentId &&
    operation.binding.workspaceId === ticket.workspaceId &&
    !!scope &&
    scope.accountScope === ticket.scope.accountScope &&
    scope.documentId === ticket.scope.documentId &&
    scope.workspaceId === ticket.workspaceId &&
    scope.conversationId === ticket.scope.conversationId
  )
}

function hasNativeCheckpoint(operation: AgentWorkspaceOperationRecord): boolean {
  const result = operation.result,
    receipt = result?.checkpointReceipt
  return (
    operation.state === 'committed' &&
    !!result &&
    !!receipt &&
    receipt.durability === 'native-checkpoint' &&
    receipt.operationId === operation.operationId &&
    receipt.runId === operation.guard.runId &&
    receipt.revision === result.revision &&
    receipt.previousRevision === operation.guard.expectedRevision &&
    !!receipt.checkpointId &&
    !!receipt.adapterVersion &&
    /^[a-f0-9]{64}$/.test(receipt.nativeStateHash) &&
    /^[a-f0-9]{64}$/.test(receipt.beforeFingerprint) &&
    /^[a-f0-9]{64}$/.test(receipt.afterFingerprint) &&
    Array.isArray(receipt.components) &&
    receipt.components.length > 0 &&
    receipt.components.every((component) => typeof component === 'string' && !!component)
  )
}

function hasCompileRecoveryEvidence(
  ledger: Pick<ControlLedger, 'getControl'>,
  proof: PresentationCompileRecoveryProof,
): boolean {
  const sha = (value: string) => createHash('sha256').update(value).digest('hex')
  const hex = (value: unknown): value is string => typeof value === 'string' && /^[a-f0-9]{64}$/.test(value)
  const identity = (value: unknown): value is string => typeof value === 'string' && value.length > 0 && value.length <= 256
  const ids = (value: unknown): value is string[] => Array.isArray(value) && value.length > 0 &&
    value.length <= 300 && value.every(identity) && new Set(value).size === value.length
  const scopeMatches = (a: PresentationCompileAttempt['scope'] | undefined) => !!a &&
    a.accountScope === proof.scope.accountScope && a.documentId === proof.scope.documentId &&
    a.workspaceId === proof.scope.workspaceId && a.conversationId === proof.scope.conversationId
  type Operation = { id?: string; digest?: string; state?: string; error?: string; result?: unknown }
  type State = {
    [PRESENTATION_COMPILE_ATTEMPTS]?: Record<string, PresentationCompileAttempt>
    operations?: Record<string, Operation>
    resources?: Record<string, { resourceId?: string; rootTaskId?: string; kind?: string; sha256?: string }>
    drafts?: Record<string, PresentationDraft>
    plans?: Record<string, RegisteredPresentationPlan>
    attestations?: Record<string, PresentationAttestation>
    finalizations?: Record<string, { receiptId?: string; subject?: unknown; attestationId?: string; operationId?: string }>
    'save-receipts'?: Record<string, PresentationSaveReceipt>
  }
  const state = ledger.getControl<State>('presentation-control', 'state-v1')
  const attemptFor = (toolCallId: string) => state?.[PRESENTATION_COMPILE_ATTEMPTS]?.[`${proof.runId}:${toolCallId}`]
  const rejected = attemptFor(proof.rejected.toolCallId)
  const validAttempt = (attempt: PresentationCompileAttempt | undefined): attempt is PresentationCompileAttempt => {
    if (!attempt || attempt.version !== 1 || attempt.fresh !== true || attempt.runId !== proof.runId ||
        !identity(attempt.toolCallId) || !scopeMatches(attempt.scope) || !attempt.binding ||
        !sameBinding(attempt.binding, proof.binding) ||
        attempt.sourceResourceId !== proof.sourceResourceId || attempt.sourceHash !== proof.sourceHash ||
        attempt.promptHash !== proof.promptHash || !identity(attempt.draftId) || !identity(attempt.planId) ||
        !identity(attempt.sceneResourceId) || !hex(attempt.sceneHash) || !ids(attempt.targetSlideIds) ||
        !Number.isSafeInteger(attempt.expectedRevision) || attempt.expectedRevision < 0 ||
        !hex(attempt.operationId) || !hex(attempt.digest)) return false

    const operationId = sha(JSON.stringify([proof.runId, proof.runId, attempt.toolCallId]))
    const digest = sha(JSON.stringify(['ppt_compile_scene', {
      draftId: attempt.draftId, expectedRevision: attempt.expectedRevision,
      sceneResourceId: attempt.sceneResourceId, targetSlideIds: attempt.targetSlideIds,
    }]))
    return attempt.operationId === operationId && attempt.digest === digest
  }
  if (!validAttempt(rejected) || rejected.toolCallId !== proof.rejected.toolCallId ||
      rejected.operationId !== proof.rejected.operationId || rejected.digest !== proof.rejected.digest ||
      rejected.draftId !== proof.accepted.draftId || rejected.planId !== proof.accepted.planId) return false

  const additional = proof.accepted.additionalOperations
  if (additional !== undefined && (!Array.isArray(additional) || additional.length > 299)) return false
  const acceptedRefs = [proof.accepted, ...(additional ?? [])]
  if (acceptedRefs.some((ref) => !ref || !identity(ref.toolCallId) || !hex(ref.operationId) || !hex(ref.digest)) ||
      new Set(acceptedRefs.map((ref) => ref.toolCallId)).size !== acceptedRefs.length ||
      new Set(acceptedRefs.map((ref) => ref.operationId)).size !== acceptedRefs.length) return false

  const failed = state?.operations?.[rejected.operationId]
  const resource = state?.resources?.[rejected.sceneResourceId]
  if (!failed || failed.id !== rejected.operationId || failed.digest !== rejected.digest ||
      failed.state !== 'failed' || typeof failed.error !== 'string' || !failed.error.startsWith('REVISION_CONFLICT:') ||
      !resource || resource.resourceId !== rejected.sceneResourceId || resource.rootTaskId !== proof.runId ||
      resource.kind !== 'scene' || resource.sha256 !== rejected.sceneHash) return false

  const covered = new Set<string>()
  let lastCompiledRevision = 0
  for (const ref of acceptedRefs) {
    const accepted = attemptFor(ref.toolCallId)
    if (!validAttempt(accepted) || accepted.toolCallId === rejected.toolCallId ||
        accepted.operationId === rejected.operationId || accepted.operationId !== ref.operationId ||
        accepted.digest !== ref.digest || accepted.draftId !== rejected.draftId ||
        accepted.planId !== rejected.planId || accepted.sceneResourceId !== rejected.sceneResourceId ||
        accepted.sceneHash !== rejected.sceneHash || accepted.expectedRevision <= rejected.expectedRevision) return false
    const committed = state?.operations?.[accepted.operationId]
    const result = committed?.result as { stageOnly?: boolean; draft?: PresentationDraft; subject?: PresentationDraft['subject'] } | undefined
    if (!committed || committed.id !== accepted.operationId || committed.digest !== accepted.digest ||
        committed.state !== 'committed' || result?.stageOnly !== true ||
        result.draft?.draftId !== accepted.draftId || result.draft.rootTaskId !== proof.runId ||
        result.draft.planId !== accepted.planId || result.draft.revision !== accepted.expectedRevision + 1 ||
        result.subject?.draftId !== accepted.draftId || result.subject.draftRevision !== result.draft.revision ||
        result.subject.sceneHash !== accepted.sceneHash || !isDeepStrictEqual(result.draft.subject, result.subject) ||
        !ids(result.draft.compiledSlideIds) ||
        accepted.targetSlideIds.some((id) => !result.draft!.compiledSlideIds.includes(id))) return false
    for (const id of accepted.targetSlideIds) covered.add(id)
    lastCompiledRevision = Math.max(lastCompiledRevision, result.draft.revision)
  }
  if (rejected.targetSlideIds.some((id) => !covered.has(id))) return false

  const completed = proof.completed
  const draft = state?.drafts?.[rejected.draftId]
  const plan = state?.plans?.[rejected.planId]
  const attestation = state?.attestations?.[completed.attestationId]
  const finalization = state?.finalizations?.[completed.readyReceiptId]
  const save = state?.['save-receipts']?.[completed.saveReceiptId]
  if (!draft || !plan || draft.rootTaskId !== proof.runId || draft.planId !== rejected.planId ||
      draft.draftId !== completed.draftId || draft.state !== 'ready' || draft.revision !== completed.draftRevision ||
      draft.revision < lastCompiledRevision || draft.readyReceiptId !== completed.readyReceiptId ||

      (draft.mode === 'modify' && proof.binding.kind === 'slides' &&
        draft.targetWorkspaceId !== proof.binding.workspaceId) || !draft.subject ||
      plan.rootTaskId !== proof.runId || plan.planId !== rejected.planId ||
      !ids(plan.orderedSlideIds) || !ids(draft.orderedSlideIds) ||
      !isDeepStrictEqual(plan.orderedSlideIds, draft.orderedSlideIds) ||
      !ids(draft.compiledSlideIds) || plan.orderedSlideIds.some((id) => !draft.compiledSlideIds.includes(id)) ||
      !attestation || attestation.attestationId !== completed.attestationId || attestation.issuedBy !== 'host-verifier' ||
      attestation.status !== 'passed' || attestation.scope?.kind !== 'deck' ||
      !isDeepStrictEqual(attestation.subject, draft.subject) ||
      !isDeepStrictEqual(attestation.coveredSlideIds, plan.orderedSlideIds) ||
      !Array.isArray(attestation.unresolvedRequirementIds) || attestation.unresolvedRequirementIds.length !== 0 ||
      !Array.isArray(plan.policy?.requiredCheckIds) ||
      !isDeepStrictEqual(attestation.requiredCheckIds, plan.policy.requiredCheckIds) ||
      !Array.isArray(attestation.checks) || plan.policy.requiredCheckIds.some((id) =>
        !attestation.checks.some((check) => check.id === id && check.status === 'passed' &&
          Array.isArray(check.coveredSlideIds) && plan.orderedSlideIds.every((slideId) => check.coveredSlideIds.includes(slideId)))) ||
      !finalization || finalization.receiptId !== completed.readyReceiptId ||
      finalization.attestationId !== completed.attestationId || !isDeepStrictEqual(finalization.subject, draft.subject) ||
      !identity(finalization.operationId) || !save || save.saveId !== completed.saveReceiptId ||
      save.draftId !== draft.draftId || save.workspaceId !== draft.targetWorkspaceId ||
      save.savedDraftRevision !== draft.revision || save.savedDraftRevision !== completed.savedDraftRevision ||
      save.reopenedSuccessfully !== true || save.stillDirty !== false || !hex(save.fileHash) ||
      !identity(save.operationKey) || !identity(save.destinationResourceId)) return false
  const finalized = state?.operations?.[finalization.operationId]
  const savedId = sha(JSON.stringify([proof.runId, proof.runId, save.operationKey]))
  const saved = state?.operations?.[savedId]
  const finalizedDigest = sha(JSON.stringify(['ppt_finalize', {
    attestationId: completed.attestationId, draftId: draft.draftId, expectedRevision: draft.revision,
  }]))
  const saveDigest = sha(JSON.stringify(['office_save', {
    destinationResourceId: save.destinationResourceId, draftId: draft.draftId, expectedRevision: draft.revision,
  }]))
  if (!finalized || finalized.id !== finalization.operationId || finalized.state !== 'committed' ||
      finalized.digest !== finalizedDigest || (finalized.result as { receiptId?: string } | undefined)?.receiptId !== completed.readyReceiptId ||
      !saved || saved.id !== savedId || saved.state !== 'committed' || saved.digest !== saveDigest ||
      !isDeepStrictEqual(saved.result, save)) return false
  const source = ledger.getControl<{
    runId?: string; scope?: PresentationCompileAttempt['scope']; sourceResourceId?: string
    sourceHash?: string; promptHash?: string; prompt?: string; destinationResourceId?: string
    source?: { text?: string; binding?: AgentWorkspaceBinding; targetBinding?: AgentWorkspaceBinding }
  }>('presentation-sources', proof.runId)
  const sourceBinding = source?.source?.targetBinding ?? source?.source?.binding
  return !!source && source.runId === proof.runId && scopeMatches(source.scope) && !!sourceBinding &&
    sameBinding(sourceBinding, proof.binding) && source.sourceResourceId === proof.sourceResourceId &&
    source.sourceHash === proof.sourceHash && source.promptHash === proof.promptHash &&
    typeof source.source?.text === 'string' && sha(source.source.text) === proof.sourceHash &&
    typeof source.prompt === 'string' && sha(source.prompt) === proof.promptHash &&
    source.destinationResourceId === save.destinationResourceId
}

function hasSaveRecoveryEvidence(
  ledger: Pick<ControlLedger, 'getControl'>,
  proof: PresentationSaveRecoveryProof,
): boolean {
  const sha = (value: string | Uint8Array) => createHash('sha256').update(value).digest('hex')
  const hex = (value: unknown): value is string => typeof value === 'string' && /^[a-f0-9]{64}$/.test(value)
  const identity = (value: unknown): value is string => typeof value === 'string' && value.length > 0 && value.length <= 256
  const ids = (value: unknown): value is string[] => Array.isArray(value) && value.length > 0 &&
    value.length <= 300 && value.every(identity) && new Set(value).size === value.length
  const scopeMatches = (scope: PresentationSaveRevisionRejection['scope'] | undefined) => !!scope &&
    scope.accountScope === proof.scope.accountScope && scope.documentId === proof.scope.documentId &&
    scope.workspaceId === proof.scope.workspaceId && scope.conversationId === proof.scope.conversationId
  const rejected = ledger.getControl<PresentationSaveRevisionRejection>(
    PRESENTATION_SAVE_REVISION_REJECTIONS, `${proof.runId}:${proof.rejected.toolCallId}`,
  )
  if (!rejected || rejected.version !== 1 || rejected.runId !== proof.runId ||
      rejected.toolCallId !== proof.rejected.toolCallId || rejected.code !== 'REVISION_CONFLICT' ||
      rejected.phase !== 'save-target-revision' || rejected.effect !== 'none' ||
      !scopeMatches(rejected.scope) || !rejected.binding || !sameBinding(rejected.binding, proof.binding) ||
      rejected.sourceResourceId !== proof.sourceResourceId || rejected.sourceHash !== proof.sourceHash ||
      rejected.promptHash !== proof.promptHash || !identity(rejected.workspaceId) ||
      !identity(rejected.destinationResourceId) || !identity(rejected.draftId) || !identity(rejected.planId) ||
      !identity(rejected.expectedRevision) || !identity(rejected.actualRevision) ||
      rejected.expectedRevision === rejected.actualRevision ||
      !Number.isSafeInteger(rejected.draftRevision) || rejected.draftRevision < 0 ||
      rejected.draftId !== proof.accepted.draftId || rejected.planId !== proof.accepted.planId ||
      rejected.operationId !== proof.rejected.operationId || rejected.digest !== proof.rejected.digest ||
      rejected.operationId !== sha(JSON.stringify([proof.runId, proof.runId, rejected.toolCallId])) ||
      rejected.digest !== sha(JSON.stringify(['office_save', {
        destinationResourceId: rejected.destinationResourceId, draftId: rejected.draftId,
        expectedRevision: rejected.draftRevision,
      }]))) return false

  type Operation = { id?: string; digest?: string; state?: string; result?: unknown }
  const state = ledger.getControl<{
    operations?: Record<string, Operation>
    drafts?: Record<string, PresentationDraft>
    plans?: Record<string, RegisteredPresentationPlan>
    attestations?: Record<string, PresentationAttestation>
    finalizations?: Record<string, { receiptId?: string; subject?: unknown; attestationId?: string; operationId?: string }>
    'save-receipts'?: Record<string, PresentationSaveReceipt>
  }>('presentation-control', 'state-v1')
  const completed = proof.completed
  const draft = state?.drafts?.[rejected.draftId]
  const plan = state?.plans?.[rejected.planId]
  const attestation = state?.attestations?.[completed.attestationId]
  const finalization = state?.finalizations?.[completed.readyReceiptId]
  const save = state?.['save-receipts']?.[completed.saveReceiptId]
  if (state?.operations?.[rejected.operationId] ||
      !draft || !plan || draft.rootTaskId !== proof.runId || draft.draftId !== completed.draftId ||
      draft.planId !== rejected.planId || draft.state !== 'ready' || draft.revision !== completed.draftRevision ||
      draft.revision < rejected.draftRevision || draft.targetWorkspaceId !== rejected.workspaceId ||
      draft.readyReceiptId !== completed.readyReceiptId || !draft.subject ||
      plan.rootTaskId !== proof.runId || plan.planId !== rejected.planId ||
      !ids(plan.orderedSlideIds) || !ids(draft.orderedSlideIds) ||
      !isDeepStrictEqual(plan.orderedSlideIds, draft.orderedSlideIds) ||
      !ids(draft.compiledSlideIds) || plan.orderedSlideIds.some((id) => !draft.compiledSlideIds.includes(id)) ||
      !attestation || attestation.attestationId !== completed.attestationId || attestation.issuedBy !== 'host-verifier' ||
      attestation.status !== 'passed' || attestation.scope?.kind !== 'deck' ||
      !isDeepStrictEqual(attestation.subject, draft.subject) ||
      !isDeepStrictEqual(attestation.coveredSlideIds, plan.orderedSlideIds) ||
      !Array.isArray(attestation.unresolvedRequirementIds) || attestation.unresolvedRequirementIds.length !== 0 ||
      !ids(plan.policy?.requiredCheckIds) ||
      !isDeepStrictEqual(attestation.requiredCheckIds, plan.policy.requiredCheckIds) ||
      !Array.isArray(attestation.checks) || plan.policy.requiredCheckIds.some((id) =>
        !attestation.checks.some((check) => check.id === id && check.status === 'passed' &&
          Array.isArray(check.coveredSlideIds) && plan.orderedSlideIds.every((slideId) => check.coveredSlideIds.includes(slideId)))) ||
      !finalization || finalization.receiptId !== completed.readyReceiptId ||
      finalization.attestationId !== completed.attestationId || !isDeepStrictEqual(finalization.subject, draft.subject) ||
      !identity(finalization.operationId) || !save || save.saveId !== completed.saveReceiptId ||
      save.draftId !== draft.draftId || save.workspaceId !== rejected.workspaceId ||
      save.destinationResourceId !== rejected.destinationResourceId ||
      save.savedDraftRevision !== draft.revision || save.savedDraftRevision !== completed.savedDraftRevision ||
      save.reopenedSuccessfully !== true || save.stillDirty !== false || !hex(save.fileHash) ||
      save.operationKey !== proof.accepted.toolCallId || save.operationKey === rejected.toolCallId) return false
  const finalized = state?.operations?.[finalization.operationId]
  const savedId = sha(JSON.stringify([proof.runId, proof.runId, save.operationKey]))
  const saved = state?.operations?.[savedId]
  const finalizedDigest = sha(JSON.stringify(['ppt_finalize', {
    attestationId: completed.attestationId, draftId: draft.draftId, expectedRevision: draft.revision,
  }]))
  const saveDigest = sha(JSON.stringify(['office_save', {
    destinationResourceId: save.destinationResourceId, draftId: draft.draftId, expectedRevision: draft.revision,
  }]))
  if (!finalized || finalized.id !== finalization.operationId || finalized.state !== 'committed' ||
      finalized.digest !== finalizedDigest || (finalized.result as { receiptId?: string } | undefined)?.receiptId !== completed.readyReceiptId ||
      !saved || saved.id !== savedId || savedId !== proof.accepted.operationId || saved.state !== 'committed' ||
      saved.digest !== saveDigest || saveDigest !== proof.accepted.digest || !isDeepStrictEqual(saved.result, save)) return false
  const source = ledger.getControl<{
    runId?: string; scope?: PresentationSaveRevisionRejection['scope']; sourceResourceId?: string
    sourceHash?: string; promptHash?: string; prompt?: string; destinationResourceId?: string; destinationPath?: string
    source?: { text?: string; binding?: AgentWorkspaceBinding; targetBinding?: AgentWorkspaceBinding }
  }>('presentation-sources', proof.runId)
  const sourceBinding = source?.source?.targetBinding ?? source?.source?.binding
  const validSource = !!source && source.runId === proof.runId && scopeMatches(source.scope) && !!sourceBinding &&
    sameBinding(sourceBinding, proof.binding) && source.sourceResourceId === proof.sourceResourceId &&
    source.sourceHash === proof.sourceHash && source.promptHash === proof.promptHash &&
    typeof source.source?.text === 'string' && sha(source.source.text) === proof.sourceHash &&
    typeof source.prompt === 'string' && sha(source.prompt) === proof.promptHash &&
    source.destinationResourceId === rejected.destinationResourceId
  if (!validSource || !source?.destinationPath) return false
  try {
    return sha(readFileSync(source.destinationPath)) === save.fileHash
  } catch {
    return false
  }
}

const presentationResourceOperationId = (ticket: CallIdentity) =>
  createHash('sha256')
    .update(JSON.stringify([ticket.runId, ticket.runId, ticket.toolCallId]))
    .digest('hex')

export function writeResultFailure(result: unknown): string | undefined {
  const reasons = new Set<string>()
  let failed = false
  const summarize = (value: unknown, nested = false): string | undefined => {
    if (typeof value === 'string') return value.trim().slice(0, 400) || undefined
    if (!value || typeof value !== 'object') return undefined
    const fields = value as Record<string, unknown>
    return [fields.code, nested || typeof fields.error === 'string' ? fields.error : summarize(fields.error, true),
      fields.message, fields.reason, fields.detail]
      .filter((item): item is string => typeof item === 'string' && !!item.trim())
      .map((item) => item.slice(0, 400)).join(': ') || undefined
  }
  const inspect = (value: unknown, depth: number): void => {
    if (depth > 4) return
    if (typeof value === 'string' && value.trimStart().startsWith('{')) {
      try { inspect(JSON.parse(value), depth + 1) } catch {   }
      return
    }
    if (!value || typeof value !== 'object' || Array.isArray(value)) return
    const fields = value as Record<string, unknown>
    const failedLists = (['failedOps', 'errors'] as const)
      .filter((key) => Array.isArray(fields[key]) && fields[key].length > 0)
    if (fields.isError === true || fields.ok === false || failedLists.length) {
      failed = true
      const detail = summarize(fields)
      if (detail) reasons.add(detail)
      for (const key of failedLists) {
        const items = fields[key] as unknown[]
        const details = items.slice(0, 3).map((item) => summarize(item)).filter(Boolean).join('; ')
        reasons.add(`${key} (${items.length})${details ? `: ${details}` : ''}`)
      }
      if (typeof fields.output === 'string' && !fields.output.trimStart().startsWith('{')) {
        const output = summarize(fields.output)
        if (output) reasons.add(output)
      }
    }
    for (const key of ['output', 'structuredContent', 'payload', 'value']) inspect(fields[key], depth + 1)
    if (Array.isArray(fields.content)) {
      for (const item of fields.content) {
        if (item?.type === 'text') {
          inspect(item.text, depth + 1)
          if (fields.isError === true && typeof item.text === 'string' && !item.text.trimStart().startsWith('{')) {
            const detail = summarize(item.text)
            if (detail) reasons.add(detail)
          }
        }
      }
    }
  }
  inspect(result, 0)
  return failed ? ([...reasons].join('; ') || 'The tool reported a failed write') : undefined
}

const documentRecoveryCodes = new Set([
  'DATA_INVALID', 'INVALID_ARGUMENT', 'REVISION_CONFLICT', 'CAPABILITY_UNSUPPORTED',
])

export function isDocumentRecoveryBlocker(code: string): boolean {
  return /DENIED|FORBIDDEN|UNAUTHORIZED|CANCEL|ABORT|INTERRUPT|AUTHENTICAT|CREDENTIAL|API[_ -]?KEY|MODEL_|PROVIDER_|REVOKED|COMMIT_OUTCOME_UNKNOWN|BUDGET_EXCEEDED|EACCES|EPERM|HTTP[_ -]?40[13]/i.test(code)
}

export function createAgentRunFailures(ledger: Pick<ControlLedger, 'getControl' | 'putControl'>) {
  const load = (runId: string): FailureAudit => {
    const audit = ledger.getControl<FailureAudit>('run-failure-audit', runId)
    if (audit) return audit
    const previous = ledger.getControl<CheckSummary>('run-checks', runId)
    return {
      version: 2,
      sequence: 0,
      unknown: previous?.unknown === true,
      legacyFailures: [...(previous?.failures ?? [])],
      calls: [],
      failures: [],
      nativeReads: [],
    }
  }
  const summarize = (audit: FailureAudit) => ({
    unknown: audit.unknown,
    failures: [
      ...audit.legacyFailures,
      ...audit.failures
        .filter((failure) => !failure.resolvedBy && !failure.resolvedByPresentation)
        .map((failure) => failure.code),
    ],
  })
  const persist = (runId: string, audit: FailureAudit) => {

    ledger.putControl('run-failure-audit', runId, audit)
    ledger.putControl('run-checks', runId, summarize(audit))
  }
  const checkedTicket = (audit: FailureAudit, ticket: AgentRunCallTicket) => {
    const issued = audit.calls.find((call) => call.beginSequence === ticket.beginSequence)
    if (!issued || issued.toolCallId !== ticket.toolCallId || !sameScope(issued, ticket))
      throw new Error('CAPABILITY_DENIED: failure accounting requires a host-issued call ticket')
    return issued
  }
  const operationFor = (ticket: AgentRunCallTicket) => {
    const operation = ledger.getControl<AgentWorkspaceOperationRecord>(
      'workspace-operations',
      `${ticket.runId}:${ticket.toolCallId}`,
    )
    return operation && operationMatches(operation, ticket) ? operation : undefined
  }
  const presentationCandidates = (audit: FailureAudit): PresentationFailureCandidate[] =>
    audit.failures.flatMap<PresentationFailureCandidate>((failure) => {
      const ticket = failure.ticket,
        binding = ticket.binding
      if (
        failure.resolvedBy ||
        failure.resolvedByPresentation ||
        !binding ||
        binding.documentId !== ticket.scope.documentId ||
        binding.workspaceId !== ticket.workspaceId ||
        !Number.isSafeInteger(binding.hostEpoch) ||
        binding.hostEpoch < 1
      )
        return []
      const identity = {
        runId: ticket.runId,
        toolCallId: ticket.toolCallId,
        beginSequence: ticket.beginSequence,
        failureSequence: failure.sequence,
        scope: { ...ticket.scope, workspaceId: ticket.workspaceId },
        binding: { ...binding },
      }
      if (
        (failure.code === 'SOURCE_UNVERIFIED' || failure.code === 'DATA_INVALID') &&
        ticket.toolName === 'ppt_register_plan'
      )
        return [{ ...identity, authority: 'presentation-plan-grounding', code: failure.code }]
      if (
        (failure.code === 'INVALID_ARGUMENT' || failure.code === 'TARGET_REQUIRED') &&
        ticket.toolName === 'ppt_create_draft'
      )
        return [
          {
            ...identity,
            authority: 'presentation-draft-admission',
            code: failure.code,
            toolName: 'ppt_create_draft',
          },
        ]
      if (failure.code === 'INVALID_ATTESTATION' && ticket.toolName === 'ppt_publish_draft')
        return [
          {
            ...identity,
            authority: 'presentation-publish-admission',
            code: failure.code,
            toolName: 'ppt_publish_draft',
          },
        ]
      if (
        (failure.code === 'UNKNOWN_RESOURCE' && ticket.toolName === 'ppt_prepare_native_sample') ||
        (failure.code === 'SAMPLE_REQUIRED' && ticket.toolName === 'ppt_review_native_sample')
      )
        return [{ ...identity, authority: 'presentation-native-sample-admission',
          code: failure.code, toolName: ticket.toolName }]
      if (failure.code === 'REVISION_CONFLICT' && ticket.toolName === 'ppt_compile_scene')
        return [{ ...identity, authority: 'presentation-compile-revision',
          code: 'REVISION_CONFLICT', toolName: 'ppt_compile_scene' }]
      if (failure.code === 'REVISION_CONFLICT' && ticket.toolName === 'office_save')
        return [{ ...identity, authority: 'presentation-save-revision',
          code: 'REVISION_CONFLICT', toolName: 'office_save' }]
      if (
        isImage2PptAdmissionFailureCode(failure.code) &&
        ticket.toolName !== undefined &&
        isImage2PptAdmissionToolName(ticket.toolName)
      )
        return [
          {
            ...identity,
            authority: 'presentation-image2ppt-admission',
            code: failure.code,
            toolName: ticket.toolName,
          },
        ]
      return []
    })

  return {

    beginCall(
      identity: CallIdentity,
      binding?: AgentWorkspaceBinding,
      toolName?: string,
    ): AgentRunCallTicket {
      const audit = load(identity.runId)
      const presentationState = toolName === 'draft_put_json'
        ? ledger.getControl<{ operations?: Record<string, unknown> }>('presentation-control', 'state-v1')
        : undefined
      const ticket: AgentRunCallTicket = {
        runId: identity.runId,
        toolCallId: identity.toolCallId,
        workspaceId: identity.workspaceId,
        scope: { ...identity.scope },
        beginSequence: ++audit.sequence,
        newNativeOperation:
          !audit.calls.some((call) => call.toolCallId === identity.toolCallId) &&
          ledger.getControl('workspace-operations', `${identity.runId}:${identity.toolCallId}`) ===
            undefined,
        ...(toolName === 'draft_put_json'
          ? { newPresentationOperation: !audit.calls.some((call) => call.toolCallId === identity.toolCallId) &&
              presentationState?.operations?.[presentationResourceOperationId(identity)] === undefined }
          : {}),
        ...(binding ? { binding: { ...binding } } : {}),
        ...(toolName ? { toolName } : {}),
      }
      audit.calls.push(ticket)
      persist(identity.runId, audit)
      return structuredClone(ticket)
    },

    recordFailure(ticket: AgentRunCallTicket, code: string, writeError?: string, returnedFailure = false): boolean {
      const audit = load(ticket.runId),
        issued = checkedTicket(audit, ticket)
      const previous = audit.failures.find((failure) => failure.ticket.beginSequence === issued.beginSequence)
      if (previous) return !!previous.rejected
      const operation = operationFor(issued)
      const recoverableNative =
        code === 'REVISION_CONFLICT' || code === 'DATA_INVALID' || code === 'INVALID_ARGUMENT'
      const reportedResult = operation?.result?.value as { mutated?: unknown } | undefined
      const reportedFailure = writeResultFailure(reportedResult) !== undefined
      const receipt = operation?.result?.checkpointReceipt

      const verifiedNoOp = reportedFailure && reportedResult?.mutated === false &&
        !!operation && hasNativeCheckpoint(operation) &&
        receipt?.beforeFingerprint === receipt?.afterFingerprint
      const rejected =
        recoverableNative && operation && (
          (operation.state === 'rejected' && operation.error?.split(':')[0] === code) ||
          (code === 'DATA_INVALID' && verifiedNoOp)
        )
          ? {
              operationId: operation.operationId,
              canonical: operation.canonical,
              binding: operation.binding,
              guard: operation.guard,
              scope: operation.scope,
            }
          : undefined
      audit.unknown ||= code === 'COMMIT_OUTCOME_UNKNOWN' || ((reportedFailure || returnedFailure) && !verifiedNoOp)
      const documentRecoveryReason = writeError && documentRecoveryCodes.has(code)
        ? writeError
            .replace(/Bearer\s+[^\s"'<>]+/gi, 'Bearer [redacted]')
            .replace(/((?:api[_ -]?key|token|password)\s*[:=]\s*)[^\s,"'<>]+/gi, '$1[redacted]')
            .replace(/\s+/g, ' ')
            .slice(0, 400)
        : undefined
      audit.failures.push({
        code,
        ...(documentRecoveryReason ? { documentRecoveryReason } : {}),
        ticket: issued,
        sequence: ++audit.sequence,
        ...(rejected ? { rejected } : {}),
      })
      persist(ticket.runId, audit)
      return verifiedNoOp
    },

    recordDraftResourceRejection(ticket: AgentRunCallTicket, input: unknown): void {
      const audit = load(ticket.runId)
      const issued = checkedTicket(audit, ticket)
      const failure = audit.failures.find((item) => item.ticket.beginSequence === issued.beginSequence)
      if (!failure || failure.code !== 'INVALID_ARGUMENT' || issued.toolName !== 'draft_put_json' ||
          !issued.binding || issued.binding.documentId !== issued.scope.documentId ||
          issued.binding.workspaceId !== issued.workspaceId) return
      const fingerprint = draftResourceInput(input, true)
      if (!fingerprint) return
      failure.draftResourceRejection = fingerprint
      persist(ticket.runId, audit)
    },

    recordDraftResourceSuccess(ticket: AgentRunCallTicket, input: unknown, result: unknown): void {
      const audit = load(ticket.runId)
      const issued = checkedTicket(audit, ticket)
      if (issued.toolName !== 'draft_put_json' || issued.newPresentationOperation !== true || !issued.binding ||
          !audit.failures.some((failure) => !failure.resolvedBy && !failure.resolvedByPresentation &&
            failure.draftResourceRejection)) return
      const fingerprint = draftResourceInput(input, false)
      if (!fingerprint || !result || typeof result !== 'object' || Array.isArray(result)) return
      const receipt = result as { resourceId?: unknown; sha256?: unknown; provisional?: unknown }
      if (typeof receipt.resourceId !== 'string' || !receipt.resourceId ||
          receipt.sha256 !== fingerprint.contentHash || receipt.provisional !== true) return
      type ResourceState = {
        operations?: Record<string, { id?: string; digest?: string; state?: string; result?: unknown }>
        resources?: Record<string, { resourceId?: string; taskId?: string; rootTaskId?: string;
          kind?: string; sha256?: string; content?: unknown }>
      }
      const state = ledger.getControl<ResourceState>('presentation-control', 'state-v1')
      const operationId = presentationResourceOperationId(issued)
      const operation = state?.operations?.[operationId]
      const resource = state?.resources?.[receipt.resourceId]
      const operationResult = operation?.result as typeof receipt | undefined
      if (!resource || resource.resourceId !== receipt.resourceId || resource.taskId !== issued.runId ||
          resource.rootTaskId !== issued.runId || resource.kind !== fingerprint.kind ||
          resource.sha256 !== fingerprint.contentHash || jsonHash(resource.content) !== fingerprint.contentHash ||
          !operation || operation.id !== operationId || operation.state !== 'committed' ||
          operation.digest !== jsonHash(['draft_put_json', { kind: fingerprint.kind, content: resource.content }]) ||
          !operationResult || operationResult.resourceId !== receipt.resourceId ||
          operationResult.sha256 !== fingerprint.contentHash || operationResult.provisional !== true ||
          audit.failures.some((failure) => failure.resolvedBy?.operationId === operationId)) return
      const failure = [...audit.failures].reverse().find((item) =>
        !item.resolvedBy && !item.resolvedByPresentation && item.draftResourceRejection &&
        item.draftResourceRejection.kind === fingerprint.kind &&
        item.draftResourceRejection.contentHash === fingerprint.contentHash &&
        item.ticket.toolName === issued.toolName && issued.beginSequence > item.sequence &&
        item.ticket.toolCallId !== issued.toolCallId && sameScope(item.ticket, issued) &&
        !!item.ticket.binding && sameBinding(item.ticket.binding, issued.binding!))
      if (!failure) return
      failure.resolvedBy = { operationId, sequence: ++audit.sequence }
      persist(ticket.runId, audit)
    },

    recordNativeRead(ticket: AgentRunCallTicket, binding: AgentWorkspaceBinding): void {
      const audit = load(ticket.runId),
        issued = checkedTicket(audit, ticket)
      if (
        binding.documentId !== issued.scope.documentId ||
        binding.workspaceId !== issued.workspaceId ||
        audit.nativeReads.some((read) => read.ticket.beginSequence === issued.beginSequence)
      )
        return
      audit.nativeReads.push({
        ticket: issued,
        binding: { ...binding },
        sequence: ++audit.sequence,
      })
      persist(ticket.runId, audit)
    },

    recordNativeSuccess(ticket: AgentRunCallTicket): void {
      const audit = load(ticket.runId),
        issued = checkedTicket(audit, ticket),
        operation = operationFor(issued)

      if (issued.newNativeOperation !== true || !operation || !hasNativeCheckpoint(operation))
        return
      for (const failure of audit.failures) {
        const rejected = failure.rejected
        if (
          failure.resolvedBy ||
          !rejected ||
          !sameScope(failure.ticket, issued) ||
          failure.ticket.toolCallId === issued.toolCallId ||
          rejected.operationId === operation.operationId ||
          !sameBinding(rejected.binding, operation.binding) ||
          rejected.guard.leaseId !== operation.guard.leaseId ||
          rejected.guard.writeEpoch !== operation.guard.writeEpoch
        )
          continue
        if (failure.code === 'REVISION_CONFLICT') {
          if (!sameRetryTarget(rejected.canonical, operation.canonical, true)) continue
          const read = audit.nativeReads.find(
            (candidate) =>
              sameScope(candidate.ticket, issued) &&
              sameBinding(candidate.binding, operation.binding) &&
              candidate.ticket.toolCallId !== issued.toolCallId &&
              candidate.ticket.toolCallId !== failure.ticket.toolCallId &&
              candidate.ticket.beginSequence > failure.sequence &&
              candidate.sequence < issued.beginSequence,
          )
          if (!read) continue
          failure.resolvedBy = {
            operationId: operation.operationId,
            readToolCallId: read.ticket.toolCallId,
            sequence: ++audit.sequence,
          }
          continue
        }

        if (failure.code === 'DATA_INVALID' || failure.code === 'INVALID_ARGUMENT') {
          const prior = operationFor(failure.ticket)
          const corrected = operation.result?.checkpointReceipt
          if (prior?.state === 'committed' && corrected?.beforeFingerprint === corrected?.afterFingerprint)
            continue
          if (
            !failure.ticket.toolName ||
            !sameRetryTarget(rejected.canonical, operation.canonical, false) ||
            issued.beginSequence <= failure.sequence
          )
            continue
          failure.resolvedBy = {
            operationId: operation.operationId,
            sequence: ++audit.sequence,
          }
        }
      }
      persist(ticket.runId, audit)
    },

    presentationFailures(runId: string): PresentationFailureCandidate[] {
      return presentationCandidates(load(runId))
    },

    recordPresentationResolutions(runId: string, proofIds: readonly string[]): void {
      const audit = load(runId)
      const candidates = presentationCandidates(audit)
      const isDraftCompleted = (
        completed: unknown,
        planId: string,
      ): completed is PresentationDraftCompleted => {
        if (!completed || typeof completed !== 'object' || 'mode' in completed) return false
        const draft = completed as Partial<PresentationDraftCompleted>
        return (
          draft.planId === planId &&
          !!draft.draftId &&
          !!draft.readyReceiptId &&
          !!draft.attestationId &&
          !!draft.saveReceiptId &&
          Number.isSafeInteger(draft.draftRevision) &&
          (draft.draftRevision ?? 0) >= 1 &&
          draft.savedDraftRevision === draft.draftRevision &&
          draft.reopenedSuccessfully === true
        )
      }
      const isImage2PptCompleted = (
        completed: unknown,
        planId: string,
        scope: { accountScope: string; documentId: string; workspaceId: string; conversationId: string },
      ): completed is PresentationImage2PptCompleted => {
        if (!completed || typeof completed !== 'object') return false
        const image2ppt = completed as Partial<PresentationImage2PptCompleted>
        if (
          image2ppt.mode !== 'image2ppt' ||
          image2ppt.planId !== planId ||
          !image2ppt.image2pptRunId ||
          !image2ppt.approvedRevision ||
          typeof image2ppt.ledgerSha256 !== 'string' ||
          !/^[a-f0-9]{64}$/.test(image2ppt.ledgerSha256) ||
          !image2ppt.targetRevision ||
          typeof image2ppt.fileSha256 !== 'string' ||
          !/^[a-f0-9]{64}$/.test(image2ppt.fileSha256) ||
          image2ppt.reopenedSuccessfully !== true
        )
          return false
        type Image2PptPublicationLedgerRecord = {
          runId?: string
          planId?: string
          image2pptRunId?: string
          approvedRevision?: string
          scope?: {
            accountScope?: string
            documentId?: string
            workspaceId?: string
            conversationId?: string
          }
          receipt?: {
            state?: string
            reopenedSuccessfully?: boolean
            ledgerSha256?: string
            targetRevision?: string
            fileSha256?: string
          }
        }

        const record =
          ledger.getControl<{
            'image2ppt-publications'?: Record<string, Image2PptPublicationLedgerRecord>
          }>('presentation-control', 'state-v1')?.['image2ppt-publications']?.[runId] ??
          ledger.getControl<Image2PptPublicationLedgerRecord>('image2ppt-publications', runId)
        return (
          !!record &&
          record.runId === runId &&
          record.planId === image2ppt.planId &&
          record.image2pptRunId === image2ppt.image2pptRunId &&
          record.approvedRevision === image2ppt.approvedRevision &&
          record.scope?.accountScope === scope.accountScope &&
          record.scope?.documentId === scope.documentId &&
          record.scope?.workspaceId === scope.workspaceId &&
          record.scope?.conversationId === scope.conversationId &&
          record.receipt?.state === 'saved' &&
          record.receipt.reopenedSuccessfully === true &&
          record.receipt.ledgerSha256 === image2ppt.ledgerSha256 &&
          record.receipt.targetRevision === image2ppt.targetRevision &&
          record.receipt.fileSha256 === image2ppt.fileSha256
        )
      }
      for (const proofId of proofIds) {
        for (const [bucket, authority] of [
          [PRESENTATION_PLAN_RECOVERY_PROOFS, 'presentation-plan-grounding'],
          [PRESENTATION_DRAFT_RECOVERY_PROOFS, 'presentation-draft-admission'],
          [PRESENTATION_PUBLISH_RECOVERY_PROOFS, 'presentation-publish-admission'],
          [PRESENTATION_IMAGE2PPT_RECOVERY_PROOFS, 'presentation-image2ppt-admission'],
          [PRESENTATION_NATIVE_SAMPLE_RECOVERY_PROOFS, 'presentation-native-sample-admission'],
          [PRESENTATION_COMPILE_RECOVERY_PROOFS, 'presentation-compile-revision'],
          [PRESENTATION_SAVE_RECOVERY_PROOFS, 'presentation-save-revision'],
        ] as const) {
          const proof = ledger.getControl<PresentationRecoveryProof>(bucket, proofId)
          if (
            !proof ||
            proof.schemaVersion !== 1 ||
            proof.authority !== authority ||
            proof.runId !== runId ||
            proof.taskId !== runId ||
            proof.rootTaskId !== runId ||
            !proof.scope ||
            !proof.binding ||
            !proof.rejected ||
            !proof.accepted ||
            !proof.completed ||
            proof.authorizationBindingId !==
              `${proof.binding.workspaceId}:${proof.binding.hostEpoch}` ||
            proof.rejected.effect !== 'none' ||
            !proof.sourceResourceId ||
            !/^[a-f0-9]{64}$/.test(proof.sourceHash) ||
            !/^[a-f0-9]{64}$/.test(proof.promptHash) ||
            !proof.accepted.planId
          )
            continue
          if (proof.authority === 'presentation-image2ppt-admission') {
            if (
              proof.rejected.phase !== 'image2ppt-admission' ||
              !isImage2PptAdmissionFailureCode(proof.rejected.code) ||
              !isImage2PptAdmissionToolName(proof.rejected.toolName) ||
              !proof.accepted.image2pptRunId ||
              !proof.accepted.approvedRevision ||
              !isImage2PptCompleted(proof.completed, proof.accepted.planId, proof.scope) ||
              proof.completed.image2pptRunId !== proof.accepted.image2pptRunId ||
              proof.completed.approvedRevision !== proof.accepted.approvedRevision
            )
              continue
            const candidate = candidates.find(
              (failure) =>
                failure.authority === 'presentation-image2ppt-admission' &&
                failure.toolCallId === proof.rejected.toolCallId &&
                failure.toolName === proof.rejected.toolName &&
                failure.beginSequence === proof.rejected.beginSequence &&
                failure.failureSequence === proof.rejected.failureSequence &&
                failure.code === proof.rejected.code &&
                sameBinding(failure.binding, proof.binding) &&
                failure.scope.accountScope === proof.scope.accountScope &&
                failure.scope.documentId === proof.scope.documentId &&
                failure.scope.workspaceId === proof.scope.workspaceId &&
                failure.scope.conversationId === proof.scope.conversationId,
            )
            const accepted = audit.calls.find(
              (call) => call.toolCallId === proof.accepted.toolCallId,
            )
            if (
              !candidate ||
              !accepted ||
              accepted.newNativeOperation !== true ||
              accepted.beginSequence <= candidate.failureSequence ||
              accepted.toolName !== 'image2ppt_control' ||
              !accepted.binding ||
              !sameBinding(accepted.binding, candidate.binding) ||
              !sameScope(accepted, {
                runId,
                toolCallId: candidate.toolCallId,
                workspaceId: candidate.scope.workspaceId,
                scope: candidate.scope,
              })
            )
              continue
            const failure = audit.failures.find(
              (record) => record.sequence === candidate.failureSequence,
            )!
            if (failure.resolvedByPresentation) continue
            failure.resolvedByPresentation = {
              authority: proof.authority,
              proofId,
              operationId: `${proof.accepted.image2pptRunId}:${proof.accepted.toolCallId}`,
              toolCallId: proof.accepted.toolCallId,
              sequence: ++audit.sequence,
            }
            continue
          }
          if (proof.authority === 'presentation-native-sample-admission') {
            const rejected = ledger.getControl<NativeSampleRejectionReceipt>(
              PRESENTATION_NATIVE_SAMPLE_REJECTIONS, `${runId}:${proof.rejected.toolCallId}`)
            const approval = ledger.getControl<NativeSampleApprovalReceipt>(
              PRESENTATION_NATIVE_SAMPLE_APPROVALS, `${runId}:${proof.accepted.toolCallId}`)
            const sample = ledger.getControl<{ 'native-samples'?: Record<string, {
              runId?: string; state?: string; sampleId?: string; planId?: string; workspaceId?: string
              approvedRevision?: string; approvedToolCallId?: string; approvedPlanId?: string
            }> }>('presentation-control', 'state-v1')?.['native-samples']?.[runId]
            const receiptMatches = (receipt: NativeSampleRejectionReceipt | NativeSampleApprovalReceipt | undefined) =>
              !!receipt && !!receipt.binding && !!receipt.scope && receipt.version === 1 && receipt.runId === runId &&
              sameBinding(receipt.binding, proof.binding) &&
              receipt.scope.accountScope === proof.scope.accountScope &&
              receipt.scope.documentId === proof.scope.documentId &&
              receipt.scope.workspaceId === proof.scope.workspaceId &&
              receipt.scope.conversationId === proof.scope.conversationId &&
              receipt.sourceResourceId === proof.sourceResourceId &&
              receipt.sourceHash === proof.sourceHash && receipt.promptHash === proof.promptHash
            if (
              proof.rejected.phase !== 'native-sample-admission' ||
              !((proof.rejected.toolName === 'ppt_prepare_native_sample' && proof.rejected.code === 'UNKNOWN_RESOURCE') ||
                (proof.rejected.toolName === 'ppt_review_native_sample' && proof.rejected.code === 'SAMPLE_REQUIRED')) ||
              !receiptMatches(rejected) || rejected!.effect !== 'none' ||
              rejected!.toolCallId !== proof.rejected.toolCallId ||
              rejected!.toolName !== proof.rejected.toolName || rejected!.code !== proof.rejected.code ||
              !receiptMatches(approval) || approval!.toolName !== 'ppt_review_native_sample' ||
              approval!.toolCallId !== proof.accepted.toolCallId ||
              !proof.accepted.sampleId || !proof.accepted.workspaceId || !proof.accepted.approvedRevision ||
              approval!.sampleId !== proof.accepted.sampleId ||
              approval!.planId !== proof.accepted.approvedPlanId ||
              approval!.workspaceId !== proof.accepted.workspaceId ||
              approval!.approvedRevision !== proof.accepted.approvedRevision ||
              !sample || sample.runId !== runId || sample.state !== 'approved' ||
              sample.sampleId !== proof.accepted.sampleId || sample.planId !== proof.accepted.planId ||
              sample.workspaceId !== proof.accepted.workspaceId ||
              sample.approvedRevision !== proof.accepted.approvedRevision ||
              sample.approvedToolCallId !== proof.accepted.toolCallId ||
              sample.approvedPlanId !== proof.accepted.approvedPlanId ||
              !isDraftCompleted(proof.completed, proof.accepted.planId)
            ) continue
            const candidate = candidates.find((failure) =>
              failure.authority === 'presentation-native-sample-admission' &&
              failure.toolCallId === proof.rejected.toolCallId && failure.toolName === proof.rejected.toolName &&
              failure.beginSequence === proof.rejected.beginSequence &&
              failure.failureSequence === proof.rejected.failureSequence && failure.code === proof.rejected.code &&
              sameBinding(failure.binding, proof.binding) &&
              failure.scope.accountScope === proof.scope.accountScope &&
              failure.scope.documentId === proof.scope.documentId &&
              failure.scope.workspaceId === proof.scope.workspaceId &&
              failure.scope.conversationId === proof.scope.conversationId)
            const accepted = audit.calls.find((call) => call.toolCallId === proof.accepted.toolCallId)
            if (!candidate || !accepted || accepted.newNativeOperation !== true ||
                accepted.beginSequence <= candidate.failureSequence ||
                accepted.toolName !== 'ppt_review_native_sample' || !accepted.binding ||
                !sameBinding(accepted.binding, candidate.binding) ||
                !sameScope(accepted, { runId, toolCallId: candidate.toolCallId,
                  workspaceId: candidate.scope.workspaceId, scope: candidate.scope })) continue
            const failure = audit.failures.find((record) => record.sequence === candidate.failureSequence)!
            if (failure.resolvedByPresentation) continue
            failure.resolvedByPresentation = { authority: proof.authority, proofId,
              operationId: `${proof.accepted.sampleId}:${proof.accepted.toolCallId}`,
              toolCallId: proof.accepted.toolCallId, sequence: ++audit.sequence }
            continue
          }
          if (proof.authority === 'presentation-save-revision') {
            if (proof.rejected.phase !== 'save-target-revision' || proof.rejected.code !== 'REVISION_CONFLICT' ||
                !isDraftCompleted(proof.completed, proof.accepted.planId) ||
                proof.completed.draftId !== proof.accepted.draftId) continue
            const candidate = candidates.find((failure) =>
              failure.authority === 'presentation-save-revision' &&
              failure.toolCallId === proof.rejected.toolCallId &&
              failure.beginSequence === proof.rejected.beginSequence &&
              failure.failureSequence === proof.rejected.failureSequence && failure.code === proof.rejected.code &&
              sameBinding(failure.binding, proof.binding) &&
              failure.scope.accountScope === proof.scope.accountScope &&
              failure.scope.documentId === proof.scope.documentId &&
              failure.scope.workspaceId === proof.scope.workspaceId &&
              failure.scope.conversationId === proof.scope.conversationId)
            const accepted = audit.calls.find((call) => call.toolCallId === proof.accepted.toolCallId)
            if (!candidate || !accepted || accepted.newNativeOperation !== true ||
                accepted.beginSequence <= candidate.failureSequence || accepted.toolName !== 'office_save' ||
                !accepted.binding || !sameBinding(accepted.binding, candidate.binding) ||
                !sameScope(accepted, { runId, toolCallId: candidate.toolCallId,
                  workspaceId: candidate.scope.workspaceId, scope: candidate.scope }) ||
                !hasSaveRecoveryEvidence(ledger, proof)) continue
            const failure = audit.failures.find((record) => record.sequence === candidate.failureSequence)!
            if (failure.resolvedByPresentation) continue
            failure.resolvedByPresentation = { authority: proof.authority, proofId,
              operationId: proof.accepted.operationId, toolCallId: proof.accepted.toolCallId,
              sequence: ++audit.sequence }
            continue
          }
          if (proof.authority === 'presentation-compile-revision') {
            if (proof.rejected.phase !== 'compile-revision' || proof.rejected.code !== 'REVISION_CONFLICT' ||
                !isDraftCompleted(proof.completed, proof.accepted.planId) ||
                proof.completed.draftId !== proof.accepted.draftId) continue
            const candidate = candidates.find((failure) =>
              failure.authority === 'presentation-compile-revision' &&
              failure.toolCallId === proof.rejected.toolCallId &&
              failure.beginSequence === proof.rejected.beginSequence &&
              failure.failureSequence === proof.rejected.failureSequence && failure.code === proof.rejected.code &&
              sameBinding(failure.binding, proof.binding) &&
              failure.scope.accountScope === proof.scope.accountScope &&
              failure.scope.documentId === proof.scope.documentId &&
              failure.scope.workspaceId === proof.scope.workspaceId &&
              failure.scope.conversationId === proof.scope.conversationId)
            const additional = proof.accepted.additionalOperations
            if (!candidate || (additional !== undefined &&
                (!Array.isArray(additional) || additional.length > 299))) continue
            const acceptedCalls = [proof.accepted, ...(additional ?? [])]
            if (acceptedCalls.some((ref) => {
              const accepted = ref && audit.calls.find((call) => call.toolCallId === ref.toolCallId)
              return !accepted || accepted.newNativeOperation !== true ||
                accepted.beginSequence <= candidate.failureSequence || accepted.toolName !== 'ppt_compile_scene' ||
                !accepted.binding || !sameBinding(accepted.binding, candidate.binding) ||
                !sameScope(accepted, { runId, toolCallId: candidate.toolCallId,
                  workspaceId: candidate.scope.workspaceId, scope: candidate.scope })
            }) || !hasCompileRecoveryEvidence(ledger, proof)) continue
            const failure = audit.failures.find((record) => record.sequence === candidate.failureSequence)!
            if (failure.resolvedByPresentation) continue
            failure.resolvedByPresentation = { authority: proof.authority, proofId,
              operationId: proof.accepted.operationId, toolCallId: proof.accepted.toolCallId,
              sequence: ++audit.sequence }
            continue
          }
          if (
            !/^[a-f0-9]{64}$/.test(proof.rejected.operationId) ||
            !/^[a-f0-9]{64}$/.test(proof.rejected.digest) ||
            !/^[a-f0-9]{64}$/.test(proof.accepted.operationId) ||
            !/^[a-f0-9]{64}$/.test(proof.accepted.digest) ||
            proof.accepted.operationId === proof.rejected.operationId
          )
            continue
          let draftCompleted: PresentationDraftCompleted | undefined
          if (proof.authority === 'presentation-plan-grounding') {
            if (
              proof.rejected.phase !== 'plan-grounding' ||
              (!isDraftCompleted(proof.completed, proof.accepted.planId) &&
                !isImage2PptCompleted(proof.completed, proof.accepted.planId, proof.scope))
            )
              continue
          } else {
            if (!isDraftCompleted(proof.completed, proof.accepted.planId)) continue
            draftCompleted = proof.completed
          }
          if (
            proof.authority === 'presentation-draft-admission' &&
            (proof.rejected.phase !== 'draft-admission' ||
              (proof.rejected.code !== 'INVALID_ARGUMENT' &&
                proof.rejected.code !== 'TARGET_REQUIRED') ||
              !proof.rejected.planId ||
              proof.rejected.planId !== proof.accepted.planId ||
              !proof.accepted.draftId ||
              draftCompleted?.draftId !== proof.accepted.draftId)
          )
            continue
          if (
            proof.authority === 'presentation-publish-admission' &&
            (proof.rejected.phase !== 'publish-admission' ||
              proof.rejected.mode !== 'new' ||
              proof.rejected.code !== 'INVALID_ATTESTATION' ||
              !proof.rejected.draftId ||
              proof.accepted.draftId !== proof.rejected.draftId ||
              draftCompleted?.draftId !== proof.rejected.draftId ||
              proof.rejected.draftRevision !== proof.accepted.draftRevision ||
              draftCompleted?.draftRevision !== proof.accepted.draftRevision ||
              proof.rejected.planId !== proof.accepted.planId ||
              !/^[a-f0-9]{64}$/.test(proof.rejected.subjectHash) ||
              proof.accepted.subjectHash !== proof.rejected.subjectHash ||
              !Array.isArray(proof.rejected.slideIds) ||
              !proof.rejected.slideIds.length ||
              proof.rejected.slideIds.some((id) => typeof id !== 'string' || !id) ||
              new Set(proof.rejected.slideIds).size !== proof.rejected.slideIds.length ||
              !Array.isArray(proof.accepted.slideIds) ||
              JSON.stringify(proof.accepted.slideIds) !== JSON.stringify(proof.rejected.slideIds) ||
              !proof.rejected.validationReceiptId ||
              !proof.accepted.validationReceiptId ||
              proof.accepted.validationReceiptId === proof.rejected.validationReceiptId ||
              !proof.accepted.commitId ||
              !proof.accepted.targetRevision)
          )
            continue
          const candidate = candidates.find(
            (failure) =>
              failure.authority === proof.authority &&
              failure.toolCallId === proof.rejected.toolCallId &&
              failure.beginSequence === proof.rejected.beginSequence &&
              failure.failureSequence === proof.rejected.failureSequence &&
              failure.code === proof.rejected.code &&
              sameBinding(failure.binding, proof.binding) &&
              failure.scope.accountScope === proof.scope.accountScope &&
              failure.scope.documentId === proof.scope.documentId &&
              failure.scope.workspaceId === proof.scope.workspaceId &&
              failure.scope.conversationId === proof.scope.conversationId,
          )
          const accepted = audit.calls.find((call) => call.toolCallId === proof.accepted.toolCallId)
          if (
            !candidate ||
            !accepted ||
            accepted.newNativeOperation !== true ||
            accepted.beginSequence <= candidate.failureSequence ||
            !accepted.binding ||
            !sameBinding(accepted.binding, candidate.binding) ||
            !sameScope(accepted, {
              runId,
              toolCallId: candidate.toolCallId,
              workspaceId: candidate.scope.workspaceId,
              scope: candidate.scope,
            }) ||
            (candidate.authority === 'presentation-draft-admission' &&
              accepted.toolName !== 'ppt_create_draft') ||
            (candidate.authority === 'presentation-publish-admission' &&
              accepted.toolName !== 'ppt_publish_draft')
          )
            continue
          const failure = audit.failures.find(
            (record) => record.sequence === candidate.failureSequence,
          )!
          if (failure.resolvedByPresentation) continue
          failure.resolvedByPresentation = {
            authority: proof.authority,
            proofId,
            operationId: proof.accepted.operationId,
            toolCallId: proof.accepted.toolCallId,
            sequence: ++audit.sequence,
          }
        }
      }
      persist(runId, audit)
    },

    blocksDocumentRecovery(runId: string): boolean {
      const audit = load(runId)
      return audit.unknown || audit.legacyFailures.length > 0 || audit.failures.some((failure) =>
        !failure.resolvedBy && !failure.resolvedByPresentation &&
        (isDocumentRecoveryBlocker(failure.code) ||
          isDocumentRecoveryBlocker(failure.documentRecoveryReason ?? '')),
      )
    },

    recoverableDocumentFailures(runId: string): Array<{ toolName: string; code: string; reason: string }> {
      const pending = load(runId).failures.filter((failure) => !failure.resolvedBy && !failure.resolvedByPresentation)
      const diagnostics: Array<{ toolName: string; code: string; reason: string }> = []
      const seen = new Set<string>()
      for (const { code, documentRecoveryReason: reason, ticket: { toolName } } of pending.reverse()) {
        if (!toolName || !reason) continue
        const key = JSON.stringify([toolName, code, reason])
        if (seen.has(key)) continue
        seen.add(key)
        diagnostics.push({ toolName, code, reason })
        if (diagnostics.length === 6) break
      }
      return diagnostics
    },

    checkCompletion(runId: string): { status: 'completed' | 'partial' } {
      const audit = load(runId),
        summary = summarize(audit)
      persist(runId, audit)
      return { status: summary.unknown || summary.failures.length ? 'partial' : 'completed' }
    },
  }
}
