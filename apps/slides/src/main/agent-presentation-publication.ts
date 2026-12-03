import type {
  NativePresentationFingerprint,
  PresentationAttestation,
  PresentationControlStore,
  PresentationDraft,
  PresentationSubject,
  RegisteredPresentationPlan,
} from '@neuprose/pipelines/slides'
import type { PresentationPublication } from './session-state'

interface PublishedNativeRecord {
  nativeRef: string
  draftId: string
  rootTaskId: string
  targetWorkspaceId: string
  targetRevision: string
  artifactHash: string
  fingerprint: NativePresentationFingerprint
  published: boolean
  pendingSlideIds: string[]
  slideIds: string[]
  compiledIds: string[]
}
interface Finalization {
  receiptId: string
  subject: PresentationSubject
  attestationId: string
  operationId: string
}
const fingerprintFields = [
  'nativeArtifactHash',
  'assetManifestHash',
  'fontManifestHash',
  'compilerVersion',
  'rendererVersion',
  'capabilityHash',
] as const
const sameSubject = (a: PresentationSubject, b: PresentationSubject) =>
  [
    ...fingerprintFields,
    'draftId',
    'draftRevision',
    'sceneHash',
    'ledgerHash',
    'planHash',
    'policyHash',
  ].every((key) => a[key as keyof PresentationSubject] === b[key as keyof PresentationSubject])

export function slidesPublishedGenerationNeedsPipeline(
  publication: PresentationPublication | undefined,
  workspaceId: string,
  store: PresentationControlStore,
): boolean {
  if (!publication) return false
  const draft = store.get<PresentationDraft>('drafts', publication.draftId)
  const native = store.get<PublishedNativeRecord>('native-artifacts', publication.nativeRef)
  if (
    !draft ||
    !native ||
    draft.draftId !== publication.draftId ||
    draft.targetWorkspaceId !== workspaceId ||
    native.targetWorkspaceId !== workspaceId ||
    native.draftId !== draft.draftId ||
    native.nativeRef !== publication.nativeRef ||
    native.rootTaskId !== draft.rootTaskId ||
    !/^[a-f0-9]{64}$/i.test(publication.publicationRevision) ||
    !Number.isSafeInteger(publication.draftRevision) ||
    publication.draftRevision < 1 ||
    draft.revision < publication.draftRevision ||
    !native.published ||
    native.pendingSlideIds.length !== 0 ||
    native.slideIds.length === 0 ||
    native.compiledIds.length !== native.slideIds.length ||
    native.slideIds.some((id) => !native.compiledIds.includes(id)) ||
    native.artifactHash !== native.fingerprint.nativeArtifactHash
  )
    return true

  const published = store
    .list<{
      state: string
      result?: {
        draft?: PresentationDraft
        receipt?: { targetRevision?: string; commitId?: string }
      }
    }>('operations')
    .some(
      (operation) =>
        operation.state === 'committed' &&
        operation.result?.receipt?.targetRevision === publication.publicationRevision &&
        typeof operation.result.receipt.commitId === 'string' &&
        !!operation.result.receipt.commitId &&
        operation.result.draft?.draftId === publication.draftId &&
        operation.result.draft.nativeRef === publication.nativeRef &&
        operation.result.draft.targetWorkspaceId === workspaceId &&
        operation.result.draft.revision === publication.draftRevision &&
        operation.result.draft.publishedRevision === publication.draftRevision &&
        operation.result.draft.visibleSlideIds.length === native.slideIds.length &&
        native.slideIds.every((id) => operation.result!.draft!.visibleSlideIds.includes(id)),
    )
  if (!published) return true
  const plan = store.get<RegisteredPresentationPlan>('plans', draft.planId)
  if (
    !plan ||
    plan.rootTaskId !== native.rootTaskId ||
    plan.planId !== draft.planId ||
    plan.planHash !== draft.plan.planHash ||
    plan.ledgerHash !== draft.plan.ledgerHash ||
    plan.policyHash !== draft.plan.policyHash ||
    plan.capabilityHash !== native.fingerprint.capabilityHash
  )
    return true
  return !store.list<Finalization>('finalizations').some((finalization) => {
    const subject = finalization.subject
    if (
      !subject ||
      subject.draftId !== publication.draftId ||
      subject.draftRevision !== publication.draftRevision ||
      subject.planHash !== plan.planHash ||
      subject.ledgerHash !== plan.ledgerHash ||
      subject.policyHash !== plan.policyHash ||
      !fingerprintFields.every((field) => subject[field] === native.fingerprint[field])
    )
      return false
    const operation = store.get<{
      state: string
      result?: { receiptId?: string; draft?: PresentationDraft }
    }>('operations', finalization.operationId)
    if (
      operation?.state !== 'committed' ||
      operation.result?.receiptId !== finalization.receiptId ||
      operation.result.draft?.draftId !== publication.draftId ||
      operation.result.draft.revision !== publication.draftRevision ||
      operation.result.draft.state !== 'ready' ||
      operation.result.draft.readyReceiptId !== finalization.receiptId ||
      store.get('finalized-attestations', finalization.attestationId) !== finalization.operationId
    )
      return false
    const proof = store.get<PresentationAttestation>('attestations', finalization.attestationId)
    return (
      !!proof &&
      proof.attestationId === finalization.attestationId &&
      proof.issuedBy === 'host-verifier' &&
      proof.scope.kind === 'deck' &&
      proof.status === 'passed' &&
      sameSubject(proof.subject, subject) &&
      proof.unresolvedRequirementIds.length === 0 &&
      proof.coveredSlideIds.length === native.slideIds.length &&
      native.slideIds.every((id) => proof.coveredSlideIds.includes(id)) &&
      proof.requiredCheckIds.length > 0 &&
      proof.requiredCheckIds.every((checkId) =>
        proof.checks.some(
          (check) =>
            check.id === checkId &&
            check.status === 'passed' &&
            native.slideIds.every((id) => check.coveredSlideIds.includes(id)),
        ),
      ) &&
      store.get('check-receipts', proof.receiptResourceId) === proof.attestationId
    )
  })
}
