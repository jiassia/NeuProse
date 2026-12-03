import type { ConversationScope } from '../../../../packages/agent-runtime/src/types'
import type { AgentWorkspaceBinding } from '../../../../packages/electron-utils/src/agent-workspace-wire'

export const PRESENTATION_PLAN_RECOVERY_PROOFS = 'presentation-plan-recovery-proofs'
export const PRESENTATION_DRAFT_RECOVERY_PROOFS = 'presentation-draft-recovery-proofs'
export const PRESENTATION_PUBLISH_RECOVERY_PROOFS = 'presentation-publish-recovery-proofs'
export const PRESENTATION_IMAGE2PPT_RECOVERY_PROOFS = 'presentation-image2ppt-recovery-proofs'
export const PRESENTATION_NATIVE_SAMPLE_RECOVERY_PROOFS = 'presentation-native-sample-recovery-proofs'
export const PRESENTATION_NATIVE_SAMPLE_REJECTIONS = 'presentation-native-sample-rejections'
export const PRESENTATION_NATIVE_SAMPLE_APPROVALS = 'presentation-native-sample-approvals'
export const PRESENTATION_COMPILE_ATTEMPTS = 'presentation-compile-attempts'
export const PRESENTATION_COMPILE_RECOVERY_PROOFS = 'presentation-compile-recovery-proofs'
export const PRESENTATION_SAVE_REVISION_REJECTIONS = 'presentation-save-revision-rejections'
export const PRESENTATION_SAVE_RECOVERY_PROOFS = 'presentation-save-recovery-proofs'

export const IMAGE2PPT_ADMISSION_FAILURE_CODES = [
  'INVALID_ARGUMENT',
  'REVIEW_REQUIRED',
  'QA_PENDING',
  'INVALID_STATE',
  'LEDGER_CONTENT_MISMATCH',
  'UNKNOWN_RESOURCE',
  'CAPABILITY_DENIED',
] as const

export type Image2PptAdmissionFailureCode =
  (typeof IMAGE2PPT_ADMISSION_FAILURE_CODES)[number]

export function isImage2PptAdmissionFailureCode(
  code: string,
): code is Image2PptAdmissionFailureCode {
  return (IMAGE2PPT_ADMISSION_FAILURE_CODES as readonly string[]).includes(code)
}

export const IMAGE2PPT_ADMISSION_TOOL_NAMES = [
  'image2ppt_control',
  'image2ppt_stage_page_proposal',
  'image2ppt_read_page_image',
] as const

export type Image2PptAdmissionToolName =
  (typeof IMAGE2PPT_ADMISSION_TOOL_NAMES)[number]

export function isImage2PptAdmissionToolName(
  toolName: string,
): toolName is Image2PptAdmissionToolName {
  return (IMAGE2PPT_ADMISSION_TOOL_NAMES as readonly string[]).includes(toolName)
}

export interface PresentationPlanFailureCandidate {
  authority: 'presentation-plan-grounding'
  runId: string
  toolCallId: string
  beginSequence: number
  failureSequence: number
  scope: ConversationScope
  binding: AgentWorkspaceBinding
  code: 'SOURCE_UNVERIFIED' | 'DATA_INVALID'
}

export interface PresentationDraftFailureCandidate extends Omit<
  PresentationPlanFailureCandidate,
  'authority' | 'code'
> {
  authority: 'presentation-draft-admission'
  code: 'INVALID_ARGUMENT' | 'TARGET_REQUIRED'
  toolName: 'ppt_create_draft'
}

export interface PresentationPublishFailureCandidate extends Omit<
  PresentationPlanFailureCandidate,
  'authority' | 'code'
> {
  authority: 'presentation-publish-admission'
  code: 'INVALID_ATTESTATION'
  toolName: 'ppt_publish_draft'
}

export interface PresentationImage2PptFailureCandidate extends Omit<
  PresentationPlanFailureCandidate,
  'authority' | 'code'
> {
  authority: 'presentation-image2ppt-admission'
  code: Image2PptAdmissionFailureCode
  toolName: Image2PptAdmissionToolName
}

export interface PresentationNativeSampleFailureCandidate extends Omit<
  PresentationPlanFailureCandidate,
  'authority' | 'code'
> {
  authority: 'presentation-native-sample-admission'
  code: 'UNKNOWN_RESOURCE' | 'SAMPLE_REQUIRED'
  toolName: 'ppt_prepare_native_sample' | 'ppt_review_native_sample'
}

export interface PresentationCompileFailureCandidate extends Omit<
  PresentationPlanFailureCandidate,
  'authority' | 'code'
> {
  authority: 'presentation-compile-revision'
  code: 'REVISION_CONFLICT'
  toolName: 'ppt_compile_scene'
}

export interface PresentationSaveFailureCandidate extends Omit<
  PresentationPlanFailureCandidate,
  'authority' | 'code'
> {
  authority: 'presentation-save-revision'
  code: 'REVISION_CONFLICT'
  toolName: 'office_save'
}

export interface PresentationCompileAttempt {
  version: 1
  runId: string
  toolCallId: string
  scope: ConversationScope
  binding: AgentWorkspaceBinding
  sourceResourceId: string
  sourceHash: string
  promptHash: string
  fresh: true
  draftId: string
  planId: string
  sceneResourceId: string
  sceneHash: string
  expectedRevision: number
  targetSlideIds: readonly string[]
  operationId: string
  digest: string
}

export interface NativeSampleHostReceipt {
  version: 1
  runId: string
  toolCallId: string
  scope: ConversationScope
  binding: AgentWorkspaceBinding
  sourceResourceId: string
  sourceHash: string
  promptHash: string
}
export interface NativeSampleRejectionReceipt extends NativeSampleHostReceipt {
  toolName: PresentationNativeSampleFailureCandidate['toolName']
  code: PresentationNativeSampleFailureCandidate['code']
  effect: 'none'
}
export interface NativeSampleApprovalReceipt extends NativeSampleHostReceipt {
  toolName: 'ppt_review_native_sample'
  sampleId: string
  planId: string
  workspaceId: string
  approvedRevision: string
}

export interface PresentationSaveRevisionRejection extends NativeSampleHostReceipt {
  phase: 'save-target-revision'
  code: 'REVISION_CONFLICT'
  effect: 'none'
  workspaceId: string
  destinationResourceId: string
  expectedRevision: string
  actualRevision: string
  draftId: string
  draftRevision: number
  planId: string
  operationId: string
  digest: string
}

export type PresentationFailureCandidate =
  | PresentationPlanFailureCandidate
  | PresentationDraftFailureCandidate
  | PresentationPublishFailureCandidate
  | PresentationImage2PptFailureCandidate
  | PresentationNativeSampleFailureCandidate
  | PresentationCompileFailureCandidate
  | PresentationSaveFailureCandidate

export interface PresentationDraftCompleted {
  draftId: string
  planId: string
  draftRevision: number
  readyReceiptId: string
  attestationId: string
  saveReceiptId: string
  savedDraftRevision: number
  reopenedSuccessfully: true
}

export interface PresentationImage2PptCompleted {
  mode: 'image2ppt'
  planId: string
  image2pptRunId: string
  approvedRevision: string
  ledgerSha256: string
  targetRevision: string
  fileSha256: string
  reopenedSuccessfully: true
}

export interface PresentationPlanRecoveryProof {
  schemaVersion: 1
  authority: 'presentation-plan-grounding'
  runId: string
  taskId: string
  rootTaskId: string
  scope: ConversationScope
  binding: AgentWorkspaceBinding
  authorizationBindingId: string
  sourceResourceId: string
  sourceHash: string
  promptHash: string
  rejected: {
    toolCallId: string
    operationId: string
    digest: string
    beginSequence: number
    failureSequence: number
    code: PresentationPlanFailureCandidate['code']
    phase: 'plan-grounding'
    effect: 'none'
  }
  accepted: {
    toolCallId: string
    operationId: string
    digest: string
    planId: string
  }
  completed: PresentationDraftCompleted | PresentationImage2PptCompleted
}

export interface PresentationDraftRecoveryProof extends Omit<
  PresentationPlanRecoveryProof,
  'authority' | 'rejected' | 'accepted'
> {
  authority: 'presentation-draft-admission'
  rejected: Omit<PresentationPlanRecoveryProof['rejected'], 'code' | 'phase'> & {
    code: 'INVALID_ARGUMENT' | 'TARGET_REQUIRED'
    phase: 'draft-admission'
    planId: string
  }
  accepted: PresentationPlanRecoveryProof['accepted'] & {
    draftId: string
  }
}

export interface PresentationPublishRecoveryProof extends Omit<
  PresentationPlanRecoveryProof,
  'authority' | 'rejected' | 'accepted'
> {
  authority: 'presentation-publish-admission'
  rejected: Omit<PresentationPlanRecoveryProof['rejected'], 'code' | 'phase'> & {
    code: 'INVALID_ATTESTATION'
    phase: 'publish-admission'
    mode: 'new'
    draftId: string
    draftRevision: number
    planId: string
    subjectHash: string
    slideIds: readonly string[]
    validationReceiptId: string
  }
  accepted: PresentationPlanRecoveryProof['accepted'] & {
    draftId: string
    draftRevision: number
    subjectHash: string
    slideIds: readonly string[]
    validationReceiptId: string
    commitId: string
    targetRevision: string
  }
}

export interface PresentationImage2PptRecoveryProof {
  schemaVersion: 1
  authority: 'presentation-image2ppt-admission'
  runId: string
  taskId: string
  rootTaskId: string
  scope: ConversationScope
  binding: AgentWorkspaceBinding
  authorizationBindingId: string
  sourceResourceId: string
  sourceHash: string
  promptHash: string
  rejected: {
    toolCallId: string
    toolName: Image2PptAdmissionToolName
    beginSequence: number
    failureSequence: number
    code: Image2PptAdmissionFailureCode
    phase: 'image2ppt-admission'
    effect: 'none'
  }
  accepted: {
    toolCallId: string
    planId: string
    image2pptRunId: string
    approvedRevision: string
  }
  completed: PresentationImage2PptCompleted
}

export interface PresentationNativeSampleRecoveryProof extends Omit<
  PresentationPlanRecoveryProof,
  'authority' | 'rejected' | 'accepted' | 'completed'
> {
  authority: 'presentation-native-sample-admission'
  rejected: {
    toolCallId: string
    toolName: PresentationNativeSampleFailureCandidate['toolName']
    code: PresentationNativeSampleFailureCandidate['code']
    beginSequence: number
    failureSequence: number
    phase: 'native-sample-admission'
    effect: 'none'
  }
  accepted: {
    toolCallId: string
    planId: string
    approvedPlanId: string
    sampleId: string
    workspaceId: string
    approvedRevision: string
  }
  completed: PresentationDraftCompleted
}

export interface PresentationCompileRecoveryProof extends Omit<
  PresentationPlanRecoveryProof,
  'authority' | 'rejected' | 'accepted' | 'completed'
> {
  authority: 'presentation-compile-revision'
  rejected: {
    toolCallId: string
    beginSequence: number
    failureSequence: number
    code: 'REVISION_CONFLICT'
    phase: 'compile-revision'
    effect: 'none'
    operationId: string
    digest: string
  }
  accepted: {
    toolCallId: string
    operationId: string
    digest: string
    draftId: string
    planId: string

    additionalOperations?: readonly {
      toolCallId: string
      operationId: string
      digest: string
    }[]
  }
  completed: PresentationDraftCompleted
}

export interface PresentationSaveRecoveryProof extends Omit<
  PresentationPlanRecoveryProof,
  'authority' | 'rejected' | 'accepted' | 'completed'
> {
  authority: 'presentation-save-revision'
  rejected: {
    toolCallId: string
    beginSequence: number
    failureSequence: number
    code: 'REVISION_CONFLICT'
    phase: 'save-target-revision'
    effect: 'none'
    operationId: string
    digest: string
  }
  accepted: {
    toolCallId: string
    operationId: string
    digest: string
    draftId: string
    planId: string
  }
  completed: PresentationDraftCompleted
}

export type PresentationRecoveryProof =
  | PresentationPlanRecoveryProof
  | PresentationDraftRecoveryProof
  | PresentationPublishRecoveryProof
  | PresentationImage2PptRecoveryProof
  | PresentationNativeSampleRecoveryProof
  | PresentationCompileRecoveryProof
  | PresentationSaveRecoveryProof
