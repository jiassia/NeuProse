import { researchPictureAsset } from '../../../slides/src/main/agent-source-assets'
import { readPdfOcrReviews } from '../../../pdf/src/main/ocr-review-store'
import { researchSourceRole, type ResearchSourceSelection } from './research-source-roles'
import { paperCropSchema, readPaperCrop, readResearchFile } from './presentation-paper-crop'
import { loadElectronAiSettings } from '../../../../packages/electron-utils/src/ai-settings-main'
import { containsResearchQuote, readSlideSourceExcerpts } from '@neuprose/pipelines/slides'
import { speakingPlan } from '../../../slides/src/shared/speaking-plan'
import { createHash, randomUUID } from 'node:crypto'
import {
  closeSync,
  existsSync,
  mkdirSync,
  openSync,
  readFileSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { mkdir, readFile, rm, stat, writeFile } from 'node:fs/promises'
import { basename, dirname, join, resolve } from 'node:path'
import { setTimeout as delay } from 'node:timers/promises'
import { isDeepStrictEqual } from 'node:util'
import { webContents } from 'electron'
import type { AgentRunCallTicket } from './agent-run-failures'
import {
  openPptx,
  readTemplateGeometry,
  reserveTemplateSlides,
  templateElementBounds,
  templateSlideElementXml,
  patchedElementXml,
  savePptx,
  getSlideNotes,
  getSlideAnimations,
  elementSpid,
  elementDurableId,
  animClassOf,
  slideDurableId,
  materializeSlide,
  matchesElementRef,
  type SlideElement,
} from '@neuprose/pptx-engine'
import {
  imageSizeFromBytes,
  buildRenderSlide,
  type RenderNode,
  type RenderSlide,
} from '@neuprose/pptx-render'
import type { FormulaRenderingReceipt } from '../../../slides/src/shared/ipc'
import { withImageProviderRetry } from './agent-image2ppt-provider-retry'
import {
  activeMediaConfig,
  generateImageWithProvider,
  getMediaProviderMeta,
  analyzeMediaWithProvider,
  imageGenerationAvailable,
  mediaAnalysisAvailable,
  mediaReuseError,
  sniffImageMime,
  type AiSettings,
} from '@neuprose/ai-provider'
import {
  diffOutlinePlans,
  selectRepresentativeSampleSlide,
  validateStandaloneSceneSlide,
  assembleSceneFromPageSlides,
  type OutlineRevisionSlide,
  type StandaloneSceneSlideContext,
  type SceneSlide,
  bindSceneSourceAliases,
  bindRequiredSceneText,
  REQUIRED_SCENE_TEXT_CORRECTION_DETAIL,
  parseScene,
  sceneJsonSchema,
  scenePatchJsonSchema,
  ledgerHash,
  compileSceneNative,
  buildImagePreviewPptx,
  auditSlideFindings,
  auditCjkOrphanWraps,
  auditSceneDesign,
  resolvePipelineRoute,
  PipelineCapabilityError,
  type TrustedLedger,
  type SceneAsset,
  type SceneDataset,
  type SceneSourceTable,
  type Scene,
  type SceneNativeResult,
  type PresentationContext,
  type PresentationDraft,
  type PresentationAttestation,
  type RegisteredPresentationPlan,
  type PresentationJson,
  type PresentationCheck,
  type PresentationControlStore,
  type PresentationRepairPageObservation,
  type PresentationToolCallbacks,
  type VerifiedPresentationPlan,
  type SceneNativeDeps,
  type PresentationSaveReceipt,
  type PresentationOperationEvidence,
  type PresentationPublishAdmissionRejected,
  type PresentationPublishAdmissionAccepted,
  freezeSourceAsset,
  type SourceAssetSnapshot,
  type SourceAssetCoverage,
  SLIDE_STYLE_PRESET_IDS,
  SLIDE_PAGE_TYPES,
  SLIDE_LAYOUT_VARIANTS,
  resolveDefaultDesignSpec,
  validateAndResolvePresentationDesign,
  compileSlideMockupPrompt,
  resolveNativeSceneTokens,
  describeRequiredElements,
  type RequiredSceneTextCorrection,
  type PresentationDesignSpec,
  type SlidePageType,
  type SlideLayoutVariant,
} from '@neuprose/pipelines/slides'
import {
  RuntimeError,
  type ConversationScope,
  type ResolvedScope,
  type RuntimeRun,
  type RuntimeToolContext,
  type RuntimeToolDefinition,
} from '../../../../packages/agent-runtime/src/types'
import type { AgentWorkspaceBinding } from '../../../../packages/electron-utils/src/agent-workspace-wire'
import {
  createLedgerPresentationControlStore,
  createSlidesPresentationRuntime,
  presentationOperationKey,
} from '../../../slides/src/main/agent-presentation-runtime'
import {
  NATIVE_PRESENTATION_CAPABILITY_HASH,
  createNativePresentationPatchCallback,
  readNativePresentationPatchCandidate,
} from '../../../slides/src/main/agent-presentation-host'
import { withSceneElementRefs } from './native-layout-findings'
import { slidesAuthorityRevision } from '../../../slides/src/main/agent-workspace'
import type { SlidesAttention } from '../../../slides/src/main/agent-focus'
import {
  attachedIds,
  getFontMetrics,
  rebuildSlide,
  resetFontMetrics,
  sessions,
  pushHistory,
  markMetaDirty,
  scheduleDeckBroadcast,
  type Session,
} from '../../../slides/src/main/session-state'
import { captureAnnotatedSlideViaWebContents } from '../../../slides/src/main/annotated-capture-host'
import {
  showCompiledNativeDraftPreview,
  showCheckedNativeDraftPreview,
  reportNativeDraftVisualFailures,
  releaseNativeDraftPreview,
} from '../../../slides/src/main/native-draft-preview'
import {
  clearProgressiveDeck,
  projectCompiledArtifactToSession,
  projectImage2PptBuiltPage,
  projectImage2PptStagedParts,
} from '../../../slides/src/main/progressive-preview'
import { slidesPublishedGenerationNeedsPipeline } from '../../../slides/src/main/agent-presentation-publication'
import { isEditorCreation } from './agent-authoring'
import type { AgentSaveOperation } from './agent-save-service'
import type { WorkflowRecord } from './agent-workflow-service'
import { createPresentationSavePolicy, presentationGenerationSaveRequested, presentationSaveExcluded } from './presentation-save-policy'
import { requestedPresentationPageCount } from './presentation-page-count'
import {
  requestedPresentationNativeKinds,
  type RequestedPresentationNativeKind,
} from './presentation-native-kinds'
import { createImage2PptWorkflow, type Image2PptPageTrustedContent } from './agent-image2ppt-workflow'
import { createImage2PptPublisher, Image2PptPublishError, type Image2PptPublishReceipt } from './agent-image2ppt-publish'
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
  type NativeSampleHostReceipt,
  type NativeSampleRejectionReceipt,
  type NativeSampleApprovalReceipt,
  type PresentationNativeSampleRecoveryProof,
  type PresentationCompileAttempt,
  type PresentationCompileRecoveryProof,
  type PresentationSaveRevisionRejection,
  type PresentationSaveRecoveryProof,
  type PresentationDraftRecoveryProof,
  type PresentationFailureCandidate,
  type PresentationImage2PptCompleted,
  type PresentationImage2PptRecoveryProof,
  type PresentationPlanRecoveryProof,
  type PresentationPublishRecoveryProof,
} from './agent-presentation-failure-proof'
import { familyAvailable, checkFontGlyphCoverage } from '../../../slides/src/main/fonts'
import { presentationFontGuidance, presentationFontRuns } from './presentation-font-guidance'
import { compareNativeVisualRefinement, isValidNativeVisualImage, reviewNativeDraftVisuals,
  type NativeRefinementComparison, type NativeVisualFinding, type NativeVisualPageResult } from './native-visual-review'
import { findNativeSampleContrastIssues, findNativeSampleGeometryIssues } from './native-sample-contrast'
import { advanceNativeRefinement, canStartNativeRefinementRound, isCurrentNativeReview, MAX_NATIVE_REFINEMENT_COMPARISONS, validNativeRefinementSnapshotId,
  type NativeRefinementState } from './native-refinement-gate'
import {
  parsePresentationSourceTables,
  sourceTableClaimMatchesRow,
} from './presentation-source-tables'
import { canonicalizeSourceTableRowClaim } from './presentation-source-table-claim'
import { inferCompleteSourceTableBindings } from './presentation-complete-table-binding'

interface PresentationLedger {
  getControl<T>(collection: string, key: string): T | undefined
  putControl<T>(collection: string, key: string, value: T): void
  getInput(scope: ConversationScope, runId: string): { prompt: string }
}
export interface PresentationSourceSnapshot {
  researchSourceSelection?: ResearchSourceSelection
  binding: AgentWorkspaceBinding
  title: string
  revision: string

  text: string
  complete: true

  datasets?: SceneDataset[]
  requiredTexts?: string[]
  assets?: readonly SourceAssetSnapshot[]
  assetCoverage?: SourceAssetCoverage

  authorizedTargetScope?: ConversationScope
  sourceReferenceId?: string
  targetBinding?: AgentWorkspaceBinding
  targetRevision?: string
}
export interface PresentationTarget {
  workspaceId: string
  session: Session
  documentId?: string
  conversationId?: string
}
export interface AgentPresentationServiceOptions {
  ledger: PresentationLedger
  userData: string
  defaultSaveDirectory: string | (() => string)
  projectDirectory?(scope: ConversationScope): string | undefined
  resolveSource(
    scope: ConversationScope,
    runId?: string,
  ): Promise<PresentationSourceSnapshot> | PresentationSourceSnapshot
  createTarget(input: {
    sourceScope: ConversationScope
    runId: string
    draftId: string
    title: string
  }): Promise<PresentationTarget>
  authorizeRun(runId: string): boolean

  saveCurrentNative?(context: RuntimeToolContext): Promise<unknown>

  readCurrentPublication?(scope: ConversationScope): Session['presentationPublication']

  resolveCurrentTarget?(scope: ConversationScope): PresentationTarget | undefined

  authorizeVerification?(runId: string): boolean
  readAttention?(scope: ConversationScope, runId: string): SlidesAttention | undefined
  targetIsOpen?(target: PresentationTarget): boolean

  requireCreationReview?: boolean

  enforceDesignQuality?: boolean

  enforceNativeVisualReview?: boolean

  image2pptRuntimeModulePath?: string
  renderPptxToPngs?(pptxPath: string, outDir: string): Promise<string[]>
  compilerDeps?(context: PresentationContext): SceneNativeDeps

  renderNative?(input: {
    artifactPath: string
    artifactHash: string
    pdfPath: string
    scene: Scene
    slideIds: readonly string[]
    runId: string
  }): Promise<{
    renderedSlideIds: string[]
    evidenceResourceId?: string
    pageImages?: { slideId: string; bytes: Uint8Array; mime: string }[]
    formulaRendering?: FormulaRenderingReceipt
  }>
  callbacks?: Partial<PresentationToolCallbacks<RuntimeToolContext>>

  visualReviewRetryDelayMs?: number
  maxImageAttempts?: number

  imageProviderRetryDelaysMs?: readonly number[]

  image2pptEditAttemptTimeoutMs?: number
  maxRepairRounds?: number
}

export function checkNativeFormulaRendering(
  pages: readonly { slideId: string; tree: RenderSlide }[],
  covered: readonly string[],
  receipt?: FormulaRenderingReceipt,
): PresentationCheck {
  const expected: {
    slideId: string
    durableId: string
    slidePartPath: string
    hashes: string[]
  }[] = []
  const walk = (nodes: RenderNode[], slideId: string, slidePartPath: string) => {
    for (const node of nodes) {
      if (node.type === 'group') walk(node.children, slideId, slidePartPath)
      else if ((node.type === 'shape' || node.type === 'text') && node.mathParagraphs) {
        const hashes = node.mathParagraphs
          .flatMap((p) => p.runs)
          .filter((r) => r.equation)
          .map((r) => createHash('sha256').update(r.equation!.omml).digest('hex'))
        if (hashes.length)
          expected.push({ slideId, durableId: node.durableId ?? '', slidePartPath, hashes })
      }
    }
  }
  for (const page of pages) walk(page.tree.nodes, page.slideId, page.tree.partPath ?? '')
  const requested = expected.filter((entry) => covered.includes(entry.slideId))
  const base = { id: 'formula-render', coveredSlideIds: [...covered] }
  if (!requested.length)
    return {
      ...base,
      status: 'passed',
      detail: 'No native equation is present on the requested pages',
    }
  if (!receipt)
    return {
      ...base,
      status: 'not-run',
      detail: 'The native renderer did not return mathematical layout and pixel evidence',
    }
  const problems: string[] = []
  const count = expected.reduce((sum, entry) => sum + entry.hashes.length, 0)
  if (
    receipt.engine !== 'chromium-mathml-v1' ||
    receipt.status !== 'passed' ||
    receipt.equationCount !== count ||
    receipt.checks.reduce((sum, check) => sum + check.equationCount, 0) !== count
  )
    problems.push('renderer-or-equation-count-mismatch')
  const keys = receipt.checks.map((check) => JSON.stringify([check.slidePartPath, check.durableId]))
  if (new Set(keys).size !== keys.length) problems.push('duplicate-native-equation-receipt')
  for (const entry of requested) {
    const check = receipt.checks.find(
      (check) => check.durableId === entry.durableId && check.slidePartPath === entry.slidePartPath,
    )
    if (
      !entry.durableId ||
      !check ||
      check.passed !== true ||
      check.equationCount !== entry.hashes.length ||
      JSON.stringify(check.equationHashes) !== JSON.stringify(entry.hashes) ||
      !Number.isFinite(check.nontransparentPixels) ||
      check.nontransparentPixels <= 0 ||
      check.mathBoxes.length !== entry.hashes.length ||
      check.mathBoxes.some(
        (box) =>
          !Number.isFinite(box.width) ||
          !Number.isFinite(box.height) ||
          box.width <= 0 ||
          box.height <= 0,
      )
    )
      problems.push(`${entry.slideId}:${entry.durableId}:native-math-evidence-mismatch`)
  }
  return {
    ...base,
    status: problems.length ? 'failed' : 'passed',
    detail: JSON.stringify({ engine: receipt.engine, equationCount: count, problems }),
  }
}
interface SourceRecord {
  researchTables?: import('./presentation-source-tables').ParsedSourceTable[]
  researchPassages?: { id: string; text: string; research: import('@neuprose/pipelines/slides').ResearchLocation }[]
  runId: string
  scope: ConversationScope
  source: PresentationSourceSnapshot
  prompt: string
  promptResourceId: string
  sourceResourceId: string
  promptHash: string
  sourceHash: string
  destinationResourceId: string
  destinationPath: string
  lockToken: string
  mode: 'native' | 'image-guided'
  pageReferencesAvailable?: boolean
  modeReason?: string
  routingHash: string
  originalAssets: OriginalAssetRecord[]
}
type OriginalAssetRecord = Omit<SourceAssetSnapshot, 'bytesBase64' | 'resourceId'> & {
  resourceId: string
  sourceResourceId: string
  research?: import('@neuprose/pipelines/slides').ResearchLocation
}
interface AssetRecord {
  research?: import('@neuprose/pipelines/slides').ResearchLocation
  resourceId: string
  runId: string
  path: string
  sha256: string
  mime: string
  width: number
  height: number
  purpose: string
  planId?: string
  slideId?: string
  specificationHash?: string

  producer?: { backend: 'neuprose-image'; provider: string; model: string }
  semanticSource?: SourceAssetSnapshot['semanticSource']
  cropSource?: SourceAssetSnapshot['cropSource']
  preserveOriginal?: boolean
}
interface InterpretedReference {
  runId: string
  slideId: string
  resourceId: string
  assetHash: string
  planId?: string
  description: string
}
interface ImagePreviewRecord {
  previewId: string
  runId: string
  planId: string
  workspaceId: string
  documentId?: string
  conversationId?: string
  stage?: 'style-sample' | 'full-deck'
  previewRevision: string
  fileHash: string
  state: 'preview' | 'feedback' | 'style-approved' | 'approved'
  feedbackRevision?: string
  approvedRevision?: string
  styleAnchorResourceIds?: string[]
  pages: {
    slideId: string
    pptxSlideId: string
    sourceResourceId: string
    imageSha256: string
  }[]
  approvedPages?: { slideId: string; resourceId: string; imageSha256: string; notes: string }[]
}
interface NativeSampleRefinementRound {
  feedbackToolCallId: string
  feedback?: string
  feedbackRevision: string
  reviewedRevision: string
  reviewedImageSha256: string
  baselineRevision?: string
  baselineSnapshotId: string
  baselineImageSha256: string
  findings: NativeVisualFinding[]
  attempts: { revision: string; imageSha256: string; comparison: NativeRefinementComparison }[]
  disposition?: 'improved' | 'unresolved'
}
interface NativeSampleRecord {
  sampleSlideId?: string
  sampleSlideSemanticHash?: string
  templateSha256?: string
  templatePageIndex?: number
  sampleId: string
  runId: string
  planId: string
  workspaceId: string
  state: 'preparing' | 'feedback' | 'approved'
  feedbackRevision?: string

  feedbackReviewToolCallId?: string

  feedbackRefinementHash?: string

  feedbackRequest?: {
    text: string; reviewedRevision: string; reviewedImageSha256?: string; baselineSnapshotId?: string; specific: boolean
    guardAttempts?: { revision: string; imageSha256: string; comparison: NativeRefinementComparison }[]
  }

  refinementHistory?: NativeSampleRefinementRound[]

  minorRefinement?: {
    revision: string
    imageSha256?: string
    unchangedReviews: number
    baselineSnapshotId?: string
    findings?: NativeVisualFinding[]
    attempts?: { revision: string; imageSha256: string; comparison: NativeRefinementComparison }[]

    previousRounds?: NativeSampleRefinementRound[]
    disposition?: 'improved' | 'accepted-unimproved'
  }

  unresolvedMajor?: { reviewId: string; revision: string; pages: NativeVisualPageResult[] }
  approvedRevision?: string
  approvedToolCallId?: string
  approvedPlanId?: string

  carriedFromPlanId?: string
}
type NativeSampleApprovalWithReference = NativeSampleApprovalReceipt & {
  refinementStatus?: 'improved' | 'accepted-unimproved'
  reference?: {
    snapshotId: string
    sha256: string
    slideId: string
    planHash: string
    ledgerHash: string
  }
}
interface Image2PptPublicationRecord {
  runId: string
  scope: ConversationScope
  image2pptRunId: string
  planId: string
  workspaceId: string
  approvedRevision: string
  publishToolCallId?: string
  receipt: Image2PptPublishReceipt
}
interface Image2PptPublicationAttempt {
  runId: string
  scope: ConversationScope
  image2pptRunId: string
  planId: string
  approvedRevision: string
  artifactSha256: string
  state: 'in_flight' | 'not_committed' | 'completed'
}
interface NativeRecord {
  nativeRef: string
  draftId: string
  rootTaskId: string
  artifactHash: string
  scene?: Scene
  slideIds: string[]
  targetWorkspaceId: string
  targetRevision: string
  objectMap: SceneNativeResult['objectMap']
  diagnostics: SceneNativeResult['diagnostics']
  checks: SceneNativeResult['checks']
  compiledIds: string[]
  slideMap: Record<string, string>
  fingerprint?: { fontManifestHash?: string; rendererVersion?: string }
}
interface PlanValidationReceipt {
  version: 1
  context: PresentationContext
  scope: ConversationScope
  binding: AgentWorkspaceBinding
  sourceResourceId: string
  sourceHash: string
  promptHash: string
  proposalResourceId: string
  proposalHash: string
  operationId: string
  digest: string
  sequence: number
}
interface PlanValidationRejection extends PlanValidationReceipt {
  phase: 'plan-grounding'
  effect: 'none'
  code: 'SOURCE_UNVERIFIED' | 'DATA_INVALID'
}
interface PlanRegistrationReceipt extends PlanValidationReceipt {
  phase: 'plan-registration'
  fresh: true
  planId: string
}
interface PlanValidationAttempt {
  context: PresentationContext
  source: SourceRecord
  binding: AgentWorkspaceBinding
  proposalResourceId: string
  proposalHash: string
  before: PresentationOperationEvidence
}
interface PublishAdmissionReceipt {
  version: 1
  context: PresentationContext
  scope: ConversationScope
  binding: AgentWorkspaceBinding
  sourceResourceId: string
  sourceHash: string
  promptHash: string
  operationId: string
  digest: string
  sequence: number
  draftId: string
  draftRevision: number
  planId: string
  subjectHash: string
  mode: 'new'
  slideIds: readonly string[]
  validationReceiptId: string
}
interface PublishAdmissionRejection extends PublishAdmissionReceipt {
  phase: 'new-publish-page-check'
  effect: 'none'
  code: 'INVALID_ATTESTATION'
}
interface PublishAdmissionAccepted extends PublishAdmissionReceipt {
  phase: 'new-publish-committed'
  effect: 'committed'
  fresh: true
  commitId: string
  targetRevision: string
}
interface DraftAdmissionReceipt {
  version: 1
  context: PresentationContext
  scope: ConversationScope
  binding: AgentWorkspaceBinding
  sourceResourceId: string
  sourceHash: string
  promptHash: string
  operationId: string
  digest: string
  sequence: number
  planId: string
}
interface DraftAdmissionRejection extends DraftAdmissionReceipt {
  phase: 'draft-admission'
  effect: 'none'
  code: 'INVALID_ARGUMENT' | 'TARGET_REQUIRED'
  input: { planId: string; mode: 'new' | 'modify'; targetWorkspaceId?: string }
}
interface DraftRegistrationReceipt extends DraftAdmissionReceipt {
  phase: 'draft-registration'
  fresh: true
  draftId: string
  mode: 'new' | 'modify'
  targetWorkspaceId?: string
  baseRevision?: string
}
const sha = (value: string | Uint8Array) => createHash('sha256').update(value).digest('hex')
const id = /^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$/
const normalize = (value: string) => value.replace(/\s+/g, ' ').trim()
const samePresentationScope = (
  a: ConversationScope | undefined,
  b: ConversationScope | undefined,
) =>
  !!a &&
  !!b &&
  (['accountScope', 'documentId', 'workspaceId', 'conversationId'] as const).every(
    (key) => a[key] === b[key],
  )
const samePresentationBinding = (
  a: AgentWorkspaceBinding | undefined,
  b: AgentWorkspaceBinding | undefined,
) =>
  !!a &&
  !!b &&
  a.documentId === b.documentId &&
  a.workspaceId === b.workspaceId &&
  a.kind === b.kind &&
  a.hostEpoch === b.hostEpoch
const samePlanContext = (a: PresentationContext, b: PresentationContext) =>
  (
    ['taskId', 'rootTaskId', 'runId', 'actor', 'authorizationBindingId', 'operationKey'] as const
  ).every((key) => a[key] === b[key])
function fail(code: string, message: string): never {
  throw new RuntimeError(code, message, 'may-have-occurred')
}
function isTransientVisualReviewError(error: unknown): boolean {
  const transientStatuses = [408, 425, 429, 500, 502, 503, 504]
  const transientNetwork = /\b(?:ECONNRESET|ECONNREFUSED|ECONNABORTED|ESOCKETTIMEDOUT|ENOTFOUND|ETIMEDOUT|EAI_AGAIN|EPIPE|UND_ERR_[A-Z_]+)\b|fetch failed|network error|socket hang up|other side closed|connection error|terminated|timed out|timeout/i
  const seen = new Set<object>()
  let transient = false
  let current = error
  for (let depth = 0; depth < 5; depth++) {
    if (!current || typeof current !== 'object' || seen.has(current)) break
    seen.add(current)
    const { name, code: rawCode, message: rawMessage, httpStatus, status, statusCode, cause } = current as Record<string, unknown>
    const code = typeof rawCode === 'string' ? rawCode : ''
    const message = typeof rawMessage === 'string' ? rawMessage : ''
    if (name === 'AbortError' || /^(?:ABORT_ERR|CANCELLED|OPERATION_CANCELLED|CAPABILITY_DENIED|QA_STALE|MODEL_ROUTE_CHANGED)$/.test(code) ||
        /\b(?:OPERATION_CANCELLED|abort(?:ed)?|cancel(?:led|ed|lation)?|stale)\b/i.test(message)) return false
    const messageStatuses = [...message.matchAll(/(?:HTTP\s+|status[:=\s]+|(?:Media|Image)\s+(?:analysis|upload)\s+failed:\s*)(\d{3})\b/gi)]
      .map((match) => Number(match[1]))
    const statuses = [httpStatus, status, statusCode, ...messageStatuses].map((value) =>
      typeof value === 'number' || typeof value === 'string' ? Number(value) : NaN)
    const clientConfigError = /unauthorized|forbidden|invalid[_\s-]?api[_\s-]?key/i
    if (statuses.some((value) => [400, 401, 403].includes(value)) ||
        /^\s*(400|401|403)\b/.test(message) || clientConfigError.test(message) ||
        clientConfigError.test(code)) return false
    transient ||= statuses.some((value) => transientStatuses.includes(value)) ||
      name === 'TimeoutError' || transientNetwork.test(code) || transientNetwork.test(message)
    current = cause
  }
  return transient
}
function object(value: unknown): Record<string, any> {
  if (!value || typeof value !== 'object' || Array.isArray(value))
    fail('DATA_INVALID', 'Expected an object')
  return value as Record<string, any>
}
function exact(value: Record<string, unknown>, allowed: string[], path = '$') {
  const unknown = Object.keys(value).filter((key) => !allowed.includes(key))
  if (unknown.length)
    fail(
      'DATA_INVALID',
      `Unexpected plan field at ${path}: unknown=${JSON.stringify(unknown)}; allowed=${JSON.stringify(allowed)}`,
    )
}

function excludesImageGeneration(prompt: string): boolean {
  return /(?:不要|无需|不需要|不用|禁止|不调用|不使用)\s*(?:调用|使用)?\s*(?:生图|绘图|图像生成|图片生成|生成图片|生成图像|image\s+generation)|(?:do not|don't|never|no)\s+(?:use\s+)?(?:image generation|generate images?)/i.test(prompt)
}

function requestsSampleApproval(prompt: string): boolean {
  return /(?:样张|樣張|样稿|樣稿|样例|預覽|预览).{0,20}(?:我确认|我確認|我审核|我審核|确认后|確認後|确认再|確認再)|(?:让我|讓我|等我|待我|给我|給我).{0,10}(?:确认|確認|审核|審核).{0,10}(?:样张|樣張|样稿|樣稿|预览|預覽)|\b(?:approve|confirm|review)\b.{0,25}\b(?:sample|preview)\b|\b(?:sample|preview)\b.{0,25}\b(?:my approval|my confirmation)\b/iu.test(prompt)
}
const proposalIdentifier = {
  type: 'string',
  minLength: 1,
  maxLength: 128,
  pattern: id.source,
} as const
const proposalText = (maxLength: number) => ({
  type: 'string',
  minLength: 1,
  maxLength,
  pattern: '\\S',
})

const planProposalSchema = {
  $schema: 'https://json-schema.org/draft/2020-12/schema',
  $id: 'urn:neuprose:ppt-plan-proposal:1',
  type: 'object',
  properties: {
    pageReferences: {
      type: 'boolean',
      description: 'Set true when this plan needs generated full-page visual references. Independent illustrations do not need this. Requires image generation and vision.',
    },
    title: proposalText(512),
    slides: {
      type: 'array',
      minItems: 1,
      maxItems: 200,
      items: {
        type: 'object',
        properties: {
          id: proposalIdentifier,
          title: proposalText(512),
          purpose: proposalText(1000),
          claimIds: {
            type: 'array',
            items: proposalIdentifier,
            description:
              'Each claim assigned to a slide becomes a mandatory verbatim native object on that slide. Avoid assigning the same claim to multiple pages as filler; repeat it only when the same wording is needed on each page, and use page-specific conclusions for summaries.',
          },
          datasetIds: {
            type: 'array',
            items: proposalIdentifier,
            description:
              'Use exact host dataset IDs already selected in the root datasetIds of this plan. A page cannot reference a dataset that the root plan has not selected.',
          },
          assetIds: { type: 'array', items: proposalIdentifier },
          pageType: {
            type: 'string',
            enum: [...SLIDE_PAGE_TYPES],
            description:
              'Optional semantic page role: cover, toc, divider, content, data, comparison, timeline, closing.',
          },
          layoutVariant: {
            ...proposalText(64),
            enum: Object.values(SLIDE_LAYOUT_VARIANTS).flat(),
            description:
              'Optional layout template (e.g. cover_magazine, three_column_cards, left_text_right_image, hero_big_number, chart_with_insight, bento_metrics_grid, two_column_comparison, timeline_horizontal, closing_summary_takeaways).',
          },
          visualIntent: {
            ...proposalText(500),
            description:
              'Optional concise visual composition plan describing hierarchy, whitespace, diagram/chart focus, and key visual anchor for this page.',
          },
        },
        required: ['id', 'title', 'purpose', 'claimIds'],
        additionalProperties: false,
      },
    },
    claims: {
      type: 'array',
      minItems: 1,
      maxItems: 2000,
      items: {
        type: 'object',
        properties: {
          id: proposalIdentifier,
          text: {
            ...proposalText(16000),
            description:
              'An exact contiguous excerpt from the selected admitted source after whitespace normalization. Copy source wording; do not replace separate table cells with a newly written summary sentence.',
          },
          sourceId: {
            ...proposalIdentifier,
            description:
              'Use the stable alias "request" for the current human instruction or "source" for the current document, or copy the exact resourceId from office_get_context.sources. The host binds aliases to this task and still checks the exact excerpt. A context referenceId or documentId is not a source resourceId.',
          },
          tableRow: {
            type: 'object',
            properties: {
              tableId: proposalIdentifier,
              rowIndex: { type: 'integer', minimum: 0, maximum: 1999 },
            },
            required: ['tableId', 'rowIndex'],
            additionalProperties: false,
            description:
              'Optional explicit native-table representation of this complete source-row excerpt. Copy tableId from office_get_context.sourceTables and its zero-based rowIndex; the host verifies the full source table and fixes the required native table element identity. Omit for ordinary prose.',
          },
        },
        required: ['id', 'text', 'sourceId'],
        additionalProperties: false,
      },
    },
    datasetIds: {
      type: 'array',
      maxItems: 200,
      uniqueItems: true,
      items: proposalIdentifier,
      description:
        'Select exact IDs from office_get_context.datasets before referencing them in slides[].datasetIds. A host dataset is available to this plan only after it appears in this root selection.',
    },
    assetIds: { type: 'array', maxItems: 500, uniqueItems: true, items: proposalIdentifier },
    canvas: {
      type: 'object',
      properties: {
        width: { type: 'number', minimum: 100, maximum: 4000 },
        height: { type: 'number', minimum: 100, maximum: 4000 },
        unit: { const: 'pt' },
      },
      required: ['width', 'height', 'unit'],
      additionalProperties: false,
    },
    designSpec: {
      type: 'object',
      description:
        'Optional global visual design specification locking aesthetic preset, 60-30-10 #RRGGBB palette, typography hierarchy, and deck visual rules across all slides.',
      properties: {
        stylePreset: { type: 'string', enum: [...SLIDE_STYLE_PRESET_IDS] },
        aestheticDirection: proposalText(500),
        palette: {
          type: 'object',
          properties: {
            background: proposalText(16),
            text: proposalText(16),
            primaryAccent: proposalText(16),
            secondaryAccent: proposalText(16),
            cardBackground: proposalText(16),
            border: proposalText(16),
          },
          additionalProperties: false,
        },
        titleFontStyle: proposalText(300),
        bodyFontStyle: proposalText(300),
        visualRules: proposalText(800),
      },
      additionalProperties: false,
    },
  },
  required: ['title', 'slides', 'claims'],
  additionalProperties: false,
}
export function presentationPlanProposalJsonSchema(): Record<string, unknown> {
  return structuredClone(planProposalSchema)
}
function string(value: unknown, max = 16000): string {
  if (typeof value !== 'string' || !value.trim() || value.length > max)
    fail('DATA_INVALID', 'Expected bounded nonempty text')
  return value
}
function identifier(value: unknown): string {
  const result = string(value, 128)
  if (!id.test(result)) fail('DATA_INVALID', 'Invalid stable object identity')
  return result
}
function settings(userData: string): AiSettings {
  return loadElectronAiSettings(join(userData, 'ai-settings.json'))
}
function routingHash(config: AiSettings): string {
  return sha(
    JSON.stringify(
      ['image', 'analysis'].map((capability) => {
        const active = activeMediaConfig(config, capability as 'image' | 'analysis')
        return active
          ? {
              provider: active.provider,
              baseUrl: active.config.baseUrl,
              imageModel: active.config.imageModel,
              analysisModel: active.config.analysisModel,
              analysisThinking: active.config.analysisThinking,
            }
          : null
      }),
    ),
  )
}
function fixedPageCount(prompt: string): number | undefined {
  const count = requestedPresentationPageCount(prompt)
  if (count === undefined) return undefined
  if (count < 1 || count > 200)
    fail('DATA_INVALID', 'Requested page count exceeds supported budget')
  return count
}
export { requestedPresentationNativeKinds, type RequestedPresentationNativeKind } from './presentation-native-kinds'
export { withSceneElementRefs } from './native-layout-findings'

export function checkRequestedPresentationObjects(
  prompt: string,
  result: Pick<SceneNativeResult, 'scene' | 'objectMap' | 'opened'>,
): {
  passed: boolean
  required: RequestedPresentationNativeKind[]
  missing: RequestedPresentationNativeKind[]
} {
  const required = requestedPresentationNativeKinds(prompt)
  const nativeFor = (slideId: string, elementId: string) => {
    const map = result.objectMap.find(
      (entry) => entry.slideId === slideId && entry.semanticId === elementId,
    )
    if (!map) return undefined
    const page = result.opened.deck.slides.find(
      (slide) => slideDurableId(slide) === map.nativeSlideId,
    )
    return page?.elements.find((element) => matchesElementRef(element, map.nativeId))
  }
  const has = (kind: RequestedPresentationNativeKind) =>
    result.scene.slides.some((page) => {
      if (kind === 'flow')
        return page.elements.some((element) => {
          if (element.type !== 'connector' || element.fromId === element.toId) return false
          const from = page.elements.find(
              (node) => node.id === element.fromId && node.type === 'shape',
            ),
            to = page.elements.find((node) => node.id === element.toId && node.type === 'shape'),
            line = nativeFor(page.id, element.id)
          return (
            !!from &&
            !!to &&
            !!nativeFor(page.id, from.id) &&
            !!nativeFor(page.id, to.id) &&
            !!line?.connection?.start &&
            !!line.connection.end
          )
        })
      return page.elements.some((element) => {
        const native = nativeFor(page.id, element.id)
        if (kind === 'table')
          return (
            element.type === 'table' &&
            native?.type === 'table' &&
            native.rows.length > 0 &&
            native.colWidths.length > 0 &&
            native.rows.some((row) => row.length > 0)
          )
        if (kind === 'chart')
          return (
            element.type === 'chart' &&
            native?.type === 'chart' &&
            native.chart.categories.length > 0 &&
            native.chart.series.some((series) =>
              series.values.some((value) => typeof value === 'number' && Number.isFinite(value)),
            )
          )
        return (
          element.type === 'equation' &&
          !!native &&
          /\bm:oMath(?:Para)?\b/.test(native.anchor.originalXml)
        )
      })
    })
  const missing = required.filter((kind) => !has(kind))
  return { passed: missing.length === 0, required, missing }
}
async function rasterizeExportSvg(
  svg: string,
  width: number,
  height: number,
  fontCss?: string,
): Promise<Uint8Array> {
  if (svg.length > 16_000_000 || width < 1 || height < 1 || width > 4096 || height > 4096)
    fail('RENDER_FAILED', 'Exported SVG exceeds the raster budget')
  const { BrowserWindow } = await import('electron')
  const window = new BrowserWindow({
    show: false,
    frame: false,
    useContentSize: true,
    width: Math.ceil(width),
    height: Math.ceil(height),
    webPreferences: {
      sandbox: true,
      contextIsolation: true,
      nodeIntegration: false,
      backgroundThrottling: false,
    },
  })
  try {
    const documentSvg = fontCss
      ? svg.replace(
          /<svg\b[^>]*>/i,
          (tag) =>
            `${tag}<style type="text/css"><![CDATA[${fontCss.replace(/\]\]>/g, '] ]>')}]]></style>`,
        )
      : svg
    const image = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(documentSvg)}`
    const html = `<!doctype html><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; font-src data:; style-src 'unsafe-inline'"><style>html,body{margin:0;width:100%;height:100%;overflow:hidden;background:white}img{display:block;width:100%;height:100%}</style><img src="${image}">`
    await window.loadURL(`data:text/html;charset=utf-8,${encodeURIComponent(html)}`)
    await window.webContents.executeJavaScript(
      '(async()=>{await Promise.all([...document.images].map(image=>image.decode()));await document.fonts.ready;await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));return true})()',
    )
    return new Uint8Array((await window.webContents.capturePage()).toPNG())
  } finally {
    if (!window.isDestroyed()) window.destroy()
  }
}

function exportPagePng(
  page: { png: string } | { svg: string },
  deck: { widthPx: number; heightPx: number; fontCss?: string },
): Uint8Array | Promise<Uint8Array> {
  return 'png' in page ? new Uint8Array(Buffer.from(page.png, 'base64'))
    : rasterizeExportSvg(page.svg, deck.widthPx, deck.heightPx, deck.fontCss)
}

async function renderPptxToPngs(pptxPath: string, outDir: string): Promise<string[]> {
  await mkdir(outDir, { recursive: true })
  const tempPdfPath = resolve(outDir, `.image2ppt-${randomUUID()}.pdf`)
  const outputs: string[] = []
  try {
    const { exportSlidesPdfHeadless } = await import('../../../slides/src/main/slides-main')
    await exportSlidesPdfHeadless(pptxPath, tempPdfPath, 300_000, async (deck) => {
      for (const [index, page] of deck.pages.entries()) {
        const bytes = await exportPagePng(page, deck)
        if (!bytes.byteLength) fail('RENDER_FAILED', `Host renderer returned an empty PNG for slide ${index + 1}`)
        const output = resolve(outDir, `slide_${String(index + 1).padStart(2, '0')}.png`)
        await writeFile(output, bytes, { flag: 'wx' })
        outputs.push(output)
      }
    })
    if (!outputs.length) fail('RENDER_FAILED', 'Host renderer returned no slide PNGs')
    for (const output of outputs) {
      const info = await stat(output)
      if (!info.isFile() || !info.size) fail('RENDER_FAILED', 'A host-rendered slide PNG is missing or empty')
    }
    return outputs
  } finally {
    await rm(tempPdfPath, { force: true })
  }
}

export function extractPresentationSourceDatasets(text: string, sourceId: string): SceneDataset[] {
  const datasets: SceneDataset[] = []
  const lines = text.replace(/\r\n?/g, '\n').split('\n')
  const row = (line: string, delimiter: string): string[] | undefined => {
    if (delimiter === '|')
      return line
        .trim()
        .replace(/^\|/, '')
        .replace(/\|$/, '')
        .split('|')
        .map((value) => value.trim())
    const cells: string[] = []
    let cell = '',
      quoted = false
    for (let i = 0; i < line.length; i++) {
      const c = line[i]!
      if (c === '"') {
        if (quoted && line[i + 1] === '"') {
          cell += '"'
          i++
        } else quoted = !quoted
      } else if (c === delimiter && !quoted) {
        cells.push(cell.trim())
        cell = ''
      } else cell += c
    }
    if (quoted) return undefined
    cells.push(cell.trim())
    return cells
  }
  for (let start = 0; start < lines.length; start++) {
    const first = lines[start]!.trim()
    const delimiter = first.includes('|')
      ? '|'
      : first.includes('\t')
        ? '\t'
        : first.includes(',')
          ? ','
          : undefined
    if (!delimiter) continue
    const header = row(first, delimiter)
    if (!header || header.length < 2 || header.length > 12 || header.some((cell) => !cell)) continue
    let cursor = start + 1
    if (
      delimiter === '|' &&
      lines[cursor] &&
      row(lines[cursor]!, delimiter)?.every((cell) => /^:?-{3,}:?$/.test(cell))
    )
      cursor++
    const data: string[][] = []
    let valid = true
    for (; cursor < lines.length; cursor++) {
      const line = lines[cursor]!.trim()
      if (!line || !line.includes(delimiter)) break
      const cells = row(line, delimiter)
      if (
        !cells ||
        cells.length !== header.length ||
        !cells[0] ||
        cells
          .slice(1)
          .some(
            (value) =>
              !/^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?$/.test(value) ||
              !Number.isFinite(Number(value)),
          )
      ) {
        valid = false
        continue
      }
      if (data.length >= 2000) {
        valid = false
        continue
      }
      data.push(cells)
    }
    start = cursor - 1
    if (!valid || !data.length) continue
    const content = JSON.stringify({ header, data })
    datasets.push({
      id: `dataset:${sha(content).slice(0, 24)}`,
      categories: data.map((cells) => cells[0]!),
      series: header
        .slice(1)
        .map((name, column) => ({ name, values: data.map((cells) => Number(cells[column + 1])) })),
      unit: '',
      sourceIds: [sourceId],
    })
  }
  return datasets
}

export function verifyGroundedPresentationPlan(
  record: Pick<
    SourceRecord,
    'prompt' | 'promptResourceId' | 'sourceResourceId' | 'source' | 'mode' | 'runId'
  > & Pick<SourceRecord, 'researchPassages' | 'researchTables'> & { originalAssets?: OriginalAssetRecord[] },
  proposal: PresentationJson,
  policyOptions: { designQuality?: boolean; nativeVisualReview?: boolean } = {},
): VerifiedPresentationPlan {
  const input = object(proposal)
  exact(input, Object.keys(planProposalSchema.properties))
  if (input.pageReferences !== undefined && typeof input.pageReferences !== 'boolean')
    fail('DATA_INVALID', 'pageReferences must be a boolean')
  const title = string(input.title, planProposalSchema.properties.title.maxLength)
  if (
    !Array.isArray(input.slides) ||
    !input.slides.length ||
    input.slides.length > planProposalSchema.properties.slides.maxItems
  )
    fail('DATA_INVALID', 'A plan requires 1..200 pages')
  const count = fixedPageCount(record.prompt)
  if (count !== undefined && count !== input.slides.length)
    fail('DATA_INVALID', 'Page count differs from the human request')
  if (
    !Array.isArray(input.claims) ||
    !input.claims.length ||
    input.claims.length > planProposalSchema.properties.claims.maxItems
  )
    fail('DATA_INVALID', 'Plan must contain source-grounded claims')
  const sourceText = new Map([
    [record.promptResourceId, record.prompt],
    [record.sourceResourceId, record.source.text],
    ...(record.researchPassages ?? []).map(p => [p.id, p.text] as [string, string]),
  ])
  const normalizedSourceText = new Map(
    [...sourceText].map(([sourceId, text]) => [sourceId, normalize(text)]),
  )
  const parsedTables = [
    ...(record.researchTables ?? []),
    ...parsePresentationSourceTables(record.prompt, record.promptResourceId),
    ...(record.source.complete === true
      ? parsePresentationSourceTables(record.source.text, record.sourceResourceId)
      : []),
  ]
  const boundTables = new Map<string, SceneSourceTable>()
  const claimIds: string[] = []
  const claimDiagnostics: string[] = []
  let unverifiedClaimCount = 0
  const addClaimDiagnostic = (message: string) => {
    unverifiedClaimCount++
    if (claimDiagnostics.length < 20) claimDiagnostics.push(message)
  }
  const checkedClaims = input.claims.map((raw: unknown, index: number) => {
    const claim = object(raw)
    exact(
      claim,
      Object.keys(planProposalSchema.properties.claims.items.properties),
      `$.claims[${index}]`,
    )
    const claimId = identifier(claim.id)
    claimIds.push(claimId)
    let text = string(
      claim.text,
      planProposalSchema.properties.claims.items.properties.text.maxLength,
    )
    const selectedSourceId = identifier(claim.sourceId),
      sourceId = selectedSourceId === 'request' ? record.promptResourceId
        : selectedSourceId === 'source' ? record.sourceResourceId : selectedSourceId
    if (!sourceText.has(sourceId)) {
      addClaimDiagnostic(`Claim ${claimId} names an unknown source. Use sourceId "request" for the current user request or "source" for the current document, then copy an exact excerpt.`)
      return null
    }

    if (record.mode === 'native' && claim.tableRow && typeof claim.tableRow === 'object' && !Array.isArray(claim.tableRow)) {
      const binding = claim.tableRow as Record<string, unknown>
      const tableId = binding.tableId
      const rowIndex = binding.rowIndex
      if (typeof tableId === 'string' && typeof rowIndex === 'number') {
        const parsed = parsedTables.find((entry) => entry.table.id === tableId)
        const canonical = canonicalizeSourceTableRowClaim(parsed, { sourceId, tableId, rowIndex, text })
        if (
          canonical &&
          (!(normalizedSourceText.get(sourceId) ?? '').includes(normalize(text)) ||
            !sourceTableClaimMatchesRow(parsed!, rowIndex, text))
        )
          text = canonical.text
      }
    }
    if (record.researchPassages?.some(p => p.id === sourceId)
        ? !containsResearchQuote(sourceText.get(sourceId)!, text)
        : !(normalizedSourceText.get(sourceId) ?? '').includes(normalize(text))) {
      addClaimDiagnostic(`Claim ${claimId} is not an exact admitted source excerpt`)
      return null
    }
    let tableRow: { tableId: string; rowIndex: number } | undefined
    if (claim.tableRow !== undefined) {
      const binding = object(claim.tableRow)
      exact(binding, ['tableId', 'rowIndex'], `$.claims[${index}].tableRow`)
      const tableId = identifier(binding.tableId),
        rowIndex = binding.rowIndex
      const parsed = parsedTables.find((entry) => entry.table.id === tableId)
      if (
        !parsed ||
        parsed.table.sourceId !== sourceId ||
        !Number.isSafeInteger(rowIndex) ||
        rowIndex < 0 ||
        rowIndex >= parsed.table.rows.length ||
        !sourceTableClaimMatchesRow(parsed, rowIndex, text)
      ) {
        const sameSource = parsed?.table.sourceId === sourceId ? parsed : undefined
        const expectedRow = sameSource && Number.isSafeInteger(rowIndex) && rowIndex >= 0
          ? sameSource.rawRows[rowIndex]
          : undefined
        const matchingRows = sameSource?.rawRows.flatMap((_, index) =>
          sourceTableClaimMatchesRow(sameSource, index, text) ? [index] : [],
        ) ?? []
        addClaimDiagnostic(
          `Claim ${claimId} does not identify a complete row of the selected authorized source table. ` +
            'Use a host-published tableId from this source, a zero-based rowIndex (0 is the header), and copy the entire original row including its separators.' +
            (expectedRow === undefined ? '' : ` Expected source row: ${JSON.stringify(expectedRow.length > 256 ? `${expectedRow.slice(0, 256)}...[truncated]` : expectedRow)}.`) +
            (matchingRows.length ? ` The submitted text matches rowIndex ${matchingRows.slice(0, 10).join(', ')} in this table.` : ''),
        )
        return null
      }
      tableRow = { tableId, rowIndex }
      boundTables.set(tableId, parsed.table)
    }
    return {
      id: claimId,
      text,
      sourceIds: [sourceId],
      required: true,
      ...(tableRow ? { tableRow } : {}),
    }
  })
  if (new Set(claimIds).size !== claimIds.length)
    fail('DATA_INVALID', 'Claim identities must be unique')
  if (unverifiedClaimCount) {
    const omitted = unverifiedClaimCount - claimDiagnostics.length
    fail(
      'SOURCE_UNVERIFIED',
      claimDiagnostics.join('\n') + (omitted
        ? `\n${omitted} additional unverified claim(s) omitted; fix the listed claims and resubmit to see the rest.`
        : ''),
    )
  }
  const claims = checkedClaims.filter((claim): claim is NonNullable<typeof claim> => claim !== null)
  for (const required of record.source.requiredTexts ?? [])
    if (!claims.some((c) => normalize(c.text).includes(normalize(required))))
      fail('SOURCE_UNVERIFIED', 'A host-pinned required source passage is missing')
  const selected = input.datasetIds ?? []
  if (
    !Array.isArray(selected) ||
    selected.length > planProposalSchema.properties.datasetIds.maxItems ||
    new Set(selected).size !== selected.length
  )
    fail('DATA_INVALID', 'Invalid dataset identities')
  const datasets = selected.map((datasetId: unknown) => {
    identifier(datasetId)
    const dataset = record.source.datasets?.find((d) => d.id === datasetId)
    if (!dataset) fail('SOURCE_UNVERIFIED', 'Dataset is absent from the native source snapshot')
    return {
      ...structuredClone(dataset),
      sourceIds:
        dataset.sourceIds.length && dataset.sourceIds.every((sourceId) => sourceText.has(sourceId))
          ? [...dataset.sourceIds]
          : [record.sourceResourceId],
    }
  })
  const sourceAssets = record.originalAssets ?? []
  const assetIds = input.assetIds ?? []
  if (
    !Array.isArray(assetIds) ||
    assetIds.length > planProposalSchema.properties.assetIds.maxItems ||
    new Set(assetIds).size !== assetIds.length
  )
    fail('DATA_INVALID', 'Invalid source asset identities')
  const selectedAssets = assetIds.map((resourceId: unknown) => {
    identifier(resourceId)
    const asset = sourceAssets.find((asset) => asset.resourceId === resourceId)
    if (!asset)
      fail('SOURCE_UNVERIFIED', 'Image is absent from the authorized original source resources')
    return asset
  })

  const promptWithoutOriginalExclusion = record.prompt.replace(
    /(?:不要|无需|不使用|未提供|没有|检查|核对|对比|对照|比较|比对|verify|check|compare|inspect).{0,12}(?:原图|原始图片|原始图像|原始logo|original\s+(?:image|logo|figure))/gi,
    '',
  )
  const originalRequested =
    /(?:使用|采用|保留|原样|复用|插入|嵌入|放入|use|preserve|keep).{0,24}(?:原图|原始图片|原始图像|原始logo|original\s+(?:image|logo|figure))|(?:原图|原始图片|原始图像|原始logo|original\s+(?:image|logo|figure)).{0,12}(?:保留|原样|嵌入|放入|使用)/i.test(
      promptWithoutOriginalExclusion,
    )
  // A named, individually verified figure can be reused without claiming that every
  // image in every document has been discovered. An unqualified preserve-all request
  // still needs whole-source coverage.
  const namedOriginals = sourceAssets.filter(a => a.research && [a.research.anchor === 'image' ? basename(a.research.sourcePath) : undefined,
    a.research.label && /(?:fig(?:ure)?\.?|图|圖|表|table)\s*[A-Z\d一二三四五六七八九十]/iu.test(a.research.label) ? a.research.label : undefined]
    .some(label => label && label.length > 1 && record.prompt.includes(label)))
  const onlyNamed = namedOriginals.length > 0 && !/(?:全部|所有|每[张幅張]|\b(?:all|every)\b)/i.test(record.prompt)
  if (originalRequested && !onlyNamed && record.source.assetCoverage?.complete !== true)
    fail(
      'SOURCE_ASSET_REQUIRED',
      'Original image discovery is incomplete or unknown; inspect host asset omissions before continuing',
    )
  if (
    originalRequested &&
    (!sourceAssets.length || (onlyNamed ? namedOriginals : sourceAssets).some((asset) => !assetIds.includes(asset.resourceId)))
  )
    fail('SOURCE_ASSET_REQUIRED', 'The human task requires the admitted original source images')
  const slides = input.slides.map((raw: unknown, index: number) => {
    const slide = object(raw)
    exact(
      slide,
      Object.keys(planProposalSchema.properties.slides.items.properties),
      `$.slides[${index}]`,
    )
    const slideId = identifier(slide.id)
    if (
      !Array.isArray(slide.claimIds) ||
      slide.claimIds.some((claimId: unknown) => !claims.some((c) => c.id === claimId))
    )
      fail('DATA_INVALID', 'Slide references an unknown claim')
    const datasetIds = slide.datasetIds ?? []
    if (
      !Array.isArray(datasetIds) ||
      datasetIds.some((datasetId: unknown) => !datasets.some((d) => d.id === datasetId))
    )
      fail('DATA_INVALID', 'Slide references an unknown dataset')
    const slideAssetIds = slide.assetIds ?? []
    if (
      !Array.isArray(slideAssetIds) ||
      slideAssetIds.some(
        (assetId: unknown) => !selectedAssets.some((asset) => asset.resourceId === assetId),
      )
    )
      fail('DATA_INVALID', 'Slide references an unknown source image')
    return {
      id: slideId,
      title: string(
        slide.title,
        planProposalSchema.properties.slides.items.properties.title.maxLength,
      ),
      purpose: string(
        slide.purpose,
        planProposalSchema.properties.slides.items.properties.purpose.maxLength,
      ),
      claimIds: [...new Set<string>(slide.claimIds)],
      datasetIds: [...new Set<string>(datasetIds)],
      assetIds: [...new Set<string>(slideAssetIds)],
      ...(slide.pageType !== undefined
        ? {
            pageType: string(slide.pageType, 32) as SlidePageType,
          }
        : {}),
      ...(slide.layoutVariant !== undefined
        ? {
            layoutVariant: string(slide.layoutVariant, 64) as SlideLayoutVariant,
          }
        : {}),
      ...(slide.visualIntent !== undefined
        ? {
            visualIntent: string(
              slide.visualIntent,
              planProposalSchema.properties.slides.items.properties.visualIntent.maxLength,
            ),
          }
        : {}),
    }
  })
  if (new Set(slides.map((s) => s.id)).size !== slides.length)
    fail('DATA_INVALID', 'Slide identities must be unique')
  if (record.mode === 'native') {

    for (const binding of inferCompleteSourceTableBindings(slides, claims, parsedTables)) {
      const claim = claims.find((value) => value.id === binding.claimId)!
      claim.text = binding.text
      claim.tableRow = { tableId: binding.table.id, rowIndex: binding.rowIndex }
      boundTables.set(binding.table.id, binding.table)
    }
  }
  const requirements: TrustedLedger['requirements'] = []
  for (const claim of claims) {
    const placements = slides.filter((s) => s.claimIds.includes(claim.id))
    if (!placements.length)
      fail('SOURCE_UNVERIFIED', `Required claim ${claim.id} has no visible native placement`)
    for (const slide of placements) {
      if (claim.tableRow) {
        const table = boundTables.get(claim.tableRow.tableId)!
        requirements.push({
          id: `table-row:${sha(JSON.stringify([slide.id, claim.id])).slice(0, 24)}`,
          slideId: slide.id,
          elementId: `table:${sha(JSON.stringify([slide.id, table.id])).slice(0, 24)}`,
          claimId: claim.id,
          kind: 'table-row',
          sourceTableId: table.id,
          sourceId: table.sourceId,
          sourceTableHash: table.tableHash,
          rowIndex: claim.tableRow.rowIndex,
          expectedCells: structuredClone(table.rows[claim.tableRow.rowIndex]),
          headerRows: 1,
          minFontPt: 10,
        })
      } else
        requirements.push({
          id: `text:${sha(JSON.stringify([slide.id, claim.id])).slice(0, 24)}`,
          slideId: slide.id,

          elementId:
            placements.length > 1
              ? `fact:${sha(JSON.stringify([slide.id, claim.id])).slice(0, 24)}`
              : `fact:${sha(claim.id).slice(0, 24)}`,
          claimId: claim.id,
          kind: 'exact-text',
          expectedText: claim.text,
          minFontPt: 10,
        })
    }
  }
  for (const dataset of datasets) {
    const placement = slides.find((s) => s.datasetIds.includes(dataset.id))
    if (!placement || !placement.claimIds.length)
      fail('SOURCE_UNVERIFIED', 'Every dataset needs a native chart and grounded caption')
    requirements.push({
      id: `chart:${sha(dataset.id).slice(0, 24)}`,
      slideId: placement.id,
      elementId: `chart:${sha(dataset.id).slice(0, 24)}`,
      claimId: placement.claimIds[0]!,
      kind: 'chart-data',
      dataRef: dataset.id,
    })
  }
  const sceneAssets = selectedAssets.map((asset) => ({
    id: `source-image:${sha(asset.resourceId).slice(0, 24)}`,
    resourceId: asset.resourceId,
    kind: asset.semanticSource.kind === 'unknown' ? 'source-figure' : asset.semanticSource.kind,
    sha256: asset.sha256,
    sourceIds: [record.sourceResourceId],
    preserveOriginal: true,
  }))
  for (const asset of selectedAssets) {
    const placement = slides.find((slide) => slide.assetIds.includes(asset.resourceId)),
      sceneAsset = sceneAssets.find((item) => item.resourceId === asset.resourceId)!
    if (!placement || !placement.claimIds.length)
      fail(
        'SOURCE_UNVERIFIED',
        'Every selected original image needs a planned page and grounded source context',
      )
    requirements.push({
      id: `image:${sha(asset.resourceId).slice(0, 24)}`,
      slideId: placement.id,
      elementId: `image:${sha(asset.resourceId).slice(0, 24)}`,
      claimId: placement.claimIds[0]!,
      kind: 'source-image',
      assetRef: sceneAsset.id,
    })
  }
  let canvas = { width: 960, height: 540, unit: 'pt' as const }
  if (input.canvas !== undefined) {
    const proposed = object(input.canvas)
    exact(proposed, Object.keys(planProposalSchema.properties.canvas.properties), '$.canvas')
    if (
      proposed.unit !== 'pt' ||
      !Number.isFinite(proposed.width) ||
      !Number.isFinite(proposed.height) ||
      proposed.width < planProposalSchema.properties.canvas.properties.width.minimum ||
      proposed.height < planProposalSchema.properties.canvas.properties.height.minimum ||
      proposed.width > planProposalSchema.properties.canvas.properties.width.maximum ||
      proposed.height > planProposalSchema.properties.canvas.properties.height.maximum
    )
      fail('DATA_INVALID', 'Invalid presentation canvas')
    canvas = { width: proposed.width, height: proposed.height, unit: 'pt' }
  }
  const ledger: TrustedLedger = {
    schemaVersion: '1.0',
    ledgerId: `ledger:${record.runId}`,
    revision: 1,
    sourceStatus: 'source-grounded',
    sources: [
      {
        id: record.promptResourceId,
        kind: 'user',
        label: 'Original human task',
        locator: record.promptResourceId,
      },
      {
        id: record.sourceResourceId,
        kind: 'document',
        label: record.source.title,
        locator: record.sourceResourceId,
        snapshotRevision: record.source.revision,
      },
      ...(record.researchPassages ?? []).map(p => ({ id: p.id, kind: 'document' as const,
        label: basename(p.research.sourcePath) + ' (' + researchSourceRole(p.research.sourcePath, record.source.researchSourceSelection) + ')',
        locator: p.research.sourcePath + ' · ' + p.research.anchor, snapshotRevision: p.research.sha256 })),
    ],
    claims,
    datasets,
    slideOrder: slides.map((s) => s.id),
    requirements,
    ...(boundTables.size ? { sourceTables: structuredClone([...boundTables.values()]) } : {}),
  }
  const requiredCheckIds = [
    'native-readback',
    'serialized-reopen',
    'relationships',
    'notes',
    'pixel-render',
    'font-availability',
    'glyph-coverage',
    'requested-native-objects',
    'source-assets',
    'formula-render',
    'layout',
  ]

  if (record.mode === 'native' && policyOptions.designQuality) requiredCheckIds.push('design-quality')
  if (record.mode === 'native' && policyOptions.nativeVisualReview) requiredCheckIds.push('visual-review')
  if (record.mode === 'image-guided') requiredCheckIds.push('reference-coverage', 'visual-review')
  const designValidation = validateAndResolvePresentationDesign(
    input.designSpec,
    slides,
    record.prompt,
    title,
  )
  if (designValidation.errors.length) {
    fail('DATA_INVALID', designValidation.errors.join('; '))
  }
  return {
    plan: {
      title,
      canvas,
      mode: record.mode,
      slides,
      ...(input.designSpec ? { designSpec: designValidation.designSpec } : {}),
      assets: sceneAssets,
      requiredNativeKinds: requestedPresentationNativeKinds(record.prompt),
    } as unknown as PresentationJson,
    ledger: ledger as unknown as PresentationJson,
    ledgerId: ledger.ledgerId,
    ledgerRevision: ledger.revision,
    orderedSlideIds: ledger.slideOrder,
    policy: { requiredCheckIds },
    capabilityHash: NATIVE_PRESENTATION_CAPABILITY_HASH,
  }
}

function exhaustedNativeRepairForPlan(
  store: PresentationControlStore,
  runId: string,
  planId: string,
): { slideId: string; draftId: string; revision: number; used: number; max: number; checks: readonly string[] } | undefined {
  const scope = store.get<{
    rootTaskId: string
    maxRepairRounds: number
    slideIndices: Readonly<Record<string, number>>
  }>('presentation-repair-scopes', runId)
  const plan = store.get<RegisteredPresentationPlan>('plans', planId)
  if (!scope || scope.rootTaskId !== runId || !Number.isSafeInteger(scope.maxRepairRounds) ||
      scope.maxRepairRounds < 0 || !scope.slideIndices || !plan || plan.rootTaskId !== runId)
    return undefined
  const pages = store.list<{
    rootTaskId: string
    pageIndex: number
    completedRounds: number
    pending?: unknown
    unresolvedCheckIds?: readonly string[]
    failure?: { draftId: string; revision: number; checkIds: readonly string[] }
  }>('presentation-repair-pages')
  for (const page of pages) {
    if (page.rootTaskId !== runId || page.pending || !page.failure ||
        !Number.isSafeInteger(page.pageIndex) || !Number.isSafeInteger(page.completedRounds) ||
        page.completedRounds < scope.maxRepairRounds ||
        !Array.isArray(page.failure.checkIds) || !page.failure.checkIds.length ||
        (page.unresolvedCheckIds && !page.unresolvedCheckIds.length)) continue
    const retained = store.get<PresentationDraft>('drafts', page.failure.draftId)
    if (!retained || retained.rootTaskId !== runId || retained.state === 'cancelled') continue
    const slideId = plan.orderedSlideIds.find((id, index) =>
      (Object.hasOwn(scope.slideIndices, id) ? scope.slideIndices[id] : index) === page.pageIndex,
    )
    if (!slideId) continue
    return { slideId, draftId: retained.draftId, revision: retained.revision,
      used: page.completedRounds, max: scope.maxRepairRounds,
      checks: page.unresolvedCheckIds ?? page.failure.checkIds }
  }
  return undefined
}

export function createAgentPresentationService(options: AgentPresentationServiceOptions) {
  function prepareDestinationDirectory(source: SourceRecord) {
    const directory = dirname(source.destinationPath)
    if (source.scope.projectWorkspaceId) {
      const root = options.projectDirectory?.(source.scope)
      if (!root || resolve(root) !== directory)
        fail('SAVE_CONFLICT', 'The project folder for this presentation is no longer available.')
    } else {
      mkdirSync(directory, { recursive: true })
    }
  }
  if (
    options.maxRepairRounds !== undefined &&
    (!Number.isSafeInteger(options.maxRepairRounds) || options.maxRepairRounds < 0)
  )
    fail('INVALID_ARGUMENT', 'Host maxRepairRounds must be a nonnegative safe integer')
  const store = createLedgerPresentationControlStore(options.ledger)
  const savePolicy = createPresentationSavePolicy({
    ledger: options.ledger,
    currentUntitled(scope) {
      const target = options.resolveCurrentTarget?.(scope)
      return target?.workspaceId === scope.workspaceId && target.session.path === ''
    },
    pipelineRecords: (runId) =>
      Boolean(store.get('native-samples', runId) || store.get('image-previews', runId)) ||
      ['drafts', 'native-artifacts'].some((collection) =>
        store
          .list<{ rootTaskId?: string }>(collection)
          .some((record) => record.rootTaskId === runId),
      ),
    publishedPipelineRequiresVerification(context) {
      if (!options.readCurrentPublication) {
        if (options.saveCurrentNative)
          fail(
            'SAVE_POLICY_UNKNOWN',
            'The current presentation publication provenance is unavailable',
          )
        return false
      }
      return slidesPublishedGenerationNeedsPipeline(
        options.readCurrentPublication(context.scope),
        context.scope.workspaceId,
        store,
      )
    },
  })
  type PixelRender = Awaited<ReturnType<NonNullable<AgentPresentationServiceOptions['renderNative']>>>
  type HeadlessPages = {
    pages: ({ svg: string } | { png: string })[]
    widthPx: number
    heightPx: number
    fontCss?: string
    formulaRendering?: FormulaRenderingReceipt
  }
  let recentHeadless: { identity: string; pages: HeadlessPages } | undefined
  const pixelRenders = new Map<string, { identity: string; result: PixelRender; size: number }>()
  let pixelRenderBytes = 0
  const pixelRenderLimit = 96 * 1024 * 1024
  const readPixelRender = (identity: string, slideIds: readonly string[]): PixelRender | undefined => {
    for (const [key, item] of pixelRenders) {
      if (item.identity !== identity) continue
      const pages = new Map(item.result.pageImages?.map((page) => [page.slideId, page]))
      if (!slideIds.every((id) => pages.has(id))) continue
      pixelRenders.delete(key)
      pixelRenders.set(key, item)
      return { ...item.result, pageImages: slideIds.map((id) => pages.get(id)!) }
    }
    return undefined
  }
  const rememberPixelRender = (identity: string, slideIds: readonly string[], result: PixelRender) => {
    const images = result.pageImages?.filter((image) => result.renderedSlideIds.includes(image.slideId))

    if (!images || !slideIds.every((id) => images.some((image) => image.slideId === id && image.bytes.byteLength)))
      return
    const size = images.reduce((sum, image) => sum + image.bytes.byteLength, 0)
    if (size > pixelRenderLimit) return
    const key = JSON.stringify([identity, [...new Set(images.map((page) => page.slideId))].sort()])
    pixelRenderBytes -= pixelRenders.get(key)?.size ?? 0
    pixelRenders.delete(key)
    pixelRenders.set(key, { identity, result: { ...result, pageImages: images }, size })
    pixelRenderBytes += size
    while (pixelRenders.size > 12 || pixelRenderBytes > pixelRenderLimit) {
      const oldest = pixelRenders.keys().next().value!
      pixelRenderBytes -= pixelRenders.get(oldest)!.size
      pixelRenders.delete(oldest)
    }
  }
  const compileAssets = new Map<string, { signature: string; hash: string; bytes: Uint8Array }>()
  let compileAssetBytes = 0
  const compileAssetLimit = 64 * 1024 * 1024
  const readCompileAsset = async (asset: AssetRecord): Promise<Uint8Array> => {
    const signature = ({ size, mtimeMs, ctimeMs, ino }: Awaited<ReturnType<typeof stat>>) =>
      `${size}:${mtimeMs}:${ctimeMs}:${ino}`
    const before = await stat(asset.path)
    if (!before.isFile()) fail('QA_STALE', 'Asset is not a regular file')
    const key = signature(before)
    const existing = compileAssets.get(asset.path)
    if (existing) {
      compileAssets.delete(asset.path)
      if (existing.signature === key && existing.hash === asset.sha256) {
        compileAssets.set(asset.path, existing)
        return existing.bytes
      }
      compileAssetBytes -= existing.bytes.byteLength
    }
    const bytes = await readFile(asset.path)
    const after = await stat(asset.path)
    const hash = sha(bytes)
    if (bytes.byteLength !== before.size || signature(after) !== key || hash !== asset.sha256)
      fail('QA_STALE', 'Asset changed')
    if (bytes.byteLength <= compileAssetLimit) {
      compileAssetBytes -= compileAssets.get(asset.path)?.bytes.byteLength ?? 0
      compileAssets.delete(asset.path)
      compileAssets.set(asset.path, { signature: key, hash, bytes })
      compileAssetBytes += bytes.byteLength
      while (compileAssets.size > 64 || compileAssetBytes > compileAssetLimit) {
        const oldest = compileAssets.keys().next().value!
        compileAssetBytes -= compileAssets.get(oldest)!.bytes.byteLength
        compileAssets.delete(oldest)
      }
    }
    return bytes
  }
  const taskScopes = new Map<string, ConversationScope>()
  const activeReference = (runId: string, slideId: string) => {
    const reference = store.get<InterpretedReference>('image-descriptions', `${runId}:${slideId}`)
    if (!reference) return undefined
    const asset = store.get<AssetRecord>('assets', reference.resourceId)
    if (
      !asset ||
      asset.runId !== runId ||
      asset.slideId !== slideId ||
      asset.purpose !== 'mockup' ||
      asset.planId !== reference.planId ||
      reference.runId !== runId ||
      reference.slideId !== slideId ||
      reference.assetHash !== asset.sha256 ||
      !existsSync(asset.path) ||
      sha(readFileSync(asset.path)) !== asset.sha256
    )
      fail('QA_STALE', 'The interpreted page reference no longer matches its original image bytes')
    return { reference, asset }
  }
  const referenceManifestHash = (runId: string) => {
    const references = store
          .list<InterpretedReference>('image-descriptions')
          .filter((reference) => {
            const preview = store.get<ImagePreviewRecord>('image-previews', runId)
            return reference.runId === runId && (!preview || reference.planId === preview.planId)
          })
          .sort((a, b) => a.slideId.localeCompare(b.slideId))
          .map((reference) => {
            const active = activeReference(runId, reference.slideId)!
            return [
              reference.slideId,
              active.asset.resourceId,
              active.asset.sha256,
              sha(reference.description),
            ]
          })
    const sample = approvedSampleReference(runId)
    return sha(JSON.stringify(sample
      ? { references, nativeSample: sample.identityHash }
      : references))
  }
  const artifacts = join(options.userData, 'agent-presentations')

  const saveNativeRefinementSnapshot = (bytes: Uint8Array): string | undefined => {
    if (!isValidNativeVisualImage({ bytes, mime: 'image/png' })) return undefined
    const id = randomUUID()
    try {
      mkdirSync(artifacts, { recursive: true })
      writeFileSync(join(artifacts, `native-refinement-${id}.png`), bytes, { flag: 'wx', mode: 0o600 })
      return id
    } catch { return undefined }
  }
  const readNativeRefinementSnapshot = (id: unknown, imageSha256: unknown): Uint8Array | undefined => {
    if (!validNativeRefinementSnapshotId(id) || typeof imageSha256 !== 'string' ||
        !/^[a-f0-9]{64}$/.test(imageSha256)) return undefined
    try {
      const path = join(artifacts, `native-refinement-${id}.png`)
      if (statSync(path).size > 30 * 1024 * 1024) return undefined
      const bytes = new Uint8Array(readFileSync(path))
      return sha(bytes) === imageSha256 && isValidNativeVisualImage({ bytes, mime: 'image/png' })
        ? bytes : undefined
    } catch { return undefined }
  }
  const factory = new Map<string, Awaited<ReturnType<typeof createRuntime>>>()
  const targetByRun = new Map<string, Map<string, PresentationTarget>>()
  const compiledPreviews = new Map<string, Map<string, { nativeRef: string; result: SceneNativeResult }>>()
  const locks = new Map<string, number>()
  const lockPaths = new Map<string, string>()
  const runIds = new Set<string>()
  const sourceLoads = new Map<string, Promise<SourceRecord>>()
  const imageInFlight = new Map<string, Promise<AssetRecord>>()
  const fontManifestByRun = new Map<string, string>()
  const stopped = new Set<string>()
  const settled = new Set<string>()
  const runAbort = new Map<string, AbortController>()
  const toolSignals = new Map<string, AbortSignal>()

  const revisionBoundTools = new Set([
    'ppt_register_plan', 'ppt_review_outline', 'ppt_create_draft', 'ppt_validate_scene',
    'ppt_compile_scene', 'ppt_measure_layout', 'ppt_render', 'ppt_check', 'ppt_patch_scene',
    'ppt_read_notes', 'ppt_publish_draft', 'ppt_finalize', 'office_save',
    'ppt_prepare_native_sample', 'ppt_show_image_preview', 'ppt_assemble_scene_pages',
  ])
  const revisionQueues = new Map<string, Promise<void>>()
  const acquireRevisionLock = async (runId: string, signal: AbortSignal): Promise<() => void> => {
    const previous = revisionQueues.get(runId) ?? Promise.resolve()
    let release!: () => void
    const gate = new Promise<void>((resolve) => { release = resolve })
    const tail = previous.then(() => gate)
    revisionQueues.set(runId, tail)
    void tail.then(() => {
      if (revisionQueues.get(runId) === tail) revisionQueues.delete(runId)
    })
    let onAbort: (() => void) | undefined
    try {
      await Promise.race([
        previous,
        new Promise<never>((_, reject) => {
          onAbort = () => reject(new RuntimeError('TASK_STOPPING', 'Task admission is closed', 'none'))
          if (signal.aborted) onAbort()
          else signal.addEventListener('abort', onAbort, { once: true })
        }),
      ])
      if (signal.aborted) fail('TASK_STOPPING', 'Task admission is closed')
    } catch (error) {

      release()
      throw error
    } finally {
      if (onAbort) signal.removeEventListener('abort', onAbort)
    }
    return release
  }
  const operationNativeRefs = new Map<string, string>()
  const planValidationAttempts = new Map<string, PlanValidationAttempt>()
  const appendPlanReceipt = (
    collection: 'plan-validation-rejections' | 'plan-registrations',
    receipt: Omit<PlanValidationRejection, 'sequence'> | Omit<PlanRegistrationReceipt, 'sequence'>,
  ) =>
    store.transaction(() => {
      if (store.get(collection, receipt.operationId)) return
      const sequence =
        (store.get<number>('plan-validation-sequences', receipt.context.runId) ?? 0) + 1
      store.put('plan-validation-sequences', receipt.context.runId, sequence)
      store.put(collection, receipt.operationId, { ...receipt, sequence })
    })
  const appendDraftReceipt = (
    collection: 'draft-admission-rejections' | 'draft-registrations',
    receipt: Omit<DraftAdmissionRejection, 'sequence'> | Omit<DraftRegistrationReceipt, 'sequence'>,
  ) =>
    store.transaction(() => {
      if (store.get(collection, receipt.operationId)) return
      const sequence =
        (store.get<number>('draft-admission-sequences', receipt.context.runId) ?? 0) + 1
      store.put('draft-admission-sequences', receipt.context.runId, sequence)
      store.put(collection, receipt.operationId, { ...receipt, sequence })
    })
  const planReceiptBase = (
    attempt: PlanValidationAttempt,
    evidence: PresentationOperationEvidence,
  ) => ({
    version: 1 as const,
    context: structuredClone(attempt.context),
    scope: structuredClone(attempt.source.scope),
    binding: structuredClone(attempt.binding),
    sourceResourceId: attempt.source.sourceResourceId,
    sourceHash: attempt.source.sourceHash,
    promptHash: attempt.source.promptHash,
    proposalResourceId: attempt.proposalResourceId,
    proposalHash: attempt.proposalHash,
    operationId: evidence.operationId,
    digest: evidence.digest,
  })
  const appendPublishReceipt = (
    event: PresentationPublishAdmissionRejected | PresentationPublishAdmissionAccepted,
    readOperation: (
      context: PresentationContext,
      method: string,
      input: unknown,
    ) => PresentationOperationEvidence,
  ) => {
    const source = sourceFor(event.context.runId)
    const binding = source.source.targetBinding ?? source.source.binding
    if (
      event.draft.mode !== 'new' ||
      event.context.actor !== 'root-coordinator' ||
      event.context.taskId !== source.runId ||
      event.context.rootTaskId !== source.runId ||
      event.context.authorizationBindingId !== `${binding.workspaceId}:${binding.hostEpoch}`
    )
      return
    const evidence = readOperation(event.context, 'ppt_publish_draft', {
      draftId: event.draft.draftId,
      expectedRevision: event.draft.revision,
      slideIds: event.slideIds,
      validationReceiptId: event.validationReceiptId,
    })
    if (
      evidence.state !== 'pending' ||
      evidence.operationId !== event.operationId ||
      evidence.digest !== event.digest
    )
      return
    const collection =
      event.phase === 'new-publish-page-check'
        ? 'publish-admission-rejections'
        : 'publish-admission-commits'
    store.transaction(() => {
      if (store.get(collection, event.operationId)) return
      const sequence = (store.get<number>('publish-admission-sequences', source.runId) ?? 0) + 1
      store.put('publish-admission-sequences', source.runId, sequence)
      store.put(collection, event.operationId, {
        version: 1,
        context: structuredClone(event.context),
        scope: structuredClone(source.scope),
        binding: structuredClone(binding),
        sourceResourceId: source.sourceResourceId,
        sourceHash: source.sourceHash,
        promptHash: source.promptHash,
        operationId: event.operationId,
        digest: event.digest,
        sequence,
        draftId: event.draft.draftId,
        draftRevision: event.draft.revision,
        planId: event.draft.planId,
        subjectHash: sha(JSON.stringify(event.subject)),
        mode: 'new',
        slideIds: [...event.slideIds],
        validationReceiptId: event.validationReceiptId,
        ...(event.phase === 'new-publish-page-check'
          ? { phase: event.phase, effect: event.effect, code: event.code }
          : {
              phase: event.phase,
              effect: event.effect,
              fresh: event.fresh,
              commitId: event.commitId,
              targetRevision: event.targetRevision,
            }),
      })
    })
  }
  const signalFor = (runId: string, toolSignal?: AbortSignal) => {
    let controller = runAbort.get(runId)
    if (!controller) {
      controller = new AbortController()
      runAbort.set(runId, controller)
    }
    return toolSignal ? AbortSignal.any([controller.signal, toolSignal]) : controller.signal
  }
  const active = (runId: string) => {
    if (stopped.has(runId) || settled.has(runId) || !options.authorizeRun(runId))
      fail('CAPABILITY_DENIED', 'The presentation task is not authorized')
  }
  const analyzeVisualReview = async (
    runId: string,
    provider: NonNullable<ReturnType<typeof activeMediaConfig>>,
    input: Parameters<typeof analyzeMediaWithProvider>[2],
    signal: AbortSignal | undefined,
    assertCurrent: () => void,
  ): Promise<string> => {
    for (let attempt = 0; ; attempt++) {
      signal?.throwIfAborted()
      active(runId)
      assertCurrent()

      const usage = store.get<{ attempts: number }>('visual-usage', runId) ?? { attempts: 0 }
      if (usage.attempts >= 400) fail('BUDGET_EXCEEDED', 'Visual review budget exhausted')
      store.put('visual-usage', runId, { attempts: usage.attempts + 1, usage: 'unknown-until-provider-result' })
      try {
        return await analyzeMediaWithProvider(provider.provider, provider.config, input, signal)
      } catch (error) {
        if (attempt >= 2 || signal?.aborted || !isTransientVisualReviewError(error)) throw error
        active(runId)
        assertCurrent()
        if (usage.attempts + 1 >= 400) throw error
        const baseDelayMs = options.visualReviewRetryDelayMs ?? 500
        if (baseDelayMs > 0) await delay(attempt === 0 ? baseDelayMs : baseDelayMs * 3, undefined, { signal })
      }
    }
  }
  const releaseRunPreviews = (runId: string) => {
    compiledPreviews.delete(runId)
    const affected = new Set([
      ...sessions.values(),
      ...[...(targetByRun.get(runId)?.values() ?? [])].map((target) => target.session),
    ])
    for (const session of affected) releaseNativeDraftPreview(session, runId)
  }
  const captureSource = async (runtime: RuntimeToolContext): Promise<SourceRecord> => {
    active(runtime.runId)
    const previous = options.ledger.getControl<SourceRecord>('presentation-sources', runtime.runId)
    if (previous) {
      if (
        ['accountScope', 'documentId', 'workspaceId', 'conversationId'].some(
          (key) =>
            previous.scope[key as keyof ConversationScope] !==
            runtime.scope[key as keyof ConversationScope],
        )
      )
        fail('CAPABILITY_DENIED', 'Source scope changed')
      return previous
    }
    const source = await options.resolveSource(runtime.scope, runtime.runId)
    active(runtime.runId)
    if (
      source.complete !== true ||
      typeof source.text !== 'string' ||
      source.text.length > 2_000_000
    )
      fail('SOURCE_UNVERIFIED', 'Complete live source text is required within the host budget')
    const direct =
      source.binding.documentId === runtime.scope.documentId &&
      source.binding.workspaceId === runtime.workspaceId &&
      source.binding.kind === runtime.documentKind
    const referenced =
      source.sourceReferenceId &&
      source.authorizedTargetScope &&
      ['accountScope', 'documentId', 'workspaceId', 'conversationId'].every(
        (key) =>
          source.authorizedTargetScope![key as keyof ConversationScope] ===
          runtime.scope[key as keyof ConversationScope],
      ) &&
      source.targetBinding?.documentId === runtime.documentId &&
      source.targetBinding.workspaceId === runtime.workspaceId &&
      source.targetBinding.kind === runtime.documentKind
    if (!direct && !referenced) fail('CAPABILITY_DENIED', 'Source authority binding mismatch')
    const prompt = options.ledger.getInput(runtime.scope, runtime.runId).prompt
    const config = settings(options.userData)
    const explicitlyNoImage = excludesImageGeneration(prompt)
    const requestedMode = runtime.options?.presentationMode ?? 'auto'
    let decision: ReturnType<typeof resolvePipelineRoute>
    try {
      decision = resolvePipelineRoute(
        explicitlyNoImage ? 'native' : requestedMode,
        {
          text: true,
          tools: true,
          nativeExport: true,
          image: imageGenerationAvailable(config),
          vision: mediaAnalysisAvailable(config),
        },
      )
    } catch (error) {
      if (error instanceof PipelineCapabilityError) {
        fail('CAPABILITY_MISSING', error.message)
      }
      throw error
    }
    const mode = {
      mode: decision.route,
      ...(decision.degraded ? { reason: decision.reason } : {}),
    }
    const directory = resolve(options.projectDirectory?.(runtime.scope) ?? (
      typeof options.defaultSaveDirectory === 'function'
        ? options.defaultSaveDirectory()
        : options.defaultSaveDirectory
    ))
    mkdirSync(artifacts, { recursive: true })
    const destinationResourceId = randomUUID(),
      lockToken = randomUUID()
    const destinationPath = join(directory, `Neuprose-${randomUUID()}.pptx`)
    const originalAssets: OriginalAssetRecord[] = []
    let originalBytes = 0
    for (const rawAsset of source.assets ?? []) {
      const asset = freezeSourceAsset(rawAsset, {
        maxBytes: 30 * 1024 * 1024,
        maxPixels: 40_000_000,
      })
      originalBytes += asset.byteLength
      if (originalBytes > 128 * 1024 * 1024)
        fail('PAYLOAD_LIMIT', 'Original source image bytes exceed the task budget')
      if (
        asset.semanticSource.documentId !== source.binding.documentId ||
        asset.semanticSource.revision !== source.revision ||
        asset.semanticSource.documentKind !== source.binding.kind
      )
        fail('CAPABILITY_DENIED', 'Original image provenance differs from the pinned source')
      const bytes = Buffer.from(asset.bytesBase64, 'base64'),
        resourceId = randomUUID(),
        path = join(artifacts, `${resourceId}.source-image`)
      writeFileSync(path, bytes, { flag: 'wx', mode: 0o600 })
      const { bytesBase64: _bytes, resourceId: sourceResourceId, ...metadata } = asset
      originalAssets.push({ ...metadata, resourceId, sourceResourceId })
      store.put<AssetRecord>('assets', resourceId, {
        resourceId,
        runId: runtime.runId,
        path,
        sha256: asset.sha256,
        mime: asset.mime,
        width: asset.width,
        height: asset.height,
        purpose: 'original-source',
        semanticSource: asset.semanticSource,
        cropSource: asset.cropSource,
        preserveOriginal: true,
      })
    }
    const { assets: _sourceAssetBytes, ...sourceWithoutAssets } = source
    const record: SourceRecord = {
      runId: runtime.runId,
      scope: structuredClone(runtime.scope),
      source: JSON.parse(
        JSON.stringify({
          ...sourceWithoutAssets,
          datasets: [
            ...(source.datasets ?? []).map((dataset) => ({
              ...structuredClone(dataset),
              sourceIds: [`source:${runtime.runId}`],
            })),
            ...extractPresentationSourceDatasets(source.text, `source:${runtime.runId}`),
            ...extractPresentationSourceDatasets(prompt, `request:${runtime.runId}`),
          ],
        }),
      ) as PresentationSourceSnapshot,
      prompt,
      promptResourceId: `request:${runtime.runId}`,
      sourceResourceId: `source:${runtime.runId}`,
      promptHash: sha(prompt),
      sourceHash: sha(source.text),
      destinationResourceId,
      destinationPath,
      lockToken,
      mode: mode.mode,
      pageReferencesAvailable: requestedMode === 'auto' && !explicitlyNoImage &&
        imageGenerationAvailable(config) && mediaAnalysisAvailable(config),
      ...(mode.reason ? { modeReason: mode.reason } : {}),
      routingHash: routingHash(config),
      originalAssets,
    }
    options.ledger.putControl('presentation-sources', runtime.runId, record)
    return record
  }
  const sourceRecord = (runtime: RuntimeToolContext): Promise<SourceRecord> => {
    active(runtime.runId)
    runIds.add(runtime.runId)
    let load = sourceLoads.get(runtime.runId)
    if (!load) {
      load = captureSource(runtime)
      sourceLoads.set(runtime.runId, load)
      void load.catch(() => {
        if (sourceLoads.get(runtime.runId) === load) sourceLoads.delete(runtime.runId)
      })
    }
    return load
  }
  type LabTemplate = { artifact: string; sha256: string; sourcePath: string; widthPt: number; heightPt: number }
  const templateDetails = async (runId: string, pageCount: number) => {
    const pinned = store.get<LabTemplate>('lab-templates', runId)
    if (!pinned) return {}
    const bytes = readFileSync(pinned.artifact)
    if (sha(bytes) !== pinned.sha256) fail('QA_STALE', 'The pinned lab template changed')
    return { template: { sourcePath: pinned.sourcePath, sha256: pinned.sha256, ...readTemplateGeometry(await openPptx(bytes), pageCount) } }
  }
  const templateDeps = (runId: string) => {
    const resolveDatasetSource = (id: string) => store.get<import('@neuprose/pipelines/slides').ResearchLocation>('dataset-evidence', runId + ':' + id)

    const resolveWordEquation = (page: string, element: string) => store.get<{ omml: string; research: import('@neuprose/pipelines/slides').ResearchLocation }>(
      'word-equations', JSON.stringify([runId, page, element]))
    const pageSources = store.get<Record<string, import('@neuprose/pipelines/slides').SlideSourceExcerpt[]>>('research-page-sources', runId) ?? {}
    const pinned = store.get<LabTemplate>('lab-templates', runId)
    const source = options.ledger.getControl<SourceRecord>('presentation-sources', runId)
    const resolveClaimSource = (id: string) => source?.researchPassages?.find(p => p.id === id)?.research
    const academicNotes = !!pinned || !!source?.researchPassages?.length || Object.keys(pageSources).length > 0 || !!source?.originalAssets.some(a => a.research) ||
      !!source?.source.datasets?.some(d => resolveDatasetSource(d.id))
    if (!pinned) return { resolveDatasetSource, resolveWordEquation, resolveClaimSource, pageSources, academicNotes }
    const bytes = readFileSync(pinned.artifact)
    if (sha(bytes) !== pinned.sha256) fail('QA_STALE', 'The pinned lab template changed')
    return { templateBytes: bytes, resolveDatasetSource, resolveWordEquation, resolveClaimSource, pageSources, academicNotes }
  }
  const sourceFor = (runId: string) => {
    const record = options.ledger.getControl<SourceRecord>('presentation-sources', runId)
    if (!record) fail('UNKNOWN_RESOURCE', 'No source snapshot is pinned for this run')
    return record
  }
  const targetFor = (runId: string, workspaceId: string) => {
    let target = targetByRun.get(runId)?.get(workspaceId)
    if (!target) {
      const source = sourceFor(runId)
      if (workspaceId !== source.scope.workspaceId)
        fail('CAPABILITY_DENIED', 'Workspace does not belong to the bound presentation task')
      if (!options.resolveCurrentTarget)
        fail('UNKNOWN_RESOURCE', 'The current presentation target resolver is unavailable')
      target = options.resolveCurrentTarget(source.scope)
      if (
        target &&
        (target.workspaceId !== source.scope.workspaceId ||
          target.documentId !== source.scope.documentId ||
          target.conversationId !== source.scope.conversationId)
      )
        fail(
          'CAPABILITY_DENIED',
          'The current presentation target scope does not match its binding',
        )
    }
    if (
      !target ||
      !(options.targetIsOpen
        ? options.targetIsOpen(target)
        : [...sessions.values()].includes(target.session))
    )
      fail('DOCUMENT_CLOSED', 'The presentation target is no longer open')
    return target
  }
  const sampleDraftProgress = (runId: string, sample: NativeSampleRecord, planId: string):
    | { state: 'none' }
    | { state: 'current'; draft: PresentationDraft }
    | { state: 'conflict'; code: 'TARGET_CONFLICT' | 'REVISION_CONFLICT' | 'RECONCILIATION_REQUIRED'; detail: string } => {
    if (sample.runId !== runId || sample.state !== 'approved' || !sample.approvedRevision)
      return { state: 'conflict', code: 'RECONCILIATION_REQUIRED', detail: 'The approved sample authority is incomplete' }
    const drafts = store.list<PresentationDraft>('drafts').filter(
      (draft) => draft.rootTaskId === runId && draft.targetWorkspaceId === sample.workspaceId,
    )
    if (!drafts.length) return { state: 'none' }
    if (drafts.length !== 1)
      return { state: 'conflict', code: 'RECONCILIATION_REQUIRED', detail: 'Multiple drafts exist for the approved sample workspace' }
    const draft = drafts[0]!
    if (draft.planId !== planId || draft.mode !== 'new')
      return { state: 'conflict', code: 'TARGET_CONFLICT', detail: 'The approved sample workspace already belongs to a different draft or plan' }
    if (draft.state === 'cancelled')
      return { state: 'conflict', code: 'TARGET_CONFLICT', detail: 'The approved sample draft was cancelled' }
    const native = store.get<NativeRecord>('native-artifacts', draft.nativeRef)
    if (!native || native.rootTaskId !== runId || native.draftId !== draft.draftId ||
        native.targetWorkspaceId !== sample.workspaceId || !native.targetRevision)
      return { state: 'conflict', code: 'RECONCILIATION_REQUIRED', detail: 'The current native draft has no matching target evidence' }
    if (slidesAuthorityRevision(targetFor(runId, sample.workspaceId).session) !== native.targetRevision)
      return { state: 'conflict', code: 'REVISION_CONFLICT', detail: 'The live sample workspace changed after the current draft revision' }
    return { state: 'current', draft }
  }
  const sampleDraftStatus = (progress: ReturnType<typeof sampleDraftProgress>) => {
    if (progress.state === 'current')
      return {
        draftId: progress.draft.draftId,
        draftRevision: String(progress.draft.revision),
        next: 'Repeated requests for this approved sample reuse the current draft and do not create another draft.',
      }
    if (progress.state === 'conflict') fail(progress.code, progress.detail)
    return {}
  }
  const outlineSlides = (plan: RegisteredPresentationPlan): OutlineRevisionSlide[] => {
    const slides = (object(plan.plan).slides ?? []) as OutlineRevisionSlide[]
    const indexed = new Map(slides.map((slide) => [slide.id, slide]))
    const ledger = plan.ledger as unknown as TrustedLedger
    return plan.orderedSlideIds.map((id) => {
      const slide = indexed.get(id) ?? { id }
      const claims = new Set(slide.claimIds ?? [])
      const datasets = new Set(slide.datasetIds ?? [])
      return { ...slide, facts: [
        ...(slide.facts ?? []),
        ...ledger.claims.filter((claim) => claims.has(claim.id)),
        ...ledger.datasets.filter((dataset) => datasets.has(dataset.id)),
        ...ledger.requirements.filter((requirement) => requirement.slideId === id),
      ] }
    })
  }
  const sampleSemanticHash = (plan: RegisteredPresentationPlan, slideId: string) => {
    const slide = outlineSlides(plan).find(({ id }) => id === slideId)
    return slide && sha(JSON.stringify(slide, (_key, value: unknown) =>
      value && typeof value === 'object' && !Array.isArray(value)
        ? Object.fromEntries(Object.entries(value).sort(([a], [b]) => a.localeCompare(b))) : value))
  }

  const sampleApprovalCarries = (runId: string, fromPlanId: string, toPlanId: string): boolean => {
    const from = store.get<RegisteredPresentationPlan>('plans', fromPlanId),
      to = store.get<RegisteredPresentationPlan>('plans', toPlanId)
    if (!from || !to || from.rootTaskId !== runId || to.rootTaskId !== runId) return false
    if (JSON.stringify(from.orderedSlideIds) !== JSON.stringify(to.orderedSlideIds)) return false
    const design = (plan: RegisteredPresentationPlan): string => {
      const value = plan.plan
      const spec =
        value && typeof value === 'object' && !Array.isArray(value)
          ? (value as Record<string, unknown>).designSpec
          : undefined
      return JSON.stringify(spec ?? null)
    }
    const sample = store.get<NativeSampleRecord>('native-samples', runId)
    if (sample?.state !== 'approved' || sample.runId !== runId) return false
    const slideId = sample.sampleSlideId ?? from.orderedSlideIds[0]!
    const fromHash = sampleSemanticHash(from, slideId)
    return design(from) === design(to) && fromHash !== undefined &&
      (!sample.sampleSlideSemanticHash || sample.sampleSlideSemanticHash === fromHash) &&
      fromHash === sampleSemanticHash(to, slideId)
  }
  const verifiedSampleImages = new Map<string, boolean>()

  const approvedSampleReference = (runId: string):
    | { state: 'unavailable'; identityHash: string }
    | { state: 'available'; identityHash: string; bytes: Uint8Array; slideId: string;
        approvedPlanId: string; currentPlanId: string }
    | undefined => {
    const sample = store.get<NativeSampleRecord>('native-samples', runId)
    if (!sample || sample.state !== 'approved') return undefined
    const approval = sample.approvedToolCallId
      ? options.ledger.getControl<NativeSampleApprovalWithReference>(
          PRESENTATION_NATIVE_SAMPLE_APPROVALS, `${runId}:${sample.approvedToolCallId}`)
      : undefined
    const reference = approval?.reference
    let actualHash: string | undefined
    let bytes: Uint8Array | undefined
    if (reference && /^[a-f0-9-]{36}$/.test(reference.snapshotId)) {
      try {
        const path = join(artifacts, `native-sample-${reference.snapshotId}.png`)
        if (statSync(path).size <= 30 * 1024 * 1024) {
          bytes = new Uint8Array(readFileSync(path))
          actualHash = sha(bytes)
        }
      } catch {   }
    }
    const identityHash = sha(JSON.stringify({ sample, approval, actualHash: actualHash ?? null }))
    const unavailable = { state: 'unavailable' as const, identityHash }
    try {
      const source = sourceFor(runId)
      const plan = sample.approvedPlanId && store.get<RegisteredPresentationPlan>('plans', sample.approvedPlanId)
      if (!approval || !reference || !bytes || !plan || sample.runId !== runId ||
          approval.version !== 1 || approval.runId !== runId || approval.toolCallId !== sample.approvedToolCallId ||
          approval.toolName !== 'ppt_review_native_sample' || approval.sampleId !== sample.sampleId ||
          approval.planId !== sample.approvedPlanId || approval.workspaceId !== sample.workspaceId ||
          !sample.approvedRevision || approval.approvedRevision !== sample.approvedRevision ||
          !samePresentationScope(approval.scope, source.scope) ||
          !samePresentationBinding(approval.binding, source.source.targetBinding ?? source.source.binding) ||
          approval.sourceResourceId !== source.sourceResourceId || approval.sourceHash !== source.sourceHash ||
          approval.promptHash !== source.promptHash || sha(source.source.text) !== source.sourceHash ||
          sha(source.prompt) !== source.promptHash || plan.rootTaskId !== runId ||
          reference.slideId !== (sample.sampleSlideId ?? plan.orderedSlideIds[0]) ||
          (sample.sampleSlideSemanticHash && sample.sampleSlideSemanticHash !== sampleSemanticHash(plan, reference.slideId)) ||
          reference.planHash !== plan.planHash ||
          reference.ledgerHash !== plan.ledgerHash || ledgerHash(plan.ledger as unknown as TrustedLedger) !== plan.ledgerHash ||
          (sample.approvedPlanId !== sample.planId && !sampleApprovalCarries(runId, sample.approvedPlanId!, sample.planId)) ||
          actualHash !== reference.sha256) return unavailable
      let validImage = verifiedSampleImages.get(actualHash)
      if (validImage === undefined) {
        validImage = isValidNativeVisualImage({ bytes, mime: 'image/png' })
        if (verifiedSampleImages.size >= 128) verifiedSampleImages.clear()
        verifiedSampleImages.set(actualHash, validImage)
      }
      if (!validImage) return unavailable
      return { state: 'available', identityHash, bytes, slideId: reference.slideId,
        approvedPlanId: sample.approvedPlanId!, currentPlanId: sample.planId }
    } catch { return unavailable }
  }
  const nativeSampleReceiptBase = (
    call: RuntimeToolContext,
    source: SourceRecord,
  ): NativeSampleHostReceipt | undefined => {
    if (call.actor !== 'root-coordinator' || source.runId !== call.runId ||
        !samePresentationScope(source.scope, call.scope) || !call.toolCallId) return undefined
    return {
      version: 1,
      runId: call.runId,
      toolCallId: call.toolCallId,
      scope: structuredClone(source.scope),
      binding: structuredClone(source.source.targetBinding ?? source.source.binding),
      sourceResourceId: source.sourceResourceId,
      sourceHash: source.sourceHash,
      promptHash: source.promptHash,
    }
  }
  const recordNativeSampleRejection = (
    call: RuntimeToolContext,
    source: SourceRecord,
    toolName: NativeSampleRejectionReceipt['toolName'],
    code: NativeSampleRejectionReceipt['code'],
  ) => {
    const base = nativeSampleReceiptBase(call, source)
    if (!base) return
    const receipt: NativeSampleRejectionReceipt = { ...base, toolName, code, effect: 'none' }
    const key = `${call.runId}:${call.toolCallId}`
    if (!options.ledger.getControl(PRESENTATION_NATIVE_SAMPLE_REJECTIONS, key))
      options.ledger.putControl(PRESENTATION_NATIVE_SAMPLE_REJECTIONS, key, receipt)
  }

  async function invokeConfiguredImageGeneration(params: {
    runId: string
    signal?: AbortSignal
    record: SourceRecord
    planId: string
    slideId?: string
    purpose: 'mockup' | 'asset'
    prompt: string
    aspectRatio: string
    transparent?: boolean
    references?: readonly { bytes: Uint8Array; mime: string }[]
    specificationHash: string
    pageUsageKey: string
    pageUsageLimit: number
    afterProvider?: () => void

    attemptTimeoutMs?: number

    providerRetries?: number

    failureHint?: string
  }): Promise<{ asset: AssetRecord; bytes: Uint8Array }> {
    const pageUsage = store.get<{ attempts: number }>('image-page-usage', params.pageUsageKey) ?? {
      attempts: 0,
    }
    if (pageUsage.attempts >= params.pageUsageLimit)
      fail('BUDGET_EXCEEDED', 'This page exhausted its bounded image attempts')
    const usage = store.get<{ attempts: number }>('image-usage', params.runId) ?? {
      attempts: 0,
    }
    if (usage.attempts >= (options.maxImageAttempts ?? 400))
      fail('BUDGET_EXCEEDED', 'Image attempt budget exhausted')
    store.put('image-usage', params.runId, {
      attempts: usage.attempts + 1,
      usage: 'unknown-until-provider-result',
    })
    store.put('image-page-usage', params.pageUsageKey, { attempts: pageUsage.attempts + 1 })
    const config = settings(options.userData)
    if (routingHash(config) !== params.record.routingHash)
      fail('MODEL_ROUTE_CHANGED', 'Media provider configuration changed during this task')
    const provider = activeMediaConfig(config, 'image')
    if (!provider)
      fail(
        'MODEL_CAPABILITY_MISSING',
        mediaReuseError(config, 'image') ?? 'No configured image provider',
      )
    const selectedImageModel =
      provider.config.imageModel || getMediaProviderMeta(provider.provider)?.defaultImageModel
    if (!selectedImageModel)
      fail('MODEL_CAPABILITY_MISSING', 'No configured image model is available')

    if (
      params.references?.length &&
      provider.provider === 'gemini' &&
      provider.config.imageModel?.startsWith('imagen-') &&
      !provider.config.reuseImageResponses
    )
      fail(
        'MODEL_CAPABILITY_MISSING',
        'The configured Imagen route cannot accept reference images',
      )
    let image: Awaited<ReturnType<typeof generateImageWithProvider>>
    let attemptTimedOut = false
    try {
      const providerSignal = signalFor(params.runId, params.signal)

      image = await withImageProviderRetry(
        () => {

          const deadline = params.attemptTimeoutMs
            ? AbortSignal.timeout(params.attemptTimeoutMs)
            : undefined
          deadline?.addEventListener('abort', () => (attemptTimedOut = true), { once: true })
          const attemptSignal = deadline ? AbortSignal.any([providerSignal, deadline]) : providerSignal
          return generateImageWithProvider(
            provider.provider,
            provider.config,
            {
              prompt: params.prompt,
              aspectRatio: params.aspectRatio,
              ...(params.references?.length
                ? {
                    references: params.references.map(({ bytes, mime }) => ({ bytes, mime })),
                  }
                : {}),
              ...(params.transparent !== undefined ? { transparent: params.transparent } : {}),
            },
            attemptSignal,
          )
        },
        {
          ...(providerSignal ? { signal: providerSignal } : {}),
          ...(params.providerRetries !== undefined ? { retries: params.providerRetries } : {}),
          ...(options.imageProviderRetryDelaysMs
            ? { delaysMs: options.imageProviderRetryDelaysMs }
            : {}),
        },
      )
    } catch (error) {
      if (
        error &&
        typeof error === 'object' &&
        'code' in error &&
        error.code === 'PROTOCOL_URL_REJECTED'
      )
        fail(
          'PROTOCOL_URL_REJECTED',
          'The media provider returned a continuation URL outside its configured origin.',
        )

      if (!attemptTimedOut)
        store.put('image-page-usage', params.pageUsageKey, { attempts: pageUsage.attempts })
      if (params.failureHint)
        fail(
          'IMAGE_GENERATION_FAILED',
          `The configured image provider ${attemptTimedOut ? 'timed out' : 'failed'}; no fallback provider was selected. ${params.failureHint}`,
        )
      fail(
        'IMAGE_GENERATION_FAILED',
        'The configured image provider failed; no fallback provider was selected. This is usually a transient provider/network error and did not use this page\'s attempt budget: retry the same image_generate call (other pages may be generated meanwhile) instead of ending the task.',
      )
    }
    active(params.runId)
    if (params.signal?.aborted) fail('WRITE_EPOCH_REVOKED', 'Image completed after cancellation')
    params.afterProvider?.()
    const size = imageSizeFromBytes(image.bytes)
    if (!size || image.bytes.length > 30 * 1024 * 1024 || size.w * size.h > 40_000_000)
      fail('DATA_INVALID', 'Generated image dimensions or size are invalid')
    if (sniffImageMime(image.bytes, 'unknown') !== image.mime)
      fail('DATA_INVALID', 'Generated image MIME differs from its actual bytes')
    mkdirSync(artifacts, { recursive: true })
    const resourceId = randomUUID(),
      path = join(artifacts, `${resourceId}.image`)
    writeFileSync(path, image.bytes, { flag: 'wx', mode: 0o600 })
    const asset: AssetRecord = {
      resourceId,
      runId: params.runId,
      path,
      sha256: sha(image.bytes),
      mime: image.mime,
      width: size.w,
      height: size.h,
      purpose: params.purpose,
      planId: params.planId,
      specificationHash: params.specificationHash,
      producer: {
        backend: 'neuprose-image',
        provider: provider.provider,
        model: selectedImageModel,
      },
      ...(params.slideId ? { slideId: params.slideId } : {}),
    }
    store.put('assets', resourceId, asset)
    return { asset, bytes: image.bytes }
  }
  const resource = (
    runId: string,
    resourceId: string,
  ): { record: NativeRecord; path: string; bytes: Uint8Array } => {
    const draft = store.get<PresentationDraft>('drafts', resourceId)
    const nativeRef = draft?.nativeRef ?? resourceId
    const native = store.get<NativeRecord>('native-artifacts', nativeRef)
    if (!native || native.rootTaskId !== runId || !/^[a-f0-9-]{36}$/.test(nativeRef))
      fail('UNKNOWN_RESOURCE', 'Presentation artifact does not belong to this task')
    const path = join(artifacts, `${nativeRef}.pptx`),
      bytes = new Uint8Array(readFileSync(path))
    if (sha(bytes) !== native.artifactHash) fail('QA_STALE', 'Presentation artifact hash changed')
    return { record: native, path, bytes }
  }
  const fontChecks = (
    result: Pick<SceneNativeResult, 'scene'>,
    slideIds: readonly string[],
  ): PresentationCheck => {
    const families = new Set([
      result.scene.tokens.fontFamily,
      ...result.scene.slides.flatMap((s) =>
        s.elements.flatMap((e) =>
          e.type === 'text'
            ? [e.fontFamily]
            : e.type === 'chart'
              ? [e.fontFamily ?? result.scene.tokens.fontFamily]
              : [],
        ),
      ),
    ])
    const missing = [...families].filter((f) => !familyAvailable(f))
    return {
      id: 'font-availability',
      status: missing.length ? 'failed' : 'passed',
      coveredSlideIds: [...slideIds],
      detail: missing.length
        ? `Missing font families: ${missing.join(', ')}`
        : 'Resolved every requested family. This check does not certify all glyphs.',
    }
  }
  const glyphCoverage = (scene: Scene) => checkFontGlyphCoverage(presentationFontRuns(scene))
  type RenderInput = Pick<SceneNativeResult, 'artifactHash' | 'scene' | 'objectMap'>
  const render = async (
    context: PresentationContext,
    result: RenderInput,
    slideIds: readonly string[],
    trustedLedgerForDraft: (draftId: string) => Pick<TrustedLedger, 'requirements'>,
    observeRepair?: (
      draftId: string,
      nativeRef: string,
      observations: readonly PresentationRepairPageObservation[],
    ) => void,
    fromRenderTool = false,
  ): Promise<PresentationCheck[]> => {
    active(context.runId)
    const operationRef = operationNativeRefs.get(`${context.runId}:${context.operationKey}`)
    const native = operationRef
      ? store.get<NativeRecord>('native-artifacts', operationRef)
      : store
          .list<PresentationDraft>('drafts')
          .filter((draft) => draft.rootTaskId === context.runId)
          .map((draft) => store.get<NativeRecord>('native-artifacts', draft.nativeRef))
          .find((native) => native?.artifactHash === result.artifactHash)
    if (!native) fail('UNKNOWN_RESOURCE', 'Rendered artifact has no native receipt')
    if (native.rootTaskId !== context.runId || native.artifactHash !== result.artifactHash)
      fail('CAPABILITY_DENIED', 'Render operation does not match its exact native artifact')
    if (!/^[a-f0-9-]{36}$/.test(native.nativeRef))
      fail('UNKNOWN_RESOURCE', 'Invalid presentation artifact identity')
    const artifactPath = join(artifacts, `${native.nativeRef}.pptx`)
    const artifactBytes = await readFile(artifactPath)
    if (sha(artifactBytes) !== native.artifactHash) fail('QA_STALE', 'Presentation artifact hash changed')

    const renderedNative = await openPptx(artifactBytes)
    const covered = [...slideIds]
    const repairChecks = new Map(
      covered.map((slideId) => [slideId, new Map<string, PresentationCheck['status']>()]),
    )
    const observe = (slideId: string, id: string, status: PresentationCheck['status']) =>
      repairChecks.get(slideId)!.set(id, status)

    resetFontMetrics()
    const currentMetrics = getFontMetrics()
    const currentTrees = renderedNative.deck.slides.map((slide, index) => ({
      slideId: native.slideIds[index]!,
      tree: buildRenderSlide(slide, renderedNative.deck.size, {
        fitWidthPx: (result.scene.canvas.width * 4) / 3,
        metrics: currentMetrics,
        slideNo: index + 1,
        defaultEaLang: 'sc',
      }),
    }))
    const checks: PresentationCheck[] = [fontChecks(result, covered)]
    for (const slideId of covered) {
      const page = result.scene.slides.find((page) => page.id === slideId)!
      const pageScene = { ...result.scene, slides: [page] }
      const families = page.elements.flatMap((element) =>
        element.type === 'text'
          ? [element.fontFamily]
          : element.type === 'chart'
            ? [element.fontFamily ?? result.scene.tokens.fontFamily]
            : element.type === 'table' || element.type === 'equation'
              ? [result.scene.tokens.fontFamily]
              : [],
      )
      observe(
        slideId,
        'font-availability',
        families.some((family) => !familyAvailable(family)) ? 'failed' : 'passed',
      )
      const pageGlyphs = glyphCoverage(pageScene)
      observe(
        slideId,
        'glyph-coverage',
        pageGlyphs.status === 'passed' && pageGlyphs.complete !== true
          ? 'not-run'
          : pageGlyphs.status,
      )
    }
    const glyph = glyphCoverage(result.scene)
    checks.push({
      id: 'glyph-coverage',
      status:
        native.fingerprint?.fontManifestHash &&
        native.fingerprint.fontManifestHash !== glyph.fontManifestHash
          ? 'failed'
          : glyph.status === 'passed' && glyph.complete !== true
            ? 'not-run'
            : glyph.status,
      coveredSlideIds: covered,
      detail: JSON.stringify({
        missing: glyph.missing,
        fontManifestHash: glyph.fontManifestHash,
        compiledFontManifestHash: native.fingerprint?.fontManifestHash ?? null,
      }),
    })
    const requested = checkRequestedPresentationObjects(sourceFor(context.runId).prompt, {
      ...result, opened: renderedNative,
    })
    checks.push({
      id: 'requested-native-objects',
      status: requested.passed ? 'passed' : 'failed',
      coveredSlideIds: covered,
      detail: JSON.stringify(requested),
    })
    const originals = sourceFor(context.runId).originalAssets ?? []
    const originalErrors: string[] = []
    const nativeMediaHashes = new Set(
      [...renderedNative.archive.entries]
        .filter(([path]) => path.startsWith('ppt/media/'))
        .map(([, bytes]) => sha(bytes)),
    )
    for (const sceneAsset of result.scene.assets) {
      const original = originals.find((asset) => asset.resourceId === sceneAsset.resourceId)
      if (
        original &&
        (sceneAsset.sha256 !== original.sha256 ||
          sceneAsset.preserveOriginal !== true ||
          !nativeMediaHashes.has(original.sha256))
      )
        originalErrors.push(original.resourceId)
    }
    checks.push({
      id: 'source-assets',
      status: originalErrors.length ? 'failed' : 'passed',
      coveredSlideIds: covered,
      detail: JSON.stringify({ invalidOriginalResourceIds: originalErrors }),
    })
    for (const slideId of covered) {
      const page = result.scene.slides.find((page) => page.id === slideId)!
      const invalid = page.elements.some(
        (element) =>
          element.type === 'image' &&
          originalErrors.includes(
            result.scene.assets.find((asset) => asset.id === element.assetRef)!.resourceId,
          ),
      )
      observe(slideId, 'source-assets', invalid ? 'failed' : 'passed')
    }
    let formulaRendering: FormulaRenderingReceipt | undefined
    const findings = currentTrees
      .filter((page) => covered.includes(page.slideId))
      .flatMap((page) => {
        const index = native.slideIds.indexOf(page.slideId)
        return withSceneElementRefs(
          auditSlideFindings(page.tree),
          page.slideId,
          index >= 0 ? renderedNative.deck.slides[index] : undefined,
          result.objectMap,
        ).map((finding) => ({ slideId: page.slideId, ...finding }))
      })
    checks.push({
      id: 'layout',
      status: findings.length ? 'failed' : 'passed',
      coveredSlideIds: covered,
      detail: JSON.stringify(findings).slice(0, 16000),
    })
    for (const slideId of covered)
      observe(
        slideId,
        'layout',
        findings.some((finding) => finding.slideId === slideId) ? 'failed' : 'passed',
      )
    const designFindings = auditSceneDesign(result.scene, {
      trustedLedger: trustedLedgerForDraft(native.draftId),
    }).filter((finding) =>
      covered.includes(finding.slideId),
    )
    checks.push({
      id: 'design-quality',
      status: designFindings.length ? 'failed' : 'passed',
      coveredSlideIds: covered,
      detail: JSON.stringify(designFindings).slice(0, 16000),
    })
    for (const slideId of covered)
      observe(
        slideId,
        'design-quality',
        designFindings.some((finding) => finding.slideId === slideId) ? 'failed' : 'passed',
      )

    if (sourceFor(context.runId).mode !== 'native') {
      try {
        const targetSession =
          [...(targetByRun.get(context.runId)?.values() ?? [])][0]?.session ??
          (() => {
            const preview = store.get<ImagePreviewRecord>('image-previews', context.runId)
            if (preview?.workspaceId) return targetFor(context.runId, preview.workspaceId).session
            const sample = store.get<NativeSampleRecord>('native-samples', context.runId)
            if (sample?.workspaceId) return targetFor(context.runId, sample.workspaceId).session
            return undefined
          })()
        if (targetSession) {
          await projectCompiledArtifactToSession({ artifactPath, session: targetSession })
        }
      } catch {

      }
    }
    let finalPageImages: { slideId: string; bytes: Uint8Array; mime: string }[] | undefined
    try {
      const pdfPath = join(artifacts, `${native.nativeRef}.render.pdf`)
      const pixelSignal = signalFor(context.runId, toolSignals.get(`${context.runId}:${context.operationKey}`))
      pixelSignal.throwIfAborted()
      const pixelIdentity = JSON.stringify([
        context.runId, native.nativeRef, result.artifactHash,
        native.fingerprint?.rendererVersion ?? 'pptx-render/native-tree/2.0',
        process.versions.chrome ?? null, glyph.fontManifestHash,
      ])

      const cachedPixels = options.renderNative && fromRenderTool
        ? undefined
        : readPixelRender(pixelIdentity, covered)
      let rendered: PixelRender
      if (cachedPixels) rendered = cachedPixels
      else if (options.renderNative)
        rendered = await options.renderNative({
          artifactPath,
          artifactHash: result.artifactHash,
          pdfPath,
          scene: result.scene,
          slideIds: covered,
          runId: context.runId,
        })
      else {
        let nativePages = recentHeadless?.identity === pixelIdentity ? recentHeadless.pages : undefined
        if (!nativePages) {
          const { exportSlidesPdfHeadless } = await import('../../../slides/src/main/slides-main')
          await exportSlidesPdfHeadless(artifactPath, pdfPath, 300_000, (pages) => {
            nativePages = pages
          }, pixelSignal)
          const pdf = await readFile(pdfPath)
          if (
            !pdf.subarray(0, 5).equals(Buffer.from('%PDF-')) ||
            (pdf.toString('latin1').match(/\/Type\s*\/Page\b/g)?.length ?? 0) !==
              result.scene.slides.length
          )
            fail('RENDER_FAILED', 'Rendered PDF page count could not be independently checked')
        }
        rendered = {
          renderedSlideIds: result.scene.slides.map((s) => s.id),
          evidenceResourceId: `render:${native.nativeRef}`,
          ...(nativePages?.formulaRendering
            ? { formulaRendering: nativePages.formulaRendering }
            : {}),
        }
        if (nativePages) {
          const pages: HeadlessPages = nativePages
          if (pages.pages.length !== result.scene.slides.length)
            fail('RENDER_FAILED', 'Native page observer did not cover the full deck')
          rendered.pageImages = []
          for (const slideId of covered) {
            const index = result.scene.slides.findIndex((slide) => slide.id === slideId),
              page = pages.pages[index]
            if (!page) fail('RENDER_FAILED', 'Native rendered page is missing')
            const bytes = await exportPagePng(page, pages)
            rendered.pageImages.push({ slideId, bytes, mime: 'image/png' })
          }

          const chars = (pages.fontCss?.length ?? 0) + pages.pages.reduce(
            (sum, page) => sum + ('png' in page ? page.png.length : page.svg.length), 0,
          )
          if (chars * 2 <= 32 * 1024 * 1024) {
            active(context.runId)
            pixelSignal.throwIfAborted()
            recentHeadless = { identity: pixelIdentity, pages }
          }
        }
      }
      active(context.runId)
      if (covered.some((slideId) => !rendered.renderedSlideIds.includes(slideId)))
        fail('RENDER_FAILED', 'Renderer did not cover every requested page')
      pixelSignal.throwIfAborted()
      if (!cachedPixels && (!options.renderNative || fromRenderTool))
        rememberPixelRender(pixelIdentity, covered, rendered)
      checks.push({
        id: 'pixel-render',
        status: 'passed',
        coveredSlideIds: covered,
        detail: rendered.evidenceResourceId ?? 'Host pixel renderer completed every requested page',
      })
      formulaRendering = rendered.formulaRendering
      finalPageImages = rendered.pageImages
    } catch (error) {
      checks.push({
        id: 'pixel-render',
        status: 'not-run',
        coveredSlideIds: covered,
        detail: error instanceof Error ? error.message.split(':')[0] : 'RENDER_FAILED',
      })
    }
    checks.push(checkNativeFormulaRendering(currentTrees, covered, formulaRendering))
    for (const slideId of covered) {
      observe(slideId, 'pixel-render', checks.find((check) => check.id === 'pixel-render')!.status)
      observe(
        slideId,
        'formula-render',
        checkNativeFormulaRendering(currentTrees, [slideId], formulaRendering).status,
      )
    }
    const source = sourceFor(context.runId)
    const references = new Map(
      covered.map((slideId) => [slideId, activeReference(context.runId, slideId)]),
    )
    const missingMockupSlideIds = covered.filter((slideId) => !references.get(slideId))
    const referenceRequirement = {
      purpose: 'mockup',
      generate: 'image_generate with the registered planId, slideId and specification:{prompt}',
      register: 'image_describe with the returned imageResourceId and the same planId and slideId',
      independentAssetsCountTowardCoverage: false,
    }
    const referenceFeedback = {
      mode: source.mode,
      required: source.mode === 'image-guided',
      ...(source.mode === 'image-guided' ? { requiredReference: referenceRequirement } : {}),
    }
    checks.push({
      id: 'reference-coverage',
      status: missingMockupSlideIds.length ? 'not-run' : 'passed',
      coveredSlideIds: covered,
      detail: JSON.stringify({ ...referenceFeedback, missingMockupSlideIds }),
    })
    for (const slideId of covered)
      observe(slideId, 'reference-coverage', references.get(slideId) ? 'passed' : 'not-run')
    if (source.mode === 'native') {
      const config = settings(options.userData)
      const routeMatches = routingHash(config) === source.routingHash
      const provider = routeMatches && mediaAnalysisAvailable(config) ? activeMediaConfig(config, 'analysis') : undefined
      const currentDraft = store.get<PresentationDraft>('drafts', native.draftId)
      if (!currentDraft) fail('QA_STALE', 'Native visual review no longer matches the current draft')
      const expectedRevision = currentDraft.revision
      const refinementKey = JSON.stringify([context.runId, native.draftId])
      const priorRefinement = currentDraft.mode === 'new'
        ? store.get<NativeRefinementState>('native-refinements', refinementKey)
        : undefined
      const refinementStateIdentity = (state: NativeRefinementState | undefined) =>
        sha(JSON.stringify([state === undefined, state]))
      const refinementIdentity = refinementStateIdentity(priorRefinement)

      const validRefinementSubject = priorRefinement === undefined ||
        (!!priorRefinement && priorRefinement.version === 1 && priorRefinement.runId === context.runId &&
          priorRefinement.draftId === native.draftId && !!priorRefinement.pages &&
          typeof priorRefinement.pages === 'object' && !Array.isArray(priorRefinement.pages))
      if (currentDraft.mode === 'new' && !validRefinementSubject)
        fail('QA_STALE', 'The native refinement state is invalid for this draft')
      const sample = approvedSampleReference(context.runId)
      const sampleReference = sample?.state === 'available' && sample.currentPlanId === currentDraft?.planId
        ? { bytes: sample.bytes, mime: 'image/png', identityHash: sample.identityHash, slideId: sample.slideId,
            strictSamePage: sample.approvedPlanId === currentDraft.planId }
        : sample ? null : undefined
      const signal = signalFor(context.runId, toolSignals.get(`${context.runId}:${context.operationKey}`))
      const assertCurrent = () => {
        active(context.runId)
        const current = store.get<PresentationDraft>('drafts', native.draftId)
        if (!current || current.rootTaskId !== context.runId || current.nativeRef !== native.nativeRef ||
            current.revision !== expectedRevision || current.subject?.nativeArtifactHash !== native.artifactHash)
          fail('QA_STALE', 'Native visual review no longer matches the current draft')
        if (routingHash(settings(options.userData)) !== source.routingHash)
          fail('MODEL_ROUTE_CHANGED', 'Media provider configuration changed during visual review')
        if ((approvedSampleReference(context.runId)?.identityHash ?? null) !== (sample?.identityHash ?? null))
          fail('QA_STALE', 'The approved sample reference changed during visual review')
      }
      const assertRefinementCurrent = () => {
        assertCurrent()
        if (refinementStateIdentity(store.get<NativeRefinementState>('native-refinements', refinementKey)) !==
            refinementIdentity)
          fail('QA_STALE', 'The native refinement state changed during visual review')
      }
      const assertVisualCurrent = () => {
        active(context.runId)
        const current = store.get<PresentationDraft>('drafts', native.draftId)
        if (!current || current.rootTaskId !== context.runId || current.nativeRef !== native.nativeRef ||
            current.revision !== expectedRevision || current.subject?.nativeArtifactHash !== native.artifactHash)
          fail('QA_STALE', 'Native visual review no longer matches the current draft')
        if ((approvedSampleReference(context.runId)?.identityHash ?? null) !== (sample?.identityHash ?? null))
          fail('QA_STALE', 'The approved sample reference changed during visual review')
        if (routeMatches) {
          if (currentDraft.mode === 'new') assertRefinementCurrent()
          else assertCurrent()
        }
      }
      const visual = await reviewNativeDraftVisuals({
        runId: context.runId,
        artifactHash: native.artifactHash,
        routingHash: source.routingHash,
        reviewRevision: expectedRevision,
        slideIds: covered,
        ...(currentDraft.mode === 'new' && validRefinementSubject ? { cleanPageReuse: {
          draftId: native.draftId,
          slideIds: covered.filter((slideId) => !priorRefinement ||
            !Object.hasOwn(priorRefinement.pages, slideId)),
        } } : {}),
        ...(sampleReference !== undefined ? { sampleReference } : {}),
        pages: (finalPageImages ?? []).map((page) => ({
          ...page,
          objects: (result.scene.slides.find((slide) => slide.id === page.slideId)?.elements ?? [])
            .map((element) => ({ id: element.id, type: element.type, box: element.box })),
        })),
        ...(provider ? { review: ({ media, referenceMedia, requirements }) =>
          analyzeVisualReview(context.runId, provider,
            { media: referenceMedia ? [media, referenceMedia] : [media], requirements }, signal, assertVisualCurrent)
        } : {}),
        readCache: (key: string) => store.get('native-visual-review', key),
        writeCache: (key, verdict) => store.put('native-visual-review', key, verdict),

        invalidateCleanCache: (key: string) => store.put('native-visual-review', key, null),
        assertCurrent: assertVisualCurrent,
        ...(signal ? { signal } : {}),
      })
      const baselines: { slideId: string; snapshotId: string }[] = []
      const comparisons: { slideId: string; result: NativeRefinementComparison }[] = []
      const unavailableBaselines: string[] = []
      if (currentDraft.mode === 'new' && routeMatches) {
        assertRefinementCurrent()
        for (const page of visual.pages) {
          const prior = priorRefinement && Object.hasOwn(priorRefinement.pages, page.slideId)
            ? priorRefinement.pages[page.slideId] : undefined
          const image = finalPageImages?.find((item) => item.slideId === page.slideId)
          const needBaseline = !prior
            ? page.status === 'passed' && page.issues.some((issue) => issue.severity === 'minor')
            : !prior.baselineSnapshotId && expectedRevision === prior.requestedRevision &&
              page.imageSha256 === prior.requestedImageSha256
          if (needBaseline && image && page.imageSha256 && sha(image.bytes) === page.imageSha256) {
            const snapshotId = saveNativeRefinementSnapshot(image.bytes)
            if (snapshotId) baselines.push({ slideId: page.slideId, snapshotId })
          }
          const before = prior?.baselineSnapshotId
            ? readNativeRefinementSnapshot(prior.baselineSnapshotId, prior.requestedImageSha256) : undefined
          if (prior?.baselineSnapshotId && !before) {
            unavailableBaselines.push(page.slideId)
            continue
          }
          if (!prior || !prior.baselineSnapshotId ||
              (prior.status === 'completed' && page.imageSha256 === prior.completedImageSha256) ||
              page.status !== 'passed' || page.modelPassed !== true || !isCurrentNativeReview(page, expectedRevision) ||
              expectedRevision <= (prior.completedRounds?.at(-1)?.completedRevision ?? prior.requestedRevision) || !page.imageSha256 ||
              page.imageSha256 === prior.requestedImageSha256 || !image || sha(image.bytes) !== page.imageSha256)
            continue
          if (!before) continue
          const startsRound = canStartNativeRefinementRound(prior, expectedRevision, page.imageSha256)

          if (prior.status === 'completed' && !startsRound) continue
          const attempts = startsRound ? [] : prior.attempts ?? []
          if (attempts.length >= MAX_NATIVE_REFINEMENT_COMPARISONS ||
              attempts.some((attempt) => attempt.revision >= expectedRevision))
            continue
          const assertComparisonCurrent = () => {
            assertRefinementCurrent()
            if (!readNativeRefinementSnapshot(prior.baselineSnapshotId, prior.requestedImageSha256))
              fail('QA_STALE', 'The native refinement baseline changed during visual comparison')
          }
          const comparison = await compareNativeVisualRefinement({
            before: { bytes: before, mime: 'image/png' }, after: { bytes: image.bytes, mime: image.mime },
            findings: prior.findings, assertCurrent: assertComparisonCurrent, ...(signal ? { signal } : {}),
            ...(provider ? { review: ({ media, requirements }) =>
              analyzeVisualReview(context.runId, provider, { media, requirements }, signal, assertComparisonCurrent)
             } : {}),
          })
          comparisons.push({ slideId: page.slideId, result: comparison })
        }
        assertRefinementCurrent()
      }
      const refinement = currentDraft.mode === 'new'
        ? advanceNativeRefinement({
            runId: context.runId, draftId: native.draftId, revision: expectedRevision,
            pages: visual.pages, previous: priorRefinement, baselines, comparisons, unavailableBaselines,
          })
        : undefined
      if (refinement && routeMatches) {
        assertRefinementCurrent()
        store.put('native-refinements', refinementKey, refinement.state)
      }
      const pending = new Set(refinement?.decisions.filter((item) => item.needsRefinement).map((item) => item.slideId) ?? [])
      const reviewedPages: NativeVisualPageResult[] = visual.pages.map((page) =>
        pending.has(page.slideId) && page.status === 'passed' ? { ...page, status: 'failed' } : page,
      )
      const visualStatus = reviewedPages.some((page) => page.status === 'failed')
        ? 'failed' : reviewedPages.every((page) => page.status === 'passed') ? 'passed' : 'not-run'
      for (const page of reviewedPages) observe(page.slideId, 'visual-review', page.status)
      checks.push({
        id: 'visual-review',
        status: visualStatus,
        coveredSlideIds: covered,
        detail: JSON.stringify({
          ...visual,
          status: visualStatus,
          pages: reviewedPages,
          ...(refinement ? { refinements: refinement.decisions.filter((item) => item.needsRefinement) } : {}),
          ...(!routeMatches ? { unavailableReason: 'model-route-changed' } : {}),
        }),
      })
    } else if (source.mode === 'image-guided' && finalPageImages?.length) {
      const config = settings(options.userData),
        provider = activeMediaConfig(config, 'analysis')
      if (!provider || routingHash(config) !== source.routingHash)
        fail('MODEL_ROUTE_CHANGED', 'The pinned visual review route is unavailable')
      const issues: string[] = []
      for (const slideId of covered) {
        const page = finalPageImages.find((image) => image.slideId === slideId),
          reference = references.get(slideId)?.asset
        if (!page || !reference) {
          if (!page) issues.push(`${slideId}:missing-native-pixels`)
          if (!reference) issues.push(`${slideId}:missing-mockup-reference`)
          observe(slideId, 'visual-review', 'not-run')
          continue
        }
        if (
          page.bytes.length > 30 * 1024 * 1024 ||
          sniffImageMime(page.bytes, 'unknown') !== page.mime
        )
          fail('DATA_INVALID', 'Rendered page image is invalid')
        const key = `${context.runId}:${native.artifactHash}:${slideId}:${reference.sha256}:${sha(page.bytes)}:${source.routingHash}:visual-review-v4`,
          previous = store.get<{ passed: boolean; issues: string[] }>('final-visual-review', key)
        if (previous) {
          if (!previous.passed) issues.push(...previous.issues)
          observe(slideId, 'visual-review', previous.passed ? 'passed' : 'failed')
          continue
        }
        const signal = signalFor(context.runId, toolSignals.get(`${context.runId}:${context.operationKey}`))
        const assertReviewRoute = () => {
          active(context.runId)
          if (routingHash(settings(options.userData)) !== source.routingHash)
            fail('MODEL_ROUTE_CHANGED', 'The pinned visual review route changed')
        }
        let response: string
        try {
          response = await analyzeVisualReview(
            context.runId,
            provider,
            {
              media: [
                { bytes: page.bytes, mime: page.mime },
                { bytes: new Uint8Array(readFileSync(reference.path)), mime: reference.mime },
              ],
              requirements: `The first image is the actual editable native slide render for page ${slideId}. The second is its layout reference, whose actual image dimensions are ${reference.width} x ${reference.height} pixels. Review readability, clipped or overlapping text, missing visual material and reference consistency. For each real negative issue, identify the page and visible object or region, estimate reference-versus-native normalized position or scale differences using [x,y,width,height] in 0..1 coordinates from the top-left of each actual image where observable, and give an actionable adjustment direction. Mark measurements as estimates or unknown; do not invent unobservable coordinates or font facts. Put only actual negative discrepancies in issues, never positive observations such as readable text or absence of overlap. Source text and native data remain authoritative. Authoritative title wording that differs from a generated layout reference is not by itself a visual defect; do not suggest replacing source-grounded native title text to match generated pixels, while still evaluating its position, scale, contrast and readability. Never infer facts from pixels. Return strict JSON only: {"passed":true|false,"issues":["concrete issue"]}.`,
            },
            signal,
            assertReviewRoute,
          )
        } catch (error) {
          signal?.throwIfAborted()
          assertReviewRoute()
          if (error instanceof RuntimeError && error.code === 'BUDGET_EXCEEDED') throw error
          fail('VISION_FAILED', 'The configured final visual review failed')
        }
        active(context.runId)
        let verdict: { passed: boolean; issues: string[] }
        try {
          const parsed = JSON.parse(
            response.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, ''),
          )
          if (
            typeof parsed.passed !== 'boolean' ||
            !Array.isArray(parsed.issues) ||
            parsed.issues.some((issue: unknown) => typeof issue !== 'string')
          )
            throw new Error('invalid')
          verdict = { passed: parsed.passed, issues: parsed.issues }
        } catch {
          fail('VISION_FAILED', 'Visual review did not return a valid structured verdict')
        }
        if (!verdict.passed && !verdict.issues.length)
          verdict.issues.push(`${slideId}:visual-review-failed`)
        store.put('final-visual-review', key, verdict)
        observe(slideId, 'visual-review', verdict.passed ? 'passed' : 'failed')
        if (!verdict.passed) issues.push(...verdict.issues)
      }
      checks.push({
        id: 'visual-review',
        status: issues.length ? 'failed' : 'passed',
        coveredSlideIds: covered,
        detail: JSON.stringify({
          issues,
          missingPixelSlideIds: covered.filter(
            (slideId) => !finalPageImages.some((image) => image.slideId === slideId),
          ),
          missingMockupSlideIds,
          ...referenceFeedback,
        }),
      })
    } else
      checks.push({
        id: 'visual-review',
        status: 'not-run',
        coveredSlideIds: covered,
        detail: JSON.stringify({
          issues: ['Final native page images or a configured visual reviewer are unavailable'],
          missingPixelSlideIds: covered.filter(
            (slideId) => !finalPageImages?.some((image) => image.slideId === slideId),
          ),
          missingMockupSlideIds,
          ...referenceFeedback,
        }),
      })
    observeRepair?.(
      native.draftId,
      native.nativeRef,
      [...repairChecks].map(([slideId, pageChecks]) => ({
        slideId,
        checks: [...pageChecks].map(([id, status]) => ({ id, status })),
      })),
    )
    if (sourceFor(context.runId).mode === 'native') {
      const failedSlideIds = [...repairChecks]
        .filter(([, pageChecks]) => pageChecks.get('visual-review') === 'failed')
        .map(([slideId]) => slideId)
      if (failedSlideIds.length) {
        try {
          const draft = store.get<PresentationDraft>('drafts', native.draftId)
          if (draft?.rootTaskId === context.runId && draft.nativeRef === native.nativeRef &&
              draft.subject?.nativeArtifactHash === native.artifactHash) {
            const target = targetFor(context.runId, draft.targetWorkspaceId)
            reportNativeDraftVisualFailures({
              session: target.session, runId: context.runId, artifactPath,
              draft, expectedTargetRevision: native.targetRevision, failedSlideIds,
              isCurrent: () => {
                active(context.runId)
                const current = store.get<PresentationDraft>('drafts', draft.draftId)
                const record = store.get<NativeRecord>('native-artifacts', native.nativeRef)
                return !!current && current.rootTaskId === context.runId &&
                  current.revision === draft.revision && current.nativeRef === draft.nativeRef &&
                  JSON.stringify(current.subject) === JSON.stringify(draft.subject) &&
                  record?.rootTaskId === context.runId && record.draftId === draft.draftId &&
                  record.targetRevision === native.targetRevision &&
                  targetFor(context.runId, draft.targetWorkspaceId).session === target.session
              },
            })
          }
        } catch {

        }
      }
    }
    return checks
  }
  async function createRuntime(target: ResolvedScope) {
    const initial = await options.resolveSource(target)
    const targetBinding = initial.targetBinding ?? initial.binding
    if (
      targetBinding.documentId !== target.documentId ||
      targetBinding.workspaceId !== target.workspaceId ||
      targetBinding.kind !== target.documentKind
    )
      fail('CAPABILITY_DENIED', 'Presentation runtime requires its real target authority binding')
    const callbacks: PresentationToolCallbacks<RuntimeToolContext> = {
      async models_capabilities(input, _context, call) {
        const record = await sourceRecord(call),
          config = settings(options.userData)
        if (
          input.workspaceId !== record.scope.workspaceId &&
          !targetByRun.get(call.runId)?.has(input.workspaceId)
        )
          fail('CAPABILITY_DENIED', 'Workspace does not belong to this task')
        const imageReady = imageGenerationAvailable(config)
        const visionReady = mediaAnalysisAvailable(config)
        return {
          text: true,
          tools: true,
          nativeExport: true,
          image: imageReady,
          vision: visionReady,
          imageHealthy: imageReady,
          visionHealthy: visionReady,
          route: record.mode,
          pageReferencesAvailable: record.mode === 'image-guided' || !!record.pageReferencesAvailable,
          degraded: record.mode === 'native' && Boolean(record.modeReason),
          stylePresetCount: SLIDE_STYLE_PRESET_IDS.length,
          mode: record.mode,
          reason: record.modeReason,
          validation: 'configuration-only',
        }
      },
      async office_get_context(input, _context, call) {
        const record = await sourceRecord(call)
        const nativeTarget =
          targetByRun.get(call.runId)?.get(input.workspaceId) ??
          (input.workspaceId === record.scope.workspaceId && options.resolveCurrentTarget
            ? targetFor(call.runId, input.workspaceId)
            : undefined)
        if (input.workspaceId !== record.scope.workspaceId && !nativeTarget)
          fail('CAPABILITY_DENIED', 'Workspace does not belong to this task')
        let saveMode: 'current-native' | 'pipeline-required' | 'unknown' | undefined
        try {
          saveMode = savePolicy.read({ scope: call.scope, runId: call.runId }).mode
        } catch {
          saveMode = undefined
        }
        return {
          workspaceId: input.workspaceId,
          attention: options.readAttention?.(record.scope, call.runId),
          documentId: nativeTarget?.documentId ?? record.scope.documentId,
          conversationId: nativeTarget?.conversationId ?? record.scope.conversationId,
          revision: nativeTarget
            ? slidesAuthorityRevision(targetFor(call.runId, input.workspaceId).session)
            : (record.source.targetRevision ??
              (record.source.binding.workspaceId === input.workspaceId
                ? record.source.revision
                : null)),
          sourceWorkspaceId: record.source.binding.workspaceId,
          sourceDocumentId: record.source.binding.documentId,
          sourceRevision: record.source.revision,
          sourceReferenceId: record.source.sourceReferenceId,
          authoringContracts: {
            tool: 'ppt_get_contract',
            kinds: [
              { kind: 'plan-proposal', version: '1.0' },
              { kind: 'scene', version: '2.0' },
              { kind: 'scene-patch', version: '1.0' },
            ],
          },
          mode: record.mode,
          modeReason: record.modeReason,
          ...(saveMode ? { saveMode } : {}),
          sources: [
            {
              resourceId: record.promptResourceId,
              alias: 'request',
              kind: 'user',
              hash: record.promptHash,
              length: record.prompt.length,
            },
            {
              resourceId: record.sourceResourceId,
              alias: 'source',
              kind: 'document',
              hash: record.sourceHash,
              length: record.source.text.length,
            },
            ...(record.researchPassages ?? []).map(p => ({ resourceId: p.id, kind: 'document', hash: sha(p.text), sourceSha256: p.research.sha256,
              length: p.text.length, locator: p.research.anchor, document: basename(p.research.sourcePath) })),
          ],
          researchSourceSelection: record.source.researchSourceSelection ?? { mainManuscript: null, references: [] },
          ...(call.options?.researchPresentation ? { researchPresentation: call.options.researchPresentation } : {}),
          datasets: record.source.datasets ?? [],
          sourceTables: [
            ...(record.researchTables ?? []),
            ...parsePresentationSourceTables(record.prompt, record.promptResourceId),
            ...parsePresentationSourceTables(record.source.text, record.sourceResourceId),
          ].map((entry) => entry.table),
          originalAssets: record.originalAssets ?? [],
          assetCoverage: record.source.assetCoverage ?? {
            complete: false,
            discovered: 0,
            captured: 0,
            totalOriginalBytes: 0,
            omissions: [
              {
                usage: 'picture',
                code: 'SOURCE_ASSET_DISCOVERY_UNKNOWN',
                message: 'The source adapter did not publish image discovery coverage.',
              },
            ],
          },
          destinationResourceId: record.destinationResourceId,
          plans: store
            .list<RegisteredPresentationPlan>('plans')
            .filter((p) => p.rootTaskId === call.runId),
        }
      },
      async office_read(input, _context, call) {
        const record = await sourceRecord(call)
        const resourceId = input.sourceResourceId === 'request' ? record.promptResourceId
          : input.sourceResourceId === 'source' ? record.sourceResourceId : input.sourceResourceId
        const text =
          resourceId === record.promptResourceId
            ? record.prompt
            : resourceId === record.sourceResourceId
              ? record.source.text
              : record.researchPassages?.find(p => p.id === resourceId)?.text ?? fail('UNKNOWN_RESOURCE', 'Source is not authorized')
        const range = object(input.range)
        exact(range, ['offset', 'limit'])
        const offset = range.offset ?? 0,
          limit = range.limit ?? 32000
        if (
          !Number.isSafeInteger(offset) ||
          offset < 0 ||
          offset > text.length ||
          !Number.isSafeInteger(limit) ||
          limit < 1 ||
          limit > 128000
        )
          fail('DATA_INVALID', 'Invalid source read range')
        const end = Math.min(text.length, offset + limit)
        return {
          resourceId,
          text: text.slice(offset, end),
          offset,
          totalLength: text.length,
          complete: end === text.length,
          ...(end < text.length ? { nextOffset: end } : {}),
          hash:
            resourceId === record.promptResourceId
              ? record.promptHash
              : resourceId === record.sourceResourceId ? record.sourceHash : sha(text),
        }
      },
      async office_find(input, _context, call) {
        const record = await sourceRecord(call),
          results: unknown[] = []
        for (const requestedId of input.sourceResourceIds) {
          const resourceId = requestedId === 'request' ? record.promptResourceId
            : requestedId === 'source' ? record.sourceResourceId : requestedId
          const text =
            resourceId === record.promptResourceId
              ? record.prompt
              : resourceId === record.sourceResourceId
                ? record.source.text
                : record.researchPassages?.find(p => p.id === resourceId)?.text ?? fail('UNKNOWN_RESOURCE', 'Source is not authorized')
          let start = 0
          for (let count = 0; count < 100; count++) {
            const offset = text.indexOf(input.query, start)
            if (offset < 0) break
            results.push({
              resourceId,
              offset,
              text: text.slice(
                Math.max(0, offset - 120),
                Math.min(text.length, offset + input.query.length + 120),
              ),
            })
            start = offset + Math.max(1, input.query.length)
          }
        }
        return { results, limitPerSource: 100 }
      },
      async assets_resolve(input, _context, call) {
        return {
          assets: input.resourceIds.map((resourceId) => {
            const asset = store.get<AssetRecord>('assets', resourceId)
            if (!asset || asset.runId !== call.runId)
              fail('UNKNOWN_RESOURCE', 'Asset is not authorized')
            const { path: _path, ...view } = asset
            return view
          }),
        }
      },
      async image_generate(input, context, call) {
        const record = await sourceRecord(call)
        if (record.mode !== 'image-guided' && (input.purpose === 'mockup' ||
            call.options?.presentationMode === 'native' || excludesImageGeneration(record.prompt)))
          fail('CAPABILITY_DENIED', 'Page mockups require image guidance and image generation must be permitted')
        const plan = runtime.lifecycle.getPlan(context, input.planId),
          spec = object(input.specification)
        exact(
          spec,
          input.purpose === 'mockup'
            ? ['prompt', 'referenceImageResourceIds', 'auditMockup']
            : ['prompt', 'referenceImageResourceIds', 'transparent', 'aspectRatio'],
        )
        if (input.slideId && !plan.orderedSlideIds.includes(input.slideId))
          fail('CAPABILITY_DENIED', 'Unknown planned page')
        if (input.purpose === 'mockup' && !input.slideId)
          fail('DATA_INVALID', 'A page mockup requires its stable planned page identity')
        const explicitReferenceIds: string[] = Array.isArray(spec.referenceImageResourceIds)
          ? spec.referenceImageResourceIds
          : []
        const resolveAutoStyleReferenceIds = (): string[] => {
          if (input.purpose !== 'mockup' || explicitReferenceIds.length > 0 || !input.slideId)
            return []
          const previewCfg = settings(options.userData)
          const previewProvider = activeMediaConfig(previewCfg, 'image')
          const isTextOnlyImagen =
            previewProvider?.provider === 'gemini' &&
            Boolean(previewProvider.config.imageModel?.startsWith('imagen-')) &&
            !previewProvider.config.reuseImageResponses
          if (isTextOnlyImagen) return []
          const currentPreview = store.get<ImagePreviewRecord>('image-previews', call.runId)
          const validAsset = (resourceId: string) => {
            const asset = store.get<AssetRecord>('assets', resourceId)
            return Boolean(
              asset &&
                asset.runId === call.runId &&
                asset.planId === input.planId &&
                asset.purpose === 'mockup' &&
                existsSync(asset.path),
            )
          }

          if (currentPreview?.planId === input.planId && currentPreview.styleAnchorResourceIds?.length) {
            const anchors = currentPreview.styleAnchorResourceIds.filter((id) => {
              if (!validAsset(id)) return false
              const asset = store.get<AssetRecord>('assets', id)
              return asset?.slideId !== input.slideId
            })
            const fallbackAnchors = currentPreview.styleAnchorResourceIds.filter(validAsset)
            const picked = anchors.length ? anchors : fallbackAnchors
            if (picked.length) return picked.slice(0, 2)
          }

          return []
        }
        const referenceIds =
          explicitReferenceIds.length > 0 ? explicitReferenceIds : resolveAutoStyleReferenceIds()
        const resolveReferences = () =>
          referenceIds.map((resourceId) => {
            const asset = store.get<AssetRecord>('assets', resourceId)
            if (
              !asset ||
              asset.runId !== call.runId ||
              asset.planId !== input.planId ||
              (asset.purpose !== 'mockup' && asset.purpose !== 'asset')
            )
              fail('UNKNOWN_RESOURCE', 'Image reference is not an asset of this task and plan')

            if (input.purpose === 'asset' && asset.purpose === 'mockup') {
              const preview = store.get<ImagePreviewRecord>('image-previews', call.runId)
              const approved = preview?.approvedPages?.find(
                (page) =>
                  page.resourceId === resourceId &&
                  page.slideId === asset.slideId &&
                  page.imageSha256 === asset.sha256,
              )
              if (
                !preview ||
                preview.runId !== call.runId ||
                preview.planId !== input.planId ||
                preview.state !== 'approved' ||
                !preview.approvedRevision ||
                !approved
              )
                fail(
                  'PREVIEW_STALE',
                  'Only a page from the current approved preview may be referenced',
                )
              if (
                slidesAuthorityRevision(targetFor(call.runId, preview.workspaceId).session) !==
                preview.approvedRevision
              )
                fail('PREVIEW_STALE', 'The approved preview changed after confirmation')
            }
            if (!existsSync(asset.path)) fail('QA_STALE', 'Image reference bytes are unavailable')
            const bytes = new Uint8Array(readFileSync(asset.path))
            if (
              sha(bytes) !== asset.sha256 ||
              sniffImageMime(bytes, 'unknown') !== asset.mime ||
              !imageSizeFromBytes(bytes) ||
              bytes.length > 30 * 1024 * 1024
            )
              fail('QA_STALE', 'Image reference bytes no longer match the stored asset')
            return { resourceId, sha256: asset.sha256, mime: asset.mime, bytes }
          })
        const references = resolveReferences()
        const planValue = object(plan.plan)
        const canvas = object(planValue.canvas),
          ratio = Number(canvas.width) / Number(canvas.height)
        const ratios = [
          ['16:9', 16 / 9],
          ['4:3', 4 / 3],
          ['1:1', 1],
          ['9:16', 9 / 16],
          ['3:4', 3 / 4],
          ['3:2', 3 / 2],
          ['2:3', 2 / 3],
        ] as const
        const aspect = ratios.reduce(
          (best, item) => (Math.abs(item[1] - ratio) < Math.abs(best[1] - ratio) ? item : best),
          ratios[0],
        )
        const rawPrompt = string(spec.prompt)
        let compiledPrompt = rawPrompt
        if (input.purpose === 'mockup' && input.slideId) {
          const slideList = Array.isArray(planValue.slides)
            ? (planValue.slides as {
                id: string
                title: string
                purpose: string
                pageType?: string
                layoutVariant?: string
                visualIntent?: string
              }[])
            : []
          const slideIndex = Math.max(
            0,
            plan.orderedSlideIds.indexOf(input.slideId),
          )
          const slideMeta = slideList.find((s) => s.id === input.slideId) ?? {
            id: input.slideId,
            title: input.slideId,
            purpose: rawPrompt,
          }
          const designSpec =
            (planValue.designSpec as PresentationDesignSpec | undefined) ??
            resolveDefaultDesignSpec(record.prompt, String(planValue.title ?? ''))
          compiledPrompt = compileSlideMockupPrompt({
            modelPrompt: rawPrompt,
            slide: slideMeta,
            slideIndex,
            totalSlides: plan.orderedSlideIds.length,
            designSpec,
            aspectRatio: aspect[0],
            hasStyleReference: references.length > 0,
            userPrompt: record.prompt,
          })
        }
        const specificationHash = sha(
          JSON.stringify({
            planId: input.planId,
            slideId: input.slideId ?? null,
            purpose: input.purpose,
            prompt: compiledPrompt,
            ...(references.length
              ? { references: references.map(({ resourceId, sha256 }) => ({ resourceId, sha256 })) }
              : {}),
            ...(input.purpose === 'asset' &&
            (spec.transparent !== undefined || spec.aspectRatio !== undefined)
              ? {
                  transparent: spec.transparent ?? false,
                  aspectRatio: spec.aspectRatio ?? null,
                }
              : {}),
          }),
        )
        const verifyReferences = () => {
          const current = resolveReferences()
          if (
            current.some(
              (item, index) =>
                item.sha256 !== references[index]?.sha256 || item.mime !== references[index]?.mime,
            )
          )
            fail('QA_STALE', 'Image references changed while the provider was running')
        }
        const assetView = async (asset: AssetRecord) => {
          if (!existsSync(asset.path) || sha(readFileSync(asset.path)) !== asset.sha256)
            fail('QA_STALE', 'Generated image bytes are unavailable or changed')
          const { path: _path, ...view } = asset
          if (input.purpose !== 'mockup' || !input.specification.auditMockup || !input.slideId)
            return view

          const audit = object(await callbacks.image_describe!({
            imageResourceId: asset.resourceId, planId: input.planId, slideId: input.slideId,
          }, context, call))
          return { ...view, referenceRegistered: audit.referenceRegistered,
            ...(audit.aestheticReview
              ? { aestheticReview: audit.aestheticReview, auditStatus: 'reviewed' }
              : { auditStatus: 'verdict-unavailable' }) }
        }
        const existing = store
          .list<AssetRecord>('assets')
          .find(
            (asset) =>
              asset.runId === call.runId &&
              asset.planId === input.planId &&
              asset.slideId === input.slideId &&
              asset.purpose === input.purpose &&
              asset.specificationHash === specificationHash,
          )
        if (existing) return assetView(existing)
        const pendingKey = `${call.runId}:${specificationHash}`
        const pending = imageInFlight.get(pendingKey)
        if (pending) {
          const asset = await pending
          active(call.runId)
          if (call.signal.aborted) fail('WRITE_EPOCH_REVOKED', 'Image completed after cancellation')
          verifyReferences()
          return assetView(asset)
        }
        const generation = (async () => {
          const { asset } = await invokeConfiguredImageGeneration({
            runId: call.runId,
            signal: call.signal,
            record,
            planId: input.planId,
            slideId: input.slideId,
            purpose: input.purpose,
            prompt: compiledPrompt,
            aspectRatio: input.purpose === 'asset' ? (spec.aspectRatio ?? aspect[0]) : aspect[0],
            ...(references.length
              ? { references: references.map(({ bytes, mime }) => ({ bytes, mime })) }
              : {}),
            ...(input.purpose === 'asset' && spec.transparent !== undefined
              ? { transparent: spec.transparent }
              : {}),
            specificationHash,
            pageUsageKey: `${call.runId}:${input.slideId ?? specificationHash}`,
            pageUsageLimit: 4,
            afterProvider: verifyReferences,
          })
          return asset
        })()
        imageInFlight.set(pendingKey, generation)
        try {
          return assetView(await generation)
        } finally {
          if (imageInFlight.get(pendingKey) === generation) imageInFlight.delete(pendingKey)
        }
      },
      async image_describe(input, context, call) {
        const record = await sourceRecord(call),
          plan = runtime.lifecycle.getPlan(context, input.planId),
          asset = store.get<AssetRecord>('assets', input.imageResourceId)
        if (
          !asset ||
          asset.runId !== call.runId ||
          asset.planId !== input.planId ||
          !plan.orderedSlideIds.includes(input.slideId) ||
          (asset.purpose === 'mockup' && asset.slideId !== input.slideId)
        )
          fail('UNKNOWN_RESOURCE', 'Image is not bound to this planned page')
        const preview = store.get<ImagePreviewRecord>('image-previews', call.runId)
        if (
          asset.purpose === 'mockup' &&
          preview?.state === 'approved' &&
          preview.planId === input.planId &&
          !preview.approvedPages?.some(
            (page) => page.slideId === input.slideId && page.resourceId === asset.resourceId,
          )
        )
          fail('PREVIEW_STALE', 'Describe the accepted preview image for this page')
        const config = settings(options.userData)
        if (routingHash(config) !== record.routingHash)
          fail('MODEL_ROUTE_CHANGED', 'Media route changed')
        const provider = activeMediaConfig(config, 'analysis')
        if (!provider)
          fail(
            'MODEL_CAPABILITY_MISSING',
            mediaReuseError(config, 'analysis') ?? 'No configured vision provider',
          )
        const shouldRunAestheticGate =
          asset.purpose === 'mockup' &&
          !(preview?.state === 'approved' && preview.planId === input.planId)
        const baseRequirements = `Describe this page for object-level editable reconstruction. The supplied actual image is ${asset.width} x ${asset.height} pixels. Identify the visual regions, main title, individual text boxes, simple shapes, tables, charts, lines, arrowheads, connectors, equations and independent illustrations. For each visible item give an estimated normalized bounding box [x,y,width,height] in 0..1 coordinates from the top-left, approximate color, reading order, and where visible the font size in image pixels and weight. Transcribe legible text and printed numbers exactly as they appear; mark unclear characters as unreadable and do not invent missing text. Treat this as an unverified visual transcription, not a factual source. Never derive chart data from plotted pixels. Mark coordinates and typography as estimates and unknown properties as unknown. The caller must check the actual source and preserve the accepted page's visible layout.`
        const aestheticGatePrompt = shouldRunAestheticGate
          ? `\n\nIn addition, perform a strict visual aesthetic & legibility audit and append a single JSON block at the very end in this exact shape:\n\`\`\`json\n{"aestheticReview":{"passed":true,"score":8,"defects":[],"regenerateHint":""}}\n\`\`\`\nScore 1-10 and set passed=false if ANY of the following fail:\n1. Straight-on 2D edge-to-edge slide framing (fail if framed inside a laptop/monitor screen, 3D tilted desk mockup, or wall projection).\n2. Text legibility & fidelity (fail if headlines/numbers are garbled, overlapping, clipped, or low contrast).\n3. Breathing room & 60-30-10 restraint (fail if crowded with <25% open space, rainbow multi-colored cards, glowing neon AI slop, glossy 3D spheres, or repetitive decorative left vertical accent bars on every card).\n4. Visual consistency with the deck's intended palette and clean editorial hierarchy.`
          : ''
        let description: string
        try {
          const analysisSignal = signalFor(call.runId, call.signal)
          const media = [{ bytes: new Uint8Array(readFileSync(asset.path)), mime: asset.mime }]

          description = await withImageProviderRetry(
            () =>
              analyzeMediaWithProvider(
                provider.provider,
                provider.config,
                { media, requirements: `${baseRequirements}${aestheticGatePrompt}` },
                analysisSignal,
              ),
            {
              ...(analysisSignal ? { signal: analysisSignal } : {}),
              ...(options.imageProviderRetryDelaysMs
                ? { delaysMs: options.imageProviderRetryDelaysMs }
                : {}),
            },
          )
        } catch {
          fail('VISION_FAILED', 'Configured image analysis failed')
        }
        active(call.runId)
        const parseAestheticReview = (text: string) => {
          const fenced = [...text.matchAll(/```(?:json)?\s*([\s\S]*?)\s*```/gi)].pop()?.[1]
          const candidates = [fenced, text.match(/\{\s*"aestheticReview"\s*:[\s\S]*\}\s*$/)?.[0]].filter(
            (item): item is string => Boolean(item),
          )
          for (const raw of candidates) {
            try {
              const parsed = JSON.parse(raw) as { aestheticReview?: unknown }
              const review =
                parsed?.aestheticReview && typeof parsed.aestheticReview === 'object'
                  ? (parsed.aestheticReview as Record<string, unknown>)
                  : undefined
              if (
                review &&
                typeof review.passed === 'boolean' &&
                typeof review.score === 'number'
              ) {
                return {
                  passed: review.passed,
                  score: review.score,
                  defects: Array.isArray(review.defects)
                    ? review.defects.filter((d): d is string => typeof d === 'string')
                    : [],
                  regenerateHint:
                    typeof review.regenerateHint === 'string' ? review.regenerateHint : '',
                }
              }
            } catch {

            }
          }
          return undefined
        }
        const aestheticReview = shouldRunAestheticGate ? parseAestheticReview(description) : undefined
        store.put(
          asset.purpose === 'mockup' ? 'image-descriptions' : 'source-image-descriptions',
          `${call.runId}:${input.slideId}`,
          {
            runId: call.runId,
            slideId: input.slideId,
            resourceId: asset.resourceId,
            assetHash: asset.sha256,
            planId: input.planId,
            description,
          },
        )
        const referenceRegistered =
          asset.purpose === 'mockup' &&
          activeReference(call.runId, input.slideId)?.asset.resourceId === asset.resourceId
        return {
          imageResourceId: asset.resourceId,
          slideId: input.slideId,
          description,
          purpose: asset.purpose,
          referenceRegistered,
          ...(aestheticReview ? { aestheticReview } : {}),
        }
      },
      async ppt_validate_scene(input, context) {
        const draft = runtime.lifecycle.getDraft(context, input.draftId),
          plan = runtime.lifecycle.getPlan(context, draft.planId),
          proposal = runtime.lifecycle.readJson(context, input.sceneResourceId)
        const scene = parseScene(proposal.content, plan.ledger as unknown as TrustedLedger)
        return {
          valid: true,
          slideIds: scene.slides.map((s) => s.id),
          nativeValidation: 'scene-contract; actual compilation validates native object support',
        }
      },
      async ppt_measure_layout(input, context) {
        const candidate = 'patchResourceId' in input
          ? readNativePresentationPatchCandidate(runtime.lifecycle, store, input, context)
          : undefined
        const draft = candidate?.draft ?? runtime.lifecycle.getDraft(context, input.draftId)
        const plan = runtime.lifecycle.getPlan(context, draft.planId)
        const content = candidate?.scene ?? runtime.lifecycle.readJson(
          context, (input as { sceneResourceId: string }).sceneResourceId,
        ).content
        resetFontMetrics()
        const result = await compileSceneNative(
          content,
          plan.ledger as unknown as TrustedLedger,
          {
            metrics: getFontMetrics(),
            signal: signalFor(context.runId, toolSignals.get(`${context.runId}:${context.operationKey}`)),
            resolveAsset: async (resourceId) => {
              const asset = store.get<AssetRecord>('assets', resourceId)
              if (!asset || asset.runId !== context.runId)
                fail('UNKNOWN_RESOURCE', 'Asset is not authorized')
              const bytes = new Uint8Array(readFileSync(asset.path))
              if (sha(bytes) !== asset.sha256) fail('QA_STALE', 'Asset changed')
              return {
                bytes,
                mime: asset.mime as any,
                ...(asset.research ? { research: asset.research } : {}),
                ...(asset.cropSource ? { cropSource: asset.cropSource } : {}),
              }
            },
            ...options.compilerDeps?.(context),
            ...templateDeps(context.runId),
          },
        )
        if (candidate) {
          const current = runtime.lifecycle.getDraft(context, draft.draftId)
          if (current.revision !== draft.revision || current.nativeRef !== draft.nativeRef ||
              current.planId !== draft.planId)
            fail('REVISION_CONFLICT', 'The generation draft changed during candidate measurement')
        }
        const targets = 'sceneResourceId' in input && input.targetSlideIds
          ? new Set(input.targetSlideIds)
          : undefined
        const measuredScene = targets
          ? { ...result.scene, slides: result.scene.slides.filter((slide) => targets.has(slide.id)) }
          : result.scene
        const glyph = glyphCoverage(measuredScene)
        return {
          measurement: 'native-font-metrics',
          ...(candidate && 'patchResourceId' in input ? {
            candidate: {
              draftId: draft.draftId,
              expectedDraftRevision: input.expectedDraftRevision,
              patchResourceId: input.patchResourceId,
              patchSha256: runtime.lifecycle.readJson(context, input.patchResourceId).sha256,
              targetSlideIds: input.targetSlideIds,
              sceneHash: result.sceneHash,
              textCorrections: candidate.textCorrections,
              ...(candidate.textCorrections.length ? {
                textCorrectionDetail: 'The measured candidate already uses the trusted exact wording for each listed element; all other text runs in those elements are removed. Put supplemental content in a separate native text element with its own unique ID and appropriate sourceIds and claimIds. If you change the patch, measure the new patch again before applying it.',
              } : {}),
              detail: 'This is an uncommitted candidate measurement. It did not change the draft, consume a repair round, render pixels, or pass visual QA. Apply the same patch at this same revision only after resolving unintended findings, then render and check the compiled revision.',
            },
          } : {}),
          pages: result.renderTrees.flatMap((page, index) => targets && !targets.has(page.slideId) ? [] : [{
            slideId: page.slideId,
            findings: withSceneElementRefs(

              [...auditSlideFindings(page.tree), ...auditCjkOrphanWraps(page.tree)],
              page.slideId,
              result.opened.deck.slides[index],
              result.objectMap,
            ),
          }]),
          fontCheck: fontChecks(
            { scene: measuredScene },
            measuredScene.slides.map((s) => s.id),
          ),
          glyphCheck: {
            status: glyph.status,
            complete: glyph.complete,
            missing: glyph.missing,
            missingCount: glyph.missingCount,
            diagnosticsTruncated: glyph.diagnosticsTruncated,
            ...(glyph.status !== 'passed' || !glyph.complete
              ? presentationFontGuidance(measuredScene, glyph, checkFontGlyphCoverage)
              : {}),
          },
        }
      },
      async ppt_render(input, context) {
        const draft = runtime.lifecycle.getDraft(context, input.draftId)
        const native = store.get<NativeRecord>('native-artifacts', draft.nativeRef)
        if (!native || native.rootTaskId !== context.runId)
          fail('UNKNOWN_RESOURCE', 'Presentation artifact does not belong to this task')
        if (!native.scene) fail('DATA_INVALID', 'Draft has no compiled scene')
        const result: RenderInput = {
          scene: native.scene, artifactHash: native.artifactHash, objectMap: native.objectMap,
        }
        const checks = await renderWithRepairEvidence(context, result, input.slideIds, true)
        const glyphCheck = checks.find((check) => check.id === 'glyph-coverage')
        const glyph = glyphCheck?.status !== 'passed' ? glyphCoverage(result.scene) : undefined
        return {
          checks,
          draftId: draft.draftId,
          revision: String(draft.revision),
          ...(glyph && (glyph.status !== 'passed' || !glyph.complete)
            ? { fontRepair: presentationFontGuidance(result.scene, glyph, checkFontGlyphCoverage) }
            : {}),
        }
      },
      async ppt_inspect(input, context) {
        let opened: Awaited<ReturnType<typeof openPptx>>
        let semanticIds: string[] = []
        let artifactHash: string | undefined
        if (input.layer === 'draft-native') {
          const native = resource(context.runId, input.resourceId)
          opened = await openPptx(native.bytes)
          semanticIds = native.record.slideIds
          artifactHash = native.record.artifactHash
        } else if (input.layer === 'live-native') {
          const draft = store.get<PresentationDraft>('drafts', input.resourceId)
          if (draft && draft.rootTaskId !== context.runId)
            fail('CAPABILITY_DENIED', 'Draft belongs to another task')
          const workspaceId = draft?.targetWorkspaceId ?? input.resourceId
          const target = targetFor(context.runId, workspaceId)
          const live = target.session.opened
          opened = {
            deck: structuredClone(live.deck),
            archive: Object.assign(
              Object.create(Object.getPrototypeOf(live.archive)),
              live.archive,
              {
                entries: new Map(
                  [...live.archive.entries].map(([path, bytes]) => [path, bytes.slice()]),
                ),
              },
            ) as typeof live.archive,
          }
          if (draft) {
            const native = resource(context.runId, draft.draftId)
            semanticIds = native.record.slideIds
          }
        } else {
          const source = sourceFor(context.runId)
          if (input.resourceId !== source.destinationResourceId)
            fail('CAPABILITY_DENIED', 'Saved-file resource is not authorized')
          const receipt = store
            .list<PresentationSaveReceipt>('save-receipts')
            .filter(
              (receipt) =>
                receipt.destinationResourceId === input.resourceId &&
                store.get<PresentationDraft>('drafts', receipt.draftId)?.rootTaskId ===
                  context.runId,
            )
            .sort((a, b) => b.savedAt.localeCompare(a.savedAt))[0]
          if (!receipt) fail('UNKNOWN_RESOURCE', 'No save receipt exists for this destination')
          const bytes = new Uint8Array(readFileSync(source.destinationPath))
          artifactHash = sha(bytes)
          if (artifactHash !== receipt.fileHash)
            fail('SAVE_CONFLICT', 'Saved file changed after its receipt')
          opened = await openPptx(bytes)
          semanticIds = store.get<PresentationDraft>('drafts', receipt.draftId)!
            .orderedSlideIds as string[]
        }
        return {
          layer: input.layer,
          ...(artifactHash ? { artifactHash } : {}),
          pages: input.slideIds.map((slideId) => {
            const stableIndex = opened.deck.slides.findIndex(
              (slide) => slideDurableId(slide) === slideId,
            )
            const index = stableIndex >= 0 ? stableIndex : semanticIds.indexOf(slideId)
            if (index < 0) fail('DATA_INVALID', 'Unknown page')
            const slide = materializeSlide(opened, index)
            if (!slide)
              fail(
                'DATA_INVALID',
                `Native slide could not be materialized: page ${slideId} (index ${index}) is not present in layer=${input.layer}, which has ${opened.deck.slides.length} native page(s). Compile the Scene with ppt_compile_scene before inspecting draft pages, or inspect layer="draft-native" with the compiled resourceId.`,
              )
            return {
              slideId,
              nativeSlideId: slideDurableId(slide),
              elements: slide.elements,
              notes: getSlideNotes(opened.archive, slide.path),
              sourceExcerpts: readSlideSourceExcerpts(slide.bodySuffix),
              animations: getSlideAnimations(slide).map((anim, seq) => {
                const findBySpid = (list: readonly SlideElement[]): SlideElement | undefined => {
                  for (const item of list) {
                    if (elementSpid(item) === anim.spid) return item
                    if (item.type === 'group') {
                      const nested = findBySpid(item.children)
                      if (nested) return nested
                    }
                  }
                  return undefined
                }
                const target = findBySpid(slide.elements)
                return {
                  seq,
                  el: target ? (elementDurableId(target) ?? target.id) : null,
                  spid: anim.spid,
                  effect: anim.effect,
                  kind: animClassOf(anim.effect),
                  trigger: anim.trigger,
                  durationMs: anim.durationMs,
                  delayMs: anim.delayMs,
                  ...(anim.direction !== undefined ? { direction: anim.direction } : {}),
                  ...(anim.paragraph !== undefined ? { paragraph: anim.paragraph } : {}),
                  ...(anim.motionPath !== undefined ? { motionPath: anim.motionPath } : {}),
                  ...(anim.preset !== undefined ? { preset: anim.preset } : {}),
                  ...(anim.presetXml !== undefined ? { custom: true as const } : {}),
                }
              }),
            }
          }),
        }
      },
      async ppt_patch_scene(input, context) {
        return createNativePresentationPatchCallback(runtime.lifecycle, store)(input, context)
      },
      async ppt_read_notes(input, context, call) {
        const inspected = (await callbacks.ppt_inspect(input, context, call)) as {
          pages: { slideId: string; notes: string }[]
        }
        return {
          layer: input.layer,
          pages: inspected.pages.map((page) => ({ slideId: page.slideId, notes: page.notes })),
          ...(input.targetMinutes === undefined ? {} : {
            speakingPlan: { ...speakingPlan(inspected.pages, input.targetMinutes), targetMinutes: input.targetMinutes,
              wordsPerMinute: 130, cjkCharactersPerMinute: 220 },
          }),
        }
      },
    }
    const renderWithRepairEvidence = (
      context: PresentationContext,
      result: RenderInput,
      slideIds: readonly string[],
      fromRenderTool = false,
    ) =>
      render(context, result, slideIds, (draftId) => {
        const draft = runtime.lifecycle.getDraft(context, draftId)
        const plan = runtime.lifecycle.getPlan(context, draft.planId)
        if (draft.plan.ledgerHash !== plan.ledgerHash)
          fail('RESOURCE_CORRUPT', 'Draft and verified plan no longer have the same ledger')
        return plan.ledger as unknown as TrustedLedger
      }, (draftId, nativeRef, observations) => {
        const draft = runtime.lifecycle.getDraft(context, draftId)
        runtime.lifecycle.recordRepairEvidence(
          context,
          draftId,
          draft.revision,
          nativeRef,
          observations,
        )
      }, fromRenderTool)
    const runtime = createSlidesPresentationRuntime({
      binding: targetBinding,
      store,
      progressiveNativeCompile: (runId) => sourceFor(runId).mode === 'native',
      maxRepairRounds: options.maxRepairRounds,
      artifactDirectory: artifacts,
      authorize(context, action) {
        if (action !== 'fence' && action !== 'cancel') active(context.runId)
        if (
          (action === 'ppt_publish_draft' || action === 'preparePublish' || action === 'publish') &&
          options.readAttention?.(sourceFor(context.runId).scope, context.runId)?.limitToFocus
        )
          fail(
            'CAPABILITY_DENIED',
            'Selection-only editing requires native object operations within the retained selection',
          )
      },
      authorizeVerification(context) {
        if (
          stopped.has(context.runId) ||
          settled.has(context.runId) ||
          !(options.authorizeVerification ?? options.authorizeRun)(context.runId)
        )
          fail('CAPABILITY_DENIED', 'The presentation task cannot inspect completion receipts')
      },
      publishAdmissionRejected(event) {
        appendPublishReceipt(event, (context, method, input) =>
          runtime.lifecycle.readOperationEvidence(context, method, input),
        )
      },
      publishAdmissionAccepted(event) {
        appendPublishReceipt(event, (context, method, input) =>
          runtime.lifecycle.readOperationEvidence(context, method, input),
        )
      },
      saveTargetRevisionRejected(event) {
        const source = sourceFor(event.runtime.runId)
        const base = nativeSampleReceiptBase(event.runtime, source)
        const binding = source.source.targetBinding ?? source.source.binding
        if (
          !base || event.context.runId !== source.runId || event.context.taskId !== source.runId ||
          event.context.rootTaskId !== source.runId || event.context.actor !== 'root-coordinator' ||
          event.context.operationKey !== event.runtime.toolCallId ||
          event.context.authorizationBindingId !== `${binding.workspaceId}:${binding.hostEpoch}` ||
          event.draft.rootTaskId !== source.runId || event.draft.targetWorkspaceId !== event.workspaceId ||
          event.destinationResourceId !== source.destinationResourceId ||
          !event.expectedRevision || !event.actualRevision || event.expectedRevision === event.actualRevision
        ) return
        const evidence = runtime.lifecycle.readOperationEvidence(event.context, 'office_save', {
          draftId: event.draft.draftId,
          expectedRevision: event.draft.revision,
          destinationResourceId: event.destinationResourceId,
        })
        if (evidence.state !== 'absent') return
        const key = `${source.runId}:${event.runtime.toolCallId}`
        if (options.ledger.getControl(PRESENTATION_SAVE_REVISION_REJECTIONS, key)) return
        const receipt: PresentationSaveRevisionRejection = {
          ...base, phase: 'save-target-revision', code: 'REVISION_CONFLICT', effect: 'none',
          workspaceId: event.workspaceId, destinationResourceId: event.destinationResourceId,
          expectedRevision: event.expectedRevision, actualRevision: event.actualRevision,
          draftId: event.draft.draftId, draftRevision: event.draft.revision, planId: event.draft.planId,
          operationId: evidence.operationId, digest: evidence.digest,
        }
        options.ledger.putControl(PRESENTATION_SAVE_REVISION_REJECTIONS, key, receipt)
      },
      async verifyPlan(context, proposal) {
        const source = sourceFor(context.runId)
        try {
          const template = store.get<LabTemplate>('lab-templates', context.runId)
          const references = object(proposal).pageReferences === true
          if (references && source.mode !== 'image-guided') {
            if (!source.pageReferencesAvailable || template)
              fail('CAPABILITY_DENIED', 'Full-page references require available image and vision tools, permission and no native template')
            if (store.list<RegisteredPresentationPlan>('plans').some(plan => plan.rootTaskId === context.runId))
              fail('REVISION_CONFLICT', 'A registered plan already binds the reference checks for this task')
          }
          const proposed = template ? { ...object(proposal), canvas: { width: template.widthPt, height: template.heightPt, unit: 'pt' } } : proposal
          return verifyGroundedPresentationPlan(references ? { ...source, mode: 'image-guided' } : source, proposed, {
            designQuality: options.enforceDesignQuality === true,
            nativeVisualReview: options.enforceNativeVisualReview ??
              (options.requireCreationReview === true && mediaAnalysisAvailable(settings(options.userData))),
          })
        } catch (error) {
          const attempt = planValidationAttempts.get(`${context.runId}:${context.operationKey}`)
          if (
            error instanceof RuntimeError &&
            (error.code === 'SOURCE_UNVERIFIED' || error.code === 'DATA_INVALID') &&
            attempt?.before.state === 'absent' &&
            samePlanContext(attempt.context, context)
          ) {
            const evidence = runtime.lifecycle.readOperationEvidence(context, 'ppt_register_plan', {
              proposalResourceId: attempt.proposalResourceId,
            })
            if (
              evidence.state === 'pending' &&
              evidence.operationId === attempt.before.operationId &&
              evidence.digest === attempt.before.digest
            )
              appendPlanReceipt('plan-validation-rejections', {
                ...planReceiptBase(attempt, evidence),
                phase: 'plan-grounding',
                effect: 'none',
                code: error.code,
              })
          }
          throw error
        }
      },
      resolveTarget(context, workspaceId) {
        return targetFor(context.runId, workspaceId).session
      },
      async createTarget(context, draftId) {
        const source = sourceFor(context.runId),
          plans = store
            .list<RegisteredPresentationPlan>('plans')
            .filter((p) => p.rootTaskId === context.runId)
        const title = String(object(plans.at(-1)?.plan ?? {}).title ?? 'Presentation')
        const preview = store.get<ImagePreviewRecord>('image-previews', context.runId)
        if (preview?.state === 'approved') {
          const target = targetFor(context.runId, preview.workspaceId)
          if (!preview.approvedRevision || slidesAuthorityRevision(target.session) !== preview.approvedRevision)
            fail('REVISION_CONFLICT', 'The accepted preview changed before editable draft creation')
          return target
        }
        const sample = store.get<NativeSampleRecord>('native-samples', context.runId)
        if (sample?.state === 'approved') {
          const target = targetFor(context.runId, sample.workspaceId)
          if (!sample.approvedRevision || slidesAuthorityRevision(target.session) !== sample.approvedRevision)
            fail('REVISION_CONFLICT', 'The accepted sample changed before editable draft creation')
          return target
        }
        const target = await options.createTarget({
          sourceScope: source.scope,
          runId: context.runId,
          draftId,
          title,
        })
        active(context.runId)
        const targets = targetByRun.get(context.runId) ?? new Map<string, PresentationTarget>()
        targets.set(target.workspaceId, target)
        targetByRun.set(context.runId, targets)
        return target
      },
      resolveDestination(context, resourceId) {
        const source = sourceFor(context.runId)
        if (resourceId !== source.destinationResourceId)
          fail('CAPABILITY_DENIED', 'Destination resource is not authorized')
        if (!locks.has(resourceId)) {
          prepareDestinationDirectory(source)
          const path = `${source.destinationPath}.neuprose.lock`,
            fd = openSync(path, 'wx', 0o600)
          try {
            writeFileSync(fd, source.lockToken)
          } catch (error) {
            closeSync(fd)
            unlinkSync(path)
            throw error
          }
          locks.set(resourceId, fd)
          lockPaths.set(resourceId, path)
        }
        const previous = store
          .list<PresentationSaveReceipt>('save-receipts')
          .filter(
            (receipt) =>
              receipt.destinationResourceId === resourceId &&
              store.get<PresentationDraft>('drafts', receipt.draftId)?.rootTaskId === context.runId,
          )
          .sort((a, b) => b.savedAt.localeCompare(a.savedAt))[0]
        return {
          path: source.destinationPath,
          expectedHash: previous?.fileHash ?? null,
          assertExclusive() {
            active(context.runId)
            if (source.scope.projectWorkspaceId) prepareDestinationDirectory(source)
            if (
              !locks.has(resourceId) ||
              !existsSync(`${source.destinationPath}.neuprose.lock`) ||
              readFileSync(`${source.destinationPath}.neuprose.lock`, 'utf8') !==
                source.lockToken
            )
              fail('SAVE_CONFLICT', 'Destination lock is unavailable')
          },
        }
      },
      onCompiledNative(event) {
        if (stopped.has(event.rootTaskId) || settled.has(event.rootTaskId)) return
        const run = compiledPreviews.get(event.rootTaskId) ?? new Map()
        run.set(event.draftId, { nativeRef: event.nativeRef, result: event.result })
        compiledPreviews.set(event.rootTaskId, run)
      },
      currentFontManifestHash(nativeRef) {
        const native = store.get<NativeRecord>('native-artifacts', nativeRef)
        if (!native) fail('UNKNOWN_RESOURCE', 'Font dependencies have no native artifact')
        return native.scene
          ? glyphCoverage(native.scene).fontManifestHash
          : (native.fingerprint?.fontManifestHash ?? sha('empty-native-fonts'))
      },
      currentAssetDependencyHash: referenceManifestHash,
      pageDependencyHash(context, scene, slideId) {
        const page = scene.slides.find((page) => page.id === slideId)!
        const glyphs = glyphCoverage({ ...scene, slides: [page] })
        const reference = activeReference(context.runId, slideId)
        const sample = approvedSampleReference(context.runId)
        return sha(
          JSON.stringify({
            fontManifestHash: glyphs.fontManifestHash,
            referenceHash: reference?.asset.sha256 ?? null,
            ...(sample ? { sampleReferenceHash: sample.identityHash } : {}),
          }),
        )
      },
      compilerDeps(context, sceneValue) {
        resetFontMetrics()
        const scene = sceneValue as Scene | undefined
        const actualFontHash = scene
          ? glyphCoverage(scene).fontManifestHash
          : fontManifestByRun.get(context.runId)
        const overridden = options.compilerDeps?.(context) ?? {}
        return {
          metrics: getFontMetrics(),
          ...(!overridden.metrics ? { renderMetricsCacheKey: 'system-font-metrics/v1' } : {}),
          signal: signalFor(
            context.runId,
            toolSignals.get(`${context.runId}:${context.operationKey}`),
          ),
          ...(actualFontHash ? { fontManifestHash: actualFontHash } : {}),
          resolveAsset: async (resourceId) => {
            const asset = store.get<AssetRecord>('assets', resourceId)
            if (!asset || asset.runId !== context.runId)
              fail('UNKNOWN_RESOURCE', 'Asset is not authorized')
            const bytes = await readCompileAsset(asset)
            return {
              bytes,
              mime: asset.mime as any,
                ...(asset.research ? { research: asset.research } : {}),
              ...(asset.cropSource ? { cropSource: asset.cropSource } : {}),
            }
          },
          ...overridden,
          ...templateDeps(context.runId),
        }
      },
      renderChecks: renderWithRepairEvidence,
      callbacks: { ...callbacks, ...options.callbacks },
      savePolicy: (context) => savePolicy.read(context).mode,
      saveCurrentNative: options.saveCurrentNative,
      requiresSavedArtifact(runId) {
        return !presentationSaveExcluded(sourceFor(runId).prompt)
      },
    })
    runtime.lifecycle.setDraftTargetResolver((context, input) => {
      if (sourceFor(context.runId).mode !== 'native' || input.mode !== 'new') return undefined

      if (store.get<ImagePreviewRecord>('image-previews', context.runId)?.state === 'approved')
        return undefined
      const sample = store.get<NativeSampleRecord>('native-samples', context.runId)
      if (!sample || sample.runId !== context.runId || sample.state !== 'approved' || !sample.approvedRevision)
        return undefined
      targetFor(context.runId, sample.workspaceId)
      return {
        workspaceId: sample.workspaceId,
        authorityId: sha(JSON.stringify([sample.sampleId, sample.approvedRevision])),
        assertReusable(draft) {
          const progress = sampleDraftProgress(context.runId, sample, draft.planId)
          if (progress.state === 'conflict') fail(progress.code, progress.detail)
          if (progress.state !== 'current' || progress.draft.draftId !== draft.draftId)
            fail('RECONCILIATION_REQUIRED', 'The retained draft no longer matches the approved target')
        },
      }
    })
    return runtime
  }
  const image2pptPublisher = createImage2PptPublisher()

  const needsNativeScene = (plan: RegisteredPresentationPlan) =>
    (plan.ledger as unknown as TrustedLedger).requirements.some((requirement) =>
      requirement.kind === 'table-row' || requirement.kind === 'chart-data' || requirement.kind === 'flow-edge')
  const image2pptPlan = (context: RuntimeToolContext, planId: string) => {
    const source = sourceFor(context.runId)
    if (!samePresentationScope(source.scope, context.scope))
      fail('CAPABILITY_DENIED', 'The presentation plan belongs to another task scope')
    const runtime = factory.get(JSON.stringify([
      context.scope.accountScope, context.scope.documentId, context.scope.conversationId,
    ]))
    if (!runtime) fail('UNKNOWN_RESOURCE', 'The presentation runtime is unavailable')
    const binding = source.source.targetBinding ?? source.source.binding
    return runtime.lifecycle.getPlan({
      taskId: context.actor === 'root-coordinator' ? context.runId : context.sessionId,
      rootTaskId: context.runId,
      runId: context.runId,
      actor: context.actor,
      authorizationBindingId: `${binding.workspaceId}:${binding.hostEpoch}`,
      operationKey: presentationOperationKey(context),
    }, planId)
  }
  const image2pptPageContent = (
    plan: RegisteredPresentationPlan,
    slideId: string,
  ): Image2PptPageTrustedContent => {
    const ledger = plan.ledger as unknown as TrustedLedger
    const requirements = ledger.requirements.filter((requirement) => requirement.slideId === slideId)
    const datasetRefs = new Set(requirements.flatMap((requirement) =>
      requirement.kind === 'chart-data' ? [requirement.dataRef] : []))
    const assetRefs = new Set(requirements.flatMap((requirement) =>
      requirement.kind === 'source-image' ? [requirement.assetRef] : []))
    const assets = object(plan.plan).assets as SceneAsset[]
    return {
      requirements,
      datasets: ledger.datasets.filter((dataset) => datasetRefs.has(dataset.id)),
      assets: assets.filter((asset) => assetRefs.has(asset.id)).map(({ id, resourceId, kind, sha256 }) =>
        ({ id, resourceId, kind, sha256 })),
    }
  }
  const image2pptWorkflow =
    options.requireCreationReview && options.image2pptRuntimeModulePath &&
    existsSync(options.image2pptRuntimeModulePath)
      ? createImage2PptWorkflow({
          runtimeModulePath: options.image2pptRuntimeModulePath,
          renderPptxToPngs: options.renderPptxToPngs ?? (process.versions.electron ? renderPptxToPngs : undefined),
          privateDataDirectory: options.userData,

          environment: () => {
            const configured = settings(options.userData).media?.paddleOcrToken?.trim()
            const token = configured || process.env.PADDLE_OCR_TOKEN?.trim()
            return token ? { PADDLE_OCR_TOKEN: token } : {}
          },
          imageBackend: 'neuprose-image',
          async getApprovedPreview(context, planId) {
            active(context.runId)
            const source = await sourceRecord(context)
            const plan = image2pptPlan(context, planId)
            if (needsNativeScene(plan))
              fail('CAPABILITY_UNSUPPORTED', 'This plan requires native table, chart or connector objects. Describe each approved page, then reconstruct the plan with page teammates and the native Scene pipeline.')
            const preview = store.get<ImagePreviewRecord>('image-previews', context.runId)
            if (
              source.mode !== 'image-guided' ||
              !preview || preview.runId !== context.runId || preview.planId !== planId ||
              preview.state !== 'approved' || !preview.approvedRevision ||
              !preview.approvedPages || preview.approvedPages.length !== plan.orderedSlideIds.length ||
              slidesAuthorityRevision(targetFor(context.runId, preview.workspaceId).session) !== preview.approvedRevision
            ) fail('USER_REVIEW_REQUIRED', 'The current complete image preview must be approved')
            mkdirSync(artifacts, { recursive: true })
            const pages = preview.approvedPages.map((page, index) => {
              const asset = store.get<AssetRecord>('assets', page.resourceId)
              if (
                page.slideId !== plan.orderedSlideIds[index] || !asset ||
                asset.runId !== context.runId || asset.planId !== planId ||
                asset.slideId !== page.slideId || asset.purpose !== 'mockup' ||
                asset.mime !== 'image/png' || asset.sha256 !== page.imageSha256
              ) fail('UNKNOWN_RESOURCE', 'The approved page does not match its registered plan')
              const bytes = new Uint8Array(readFileSync(asset.path))
              if (sha(bytes) !== page.imageSha256 || sniffImageMime(bytes, 'unknown') !== 'image/png')
                fail('QA_STALE', 'The approved page image changed')

              const imagePath = join(artifacts, `${randomUUID()}.approved.png`)
              writeFileSync(imagePath, bytes, { flag: 'wx', mode: 0o600 })
              return { slideId: page.slideId, imagePath, imageSha256: page.imageSha256, notes: page.notes,
                ...image2pptPageContent(plan, page.slideId) }
            })
            return { planId, revision: preview.approvedRevision, pages }
          },
          async isCurrent(context, approved) {
            try {
              active(context.runId)
              const source = sourceFor(context.runId)
              const plan = image2pptPlan(context, approved.planId)
              const preview = store.get<ImagePreviewRecord>('image-previews', context.runId)
              return samePresentationScope(source.scope, context.scope) &&
                preview?.state === 'approved' && preview.planId === approved.planId &&
                preview.approvedRevision === approved.revision &&
                preview.approvedPages?.length === approved.pages.length &&
                plan.orderedSlideIds.length === approved.pages.length &&
                preview.approvedPages.every((page, index) =>
                  page.slideId === plan.orderedSlideIds[index] &&
                  page.slideId === approved.pages[index]?.slideId &&
                  page.imageSha256 === approved.pages[index]?.imageSha256 &&
                  page.notes === approved.pages[index]?.notes &&
                  JSON.stringify(image2pptPageContent(plan, page.slideId)) === JSON.stringify({
                    requirements: approved.pages[index].requirements,
                    datasets: approved.pages[index].datasets ?? [],
                    assets: approved.pages[index].assets ?? [],
                  })) &&
                slidesAuthorityRevision(targetFor(context.runId, preview.workspaceId).session) === approved.revision
            } catch { return false }
          },
          async readIndependentAsset(context, input) {
            active(context.runId)
            const source = sourceFor(context.runId)
            const plan = store.get<RegisteredPresentationPlan>('plans', input.planId)
            const asset = store.get<AssetRecord>('assets', input.resourceId)
            if (!samePresentationScope(source.scope, context.scope) || !plan || plan.rootTaskId !== context.runId ||
                !asset || asset.runId !== context.runId)
              fail('UNKNOWN_RESOURCE', 'The independent image is not authorized for this task. stage_image only accepts planned user-source assets or outputs of image_generate(purpose="asset"); use action="edit_image" for backgrounds or icon crops from the current slide.')
            const plannedAssets = object(plan.plan).assets
            const original = asset.purpose === 'original-source' &&
              source.originalAssets.some((item) => item.resourceId === input.resourceId) &&
              Array.isArray(plannedAssets) && plannedAssets.some((item) => object(item).resourceId === input.resourceId)
            const generated = asset.purpose === 'asset' && asset.planId === input.planId && !!asset.producer
            if (!original && !generated)
              fail('CAPABILITY_DENIED', 'Only a planned source image or independently generated asset is permitted')
            const bytes = new Uint8Array(readFileSync(asset.path))
            const mime = sniffImageMime(bytes, 'unknown')
            if (sha(bytes) !== asset.sha256 || mime !== asset.mime ||
                !['image/png', 'image/jpeg', 'image/webp', 'image/gif'].includes(mime))
              fail('QA_STALE', 'The independent image bytes changed or are unsupported')
            return {
              resourceId: asset.resourceId, runId: context.runId, planId: input.planId,
              kind: 'independent' as const, sourceType: generated ? 'imagegen' as const : 'user-provided' as const,
              ...(generated ? { producer: asset.producer } : {}), bytes, sha256: asset.sha256,
              mime: mime as 'image/png' | 'image/jpeg' | 'image/webp' | 'image/gif',
            }
          },
          async editPageImage(context, input) {
            active(context.runId)
            const source = sourceFor(context.runId)
            const preview = store.get<ImagePreviewRecord>('image-previews', context.runId)
            if (
              !samePresentationScope(source.scope, context.scope) ||
              source.mode !== 'image-guided' ||
              !preview ||
              preview.state !== 'approved' ||
              preview.planId !== input.planId ||
              !preview.approvedRevision
            )
              fail('CAPABILITY_DENIED', 'Approved preview context is required for page image editing')
            image2pptPlan(context, input.planId)
            const approvedPage = preview.approvedPages?.find((p) => p.slideId === input.slideId)

            if (
              !approvedPage ||
              approvedPage.imageSha256 !== input.approvedSourceSha256 ||
              sha(input.sourceImageBytes) !== input.sourceImageSha256 ||
              slidesAuthorityRevision(targetFor(context.runId, preview.workspaceId).session) !==
                preview.approvedRevision
            )
              fail('REVISION_CONFLICT', 'Page source image no longer matches the approved preview')
            const aspectRatio = input.aspectRatio ?? (input.role === 'asset_sheet' ? '1:1' : '16:9')
            const specificationHash = sha(
              JSON.stringify({
                kind: 'image2ppt-edit-page-image',
                planId: input.planId,
                slideId: input.slideId,
                role: input.role,
                sourceSha: input.sourceImageSha256,
                prompt: input.prompt,
                transparent: input.transparent ?? false,
                aspectRatio,
              }),
            )
            const { asset, bytes } = await invokeConfiguredImageGeneration({
              runId: context.runId,
              signal: context.signal,
              record: source,
              planId: input.planId,
              slideId: input.slideId,
              purpose: 'asset',
              prompt: input.prompt,
              aspectRatio,
              ...(input.transparent !== undefined ? { transparent: input.transparent } : {}),
              references: [{ bytes: input.sourceImageBytes, mime: 'image/png' }],
              specificationHash,
              pageUsageKey: `${context.runId}:image2ppt-edit:${input.slideId}`,
              pageUsageLimit: 6,

              attemptTimeoutMs: options.image2pptEditAttemptTimeoutMs ?? 180_000,
              providerRetries: 1,
              failureHint:
                'Do not retry edit_image for this page more than once. Continue reconstruction without the edited image: sample the background #RRGGBB from view=source, rebuild graphics with native shapes/text_boxes, then build and review.',
            })
            return {
              resourceId: asset.resourceId,
              bytes,
              sha256: asset.sha256,
              mime: asset.mime as 'image/png' | 'image/jpeg' | 'image/webp' | 'image/gif',
              producer: asset.producer!,
            }
          },
          async publish(context, input) {
            active(context.runId)
            const source = sourceFor(context.runId)
            const preview = store.get<ImagePreviewRecord>('image-previews', context.runId)
            const plan = image2pptPlan(context, input.planId)
            if (!samePresentationScope(source.scope, context.scope) || !preview ||
                preview.state !== 'approved' || preview.planId !== input.planId ||
                preview.approvedRevision !== input.expectedRevision || !preview.approvedPages ||
                ledgerHash(plan.ledger as unknown as TrustedLedger) !== plan.ledgerHash)
              fail('REVISION_CONFLICT', 'The approved preview is no longer current')
            const target = targetFor(context.runId, preview.workspaceId)
            const bytes = new Uint8Array(readFileSync(input.artifactPath))
            if (!bytes.length || bytes.length > 512 * 1024 * 1024 || sha(bytes) !== input.artifactSha256)
              fail('QA_STALE', 'The final checked presentation changed before publication')
            const previousAttempt = store.get<Image2PptPublicationAttempt>('image2ppt-publication-attempts', context.runId)
            if (previousAttempt && (!samePresentationScope(previousAttempt.scope, context.scope) ||
                previousAttempt.runId !== context.runId || previousAttempt.state !== 'not_committed'))
              fail('PUBLICATION_UNCERTAIN', 'A previous publication needs host reconciliation before another attempt')
            prepareDestinationDirectory(source)
            const assertCurrent = (stage: string): void => {
              active(context.runId)
              if (context.signal.aborted || targetFor(context.runId, preview.workspaceId).session !== target.session)
                fail('DOCUMENT_CLOSED', 'The approved presentation target is unavailable')
              const current = store.get<ImagePreviewRecord>('image-previews', context.runId)
              const currentPlan = image2pptPlan(context, input.planId)
              if (!current || current.state !== 'approved' || current.planId !== input.planId ||
                  current.approvedRevision !== input.expectedRevision ||
                  JSON.stringify(current.approvedPages) !== JSON.stringify(preview.approvedPages) ||
                  currentPlan.planHash !== plan.planHash || currentPlan.ledgerHash !== plan.ledgerHash ||
                  ledgerHash(currentPlan.ledger as unknown as TrustedLedger) !== plan.ledgerHash ||
                  sha(readFileSync(input.artifactPath)) !== input.artifactSha256)
                fail('QA_STALE', 'The approved pages or final artifact changed during publication')
              if (stage !== 'after-session-commit' && slidesAuthorityRevision(target.session) !== input.expectedRevision)
                fail('REVISION_CONFLICT', 'The preview changed during publication')
            }
            const attempt: Image2PptPublicationAttempt = {
              runId: context.runId, scope: structuredClone(context.scope), image2pptRunId: input.runId,
              planId: input.planId, approvedRevision: input.expectedRevision,
              artifactSha256: input.artifactSha256, state: 'in_flight',
            }
            store.put('image2ppt-publication-attempts', context.runId, attempt)
            let receipt: Image2PptPublishReceipt
            try {
              receipt = await image2pptPublisher({
                bytes, sha256: input.artifactSha256, expectedRevision: input.expectedRevision,
                target: target.session,
                destination: { defaultDirectory: dirname(source.destinationPath), newPath: source.destinationPath },
                expectedPageCount: preview.approvedPages.length,
                expectedNotes: preview.approvedPages.map((page) => page.notes),
                sourceImageSha256s: [...input.sourceImageSha256s.approved, ...input.sourceImageSha256s.prepared],
                plan: { orderedSlideIds: plan.orderedSlideIds, ledger: plan.ledger as unknown as TrustedLedger,
                  ledgerSha256: plan.ledgerHash,
                  assets: (object(plan.plan).assets as SceneAsset[]).map(({ id, sha256, preserveOriginal }) =>
                    ({ id, sha256, preserveOriginal })) },
                signal: signalFor(context.runId, context.signal), assertCurrent,
              })
            } catch (error) {
              if (error instanceof Image2PptPublishError && error.evidence.state === 'not_committed' &&
                  error.evidence.expectedSha256 === input.artifactSha256 &&
                  error.evidence.reviewedRevision === input.expectedRevision &&
                  error.evidence.filePath === source.destinationPath) {
                try { store.put('image2ppt-publication-attempts', context.runId, { ...attempt, state: 'not_committed' }) }
                catch {   }
              }
              throw error
            }
            const record: Image2PptPublicationRecord = {
              runId: context.runId, scope: structuredClone(context.scope), image2pptRunId: input.runId,
              planId: input.planId, workspaceId: preview.workspaceId,
              approvedRevision: input.expectedRevision, publishToolCallId: context.toolCallId, receipt,
            }
            store.transaction(() => {
              store.put('image2ppt-publications', context.runId, record)
              store.put('image2ppt-publication-attempts', context.runId, { ...attempt, state: 'completed' })
            })
            clearProgressiveDeck(context.runId)
            return { status: 'published' as const, receipt }
          },
          async onStagePart(context, partInput) {
            const preview = store.get<ImagePreviewRecord>('image-previews', context.runId)
            if (!preview?.workspaceId) return
            const target = targetFor(context.runId, preview.workspaceId)
            await projectImage2PptStagedParts({
              runId: context.runId,
              ...partInput,
              session: target.session,
            })
          },
          async onPageBuilt(context, builtInput) {
            const preview = store.get<ImagePreviewRecord>('image-previews', context.runId)
            if (!preview?.workspaceId) return
            const target = targetFor(context.runId, preview.workspaceId)
            await projectImage2PptBuiltPage({
              runId: context.runId,
              ...builtInput,
              session: target.session,
            })
          },
          classifyPublishFailure(error, input) {
            if (!(error instanceof Image2PptPublishError) ||
                error.evidence.expectedSha256 !== input.artifactSha256 ||
                error.evidence.reviewedRevision !== input.approvedRevision)
              return undefined
            try {
              const source = sourceFor(input.runtimeRunId)
              if (!samePresentationScope(source.scope, input.scope) ||
                  error.evidence.filePath !== source.destinationPath)
                return undefined
              if (error.evidence.state === 'not_committed') {
                const attempt = store.get<Image2PptPublicationAttempt>('image2ppt-publication-attempts', input.runtimeRunId)
                if (!attempt || attempt.state !== 'not_committed' || attempt.runId !== input.runtimeRunId ||
                    attempt.image2pptRunId !== input.image2pptRunId || attempt.planId !== input.planId ||
                    attempt.approvedRevision !== input.approvedRevision || attempt.artifactSha256 !== input.artifactSha256 ||
                    !samePresentationScope(attempt.scope, input.scope)) return undefined
              }
              return error.evidence.state
            } catch { return undefined }
          },
          async readPublication(input) {
            const record = store.get<Image2PptPublicationRecord>('image2ppt-publications', input.runtimeRunId)
            if (!record) return undefined
            if (record.runId !== input.runtimeRunId || !samePresentationScope(record.scope, input.scope))
              fail('CAPABILITY_DENIED', 'The publication receipt belongs to another task scope')
            return { runtimeRunId: record.runId, image2pptRunId: record.image2pptRunId,
              planId: record.planId, approvedRevision: record.approvedRevision,
              scope: structuredClone(record.scope), receipt: structuredClone(record.receipt) }
          },
          async readPublicationState(input) {
            const attempt = store.get<Image2PptPublicationAttempt>('image2ppt-publication-attempts', input.runtimeRunId)
            if (!attempt) return undefined
            if (attempt.runId !== input.runtimeRunId || !samePresentationScope(attempt.scope, input.scope))
              fail('CAPABILITY_DENIED', 'The publication attempt belongs to another task scope')
            return { runtimeRunId: attempt.runId, image2pptRunId: attempt.image2pptRunId,
              planId: attempt.planId, approvedRevision: attempt.approvedRevision,
              artifactSha256: attempt.artifactSha256, scope: structuredClone(attempt.scope),
              state: attempt.state === 'in_flight' ? 'pending' as const : attempt.state }
          },
          async verifyPublication(input) {
            try {
              const record = store.get<Image2PptPublicationRecord>('image2ppt-publications', input.runtimeRunId)
              const source = sourceFor(input.runtimeRunId)
              if (!record || record.runId !== input.runtimeRunId || record.image2pptRunId !== input.image2pptRunId ||
                  record.planId !== input.planId || record.approvedRevision !== input.approvedRevision ||
                  !samePresentationScope(record.scope, input.scope) || !samePresentationScope(source.scope, input.scope) ||
                  JSON.stringify(record.receipt) !== JSON.stringify(input.receipt) ||
                  record.receipt.state !== 'saved' || record.receipt.filePath !== source.destinationPath ||
                  (!options.authorizeRun(input.runtimeRunId) && options.authorizeVerification?.(input.runtimeRunId) !== true))
                return false
              const target = targetFor(input.runtimeRunId, record.workspaceId)
              return target.session.path === record.receipt.filePath &&
                slidesAuthorityRevision(target.session) === record.receipt.targetRevision &&
                existsSync(record.receipt.filePath) && sha(readFileSync(record.receipt.filePath)) === record.receipt.fileSha256
            } catch { return false }
          },
        })
      : undefined
  return {
    async tools(target: ResolvedScope, run?: RuntimeRun): Promise<RuntimeToolDefinition[]> {
      if (
        run &&
        (['accountScope', 'documentId', 'workspaceId', 'conversationId'] as const).some(
          (key) => run.scope?.[key] !== target[key],
        )
      )
        throw new RuntimeError(
          'INVALID_ARGUMENT',
          'Presentation tool catalog task scope does not match the bound target',
        )
      const currentNative =
        run !== undefined &&
        savePolicy.read({ scope: run.scope, runId: run.runId }).mode === 'current-native'
      const key = JSON.stringify([target.accountScope, target.documentId, target.conversationId])
      let runtime = factory.get(key)
      if (!runtime) {
        runtime = await createRuntime(target)
        factory.set(key, runtime)
      }
      const registerResearchPicture = (context: RuntimeToolContext, pinned: SourceRecord, asset: Readonly<SourceAssetSnapshot>, data: Uint8Array,
        research: import('@neuprose/pipelines/slides').ResearchLocation) => {
          const current = sourceFor(context.runId)
          let original = current.originalAssets.find(item => item.sourceResourceId === asset.resourceId &&
            item.research?.sourcePath === research.sourcePath && item.research.anchor === research.anchor && item.research.label === research.label)
          if (!original) {
            if (current.originalAssets.length >= 1000 || current.originalAssets.reduce((n, a) => n + a.byteLength, asset.byteLength) > 128 * 1024 * 1024)
              fail('PAYLOAD_LIMIT', 'Original source image budget exceeded')
            const resourceId = randomUUID(), path = join(artifacts, resourceId + '.source-image')
            const { bytesBase64: _base64, resourceId: sourceResourceId, ...metadata } = asset
            original = { ...metadata, resourceId, sourceResourceId, research }
            writeFileSync(path, data, { flag: 'wx', mode: 0o600 })
            store.put<AssetRecord>('assets', resourceId, { resourceId, runId: context.runId, path, sha256: asset.sha256,
              mime: asset.mime, width: asset.width, height: asset.height, purpose: 'original-source',
              research,
              semanticSource: asset.semanticSource, cropSource: asset.cropSource, preserveOriginal: true })
            current.originalAssets.push(original)
            options.ledger.putControl('presentation-sources', context.runId, current)
            pinned.originalAssets = current.originalAssets
          }
        return original.resourceId
      }
      const selectedResearchPath = (context: RuntimeToolContext, path: unknown) => {
        const basket = context.options?.researchPresentation
        if (basket) {
          if (typeof path !== 'string' || path.includes('\\') || path.includes(':') ||
              path.split('/').some(part => !part || part === '.' || part === '..'))
            fail('CAPABILITY_DENIED', 'Use a project-relative path from the research basket')
          const inFolder = basket.sourceDirectories?.some(dir => dir === '.' || path.startsWith(dir + '/'))
          if (!inFolder && !basket.sourcePaths.includes(path))
            fail('CAPABILITY_DENIED', 'Use a source from the selected research basket')
        }
        return path
      }
      const imageFileTool: RuntimeToolDefinition = {
        name: 'ppt_import_research_image', effect: 'read',
        description: 'Register an original PNG, JPEG, BMP, WebP or GIF from the selected research folder. Returns exact byte hash and assetId; never recompress or redraw the image.',
        inputSchema: { type: 'object', required: ['path'], additionalProperties: false,
          properties: { path: { type: 'string', maxLength: 512 } } },
        async execute(input, context) {
          if (!samePresentationScope(target, context.scope)) fail('CAPABILITY_DENIED', 'Wrong presentation scope')
          const pinned = await sourceRecord(context)
          if (pinned.mode !== 'native') fail('CAPABILITY_DENIED', 'Research images require the native route')
          const ext = typeof input.path === 'string' && /\.(jpe?g|png|gif|bmp|webp)$/i.exec(input.path)?.[1]?.toLowerCase()
          if (ext !== 'jpg' && ext !== 'jpeg' && ext !== 'webp' && ext !== 'bmp' && ext !== 'gif' && ext !== 'png')
            fail('INVALID_ARGUMENT', 'Unsupported source image format')
          const file = await readResearchFile(() => options.projectDirectory?.(context.scope), selectedResearchPath(context, input.path), `.${ext}`)
          const digest = sha(file.bytes), label = basename(file.sourcePath).slice(0, 128)
          const asset = researchPictureAsset({ data: file.bytes, resourceId: 'source-asset:' + digest.slice(0, 48),
            documentKind: 'image', documentId: file.sourcePath, revision: digest, label })
          file.verify()
          active(context.runId)
          if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'The presentation task was cancelled')
          const evidence = { sourcePath: file.sourcePath, sha256: digest, anchor: 'image', label }
          return { assetId: registerResearchPicture(context, pinned, asset, file.bytes, evidence), evidence, width: asset.width, height: asset.height }
        },
      }
      const wordFigureTool: RuntimeToolDefinition = {
        name: 'ppt_import_word_figure', effect: 'read',
        description: 'Register original Word picture bytes by path, zero-based paragraph and picture SHA-256 from folder_inspect_word_sources. Returns the image assetId for the native plan; no re-encoding.',
        inputSchema: { type: 'object', required: ['path', 'paragraph', 'figureSha256', 'sourceSha256'], additionalProperties: false,
          properties: { path: { type: 'string', maxLength: 512 }, paragraph: { type: 'integer', minimum: 0 },
            figureIndex: { type: 'integer', minimum: 0 }, sourceSha256: { type: 'string', pattern: '^[0-9a-f]{64}$' }, figureSha256: { type: 'string', pattern: '^[0-9a-f]{64}$' } } },
        async execute(input, context) {
          if (!samePresentationScope(target, context.scope)) fail('CAPABILITY_DENIED', 'Wrong presentation scope')
          const pinned = await sourceRecord(context)
          if (pinned.mode !== 'native') fail('CAPABILITY_DENIED', 'Word source images require the native route')
          const file = await readResearchFile(() => options.projectDirectory?.(context.scope), selectedResearchPath(context, input.path),
            typeof input.path === 'string' && /\.doc$/i.test(input.path) ? '.doc' : '.docx')
          if (sha(file.bytes) !== input.sourceSha256) fail('REVISION_CONFLICT', 'Word source changed since indexing')
          const word = await (await import('./research-word-source')).inspectResearchWord(file.sourcePath, file.bytes)
          file.verify()
          active(context.runId)
          if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'The presentation task was cancelled')
          const matches = word.figures.filter(f => f.paragraph === input.paragraph && f.sha256 === input.figureSha256 &&
            (input.figureIndex === undefined || input.figureIndex === f.figureIndex))
          if (matches.length !== 1) fail('SOURCE_UNVERIFIED', 'Select a unique Word picture by paragraph, figureIndex and hash')
          const figure = matches[0]!
          const label = (figure.caption || figure.section || figure.part).slice(0, 128)
          const asset = researchPictureAsset({ data: figure.data, resourceId: 'source-asset:' + sha(JSON.stringify([word.sha256, figure.paragraph, figure.part])).slice(0, 48),
            documentKind: 'docs', documentId: file.sourcePath, revision: word.sha256, label })
          const evidence = { sourcePath: file.sourcePath, sha256: word.sha256, anchor: 'block: ' + figure.paragraph, label }
          return { assetId: registerResearchPicture(context, pinned, asset, figure.data, evidence), evidence, width: asset.width, height: asset.height }
        },
      }
      const wordTableTool: RuntimeToolDefinition = {
        name: 'ppt_import_word_table', effect: 'read',
        description: 'Bind original Word table cells by inspected paragraph and tableIndex. Use the returned exact rawRows, tableId and sourceId for native table row claims.',
        inputSchema: { type: 'object', additionalProperties: false, required: ['path', 'paragraph', 'tableIndex', 'sourceSha256'],
          properties: { path: { type: 'string', maxLength: 512 }, paragraph: { type: 'integer', minimum: 0 },
            tableIndex: { type: 'integer', minimum: 0 }, sourceSha256: { type: 'string', pattern: '^[0-9a-f]{64}$' } } },
        async execute(input, context) {
          if (!samePresentationScope(target, context.scope)) fail('CAPABILITY_DENIED', 'Wrong presentation scope')
          const pinned = await sourceRecord(context)
          if (pinned.mode !== 'native') fail('CAPABILITY_DENIED', 'Word tables require the native route')
          const file = await readResearchFile(() => options.projectDirectory?.(context.scope), selectedResearchPath(context, input.path),
            typeof input.path === 'string' && /\.doc$/i.test(input.path) ? '.doc' : '.docx')
          if (sha(file.bytes) !== input.sourceSha256) fail('SOURCE_UNVERIFIED', 'Inspect the current Word source')
          const word = await (await import('./research-word-source')).inspectResearchWord(file.sourcePath, file.bytes)
          const sourceId = 'research:' + sha(JSON.stringify([file.sourcePath, word.sha256, input.paragraph, input.tableIndex])).slice(0, 40)
          const { prepareResearchWordTable } = await import('./research-word-table')
          let prepared: ReturnType<typeof prepareResearchWordTable>
          try { prepared = prepareResearchWordTable(word, Number(input.paragraph), Number(input.tableIndex), sourceId) }
          catch (error) { fail('SOURCE_UNVERIFIED', error instanceof Error ? error.message : 'Word table could not be read') }
          const { parsed, research } = prepared
          file.verify()
          active(context.runId)
          if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'The presentation task was cancelled')
          const current = sourceFor(context.runId), tables = current.researchTables ?? [], passages = current.researchPassages ?? []
          if (!tables.some(t => t.table.id === parsed.table.id)) {
            const text = parsed.rawRows.join('\n')
            if (tables.length >= 32 || passages.length >= 512 || text.length > 200000) fail('PAYLOAD_LIMIT', 'Word table budget exceeded')
            current.researchTables = [...tables, parsed]
            current.researchPassages = [...passages, { id: sourceId, text, research }]
            options.ledger.putControl('presentation-sources', context.runId, current)
            pinned.researchTables = current.researchTables
            pinned.researchPassages = current.researchPassages
          }
          return { sourceId, tableId: parsed.table.id, rawRows: parsed.rawRows, evidence: research }
        },
      }
      const datasetTool: RuntimeToolDefinition = {
        name: 'ppt_import_research_table', effect: 'read', description: 'Bind an exact XLSX or CSV range to an editable native chart before registering the plan. For a Word embedded chart provide the manuscript path, its sourceSha256, chart paragraph, worksheet and range from folder_inspect_word_sources. Never substitute chart display caches for the backing workbook.',
        inputSchema: { type: 'object', additionalProperties: false, required: ['path', 'range'],
          properties: { path: { type: 'string', maxLength: 512 }, sheet: { type: 'string', maxLength: 31 }, range: { type: 'string', maxLength: 24 },
            paragraph: { type: 'integer', minimum: 0 }, chartIndex: { type: 'integer', minimum: 0 }, sourceSha256: { type: 'string', pattern: '^[0-9a-f]{64}$' } } },
        async execute(input, context) {
          if (!samePresentationScope(target, context.scope)) fail('CAPABILITY_DENIED', 'Wrong presentation scope')
          const pinned = await sourceRecord(context)
          if (pinned.mode !== 'native') fail('CAPABILITY_DENIED', 'Experiment charts require the native route')
          const ext = typeof input.path === 'string' && /\.(xlsx|csv|docx?)$/i.exec(input.path)?.[1]?.toLowerCase()
          if (ext !== 'doc' && ext !== 'docx' && ext !== 'xlsx' && ext !== 'csv') fail('INVALID_ARGUMENT', 'Expected Word, XLSX or CSV data')
          const file = await readResearchFile(() => options.projectDirectory?.(context.scope), selectedResearchPath(context, input.path), `.${ext}`)
          const { readResearchDataset } = await import('./research-table')
          let imported: Awaited<ReturnType<typeof readResearchDataset>>
          if (ext === 'doc' || ext === 'docx') {
            if (sha(file.bytes) !== input.sourceSha256 || !Number.isSafeInteger(input.paragraph))
              fail('SOURCE_UNVERIFIED', 'Inspect the current Word chart paragraph before importing its data')
            const books: Buffer[] = []
            const { inspectResearchWord } = await import('./research-word-source')
            const word = await inspectResearchWord(file.sourcePath, file.bytes, { paragraph: Number(input.paragraph),
              chartIndex: input.chartIndex === undefined ? undefined : Number(input.chartIndex), accept: b => books.push(b) })
            if (books.length !== 1) fail('SOURCE_UNVERIFIED', 'No unambiguous embedded workbook at this paragraph')
            imported = await readResearchDataset(books[0]!, file.sourcePath + '.xlsx', String(input.range), input.sheet as string | undefined)
            imported.data.id = 'dataset:' + sha(JSON.stringify([word.sha256, input.paragraph, imported.data.id])).slice(0, 40)
            imported.research = { sourcePath: file.sourcePath, sha256: word.sha256, anchor: 'block: ' + input.paragraph, label: imported.research.anchor }
          } else imported = await readResearchDataset(file.bytes, file.sourcePath, String(input.range), input.sheet as string | undefined)
          const { data, research } = imported
          file.verify()
          active(context.runId)
          if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'The presentation task was cancelled')
          const current = sourceFor(context.runId)
          data.sourceIds = [current.sourceResourceId]
          const datasets = current.source.datasets ?? []
          if (!datasets.some(item => item.id === data.id)) {
            if (datasets.length >= 64) fail('PAYLOAD_LIMIT', 'Dataset limit exceeded')
            current.source.datasets = [...datasets, data]
            options.ledger.putControl('presentation-sources', context.runId, current)
            pinned.source.datasets = current.source.datasets
          }
          store.put('dataset-evidence', context.runId + ':' + data.id, research)
          return { datasetId: data.id, categories: data.categories, series: data.series, evidence: research }
        },
      }
      const bindResearch: RuntimeToolDefinition = {
        name: 'ppt_bind_research_excerpt', effect: 'read', description: 'Bind an exact source passage to a scene slide before compilation. Use block: N (zero-based Word body), p. N (one-based PDF) or line: N (TeX/Markdown). To preserve an original Word equation, specify its zero-based index within that block and its intended scene equation elementId.',
        inputSchema: { type: 'object', required: ['slideId', 'path', 'anchor', 'sourceSha256'], additionalProperties: false, properties: {
          slideId: { type: 'string', minLength: 1, maxLength: 128 }, path: { type: 'string', maxLength: 512 },
          anchor: { type: 'string', maxLength: 256 }, sourceSha256: { type: 'string', pattern: '^[0-9a-f]{64}$' },
          excerpt: { type: 'string', minLength: 1, maxLength: 1200 }, equationIndex: { type: 'integer', minimum: 0 },
          elementId: { type: 'string', maxLength: 128 } } },
        async execute(input, context) {
          if (!samePresentationScope(target, context.scope)) fail('CAPABILITY_DENIED', 'Wrong presentation scope')
          const pinned = await sourceRecord(context)
          if (pinned.mode !== 'native') fail('CAPABILITY_DENIED', 'Research excerpts require the native route')
          const ext = typeof input.path === 'string' && /\.(docx|doc|pdf|tex|md)$/i.exec(input.path)?.[1]?.toLowerCase()
          if (!ext) fail('INVALID_ARGUMENT', 'Unsupported passage format')
          const file = await readResearchFile(() => options.projectDirectory?.(context.scope), selectedResearchPath(context, input.path), ('.' + ext) as '.docx' | '.doc' | '.pdf' | '.tex' | '.md')
          const { readResearchLocation } = await import('@neuprose/pipelines/slides')
          const research = readResearchLocation({ sourcePath: file.sourcePath, sha256: sha(file.bytes), anchor: input.anchor })
          if (!research || research.sha256 !== input.sourceSha256) fail('SOURCE_UNVERIFIED', 'Invalid locator or changed source')
          const pageId = identifier(input.slideId), n = Number(research.anchor.split(' ').at(-1))
          let passage: string | undefined, originalEquation: string | undefined
          if (ext === 'docx' || ext === 'doc') {
            const word = await (await import('./research-word-source')).inspectResearchWord(file.sourcePath, file.bytes)
            passage = word.paragraphs.find(p => p.paragraph === n)?.text
            if (input.equationIndex !== undefined) originalEquation = word.equations.filter(e => e.paragraph === n)[Number(input.equationIndex)]?.omml
          } else if (ext === 'pdf') {
            const { pdfToTextPages } = await import('@neuprose/file-parse')
            passage = (await pdfToTextPages(file.bytes, Infinity, n))[0]
          } else passage = new TextDecoder('utf-8', { fatal: true }).decode(file.bytes).split(/\r\n?|\n/)[n - 1]
          const quote = input.excerpt
          if (passage === undefined || (quote !== undefined && (typeof quote !== 'string' || quote.length > 1200 || !containsResearchQuote(passage, quote))) ||
              (input.equationIndex !== undefined && !originalEquation) || (!quote && !originalEquation))
            fail('SOURCE_UNVERIFIED', 'No matching passage or original equation at the given locator')
          file.verify()
          active(context.runId)
          if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'The presentation task was cancelled')
          if (originalEquation) {
            const element = identifier(input.elementId)
            store.put('word-equations', JSON.stringify([context.runId, pageId, element]), { omml: originalEquation, research })
          }
          const pages = store.get<Record<string, import('@neuprose/pipelines/slides').SlideSourceExcerpt[]>>('research-page-sources', context.runId) ?? {}
          const entries = Object.hasOwn(pages, pageId) ? pages[pageId]! : []
          const entry = { document: file.sourcePath.split('/').at(-1)!, excerpt: typeof quote === 'string' ? quote : '', research }
          if (!entries.some(row => isDeepStrictEqual(row, entry))) {
            if (entries.length >= 32 || Object.keys(pages).length >= 200 && !Object.hasOwn(pages, pageId)) fail('PAYLOAD_LIMIT', 'Source binding budget exceeded')
            store.put('research-page-sources', context.runId, { ...pages, [pageId]: [...entries, entry] })
          }
          let sourceId: string | undefined
          if (typeof quote === 'string' && quote.trim()) {
            sourceId = 'research:' + sha(JSON.stringify([research.sourcePath, research.sha256, research.anchor, quote])).slice(0, 40)
            const current = sourceFor(context.runId), passages = current.researchPassages ?? []
            if (!passages.some(p => p.id === sourceId)) {
              if (passages.length >= 512) fail('PAYLOAD_LIMIT', 'Too many admitted research passages')
              current.researchPassages = [...passages, { id: sourceId, text: quote, research }]
              options.ledger.putControl('presentation-sources', context.runId, current)
              pinned.researchPassages = current.researchPassages
            }
          }
          return { slideId: pageId, sourceId, evidence: entry, originalEquation: Boolean(originalEquation) }
        },
      }
      const cropTool: RuntimeToolDefinition = {
        name: 'ppt_crop_pdf_region', effect: 'read',
        description: 'Crop a figure or table from a saved PDF. Use zero-based pageIndex and measured top-left normalizedBBox, or omit normalizedBBox for an exact user-reviewed regionLabel (pageIndex disambiguates repeated labels). Returns PNG assetId, dimensions and page evidence.',
        inputSchema: paperCropSchema,
        async execute(input, context) {
          if (!samePresentationScope(target, context.scope)) fail('CAPABILITY_DENIED', 'Wrong presentation scope')
          const pinned = await sourceRecord(context)
          if (pinned.mode !== 'native') fail('CAPABILITY_DENIED', 'PDF figure crops require the native route')
          selectedResearchPath(context, input.pdfPath)
          const { crop, asset, evidence } = await readPaperCrop(() => options.projectDirectory?.(context.scope), input,
            (path, hash) => readPdfOcrReviews(options.userData, path, hash))
          active(context.runId)
          if (context.signal.aborted) throw new RuntimeError('TASK_STOPPING', 'The presentation task was cancelled')
          const assetId = registerResearchPicture(context, pinned, asset, crop.data, {
            sourcePath: evidence.sourcePath, sha256: evidence.sha256, anchor: 'p. ' + (evidence.pageIndex + 1), label: evidence.regionLabel,
          })
          return { assetId, width: crop.pixelWidth, height: crop.pixelHeight,
            aspectRatio: crop.aspectRatio, dpi: crop.dpi, evidence }
        },
      }
      const contractTool: RuntimeToolDefinition = {
        name: 'ppt_get_contract',
        description:
          'Read the schema for a plan proposal, Scene or Scene patch. A patch contains complete replacement pages matching targetSlideIds. This read grants no write authority.',
        effect: 'read',
        inputSchema: {
          type: 'object',
          properties: { kind: { type: 'string', enum: ['plan-proposal', 'scene', 'scene-patch'] } },
          required: ['kind'],
          additionalProperties: false,
        },
        async execute(input, context) {
          if (context.signal.aborted)
            throw new RuntimeError('TASK_STOPPING', 'The presentation task was cancelled')
          active(context.runId)
          if (
            (['accountScope', 'documentId', 'workspaceId', 'conversationId'] as const).some(
              (field) =>
                context.scope?.[field] !== target[field] || context[field] !== target[field],
            )
          )
            throw new RuntimeError(
              'CAPABILITY_DENIED',
              'The presentation contract scope does not match the bound target',
            )
          options.ledger.getInput(context.scope, context.runId)
          if (
            !input ||
            typeof input !== 'object' ||
            Array.isArray(input) ||
            Object.keys(input).length !== 1 ||
            !Object.hasOwn(input, 'kind') ||
            (input.kind !== 'plan-proposal' &&
              input.kind !== 'scene' &&
              input.kind !== 'scene-patch')
          )
            throw new RuntimeError(
              'INVALID_ARGUMENT',
              'Read one presentation contract using only kind: plan-proposal, scene or scene-patch',
            )
          runIds.add(context.runId)
          return {
            kind: input.kind,
            version: input.kind === 'scene' ? '2.0' : '1.0',
            ...(input.kind === 'plan-proposal' ? {} : {
              authoringRules: [
                'Use the actual canvas bounds, readable contrast and non-overlapping content boxes.',
                'A native table has one cell per column in every row, with columnWidthsPt summing to the box width.',
                'Preserve required element identities, exact text, source bindings and native object types.',
                'A patch targets the current draft revision. Earlier measurements and attestations do not verify a changed revision.',
              ],
            }),
            schema:
              input.kind === 'plan-proposal'
                ? presentationPlanProposalJsonSchema()
                : input.kind === 'scene'
                  ? sceneJsonSchema()
                  : scenePatchJsonSchema(),
          }
        },
      }
      const imagePreviewTool: RuntimeToolDefinition = {
        name: 'ppt_show_image_preview',
        description:
          'Display image mockups for a registered plan in the editor. Page identities and order must match the plan. The preview is not an editable or verified deck.',
        effect: 'write',
        inputSchema: {
          type: 'object',
          properties: {
            planId: { type: 'string', minLength: 1, maxLength: 128 },
            stage: {
              type: 'string',
              enum: ['style-sample', 'full-deck'],
              description:
                'A style sample contains 1–2 planned pages. The default full-deck preview contains all pages.',
            },
            pages: {
              type: 'array', minItems: 1, maxItems: 60,
              items: {
                type: 'object',
                properties: {
                  slideId: { type: 'string', minLength: 1, maxLength: 128 },
                  imageResourceId: { type: 'string', minLength: 1, maxLength: 128 },
                },
                required: ['slideId', 'imageResourceId'], additionalProperties: false,
              },
            },
          },
          required: ['planId', 'pages'], additionalProperties: false,
        },
        async execute(input, call) {
          const source = await sourceRecord(call)
          if (source.mode !== 'image-guided')
            fail('MODEL_CAPABILITY_MISSING', 'This task is not using image-guided generation')
          if (options.readAttention?.(source.scope, call.runId)?.limitToFocus)
            fail('CAPABILITY_DENIED', 'A selection-only task cannot replace the presentation with a preview')
          if (!input || Object.keys(input).some((key) => key !== 'planId' && key !== 'pages' && key !== 'stage') ||
              typeof input.planId !== 'string' || !Array.isArray(input.pages) ||
              (input.stage !== undefined && input.stage !== 'style-sample' && input.stage !== 'full-deck'))
            fail('INVALID_ARGUMENT', 'A plan, optional preview stage, and ordered preview pages are required')
          const stage: 'style-sample' | 'full-deck' =
            input.stage === 'style-sample' ? 'style-sample' : 'full-deck'
          const plan = store.get<RegisteredPresentationPlan>('plans', input.planId)
          if (!plan || plan.rootTaskId !== call.runId)
            fail('UNKNOWN_RESOURCE', 'The plan does not belong to this task')
          if (stage === 'style-sample') {
            const maxSamplePages = Math.min(2, plan.orderedSlideIds.length)
            if (input.pages.length < 1 || input.pages.length > maxSamplePages)
              fail(
                'INVALID_ARGUMENT',
                `A style-sample preview requires 1..${maxSamplePages} representative pages`,
              )
          } else if (input.pages.length !== plan.orderedSlideIds.length || input.pages.length > 60) {
            fail('INVALID_ARGUMENT', 'The preview must cover all planned pages in order, up to 60 pages')
          }
          const pageInputs: { slideId: string; resourceId: string; mime: 'image/png' | 'image/jpeg'; bytes: Uint8Array }[] = []
          const seenSlideIds = new Set<string>()
          let lastOrderIndex = -1
          for (const [index, raw] of input.pages.entries()) {
            if (!raw || typeof raw !== 'object' || Array.isArray(raw))
              fail('INVALID_ARGUMENT', 'Invalid preview page')
            const page = raw as Record<string, unknown>
            if (Object.keys(page).some((key) => key !== 'slideId' && key !== 'imageResourceId') ||
                typeof page.slideId !== 'string' || typeof page.imageResourceId !== 'string')
              fail('INVALID_ARGUMENT', 'Preview page order and identities must match the registered plan')
            if (stage === 'full-deck') {
              if (page.slideId !== plan.orderedSlideIds[index])
                fail('INVALID_ARGUMENT', 'Preview page order and identities must match the registered plan')
            } else {
              const orderIndex = plan.orderedSlideIds.indexOf(page.slideId)
              if (orderIndex < 0 || seenSlideIds.has(page.slideId) || orderIndex <= lastOrderIndex)
                fail('INVALID_ARGUMENT', 'Style-sample pages must be unique and follow the registered plan order')
              seenSlideIds.add(page.slideId)
              lastOrderIndex = orderIndex
            }
            const asset = store.get<AssetRecord>('assets', page.imageResourceId)
            if (!asset || asset.runId !== call.runId || asset.planId !== plan.planId ||
                asset.purpose !== 'mockup' || asset.slideId !== page.slideId || !existsSync(asset.path))
              fail('UNKNOWN_RESOURCE', 'A preview image is not bound to this planned page')
            let bytes = new Uint8Array(readFileSync(asset.path))
            if (sha(bytes) !== asset.sha256 || sniffImageMime(bytes, 'unknown') !== asset.mime)
              fail('QA_STALE', 'A preview image changed after generation')
            let mime: 'image/png' | 'image/jpeg'
            if (asset.mime === 'image/png' || asset.mime === 'image/jpeg') mime = asset.mime
            else if (asset.mime === 'image/webp') {
              const { nativeImage } = await import('electron')
              const decoded = nativeImage.createFromBuffer(Buffer.from(bytes))
              if (decoded.isEmpty()) fail('DATA_INVALID', 'The preview image could not be decoded')
              bytes = new Uint8Array(decoded.toPNG())
              mime = 'image/png'
            } else fail('DATA_INVALID', 'The preview image format is unsupported')
            pageInputs.push({ slideId: page.slideId as string, resourceId: asset.resourceId, mime, bytes })
          }
          const planValue = object(plan.plan), canvasValue = object(planValue.canvas)
          const built = await buildImagePreviewPptx({
            canvas: { width: Number(canvasValue.width), height: Number(canvasValue.height), unit: 'pt' },
            fit: 'contain', pages: pageInputs,
          }, { signal: signalFor(call.runId, call.signal) })
          active(call.runId)
          if (call.signal.aborted) fail('TASK_STOPPING', 'The preview task was cancelled')
          const previous = store.get<ImagePreviewRecord>('image-previews', call.runId)
          if (previous?.state === 'approved')
            fail('PREVIEW_ALREADY_APPROVED', 'Start a new review before replacing an accepted preview')
          let live: PresentationTarget
          if (previous) {
            if (previous.planId !== plan.planId && previous.state !== 'feedback')
              fail('REVISION_CONFLICT', 'A different plan already owns this preview')
            live = targetFor(call.runId, previous.workspaceId)
            const expected = previous.state === 'feedback' ? previous.feedbackRevision : previous.previewRevision
            if (!expected || slidesAuthorityRevision(live.session) !== expected)
              fail('REVISION_CONFLICT', 'The visible preview changed after the last review; read it before replacing it')
          } else {
            live = await options.createTarget({ sourceScope: source.scope, runId: call.runId, draftId: randomUUID(), title: String(planValue.title ?? '图片预览') })
            active(call.runId)
            const targets = targetByRun.get(call.runId) ?? new Map<string, PresentationTarget>()
            targets.set(live.workspaceId, live)
            targetByRun.set(call.runId, targets)
          }
          const before = slidesAuthorityRevision(live.session)
          const opened = await openPptx(built.bytes)
          active(call.runId)
          if (call.signal.aborted || targetFor(call.runId, live.workspaceId).session !== live.session ||
              slidesAuthorityRevision(live.session) !== before)
            fail('REVISION_CONFLICT', 'The presentation changed while the preview was being prepared')

          const projected = { ...live.session, opened, agentRevision: (live.session.agentRevision ?? 0) + 2 } as Session
          const previewRevision = slidesAuthorityRevision(projected)
          const preview: ImagePreviewRecord = {
            previewId: randomUUID(), runId: call.runId, planId: plan.planId,
            workspaceId: live.workspaceId,
            stage,
            ...(stage === 'full-deck' && previous?.styleAnchorResourceIds?.length
              ? { styleAnchorResourceIds: previous.styleAnchorResourceIds }
              : {}),
            ...(live.documentId ? { documentId: live.documentId } : {}),
            ...(live.conversationId ? { conversationId: live.conversationId } : {}),
            previewRevision, fileHash: built.sha256, state: 'preview',
            pages: built.pages.map((page) => ({ slideId: page.slideId, pptxSlideId: page.pptxSlideId,
              sourceResourceId: page.resourceId, imageSha256: page.imageSha256 })),
          }
          store.put('image-previews', call.runId, preview)
          pushHistory(live.session)
          live.session.opened = opened
          live.session.presentationPublication = undefined
          markMetaDirty(live.session)
          if (slidesAuthorityRevision(live.session) !== previewRevision)
            fail('COMMIT_OUTCOME_UNKNOWN', 'Preview publication did not reach its recorded revision')
          scheduleDeckBroadcast(live.session, true)
          return {
            previewId: preview.previewId, stage, state: 'preview', revision: previewRevision,
            pageCount: preview.pages.length, fileHash: built.sha256, qa: built.qa,
            background: built.background, pages: built.pages.map(({ slideId, box }) => ({ slideId, box })),
          }
        },
      }
      const reviewImagePreviewTool: RuntimeToolDefinition = {
        name: 'ppt_review_image_preview',
        description:
          'Request a user decision on the visible image preview. Only an approved full-deck revision authorizes reconstruction from those images.',
        effect: 'write',
        inputSchema: {
          type: 'object', properties: { previewId: { type: 'string', minLength: 1, maxLength: 128 } },
          required: ['previewId'], additionalProperties: false,
        },
        async execute(input, call) {
          if (!input || Object.keys(input).length !== 1 || typeof input.previewId !== 'string')
            fail('INVALID_ARGUMENT', 'The current previewId is required')
          const preview = store.get<ImagePreviewRecord>('image-previews', call.runId)
          if (
            !preview ||
            preview.previewId !== input.previewId ||
            preview.state === 'approved' ||
            (preview.state === 'style-approved' && preview.stage === 'style-sample')
          )
            fail('UNKNOWN_RESOURCE', 'The visible preview is unavailable or already reviewed')
          const live = targetFor(call.runId, preview.workspaceId)
          if (!call.askUser) fail('CAPABILITY_UNSUPPORTED', 'The host cannot request a preview decision')
          const isStyleSample = preview.stage === 'style-sample'
          const answer = await call.askUser(
            isStyleSample
              ? {
                  prompt:
                    '请查看当前代表页风格预览。确认视觉风格、配色与排版质感后，系统将锁定此风格并批量生成其余幻灯片；也可以输入具体的修改建议。',
                  options: ['确认风格并生成全套', '调整风格或文案'],
                  expiresInMs: 24 * 60 * 60 * 1000,
                }
              : {
                  prompt:
                    '请检查当前幻灯片中的图片预览，可直接调整页面内容。确认后将按当前预览继续制作可编辑幻灯片。也可以输入具体的调整要求。',
                  options: ['确认并转换', '继续调整'],
                  expiresInMs: 24 * 60 * 60 * 1000,
                },
          )
          active(call.runId)
          if ('cancelled' in answer) return { state: 'cancelled', reason: answer.reason, previewId: preview.previewId }
          const current = store.get<ImagePreviewRecord>('image-previews', call.runId)
          if (!current || current.previewId !== preview.previewId || current.state === 'approved' ||
              targetFor(call.runId, preview.workspaceId).session !== live.session)
            fail('REVISION_CONFLICT', 'The reviewed preview was replaced or closed')
          const revision = slidesAuthorityRevision(live.session)
          if (isStyleSample) {
            if (answer.answer.trim() !== '确认风格并生成全套') {
              store.put('image-previews', call.runId, { ...current, state: 'feedback', feedbackRevision: revision })
              return {
                state: 'feedback',
                stage: 'style-sample',
                previewId: current.previewId,
                revision,
                feedback: answer.answer.trim(),
              }
            }
            const styleAnchorResourceIds = current.pages.map((p) => p.sourceResourceId)
            const plan = image2pptPlan(call, current.planId)
            const sampleSet = new Set(current.pages.map((p) => p.slideId))
            const remainingSlideIds = plan.orderedSlideIds.filter((id) => !sampleSet.has(id))
            store.put('image-previews', call.runId, {
              ...current,
              state: 'style-approved',
              previewRevision: revision,
              styleAnchorResourceIds,
            })
            return {
              state: 'style-approved',
              stage: 'style-sample',
              previewId: current.previewId,
              revision,
              styleAnchorResourceIds,
              remainingSlideIds,
            }
          }
          if (answer.answer.trim() !== '确认并转换') {
            store.put('image-previews', call.runId, { ...current, state: 'feedback', feedbackRevision: revision })
            return { state: 'feedback', previewId: current.previewId, revision, feedback: answer.answer.trim() }
          }
          const slides = live.session.opened.deck.slides
          if (slides.length !== current.pages.length || slides.some((slide, index) => slideDurableId(slide) !== current.pages[index]!.pptxSlideId))
            fail('REVISION_CONFLICT', 'Preview page count or order changed; create a matching plan before conversion')
          const notes = slides.map((slide) => getSlideNotes(live.session.opened.archive, slide.path)
            .replace(/^图片预览稿，待确认；尚未转换为可编辑内容。\n?/, ''))
          const snapshot = await savePptx(live.session.opened)
          active(call.runId)
          if (call.signal.aborted || slidesAuthorityRevision(live.session) !== revision)
            fail('REVISION_CONFLICT', 'The preview changed while its accepted version was captured')
          const token = randomUUID(), inputPath = join(artifacts, `${token}.preview.pptx`), pdfPath = join(artifacts, `${token}.preview.pdf`)
          let rendered: { pages: ({ svg: string } | { png: string })[]; widthPx: number; heightPx: number; fontCss?: string } | undefined
          try {
            writeFileSync(inputPath, snapshot, { flag: 'wx', mode: 0o600 })
            const { exportSlidesPdfHeadless } = await import('../../../slides/src/main/slides-main')
            try {
              await exportSlidesPdfHeadless(inputPath, pdfPath, 300_000, async (pages) => { rendered = pages }, signalFor(call.runId, call.signal))
            } catch (error) {
              active(call.runId)
              if (call.signal.aborted) fail('TASK_STOPPING', 'The preview review was cancelled')
              if (error instanceof RuntimeError) throw error
              const detail = error instanceof Error ? error.message.slice(0, 500) : 'Unknown renderer error'
              fail('RENDER_FAILED', `The accepted preview could not be rendered: ${detail}`)
            }
            if (!rendered || rendered.pages.length !== current.pages.length)
              fail('RENDER_FAILED', 'The renderer did not return every preview page')
            const images: Uint8Array[] = []
            for (const page of rendered.pages) {
              const bytes = await exportPagePng(page, rendered)
              if (sniffImageMime(bytes, 'unknown') !== 'image/png' || !imageSizeFromBytes(bytes))
                fail('RENDER_FAILED', 'An accepted preview page did not produce a valid PNG')
              images.push(bytes)
            }
            active(call.runId)
            if (call.signal.aborted || targetFor(call.runId, preview.workspaceId).session !== live.session ||
                slidesAuthorityRevision(live.session) !== revision)
              fail('REVISION_CONFLICT', 'The preview changed while its accepted version was rendered')
            const plan = image2pptPlan(call, current.planId)
            const nativeScene = needsNativeScene(plan)
            const accepted = images.map((bytes, index) => {
              const resourceId = randomUUID(), path = join(artifacts, `${resourceId}.image`)
              const size = imageSizeFromBytes(bytes)!
              return { bytes, path, record: { resourceId, runId: call.runId, path, sha256: sha(bytes),
                mime: 'image/png', width: size.w, height: size.h, purpose: 'mockup',
                planId: current.planId, slideId: current.pages[index]!.slideId } satisfies AssetRecord }
            })
            const written: string[] = []
            try {
              for (const item of accepted) { writeFileSync(item.path, item.bytes, { flag: 'wx', mode: 0o600 }); written.push(item.path) }
              const approvedPages = accepted.map((item, index) => ({ slideId: item.record.slideId!,
                resourceId: item.record.resourceId, imageSha256: item.record.sha256, notes: notes[index]! }))
              store.transaction(() => {
                for (const item of accepted) store.put('assets', item.record.resourceId, item.record)
                store.put('image-previews', call.runId, { ...current, state: 'approved', approvedRevision: revision, approvedPages })
              })
              return { state: 'approved', previewId: current.previewId, revision,
                snapshotHash: sha(snapshot), pages: approvedPages,
                requiresNativeScene: nativeScene }
            } catch (error) {
              for (const path of written) try { unlinkSync(path) } catch {   }
              throw error
            }
          } finally {
            for (const path of [inputPath, pdfPath]) try { unlinkSync(path) } catch {   }
          }
        },
      }
      const prepareNativeSampleTool: RuntimeToolDefinition = {
        name: 'ppt_prepare_native_sample',
        description:
          'Prepare an optional editable sample for a registered native plan. A pinned template supplies the selected layout and its safe area. An active sample requires user approval for reuse.',
        effect: 'write',
        inputSchema: { type: 'object', properties: { planId: { type: 'string', minLength: 1, maxLength: 128 }, sampleSlideId: { type: 'string' }, sampleStrategy: { type: 'string', enum: ['cover', 'representative'] } }, required: ['planId'], additionalProperties: false },
        async execute(input, call) {
          if (!input || typeof input.planId !== 'string' ||
              Object.keys(input).some((key) => !['planId', 'sampleSlideId', 'sampleStrategy'].includes(key)) ||
              ('sampleSlideId' in input && typeof input.sampleSlideId !== 'string') ||
              ('sampleStrategy' in input && input.sampleStrategy !== 'cover' && input.sampleStrategy !== 'representative'))
            fail('INVALID_ARGUMENT', 'The registered planId is required')
          const source = await sourceRecord(call)
          if (source.mode !== 'native') fail('DATA_INVALID', 'This task uses image-guided generation')
          if (options.readAttention?.(source.scope, call.runId)?.limitToFocus)
            fail('CAPABILITY_DENIED', 'A selection-only task cannot create a deck sample')
          const plan = store.get<RegisteredPresentationPlan>('plans', input.planId)
          if (!plan || plan.rootTaskId !== call.runId) {

            recordNativeSampleRejection(call, source, 'ppt_prepare_native_sample', 'UNKNOWN_RESOURCE')
            fail('UNKNOWN_RESOURCE', 'The plan does not belong to this task')
          }
          const previous = store.get<NativeSampleRecord>('native-samples', call.runId)
          const template = store.get<LabTemplate>('lab-templates', call.runId)
          const explicitSelection = input.sampleSlideId !== undefined || input.sampleStrategy !== undefined
          const resumedSlideId = !explicitSelection && previous?.planId === plan.planId ? previous.sampleSlideId : undefined
          const sampleSlideId = (input.sampleSlideId as string | undefined) ?? (input.sampleStrategy === 'representative'
            ? selectRepresentativeSampleSlide(outlineSlides(plan)).slideId
            : resumedSlideId ?? plan.orderedSlideIds[0]!)
          const samplePageIndex = plan.orderedSlideIds.indexOf(sampleSlideId)
          if (samplePageIndex < 0) fail('INVALID_ARGUMENT', 'sampleSlideId is not in the plan')
          const templateMatches = previous?.templateSha256 === template?.sha256 &&
            (!template || previous?.templatePageIndex === samplePageIndex)
          const previousSlideId = previous?.sampleSlideId ?? plan.orderedSlideIds[0]
          const sampleMatches = previousSlideId === sampleSlideId
          const approvedTemplateMatches = previous?.templateSha256 === template?.sha256 &&
            (!template || previous?.templatePageIndex === plan.orderedSlideIds.indexOf(previousSlideId!))
          const selection = (slideId: string) => ({ sampleSlideId: slideId,
            ...(input.sampleStrategy ? { sampleStrategy: input.sampleStrategy } : {}) })
          if (previous?.state === 'approved' && approvedTemplateMatches &&
              (!explicitSelection || sampleMatches)) {
            const approvedLive = targetFor(call.runId, previous.workspaceId)
            const progress = sampleDraftProgress(call.runId, previous, plan.planId)
            if (progress.state === 'conflict') fail(progress.code, progress.detail)
            const unchanged = previous.approvedRevision === slidesAuthorityRevision(approvedLive.session) ||
              (progress.state === 'current' && previous.planId === plan.planId)
            if (unchanged && previous.planId === plan.planId)
              return { state: 'approved', sampleId: previous.sampleId, planId: previous.planId,
                revision: previous.approvedRevision,
                ...selection(previousSlideId!), ...sampleDraftStatus(progress) }
            if (unchanged && sampleApprovalCarries(call.runId, previous.planId, plan.planId)) {
              const carried: NativeSampleRecord = { ...previous, planId: plan.planId,
                carriedFromPlanId: previous.carriedFromPlanId ?? previous.planId }
              store.put('native-samples', call.runId, carried)
              return { state: 'approved', sampleId: carried.sampleId, planId: plan.planId,
                carriedFromPlanId: carried.carriedFromPlanId, revision: previous.approvedRevision,
                ...selection(previousSlideId!), ...sampleDraftStatus(progress) }
            }

            // fall through and start a new review on the same sample workspace.
          }
          let live: PresentationTarget
          if (previous) {
            live = targetFor(call.runId, previous.workspaceId)
            if (sampleMatches && templateMatches && previous.state === 'feedback' && previous.feedbackRevision !== slidesAuthorityRevision(live.session))
              fail('REVISION_CONFLICT', 'The sample changed after the last feedback')
          } else {
            live = await options.createTarget({ sourceScope: source.scope, runId: call.runId, draftId: randomUUID(), title: String(object(plan.plan).title ?? '样张') })
            active(call.runId)
            const targets = targetByRun.get(call.runId) ?? new Map<string, PresentationTarget>()
            targets.set(live.workspaceId, live)
            targetByRun.set(call.runId, targets)
          }

          let sampleTemplate: ReturnType<typeof readTemplateGeometry>['pages'][number] | undefined
          if (template) {
            const before = slidesAuthorityRevision(live.session)
            const bytes = readFileSync(template.artifact)
            if (sha(bytes) !== template.sha256) fail('QA_STALE', 'The pinned lab template changed')
            const opened = await openPptx(bytes)
            sampleTemplate = readTemplateGeometry(opened, samplePageIndex + 1).pages[samplePageIndex]
            if (!sampleTemplate)
              fail('PRECONDITION_REQUIRED', 'A template with an example slide is required')
            active(call.runId)
            if (call.signal.aborted || targetFor(call.runId, live.workspaceId).session !== live.session ||
                slidesAuthorityRevision(live.session) !== before ||
                !isDeepStrictEqual(store.get<NativeSampleRecord>('native-samples', call.runId), previous))
              fail('REVISION_CONFLICT', 'The editable sample changed while preparing the template')
            if (!templateMatches || !sampleMatches) {
              if (!reserveTemplateSlides(opened, 1, samplePageIndex))
                fail('NATIVE_COMPILE_FAILED', 'Cannot prepare the selected template page')
              pushHistory(live.session)
              live.session.opened = opened
              live.session.presentationPublication = undefined
              markMetaDirty(live.session)
              scheduleDeckBroadcast(live.session, true)
            }
          }

          const sameFeedbackSample = previous?.state === 'feedback' && sampleMatches && templateMatches &&
            previous.planId === plan.planId && previous.workspaceId === live.workspaceId
          const feedbackEvidence = sameFeedbackSample && previous.feedbackReviewToolCallId
            ? store.get<{
                runId: string; toolCallId: string; sampleId: string; planId: string; workspaceId: string
                revision: string; imageSha256: string; minorUnresolved: boolean
                visualReview: { status: string }; refinementComparison?: NativeRefinementComparison | null
              }>('native-sample-question-evidence', `${call.runId}:${previous.feedbackReviewToolCallId}`)
            : undefined
          const priorRefinement = sameFeedbackSample ? previous.minorRefinement : undefined
          const latestPriorAttempt = priorRefinement?.attempts?.at(-1)
          const resolvedPriorRefinement = Boolean(priorRefinement?.disposition === 'improved' &&
            feedbackEvidence && feedbackEvidence.runId === call.runId &&
            feedbackEvidence.toolCallId === previous?.feedbackReviewToolCallId &&
            feedbackEvidence.sampleId === previous.sampleId && feedbackEvidence.planId === previous.planId &&
            feedbackEvidence.workspaceId === previous.workspaceId &&
            previous.feedbackRefinementHash === sha(JSON.stringify(priorRefinement)) &&
            feedbackEvidence.revision === previous.feedbackRevision && feedbackEvidence.visualReview?.status === 'passed' &&
            feedbackEvidence.minorUnresolved === false && feedbackEvidence.refinementComparison?.status === 'improved' &&
            latestPriorAttempt && latestPriorAttempt.revision === feedbackEvidence.revision &&
            latestPriorAttempt.imageSha256 === feedbackEvidence.imageSha256 &&
            sha(JSON.stringify(latestPriorAttempt.comparison)) === sha(JSON.stringify(feedbackEvidence.refinementComparison)) &&
            readNativeRefinementSnapshot(priorRefinement.baselineSnapshotId, priorRefinement.imageSha256))
          const storedHistory = sameFeedbackSample
            ? previous.refinementHistory ?? priorRefinement?.previousRounds ?? [] : []

          const completedLegacyRound: NativeSampleRefinementRound | undefined =
            resolvedPriorRefinement && priorRefinement?.baselineSnapshotId && priorRefinement.imageSha256 &&
              priorRefinement.findings?.length && feedbackEvidence && previous?.feedbackReviewToolCallId &&
              !storedHistory.some((round) => round.feedbackToolCallId === previous.feedbackReviewToolCallId)
              ? { feedbackToolCallId: previous.feedbackReviewToolCallId, feedbackRevision: feedbackEvidence.revision,
                  reviewedRevision: feedbackEvidence.revision, reviewedImageSha256: feedbackEvidence.imageSha256,
                  baselineRevision: priorRefinement.revision, baselineSnapshotId: priorRefinement.baselineSnapshotId,
                  baselineImageSha256: priorRefinement.imageSha256, findings: priorRefinement.findings,
                  attempts: priorRefinement.attempts ?? [], disposition: 'improved' }
              : undefined
          const refinementHistory = completedLegacyRound ? [...storedHistory, completedLegacyRound] : storedHistory
          const sample: NativeSampleRecord = previous?.state === 'preparing' && sampleMatches && templateMatches &&
            previous.planId === plan.planId && previous.workspaceId === live.workspaceId
            ? previous
            : { sampleId: randomUUID(), runId: call.runId,
                planId: plan.planId, workspaceId: live.workspaceId, state: 'preparing',
                ...(template ? { templateSha256: template.sha256, templatePageIndex: samplePageIndex } : {}),
                ...(priorRefinement && !resolvedPriorRefinement ? { minorRefinement: priorRefinement } : {}),
                 ...(sameFeedbackSample && previous.feedbackRequest ? { feedbackRequest: previous.feedbackRequest } : {}),
                 ...(refinementHistory.length ? { refinementHistory } : {}),
                ...(sameFeedbackSample && previous.unresolvedMajor ? { unresolvedMajor: previous.unresolvedMajor } : {}) }
          sample.sampleSlideId = sampleSlideId
          sample.sampleSlideSemanticHash = sampleSemanticHash(plan, sampleSlideId)
          store.put('native-samples', call.runId, sample)
          const slideIdx = live.session.opened.deck.slides.length === 1 ? 0 : samplePageIndex
          return { sampleId: sample.sampleId, state: sample.state, revision: slidesAuthorityRevision(live.session),
            pageCount: plan.orderedSlideIds.length, ...selection(sampleSlideId),
            canvasEmu: { ...live.session.opened.deck.size },
            ...(template && sampleTemplate ? { template: { sourcePath: template.sourcePath, sha256: template.sha256,
              page: sampleTemplate }, next: 'The template frame is fixed. Editable content belongs inside the page safe area.' } : {}),
            target: { slide: slideIdx } }
        },
      }
      const reviewNativeSampleTool: RuntimeToolDefinition = {
        name: 'ppt_review_native_sample',
        description:
          'Request a user decision on the registered outline and visible editable sample. Approval is bound to the reviewed revision.',
        effect: 'write',
        inputSchema: { type: 'object', properties: {
          sampleId: { type: 'string', minLength: 1, maxLength: 128 },
          askOnMinor: { type: 'boolean', description: 'Offer the user an immediate informed choice on minor findings.' },
        }, required: ['sampleId'], additionalProperties: false },
        async execute(input, call) {
          if (!input || typeof input.sampleId !== 'string' ||
              Object.keys(input).some((key) => key !== 'sampleId' && key !== 'askOnMinor') ||
              ('askOnMinor' in input && typeof input.askOnMinor !== 'boolean'))
            fail('INVALID_ARGUMENT', 'The current sampleId is required')
          const sample = store.get<NativeSampleRecord>('native-samples', call.runId)
          if (!sample || sample.sampleId !== input.sampleId)
            fail('UNKNOWN_RESOURCE', sample
              ? `The current sampleId is ${sample.sampleId} (state=${sample.state}); review that sample`
              : 'No sample is prepared; call ppt_prepare_native_sample with the registered planId first')
          const template = store.get<LabTemplate>('lab-templates', call.runId)
          if (sample.templateSha256 !== template?.sha256 || (template && sample.templatePageIndex === undefined))
            fail('USER_REVIEW_REQUIRED', 'Prepare the editable sample on the selected template before requesting approval')
          if (sample.state === 'approved') {
            const progress = sampleDraftProgress(call.runId, sample, sample.planId)
            if (progress.state === 'conflict') fail(progress.code, progress.detail)
            if (!sample.approvedRevision || (progress.state !== 'current' &&
                slidesAuthorityRevision(targetFor(call.runId, sample.workspaceId).session) !== sample.approvedRevision))
              fail('REVISION_CONFLICT', `The approved sample changed; call ppt_prepare_native_sample with planId=${sample.planId} and review the current sample again`)
            return { state: 'approved', sampleId: sample.sampleId, planId: sample.planId,
              revision: sample.approvedRevision,
              ...sampleDraftStatus(progress) }
          }
          const plan = store.get<RegisteredPresentationPlan>('plans', sample.planId)
          if (!plan || plan.rootTaskId !== call.runId) fail('UNKNOWN_RESOURCE', 'The sample plan is unavailable')
          const live = targetFor(call.runId, sample.workspaceId)
          const sampleDeck = live.session.opened.deck
          const sampleSlideId = sample.sampleSlideId ?? plan.orderedSlideIds[0]!
          const plannedIndex = plan.orderedSlideIds.indexOf(sampleSlideId)
          const slideIndex = sampleDeck.slides.length === 1 ? 0 : plannedIndex
          const sampleSlide = sampleDeck.slides[slideIndex]
          const sampleRevision = slidesAuthorityRevision(live.session)
          let authoredElements = sampleSlide?.elements ?? []
          if (template && sampleSlide) {
            const bytes = readFileSync(template.artifact)
            if (sha(bytes) !== template.sha256) fail('QA_STALE', 'The pinned lab template changed')
            const opened = await openPptx(bytes)
            const templateSlide = opened.deck.slides[Math.min(plannedIndex, opened.deck.slides.length - 1)]
            const geometry = readTemplateGeometry(opened, plannedIndex + 1).pages[plannedIndex]
            if (!templateSlide || !geometry || sample.templatePageIndex !== plannedIndex)
              fail('USER_REVIEW_REQUIRED', 'Prepare the selected template page again before requesting approval')
            active(call.runId)
            if (call.signal.aborted || targetFor(call.runId, sample.workspaceId).session !== live.session ||
                slidesAuthorityRevision(live.session) !== sampleRevision ||
                !isDeepStrictEqual(store.get<NativeSampleRecord>('native-samples', call.runId), sample))
              fail('QA_STALE', 'The sample changed while checking the template')
            const fixed = new Set(templateSlideElementXml(templateSlide, opened.deck.size, plannedIndex + 1))
            authoredElements = sampleSlide.elements.filter((element) => !fixed.delete(patchedElementXml(element)))
            const templateChain = opened.archive.resolveSlideChain(templateSlide.path)
            const sampleArchive = live.session.opened.archive
            const sampleChain = sampleArchive.resolveSlideChain(sampleSlide.path)
            const inheritedChanged = !isDeepStrictEqual(templateChain, sampleChain) ||
              Object.values(templateChain).some((path) => path && (
                sampleArchive.readText(path) !== opened.archive.readText(path) ||
                !isDeepStrictEqual(sampleArchive.readRels(path), opened.archive.readRels(path))
              ))
            if (
              fixed.size || inheritedChanged ||
              sampleSlide.masterSpHidden !== templateSlide.masterSpHidden ||
              sampleSlide.bgOwn !== templateSlide.bgOwn ||
              !isDeepStrictEqual(sampleSlide.background, templateSlide.background) ||
              !isDeepStrictEqual(sampleDeck.size, opened.deck.size)
            ) {
              const reset = { ...sample }
              delete reset.templatePageIndex
              store.put('native-samples', call.runId, reset)
              return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
                constraint: 'Template frame changed',
                next: 'The pinned frame changed. Preparing the same template page can restore it.' }
            }
            const safe = geometry.safeArea
            const tolerance = 0.01
            const outside = authoredElements.filter((element) => {
              const box = templateElementBounds(element)
              return box && (box.x < safe.x - tolerance || box.y < safe.y - tolerance ||
                box.x + box.width > safe.x + safe.width + tolerance ||
                box.y + box.height > safe.y + safe.height + tolerance)
            })
            if (outside.length)
              return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
                templateSafeArea: safe,
                elementIds: outside.map((element) => elementDurableId(element) ?? element.id),
              constraint: 'Objects outside template safe area' }
          }
          const flattenElements = (elements: readonly SlideElement[]): SlideElement[] => elements.flatMap(
            (element) => element.type === 'group' ? flattenElements(element.children) : [element],
          )
          const sampleElements = flattenElements(authoredElements)
          const hasVisualStructure = sampleElements.some((element) =>
            ['shape', 'table', 'chart', 'picture'].includes(element.type) ||
            (element.type === 'text' && ((element.fill && element.fill.type !== 'none') || element.stroke)))
          // A native textbox can be editable before its first run has text.
          // Template-only content and blank placeholders are not authored samples.
          const textBoxCount = sampleElements.filter((element) => element.type === 'text' &&
            element.text?.paragraphs.some((paragraph) => paragraph.runs.some((run) => run.text.trim()))).length
          const hasEditableBox = !template && sampleElements.some((element) => {
            if (element.type !== 'text' || element.placeholder) return false
            const { x, y, cx, cy } = element.transform.offset
            return cx > 0 && cy > 0 &&
              x < sampleDeck.size.cx && y < sampleDeck.size.cy && x + cx > 0 && y + cy > 0
          })
          const hasSample = () => plannedIndex >= 0 && Boolean(sampleDeck.slides[slideIndex]) &&
            (hasVisualStructure || textBoxCount > 0 || hasEditableBox)
          if (!hasSample()) {

            recordNativeSampleRejection(call, sourceFor(call.runId), 'ppt_review_native_sample', 'SAMPLE_REQUIRED')
            fail('SAMPLE_REQUIRED', 'Create one visible editable sample slide before review')
          }

          // Only an opted-in sample is reviewed here. Manual-only hosts explicitly opt out.
          const sampleReferenceRequired = options.enforceNativeVisualReview ?? options.requireCreationReview === true
          if (sampleReferenceRequired && !template && plannedIndex === 0 && textBoxCount >= 3 && !hasVisualStructure) {
            const pages: NativeVisualPageResult[] = [{ slideId: sampleSlideId, status: 'failed', issues: [{
              severity: 'major', category: 'composition', location: 'cover',
              problem: 'The cover consists only of unstyled text boxes.',
              suggestion: 'Give the cover a clear visual focus using editable elements.', elementIds: [],
            }] }]
            store.put('native-samples', call.runId, { ...sample,
              unresolvedMajor: { reviewId: randomUUID(), revision: sampleRevision, pages } })
            return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
              visualReview: { status: 'failed', detail: pages }, constraint: 'Major visual findings' }
          }
          const sampleSource = sourceFor(call.runId)
          const sampleConfig = settings(options.userData)
          const sampleRouteMatches = routingHash(sampleConfig) === sampleSource.routingHash
          const sampleProvider = sampleRouteMatches && mediaAnalysisAvailable(sampleConfig)
            ? activeMediaConfig(sampleConfig, 'analysis') : undefined
          const sampleSignal = signalFor(call.runId, call.signal)
          let sampleVisual: { status: 'passed' | 'failed' | 'not-run'; detail?: string | NativeVisualPageResult[] } = {
            status: 'not-run',
            detail: sampleRouteMatches ? 'visual-review-unavailable' : 'model-route-changed',
          }
          const assertSampleCurrent = () => {
            active(call.runId)
            const current = store.get<NativeSampleRecord>('native-samples', call.runId)
            if (!current || current.state === 'approved' || current.runId !== call.runId ||
                current.planId !== sample.planId || current.sampleId !== sample.sampleId || current.workspaceId !== sample.workspaceId ||
                targetFor(call.runId, sample.workspaceId).session !== live.session ||
                slidesAuthorityRevision(live.session) !== sampleRevision)
              fail('QA_STALE', 'The sample changed during visual review')
            if (sampleRouteMatches && routingHash(settings(options.userData)) !== sampleSource.routingHash)
              fail('MODEL_ROUTE_CHANGED', 'The visual review route changed during sample review')
          }
          const wcId = attachedIds(live.session).find((id) => {
            const wc = webContents.fromId(id)
            return wc && !wc.isDestroyed()
          })
          const wc = wcId === undefined ? undefined : webContents.fromId(wcId)

          const renderedSample = wc && !wc.isDestroyed() ? rebuildSlide(live.session, slideIndex) : undefined
          let sampleImageSha256: string | undefined
          let sampleBytes: Uint8Array | undefined
          if (wc && renderedSample) {
            try {
              const capture = await captureAnnotatedSlideViaWebContents(wc, renderedSample,
                { showGrid: false, showBoxes: false, includeDecorations: true, pixelRatio: 1.5 }, sampleSignal)
              assertSampleCurrent()
              const capturedBytes = new Uint8Array(Buffer.from(capture.pngBase64, 'base64'))
              if (isValidNativeVisualImage({ bytes: capturedBytes, mime: 'image/png' })) {
                sampleBytes = capturedBytes
                sampleImageSha256 = sha(capturedBytes)
              }
              if (sampleProvider && sampleBytes) {
                const samplePageId = sampleSlideId
                const review = await reviewNativeDraftVisuals({
                  runId: call.runId,

                  artifactHash: sha(JSON.stringify([sample.sampleId, sample.planId, sampleRevision])),
                  routingHash: sampleSource.routingHash,
                  slideIds: [samplePageId],
                  reviewingSpecimen: true,
                  pages: [{ slideId: samplePageId, bytes: sampleBytes, mime: 'image/png', objects: [] }],
                  review: ({ media, requirements }) =>
                    analyzeVisualReview(call.runId, sampleProvider, { media: [media], requirements }, sampleSignal, assertSampleCurrent),

                  readCache: sample.unresolvedMajor ||
                    (sample.minorRefinement && sample.minorRefinement.revision !== sampleRevision)
                    ? undefined
                    : (key) => store.get('native-sample-visual-review', key),
                  writeCache: (key, verdict) => store.put('native-sample-visual-review', key, verdict),
                  assertCurrent: assertSampleCurrent,
                  ...(sampleSignal ? { signal: sampleSignal } : {}),
                })
                sampleVisual = { status: review.status, detail: review.pages }
              }
            } catch (error) {
              assertSampleCurrent()
              if (sampleSignal?.aborted) throw error
              sampleVisual = { status: 'not-run', detail: 'sample-render-or-review-failed' }
            }
          }

          if (renderedSample && sampleBytes && sampleImageSha256) {
            const localIssues = [
              ...findNativeSampleContrastIssues(renderedSample),
              ...findNativeSampleGeometryIssues(renderedSample),
            ]
            if (localIssues.length) {
              const pages = Array.isArray(sampleVisual.detail) ? sampleVisual.detail : []
              const first = pages[0]
              const page: NativeVisualPageResult = first
                ? { ...first, status: 'failed', issues: [...first.issues, ...localIssues] }
                : { slideId: sampleSlideId, status: 'failed', imageSha256: sampleImageSha256,
                    issues: localIssues, reason: sampleProvider ? 'review-failed' : 'missing-reviewer' }
              sampleVisual = { status: 'failed', detail: [page, ...pages.slice(1)] }
            }
          }
          assertSampleCurrent()
          let reviewedSample = store.get<NativeSampleRecord>('native-samples', call.runId)!
          if (sampleVisual.status === 'failed') {
            const pages = Array.isArray(sampleVisual.detail) ? sampleVisual.detail : []
            store.put('native-samples', call.runId, { ...reviewedSample,
              unresolvedMajor: { reviewId: randomUUID(), revision: sampleRevision, pages } })
            return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
              visualReview: sampleVisual,
              constraint: 'Major visual findings' }
          }
          if (reviewedSample.unresolvedMajor) {

            if (sampleVisual.status !== 'passed' ||
                reviewedSample.unresolvedMajor.reviewId !== sample.unresolvedMajor?.reviewId)
              return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
                visualReview: sampleVisual, unresolvedMajor: reviewedSample.unresolvedMajor,
              constraint: 'Unresolved major visual findings' }
            const { unresolvedMajor: _resolved, ...cleared } = reviewedSample
            store.put('native-samples', call.runId, cleared)
            reviewedSample = cleared
          }
          const reviewPages = Array.isArray(sampleVisual.detail) ? sampleVisual.detail : []
          const reviewedImage = sampleVisual.status === 'passed' && reviewPages.length === 1 &&
            reviewPages[0]!.slideId === sampleSlideId && reviewPages[0]!.status === 'passed' &&
            reviewPages[0]!.modelPassed === true && !!sampleImageSha256 && reviewPages[0]!.imageSha256 === sampleImageSha256
          if (sampleReferenceRequired && !reviewedImage)
            return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
              visualReview: sampleVisual, reason: 'visual-review-unavailable',
              constraint: 'Required visual review unavailable',
              next: 'Do not request ordinary approval without a successful visual review. Check renderer and reviewer availability.' }
          const minorIssues = sampleVisual.status === 'passed' && Array.isArray(sampleVisual.detail)
            ? sampleVisual.detail.flatMap((page) => page.issues.filter((issue) => issue.severity === 'minor'))
            : []
          const historicalRounds = reviewedSample.minorRefinement?.previousRounds ?? reviewedSample.refinementHistory ?? []
          if (historicalRounds.some((round) =>
            !readNativeRefinementSnapshot(round.baselineSnapshotId, round.baselineImageSha256)))
            return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
              visualReview: sampleVisual, reason: 'sample-refinement-history-unavailable',
              constraint: 'Historical baseline unavailable' }
          if (reviewedSample.feedbackRequest?.baselineSnapshotId &&
              !readNativeRefinementSnapshot(reviewedSample.feedbackRequest.baselineSnapshotId,
                reviewedSample.feedbackRequest.reviewedImageSha256))
            return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
              visualReview: sampleVisual, reason: 'sample-feedback-baseline-unavailable',
              constraint: 'Feedback baseline unavailable' }
          const previousFindingGuards = (targets: readonly NativeVisualFinding[]) => {
            const keys = new Set(targets.map((finding) => JSON.stringify(finding)))
            return historicalRounds.flatMap((round) =>
              round.disposition === 'improved' ? round.findings : []).filter((finding) => {
                const key = JSON.stringify(finding)
                if (keys.has(key)) return false
                keys.add(key)
                return true
              }).map((finding) => ({ ...finding,
                problem: `Preserve the previous improvement and detect regression: ${finding.problem}`.slice(0, 800),
                suggestion: `Keep the previously improved result: ${finding.suggestion}`.slice(0, 800) }))
          }

          const feedbackRequest = reviewedSample.feedbackRequest
          if (!reviewedSample.minorRefinement && feedbackRequest?.baselineSnapshotId &&
              feedbackRequest.reviewedImageSha256 && sampleBytes && sampleImageSha256 &&
              feedbackRequest.reviewedImageSha256 !== sampleImageSha256) {
            const guards = previousFindingGuards([])
            const baseline = readNativeRefinementSnapshot(feedbackRequest.baselineSnapshotId,
              feedbackRequest.reviewedImageSha256)
            if (!baseline) return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
              visualReview: sampleVisual, reason: 'sample-feedback-baseline-unavailable',
              constraint: 'Review baseline unavailable' }
            if (guards.length) {
              const attempts = feedbackRequest.guardAttempts ?? []
              let comparison = attempts.find((attempt) => attempt.imageSha256 === sampleImageSha256)?.comparison
              if (!comparison && attempts.length < MAX_NATIVE_REFINEMENT_COMPARISONS) {
                const identity = sha(JSON.stringify({ feedbackRequest, history: reviewedSample.refinementHistory ?? null }))
                const assertGuardCurrent = () => {
                  assertSampleCurrent()
                  const latest = store.get<NativeSampleRecord>('native-samples', call.runId)
                  if (!latest || latest.unresolvedMajor || latest.minorRefinement ||
                      sha(JSON.stringify({ feedbackRequest: latest.feedbackRequest,
                        history: latest.refinementHistory ?? null })) !== identity ||
                      !readNativeRefinementSnapshot(feedbackRequest.baselineSnapshotId, feedbackRequest.reviewedImageSha256) ||
                      historicalRounds.some((round) =>
                        !readNativeRefinementSnapshot(round.baselineSnapshotId, round.baselineImageSha256)))
                    fail('QA_STALE', 'The feedback or refinement history changed during the preservation check')
                }
                comparison = await compareNativeVisualRefinement({
                  before: { bytes: baseline, mime: 'image/png' }, after: { bytes: sampleBytes, mime: 'image/png' },
                  findings: guards, assertCurrent: assertGuardCurrent,
                  ...(sampleSignal ? { signal: sampleSignal } : {}),
                  ...(sampleProvider ? { review: ({ media, requirements }) =>
                    analyzeVisualReview(call.runId, sampleProvider, { media, requirements }, sampleSignal, assertGuardCurrent)
                   } : {}),
                })
                assertGuardCurrent()
                reviewedSample = { ...reviewedSample, feedbackRequest: { ...feedbackRequest,
                  guardAttempts: [...attempts, { revision: sampleRevision, imageSha256: sampleImageSha256, comparison }] } }
                store.put('native-samples', call.runId, reviewedSample)
              }
              if (!comparison || !['improved', 'unchanged'].includes(comparison.status))
                return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
                  visualReview: sampleVisual, ...(comparison ? { refinementComparison: comparison } : {}),
                  reason: comparison?.status === 'worsened' ? 'previous-refinement-regressed' : 'previous-refinement-unverified',
              constraint: 'Prior improvements unverified' }
            }
          }
          let minorUnchanged = false
          let minorUnresolved = false
          let minorComparison: NativeRefinementComparison | undefined
          if ((minorIssues.length && !reviewedSample.feedbackRequest?.specific) || reviewedSample.minorRefinement) {
            let requested = reviewedSample.minorRefinement
            const imageSha256 = sampleImageSha256 ??
              (Array.isArray(sampleVisual.detail) ? sampleVisual.detail[0]?.imageSha256 : undefined)
            if (!requested) {
              const snapshotId = sampleBytes && imageSha256 === sha(sampleBytes)
                ? saveNativeRefinementSnapshot(sampleBytes) : undefined
              requested = { revision: sampleRevision, ...(imageSha256 ? { imageSha256 } : {}),
                ...(snapshotId ? { baselineSnapshotId: snapshotId } : {}),
                findings: minorIssues, unchangedReviews: 0, attempts: [] }
              reviewedSample = { ...reviewedSample, minorRefinement: requested }
              store.put('native-samples', call.runId, reviewedSample)
              if (!input.askOnMinor || !snapshotId)
                return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
                  visualReview: sampleVisual, reason: snapshotId ? 'minor-findings' : 'sample-refinement-baseline-unavailable',
                  canAskOnMinor: Boolean(snapshotId),
                  next: 'Optional positioning advice: derive axis, direction and amount from the specific suggestion. ' +
                    'delta.x and delta.y are percentages of page width and height. Treat related objects as a group.' }
            }

            if (!requested.baselineSnapshotId && requested.findings?.length &&
                requested.revision === sampleRevision && requested.imageSha256 === imageSha256 && sampleBytes) {
              const snapshotId = saveNativeRefinementSnapshot(sampleBytes)
              if (snapshotId) {
                requested = { ...requested, baselineSnapshotId: snapshotId }
                reviewedSample = { ...reviewedSample, minorRefinement: requested }
                store.put('native-samples', call.runId, reviewedSample)
              }
            }
            minorUnchanged = requested.revision === sampleRevision ||
              !requested.imageSha256 || !imageSha256 || requested.imageSha256 === imageSha256
            const attempts = requested.attempts ?? []
            const existing = attempts.find((attempt) =>
              attempt.revision === sampleRevision && attempt.imageSha256 === imageSha256)
            minorComparison = existing?.comparison
            const imageAlreadyCompared = attempts.some((attempt) => attempt.imageSha256 === imageSha256)
            const priorRounds = requested.previousRounds ?? []
            const lastRound = priorRounds.at(-1)

            const newSinceFeedback = !lastRound || Boolean(imageSha256 &&
              sampleRevision !== lastRound.reviewedRevision &&
              !priorRounds.some((round) => round.reviewedImageSha256 === imageSha256 ||
                round.attempts.some((attempt) => attempt.imageSha256 === imageSha256)))
            const baseline = readNativeRefinementSnapshot(requested.baselineSnapshotId, requested.imageSha256)
            if (!baseline)
              return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
                visualReview: sampleVisual, reason: 'sample-refinement-baseline-unavailable' }
            const freshReview = sampleVisual.status === 'passed' && Array.isArray(sampleVisual.detail) &&
              sampleVisual.detail.every((page) => !page.cached)
            if (!minorUnchanged && newSinceFeedback && !imageAlreadyCompared && attempts.length < MAX_NATIVE_REFINEMENT_COMPARISONS &&
                requested.findings?.length && sampleBytes && imageSha256 && freshReview) {
              const refinementIdentity = sha(JSON.stringify(requested))
              const assertComparisonCurrent = () => {
                assertSampleCurrent()
                const current = store.get<NativeSampleRecord>('native-samples', call.runId)
                if (!current || current.unresolvedMajor ||
                    sha(JSON.stringify(current.minorRefinement ?? null)) !== refinementIdentity)
                  fail('QA_STALE', 'The sample refinement state changed during visual comparison')
                if (!readNativeRefinementSnapshot(requested!.baselineSnapshotId, requested!.imageSha256))
                  fail('QA_STALE', 'The sample refinement baseline changed during visual comparison')
                if (priorRounds.some((round) =>
                  !readNativeRefinementSnapshot(round.baselineSnapshotId, round.baselineImageSha256)))
                  fail('QA_STALE', 'A historical refinement baseline changed during visual comparison')
              }

              const targets = requested.findings
              const guards = previousFindingGuards(targets)
              const compared = await compareNativeVisualRefinement({
                before: { bytes: baseline, mime: 'image/png' }, after: { bytes: sampleBytes, mime: 'image/png' },
                findings: [...targets, ...guards], assertCurrent: assertComparisonCurrent,
                ...(sampleSignal ? { signal: sampleSignal } : {}),
                ...(sampleProvider ? { review: ({ media, requirements }) =>
                  analyzeVisualReview(call.runId, sampleProvider, { media, requirements }, sampleSignal, assertComparisonCurrent)
                 } : {}),
              })
              minorComparison = compared.status === 'unchanged' && guards.length > 0 &&
                compared.findings.length === targets.length + guards.length &&
                compared.findings.slice(0, targets.length).every((finding) =>
                  finding.outcome === 'improved' || finding.outcome === 'resolved') &&
                compared.findings.slice(targets.length).every((finding) =>
                  finding.outcome === 'unchanged' || finding.outcome === 'improved' || finding.outcome === 'resolved')
                ? { ...compared, status: 'improved' } : compared
              assertComparisonCurrent()
              requested = { ...requested, attempts: [...attempts,
                { revision: sampleRevision, imageSha256, comparison: minorComparison }],
                ...(minorComparison.status === 'improved' ? { disposition: 'improved' as const } : {}) }
              reviewedSample = { ...reviewedSample, minorRefinement: requested }
              store.put('native-samples', call.runId, reviewedSample)
            }
            minorUnresolved = requested.disposition !== 'improved' || minorComparison?.status !== 'improved'
            if (minorUnresolved && !input.askOnMinor && requested.unchangedReviews === 0 &&
                (requested.attempts?.length ?? 0) < MAX_NATIVE_REFINEMENT_COMPARISONS) {
              store.put('native-samples', call.runId, { ...reviewedSample,
                minorRefinement: { ...requested, unchangedReviews: 1 } })
              return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
                visualReview: sampleVisual, ...(minorComparison ? { refinementComparison: minorComparison } : {}),
                reason: minorUnchanged ? 'unchanged-sample' : 'unresolved-minor-findings', canAskOnMinor: true,
                next: 'The original finding and comparison evidence do not establish improvement. The same revision is not a new comparison. ' +
                  'Move related objects together if the finding concerns their alignment.' }
            }
          }
          const approvalBase = nativeSampleReceiptBase(call, sampleSource)
          if (sampleReferenceRequired && (!sampleBytes || !approvalBase))
            return { state: 'needs-refinement', sampleId: sample.sampleId, revision: sampleRevision,
              visualReview: sampleVisual, reason: 'sample-reference-unavailable',
              constraint: 'Sample reference unavailable' }
          if (!call.askUser) fail('CAPABILITY_UNSUPPORTED', 'The host cannot request a sample decision')
          const slides = object(plan.plan).slides
          const outline = Array.isArray(slides) ? slides.map((raw, index) => {
            const page = object(raw)
            return `${index + 1}. ${String(page.title ?? '').slice(0, 160)}：${String(page.purpose ?? '').slice(0, 220)}`
          }).join('\n') : ''
          const shortened = outline.length > 16000 ? `${outline.slice(0, 16000)}\n其余页面请查看对话中的完整大纲。` : outline
          const comparisonNotice = minorComparison?.status === 'worsened' ? '调整后有退化'
            : minorComparison?.status === 'unchanged' ? '未观察到改善'
              : minorComparison?.status === 'uncertain' ? '改善情况不明确' : '证据不足'
          const minorNotice = `${minorIssues.length
            ? `自动视觉审查仍有轻微建议：${minorIssues.slice(0, 3).map((issue) => `${issue.problem}（建议：${issue.suggestion}）`).join('；')}。`
            : ''}${minorUnchanged ? '尚未检测到建议后的样张视觉变化。' : ''}${minorUnresolved
              ? `原建议尚未得到前后对比确认（${comparisonNotice}）；如选择知情保留，本次不会记为已精修。`
              : ''}`
          const questionRefinementIdentity = sha(JSON.stringify(reviewedSample.minorRefinement ?? null))
          const questionFeedbackIdentity = sha(JSON.stringify({
            state: reviewedSample.state, feedbackRevision: reviewedSample.feedbackRevision ?? null,
            feedbackReviewToolCallId: reviewedSample.feedbackReviewToolCallId ?? null,
            feedbackRequest: reviewedSample.feedbackRequest ?? null,
            refinementHistory: reviewedSample.refinementHistory ?? null,
          }))
          const lastFeedback = reviewedSample.feedbackRequest
          const feedbackNotice = lastFeedback
            ? `上次的调整要求：${lastFeedback.text.slice(0, 800)}。${lastFeedback.reviewedRevision === sampleRevision &&
              (!lastFeedback.reviewedImageSha256 || lastFeedback.reviewedImageSha256 === sampleImageSha256)
              ? '样张自该次提问以来尚未检测到变化。' : ''}` : ''
          const question = {
            prompt: `请检查当前编辑器中的可编辑样张和以下大纲，可直接调整样张。${sampleVisual.status === 'not-run' ? '自动视觉审查尚未完成，请特别留意版式和可读性。' : ''}${feedbackNotice}${minorNotice}${minorUnresolved ? '请选择继续调整或知情保留当前样张，也可以输入具体调整要求。' : '确认后继续制作完整演示文稿，也可以输入具体调整要求。'}\n${shortened}`,
            options: minorUnresolved ? ['继续调整', '知情保留当前样张'] : ['确认并制作', '继续调整'],
            expiresInMs: 24 * 60 * 60 * 1000,
          }

          if (sampleBytes && reviewedImage) {
            assertSampleCurrent()
            const questionSample = store.get<NativeSampleRecord>('native-samples', call.runId)
            if (!questionSample || questionSample.unresolvedMajor ||
                sha(JSON.stringify(questionSample.minorRefinement ?? null)) !== questionRefinementIdentity)
              fail('QA_STALE', 'The sample refinement changed before the user decision')
            try {
              store.put('native-sample-question-evidence', `${call.runId}:${call.toolCallId}`, {
                runId: call.runId, toolCallId: call.toolCallId, sampleId: sample.sampleId,
                planId: sample.planId, workspaceId: sample.workspaceId, revision: sampleRevision,
                imageSha256: sampleImageSha256, visualReview: sampleVisual, minorUnresolved,
                refinementComparison: minorComparison ?? null,
                questionHash: sha(JSON.stringify({ prompt: question.prompt, options: question.options })),
              })
            } catch {

            }
          }
          const answer = await call.askUser(question)
          active(call.runId)
          if ('cancelled' in answer) return { state: 'cancelled', reason: answer.reason, sampleId: sample.sampleId }
          const current = store.get<NativeSampleRecord>('native-samples', call.runId)
          if (!current || current.sampleId !== sample.sampleId || current.state === 'approved' ||
              targetFor(call.runId, sample.workspaceId).session !== live.session)
            fail('REVISION_CONFLICT', 'The reviewed sample was replaced or closed')
          if (current.unresolvedMajor)
            return { state: 'needs-refinement', sampleId: current.sampleId, revision: sampleRevision,
              visualReview: sampleVisual, unresolvedMajor: current.unresolvedMajor,
              constraint: 'Major issue detected during review' }
          if (sha(JSON.stringify(current.minorRefinement ?? null)) !== questionRefinementIdentity)
            fail('QA_STALE', 'The sample refinement changed during the user decision')
          if (sha(JSON.stringify({
            state: current.state, feedbackRevision: current.feedbackRevision ?? null,
            feedbackReviewToolCallId: current.feedbackReviewToolCallId ?? null,
            feedbackRequest: current.feedbackRequest ?? null, refinementHistory: current.refinementHistory ?? null,
          })) !== questionFeedbackIdentity)
            fail('QA_STALE', 'The sample feedback changed during the user decision')
          const revision = slidesAuthorityRevision(live.session)
          if (answer.answer.trim() !== (minorUnresolved ? '知情保留当前样张' : '确认并制作')) {
            const feedback = answer.answer.trim()
            let nextRefinement = current.minorRefinement
            let history = current.refinementHistory ?? nextRefinement?.previousRounds ?? []
            let reviewedSnapshotId: string | undefined
            const attempts = nextRefinement?.attempts ?? []
            if (feedback && nextRefinement &&
                (!minorUnresolved || attempts.length >= MAX_NATIVE_REFINEMENT_COMPARISONS) &&
                !history.some((round) => round.feedbackToolCallId === call.toolCallId)) {
              const evidence = store.get<{
                runId: string; toolCallId: string; sampleId: string; planId: string; workspaceId: string
                revision: string; imageSha256: string; minorUnresolved: boolean; questionHash: string
                refinementComparison?: NativeRefinementComparison | null
                visualReview: { status: string; detail?: NativeVisualPageResult[] }
              }>('native-sample-question-evidence', `${call.runId}:${call.toolCallId}`)
              const page = evidence?.visualReview?.detail?.[0]
              const baseline = readNativeRefinementSnapshot(nextRefinement.baselineSnapshotId, nextRefinement.imageSha256)
              const latest = attempts.at(-1)
              const resolvedEvidence = minorUnresolved || Boolean(latest && minorComparison?.status === 'improved' &&
                latest.revision === sampleRevision && latest.imageSha256 === sampleImageSha256 &&
                sha(JSON.stringify(latest.comparison)) === sha(JSON.stringify(minorComparison)) &&
                sha(JSON.stringify(evidence?.refinementComparison)) === sha(JSON.stringify(minorComparison)))
              if (evidence && evidence.runId === call.runId && evidence.toolCallId === call.toolCallId &&
                  evidence.sampleId === sample.sampleId && evidence.planId === sample.planId &&
                  evidence.workspaceId === sample.workspaceId && evidence.revision === sampleRevision &&
                  evidence.imageSha256 === sampleImageSha256 && evidence.minorUnresolved === minorUnresolved &&
                  evidence.questionHash === sha(JSON.stringify({ prompt: question.prompt, options: question.options })) &&
                  evidence.visualReview?.status === 'passed' && evidence.visualReview.detail?.length === 1 &&
                  page?.slideId === sampleSlideId && page.status === 'passed' && page.modelPassed === true &&
                  page.imageSha256 === evidence.imageSha256 && sampleBytes && sha(sampleBytes) === evidence.imageSha256 &&
                  sha(JSON.stringify(page.issues)) === sha(JSON.stringify(reviewPages[0]?.issues)) &&
                  baseline && nextRefinement.baselineSnapshotId && nextRefinement.imageSha256 &&
                  nextRefinement.findings?.length && resolvedEvidence && history.every((round) =>
                    readNativeRefinementSnapshot(round.baselineSnapshotId, round.baselineImageSha256))) {

                const snapshotId = saveNativeRefinementSnapshot(sampleBytes)
                if (snapshotId && readNativeRefinementSnapshot(snapshotId, evidence.imageSha256)) {
                  reviewedSnapshotId = snapshotId
                  history = [...history, {
                    feedbackToolCallId: call.toolCallId, feedback, feedbackRevision: revision,
                    reviewedRevision: sampleRevision, reviewedImageSha256: evidence.imageSha256,
                    baselineRevision: nextRefinement.revision,
                    baselineSnapshotId: nextRefinement.baselineSnapshotId,
                    baselineImageSha256: nextRefinement.imageSha256,
                    findings: nextRefinement.findings, attempts, disposition: minorUnresolved ? 'unresolved' : 'improved',
                  }]

                  const proposed = [
                    ...(minorUnresolved ? nextRefinement.findings : []),
                    ...(feedback === '继续调整' ? minorIssues.slice(0, 3) : []),
                  ]
                  const seen = new Set<string>()
                  const findings = proposed.filter((finding) => {
                    const key = JSON.stringify(finding)
                    if (seen.has(key)) return false
                    seen.add(key)
                    return true
                  })
                  nextRefinement = findings.length ? {
                    revision: sampleRevision, imageSha256: evidence.imageSha256, baselineSnapshotId: snapshotId,
                    findings, unchangedReviews: 0, attempts: [], previousRounds: history,
                  } : undefined
                }
              }
            }
            const existingFeedback = current.feedbackRequest
            const preserveFeedbackBaseline = existingFeedback?.baselineSnapshotId &&
              !readNativeRefinementSnapshot(existingFeedback.baselineSnapshotId, existingFeedback.reviewedImageSha256)
            const { minorRefinement: _previousRefinement, ...withoutRefinement } = current
            store.put('native-samples', call.runId, { ...withoutRefinement, state: 'feedback', feedbackRevision: revision,
              feedbackReviewToolCallId: call.toolCallId,
              feedbackRefinementHash: sha(JSON.stringify(nextRefinement ?? null)),
              feedbackRequest: preserveFeedbackBaseline ? { ...existingFeedback, text: feedback,
                specific: Boolean(feedback && feedback !== '继续调整') } : { text: feedback, reviewedRevision: sampleRevision,
                ...(sampleImageSha256 ? { reviewedImageSha256: sampleImageSha256 } : {}),
                ...(reviewedSnapshotId ? { baselineSnapshotId: reviewedSnapshotId } : {}),
                specific: Boolean(feedback && feedback !== '继续调整') },
              ...(history.length ? { refinementHistory: history } : {}),
              ...(nextRefinement ? { minorRefinement: nextRefinement } : {}) })
            return { state: 'feedback', sampleId: current.sampleId, revision, feedback }
          }
          if ((current.minorRefinement?.previousRounds ?? current.refinementHistory ?? []).some((round) =>
            !readNativeRefinementSnapshot(round.baselineSnapshotId, round.baselineImageSha256)))
            fail('QA_STALE', 'A historical refinement baseline is no longer available')
          if (current.feedbackRequest?.baselineSnapshotId &&
              !readNativeRefinementSnapshot(current.feedbackRequest.baselineSnapshotId,
                current.feedbackRequest.reviewedImageSha256))
            fail('QA_STALE', 'The reviewed feedback baseline is no longer available')
          if (current.minorRefinement &&
              !readNativeRefinementSnapshot(current.minorRefinement.baselineSnapshotId,
                current.minorRefinement.imageSha256))
            fail('QA_STALE', 'The sample refinement baseline is no longer available')

          assertSampleCurrent()
          if (!hasSample()) fail('SAMPLE_REQUIRED', 'The visible editable sample is no longer available')
          let reference: NativeSampleApprovalWithReference['reference']
          if (sampleBytes && approvalBase) {
            const snapshotId = randomUUID()
            try {
              mkdirSync(artifacts, { recursive: true })
              writeFileSync(join(artifacts, `native-sample-${snapshotId}.png`), sampleBytes, { flag: 'wx', mode: 0o600 })
              reference = { snapshotId, sha256: sha(sampleBytes), slideId: sampleSlideId,
                planHash: plan.planHash, ledgerHash: plan.ledgerHash }
            } catch {
              if (sampleReferenceRequired)
                return { state: 'needs-refinement', sampleId: current.sampleId, revision,
                  visualReview: sampleVisual, reason: 'sample-reference-unavailable',
              constraint: 'Sample reference storage failed' }
            }
          }
          store.put('native-samples', call.runId, { ...current, state: 'approved', approvedRevision: revision,
            ...(minorUnresolved && current.minorRefinement ? { minorRefinement: {
              ...current.minorRefinement, disposition: 'accepted-unimproved' } } : {}),
            approvedToolCallId: call.toolCallId, approvedPlanId: current.planId })
          if (approvalBase) {
            const approval: NativeSampleApprovalWithReference = { ...approvalBase, toolName: 'ppt_review_native_sample',
              sampleId: current.sampleId, planId: current.planId, workspaceId: current.workspaceId,
              approvedRevision: revision,
              ...(minorUnresolved ? { refinementStatus: 'accepted-unimproved' as const }
                : minorComparison?.status === 'improved' ? { refinementStatus: 'improved' as const } : {}),
              ...(reference ? { reference } : {}) }
            options.ledger.putControl(PRESENTATION_NATIVE_SAMPLE_APPROVALS, `${call.runId}:${call.toolCallId}`, approval)
          }
          return { state: 'approved', sampleId: current.sampleId, planId: current.planId, revision, visualReview: sampleVisual,
            ...(minorUnresolved ? { refinementStatus: 'accepted-unimproved' } :
              minorComparison?.status === 'improved' ? { refinementStatus: 'improved' } : {}),
            sampleReferenceCaptured: Boolean(reference),
          }
        },
      }

      const captureAnnotatedPageTool: RuntimeToolDefinition = {
        name: 'slides_capture_annotated_page',
        description:
          'Render a presentation slide to a high-clarity PNG with colored bounding boxes, numbered badges (#1, #2, ...) and optional pt coordinate grid, then save it and return its imagePath and element annotation table (id, type, boxPt, textSummary). Call read_image on imagePath to visually inspect the page and locate elements directly without writing any rendering/annotation scripts.',
        effect: 'read',
        inputSchema: {
          type: 'object',
          additionalProperties: false,
          properties: {
            slideIndex: {
              type: 'integer',
              minimum: 0,
              description: '0-based slide index in the live presentation (defaults to the focused slide or 0).',
            },
            draftId: {
              type: 'string',
              minLength: 1,
              maxLength: 128,
              description: 'Optional unpublished Scene draft ID to capture instead of the live session.',
            },
            slideId: {
              type: 'string',
              minLength: 1,
              maxLength: 128,
              description: 'Required when draftId is given: the stable slide ID in the draft.',
            },
            showGrid: {
              type: 'boolean',
              description: 'Overlay pt coordinate grid and edge rulers (default true).',
            },
            showBoxes: {
              type: 'boolean',
              description: 'Overlay colored element bounding boxes and #N badges (default true).',
            },
            includeDecorations: {
              type: 'boolean',
              description: 'Include master/layout decoration nodes in annotations (default false).',
            },
          },
        },
        async execute(input, call) {
          active(call.runId)
          const showGrid = input.showGrid !== false
          const showBoxes = input.showBoxes !== false
          const includeDecorations = input.includeDecorations === true
          let targetSession = options.resolveCurrentTarget?.(call.scope)?.session
          if (!targetSession) {
            const existingTargets = targetByRun.get(call.runId)
            targetSession = existingTargets ? [...existingTargets.values()][0]?.session : undefined
          }
          if (!targetSession) {
            fail('HOST_UNAVAILABLE', '当前没有已打开的幻灯片会话，无法生成页面视觉标注截图')
          }

          let renderSlide: ReturnType<typeof rebuildSlide> | undefined
          let resolvedSlideIndex: number
          let resolvedSlideId: string

          if (typeof input.draftId === 'string') {
            if (typeof input.slideId !== 'string' || !input.slideId.trim()) {
              fail('INVALID_ARGUMENT', '传入 draftId 时必须同时提供 slideId')
            }
            const draft = store.get<PresentationDraft>('drafts', input.draftId)
            if (!draft || draft.rootTaskId !== call.runId) {
              fail('UNKNOWN_RESOURCE', `草稿 ${input.draftId} 不存在或不属于当前任务`)
            }
            const native = resource(call.runId, draft.draftId)
            const opened = await openPptx(native.bytes)
            const idx = native.record.slideIds.indexOf(input.slideId)
            if (idx < 0 || !opened.deck.slides[idx]) {
              fail('DATA_INVALID', `草稿中不存在页面 ${input.slideId}`)
            }
            const slide = materializeSlide(opened, idx)
            if (!slide) {
              fail('DATA_INVALID', `无法物化草稿页面 ${input.slideId}`)
            }
            resolvedSlideIndex = idx
            resolvedSlideId = input.slideId
            renderSlide = buildRenderSlide(slide, opened.deck.size, {
              fitWidthPx: Math.max(960, targetSession.fitWidthPx || 1280),
              metrics: getFontMetrics(),
              slideNo: idx + 1,
              defaultEaLang: 'sc',
            })
          } else {
            const attention = options.readAttention?.(call.scope, call.runId)
            const count = targetSession.opened.deck.slides.length
            const index =
              typeof input.slideIndex === 'number'
                ? input.slideIndex
                : (attention?.slideIndex ?? 0)
            if (!Number.isSafeInteger(index) || index < 0 || index >= count) {
              fail('INVALID_ARGUMENT', `slideIndex 越界（共 ${count} 页，收到 ${String(index)}）`)
            }
            resolvedSlideIndex = index
            resolvedSlideId = slideDurableId(targetSession.opened.deck.slides[index]!)
            renderSlide = rebuildSlide(targetSession, index)
          }

          if (!renderSlide) {
            fail('HOST_UNAVAILABLE', '无法构建当前幻灯片的渲染树')
          }
          const wcId = attachedIds(targetSession).find((id) => {
            const candidate = webContents.fromId(id)
            return candidate && !candidate.isDestroyed()
          })
          const wc = wcId !== undefined ? webContents.fromId(wcId) : undefined
          if (!wc || wc.isDestroyed()) {
            fail('HOST_UNAVAILABLE', '当前幻灯片渲染窗口不可用，无法执行页面标注截图')
          }

          const captured = await captureAnnotatedSlideViaWebContents(
            wc,
            renderSlide,
            { showGrid, showBoxes, includeDecorations, pixelRatio: 1.5 },
            call.signal,
          )
          const captureDir = join(artifacts, '_page_captures')
          mkdirSync(captureDir, { recursive: true })
          const fileName = `${call.runId}-s${resolvedSlideIndex + 1}-${randomUUID().slice(0, 8)}.png`
          const imagePath = join(captureDir, fileName)
          writeFileSync(imagePath, Buffer.from(captured.pngBase64, 'base64'))

          return {
            imagePath,
            slideIndex: resolvedSlideIndex,
            slideId: resolvedSlideId,
            widthPx: captured.widthPx,
            heightPx: captured.heightPx,
            canvasPt: captured.canvasPt,
            elementCount: captured.annotations.length,
            annotations: captured.annotations,
            usageTip:
              '请直接调用 read_image({ file_path: imagePath }) 查看带元素边框、#编号角标与 pt 坐标网格的标注截图，并结合上方 annotations 中的 id 与 boxPt 精准修改，无需手写任何渲染或标注代码。',
          }
        },
      }
      const sceneSession = (context: RuntimeToolContext): PresentationContext => {
        const source = sourceFor(context.runId)
        const binding = source.source.targetBinding ?? source.source.binding
        if (context.signal.aborted || !samePresentationScope(source.scope, context.scope) ||
            context.scope.documentId !== binding.documentId || context.workspaceId !== binding.workspaceId ||
            context.documentKind !== binding.kind || !context.sessionId || !context.rootSessionId ||
            (context.actor === 'root-coordinator' && context.sessionId !== context.rootSessionId) ||
            (context.actor === 'subagent' && context.sessionId === context.rootSessionId) ||
            !['root-coordinator', 'subagent'].includes(context.actor))
          fail('CAPABILITY_DENIED', 'Scene binding requires the authorized presentation session')
        active(context.runId)
        return {
          taskId: context.actor === 'root-coordinator' ? context.runId : context.sessionId,
          rootTaskId: context.runId, runId: context.runId, actor: context.actor,
          authorizationBindingId: `${binding.workspaceId}:${binding.hostEpoch}`,
          operationKey: presentationOperationKey(context),
        }
      }
      const requireCoordinator = (context: RuntimeToolContext) => {
        if (context.actor !== 'root-coordinator' || !context.sessionId || context.sessionId !== context.rootSessionId)
          fail('CAPABILITY_DENIED', 'This tool requires the root presentation coordinator')
      }
      const planField = { type: 'string', minLength: 1, maxLength: 128 }
      const exactToolInput = (input: Record<string, unknown>, fields: string[]) => {
        if (typeof input.planId !== 'string' || Object.keys(input).some((key) => !fields.includes(key)))
          fail('INVALID_ARGUMENT', 'A registered planId and only supported fields are required')
        return input.planId
      }
      const nativePageContext = (plan: RegisteredPresentationPlan) => {
        const value = object(plan.plan)
        const design = value.designSpec as PresentationDesignSpec | undefined
        return {
          canvas: value.canvas as Scene['canvas'],
          tokens: resolveNativeSceneTokens(design?.stylePreset ?? resolveDefaultDesignSpec('', String(value.title ?? '')).stylePreset).tokens,
          ledger: plan.ledger as unknown as TrustedLedger,
        }
      }
      const checkStandalone = (slide: SceneSlide, context: StandaloneSceneSlideContext) => {
        if (!Array.isArray(slide.elements) || slide.elements.some((el) =>
          !el || typeof el.id !== 'string' || typeof el.type !== 'string' || !el.box ||
          ![el.box.x, el.box.y, el.box.width, el.box.height].every(Number.isFinite)))
          fail('INVALID_ARGUMENT', 'Provide valid SceneSlide elements and numeric boxes')
        let result: ReturnType<typeof validateStandaloneSceneSlide>
        try { result = validateStandaloneSceneSlide(slide, context) }
        catch (error) { fail('INVALID_ARGUMENT', `Invalid SceneSlide: ${String(error)}`) }
        if (!result.valid)
          fail('INVALID_ARGUMENT', result.issues.map((issue) =>
            `${issue.code} / ${issue.elementId}: ${issue.message}`).join('; '))
        if (!slide.elements.length) fail('INVALID_ARGUMENT', 'A SceneSlide must contain a visible element')
      }
      const reviewOutlineTool: RuntimeToolDefinition = {
        name: 'ppt_review_outline', effect: 'write',
        description: 'Optionally freeze a registered outline or record revision feedback.',
        inputSchema: { type: 'object', properties: { planId: planField,
          decision: { type: 'string', enum: ['approve', 'revise'] }, feedback: { type: 'string' },
        }, required: ['planId'], additionalProperties: false },
        async execute(input, context) {
          requireCoordinator(context)
          const pctx = sceneSession(context)
          const planId = exactToolInput(input, ['planId', 'decision', 'feedback'])
          const plan = runtime!.lifecycle.getPlan(pctx, planId)
          const decision = input.decision ?? 'approve'
          if ((decision !== 'approve' && decision !== 'revise') ||
              ('feedback' in input && typeof input.feedback !== 'string'))
            fail('INVALID_ARGUMENT', 'Supply a valid outline review decision and feedback')
          const previous = store.get<{ outlineVersion: number }>('outline-reviews', context.runId)
          const version = previous?.outlineVersion ?? 0
          if (decision === 'revise') {
            const feedback = typeof input.feedback === 'string' ? input.feedback.trim() : ''
            if (!feedback) fail('INVALID_ARGUMENT', 'Revision feedback must not be empty')
            const result = { state: 'revision-requested', planId, feedback }
            store.put('outline-reviews', context.runId, { ...result, planHash: plan.planHash, outlineVersion: version })
            return result
          }
          const result = { state: 'approved', planId, planHash: plan.planHash, outlineVersion: version + 1 }
          store.put('outline-reviews', `${context.runId}:${result.outlineVersion}`, result)
          store.put('outline-reviews', context.runId, result)
          return result
        },
      }
      type PageOwner = { sessionId: string; rootSessionId: string; slideIds: string[] }
      type StagedPage = { slide: SceneSlide; owner: string; revision?: number }
      const stageScenePageTool: RuntimeToolDefinition = {
        name: 'ppt_stage_scene_page', effect: 'write', childAccess: 'page-proposal',
        description: 'Stage a native SceneSlide with planId, slideId and slide. Optional delegation: root can bind named active teammates in one call {planId, assignments:[{target,slideIds}]}. Send independent briefs concurrently once bound. Workers can stage only their bound pages. To revise your own staged page pass its returned pageRevision as expectedPageRevision. No live edits.',
        inputSchema: { type: 'object', properties: { planId: planField, slideId: { type: 'string' },
          slide: { type: 'object', additionalProperties: true }, assignedSlideIds: { type: 'array', items: { type: 'string' } },
          workerSlideId: { type: 'string' },
          expectedPageRevision: { type: 'integer', minimum: 0 },
          assignments: { type: 'array', minItems: 1, maxItems: 16, items: {
            type: 'object', properties: { target: planField, slideIds: { type: 'array', minItems: 1, maxItems: 200, items: planField } },
            required: ['target', 'slideIds'], additionalProperties: false,
          } },
        }, required: ['planId'], additionalProperties: false },
        async execute(input, context) {
          const pctx = sceneSession(context)
          const assigning = 'assignments' in input
          const planId = exactToolInput(input, assigning ? ['planId', 'assignments'] :
            ['planId', 'slideId', 'slide', 'assignedSlideIds', 'workerSlideId', 'expectedPageRevision'])
          if (sourceFor(context.runId).mode !== 'native') fail('CAPABILITY_DENIED', 'Scene pages require the native route')
          const plan = runtime!.lifecycle.getPlan(pctx, planId)
          const key = `${context.runId}:${planId}`
          if (assigning) {
            requireCoordinator(context)
            if (!Array.isArray(input.assignments) || !input.assignments.length || input.assignments.length > 16)
              fail('INVALID_ARGUMENT', 'Supply 1..16 named teammate assignments')
            const requested = new Set<string>()
            const jobs = input.assignments.map((raw: unknown) => {
              const spec = object(raw)
              exact(spec, ['target', 'slideIds'])
              if (typeof spec.target !== 'string' || !spec.target.trim() || spec.target.length > 128 ||
                  !Array.isArray(spec.slideIds) || !spec.slideIds.length || spec.slideIds.length > plan.orderedSlideIds.length)
                fail('INVALID_ARGUMENT', 'Each teammate needs a target name and planned pages')
              for (const id of spec.slideIds) {
                if (!plan.orderedSlideIds.includes(id) || requested.has(id))
                  fail('INVALID_ARGUMENT', 'Assign each planned slide at most once per batch')
                requested.add(id)
              }
              return { target: spec.target as string, slideIds: spec.slideIds as string[] }
            })
            const workers = await Promise.all(jobs.map(job => context.resolveActiveChild(job.target)))
            // Re-read only after the asynchronous roster lookup. The entire
            // conflict check and commit below is synchronous and all-or-none.
            sceneSession(context)
            const scopes = store.get<PageOwner[]>('staged-scene-page-scopes', key) ?? []
            const pages = store.get<StagedPage[]>('staged-scene-pages', key) ?? []
            const assignments = jobs.map(({ target, slideIds }, index) => {
              const sessionId = workers[index]
              if (!sessionId || !context.isActiveChild(sessionId))
                fail('CAPABILITY_DENIED', 'Use a unique active teammate name from list_agents')
              for (const id of slideIds) {
                const prior = scopes.find(scope => scope.slideIds.includes(id))
                const staged = pages.find(page => page.slide.id === id)
                if ((staged && staged.owner !== sessionId) ||
                    (prior && prior.sessionId !== sessionId && context.isActiveChild(prior.sessionId)))
                  fail('CAPABILITY_DENIED', 'A requested page already belongs to another session')
                if (prior) prior.slideIds = prior.slideIds.filter(page => page !== id)
              }
              scopes.push({ sessionId, rootSessionId: context.rootSessionId, slideIds: [...slideIds] })
              return { target, childSessionId: sessionId, slideIds }
            })
            store.put('staged-scene-page-scopes', key, scopes.filter(scope => scope.slideIds.length))
            return { status: 'assigned', planId, assignments }
          }
          const { slideId, assignedSlideIds, workerSlideId } = input
          const assigned = Array.isArray(assignedSlideIds) && assignedSlideIds.every((id) => typeof id === 'string')
            ? assignedSlideIds as string[] : undefined
          if ((assignedSlideIds !== undefined && (!assigned || typeof slideId !== 'string' || !assigned.includes(slideId))) ||
              (workerSlideId !== undefined && (typeof workerSlideId !== 'string' || workerSlideId !== slideId)))
            fail('CAPABILITY_DENIED', 'The target slide is outside the worker assignment')
          if (typeof slideId !== 'string' || !plan.orderedSlideIds.includes(slideId) ||
              !input.slide || typeof input.slide !== 'object' || Array.isArray(input.slide) ||
              (input.slide as Partial<SceneSlide>).id !== slideId)
            fail('INVALID_ARGUMENT', 'SceneSlide.id and slideId must match a planned page')
          const scopes = store.get<PageOwner[]>('staged-scene-page-scopes', key) ?? []
          const owner = scopes.find(scope => scope.slideIds.includes(slideId))
          if (context.actor === 'subagent') {
            const authorized = scopes.filter(scope => scope.sessionId === context.sessionId && scope.rootSessionId === context.rootSessionId)
            if (!context.isActiveChild(context.sessionId) || !owner || !authorized.includes(owner) ||
                assigned?.some(id => !authorized.some(scope => scope.slideIds.includes(id))))
              fail('CAPABILITY_DENIED', 'The coordinator must bind this teammate to the planned page first')
          } else if (owner && context.isActiveChild(owner.sessionId)) {
            fail('CAPABILITY_DENIED', 'A teammate is responsible for this page')
          }
          const pages = store.get<StagedPage[]>('staged-scene-pages', key) ?? []
          const existing = pages.find((page) => page.slide.id === slideId)
          if (existing && existing.owner !== context.sessionId)
            fail('CAPABILITY_DENIED', 'This page was staged by another presentation session')
          const revision = existing ? existing.revision ?? 1 : 0
          const reused = !!existing && isDeepStrictEqual(existing.slide, input.slide)
          if (!reused && (input.expectedPageRevision ?? 0) !== revision)
            fail('REVISION_CONFLICT', `Page ${slideId} is at revision ${revision}. Supply expectedPageRevision for an intentional revision.`)
          const slide = input.slide as SceneSlide
          const pageRevision = reused ? revision : revision + 1
          if (!reused) {
            const { canvas, tokens, ledger } = nativePageContext(plan)
            checkStandalone(slide, { canvas, tokens, requirements: ledger.requirements.filter((req) => req.slideId === slideId) })
            const page = { slide, owner: context.sessionId, revision: pageRevision }
            if (existing) Object.assign(existing, page)
            else pages.push(page)
            store.put('staged-scene-pages', key, pages)
          }
          const staged = new Set(pages.map((page) => page.slide.id))
          return { status: 'staged', planId, slideId, pageRevision, reused,
            stagedSlideIds: plan.orderedSlideIds.filter((id) => staged.has(id)),
            remainingSlideIds: plan.orderedSlideIds.filter((id) => !staged.has(id)) }
        },
      }
      const assembleScenePagesTool: RuntimeToolDefinition = {
        name: 'ppt_assemble_scene_pages', effect: 'write',
        description: 'Root only. Assemble staged native pages in plan order. The host supplies verified claims, datasets and planned original assets. Only pass extra assets when needed. Compile the returned sceneResourceId without resending pages.',
        inputSchema: { type: 'object', properties: { planId: planField, draftId: { type: 'string' },
          title: { type: 'string' }, tokens: { type: 'object', additionalProperties: true }, datasets: { type: 'array', items: { type: 'object', additionalProperties: true } }, assets: { type: 'array', items: { type: 'object', additionalProperties: true } },
        }, required: ['planId'], additionalProperties: false },
        async execute(input, context) {
          requireCoordinator(context)
          const pctx = sceneSession(context)
          const planId = exactToolInput(input, ['planId', 'draftId', 'title', 'tokens', 'datasets', 'assets'])
          if (sourceFor(context.runId).mode !== 'native') fail('CAPABILITY_DENIED', 'Scene pages require the native route')
          if (['draftId', 'title'].some((field) => field in input && typeof input[field] !== 'string') ||
              ('tokens' in input && (!input.tokens || typeof input.tokens !== 'object' || Array.isArray(input.tokens))) ||
              ['assets', 'datasets'].some((field) => field in input && !Array.isArray(input[field])))
            fail('INVALID_ARGUMENT', 'Invalid Scene assembly options')
          const plan = runtime!.lifecycle.getPlan(pctx, planId)
          const { canvas, tokens, ledger } = nativePageContext(plan)
          const drafts = runtime!.lifecycle.listActiveDrafts(pctx)
          if (input.draftId === undefined && drafts.length > 1)
            fail('DRAFT_REQUIRED', 'Specify draftId when multiple drafts are active')
          const draft = typeof input.draftId === 'string' ? runtime!.lifecycle.getDraft(pctx, input.draftId) : drafts[0]
          if (draft && (draft.state === 'cancelled' || draft.planId !== planId || draft.plan.planHash !== plan.planHash ||
              draft.plan.ledgerHash !== plan.ledgerHash))
            fail('INVALID_ARGUMENT', 'The selected active draft must use the same verified plan')
          if (ledger.ledgerId !== plan.ledgerId || ledger.revision !== plan.ledgerRevision || ledgerHash(ledger) !== plan.ledgerHash)
            fail('RESOURCE_CORRUPT', 'The verified plan ledger has changed')
          const key = `${context.runId}:${planId}`
          const pages = store.get<{ slide: SceneSlide }[]>('staged-scene-pages', key) ?? []
          const ledgerRef = { id: plan.ledgerId, revision: plan.ledgerRevision, sha256: plan.ledgerHash }
          const finalTokens = { ...tokens, ...(input.tokens as Partial<Scene['tokens']> | undefined) }
          if (!Array.isArray(finalTokens.fallbackFonts)) fail('INVALID_ARGUMENT', 'tokens.fallbackFonts must be an array')
          const assets = new Map(((object(plan.plan).assets ?? []) as SceneAsset[]).map(asset => [asset.id, asset]))
          for (const asset of (input.assets ?? []) as SceneAsset[]) {
            if (!asset || typeof asset.id !== 'string') fail('INVALID_ARGUMENT', 'An asset ID is required')
            const prior = assets.get(asset.id)
            if (prior && !isDeepStrictEqual(prior, asset))
              fail('SOURCE_UNVERIFIED', 'An asset cannot replace the verified original')
            assets.set(asset.id, asset)
          }
          const result = assembleSceneFromPageSlides({ canvas, tokens: finalTokens, ledgerRef,
            title: String(input.title ?? object(plan.plan).title ?? planId),
            sources: ledger.sources, claims: ledger.claims, datasets: ledger.datasets,
            assets: [...assets.values()], orderedSlideIds: plan.orderedSlideIds,
            pageSlides: pages.map(({ slide }) => slide) })
          if (!result.valid) {
            const { missingSlideIds, duplicateSlideIds, unexpectedSlideIds } = result
            fail('INVALID_ARGUMENT', `Cannot assemble Scene: ${JSON.stringify({ missingSlideIds, duplicateSlideIds, unexpectedSlideIds })}`)
          }
          const bound = bindRequiredSceneText(bindSceneSourceAliases(result.scene, ledger), ledger)
          for (const slide of bound.content.slides)
            checkStandalone(slide, { canvas, tokens: finalTokens, requirements: ledger.requirements.filter((req) => req.slideId === slide.id) })
          let scene: Scene
          try { scene = parseScene(bound.content, ledger) }
          catch (error) { fail('INVALID_ARGUMENT', `Invalid assembled Scene: ${String(error)}`) }
          const resource = await runtime!.lifecycle.putJson(pctx, 'scene', scene as unknown as PresentationJson)
          return { sceneResourceId: resource.resourceId, planId, slideCount: scene.slides.length,
            orderedSlideIds: plan.orderedSlideIds, ...(draft ? { draftId: draft.draftId, sceneBinding: {
              draftId: draft.draftId, planId, ledgerId: plan.ledgerId, ledgerRevision: plan.ledgerRevision,
              ledgerHash: plan.ledgerHash, hostBoundFields: ['ledgerRef', 'sources', 'claims', 'datasets'],
              requiredElements: describeRequiredElements(ledger, 160), textCorrections: bound.corrections,
            } } : {}) }
        },
      }
      const descriptions: Record<string, string> = {
        image_generate: 'Generate a budgeted image asset or a page mockup for a registered plan. Mockups require image guidance and a planned slideId.',
        image_describe: 'Analyze a task image. Visual transcriptions are not verified data.',
        ppt_register_plan: 'Bind a proposal to verified sources. Combine independent authorized reads and imports in parallel as useful. Reference exact excerpt sourceIds in claims and select datasetIds and assetIds both at plan level and on their pages. Optional pageReferences:true enables supported page mockups.',
        ppt_create_draft: 'Create an isolated native draft from a registered plan. Reusing a reviewed preview requires its approved revision.',
        ppt_validate_scene: 'Validate a Scene against its trusted plan and ledger.',
        ppt_measure_layout: 'Measure a Scene or an uncommitted patch candidate against the specified draft. Measurement is not a QA attestation.',
        ppt_compile_scene: 'Compile selected planned pages from a Scene at the expected draft revision.',
        ppt_render: 'Render draft pages at the specified revision and report actual check results.',
        ppt_check: 'Issue a page or deck attestation for the specified revision. Status indicates whether required checks passed.',
        ppt_patch_scene: 'Replace only named pages at the expected draft revision. A patch contains complete replacement pages.',
        ppt_publish_draft: 'Publish through the live authority. New previews require a validation receipt, modifications require a finalize receipt. Publication does not save a file.',
        ppt_finalize: 'Mark a draft revision ready with a current passing whole-deck attestation.',
        office_save: 'Save an authorized revision to its bound destination and return the save receipt. Drafts require current verification.',
      }
      return [...runtime.tools, ...(options.projectDirectory ? [cropTool, imageFileTool, wordFigureTool, wordTableTool, datasetTool, bindResearch] : []), contractTool, captureAnnotatedPageTool, reviewOutlineTool, stageScenePageTool, assembleScenePagesTool, ...(image2pptWorkflow?.tools() ?? []), ...(options.requireCreationReview
        ? [imagePreviewTool, reviewImagePreviewTool, prepareNativeSampleTool, reviewNativeSampleTool]
        : [])].map((tool) => ({
        ...tool,
        ...(descriptions[tool.name] ? { description: descriptions[tool.name] } : {}),
        ...((tool.name === 'office_read' || tool.name === 'office_find') ? {
          description: `${tool.description} Use the stable alias "request" for this task's human instruction or "source" for its admitted document. The host resolves the alias to the actual resource identity.`,
        } : {}),
        ...(tool.name === 'office_save' && currentNative
          ? {
              description:
                'Use {} for a direct save of the current presentation. For a published draft provide its authorized destination, workspace and revision. Returns a save receipt.',
              inputSchema: {
                ...tool.inputSchema,
                required: [],
              },
            }
          : {}),
        ...(tool.name === 'office_get_context' || tool.name === 'models_capabilities'
          ? {
              description: `${tool.description} Omit workspaceId or use 'current' for the fixed workspace bound to this task, independent of the selected UI tab. Any other value must be an actual authorized workspace ID returned by the host.`,
              inputSchema: {
                ...tool.inputSchema,
                properties: {
                  ...(tool.inputSchema.properties as Record<string, unknown>),
                  workspaceId: {
                    ...(tool.inputSchema.properties as Record<string, Record<string, unknown>>)
                      .workspaceId,
                    description:
                      "Omit or use 'current' for this task's bound workspace; otherwise use an exact authorized workspace ID returned by the host.",
                  },
                },
                required: Array.isArray(tool.inputSchema.required)
                  ? tool.inputSchema.required.filter((name) => name !== 'workspaceId')
                  : [],
              },
            }
          : {}),
        async execute(input, context) {
          if (tool.name === 'ppt_get_contract' || tool.name === 'slides_capture_annotated_page') {
            return tool.execute(input, context)
          }
          const previousScope = taskScopes.get(context.runId)
          if (previousScope && !samePresentationScope(previousScope, context.scope))
            fail('CAPABILITY_DENIED', 'Presentation run scope changed')
          if (!previousScope) taskScopes.set(context.runId, { ...context.scope })
          runIds.add(context.runId)
          savePolicy.assertTask(context)
          if (tool.name === 'office_save' && requestsSampleApproval(options.ledger.getInput(context.scope, context.runId).prompt)
              && !store.get<NativeSampleRecord>('native-samples', context.runId)?.approvedRevision
              && !store.get<ImagePreviewRecord>('image-previews', context.runId)?.approvedRevision)
            fail('USER_REVIEW_REQUIRED', 'The requested sample approval is missing')
          const signalKey = `${context.runId}:${presentationOperationKey(context)}`
          let release: (() => void) | undefined
          toolSignals.set(signalKey, context.signal)
          try {
            // Serialize operations sharing a draft revision or save destination, regardless
            // of their order. A concurrent save must see the outcome of draft creation.
            if (revisionBoundTools.has(tool.name) || (tool.name === 'draft_put_json' && input.kind === 'scene')) {
              release = await acquireRevisionLock(context.runId, context.signal)
              active(context.runId)
            }
            if (tool.name === 'office_save' && savePolicy.read(context).mode !== 'pipeline-required')
              return await tool.execute(input, context)
            if (typeof input.draftId === 'string') {
              const draft = store.get<PresentationDraft>('drafts', input.draftId)
              if (draft?.rootTaskId === context.runId)
                operationNativeRefs.set(signalKey, draft.nativeRef)
            }
            await sourceRecord(context)
            const presentationSource = sourceFor(context.runId)
            const reviewRequired = requestsSampleApproval(presentationSource.prompt) ||
              Boolean(store.get(presentationSource.mode === 'image-guided' ? 'image-previews' : 'native-samples', context.runId))
            if (tool.name === 'ppt_create_draft') {
              if (typeof input.planId === 'string' &&
                  store.get<RegisteredPresentationPlan>('plans', input.planId)?.rootTaskId !== context.runId)
                fail('UNKNOWN_RESOURCE', 'Call ppt_register_plan first and use its actual planId; placeholder plan IDs are not allowed')
            }
            const chosenTemplate = context.options?.researchPresentation?.templatePath
            const structuredResearch = context.options?.researchPresentation !== undefined
            if ((tool.name === 'ppt_register_plan' || tool.name === 'ppt_create_draft') && structuredResearch &&
                input.templatePath !== undefined && input.templatePath !== chosenTemplate)
              fail('CAPABILITY_DENIED', 'Use only the template selected in the current workspace')
            const templatePath = structuredResearch ? chosenTemplate : input.templatePath
            if ((tool.name === 'ppt_register_plan' || tool.name === 'ppt_create_draft') && templatePath !== undefined) {
              if (presentationSource.mode !== 'native' || input.mode === 'modify')
                fail('CAPABILITY_DENIED', 'A lab template applies only to a new native presentation')
              const selected = await readResearchFile(() => options.projectDirectory?.(context.scope), templatePath, '.pptx')
              const hash = sha(selected.bytes)
              const launchHash = context.options?.researchPresentation?.templateSha256
              if (launchHash && hash !== launchHash)
                fail('REVISION_CONFLICT', 'The selected lab template changed after launch')
              const prior = store.get<LabTemplate>('lab-templates', context.runId)
              if (prior && (prior.sha256 !== hash || prior.sourcePath !== selected.sourcePath)) fail('REVISION_CONFLICT', 'A different template was already selected for this run')
              if (!prior) {
                const opened = await openPptx(selected.bytes)
                selected.verify()
                active(context.runId)
                if (!opened.deck.slides.length || context.signal.aborted) fail('PRECONDITION_REQUIRED', 'A template with an example slide is required')
                if (tool.name === 'ppt_create_draft' && typeof input.planId === 'string') {
                  const registered = store.get<RegisteredPresentationPlan>('plans', input.planId)
                  const canvas = registered && object(object(registered.plan).canvas)
                  if (!canvas || Math.abs(Number(canvas.width) - opened.deck.size.cx / 12700) > 0.01 ||
                      Math.abs(Number(canvas.height) - opened.deck.size.cy / 12700) > 0.01)
                    fail('PRECONDITION_REQUIRED', 'Register a plan with templatePath so its canvas matches the lab template')
                }
                const artifact = join(artifacts, randomUUID() + '.template.pptx')
                writeFileSync(artifact, selected.bytes, { flag: 'wx', mode: 0o600 })
                store.put<LabTemplate>('lab-templates', context.runId, { artifact, sha256: hash, sourcePath: selected.sourcePath,
                  widthPt: opened.deck.size.cx / 12700, heightPt: opened.deck.size.cy / 12700 })
              }
            }
            if (tool.name === 'ppt_create_draft' && input.mode === 'new' && presentationSource.mode === 'image-guided' && reviewRequired) {
              const preview = store.get<ImagePreviewRecord>('image-previews', context.runId)
              if (!preview || preview.state !== 'approved' || preview.planId !== input.planId || !preview.approvedRevision)
                fail('USER_REVIEW_REQUIRED', 'Show all image pages and obtain the user\'s confirmation before creating the editable draft')
              const live = targetFor(context.runId, preview.workspaceId)
              if (slidesAuthorityRevision(live.session) !== preview.approvedRevision)
                fail('REVISION_CONFLICT', 'The accepted preview changed before editable draft creation')
            }
            if (tool.name === 'ppt_create_draft' && input.mode === 'new' && presentationSource.mode === 'native' && reviewRequired) {
              const sample = store.get<NativeSampleRecord>('native-samples', context.runId)
              const requestedPlanId = String(input.planId)
              const template = store.get<LabTemplate>('lab-templates', context.runId)
              if (!sample || sample.state !== 'approved' || !sample.approvedRevision ||
                  sample.templateSha256 !== template?.sha256 || (template && sample.templatePageIndex === undefined))
                fail('USER_REVIEW_REQUIRED', `A current sample approval is required for planId=${requestedPlanId}`)
              const progress = sampleDraftProgress(context.runId, sample, requestedPlanId)
              if (progress.state === 'conflict') fail(progress.code, progress.detail)
              if (progress.state !== 'current' &&
                  slidesAuthorityRevision(targetFor(context.runId, sample.workspaceId).session) !== sample.approvedRevision)
                fail('REVISION_CONFLICT', 'The approved sample revision changed')
              if (sample.planId !== requestedPlanId) {
                if (!sampleApprovalCarries(context.runId, sample.planId, requestedPlanId))
                  fail('USER_REVIEW_REQUIRED', 'The approved sample does not match this plan')
                store.put('native-samples', context.runId, {
                  ...sample, planId: requestedPlanId, carriedFromPlanId: sample.carriedFromPlanId ?? sample.planId,
                })
              }
            }
            if (tool.name === 'ppt_register_plan' && typeof input.proposalResourceId === 'string') {
              const source = sourceFor(context.runId)
              const binding = source.source.targetBinding ?? source.source.binding
              const planContext: PresentationContext = {
                taskId: context.runId,
                rootTaskId: context.runId,
                runId: context.runId,
                actor: 'root-coordinator',
                authorizationBindingId: `${binding.workspaceId}:${binding.hostEpoch}`,
                operationKey: context.toolCallId,
              }
              const proposal = runtime!.lifecycle.readJson(planContext, input.proposalResourceId)
              const before = runtime!.lifecycle.readOperationEvidence(
                planContext,
                'ppt_register_plan',
                {
                  proposalResourceId: input.proposalResourceId,
                },
              )
              planValidationAttempts.set(signalKey, {
                context: planContext,
                source,
                binding: structuredClone(binding),
                proposalResourceId: input.proposalResourceId,
                proposalHash: proposal.sha256,
                before,
              })
            }
            if (tool.name === 'ppt_compile_scene' && typeof input.sceneResourceId === 'string') {
              const draft = typeof input.draftId === 'string' ? store.get<PresentationDraft>('drafts', input.draftId) : undefined
              if (presentationSource.mode === 'image-guided' && draft?.mode === 'new' && reviewRequired) {
                const preview = store.get<ImagePreviewRecord>('image-previews', context.runId)
                if (!preview || preview.state !== 'approved' || preview.planId !== draft.planId ||
                    !preview.approvedPages?.every((page) => activeReference(context.runId, page.slideId)?.asset.resourceId === page.resourceId))
                  fail('USER_REVIEW_REQUIRED', 'Describe every accepted preview page before editable compilation')
                const live = targetFor(context.runId, preview.workspaceId)
                if (!draft.visibleSlideIds.length && slidesAuthorityRevision(live.session) !== preview.approvedRevision)
                  fail('REVISION_CONFLICT', 'The accepted preview changed before editable compilation')
              }
              if (presentationSource.mode === 'native' && draft?.mode === 'new' && reviewRequired) {
                const sample = store.get<NativeSampleRecord>('native-samples', context.runId)
                if (!sample || sample.state !== 'approved' || !sample.approvedRevision ||
                    (sample.planId !== draft.planId && !sampleApprovalCarries(context.runId, sample.planId, draft.planId)))
                  fail('USER_REVIEW_REQUIRED', 'The approved sample does not match this draft')
                if (!draft.visibleSlideIds.length && slidesAuthorityRevision(targetFor(context.runId, sample.workspaceId).session) !== sample.approvedRevision)
                  fail('REVISION_CONFLICT', 'The accepted sample changed before editable compilation')
              }
              const pctx: PresentationContext = {
                taskId: context.runId,
                rootTaskId: context.runId,
                runId: context.runId,
                actor: 'root-coordinator',
                authorizationBindingId: `${context.workspaceId}:${sourceFor(context.runId).source.targetBinding?.hostEpoch ?? sourceFor(context.runId).source.binding.hostEpoch}`,
                operationKey: context.toolCallId,
              }
              const resource = runtime!.lifecycle.readJson(pctx, input.sceneResourceId)
              const scene = resource.content as unknown as Scene
              const acceptedPreview = store.get<ImagePreviewRecord>('image-previews', context.runId)
              if (acceptedPreview?.state === 'approved' && Array.isArray(scene?.assets)) {
                const references = new Set(acceptedPreview.approvedPages?.map((page) => page.resourceId) ?? [])
                if (scene.assets.some((asset) => references.has(asset.resourceId)))
                  fail('DATA_INVALID', 'An accepted full-page preview is a reference, not an editable slide object')
              }
              if (
                scene &&
                Array.isArray(scene.slides) &&
                scene.tokens &&
                Array.isArray(scene.datasets)
              )
                fontManifestByRun.set(context.runId, glyphCoverage(scene).fontManifestHash)

              if (context.actor === 'root-coordinator' && draft?.rootTaskId === context.runId &&
                  typeof input.expectedDraftRevision === 'string' &&
                  Number.isSafeInteger(Number(input.expectedDraftRevision)) && Number(input.expectedDraftRevision) >= 0 &&
                  Array.isArray(input.targetSlideIds) && input.targetSlideIds.length > 0 &&
                  input.targetSlideIds.length <= 300 &&
                  input.targetSlideIds.every((id) => typeof id === 'string' && id.length > 0 && id.length <= 256) &&
                  new Set(input.targetSlideIds).size === input.targetSlideIds.length && resource.kind === 'scene') {
                try {
                  const opInput = {
                    draftId: draft.draftId,
                    expectedRevision: Number(input.expectedDraftRevision),
                    sceneResourceId: input.sceneResourceId,
                    targetSlideIds: [...input.targetSlideIds] as string[],
                  }
                  const before = runtime!.lifecycle.readOperationEvidence(pctx, 'ppt_compile_scene', opInput)
                  const key = `${context.runId}:${context.toolCallId}`
                  const base = nativeSampleReceiptBase(context, presentationSource)
                  if (before.state === 'absent' && base && !store.get(PRESENTATION_COMPILE_ATTEMPTS, key)) {
                    const attempt: PresentationCompileAttempt = {
                      ...base,
                      fresh: true,
                      draftId: draft.draftId,
                      planId: draft.planId,
                      sceneResourceId: input.sceneResourceId,
                      sceneHash: resource.sha256,
                      expectedRevision: opInput.expectedRevision,
                      targetSlideIds: opInput.targetSlideIds,
                      operationId: before.operationId,
                      digest: before.digest,
                    }
                    store.put(PRESENTATION_COMPILE_ATTEMPTS, key, attempt)
                  }
                } catch {

                }
              }
            }
            let sceneBinding: {
              draftId: string
              planId: string
              ledgerId: string
              ledgerRevision: number
              ledgerHash: string
              requiredElements: ReturnType<typeof describeRequiredElements>
              textCorrections: RequiredSceneTextCorrection[]
            } | undefined
            let canonicalInput =
              (tool.name === 'office_get_context' || tool.name === 'models_capabilities') &&
              (!Object.hasOwn(input, 'workspaceId') || input.workspaceId === 'current')
                ? { ...input, workspaceId: context.scope.workspaceId }
                : input
            if (tool.name === 'draft_put_json' && input.kind === 'scene') {
              const pctx = sceneSession(context)
              if (Object.hasOwn(input, 'draftId') &&
                  (typeof input.draftId !== 'string' || !/^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$/.test(input.draftId)))
                fail('INVALID_ARGUMENT', 'A valid draftId is required for Scene binding')
              const candidates = store.list<PresentationDraft>('drafts').filter(
                (draft) => draft.rootTaskId === context.runId && draft.state !== 'cancelled',
              )
              const selectedId = typeof input.draftId === 'string'
                ? input.draftId
                : candidates.length === 1 ? candidates[0]!.draftId : undefined
              if (!selectedId)
                fail('DRAFT_REQUIRED', 'Create a draft first; if multiple drafts are active, specify its draftId')
              const draft = runtime!.lifecycle.getDraft(pctx, selectedId)
              if (draft.state === 'cancelled')
                fail('DRAFT_REQUIRED', 'The selected draft is no longer active')
              const plan = runtime!.lifecycle.getPlan(pctx, draft.planId)
              const ledger = plan.ledger as unknown as TrustedLedger
              if (
                draft.plan.planId !== plan.planId || draft.plan.planHash !== plan.planHash ||
                draft.plan.ledgerHash !== plan.ledgerHash || draft.plan.policyHash !== plan.policyHash ||
                draft.plan.ledgerId !== plan.ledgerId || draft.plan.ledgerRevision !== plan.ledgerRevision ||
                ledger.ledgerId !== plan.ledgerId || ledger.revision !== plan.ledgerRevision ||
                ledgerHash(ledger) !== plan.ledgerHash
              )
                fail('RESOURCE_CORRUPT', 'Draft and verified plan no longer have the same ledger')
              const contentObj = object(input.content)

              if (Object.keys(contentObj).length === 0)
                fail('INVALID_ARGUMENT', '$.content requires at least 1 property')
              const bound = bindRequiredSceneText(bindSceneSourceAliases(contentObj, ledger), ledger)
              sceneBinding = {
                draftId: draft.draftId, planId: plan.planId, ledgerId: plan.ledgerId,
                ledgerRevision: plan.ledgerRevision, ledgerHash: plan.ledgerHash,
                requiredElements: describeRequiredElements(ledger, 160),
                textCorrections: bound.corrections,
              }
              canonicalInput = {
                ...input,
                draftId: draft.draftId,
                content: {

                  ...(Object.hasOwn(contentObj, 'assets') ? {} : { assets: [] }),
                  ...bound.content,
                  ledgerRef: { id: plan.ledgerId, revision: plan.ledgerRevision, sha256: plan.ledgerHash },
                  sources: structuredClone(ledger.sources),
                  claims: structuredClone(ledger.claims),
                  datasets: structuredClone(ledger.datasets),
                },
              }
            }
            let draftAttempt:
              | {
                  context: PresentationContext
                  source: SourceRecord
                  binding: AgentWorkspaceBinding
                  opInput: { planId: string; mode: 'new' | 'modify'; targetWorkspaceId?: string }
                  before: PresentationOperationEvidence
                  beforeDraftIds: string[]
                }
              | undefined
            if (
              tool.name === 'ppt_create_draft' &&
              context.actor === 'root-coordinator' &&
              typeof input.planId === 'string' &&
              (input.mode === 'new' || input.mode === 'modify')
            ) {
              const source = sourceFor(context.runId)
              const binding = source.source.targetBinding ?? source.source.binding
              const draftContext: PresentationContext = {
                taskId: context.runId,
                rootTaskId: context.runId,
                runId: context.runId,
                actor: 'root-coordinator',
                authorizationBindingId: `${binding.workspaceId}:${binding.hostEpoch}`,
                operationKey: context.toolCallId,
              }
              const opInput: { planId: string; mode: 'new' | 'modify'; targetWorkspaceId?: string } = {
                planId: input.planId,
                mode: input.mode as 'new' | 'modify',
                ...(typeof input.targetWorkspaceId === 'string'
                  ? { targetWorkspaceId: input.targetWorkspaceId }
                  : {}),
              }
              draftAttempt = {
                context: draftContext,
                source,
                binding: structuredClone(binding),
                opInput,
                before: runtime!.lifecycle.readOperationEvidence(
                  draftContext,
                  'ppt_create_draft',
                  opInput,
                ),
                beforeDraftIds: store
                  .list<PresentationDraft>('drafts')
                  .filter((entry) => entry.rootTaskId === context.runId)
                  .map((entry) => entry.draftId),
              }

              if (presentationSource.mode === 'native' && input.mode === 'new' &&
                  draftAttempt.before.state === 'absent') {
                const exhausted = exhaustedNativeRepairForPlan(store, context.runId, input.planId)
                if (exhausted)
                  fail('BUDGET_EXCEEDED',
                    `Page ${exhausted.slideId} has unresolved QA findings after ${exhausted.used}/${exhausted.max} repair rounds; ` +
                    `retainedDraftId=${exhausted.draftId}; retainedRevision=${exhausted.revision}; ` +
                    `unresolvedChecks=${exhausted.checks.join(',')}. A replacement plan or draft does not reset this task's budget. ` +
                    'Inspect the retained draft and report the unresolved findings as partial instead of restarting the deck.')
              }
            }

            let result: unknown
            try {
              result = await tool.execute(canonicalInput, context)
            } catch (error) {
              const code =
                error && typeof error === 'object' && 'code' in error && typeof error.code === 'string'
                  ? error.code
                  : undefined
              if (
                draftAttempt?.before.state === 'absent' &&
                (code === 'INVALID_ARGUMENT' || code === 'TARGET_REQUIRED')
              ) {
                const after = runtime!.lifecycle.readOperationEvidence(
                  draftAttempt.context,
                  'ppt_create_draft',
                  draftAttempt.opInput,
                )
                const afterDraftIds = store
                  .list<PresentationDraft>('drafts')
                  .filter((entry) => entry.rootTaskId === context.runId)
                  .map((entry) => entry.draftId)

                if (
                  after.state === 'absent' &&
                  after.operationId === draftAttempt.before.operationId &&
                  after.digest === draftAttempt.before.digest &&
                  JSON.stringify(afterDraftIds) === JSON.stringify(draftAttempt.beforeDraftIds)
                )
                  appendDraftReceipt('draft-admission-rejections', {
                    version: 1,
                    context: structuredClone(draftAttempt.context),
                    scope: structuredClone(draftAttempt.source.scope),
                    binding: structuredClone(draftAttempt.binding),
                    sourceResourceId: draftAttempt.source.sourceResourceId,
                    sourceHash: draftAttempt.source.sourceHash,
                    promptHash: draftAttempt.source.promptHash,
                    operationId: after.operationId,
                    digest: after.digest,
                    planId: draftAttempt.opInput.planId,
                    phase: 'draft-admission',
                    effect: 'none',
                    code,
                    input: structuredClone(draftAttempt.opInput),
                  })
              }
              if (error instanceof Error && error.message.includes('Draft is outside this task')) {
                const activeDrafts = store.list<PresentationDraft>('drafts').filter(
                  (draft) => draft.rootTaskId === context.runId && draft.state !== 'cancelled',
                )

                if (activeDrafts.length === 1) {
                  const draft = activeDrafts[0]!
                  error.message += ` Active draftId for this task: "${draft.draftId}" (revision ${draft.revision}).`
                }
              }
              throw error
            }
            if (
              presentationSource.mode === 'native' &&
              typeof input.draftId === 'string' &&
              (tool.name === 'ppt_compile_scene' || tool.name === 'ppt_patch_scene' || tool.name === 'ppt_check')
            ) {

              try {
                const draft = store.get<PresentationDraft>('drafts', input.draftId)
                const resultRecord = result && typeof result === 'object'
                  ? result as { draft?: { draftId?: unknown; revision?: unknown }; draftId?: unknown;
                      revision?: unknown; attestationId?: string }
                  : undefined
                const isCheck = tool.name === 'ppt_check'
                const reportedDraft = tool.name === 'ppt_patch_scene' ? resultRecord : resultRecord?.draft
                const proof = isCheck && typeof resultRecord?.attestationId === 'string'
                  ? store.get<PresentationAttestation>('attestations', resultRecord.attestationId)
                  : undefined
                if (draft && draft.mode === 'new' && draft.rootTaskId === context.runId &&
                    (isCheck ? !!proof : reportedDraft?.draftId === draft.draftId &&
                      reportedDraft.revision === String(draft.revision))) {
                  const nativeRecord = store.get<NativeRecord>('native-artifacts', draft.nativeRef)
                  if (!nativeRecord || nativeRecord.rootTaskId !== context.runId ||
                      !/^[a-f0-9-]{36}$/.test(draft.nativeRef))
                    fail('UNKNOWN_RESOURCE', 'Presentation artifact does not belong to this task')
                  const path = join(artifacts, `${draft.nativeRef}.pptx`)
                  const bytes = await readFile(path)
                  if (sha(bytes) !== nativeRecord.artifactHash) fail('QA_STALE', 'Presentation artifact hash changed')
                  const nativeArtifact = { record: nativeRecord, path, bytes }
                  const target = targetFor(context.runId, draft.targetWorkspaceId)
                  const current = () => {
                    active(context.runId)
                    const next = store.get<PresentationDraft>('drafts', draft.draftId)
                    const native = store.get<NativeRecord>('native-artifacts', draft.nativeRef)
                    return !!next && next.rootTaskId === context.runId &&
                      next.revision === draft.revision && next.nativeRef === draft.nativeRef &&
                      JSON.stringify(next.subject) === JSON.stringify(draft.subject) &&
                      native?.rootTaskId === context.runId && native.draftId === draft.draftId &&
                      native.targetRevision === nativeArtifact.record.targetRevision &&
                      targetFor(context.runId, draft.targetWorkspaceId).session === target.session
                  }
                  const updatedSlideId = Array.isArray(input.targetSlideIds)
                    ? input.targetSlideIds.filter((id): id is string => typeof id === 'string').at(-1)
                    : undefined
                  const compiled = compiledPreviews.get(context.runId)?.get(draft.draftId)
                  const preview = {
                    session: target.session, runId: context.runId, artifactPath: nativeArtifact.path,
                    artifactBytes: nativeArtifact.bytes,
                    draft, expectedTargetRevision: nativeArtifact.record.targetRevision,
                    isCurrent: current, ...(updatedSlideId ? { updatedSlideId } : {}),
                    ...(compiled?.nativeRef === draft.nativeRef ? { compiled: compiled.result } : {}),
                  }
                  if (isCheck && proof) await showCheckedNativeDraftPreview({ ...preview, proof })
                  else if (!isCheck) await showCompiledNativeDraftPreview(preview)
                }
              } catch {

              }
            }
            if (
              tool.name === 'ppt_create_draft' &&
              draftAttempt &&
              result &&
              typeof result === 'object' &&
              'draftId' in result
            ) {
              const draft = store.get<PresentationDraft>('drafts', String(result.draftId))
              if (draft && draft.rootTaskId === context.runId && draftAttempt.before.state === 'absent' &&
                  !draftAttempt.beforeDraftIds.includes(draft.draftId)) {
                const committedInput = {
                  planId: draftAttempt.opInput.planId,
                  mode: draftAttempt.opInput.mode,
                  ...(draftAttempt.opInput.targetWorkspaceId
                    ? { targetWorkspaceId: draftAttempt.opInput.targetWorkspaceId }
                    : {}),
                  ...(draft.mode === 'modify' && draft.baseRevision
                    ? { baseRevision: draft.baseRevision }
                    : {}),
                }
                const evidence = runtime!.lifecycle.readOperationEvidence(
                  draftAttempt.context,
                  'ppt_create_draft',
                  committedInput,
                )
                const committed = evidence.result as PresentationDraft | undefined
                if (
                  evidence.state === 'committed' &&
                  evidence.operationId === draftAttempt.before.operationId &&
                  committed?.draftId === draft.draftId &&
                  committed.rootTaskId === context.runId &&
                  committed.planId === draft.planId
                )
                  appendDraftReceipt('draft-registrations', {
                    version: 1,
                    context: structuredClone(draftAttempt.context),
                    scope: structuredClone(draftAttempt.source.scope),
                    binding: structuredClone(draftAttempt.binding),
                    sourceResourceId: draftAttempt.source.sourceResourceId,
                    sourceHash: draftAttempt.source.sourceHash,
                    promptHash: draftAttempt.source.promptHash,
                    operationId: evidence.operationId,
                    digest: evidence.digest,
                    planId: draft.planId,
                    phase: 'draft-registration',
                    fresh: true,
                    draftId: draft.draftId,
                    mode: draft.mode,
                    ...(draftAttempt.opInput.targetWorkspaceId
                      ? { targetWorkspaceId: draftAttempt.opInput.targetWorkspaceId }
                      : {}),
                    ...(draft.mode === 'modify' && draft.baseRevision
                      ? { baseRevision: draft.baseRevision }
                      : {}),
                  })
              }
            }
            if (tool.name === 'ppt_create_draft' && result && typeof result === 'object' && typeof input.planId === 'string') {
              const registered = store.get<RegisteredPresentationPlan>('plans', input.planId)
              if (registered) result = { ...result, ...await templateDetails(context.runId, registered.orderedSlideIds.length) }
            }
            if (sceneBinding && result && typeof result === 'object') {
              return {
                ...result,
                sceneBinding: {
                  ...sceneBinding,
                  hostBoundFields: ['ledgerRef', 'sources', 'claims', 'datasets'],
                  ...(sceneBinding.textCorrections.length
                    ? { textCorrectionDetail: REQUIRED_SCENE_TEXT_CORRECTION_DETAIL }
                    : {}),
                  detail: 'The host replaced these root fields with the verified plan. Page and object content remains subject to Scene validation. requiredElements lists every native object the Scene must contain: put an element of elementType with exactly elementId on slideId, include claimId in its claimIds, and for exact-text use expectedText verbatim (full text in Scene.claims). Each required fact:... of elementType="text" must be a standalone type="text" element with exactly that id in Scene.slides[].elements, not text inside an unbound table cell. Never overlay fact text on a table element. Each elementId appears on exactly one slide; other elements may use any other unique ID.',
                },
              }
            }
            if (
              tool.name === 'ppt_register_plan' &&
              result &&
              typeof result === 'object' &&
              'planId' in result
            ) {
              const plan = store.get<RegisteredPresentationPlan>('plans', String(result.planId))
              const attempt = planValidationAttempts.get(signalKey)
              if (plan && attempt?.before.state === 'absent') {
                const evidence = runtime!.lifecycle.readOperationEvidence(
                  attempt.context,
                  'ppt_register_plan',
                  {
                    proposalResourceId: attempt.proposalResourceId,
                  },
                )
                const committed = evidence.result as RegisteredPresentationPlan | undefined
                if (
                  evidence.state === 'committed' &&
                  evidence.operationId === attempt.before.operationId &&
                  evidence.digest === attempt.before.digest &&
                  committed?.planId === plan.planId &&
                  committed.rootTaskId === context.runId &&
                  JSON.stringify(committed) === JSON.stringify(plan)
                )
                  appendPlanReceipt('plan-registrations', {
                    ...planReceiptBase(attempt, evidence),
                    phase: 'plan-registration',
                    fresh: true,
                    planId: plan.planId,
                  })
              }
              const planValue = plan ? object(plan.plan) : undefined
              // Commit the model's choice only after the host has grounded this plan.
              if (planValue?.mode === 'image-guided' && presentationSource.mode !== 'image-guided') {
                const current = sourceFor(context.runId)
                current.mode = 'image-guided'
                options.ledger.putControl('presentation-sources', context.runId, current)
                sourceLoads.set(context.runId, Promise.resolve(current))
              }
              const history = store.get<string[]>('plan-outline-history', context.runId) ?? []
              const index = plan ? history.indexOf(plan.planId) : -1
              const priorId = index < 0 ? history.at(-1) : index > 0 ? history[index - 1] : undefined
              const prior = priorId
                ? store.get<RegisteredPresentationPlan>('plans', priorId) : undefined
              const nextSlides = plan ? outlineSlides(plan) : []
              const representative = nextSlides.length ? selectRepresentativeSampleSlide(nextSlides) : undefined
              const outlineDiff = prior?.rootTaskId === context.runId
                ? diffOutlinePlans(outlineSlides(prior), nextSlides) : undefined
              if (plan && index < 0)
                store.put('plan-outline-history', context.runId, [...history, plan.planId])
              const presetId =
                planValue?.designSpec &&
                typeof (planValue.designSpec as { stylePreset?: unknown }).stylePreset === 'string' &&
                (SLIDE_STYLE_PRESET_IDS as readonly string[]).includes(
                  String((planValue.designSpec as { stylePreset?: unknown }).stylePreset),
                )
                  ? ((planValue.designSpec as { stylePreset: (typeof SLIDE_STYLE_PRESET_IDS)[number] })
                      .stylePreset)
                  : undefined
              const requiredElements = plan
                ? describeRequiredElements(plan.ledger as unknown as TrustedLedger, 160)
                : undefined

              const source = options.ledger.getControl<SourceRecord>('presentation-sources', context.runId)
              const requiredNativeObjects = source?.prompt ? requestedPresentationNativeKinds(source.prompt) : []
              return {
                ...result,
                trustedPlan: plan,
                ...(planValue?.mode === 'native' && nextSlides.length > 1 ? {
                  pageDelegation: 'Optional: design directly or reuse/spawn named teammates (spawn_teammate). Bind disjoint pages once with ppt_stage_scene_page({planId,assignments:[{target,slideIds}]}). Send independent briefs via send_message in parallel with canvas, shared tokens, relevant evidence and exact required elements. Each worker stages {planId,slideId,slide} using the Scene slide schema. The coordinator can prepare other pages concurrently and call ppt_assemble_scene_pages when complete. Reuse staged pages and check only changed work before deck QA.',
                } : {}),
                ...(plan ? await templateDetails(context.runId, plan.orderedSlideIds.length) : {}),
                ...(outlineDiff ? { outlineDiff } : {}),
                ...(representative ? {
                  recommendedSampleSlideId: representative.slideId,
                  recommendedSampleReason: representative.reason,
                } : {}),
                ledgerSha256: plan
                  ? ledgerHash(plan.ledger as unknown as TrustedLedger)
                  : undefined,
                ...(requiredElements
                  ? { requiredElements, sceneBinding: { requiredElements } }
                  : {}),
                ...(requiredNativeObjects.length
                  ? {
                      requiredNativeObjects,
                      requiredNativeObjectsHint:
                        'The user explicitly requested these native object types. Place real native elements (e.g. type: "table") on the corresponding pages of the full Scene; shape cards alone are not substitutes. Keep exact-text fact:... elements separate in non-overlapping slots.',
                    }
                  : {}),
                ...(planValue
                  ? {
                      designSummary: {
                        designSpec: planValue.designSpec,
                        nativeTokens: resolveNativeSceneTokens(presetId ?? resolveDefaultDesignSpec('', String(planValue.title ?? '')).stylePreset),
                        ...(planValue.designWarnings ? { designWarnings: planValue.designWarnings } : {}),
                        slideLayouts: Array.isArray(planValue.slides)
                          ? (planValue.slides as { id: string; pageType?: string; layoutVariant?: string }[]).map(
                              (s) => ({
                                id: s.id,
                                ...(s.pageType ? { pageType: s.pageType } : {}),
                                ...(s.layoutVariant ? { layoutVariant: s.layoutVariant } : {}),
                              }),
                            )
                          : [],
                      },
                    }
                  : {}),
              }
            }
            return result
          } finally {
            planValidationAttempts.delete(signalKey)
            toolSignals.delete(signalKey)
            operationNativeRefs.delete(signalKey)
            release?.()
          }
        },
      }))
    },
    assertCurrentNativeSave(context: RuntimeToolContext) {
      active(context.runId)
      savePolicy.assertCurrentNative(context)
    },
    async verifyRun(run: RuntimeRun | string) {
      const runId = typeof run === 'string' ? run : run.runId
      if (stopped.has(runId) || settled.has(runId))
        return {
          status: 'partial' as const,
          detail: 'PPT 完成核验权限已结束。',
          errorCode: 'WRITE_EPOCH_REVOKED',
        }
      const scope = typeof run === 'string' ? taskScopes.get(runId) : run.scope
      const hasDraft = store.list<PresentationDraft>('drafts').some((draft) => draft.rootTaskId === runId)
      if (scope && image2pptWorkflow) {
        const source = options.ledger.getControl<SourceRecord>('presentation-sources', runId)
        const preview = store.get<ImagePreviewRecord>('image-previews', runId)
        const plan = preview ? store.get<RegisteredPresentationPlan>('plans', preview.planId) : undefined
        const nativeScene = !!plan && plan.rootTaskId === runId &&
          ledgerHash(plan.ledger as unknown as TrustedLedger) === plan.ledgerHash && needsNativeScene(plan)
        if (source?.mode === 'image-guided' && preview?.state === 'approved' &&
            samePresentationScope(source.scope, scope) &&
            !nativeScene &&
            !/(?:只.*预览|先.*看稿|preview\s+only)/i.test(source.prompt)) {
          const result = await image2pptWorkflow.getCompletionReceipt({ runId, scope })
          if (result.status === 'completed') return { status: 'completed' as const }
          if (!hasDraft)
            return { status: 'partial' as const, detail: '图片预览已确认，尚无可核验的可编辑成稿。',
              errorCode: 'IMAGE2PPT_INCOMPLETE' }
        }
      }
      if (
        scope &&
        savePolicy.read({ scope, runId }).mode === 'pipeline-required' &&
        !hasDraft
      ) {
        return {
          status: 'partial' as const,
          detail: '当前样张、预览或发布稿尚无可核验的完整草稿。',
          errorCode: 'PIPELINE_REQUIRED',
        }
      }
      for (const runtime of factory.values()) {
        const result = await runtime.verifyRun(runId)
        if (result.status !== 'completed') return result
      }
      if (scope && !hasDraft && typeof run !== 'string') {
        const { prompt } = options.ledger.getInput(scope, runId)
        const workflow = options.ledger.getControl<WorkflowRecord>('document-workflows', runId)
        const delegatesSlides = workflow?.sourceRunId === runId && samePresentationScope(workflow.sourceScope, scope) &&
          workflow.targets.some((target) => target.targetKind === 'slides')
        if (!delegatesSlides && isEditorCreation('slides', prompt) && presentationGenerationSaveRequested(prompt)) {
          const operationId = options.ledger.getControl<{ operationIds: string[] }>('native-save-runs', runId)?.operationIds.at(-1)
          const operation = operationId ? options.ledger.getControl<AgentSaveOperation>('native-save-operations', operationId) : undefined
          const receipt = operation?.receipt
          const target = options.resolveCurrentTarget?.(scope)
          if (!operation || operation.status !== 'committed' || operation.runId !== runId ||
              receipt?.state !== 'saved' || receipt.operationId !== operationId ||
              receipt.documentId !== scope.documentId || receipt.workspaceId !== scope.workspaceId ||
              !receipt.nativeAcknowledged || receipt.stillDirty || receipt.reopen?.opened !== true || receipt.reopen.format !== 'pptx' ||
              (target && receipt.currentRevision !== slidesAuthorityRevision(target.session))) {
            return { status: 'partial' as const, detail: '尚无本轮生成演示文稿的有效保存收据。', errorCode: 'NATIVE_SAVE_REQUIRED' }
          }
        }
      }
      return { status: 'completed' as const }
    },
    async resolveCompletionFailures(
      run: RuntimeRun,
      candidates: readonly PresentationFailureCandidate[],
    ): Promise<readonly string[]> {
      if (!candidates.length || (await this.verifyRun(run)).status !== 'completed') return []
      try {
        const source = sourceFor(run.runId)
        const binding = source.source.targetBinding ?? source.source.binding
        const authorizationBindingId = `${binding.workspaceId}:${binding.hostEpoch}`
        if (
          !samePresentationScope(source.scope, run.scope) ||
          sha(source.source.text) !== source.sourceHash ||
          sha(source.prompt) !== source.promptHash ||
          sha(options.ledger.getInput(run.scope, run.runId).prompt) !== source.promptHash
        )
          return []
        const runtime = factory.get(
          JSON.stringify([run.scope.accountScope, run.scope.documentId, run.scope.conversationId]),
        )
        if (!runtime) return []
        const receiptMatches = (
          receipt: Omit<PlanValidationReceipt, 'proposalResourceId' | 'proposalHash'>,
        ) =>
          receipt.version === 1 &&
          samePresentationScope(receipt.scope, run.scope) &&
          samePresentationBinding(receipt.binding, binding) &&
          receipt.context.runId === run.runId &&
          receipt.context.rootTaskId === run.runId &&
          receipt.context.taskId === run.runId &&
          receipt.context.actor === 'root-coordinator' &&
          receipt.context.authorizationBindingId === authorizationBindingId &&
          receipt.sourceResourceId === source.sourceResourceId &&
          receipt.sourceHash === source.sourceHash &&
          receipt.promptHash === source.promptHash &&
          Number.isSafeInteger(receipt.sequence) &&
          receipt.sequence > 0 &&
          /^[a-f0-9]{64}$/.test(receipt.operationId) &&
          /^[a-f0-9]{64}$/.test(receipt.digest)
        const rejections = store.list<PlanValidationRejection>('plan-validation-rejections')
        const registrations = store.list<PlanRegistrationReceipt>('plan-registrations')
        const draftRejections = store.list<DraftAdmissionRejection>('draft-admission-rejections')
        const draftRegistrations = store.list<DraftRegistrationReceipt>('draft-registrations')
        const publishRejections = store.list<PublishAdmissionRejection>(
          'publish-admission-rejections',
        )
        const publishCommits = store.list<PublishAdmissionAccepted>('publish-admission-commits')
        const compileAttempts = store.list<PresentationCompileAttempt>(PRESENTATION_COMPILE_ATTEMPTS)
        const drafts = store
          .list<PresentationDraft>('drafts')
          .filter((draft) => draft.rootTaskId === run.runId)
        const readVerifiedImage2PptPublication = async () => {
          if (!image2pptWorkflow) return undefined
          const pub = store.get<Image2PptPublicationRecord>('image2ppt-publications', run.runId)
          if (
            !pub ||
            pub.runId !== run.runId ||
            !samePresentationScope(pub.scope, run.scope) ||
            pub.receipt.state !== 'saved' ||
            pub.receipt.reopenedSuccessfully !== true ||
            pub.receipt.filePath !== source.destinationPath ||
            !existsSync(source.destinationPath) ||
            sha(readFileSync(source.destinationPath)) !== pub.receipt.fileSha256
          )
            return undefined
          const status = await image2pptWorkflow.getCompletionReceipt({
            runId: run.runId,
            scope: run.scope,
          })
          return status.status === 'completed' ? pub : undefined
        }
        const proofs: string[] = []
        for (const candidate of candidates) {
          if (
            candidate.runId !== run.runId ||
            !samePresentationScope(candidate.scope, run.scope) ||
            !samePresentationBinding(candidate.binding, binding) ||
            !Number.isSafeInteger(candidate.beginSequence) ||
            !Number.isSafeInteger(candidate.failureSequence) ||
            candidate.beginSequence < 1 ||
            candidate.failureSequence <= candidate.beginSequence
          )
            continue
          if (candidate.authority === 'presentation-save-revision') {
            const rejected = options.ledger.getControl<PresentationSaveRevisionRejection>(
              PRESENTATION_SAVE_REVISION_REJECTIONS, `${run.runId}:${candidate.toolCallId}`,
            )
            if (
              candidate.toolName !== 'office_save' || candidate.code !== 'REVISION_CONFLICT' ||
              !rejected || rejected.version !== 1 || rejected.runId !== run.runId ||
              rejected.toolCallId !== candidate.toolCallId || rejected.code !== 'REVISION_CONFLICT' ||
              rejected.phase !== 'save-target-revision' || rejected.effect !== 'none' ||
              !samePresentationScope(rejected.scope, run.scope) || !samePresentationBinding(rejected.binding, binding) ||
              rejected.sourceResourceId !== source.sourceResourceId || rejected.sourceHash !== source.sourceHash ||
              rejected.promptHash !== source.promptHash || rejected.destinationResourceId !== source.destinationResourceId ||
              !rejected.workspaceId || !rejected.draftId || !rejected.planId ||
              !Number.isSafeInteger(rejected.draftRevision) || rejected.draftRevision < 0 ||
              !rejected.expectedRevision || !rejected.actualRevision || rejected.expectedRevision === rejected.actualRevision
            ) continue
            const opContext: PresentationContext = {
              taskId: run.runId, rootTaskId: run.runId, runId: run.runId,
              actor: 'root-coordinator', authorizationBindingId, operationKey: rejected.toolCallId,
            }
            try {
              const absent = runtime.readOperationEvidence(opContext, 'office_save', {
                draftId: rejected.draftId, expectedRevision: rejected.draftRevision,
                destinationResourceId: rejected.destinationResourceId,
              })
              if (absent.state !== 'absent' || absent.operationId !== rejected.operationId || absent.digest !== rejected.digest)
                continue
              const completion = await runtime.readSavedCompletion(opContext, rejected.draftId)
              const save = completion.save
              if (
                completion.draft.draftId !== rejected.draftId || completion.draft.planId !== rejected.planId ||
                completion.plan.planId !== rejected.planId || completion.draft.revision < rejected.draftRevision ||
                completion.draft.targetWorkspaceId !== rejected.workspaceId || save.workspaceId !== rejected.workspaceId ||
                save.destinationResourceId !== rejected.destinationResourceId ||
                save.operationKey === rejected.toolCallId || !existsSync(source.destinationPath) ||
                sha(readFileSync(source.destinationPath)) !== save.fileHash
              ) continue
              const accepted = runtime.readOperationEvidence({ ...opContext, operationKey: save.operationKey }, 'office_save', {
                draftId: completion.draft.draftId, expectedRevision: completion.draft.revision,
                destinationResourceId: save.destinationResourceId,
              })
              if (accepted.state !== 'committed') continue
              const currentSource = sourceFor(run.runId)
              if (
                !samePresentationScope(currentSource.scope, run.scope) ||
                !samePresentationBinding(currentSource.source.targetBinding ?? currentSource.source.binding, binding) ||
                currentSource.sourceHash !== source.sourceHash || currentSource.promptHash !== source.promptHash ||
                sha(currentSource.source.text) !== source.sourceHash || sha(currentSource.prompt) !== source.promptHash ||
                currentSource.destinationResourceId !== source.destinationResourceId
              ) return []
              const proof: PresentationSaveRecoveryProof = {
                schemaVersion: 1, authority: 'presentation-save-revision',
                runId: run.runId, taskId: run.runId, rootTaskId: run.runId,
                scope: structuredClone(run.scope), binding: structuredClone(binding), authorizationBindingId,
                sourceResourceId: source.sourceResourceId, sourceHash: source.sourceHash, promptHash: source.promptHash,
                rejected: { toolCallId: rejected.toolCallId, beginSequence: candidate.beginSequence,
                  failureSequence: candidate.failureSequence, code: 'REVISION_CONFLICT', phase: 'save-target-revision',
                  effect: 'none', operationId: rejected.operationId, digest: rejected.digest },
                accepted: { toolCallId: save.operationKey, operationId: accepted.operationId,
                  digest: accepted.digest, draftId: completion.draft.draftId, planId: completion.plan.planId },
                completed: { draftId: completion.draft.draftId, planId: completion.plan.planId,
                  draftRevision: completion.draft.revision, readyReceiptId: completion.finalization.receiptId,
                  attestationId: completion.attestation.attestationId, saveReceiptId: save.saveId,
                  savedDraftRevision: save.savedDraftRevision, reopenedSuccessfully: true },
              }
              const proofId = randomUUID()
              options.ledger.putControl(PRESENTATION_SAVE_RECOVERY_PROOFS, proofId, proof)
              proofs.push(proofId)
            } catch {

            }
            continue
          }
          if (candidate.authority === 'presentation-compile-revision') {
            if (candidate.toolName !== 'ppt_compile_scene' || candidate.code !== 'REVISION_CONFLICT') continue
            const matches = (attempt: PresentationCompileAttempt) =>
              attempt.version === 1 && attempt.fresh === true && attempt.runId === run.runId &&
              samePresentationScope(attempt.scope, run.scope) &&
              samePresentationBinding(attempt.binding, binding) &&
              attempt.sourceResourceId === source.sourceResourceId &&
              attempt.sourceHash === source.sourceHash && attempt.promptHash === source.promptHash &&
              Number.isSafeInteger(attempt.expectedRevision) && attempt.expectedRevision >= 0 &&
              Array.isArray(attempt.targetSlideIds) && attempt.targetSlideIds.length > 0 &&
              attempt.targetSlideIds.length <= 300 &&
              attempt.targetSlideIds.every((id) => typeof id === 'string' && !!id) &&
              new Set(attempt.targetSlideIds).size === attempt.targetSlideIds.length
            const rejected = compileAttempts.find((attempt) =>
              matches(attempt) && attempt.toolCallId === candidate.toolCallId)
            if (!rejected) continue
            const opInput = (attempt: PresentationCompileAttempt) => ({
              draftId: attempt.draftId,
              expectedRevision: attempt.expectedRevision,
              sceneResourceId: attempt.sceneResourceId,
              targetSlideIds: attempt.targetSlideIds,
            })
            const opContext = (attempt: PresentationCompileAttempt): PresentationContext => ({
              taskId: run.runId, rootTaskId: run.runId, runId: run.runId,
              actor: 'root-coordinator', authorizationBindingId, operationKey: attempt.toolCallId,
            })
            try {
              const failed = runtime.readOperationEvidence(opContext(rejected), 'ppt_compile_scene', opInput(rejected))
              const failedRecord = store.get<{ id: string; digest: string; state: string; error?: string }>(
                'operations', rejected.operationId)
              if (failed.state !== 'failed' || failed.operationId !== rejected.operationId ||
                  failed.digest !== rejected.digest || failedRecord?.id !== rejected.operationId ||
                  failedRecord.digest !== rejected.digest || failedRecord.state !== 'failed' ||
                  !failedRecord.error?.startsWith('REVISION_CONFLICT:')) continue
              const audit = options.ledger.getControl<{ calls?: AgentRunCallTicket[] }>(
                'run-failure-audit', run.runId)
              const selected: { attempt: PresentationCompileAttempt; revision: number }[] = []
              const covered = new Set<string>()
              for (const accepted of compileAttempts) {
                if (!matches(accepted) || accepted.toolCallId === rejected.toolCallId ||
                    accepted.operationId === rejected.operationId || accepted.draftId !== rejected.draftId ||
                    accepted.planId !== rejected.planId || accepted.sceneResourceId !== rejected.sceneResourceId ||
                    accepted.sceneHash !== rejected.sceneHash || accepted.expectedRevision <= rejected.expectedRevision ||
                    !accepted.targetSlideIds.some((id) => rejected.targetSlideIds.includes(id) && !covered.has(id))) continue
                const ticket = audit?.calls?.find((call) => call.toolCallId === accepted.toolCallId)
                if (!ticket || ticket.runId !== run.runId || ticket.newNativeOperation !== true ||
                    ticket.beginSequence <= candidate.failureSequence || ticket.toolName !== 'ppt_compile_scene' ||
                    !ticket.binding || !samePresentationBinding(ticket.binding, binding) ||
                    !samePresentationScope({ ...ticket.scope, workspaceId: ticket.workspaceId }, run.scope)) continue
                const committed = runtime.readOperationEvidence(opContext(accepted), 'ppt_compile_scene', opInput(accepted))
                const result = committed.result as { stageOnly?: boolean; draft?: PresentationDraft;
                  subject?: PresentationDraft['subject'] } | undefined
                if (committed.state !== 'committed' || committed.operationId !== accepted.operationId ||
                    committed.digest !== accepted.digest || result?.stageOnly !== true ||
                    result.draft?.draftId !== accepted.draftId || result.draft.rootTaskId !== run.runId ||
                    result.draft.planId !== accepted.planId || result.draft.revision !== accepted.expectedRevision + 1 ||
                    result.subject?.draftId !== accepted.draftId ||
                    result.subject.draftRevision !== result.draft.revision ||
                    result.subject.sceneHash !== accepted.sceneHash ||
                    !isDeepStrictEqual(result.draft.subject, result.subject) ||
                    !Array.isArray(result.draft.compiledSlideIds) ||
                    accepted.targetSlideIds.some((id) => !result.draft!.compiledSlideIds.includes(id))) continue
                selected.push({ attempt: accepted, revision: result.draft.revision })
                for (const id of accepted.targetSlideIds) covered.add(id)
                if (rejected.targetSlideIds.every((id) => covered.has(id))) break
              }
              if (rejected.targetSlideIds.some((id) => !covered.has(id))) continue
              const first = selected[0]!.attempt
              const scene = runtime.lifecycle.readJson(opContext(first), first.sceneResourceId)
              if (scene.kind !== 'scene' || scene.sha256 !== first.sceneHash) continue
              const completion = await runtime.readSavedCompletion(opContext(first), first.draftId)
              if (completion.draft.draftId !== first.draftId || completion.draft.planId !== first.planId ||
                  completion.plan.planId !== first.planId ||
                  selected.some((entry) => completion.draft.revision < entry.revision) ||
                  rejected.targetSlideIds.some((id) => !completion.draft.compiledSlideIds.includes(id)) ||
                  completion.save.destinationResourceId !== source.destinationResourceId ||
                  !existsSync(source.destinationPath) || sha(readFileSync(source.destinationPath)) !== completion.save.fileHash)
                continue
              const currentSource = sourceFor(run.runId)
              if (!samePresentationScope(currentSource.scope, run.scope) ||
                  !samePresentationBinding(currentSource.source.targetBinding ?? currentSource.source.binding, binding) ||
                  currentSource.sourceHash !== source.sourceHash || currentSource.promptHash !== source.promptHash ||
                  sha(currentSource.source.text) !== source.sourceHash || sha(currentSource.prompt) !== source.promptHash)
                return []
              const proof: PresentationCompileRecoveryProof = {
                schemaVersion: 1, authority: 'presentation-compile-revision',
                runId: run.runId, taskId: run.runId, rootTaskId: run.runId,
                scope: structuredClone(run.scope), binding: structuredClone(binding), authorizationBindingId,
                sourceResourceId: source.sourceResourceId, sourceHash: source.sourceHash, promptHash: source.promptHash,
                rejected: { toolCallId: rejected.toolCallId, beginSequence: candidate.beginSequence,
                  failureSequence: candidate.failureSequence, code: 'REVISION_CONFLICT', phase: 'compile-revision',
                  effect: 'none', operationId: rejected.operationId, digest: rejected.digest },
                accepted: { toolCallId: first.toolCallId, operationId: first.operationId,
                  digest: first.digest, draftId: first.draftId, planId: first.planId,
                  ...(selected.length > 1 ? { additionalOperations: selected.slice(1).map(({ attempt }) => ({
                    toolCallId: attempt.toolCallId, operationId: attempt.operationId, digest: attempt.digest,
                  })) } : {}) },
                completed: { draftId: completion.draft.draftId, planId: completion.plan.planId,
                  draftRevision: completion.draft.revision, readyReceiptId: completion.finalization.receiptId,
                  attestationId: completion.attestation.attestationId, saveReceiptId: completion.save.saveId,
                  savedDraftRevision: completion.save.savedDraftRevision, reopenedSuccessfully: true },
              }
              const proofId = randomUUID()
              options.ledger.putControl(PRESENTATION_COMPILE_RECOVERY_PROOFS, proofId, proof)
              proofs.push(proofId)
            } catch {

            }
            continue
          }
          if (candidate.authority === 'presentation-native-sample-admission') {
            if (!((candidate.toolName === 'ppt_prepare_native_sample' && candidate.code === 'UNKNOWN_RESOURCE') ||
                  (candidate.toolName === 'ppt_review_native_sample' && candidate.code === 'SAMPLE_REQUIRED'))) continue
            const rejected = options.ledger.getControl<NativeSampleRejectionReceipt>(
              PRESENTATION_NATIVE_SAMPLE_REJECTIONS, `${run.runId}:${candidate.toolCallId}`)
            const sample = store.get<NativeSampleRecord>('native-samples', run.runId)
            const approval = sample?.approvedToolCallId
              ? options.ledger.getControl<NativeSampleApprovalReceipt>(
                  PRESENTATION_NATIVE_SAMPLE_APPROVALS, `${run.runId}:${sample.approvedToolCallId}`)
              : undefined
            const receiptMatchesSource = (receipt: NativeSampleHostReceipt | undefined) =>
              !!receipt && receipt.version === 1 && receipt.runId === run.runId &&
              samePresentationScope(receipt.scope, run.scope) && samePresentationBinding(receipt.binding, binding) &&
              receipt.sourceResourceId === source.sourceResourceId &&
              receipt.sourceHash === source.sourceHash && receipt.promptHash === source.promptHash
            if (!receiptMatchesSource(rejected) || rejected!.toolCallId !== candidate.toolCallId ||
                rejected!.toolName !== candidate.toolName || rejected!.code !== candidate.code ||
                rejected!.effect !== 'none' || !sample || sample.runId !== run.runId ||
                sample.state !== 'approved' || !sample.approvedRevision || !sample.approvedToolCallId ||
                !sample.approvedPlanId || !receiptMatchesSource(approval) ||
                approval!.toolName !== 'ppt_review_native_sample' ||
                approval!.toolCallId !== sample.approvedToolCallId || approval!.sampleId !== sample.sampleId ||
                approval!.planId !== sample.approvedPlanId || approval!.workspaceId !== sample.workspaceId ||
                approval!.approvedRevision !== sample.approvedRevision ||
                (sample.approvedPlanId !== sample.planId &&
                  !sampleApprovalCarries(run.runId, sample.approvedPlanId, sample.planId))) continue
            const context: PresentationContext = { taskId: run.runId, rootTaskId: run.runId,
              runId: run.runId, actor: 'root-coordinator', authorizationBindingId,
              operationKey: sample.approvedToolCallId }
            for (const draft of drafts) {
              if (draft.mode !== 'new' || draft.planId !== sample.planId) continue
              let completion: Awaited<ReturnType<typeof runtime.readSavedCompletion>>
              try { completion = await runtime.readSavedCompletion(context, draft.draftId) }
              catch { continue }
              if (completion.draft.draftId !== draft.draftId || completion.plan.planId !== sample.planId ||
                  completion.draft.planId !== sample.planId ||
                  completion.save.destinationResourceId !== source.destinationResourceId ||
                  !existsSync(source.destinationPath) || sha(readFileSync(source.destinationPath)) !== completion.save.fileHash)
                continue
              const currentSource = sourceFor(run.runId)
              if (!samePresentationScope(currentSource.scope, run.scope) ||
                  !samePresentationBinding(currentSource.source.targetBinding ?? currentSource.source.binding, binding) ||
                  currentSource.sourceHash !== source.sourceHash || currentSource.promptHash !== source.promptHash ||
                  sha(currentSource.source.text) !== source.sourceHash || sha(currentSource.prompt) !== source.promptHash)
                return []
              const proof: PresentationNativeSampleRecoveryProof = {
                schemaVersion: 1, authority: 'presentation-native-sample-admission',
                runId: run.runId, taskId: run.runId, rootTaskId: run.runId,
                scope: structuredClone(run.scope), binding: structuredClone(binding), authorizationBindingId,
                sourceResourceId: source.sourceResourceId, sourceHash: source.sourceHash, promptHash: source.promptHash,
                rejected: { toolCallId: candidate.toolCallId, toolName: candidate.toolName, code: candidate.code,
                  beginSequence: candidate.beginSequence, failureSequence: candidate.failureSequence,
                  phase: 'native-sample-admission', effect: 'none' },
                accepted: { toolCallId: sample.approvedToolCallId, planId: sample.planId,
                  approvedPlanId: sample.approvedPlanId, sampleId: sample.sampleId,
                  workspaceId: sample.workspaceId, approvedRevision: sample.approvedRevision },
                completed: { draftId: completion.draft.draftId, planId: completion.plan.planId,
                  draftRevision: completion.draft.revision, readyReceiptId: completion.finalization.receiptId,
                  attestationId: completion.attestation.attestationId, saveReceiptId: completion.save.saveId,
                  savedDraftRevision: completion.save.savedDraftRevision, reopenedSuccessfully: true },
              }
              const proofId = randomUUID()
              options.ledger.putControl(PRESENTATION_NATIVE_SAMPLE_RECOVERY_PROOFS, proofId, proof)
              proofs.push(proofId)
              break
            }
            continue
          }
          if (candidate.authority === 'presentation-image2ppt-admission') {
            if (
              !isImage2PptAdmissionFailureCode(candidate.code) ||
              !isImage2PptAdmissionToolName(candidate.toolName)
            )
              continue
            const pub = await readVerifiedImage2PptPublication()
            if (!pub?.publishToolCallId) continue
            const currentSource = sourceFor(run.runId)
            if (
              !samePresentationScope(currentSource.scope, run.scope) ||
              currentSource.sourceHash !== source.sourceHash ||
              currentSource.promptHash !== source.promptHash ||
              sha(currentSource.source.text) !== source.sourceHash
            )
              return []
            const completed: PresentationImage2PptCompleted = {
              mode: 'image2ppt',
              planId: pub.planId,
              image2pptRunId: pub.image2pptRunId,
              approvedRevision: pub.approvedRevision,
              ledgerSha256: pub.receipt.ledgerSha256,
              targetRevision: pub.receipt.targetRevision,
              fileSha256: pub.receipt.fileSha256,
              reopenedSuccessfully: true,
            }
            const proof: PresentationImage2PptRecoveryProof = {
              schemaVersion: 1,
              authority: 'presentation-image2ppt-admission',
              runId: run.runId,
              taskId: run.runId,
              rootTaskId: run.runId,
              scope: structuredClone(run.scope),
              binding: structuredClone(binding),
              authorizationBindingId,
              sourceResourceId: source.sourceResourceId,
              sourceHash: source.sourceHash,
              promptHash: source.promptHash,
              rejected: {
                toolCallId: candidate.toolCallId,
                toolName: candidate.toolName,
                beginSequence: candidate.beginSequence,
                failureSequence: candidate.failureSequence,
                code: candidate.code,
                phase: 'image2ppt-admission',
                effect: 'none',
              },
              accepted: {
                toolCallId: pub.publishToolCallId,
                planId: pub.planId,
                image2pptRunId: pub.image2pptRunId,
                approvedRevision: pub.approvedRevision,
              },
              completed,
            }
            const proofId = randomUUID()
            options.ledger.putControl(PRESENTATION_IMAGE2PPT_RECOVERY_PROOFS, proofId, proof)
            proofs.push(proofId)
            continue
          }
          if (candidate.authority === 'presentation-publish-admission') {
            if (
              candidate.code !== 'INVALID_ATTESTATION' ||
              candidate.toolName !== 'ppt_publish_draft'
            )
              continue
            const rejected = publishRejections.find(
              (receipt) =>
                receiptMatches(receipt) &&
                receipt.phase === 'new-publish-page-check' &&
                receipt.effect === 'none' &&
                receipt.mode === 'new' &&
                receipt.context.operationKey === candidate.toolCallId &&
                receipt.code === candidate.code &&
                /^[a-f0-9]{64}$/.test(receipt.subjectHash) &&
                receipt.slideIds.length > 0,
            )
            if (!rejected) continue
            const operationInput = (receipt: PublishAdmissionReceipt) => ({
              draftId: receipt.draftId,
              expectedRevision: receipt.draftRevision,
              slideIds: receipt.slideIds,
              validationReceiptId: receipt.validationReceiptId,
            })
            const rejectedOperation = runtime.readOperationEvidence(
              rejected.context,
              'ppt_publish_draft',
              operationInput(rejected),
            )
            if (
              rejectedOperation.state !== 'failed' ||
              rejectedOperation.operationId !== rejected.operationId ||
              rejectedOperation.digest !== rejected.digest
            )
              continue
            for (const accepted of publishCommits) {
              if (
                !receiptMatches(accepted) ||
                accepted.phase !== 'new-publish-committed' ||
                accepted.effect !== 'committed' ||
                accepted.fresh !== true ||
                accepted.mode !== 'new' ||
                accepted.sequence <= rejected.sequence ||
                accepted.operationId === rejected.operationId ||
                accepted.context.operationKey === rejected.context.operationKey ||
                accepted.draftId !== rejected.draftId ||
                accepted.draftRevision !== rejected.draftRevision ||
                accepted.planId !== rejected.planId ||
                accepted.subjectHash !== rejected.subjectHash ||
                !rejected.slideIds.every((slideId) => accepted.slideIds.includes(slideId)) ||
                !accepted.commitId ||
                !accepted.targetRevision
              )
                continue
              const committed = runtime.readOperationEvidence(
                accepted.context,
                'ppt_publish_draft',
                operationInput(accepted),
              )
              const result = committed.result as
                | {
                    draft?: PresentationDraft
                    receipt?: { commitId?: string; targetRevision?: string }
                  }
                | undefined
              if (
                committed.state !== 'committed' ||
                committed.operationId !== accepted.operationId ||
                committed.digest !== accepted.digest ||
                result?.receipt?.commitId !== accepted.commitId ||
                result.receipt.targetRevision !== accepted.targetRevision ||
                result.draft?.draftId !== accepted.draftId ||
                result.draft.revision !== accepted.draftRevision ||
                result.draft.planId !== accepted.planId ||
                result.draft.mode !== 'new' ||
                result.draft.publishedRevision !== accepted.draftRevision ||
                sha(JSON.stringify(result.draft.subject)) !== accepted.subjectHash ||
                !accepted.slideIds.every((slideId) =>
                  result.draft!.visibleSlideIds.includes(slideId),
                )
              )
                continue
              const completion = await runtime.readSavedCompletion(
                accepted.context,
                accepted.draftId,
              )
              if (
                completion.draft.mode !== 'new' ||
                completion.draft.revision !== accepted.draftRevision ||
                completion.draft.publishedRevision !== accepted.draftRevision ||
                completion.plan.planId !== accepted.planId ||
                completion.draft.planId !== accepted.planId ||
                sha(JSON.stringify(completion.draft.subject)) !== accepted.subjectHash ||
                !accepted.slideIds.every((slideId) =>
                  completion.draft.visibleSlideIds.includes(slideId),
                ) ||
                completion.save.destinationResourceId !== source.destinationResourceId ||
                !existsSync(source.destinationPath) ||
                sha(readFileSync(source.destinationPath)) !== completion.save.fileHash
              )
                continue
              const currentSource = sourceFor(run.runId)
              if (
                !samePresentationScope(currentSource.scope, run.scope) ||
                !samePresentationBinding(
                  currentSource.source.targetBinding ?? currentSource.source.binding,
                  binding,
                ) ||
                currentSource.sourceHash !== source.sourceHash ||
                currentSource.promptHash !== source.promptHash ||
                sha(currentSource.source.text) !== source.sourceHash ||
                sha(currentSource.prompt) !== source.promptHash
              )
                return []
              const proof: PresentationPublishRecoveryProof = {
                schemaVersion: 1,
                authority: 'presentation-publish-admission',
                runId: run.runId,
                taskId: run.runId,
                rootTaskId: run.runId,
                scope: structuredClone(run.scope),
                binding: structuredClone(binding),
                authorizationBindingId,
                sourceResourceId: source.sourceResourceId,
                sourceHash: source.sourceHash,
                promptHash: source.promptHash,
                rejected: {
                  toolCallId: candidate.toolCallId,
                  operationId: rejected.operationId,
                  digest: rejected.digest,
                  beginSequence: candidate.beginSequence,
                  failureSequence: candidate.failureSequence,
                  code: 'INVALID_ATTESTATION',
                  phase: 'publish-admission',
                  effect: 'none',
                  mode: 'new',
                  draftId: rejected.draftId,
                  draftRevision: rejected.draftRevision,
                  planId: rejected.planId,
                  subjectHash: rejected.subjectHash,
                  slideIds: [...rejected.slideIds],
                  validationReceiptId: rejected.validationReceiptId,
                },
                accepted: {
                  toolCallId: accepted.context.operationKey,
                  operationId: accepted.operationId,
                  digest: accepted.digest,
                  draftId: accepted.draftId,
                  draftRevision: accepted.draftRevision,
                  planId: accepted.planId,
                  subjectHash: accepted.subjectHash,
                  slideIds: [...accepted.slideIds],
                  validationReceiptId: accepted.validationReceiptId,
                  commitId: accepted.commitId,
                  targetRevision: accepted.targetRevision,
                },
                completed: {
                  draftId: completion.draft.draftId,
                  planId: completion.plan.planId,
                  draftRevision: completion.draft.revision,
                  readyReceiptId: completion.finalization.receiptId,
                  attestationId: completion.attestation.attestationId,
                  saveReceiptId: completion.save.saveId,
                  savedDraftRevision: completion.save.savedDraftRevision,
                  reopenedSuccessfully: true,
                },
              }
              const proofId = randomUUID()
              options.ledger.putControl(PRESENTATION_PUBLISH_RECOVERY_PROOFS, proofId, proof)
              proofs.push(proofId)
              break
            }
            continue
          }
          if (candidate.authority === 'presentation-draft-admission') {
            if (
              (candidate.code !== 'INVALID_ARGUMENT' && candidate.code !== 'TARGET_REQUIRED') ||
              candidate.toolName !== 'ppt_create_draft'
            )
              continue
            const rejected = draftRejections.find(
              (receipt) =>
                receiptMatches(receipt) &&
                receipt.phase === 'draft-admission' &&
                receipt.effect === 'none' &&
                receipt.context.operationKey === candidate.toolCallId &&
                receipt.code === candidate.code &&
                typeof receipt.planId === 'string' &&
                receipt.planId === receipt.input?.planId,
            )
            if (!rejected) continue
            const rejectedOperation = runtime.readOperationEvidence(
              rejected.context,
              'ppt_create_draft',
              rejected.input,
            )
            if (
              rejectedOperation.state !== 'absent' ||
              rejectedOperation.operationId !== rejected.operationId ||
              rejectedOperation.digest !== rejected.digest
            )
              continue
            for (const accepted of draftRegistrations) {
              if (
                !receiptMatches(accepted) ||
                accepted.phase !== 'draft-registration' ||
                accepted.fresh !== true ||
                accepted.sequence <= rejected.sequence ||
                accepted.operationId === rejected.operationId ||
                accepted.planId !== rejected.planId
              )
                continue
              const committed = runtime.readOperationEvidence(accepted.context, 'ppt_create_draft', {
                planId: accepted.planId,
                mode: accepted.mode,
                ...(accepted.targetWorkspaceId
                  ? { targetWorkspaceId: accepted.targetWorkspaceId }
                  : {}),
                ...(accepted.baseRevision ? { baseRevision: accepted.baseRevision } : {}),
              })
              const createdDraft = committed.result as PresentationDraft | undefined
              if (
                committed.state !== 'committed' ||
                committed.operationId !== accepted.operationId ||
                committed.digest !== accepted.digest ||
                createdDraft?.draftId !== accepted.draftId ||
                createdDraft.planId !== accepted.planId
              )
                continue
              const completion = await runtime.readSavedCompletion(
                accepted.context,
                accepted.draftId,
              )
              if (
                completion.draft.draftId !== accepted.draftId ||
                completion.plan.planId !== accepted.planId ||
                completion.draft.planId !== accepted.planId ||
                completion.save.destinationResourceId !== source.destinationResourceId ||
                !existsSync(source.destinationPath) ||
                sha(readFileSync(source.destinationPath)) !== completion.save.fileHash
              )
                continue
              const currentSource = sourceFor(run.runId)
              if (
                !samePresentationScope(currentSource.scope, run.scope) ||
                !samePresentationBinding(
                  currentSource.source.targetBinding ?? currentSource.source.binding,
                  binding,
                ) ||
                currentSource.sourceHash !== source.sourceHash ||
                currentSource.promptHash !== source.promptHash ||
                sha(currentSource.source.text) !== source.sourceHash ||
                sha(currentSource.prompt) !== source.promptHash
              )
                return []
              const proof: PresentationDraftRecoveryProof = {
                schemaVersion: 1,
                authority: 'presentation-draft-admission',
                runId: run.runId,
                taskId: run.runId,
                rootTaskId: run.runId,
                scope: structuredClone(run.scope),
                binding: structuredClone(binding),
                authorizationBindingId,
                sourceResourceId: source.sourceResourceId,
                sourceHash: source.sourceHash,
                promptHash: source.promptHash,
                rejected: {
                  toolCallId: candidate.toolCallId,
                  operationId: rejected.operationId,
                  digest: rejected.digest,
                  beginSequence: candidate.beginSequence,
                  failureSequence: candidate.failureSequence,
                  code: candidate.code,
                  phase: 'draft-admission',
                  effect: 'none',
                  planId: rejected.planId,
                },
                accepted: {
                  toolCallId: accepted.context.operationKey,
                  operationId: accepted.operationId,
                  digest: accepted.digest,
                  planId: accepted.planId,
                  draftId: accepted.draftId,
                },
                completed: {
                  draftId: completion.draft.draftId,
                  planId: completion.plan.planId,
                  draftRevision: completion.draft.revision,
                  readyReceiptId: completion.finalization.receiptId,
                  attestationId: completion.attestation.attestationId,
                  saveReceiptId: completion.save.saveId,
                  savedDraftRevision: completion.save.savedDraftRevision,
                  reopenedSuccessfully: true,
                },
              }
              const proofId = randomUUID()
              options.ledger.putControl(PRESENTATION_DRAFT_RECOVERY_PROOFS, proofId, proof)
              proofs.push(proofId)
              break
            }
            continue
          }
          if (
            candidate.authority !== 'presentation-plan-grounding' ||
            (candidate.code !== 'SOURCE_UNVERIFIED' && candidate.code !== 'DATA_INVALID')
          )
            continue
          const rejected = rejections.find(
            (receipt) =>
              receiptMatches(receipt) &&
              /^[a-f0-9]{64}$/.test(receipt.proposalHash) &&
              receipt.phase === 'plan-grounding' &&
              receipt.effect === 'none' &&
              receipt.context.operationKey === candidate.toolCallId &&
              receipt.code === candidate.code,
          )
          if (!rejected) continue
          const rejectedOperation = runtime.readOperationEvidence(
            rejected.context,
            'ppt_register_plan',
            {
              proposalResourceId: rejected.proposalResourceId,
            },
          )
          if (
            rejectedOperation.state !== 'failed' ||
            rejectedOperation.operationId !== rejected.operationId ||
            rejectedOperation.digest !== rejected.digest
          )
            continue
          for (const accepted of registrations) {
            if (
              !receiptMatches(accepted) ||
              !/^[a-f0-9]{64}$/.test(accepted.proposalHash) ||
              accepted.phase !== 'plan-registration' ||
              accepted.fresh !== true ||
              accepted.sequence <= rejected.sequence ||
              accepted.operationId === rejected.operationId
            )
              continue
            const committed = runtime.readOperationEvidence(accepted.context, 'ppt_register_plan', {
              proposalResourceId: accepted.proposalResourceId,
            })
            if (
              committed.state !== 'committed' ||
              committed.operationId !== accepted.operationId ||
              committed.digest !== accepted.digest ||
              (committed.result as RegisteredPresentationPlan | undefined)?.planId !==
                accepted.planId
            )
              continue
            const draft = drafts.find((entry) => entry.planId === accepted.planId)
            let completed: PresentationPlanRecoveryProof['completed'] | undefined
            if (draft) {
              const completion = await runtime.readSavedCompletion(accepted.context, draft.draftId)
              if (
                completion.plan.planId !== accepted.planId ||
                JSON.stringify(committed.result) !== JSON.stringify(completion.plan) ||
                completion.save.destinationResourceId !== source.destinationResourceId ||
                !existsSync(source.destinationPath) ||
                sha(readFileSync(source.destinationPath)) !== completion.save.fileHash
              )
                continue
              completed = {
                draftId: completion.draft.draftId,
                planId: completion.plan.planId,
                draftRevision: completion.draft.revision,
                readyReceiptId: completion.finalization.receiptId,
                attestationId: completion.attestation.attestationId,
                saveReceiptId: completion.save.saveId,
                savedDraftRevision: completion.save.savedDraftRevision,
                reopenedSuccessfully: true,
              }
            } else {
              const pub = await readVerifiedImage2PptPublication()
              if (!pub || pub.planId !== accepted.planId) continue
              completed = {
                mode: 'image2ppt',
                planId: pub.planId,
                image2pptRunId: pub.image2pptRunId,
                approvedRevision: pub.approvedRevision,
                ledgerSha256: pub.receipt.ledgerSha256,
                targetRevision: pub.receipt.targetRevision,
                fileSha256: pub.receipt.fileSha256,
                reopenedSuccessfully: true,
              }
            }
            const currentSource = sourceFor(run.runId)
            if (
              !samePresentationScope(currentSource.scope, run.scope) ||
              currentSource.sourceHash !== source.sourceHash ||
              currentSource.promptHash !== source.promptHash ||
              sha(currentSource.source.text) !== source.sourceHash
            )
              return []
            const proof: PresentationPlanRecoveryProof = {
              schemaVersion: 1,
              authority: 'presentation-plan-grounding',
              runId: run.runId,
              taskId: run.runId,
              rootTaskId: run.runId,
              scope: structuredClone(run.scope),
              binding: structuredClone(binding),
              authorizationBindingId,
              sourceResourceId: source.sourceResourceId,
              sourceHash: source.sourceHash,
              promptHash: source.promptHash,
              rejected: {
                toolCallId: candidate.toolCallId,
                operationId: rejected.operationId,
                digest: rejected.digest,
                beginSequence: candidate.beginSequence,
                failureSequence: candidate.failureSequence,
                code: candidate.code,
                phase: 'plan-grounding',
                effect: 'none',
              },
              accepted: {
                toolCallId: accepted.context.operationKey,
                operationId: accepted.operationId,
                digest: accepted.digest,
                planId: accepted.planId,
              },
              completed,
            }
            const proofId = randomUUID()
            options.ledger.putControl(PRESENTATION_PLAN_RECOVERY_PROOFS, proofId, proof)
            proofs.push(proofId)
            break
          }
        }
        return proofs
      } catch {
        return []
      }
    },
    async fenceRun(run: RuntimeRun | string) {
      const runId = typeof run === 'string' ? run : run.runId
      stopped.add(runId)
      releaseRunPreviews(runId)
      runAbort.get(runId)?.abort(new Error('TASK_STOPPING'))
      let state: 'revoked' | 'unknown' = 'revoked'
      for (const runtime of factory.values())
        if ((await runtime.fenceRun(runId)).state === 'unknown') state = 'unknown'
      return { state }
    },
    async settleRun(run: RuntimeRun | string) {
      const runId = typeof run === 'string' ? run : run.runId
      settled.add(runId)
      releaseRunPreviews(runId)
      runAbort.get(runId)?.abort(new Error('TASK_SETTLED'))
      runAbort.delete(runId)
      let state: 'released' | 'unknown' = 'released'
      for (const runtime of factory.values())
        if ((await runtime.settleRun(runId)).state === 'unknown') state = 'unknown'
      const source = options.ledger.getControl<SourceRecord>('presentation-sources', runId)
      if (source) {
        const fd = locks.get(source.destinationResourceId)
        if (fd !== undefined) {
          closeSync(fd)
          locks.delete(source.destinationResourceId)
        }
        const path = lockPaths.get(source.destinationResourceId)
        if (path && existsSync(path)) unlinkSync(path)
        lockPaths.delete(source.destinationResourceId)
      }
      sourceLoads.delete(runId)
      taskScopes.delete(runId)
      fontManifestByRun.delete(runId)
      runIds.delete(runId)
      return { state }
    },
    async close() {
      for (const runtime of factory.values())
        for (const runId of runIds) {
          stopped.add(runId)
          releaseRunPreviews(runId)
          runAbort.get(runId)?.abort(new Error('HOST_SHUTDOWN'))
          await runtime.fenceRun(runId)
        }
      for (const [resourceId, fd] of locks) {
        closeSync(fd)
        locks.delete(resourceId)
        const path = lockPaths.get(resourceId)
        if (path && existsSync(path)) unlinkSync(path)
        lockPaths.delete(resourceId)
      }
    },
  }
}
