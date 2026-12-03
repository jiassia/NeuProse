import { createHash } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import type { OpenedPptx } from '@neuprose/pptx-engine'
import type { RenderSlide } from '@neuprose/pptx-render'
import type {
  PresentationAttestation,
  PresentationDraft,
  PresentationSubject,
  SceneNativeResult,
} from '@neuprose/pipelines/slides'
import { slidesAuthorityRevision } from './agent-workspace'
import {
  broadcastNativeDraftPreview,
  clearNativeDraftPreview,
  hideNativeDraftPreview,
  openAndBuildProgressiveSlides,
  type Session,
} from './session-state'

interface PreviewPage {
  pageHash: string | undefined
  checkedRevision?: number
  visualFailed?: boolean
  slide: RenderSlide

  opened: OpenedPptx
}

export interface NativeDraftPreviewState {
  runId: string
  draftId: string
  targetRevision: string
  latestRevision: number
  nativeRef: string
  artifactHash: string
  pages: Map<string, PreviewPage>
  visible: boolean
}

const digest = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex')
const hashPattern = /^[a-f0-9]{64}$/i
const subjectFields: ReadonlyArray<keyof PresentationSubject> = [
  'draftId', 'draftRevision', 'sceneHash', 'ledgerHash', 'planHash', 'policyHash',
  'nativeArtifactHash', 'assetManifestHash', 'fontManifestHash', 'compilerVersion',
  'rendererVersion', 'capabilityHash',
]

export interface NativeDraftPreviewInput {
  session: Session
  runId: string
  artifactPath: string

  artifactBytes?: Uint8Array

  draft: PresentationDraft

  expectedTargetRevision: string

  isCurrent(): boolean

  updatedSlideId?: string

  compiled?: SceneNativeResult
}

export interface CheckedNativeDraftPreviewInput extends NativeDraftPreviewInput {

  proof: PresentationAttestation
}

function admissibleDraft(input: NativeDraftPreviewInput): boolean {
  const { draft } = input
  const subject = draft.subject
  return !!input.runId && draft.rootTaskId === input.runId && draft.mode === 'new' &&
    !!draft.nativeRef && !!subject && subject.draftId === draft.draftId &&
    subject.draftRevision === draft.revision && hashPattern.test(subject.nativeArtifactHash) &&
    hashPattern.test(input.expectedTargetRevision) && draft.compiledSlideIds.length > 0 &&
    new Set(draft.orderedSlideIds).size === draft.orderedSlideIds.length &&
    new Set(draft.compiledSlideIds).size === draft.compiledSlideIds.length &&
    draft.compiledSlideIds.every((id) => draft.orderedSlideIds.includes(id))
}

function admissibleProof(input: CheckedNativeDraftPreviewInput): boolean {
  const { draft, proof } = input
  const subject = draft.subject!
  const pages = proof.coveredSlideIds
  if (proof.issuedBy !== 'host-verifier' || proof.status !== 'passed' ||
      !proof.requiredCheckIds.length || !pages.length || new Set(pages).size !== pages.length ||
      proof.unresolvedRequirementIds.length ||
      subjectFields.some((field) => subject[field] !== proof.subject?.[field]) ||
      pages.some((id) => !draft.orderedSlideIds.includes(id) || !draft.compiledSlideIds.includes(id)) ||
      proof.requiredCheckIds.some((id) => !proof.checks.some((check) =>
        check.id === id && check.status === 'passed' && pages.every((page) => check.coveredSlideIds.includes(page))
      ))) return false
  if (proof.scope.kind === 'deck')
    return pages.length === draft.orderedSlideIds.length &&
      draft.orderedSlideIds.every((id) => pages.includes(id))
  return proof.scope.kind === 'pages' && proof.scope.slideIds.length === pages.length &&
    new Set(proof.scope.slideIds).size === pages.length &&
    proof.scope.slideIds.every((id) => pages.includes(id))
}

function current(input: NativeDraftPreviewInput): boolean {
  try {
    return input.isCurrent() && slidesAuthorityRevision(input.session) === input.expectedTargetRevision
  } catch {
    return false
  }
}

function projectedPages(draft: PresentationDraft, state: NativeDraftPreviewState) {
  return draft.orderedSlideIds.flatMap((slideId, pageIndex) => {
    const page = state.pages.get(slideId)
    return page ? [{
      slideId, pageIndex, slide: page.slide,
      status: page.visualFailed ? 'needs-refinement' as const :
        page.checkedRevision === undefined ? 'draft' as const : 'checked' as const,
      ...(page.checkedRevision === undefined ? {} : { checkedRevision: page.checkedRevision }),
    }] : []
  })
}

export function reportNativeDraftVisualFailures(
  input: NativeDraftPreviewInput & { failedSlideIds: readonly string[] },
): boolean {
  if (!admissibleDraft(input) || !current(input) || !input.failedSlideIds.length) return false
  const { session, draft, runId } = input
  const state = session.nativeDraftPreviewState
  if (!state || !state.visible || state.runId !== runId || state.draftId !== draft.draftId ||
      state.targetRevision !== input.expectedTargetRevision || state.latestRevision !== draft.revision ||
      state.nativeRef !== draft.nativeRef || state.artifactHash !== draft.subject!.nativeArtifactHash)
    return false
  let updatedSlideId: string | undefined
  for (const id of input.failedSlideIds) {
    const page = state.pages.get(id)
    if (!page || !draft.compiledSlideIds.includes(id) || page.visualFailed) continue
    const { checkedRevision: _stale, ...unchanged } = page
    state.pages.set(id, { ...unchanged, visualFailed: true })
    updatedSlideId = id
  }
  if (!updatedSlideId || !current(input)) return false
  return broadcastNativeDraftPreview(session, {
    runId, draftId: draft.draftId, revision: draft.revision, updatedSlideId,
    pages: projectedPages(draft, state),
  }, () => current(input))
}

export async function showCompiledNativeDraftPreview(input: NativeDraftPreviewInput): Promise<boolean> {
  return showNativeDraftPreview(input)
}

export async function showCheckedNativeDraftPreview(input: CheckedNativeDraftPreviewInput): Promise<boolean> {
  if (!admissibleDraft(input) || !admissibleProof(input)) return false
  return showNativeDraftPreview(input, input.proof)
}

async function showNativeDraftPreview(
  input: NativeDraftPreviewInput,
  proof?: PresentationAttestation,
): Promise<boolean> {
  if (!admissibleDraft(input) || !current(input)) return false
  const { session, draft, runId } = input
  const artifactHash = draft.subject!.nativeArtifactHash
  let state = session.nativeDraftPreviewState
  if (!state || state.runId !== runId || state.draftId !== draft.draftId ||
      state.targetRevision !== input.expectedTargetRevision) {
    clearNativeDraftPreview(session)
    state = {
      runId, draftId: draft.draftId, targetRevision: input.expectedTargetRevision,
      latestRevision: draft.revision, nativeRef: draft.nativeRef, artifactHash, pages: new Map(),
      visible: false,
    }
    session.nativeDraftPreviewState = state
  } else {
    if (draft.revision < state.latestRevision) return false
    if (draft.revision === state.latestRevision &&
        (state.nativeRef !== draft.nativeRef || state.artifactHash !== artifactHash)) return false
    if (draft.revision > state.latestRevision) {
      hideNativeDraftPreview(session)
      state.latestRevision = draft.revision
      state.nativeRef = draft.nativeRef
      state.artifactHash = artifactHash
    }
  }
  const expectedState = state
  const stillCurrent = () => session.nativeDraftPreviewState === expectedState &&
    expectedState.latestRevision === draft.revision && expectedState.nativeRef === draft.nativeRef &&
    expectedState.artifactHash === artifactHash && current(input)
  try {
    const bytes = input.artifactBytes ? Uint8Array.from(input.artifactBytes) : new Uint8Array(await readFile(input.artifactPath))
    if (!stillCurrent() || digest(bytes) !== artifactHash) return false
    const compiled = input.compiled
    const reusable = compiled && compiled.artifactHash === artifactHash &&
      digest(compiled.bytes) === artifactHash &&
      compiled.renderTrees.length === draft.orderedSlideIds.length &&
      compiled.opened.deck.slides.length === draft.orderedSlideIds.length &&
      compiled.renderTrees.every((page, index) =>
        page.slideId === draft.orderedSlideIds[index] && !!page.mediaOwner &&
        page.tree.partPath === compiled.opened.deck.slides[index]?.path)
    const built = reusable ? undefined : await openAndBuildProgressiveSlides(bytes, session.fitWidthPx)
    if (!stillCurrent() || (built && built.slides.length !== draft.orderedSlideIds.length)) return false

    const pages = new Map<string, PreviewPage>()
    for (const id of draft.compiledSlideIds) {
      const index = draft.orderedSlideIds.indexOf(id)
      const compiledPage = reusable ? compiled.renderTrees[index] : undefined
      const slide = compiledPage?.tree ?? built?.slides[index]
      const opened = compiledPage?.mediaOwner ?? built?.opened
      if (!slide || !opened) return false
      const pageHash = draft.pageDependencyHashes?.[id]
      const prior = expectedState.pages.get(id)
      const newlyChecked = proof?.coveredSlideIds.includes(id) === true
      if (!newlyChecked && prior && (prior.checkedRevision !== undefined || prior.visualFailed) &&
          pageHash && prior.pageHash === pageHash) {

        pages.set(id, prior)
      } else {
        pages.set(id, {
          pageHash, slide, opened,
          ...(newlyChecked ? { checkedRevision: draft.revision } : {}),
        })
      }
    }
    if (!stillCurrent()) return false
    expectedState.pages = pages
    const projected = projectedPages(draft, expectedState)
    if (!projected.length || !stillCurrent()) return false
    const preferred = input.updatedSlideId ?? proof?.coveredSlideIds.at(-1)
    const updatedSlideId = preferred && pages.has(preferred) ? preferred : projected.at(-1)!.slideId
    return broadcastNativeDraftPreview(session, {
      runId, draftId: draft.draftId, revision: draft.revision, updatedSlideId, pages: projected,
    }, stillCurrent)
  } catch {

    return false
  }
}

export function releaseNativeDraftPreview(session: Session, runId: string): void {
  clearNativeDraftPreview(session, runId)
}
