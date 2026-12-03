import type { NativeRefinementComparison, NativeVisualFinding, NativeVisualPageResult } from './native-visual-review'

export const MAX_NATIVE_REFINEMENT_COMPARISONS = 2

export interface NativeRefinementAttempt {
  revision: number
  imageSha256: string
  comparison: NativeRefinementComparison
}

export interface NativeCompletedRefinementRound {
  completedRevision: number
  completedImageSha256: string
  attempts: NativeRefinementAttempt[]
}

export interface NativeRefinementPageState {
  status: 'pending' | 'completed'
  requestedRevision: number
  requestedImageSha256: string
  baselineSnapshotId?: string
  findings: NativeVisualFinding[]
  attempts?: NativeRefinementAttempt[]
  completedRounds?: NativeCompletedRefinementRound[]
  completedRevision?: number
  completedImageSha256?: string
}

export interface NativeRefinementState {
  version: 1
  runId: string
  draftId: string
  pages: Record<string, NativeRefinementPageState>
}

export type NativeRefinementReason =
  | 'new-findings'
  | 'revision-unchanged'
  | 'image-unchanged'
  | 'review-not-fresh'
  | 'review-not-passed'
  | 'baseline-unavailable'
  | 'comparison-required'
  | 'comparison-unchanged'
  | 'comparison-worsened'
  | 'comparison-uncertain'
  | 'comparison-not-run'
  | 'comparison-limit'
  | 'refined'
  | 'not-required'

export interface NativeRefinementDecision {
  slideId: string
  needsRefinement: boolean
  reason: NativeRefinementReason
  requestedRevision?: number
  requestedImageSha256?: string
  comparison?: NativeRefinementComparison
  attempts?: number
  findings: NativeVisualFinding[]
}

const hashPattern = /^[a-f0-9]{64}$/
const snapshotPattern = /^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/
const validId = (value: unknown): value is string => typeof value === 'string' && value.trim().length > 0
const validRevision = (value: unknown): value is number => Number.isSafeInteger(value) && (value as number) >= 0
const validHash = (value: unknown): value is string => typeof value === 'string' && hashPattern.test(value)

export const isCurrentNativeReview = (page: NativeVisualPageResult, revision: number): boolean =>
  page.reviewedRevision === undefined ? page.cached !== true : page.reviewedRevision === revision
export const validNativeRefinementSnapshotId = (value: unknown): value is string =>
  typeof value === 'string' && snapshotPattern.test(value)

function cloneFindings(findings: readonly NativeVisualFinding[]): NativeVisualFinding[] {
  return findings.map((finding) => ({ ...finding, elementIds: [...finding.elementIds] }))
}

function validFinding(finding: NativeVisualFinding): boolean {
  return !!finding && typeof finding === 'object' &&
    (finding.severity === 'major' || finding.severity === 'minor') && validId(finding.category) &&
    validId(finding.location) && validId(finding.problem) && validId(finding.suggestion) &&
    Array.isArray(finding.elementIds) && finding.elementIds.every(validId)
}

function decisionFindings(page: NativeVisualPageResult, previous: readonly NativeVisualFinding[]): NativeVisualFinding[] {
  const findings = cloneFindings(previous)
  if (page.status !== 'failed' || !Array.isArray(page.issues)) return findings
  for (const issue of page.issues) {
    if (!validFinding(issue) || findings.some((item) =>
      item.severity === issue.severity && item.category === issue.category && item.location === issue.location &&
      item.problem === issue.problem && item.suggestion === issue.suggestion &&
      item.elementIds.length === issue.elementIds.length &&
      item.elementIds.every((id, index) => id === issue.elementIds[index]))) continue
    findings.push({ ...issue, elementIds: [...issue.elementIds] })
  }
  return findings
}

function validComparison(comparison: NativeRefinementComparison, expectedCount: number): boolean {
  if (!comparison || !['improved', 'unchanged', 'worsened', 'uncertain', 'not-run'].includes(comparison.status) ||
      !Array.isArray(comparison.findings)) return false
  if (comparison.status === 'not-run') return comparison.findings.length === 0 && validId(comparison.reason)
  if (comparison.findings.length !== expectedCount || comparison.reason !== undefined) return false
  const seen = new Set<number>()
  for (const item of comparison.findings) {
    if (!item || !Number.isSafeInteger(item.index) || item.index < 0 || item.index >= expectedCount ||
        seen.has(item.index) || !validId(item.evidence) ||
        !['resolved', 'improved', 'unchanged', 'worsened', 'uncertain'].includes(item.outcome)) return false
    seen.add(item.index)
  }

  if (comparison.status === 'improved' &&
      comparison.findings.some((item) => item.outcome !== 'resolved' && item.outcome !== 'improved')) return false
  return true
}

function validAttempts(
  attempts: unknown,
  requestedRevision: number,
  requestedImageSha256: string,
  findingsCount: number,
): attempts is NativeRefinementAttempt[] {
  return Array.isArray(attempts) && attempts.length <= MAX_NATIVE_REFINEMENT_COMPARISONS &&
    attempts.every((attempt) => !!attempt && validRevision(attempt.revision) &&
      attempt.revision > requestedRevision && validHash(attempt.imageSha256) &&
      attempt.imageSha256 !== requestedImageSha256 && validComparison(attempt.comparison, findingsCount))
}

function validCompletedRounds(page: NativeRefinementPageState): boolean {
  if (page.completedRounds === undefined) return true
  if (!Array.isArray(page.completedRounds) || page.completedRounds.length > 400 || !page.baselineSnapshotId)
    return false
  let lastRevision = page.requestedRevision
  for (const round of page.completedRounds) {
    if (!round || !validRevision(round.completedRevision) || round.completedRevision <= lastRevision ||
        !validHash(round.completedImageSha256) || round.completedImageSha256 === page.requestedImageSha256 ||
        !validAttempts(round.attempts, page.requestedRevision, page.requestedImageSha256, page.findings.length) ||
        round.attempts.some((attempt) => attempt.revision <= lastRevision || attempt.revision > round.completedRevision))
      return false
    const last = round.attempts.at(-1)
    if (!last || last.revision !== round.completedRevision || last.imageSha256 !== round.completedImageSha256 ||
        last.comparison.status !== 'improved') return false
    lastRevision = round.completedRevision
  }
  return !page.attempts?.some((attempt) => attempt.revision <= lastRevision)
}

export function canStartNativeRefinementRound(
  prior: NativeRefinementPageState,
  revision: number,
  imageSha256: unknown,
): boolean {
  if (prior.status !== 'completed' || !validNativeRefinementSnapshotId(prior.baselineSnapshotId) ||
      !validRevision(prior.requestedRevision) || !validHash(prior.requestedImageSha256) ||
      !Array.isArray(prior.findings) || !prior.findings.length ||
      !prior.findings.every((finding) => validFinding(finding) && finding.severity === 'minor') ||
      !validRevision(prior.completedRevision) || prior.completedRevision <= prior.requestedRevision ||
      !validHash(prior.completedImageSha256) || prior.completedImageSha256 === prior.requestedImageSha256 ||
      !validRevision(revision) || revision <= prior.completedRevision || !validHash(imageSha256) ||
      imageSha256 === prior.completedImageSha256 ||
      !validAttempts(prior.attempts, prior.requestedRevision, prior.requestedImageSha256, prior.findings.length) ||
      !validCompletedRounds(prior) || (prior.completedRounds?.length ?? 0) >= 400)
    return false
  const priorRoundRevision = prior.completedRounds?.at(-1)?.completedRevision ?? prior.requestedRevision
  if (!validRevision(priorRoundRevision) || prior.attempts.some((attempt) =>
    attempt.revision <= priorRoundRevision || attempt.revision > prior.completedRevision!)) return false
  const last = prior.attempts.at(-1)
  return !!last && last.revision === prior.completedRevision &&
    last.imageSha256 === prior.completedImageSha256 && last.comparison.status === 'improved'
}

function cloneAttempts(attempts: readonly NativeRefinementAttempt[]): NativeRefinementAttempt[] {
  return attempts.map((attempt) => ({ ...attempt,
    comparison: { ...attempt.comparison, findings: attempt.comparison.findings.map((finding) => ({ ...finding })) } }))
}

function validateState(state: NativeRefinementState, runId: string, draftId: string): void {
  if (!state || state.version !== 1 || state.runId !== runId || state.draftId !== draftId ||
      !state.pages || typeof state.pages !== 'object' || Array.isArray(state.pages))
    throw new Error('Invalid native refinement state or subject')
  for (const [slideId, page] of Object.entries(state.pages)) {
    if (!validId(slideId) || !page || (page.status !== 'pending' && page.status !== 'completed') ||
        !validRevision(page.requestedRevision) || !validHash(page.requestedImageSha256) ||
        (page.baselineSnapshotId !== undefined && !validNativeRefinementSnapshotId(page.baselineSnapshotId)) ||
        !Array.isArray(page.findings) || !page.findings.length ||
        !page.findings.every((finding) => validFinding(finding) && finding.severity === 'minor') ||
        (page.attempts !== undefined &&
          !validAttempts(page.attempts, page.requestedRevision, page.requestedImageSha256, page.findings.length)))
      throw new Error('Invalid native refinement page state')

    if (!validCompletedRounds(page)) throw new Error('Invalid native refinement round history')
    if (page.status === 'completed' &&
        (!validRevision(page.completedRevision) || page.completedRevision <= page.requestedRevision ||
         !validHash(page.completedImageSha256) || page.completedImageSha256 === page.requestedImageSha256))
      throw new Error('Invalid completed native refinement evidence')
    if (page.status === 'pending' &&
        (page.completedRevision !== undefined || page.completedImageSha256 !== undefined))
      throw new Error('Invalid pending native refinement evidence')
  }
}

export function advanceNativeRefinement(input: {
  runId: string
  draftId: string
  revision: number
  pages: readonly NativeVisualPageResult[]
  previous?: NativeRefinementState
  baselines?: readonly { slideId: string; snapshotId: string }[]
  comparisons?: readonly { slideId: string; result: NativeRefinementComparison }[]
  unavailableBaselines?: readonly string[]
}): { state: NativeRefinementState; decisions: NativeRefinementDecision[] } {
  const { runId, draftId, revision, pages, previous } = input
  if (!validId(runId) || !validId(draftId) || !validRevision(revision) || !Array.isArray(pages) ||
      pages.some((page) => !page || !validId(page.slideId)) ||
      new Set(pages.map((page) => page.slideId)).size !== pages.length ||
      (input.baselines && (new Set(input.baselines.map((item) => item.slideId)).size !== input.baselines.length ||
        input.baselines.some((item) => !validId(item.slideId) || !validNativeRefinementSnapshotId(item.snapshotId)))) ||
      (input.comparisons && (new Set(input.comparisons.map((item) => item.slideId)).size !== input.comparisons.length ||
        input.comparisons.some((item) => !validId(item.slideId)))))
    throw new Error('Invalid native refinement subject or pages')
  if (previous) validateState(previous, runId, draftId)

  const nextPages = Object.create(null) as Record<string, NativeRefinementPageState>
  for (const [id, page] of Object.entries(previous?.pages ?? {}))
    nextPages[id] = { ...page, findings: cloneFindings(page.findings),
      ...(page.attempts ? { attempts: cloneAttempts(page.attempts) } : {}),
      ...(page.completedRounds ? { completedRounds: page.completedRounds.map((round) => ({
        ...round, attempts: cloneAttempts(round.attempts),
      })) } : {}) }
  const decisions: NativeRefinementDecision[] = []
  for (const page of pages) {
    let prior = Object.hasOwn(nextPages, page.slideId) ? nextPages[page.slideId] : undefined
    if (prior && (revision < prior.requestedRevision ||
        revision < (prior.completedRounds?.at(-1)?.completedRevision ?? prior.requestedRevision) ||
        prior.attempts?.some((attempt) => revision < attempt.revision) ||
        (prior.status === 'completed' && revision < prior.completedRevision!)))
      throw new Error('Native refinement state is newer than the current draft')

    const reviewPassed = page.status === 'passed' && page.modelPassed === true &&
      validHash(page.imageSha256) && Array.isArray(page.issues) &&
      page.issues.every(validFinding) && !page.issues.some((issue: NativeVisualFinding) => issue.severity === 'major')
    if (page.status === 'passed' && !reviewPassed)
      throw new Error('Invalid passed native visual review evidence')
    const baseline = input.baselines?.find((item) => item.slideId === page.slideId)?.snapshotId
    if (!prior) {

      if (page.status === 'failed') {
        decisions.push({ slideId: page.slideId, needsRefinement: true, reason: 'review-not-passed',
          findings: decisionFindings(page, []) })
        continue
      }
      const findings = reviewPassed ? page.issues.filter((issue: NativeVisualFinding) => issue.severity === 'minor') : []
      if (!findings.length) {
        decisions.push({ slideId: page.slideId, needsRefinement: false, reason: 'not-required', findings: [] })
        continue
      }
      prior = { status: 'pending', requestedRevision: revision, requestedImageSha256: page.imageSha256!,
        ...(baseline ? { baselineSnapshotId: baseline } : {}), findings: cloneFindings(findings), attempts: [] }
      nextPages[page.slideId] = prior
      decisions.push({ slideId: page.slideId, needsRefinement: true, reason: 'new-findings',
        requestedRevision: revision, requestedImageSha256: prior.requestedImageSha256,
        findings: cloneFindings(prior.findings), attempts: 0 })
      continue
    }

    if (!prior.baselineSnapshotId && baseline && revision === prior.requestedRevision &&
        page.imageSha256 === prior.requestedImageSha256) {
      prior.baselineSnapshotId = baseline
    }
    const lastAttempt = prior.attempts?.at(-1)
    const completedAttempt = lastAttempt && lastAttempt.revision === prior.completedRevision &&
      lastAttempt.imageSha256 === prior.completedImageSha256 && lastAttempt.comparison.status === 'improved'
      ? lastAttempt : undefined
    if (prior.status === 'completed' && prior.baselineSnapshotId && completedAttempt &&
        input.unavailableBaselines?.includes(page.slideId)) {
      decisions.push({ slideId: page.slideId, needsRefinement: true, reason: 'baseline-unavailable',
        findings: decisionFindings(page, prior.findings), attempts: prior.attempts?.length ?? 0 })
      continue
    }
    if (prior.status === 'completed' && prior.baselineSnapshotId && completedAttempt &&
        page.imageSha256 === prior.completedImageSha256) {
      const currentReview = isCurrentNativeReview(page, revision)
      decisions.push({ slideId: page.slideId, needsRefinement: !reviewPassed || !currentReview,
        reason: !reviewPassed ? 'review-not-passed' : currentReview ? 'refined' : 'review-not-fresh',
        findings: decisionFindings(page, prior.findings) })
      continue
    }
    if (prior.status === 'completed' && canStartNativeRefinementRound(prior, revision, page.imageSha256)) {

      const round: NativeCompletedRefinementRound = {
        completedRevision: prior.completedRevision!, completedImageSha256: prior.completedImageSha256!,
        attempts: cloneAttempts(prior.attempts!),
      }
      const { completedRevision: _revision, completedImageSha256: _hash, ...pending } = prior
      prior = { ...pending, status: 'pending', attempts: [], completedRounds: [...(prior.completedRounds ?? []), round] }
      nextPages[page.slideId] = prior
    } else if (prior.status === 'completed') {
      if (completedAttempt && prior.baselineSnapshotId &&
          (!validHash(page.imageSha256) || revision <= prior.completedRevision!)) {
        decisions.push({ slideId: page.slideId, needsRefinement: true,
          reason: !validHash(page.imageSha256) ? 'review-not-passed' : 'revision-unchanged',
          findings: decisionFindings(page, prior.findings), attempts: prior.attempts?.length ?? 0 })
        continue
      }
      if (completedAttempt && (prior.completedRounds?.length ?? 0) >= 400) {
        decisions.push({ slideId: page.slideId, needsRefinement: true, reason: 'comparison-limit',
          findings: decisionFindings(page, prior.findings), attempts: prior.attempts?.length ?? 0 })
        continue
      }

      const { completedRevision: _revision, completedImageSha256: _hash, ...pending } = prior
      prior = { ...pending, status: 'pending' }
      nextPages[page.slideId] = prior
    }

    const sameRevisionChangedPixels = prior.attempts?.some((attempt) =>
      attempt.revision === revision && attempt.imageSha256 !== page.imageSha256)
    let reason: NativeRefinementReason = !reviewPassed ? 'review-not-passed'
      : revision <= (prior.completedRounds?.at(-1)?.completedRevision ?? prior.requestedRevision) ? 'revision-unchanged'
        : sameRevisionChangedPixels ? 'revision-unchanged'
        : page.imageSha256 === prior.requestedImageSha256 ? 'image-unchanged'
          : !isCurrentNativeReview(page, revision) ? 'review-not-fresh'
            : !prior.baselineSnapshotId || input.unavailableBaselines?.includes(page.slideId)
              ? 'baseline-unavailable' : 'comparison-required'
    let comparison: NativeRefinementComparison | undefined
    if (reason === 'comparison-required') {
      const attempts = prior.attempts ?? []
      const existing = attempts.find((attempt) => attempt.revision === revision && attempt.imageSha256 === page.imageSha256)
      comparison = existing?.comparison
      const supplied = input.comparisons?.find((item) => item.slideId === page.slideId)?.result
      if (!existing && attempts.length < MAX_NATIVE_REFINEMENT_COMPARISONS && supplied) {
        if (!validComparison(supplied, prior.findings.length)) throw new Error('Invalid native refinement comparison')
        comparison = supplied
        prior.attempts = [...attempts, { revision, imageSha256: page.imageSha256!, comparison: supplied }]
      }
      if (comparison?.status === 'improved') {
        reason = 'refined'
        prior.status = 'completed'
        prior.completedRevision = revision
        prior.completedImageSha256 = page.imageSha256
      } else if (attempts.length >= MAX_NATIVE_REFINEMENT_COMPARISONS && !existing) {
        reason = 'comparison-limit'
      } else if (comparison) {
        reason = `comparison-${comparison.status}` as NativeRefinementReason
      }
    }
    decisions.push({ slideId: page.slideId, needsRefinement: reason !== 'refined', reason,
      requestedRevision: prior.requestedRevision, requestedImageSha256: prior.requestedImageSha256,
      findings: decisionFindings(page, prior.findings), attempts: prior.attempts?.length ?? 0,
      ...(comparison ? { comparison } : {}) })
  }
  return { state: { version: 1, runId, draftId, pages: nextPages }, decisions }
}
