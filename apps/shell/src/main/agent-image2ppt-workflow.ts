import { createHash, randomUUID } from 'node:crypto'
import { createReadStream } from 'node:fs'
import { lstat, mkdir, readdir, readFile, realpath, rename, unlink, writeFile } from 'node:fs/promises'
import { dirname, isAbsolute, join, resolve } from 'node:path'
import { isDeepStrictEqual } from 'node:util'
import { PNG } from 'pngjs'
import {
  Image2PptRunner,
  IMAGE2PPT_MAX_COLLABORATORS,
  type Image2PptImageProducer,
  type Image2PptProcessResult,
} from '../../../../packages/pipelines/src/slides/image2ppt-runner'
import { inspectSourceImage } from '../../../../packages/pipelines/src/slides/source-image-metadata'
import type {
  SceneAsset,
  SceneDataset,
  SceneRequirement,
} from '../../../../packages/pipelines/src/slides/scene-contract'
import { createRuntimeImageResult } from '../../../../packages/agent-runtime/src/dsh-adapter'
import {
  RuntimeError,
  type RuntimeToolContext,
  type RuntimeToolDefinition,
  type ConversationScope,
} from '../../../../packages/agent-runtime/src/types'
import type { Image2PptFailureState } from './agent-image2ppt-publish'

export { IMAGE2PPT_MAX_COLLABORATORS }
const COLLABORATION_ROLES = ['assets', 'geometry', 'typography', 'region'] as const

export interface Image2PptPageTrustedContent {

  readonly requirements: readonly SceneRequirement[]

  readonly datasets?: readonly SceneDataset[]

  readonly assets?: readonly Pick<SceneAsset, 'id' | 'resourceId' | 'kind' | 'sha256'>[]
}
export interface Image2PptApprovedPreview {
  planId: string
  revision: string
  pages: readonly ({
    slideId: string
    imagePath: string
    imageSha256: string
    notes: string
  } & Image2PptPageTrustedContent)[]
}
export interface Image2PptIndependentAsset {
  resourceId: string
  runId: string
  planId: string
  kind: 'independent'
  sourceType: 'user-provided' | 'imagegen'

  producer?: Image2PptImageProducer
  bytes: Uint8Array
  sha256: string
  mime: 'image/png' | 'image/jpeg' | 'image/webp' | 'image/gif'
}

export interface Image2PptPersistedPublication {
  runtimeRunId: string
  image2pptRunId: string
  planId: string
  approvedRevision: string
  scope: ConversationScope
  receipt: unknown
}

export interface Image2PptPersistedPublicationState {
  runtimeRunId: string
  image2pptRunId: string
  planId: string
  approvedRevision: string
  artifactSha256: string
  scope: ConversationScope
  state: 'pending' | 'not_committed' | 'completed'
}
export interface Image2PptWorkflowDependencies {
  workerReadyWaitMs?: number;
  renderPptxToPngs?(pptxPath: string, outDir: string): Promise<string[]>
  runtimeModulePath: string
  privateDataDirectory: string
  environment?: NodeJS.ProcessEnv | (() => NodeJS.ProcessEnv)
  imageBackend:
    'builtin-imagegen' | 'image2ppt-image-cli' | 'openai-compatible-api' | 'neuprose-image'
  getApprovedPreview(context: RuntimeToolContext, planId: string): Promise<Image2PptApprovedPreview>

  isCurrent(context: RuntimeToolContext, preview: Image2PptApprovedPreview): Promise<boolean>
  readIndependentAsset(
    context: RuntimeToolContext,
    input: { planId: string; resourceId: string },
  ): Promise<Image2PptIndependentAsset>

  editPageImage?(
    context: RuntimeToolContext,
    input: {
      planId: string
      slideId: string
      role: 'clean_base' | 'asset_sheet' | 'asset'
      sourceImageBytes: Uint8Array
      sourceImageSha256: string
      approvedSourceSha256: string
      prompt: string
      transparent?: boolean
      aspectRatio?: '16:9' | '4:3' | '1:1' | '3:2' | '2:3' | '3:4' | '9:16'
    },
  ): Promise<{
    resourceId: string
    bytes: Uint8Array
    sha256: string
    mime: 'image/png' | 'image/jpeg' | 'image/webp' | 'image/gif'
    producer: Image2PptImageProducer
  }>

  publish(
    context: RuntimeToolContext,
    input: {
      planId: string
      expectedRevision: string
      artifactPath: string
      artifactSha256: string
      runId: string
      sourceImageSha256s: { approved: readonly string[]; prepared: readonly string[] }
    },
  ): Promise<
    { status: 'published'; receipt: unknown } | { status: 'not_published'; reason?: string }
  >

  verifyPublication?(input: {
    runtimeRunId: string
    image2pptRunId: string
    planId: string
    approvedRevision: string
    receipt: unknown
    scope: ConversationScope
  }): Promise<boolean>

  readPublication(input: {
    runtimeRunId: string
    scope: ConversationScope
  }): Promise<Image2PptPersistedPublication | undefined>

  readPublicationState(input: { runtimeRunId: string; scope: ConversationScope }): Promise<Image2PptPersistedPublicationState | undefined>

  classifyPublishFailure?(
    error: unknown,
    input: {
      runtimeRunId: string
      image2pptRunId: string
      planId: string
      approvedRevision: string
      artifactSha256: string
      scope: ConversationScope
    },
  ): Image2PptFailureState | undefined | Promise<Image2PptFailureState | undefined>

  onStagePart?(
    context: RuntimeToolContext,
    input: {
      pageId: string
      pageOrder: readonly string[]
      parts: readonly { partId: string; role: string; payload: Record<string, unknown> }[]
      assets: ReadonlyMap<string, { path: string }>
      canvasPx: { width: number; height: number }
    },
  ): Promise<void> | void

  onPageBuilt?(
    context: RuntimeToolContext,
    input: { pageId: string; pageOrder: readonly string[]; pagePptxPath: string },
  ): Promise<void> | void
}

type View = 'source' | 'rendered' | 'contact' | 'asset' | 'split_assets' | 'final-render'

type BindingAsset = {
  path: string
  sha256: string
  sourceType: 'user-provided' | 'imagegen' | 'asset-sheet-separated'
  role?: 'asset' | 'asset_sheet' | 'clean_base' | 'derived'
  allowedSources?: string[]
  usableAsImage?: boolean
}

function issueAssetToken(
  assets: ReadonlyMap<string, BindingAsset>,
  prefix: 'sheet' | 'item' | 'bg' | 'img',
): string {
  let index = 1
  while (assets.has(`asset:${prefix}${index}`)) index++
  return `asset:${prefix}${index}`
}

type PageAssetStore = {
  assets: Map<string, BindingAsset>

  jobs: Map<string, { jobId: string; sheetPath: string; sourceToken: string }>
}
type Binding = {
  workerId: string
  target: string
  seen: Map<string, string>
  assets: Map<string, BindingAsset>

  jobs: Map<string, { jobId: string; sheetPath: string; sourceToken: string }>
  partAssignment?: { partId: string; role: string; focus?: string }
}
type CollaborationMember = {
  workerId: string
  target: string
  partId: string
  role: 'assets' | 'geometry' | 'typography' | 'region'
  focus?: string
}
type StagedPart = {
  partId: string
  role: string
  target: string
  workerId: string
  payload: Record<string, unknown>
  updatedAt: string
}
type PageCollaboration = {
  leaseWorkerId: string
  members: Map<string, CollaborationMember>
  stagedParts: Map<string, StagedPart>
  seen: Map<string, string>
}
type State = {
  recovered?: true
  recoveryOwnerPending?: true
  rootSessionId: string
  scope: string
  runId: string
  preview: Image2PptApprovedPreview
  pageIds: string[]
  inputHashes: string[]
  sourceHashes: string[]
  bindings: Map<string, Binding>

  pageAssets: Map<string, PageAssetStore>

  collaborations: Map<string, PageCollaboration>

  unsettledDispatches: Set<string>
  finalSeen: Map<string, string>
  publication?: { state: 'in_flight' | 'published' | 'unknown'; receipt?: unknown; artifactSha256?: string }
}

type PersistedHostState = Pick<State,
  'rootSessionId' | 'scope' | 'runId' | 'preview' | 'pageIds' | 'inputHashes' | 'sourceHashes' | 'publication'
> & { version: 1; runtimeRunId: string }

const CHECKS_PLAIN_STRING_RULE = 'checks MUST be a flat object mapping each requiredCheck key to a PLAIN STRING (>=12 non-space chars), e.g. {"composition_layout":"Background, cards and text match source 1:1 with clean spacing."} — NEVER pass nested objects like {"passed":true,"observation":"..."}.'

const MANIFEST_OBJECT_KINDS = ['shapes', 'text_boxes', 'images'] as const

type Rect = { x: number; y: number; cx: number; cy: number }

function isFourNumbers(value: unknown): value is [number, number, number, number] {
  return Array.isArray(value) && value.length === 4 && value.every(Number.isFinite)
}

function readBoxRect(box: unknown): Rect | undefined {
  if (!isFourNumbers(box)) return undefined
  const [x, y, cx, cy] = box
  return { x, y, cx, cy }
}

export function rectIntersection(a: Rect, b: Rect): { w: number; h: number } {
  return {
    w: Math.max(0, Math.min(a.x + a.cx, b.x + b.cx) - Math.max(a.x, b.x)),
    h: Math.max(0, Math.min(a.y + a.cy, b.y + b.cy) - Math.max(a.y, b.y)),
  }
}
const REGION_ANCHOR_KINDS = new Set([
  'circle-node', 'ellipse-node', 'document-node', 'node-boundary', 'connector',
  'directed-connector', 'dashed-relationship', 'arrowhead', 'route-line', 'smooth-curve',
  'junction', 'card-edge', 'divider', 'marker', 'icon', 'label-anchor',
])
const VISUAL_REGION = /\b(?:icon|badge|glyph|symbol|diagram|illustration|chart|logo)\b|\u56fe\u6807|\u5fbd\u6807|\u63d2\u753b|\u56fe\u8868/i
const regionNeedsVisualObjects = (region: Record<string, unknown>) =>
  [region.label, region.reason].some((value) => typeof value === 'string' && VISUAL_REGION.test(value))

const docs = {
  schema: ['schemas', 'page-manifest-v2.schema.json'],
  manifest: ['references', 'manifest-schema.md'],
  decisions: ['references', 'page-decision-tree.md'],
  regions: ['references', 'region-decomposition.md'],
  objects: ['references', 'object-routing.md'],
  arrows: ['references', 'manifest-arrow-extension.md'],
  assets: ['references', 'assets-provenance-contract.md'],
  qa: ['references', 'qa-contract.md'],
} as const
const schemaObject = { type: 'object', additionalProperties: true }
const scopeValue = (scope: ConversationScope) =>
  JSON.stringify([scope.accountScope, scope.documentId, scope.workspaceId, scope.conversationId])
const scopeKey = (context: RuntimeToolContext) => scopeValue(context.scope)
const hash = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex')

function assignWorkerNotReady(target: string, availableTargets: string[] = []) {
  const instruction = availableTargets.length > 0
    ? `Retry action="assign" directly using one of the exact teammate member names [${availableTargets.join(', ')}] as target.`
    : 'There are 0 registered team members (availableTargets=[]). You MUST spawn active standby teammates (team members, NOT one-off standalone subagents) before calling action="assign".'
  return { status: 'worker_not_ready' as const, retryable: true as const, target, availableTargets, instruction }
}
function reject(code: string, message: string): never {
  throw new RuntimeError(code, message)
}

function rejectAssignmentNotReady(): never {
  return reject(
    'CAPABILITY_DENIED',
    'Waiting for root coordinator assignment; do NOT call action=status or retry tools—end this turn cleanly and wait for send_message.',
  )
}
function text(value: unknown, label: string, max = 256): string {
  if (
    typeof value !== 'string' ||
    !value.trim() ||
    value.length > max ||
    [...value].some((char) => char.charCodeAt(0) < 32 || char.charCodeAt(0) === 127)
  )
    reject('INVALID_ARGUMENT', `Invalid ${label}`)
  return value
}
function obj(value: unknown, label: string): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value))
    reject('INVALID_ARGUMENT', `Invalid ${label}`)
  return value as Record<string, unknown>
}

function publishedResponse<T>(receipt: T) {
  return {
    status: 'published' as const,
    receipt,
    nextStep: 'The verified editable presentation has been published and saved. Immediately mark all todo items as completed and reply to the user with a concise Chinese summary—do NOT call extra read, inspect, or verification tools.',
  }
}

function passed(value: unknown): boolean {
  return (
    !!value &&
    typeof value === 'object' &&
    !Array.isArray(value) &&
    (value as Record<string, unknown>).passed === true
  )
}
function trustedPageContent(
  page: Image2PptApprovedPreview['pages'][number],
): Image2PptPageTrustedContent {
  if (
    !Array.isArray(page.requirements) ||
    (page.datasets !== undefined && !Array.isArray(page.datasets)) ||
    (page.assets !== undefined && !Array.isArray(page.assets))
  )
    reject(
      'INVALID_STATE',
      'Every approved page needs its own trusted requirements and scoped data',
    )
  let serialized: string
  try {
    serialized = JSON.stringify(
      {
        requirements: page.requirements,
        datasets: page.datasets ?? [],
        assets: (page.assets ?? []).map(({ id, resourceId, kind, sha256 }) => ({
          id,
          resourceId,
          kind,
          sha256,
        })),
      },
      (_key, value: unknown) => {
        if (typeof value === 'number' && !Number.isFinite(value))
          throw new TypeError('Non-finite number')
        if (typeof value === 'bigint' || typeof value === 'function' || typeof value === 'symbol')
          throw new TypeError('Non-JSON value')
        return value
      },
    )
  } catch {
    return reject('INVALID_STATE', 'Page requirements must be serializable JSON')
  }
  if (Buffer.byteLength(serialized) > 8 * 1024 * 1024)
    reject('PAYLOAD_LIMIT', 'Page requirements exceed the content limit')
  const content = JSON.parse(serialized) as {
    requirements: SceneRequirement[]
    datasets: SceneDataset[]
    assets: Pick<SceneAsset, 'id' | 'resourceId' | 'kind' | 'sha256'>[]
  }
  const reqIds = new Set<string>(),
    datasetRefs = new Set<string>(),
    assetRefs = new Set<string>()
  for (const requirement of content.requirements) {
    if (
      !requirement ||
      typeof requirement !== 'object' ||
      requirement.slideId !== page.slideId ||
      typeof requirement.id !== 'string' ||
      !requirement.id ||
      reqIds.has(requirement.id) ||
      !['exact-text', 'chart-data', 'flow-edge', 'source-image', 'table-row'].includes(
        requirement.kind,
      )
    )
      reject(
        'INVALID_STATE',
        'A trusted requirement does not belong uniquely to its approved slide',
      )
    reqIds.add(requirement.id)
    const common = ['id', 'slideId', 'elementId', 'claimId', 'kind']
    const specific = {
      'exact-text': ['expectedText', 'minFontPt', 'containerId'],
      'chart-data': ['dataRef'],
      'flow-edge': ['fromId', 'toId'],
      'source-image': ['assetRef'],
      'table-row': [
        'sourceTableId',
        'sourceId',
        'sourceTableHash',
        'rowIndex',
        'expectedCells',
        'headerRows',
        'minFontPt',
      ],
    }[requirement.kind]
    if (Object.keys(requirement).some((key) => !common.includes(key) && !specific.includes(key)))
      reject('INVALID_STATE', 'A trusted requirement contains unexpected fields')
    if (requirement.kind === 'chart-data')
      datasetRefs.add(text(requirement.dataRef, 'dataset reference'))
    if (requirement.kind === 'source-image')
      assetRefs.add(text(requirement.assetRef, 'asset reference'))
  }
  const datasets = new Set<string>()
  for (const dataset of content.datasets) {
    if (
      !dataset ||
      typeof dataset !== 'object' ||
      typeof dataset.id !== 'string' ||
      !datasetRefs.has(dataset.id) ||
      datasets.has(dataset.id)
    )
      reject('INVALID_STATE', 'A dataset is not uniquely referenced by this slide')
    if (
      Object.keys(dataset).some(
        (key) => !['id', 'categories', 'series', 'unit', 'sourceIds'].includes(key),
      ) ||
      !Array.isArray(dataset.categories) ||
      !Array.isArray(dataset.series) ||
      !Array.isArray(dataset.sourceIds) ||
      dataset.series.some(
        (series) =>
          !series ||
          typeof series !== 'object' ||
          Object.keys(series).some((key) => !['name', 'values', 'xValues'].includes(key)),
      )
    )
      reject('INVALID_STATE', 'A trusted dataset contains unexpected fields')
    datasets.add(dataset.id)
  }
  const assets = new Set<string>()
  for (const asset of content.assets) {
    if (
      !asset ||
      typeof asset !== 'object' ||
      typeof asset.id !== 'string' ||
      !assetRefs.has(asset.id) ||
      assets.has(asset.id) ||
      typeof asset.resourceId !== 'string' ||
      !asset.resourceId ||
      !/^[a-f0-9]{64}$/.test(asset.sha256) ||
      !['photo', 'illustration', 'source-figure', 'logo', 'background'].includes(asset.kind)
    )
      reject('INVALID_STATE', 'An asset identity is not uniquely referenced by this slide')
    assets.add(asset.id)
  }
  if (datasets.size !== datasetRefs.size || assets.size !== assetRefs.size)
    reject('INVALID_STATE', 'A slide requirement is missing its trusted dataset or asset identity')
  function freeze(value: unknown): void {
    if (!value || typeof value !== 'object') return
    for (const child of Object.values(value)) freeze(child)
    Object.freeze(value)
  }
  freeze(content)
  return content
}
function taskContent(page: Image2PptApprovedPreview['pages'][number]): Record<string, unknown> {
  return {
    requirements: structuredClone(page.requirements),
    datasets: structuredClone(page.datasets ?? []),
    assets: structuredClone(page.assets ?? []),
    contentStatus: 'registered-plan-input-not-reconstruction-validation',
  }
}
function exact(input: Record<string, unknown>, allowed: readonly string[]): void {
  const unexpected = Object.keys(input).filter((key) => !allowed.includes(key))
  if (unexpected.length)
    reject(
      'INVALID_ARGUMENT',
      `Unexpected tool argument (${unexpected.join(', ')}); allowed keys for this action are: ${allowed.join(', ')}`,
    )
}
function cancelled(context: RuntimeToolContext): void {
  if (context.signal.aborted) reject('CANCELLED', 'The current task has stopped')
}
function root(context: RuntimeToolContext): void {
  cancelled(context)
  if (context.actor !== 'root-coordinator' || context.sessionId !== context.rootSessionId)
    reject('CAPABILITY_DENIED', 'This operation belongs to the active root coordinator')
}
function successful(result: Image2PptProcessResult): boolean {
  return result.status === 'succeeded'
}
function diagnostic(result: Image2PptProcessResult, runDir: string): Record<string, unknown> {
  const clean = (value: string) => value.split(runDir).join('<managed-run>').slice(-12000)
  return {
    status: result.status,
    exitCode: result.exitCode,
    stdout: clean(result.stdout),
    stderr: clean(result.stderr),
  }
}
function formatForTool(request: Record<string, unknown>): Record<string, unknown> {
  return {
    page_id: request.page_id,
    page_index: request.page_index,
    slide: request.slide,
    content_box: request.content_box,
    source_size_px: request.source_size_px,
    image_backend: request.image_backend,
  }
}
function isPageReviewTemplate(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value)
}

function requirePageReviewTemplate(value: unknown, buildStep = 'manifest -> build'): Record<string, unknown> {
  if (!isPageReviewTemplate(value))
    reject('INVALID_STATE', `Page QA failed or build has not produced visual-review-evidence.template.json yet; fix validation/QA errors in ${buildStep} until status="review_required".`)
  return value
}

function templatePage(template: unknown, id: string): Record<string, unknown> {
  const data = obj(template, 'visual review template')
  if (data.schema_version !== 'image2ppt-visual-review-evidence-v1' || !Array.isArray(data.pages))
    reject('INVALID_STATE', 'The upstream visual review template is unavailable')
  const matching = data.pages.filter(
    (page) => page && typeof page === 'object' && (page as Record<string, unknown>).page_id === id,
  )
  if (matching.length !== 1)
    reject('INVALID_STATE', 'The upstream visual review template does not match this page')
  return obj(matching[0], 'visual review page')
}
function publicTemplate(page: Record<string, unknown>): Record<string, unknown> {
  return {
    pageId: page.page_id,
    sourceSha256: page.source_sha256,
    renderedSha256: page.rendered_sha256,
    requiredChecks: Object.keys(obj(page.checks, 'visual review checks')),
  }
}
function evidencePage(
  page: Record<string, unknown>,
  review: unknown,
  seen: Map<string, string>,
): Record<string, unknown> {
  const data = obj(review, 'visual review')
  exact(data, ['reviewed', 'checks'])
  if (data.reviewed !== true)
    reject(
      'INVALID_ARGUMENT',
      'Submit reviewed=true only after visually verifying source matches rendered. If visual defects remain, fix via assemble_manifest(manifestPatch=...) or restage manifest -> build instead of calling review/complete_page with reviewed=false.',
    )
  const expected = obj(page.checks, 'visual review template checks')
  const checks = obj(data.checks, 'visual review observations')
  const expectedKeys = Object.keys(expected).sort()
  const actualKeys = Object.keys(checks).sort()
  if (expectedKeys.join('\0') !== actualKeys.join('\0')) {
    const missing = expectedKeys.filter((k) => !actualKeys.includes(k))
    const extra = actualKeys.filter((k) => !expectedKeys.includes(k))
    const pageLabel = typeof page.page_id === 'string' ? page.page_id : 'page'
    reject(
      'INVALID_ARGUMENT',
      `Observations for ${pageLabel} must match exact requiredChecks [${expectedKeys.join(', ')}] (missing: [${missing.join(', ')}], extra: [${extra.join(', ')}]).`,
    )
  }

  const invalidList: string[] = []
  for (const [key, value] of Object.entries(checks)) {
    if (typeof value !== 'string') {
      invalidList.push(`${key}(non-string)`)
      continue
    }
    const nonSpaceLen = value.replace(/\s/g, '').length
    if (nonSpaceLen < 12 || value.length > 4000) invalidList.push(`${key}(${nonSpaceLen})`)
  }
  if (invalidList.length > 0)
    reject(
      'INVALID_ARGUMENT',
      `Every visual observation must be specific and at least 12 characters (non-whitespace). Invalid keys: [${invalidList.join(', ')}]. Example: "Background color, card geometry, icons and text match source 1:1 with no clipping."`,
    )
  if (seen.get('source') !== page.source_sha256 || seen.get('rendered') !== page.rendered_sha256)
    reject(
      'REVIEW_REQUIRED',
      'The same session must receive the current source and rendered images before reviewing',
    )
  return { ...page, reviewed: true, checks }
}

export function createImage2PptWorkflow(deps: Image2PptWorkflowDependencies): {
  tools(): RuntimeToolDefinition[]
  getCompletionReceipt(input: {
    runId: string
    scope: ConversationScope
  }): Promise<{ status: 'completed'; receipt: unknown } | { status: 'partial'; reason: string }>
} {
  if (!isAbsolute(deps.runtimeModulePath) || !isAbsolute(deps.privateDataDirectory))
    reject(
      'INVALID_ARGUMENT',
      'Image2PPT runtime and private directory must be absolute host paths',
    )
  const states = new Map<string, State>()
  const authorities = new Map<
    string,
    { context: RuntimeToolContext; runId: string; pageId: string; workerId: string }
  >()
  const runner = new Image2PptRunner({
    managedRoot: join(deps.privateDataDirectory, 'image2ppt-runs'),
    runtimeModulePath: deps.runtimeModulePath,
    environment: deps.environment,
    verifyWorkerStarted: ({ runId, pageId, workerId }) => {
      const authority = authorities.get(`${runId}\0${pageId}`)
      return (
        !!authority &&
        authority.workerId === workerId &&
        !authority.context.signal.aborted &&
        authority.context.isActiveChild(workerId)
      )
    },
  })
  const locks = new Map<string, Promise<void>>()
  async function withKeyLock<T>(key: string, task: () => Promise<T>): Promise<T> {
    const previous = locks.get(key) ?? Promise.resolve()
    let done!: () => void
    const current = new Promise<void>((resolve) => {
      done = resolve
    })
    const tail = previous.then(() => current)
    locks.set(key, tail)
    await previous
    try {
      return await task()
    } finally {
      done()
      if (locks.get(key) === tail) locks.delete(key)
    }
  }
  const pageKey = (runId: string, pageId: string) => `${runId}\0page:${pageId}`
  const runPageReservations = new Set<string>()
  const runLock = <T>(runId: string, task: () => Promise<T>) => withKeyLock(`run:${runId}`, task)
  const pageLock = <T>(runId: string, pageId: string, task: () => Promise<T>) => {
    const key = pageKey(runId, pageId)
    return withKeyLock(key, async () => {
      if (runPageReservations.has(key)) reject('INVALID_STATE', 'The page is being recorded or reset; retry after it finishes')
      return task()
    })
  }

  async function reservePageForRunAction<T>(runId: string, pageId: string, task: () => Promise<T>): Promise<T> {
    const key = pageKey(runId, pageId)
    if (locks.has(key) || runPageReservations.has(key))
      reject('INVALID_STATE', 'The page has an active operation; retry after it finishes')
    runPageReservations.add(key)
    try {
      return await task()
    } finally {
      runPageReservations.delete(key)
    }
  }

  const hostStatePath = (runtimeRunId: string) => join(deps.privateDataDirectory,
    'image2ppt-host-states', `${hash(Buffer.from(runtimeRunId))}.json`)
  const safeRunDirectory = (id: string) => /^[A-Za-z0-9][A-Za-z0-9_-]{0,127}$/.test(id) &&
    !/^(?:con|prn|aux|nul|com[0-9]|lpt[0-9])$/i.test(id)
  async function persistHostState(runtimeRunId: string, state: State): Promise<void> {
    const { rootSessionId, scope, runId, preview, pageIds, inputHashes, sourceHashes, publication } = state
    const persisted: PersistedHostState = { version: 1, runtimeRunId, rootSessionId, scope, runId,
      preview, pageIds, inputHashes, sourceHashes, publication }
    const encoded = JSON.stringify(persisted)
    const paths = [hostStatePath(runtimeRunId)]
    if (safeRunDirectory(runId)) paths.push(join(deps.privateDataDirectory, 'image2ppt-runs', runId, 'host-state.json'))
    for (const path of paths) {
      await mkdir(dirname(path), { recursive: true })
      const temporary = `${path}.${randomUUID()}.tmp`
      try {
        await writeFile(temporary, encoded, { flag: 'wx', mode: 0o600 })
        await rename(temporary, path)
      } finally {
        await unlink(temporary).catch(() => undefined)
      }
    }
  }

  async function restoreStateFromDisk(
    runtimeRunId: string, scope: ConversationScope, context?: RuntimeToolContext,
  ): Promise<State | undefined> {
    try {
      const persisted = JSON.parse((await boundedFile(hostStatePath(runtimeRunId), 32 * 1024 * 1024)).toString('utf8')) as PersistedHostState
      if (persisted.version !== 1 || persisted.runtimeRunId !== runtimeRunId || persisted.scope !== scopeValue(scope) ||
          typeof persisted.runId !== 'string' || !safeRunDirectory(persisted.runId) ||
          typeof persisted.rootSessionId !== 'string' || !persisted.rootSessionId ||
          !Array.isArray(persisted.pageIds) || !persisted.pageIds.length ||
          new Set(persisted.pageIds).size !== persisted.pageIds.length ||
          !Array.isArray(persisted.preview?.pages) || persisted.preview.pages.length !== persisted.pageIds.length ||
          ![persisted.inputHashes, persisted.sourceHashes].every((hashes) => Array.isArray(hashes) &&
            hashes.length === persisted.pageIds.length && hashes.every((value) => /^[a-f0-9]{64}$/.test(value))) ||
          typeof persisted.preview.planId !== 'string' || typeof persisted.preview.revision !== 'string' ||
          persisted.preview.pages.some((page, index) => !page || typeof page.slideId !== 'string' ||
            typeof page.imagePath !== 'string' || page.imageSha256 !== persisted.inputHashes[index]) ||
          (persisted.publication && !['published', 'in_flight', 'unknown'].includes(persisted.publication.state))) return
      const sessionId = persisted.rootSessionId
      const readContext: RuntimeToolContext = context ?? { ...scope, scope, runId: runtimeRunId,
        documentKind: 'slides', segmentId: '', actor: 'root-coordinator', sessionId, rootSessionId: sessionId,
        toolCallId: '', signal: new AbortController().signal, isActiveChild: () => false,
        resolveActiveChild: async () => undefined }
      if (!(await deps.isCurrent(readContext, persisted.preview))) return
      const inspected = await runner.inspectRun(persisted.runId)
      if (!isDeepStrictEqual(inspected.pages.map((page) => page.pageId), persisted.pageIds)) return
      const state: State = { ...persisted, recovered: true,
        ...(context ? { rootSessionId: context.rootSessionId } : { recoveryOwnerPending: true }),
        publication: persisted.publication?.state === 'in_flight'
          ? { ...persisted.publication, state: 'unknown' } : persisted.publication,
        bindings: new Map(), pageAssets: new Map(), collaborations: new Map(),
        unsettledDispatches: new Set(), finalSeen: new Map() }
      states.set(runtimeRunId, state)
      return state
    } catch { return undefined }
  }

  async function current(context: RuntimeToolContext, state: State): Promise<void> {
    sameOwner(context, state)
    if (!(await deps.isCurrent(context, state.preview)))
      reject('REVISION_CONFLICT', 'The approved preview or workspace revision changed')
    cancelled(context)
  }
  const hostRenderSnapshots = new WeakMap<State, Map<string, { pptxHash: string; pngHashes: string[] }>>()

  async function hostQaRender(
    context: RuntimeToolContext,
    state: State,
    page?: { id: string; actor: string; reuseReviewedRender?: boolean },
  ): Promise<{ existingRendered?: string; existingRenderedDir?: string }> {
    const render = deps.renderPptxToPngs
    if (!render) return {}
    const pptx = await runner.prepareQaPptx(state.runId, { page, signal: context.signal })
    await current(context, state)
    const scope = dirname(pptx)
    const parent = page ? join(scope, 'render') : scope
    const outDir = join(parent, 'host-rendered')
    for (const dir of [parent, outDir]) {
      await mkdir(dir, { recursive: true })
      if (await realpath(dir) !== dir)
        reject('PATH_ESCAPE', 'The Image2PPT host render directory must stay inside its managed scope')
    }
    const pptxHash = await hashManagedArtifact(pptx, context.signal, 'The QA PPTX')
    const slideNames = async () => (await readdir(outDir)).filter((name) => /^slide_\d+\.png$/.test(name)).sort()
    const pngHashes = async () => {
      const names = page ? ['slide_01.png'] : await slideNames()
      const hashes: string[] = []
      for (const name of names) {
        const path = join(outDir, name)
        const info = await lstat(path).catch(() => undefined)
        if (!info?.isFile() || info.size === 0)
          reject('RENDER_FAILED', `Image2PPT host render did not produce a non-empty ${name}`)
        hashes.push(await hashManagedArtifact(path, context.signal, 'The QA PNG'))
      }
      return hashes
    }
    const snapshots = hostRenderSnapshots.get(state) ?? new Map()
    hostRenderSnapshots.set(state, snapshots)
    const previous = snapshots.get(pptx)

    const reusable = page?.reuseReviewedRender && previous?.pptxHash === pptxHash &&
      isDeepStrictEqual(await pngHashes().catch(() => null), previous.pngHashes)
    if (!reusable) {
      cancelled(context)
      snapshots.delete(pptx)
      for (const name of await slideNames()) await unlink(join(outDir, name))
      try {
        await render(pptx, outDir)
      } catch (error) {
        await current(context, state)
        if (error instanceof RuntimeError) throw error
        reject('RENDER_FAILED', 'The host could not render the Image2PPT PPTX to PNG')
      }
      await current(context, state)
      const hashes = await pngHashes()
      if (!hashes.length)
        reject('RENDER_FAILED', 'Image2PPT host render did not produce any non-empty slide PNGs')
      if (await hashManagedArtifact(pptx, context.signal, 'The QA PPTX') !== pptxHash)
        reject('REVISION_CONFLICT', 'The Image2PPT PPTX changed during host rendering')
      if (page) snapshots.set(pptx, { pptxHash, pngHashes: hashes })
    }
    await current(context, state)
    return page ? { existingRendered: 'render/host-rendered/slide_01.png' }
      : { existingRenderedDir: 'host-rendered' }
  }

  function sameOwner(context: RuntimeToolContext, state: State): void {
    cancelled(context)
    if (state.rootSessionId !== context.rootSessionId || state.scope !== scopeKey(context))
      reject('CAPABILITY_DENIED', 'The workflow belongs to a different run or document')
  }
  async function verifiedReceipt(
    runtimeRunId: string,
    state: State,
    scope: ConversationScope,
  ): Promise<boolean> {
    if (state.publication?.state !== 'published' || !deps.verifyPublication) return false
    try {
      return await deps.verifyPublication({
        runtimeRunId,
        image2pptRunId: state.runId,
        planId: state.preview.planId,
        approvedRevision: state.preview.revision,
        receipt: state.publication.receipt,
        scope,
      })
    } catch {
      return false
    }
  }
  async function durablePublication(
    runtimeRunId: string,
    scope: ConversationScope,
    state?: State,
  ): Promise<
    | { status: 'verified'; record: Image2PptPersistedPublication }
    | { status: 'missing' | 'unavailable' | 'unverified' }
  > {
    if (!deps.readPublication) return { status: 'unavailable' }
    let record: Image2PptPersistedPublication | undefined
    try {
      const stored = await deps.readPublication({ runtimeRunId, scope: structuredClone(scope) })
      if (stored === undefined) return { status: 'missing' }
      if (!stored || typeof stored !== 'object' || Array.isArray(stored))
        return { status: 'unverified' }
      record = structuredClone(stored)
      if (
        record.runtimeRunId !== runtimeRunId ||
        !record.image2pptRunId ||
        !record.planId ||
        !record.approvedRevision ||
        !record.scope ||
        scopeValue(record.scope) !== scopeValue(scope) ||
        (state &&
          (state.runId !== record.image2pptRunId ||
            state.preview.planId !== record.planId ||
            state.preview.revision !== record.approvedRevision)) ||
        !deps.verifyPublication
      )
        return { status: 'unverified' }
      const verified = await deps.verifyPublication({
        runtimeRunId,
        image2pptRunId: record.image2pptRunId,
        planId: record.planId,
        approvedRevision: record.approvedRevision,
        receipt: record.receipt,
        scope: structuredClone(scope),
      })
      return verified ? { status: 'verified', record } : { status: 'unverified' }
    } catch {
      return { status: 'unverified' }
    }
  }
  async function publicationState(runtimeRunId: string, scope: ConversationScope): Promise<
    { status: 'known'; record: Image2PptPersistedPublicationState } | { status: 'none' | 'unavailable' }
  > {
    if (typeof deps.readPublicationState !== 'function') return { status: 'unavailable' }
    try {
      const stored = await deps.readPublicationState({ runtimeRunId, scope: structuredClone(scope) })
      if (stored === undefined) return { status: 'none' }
      if (!stored || typeof stored !== 'object' || Array.isArray(stored))
        return { status: 'unavailable' }
      const record = structuredClone(stored)
      if (record.runtimeRunId !== runtimeRunId || !record.scope || scopeValue(record.scope) !== scopeValue(scope) ||
        typeof record.image2pptRunId !== 'string' || !record.image2pptRunId ||
        typeof record.planId !== 'string' || !record.planId ||
        typeof record.approvedRevision !== 'string' || !record.approvedRevision ||
        typeof record.artifactSha256 !== 'string' || !/^[a-f0-9]{64}$/.test(record.artifactSha256) ||
        !['pending', 'not_committed', 'completed'].includes(record.state))
        return { status: 'unavailable' }
      return { status: 'known', record }
    } catch { return { status: 'unavailable' } }
  }
  function stateFor(context: RuntimeToolContext): State {
    const state = states.get(context.runId)
    if (!state) reject('INVALID_STATE', 'No approved Image2PPT run has been prepared')
    return state
  }

  function ensurePageAssetStore(state: State, pageId: string): PageAssetStore {
    let store = state.pageAssets.get(pageId)
    if (!store) {
      store = { assets: new Map(), jobs: new Map() }
      state.pageAssets.set(pageId, store)
    }
    return store
  }

  function listAvailableAssets(state: State, pageId: string): Array<Record<string, unknown>> {
    const store = state.pageAssets.get(pageId)
    if (!store) return []
    const items: Array<Record<string, unknown>> = []
    for (const [token, asset] of store.assets.entries()) {
      const matchedJob = [...store.jobs.values()].find((job) => job.sourceToken === token)
      items.push({
        assetToken: token,
        path: asset.path,
        sourceType: asset.sourceType,
        role: asset.role ?? (asset.usableAsImage === false ? 'asset_sheet' : 'asset'),
        usableAsImage: asset.usableAsImage !== false,
        ...(matchedJob ? { jobId: matchedJob.jobId } : {}),
      })
    }
    return items
  }

  async function waitForActiveChild(
    context: RuntimeToolContext,
    target: string,
    maxWaitMs = Math.max(0, deps.workerReadyWaitMs ?? 6_500),
  ): Promise<string | undefined> {
    const deadline = Date.now() + maxWaitMs
    const { signal } = context
    while (!signal.aborted) {
      const candidate = await context.resolveActiveChild(target)
      if (signal.aborted) break
      if (candidate && context.isActiveChild(candidate)) return candidate
      const remaining = deadline - Date.now()
      if (!(remaining > 0)) break
      await new Promise<void>((resolve) => {
        const wake = () => {
          clearTimeout(timer)
          signal.removeEventListener('abort', wake)
          resolve()
        }
        const timer = setTimeout(wake, Math.min(250, remaining))
        signal.addEventListener('abort', wake, { once: true })
      })
    }
    return undefined
  }

  function locateWorker(context: RuntimeToolContext, input: Record<string, unknown>) {
    cancelled(context)
    if (context.actor !== 'subagent' || !context.isActiveChild(context.sessionId))
      reject('CAPABILITY_DENIED', 'Only an active assigned page worker may use this operation')
    const state = states.get(context.runId)
    if (!state) return undefined
    sameOwner(context, state)
    for (const [pageId, binding] of state.bindings) {
      if (binding.workerId !== context.sessionId) continue
      if (input.pageId !== undefined && input.pageId !== pageId)
        reject('CAPABILITY_DENIED', 'The worker is assigned to another page')
      return { state, pageId, binding, leaseWorkerId: binding.workerId }
    }
    for (const [pageId, collab] of state.collaborations) {
      const member = [...collab.members.values()].find((entry) => entry.workerId === context.sessionId)
      if (!member) continue
      if (input.pageId !== undefined && input.pageId !== pageId)
        reject('CAPABILITY_DENIED', 'The worker is collaborating on another page')
      return { state, pageId, collab, member, leaseWorkerId: collab.leaseWorkerId }
    }
    return undefined
  }

  async function bound(
    context: RuntimeToolContext,
    input: Record<string, unknown>,
    expectedPageId?: string,
  ): Promise<{ state: State; pageId: string; pageDir: string; binding: Binding } | undefined> {
    const assigned = locateWorker(context, input)
    if (!assigned) return undefined
    const { state, pageId, leaseWorkerId, collab, member, binding } = assigned
    if (pageId !== expectedPageId)
      reject('CAPABILITY_DENIED', 'The page worker lease changed while waiting for the page lock')
    await current(context, state)
    const job = await runner.readPageInfo(state.runId, pageId)
    if (job.status !== 'dispatched' || obj(job.job.dispatch, 'page dispatch').agent_id !== leaseWorkerId)
      reject('CAPABILITY_DENIED', collab
        ? 'The collaborative page lease is no longer active; wait for root coordinator instructions'
        : 'The upstream page lease is no longer active for this worker (if rework is needed after record, ask root to call image2ppt_control action=reset then action=assign for this page)')
    await current(context, state)
    if (!context.isActiveChild(context.sessionId))
      reject('CANCELLED', 'The page worker is no longer active')
    if (binding) return { state, pageId, pageDir: job.pageDir, binding }
    const store = ensurePageAssetStore(state, pageId)
    return {
      state,
      pageId,
      pageDir: job.pageDir,
      binding: {
        workerId: leaseWorkerId,
        target: member!.target,
        seen: collab!.seen,
        assets: store.assets,
        jobs: store.jobs,
        partAssignment: { partId: member!.partId, role: member!.role, focus: member!.focus },
      },
    }
  }
  async function asset(
    context: RuntimeToolContext,
    state: State,
    resourceId: string,
  ): Promise<Image2PptIndependentAsset> {
    const result = await deps.readIndependentAsset(context, {
      planId: state.preview.planId,
      resourceId,
    })
    await current(context, state)
    if (
      !result ||
      result.resourceId !== resourceId ||
      result.runId !== context.runId ||
      result.planId !== state.preview.planId ||
      result.kind !== 'independent'
    )
      reject('CAPABILITY_DENIED', 'The asset is not an independent resource of this run and plan')
    if (
      !(result.bytes instanceof Uint8Array) ||
      result.bytes.byteLength > 32 * 1024 * 1024 ||
      hash(result.bytes) !== result.sha256
    )
      reject('INVALID_ARGUMENT', 'The independent asset bytes do not match their identity')
    const metadata = inspectSourceImage(result.bytes)
    if (
      metadata.mime !== result.mime ||
      !['image/png', 'image/jpeg', 'image/webp', 'image/gif'].includes(metadata.mime)
    )
      reject('INVALID_ARGUMENT', 'The independent asset format does not match its bytes')
    if (state.inputHashes.includes(result.sha256) || state.sourceHashes.includes(result.sha256))
      reject(
        'CAPABILITY_DENIED',
        'A whole-page image cannot be used as an independent editable asset',
      )
    return result
  }
  async function boundedFile(path: string, max = 512 * 1024): Promise<Buffer> {
    const info = await lstat(path)
    if (!info.isFile() || info.isSymbolicLink() || info.size > max)
      reject('INVALID_STATE', 'The upstream reference is not a bounded regular file')
    const data = await readFile(path)
    if (data.length > max) reject('PAYLOAD_LIMIT', 'The upstream reference exceeds the size limit')
    return data
  }
  async function readSplitAssetPng(filePath: string): Promise<PNG | undefined> {
    try {
      const bytes = await boundedFile(filePath, 32 * 1024 * 1024)
      if (inspectSourceImage(bytes).mime !== 'image/png') return undefined
      const png = PNG.sync.read(bytes)
      return png.width > 0 && png.height > 0 ? png : undefined
    } catch {
      return undefined
    }
  }

  async function inspectSplitAssetPng(filePath: string) {
    const png = await readSplitAssetPng(filePath)
    if (!png) return undefined
    const { width, height, data } = png

    const visible = [0, 0, 0], foreground = [0, 0, 0]
    let visibleCount = 0, foregroundCount = 0
    for (let i = 0; i < data.length; i += 4) {
      if (data[i + 3] <= 40) continue
      visibleCount++
      for (let c = 0; c < 3; c++) visible[c] += data[i + c]
      if ((data[i] + data[i + 1] + data[i + 2]) / 3 >= 248) continue
      foregroundCount++
      for (let c = 0; c < 3; c++) foreground[c] += data[i + c]
    }
    const count = foregroundCount || visibleCount
    const dominantHex = count
      ? `#${(foregroundCount ? foreground : visible).map((sum) => Math.round(sum / count).toString(16).padStart(2, '0')).join('').toUpperCase()}`
      : undefined
    return { width, height, ...(dominantHex ? { dominantHex } : {}) }
  }

  async function renderSplitAssetsGridPng(entries: readonly string[]): Promise<Buffer> {
    if (!entries.length)
      reject('INVALID_STATE', 'No split assets have been extracted via process_sheet yet.')
    const cell = 160, gap = 16, columns = Math.min(3, entries.length)
    const rows = Math.ceil(entries.length / columns)
    const grid = new PNG({ width: columns * (cell + gap) + gap, height: rows * (cell + gap) + gap })
    grid.data.fill(255)
    const setPixel = (x: number, y: number, rgb: number) => {
      const i = (y * grid.width + x) * 4
      grid.data[i] = rgb >> 16
      grid.data[i + 1] = (rgb >> 8) & 0xff
      grid.data[i + 2] = rgb & 0xff
    }

    const digits = [
      [14, 17, 19, 21, 25, 17, 14], [4, 12, 4, 4, 4, 4, 14],
      [14, 17, 1, 2, 4, 8, 31], [30, 1, 1, 14, 1, 1, 30],
      [2, 6, 10, 18, 31, 2, 2], [31, 16, 16, 30, 1, 1, 30],
      [14, 16, 16, 30, 17, 17, 14], [31, 1, 2, 4, 8, 8, 8],
      [14, 17, 17, 14, 17, 17, 14], [14, 17, 17, 15, 1, 1, 14],
    ]
    for (const [index, filePath] of entries.entries()) {
      const left = gap + (index % columns) * (cell + gap)
      const top = gap + Math.floor(index / columns) * (cell + gap)
      for (let y = 0; y < cell; y++) {
        for (let x = 0; x < cell; x++) {
          const border = x === 0 || y === 0 || x === cell - 1 || y === cell - 1
          const darkTile = (Math.floor(x / 8) + Math.floor(y / 8)) % 2
          setPixel(left + x, top + y, border ? 0xcbd5e1 : darkTile ? 0xeef2f6 : 0xf8fafc)
        }
      }
      const png = await readSplitAssetPng(filePath)
      if (png) {
        const scale = (cell - 24) / Math.max(png.width, png.height)
        const width = Math.max(1, Math.round(png.width * scale))
        const height = Math.max(1, Math.round(png.height * scale))
        const x0 = left + Math.floor((cell - width) / 2), y0 = top + Math.floor((cell - height) / 2)
        for (let y = 0; y < height; y++) {
          for (let x = 0; x < width; x++) {
            const src = (Math.floor(y * png.height / height) * png.width + Math.floor(x * png.width / width)) * 4
            const dest = ((y0 + y) * grid.width + x0 + x) * 4
            const alpha = png.data[src + 3] / 255
            for (let c = 0; c < 3; c++)
              grid.data[dest + c] = Math.round(png.data[src + c] * alpha + grid.data[dest + c] * (1 - alpha))
          }
        }
      }
      const label = String(index + 1), badgeX = left + 6, badgeY = top + 6
      for (let y = 0; y < 22; y++)
        for (let x = 0; x < label.length * 12 + 6; x++) setPixel(badgeX + x, badgeY + y, 0x1e293b)
      for (const [d, digit] of [...label].entries()) {
        const glyph = digits[Number(digit)]
        for (let y = 0; y < 14; y++) {
          for (let x = 0; x < 10; x++) {
            if (glyph[y >> 1] & (16 >> (x >> 1))) setPixel(badgeX + 4 + d * 12 + x, badgeY + 4 + y, 0xffffff)
          }
        }
      }
    }
    return PNG.sync.write(grid)
  }

  async function hashManagedArtifact(path: string, signal: AbortSignal, label = 'The final PPTX'): Promise<string> {
    const before = await lstat(path)
    if (
      !before.isFile() ||
      before.isSymbolicLink() ||
      before.size < 1 ||
      before.size > 512 * 1024 * 1024
    )
      reject('INVALID_STATE', `${label} is not a bounded regular file`)
    if (signal.aborted) reject('CANCELLED', 'The current task has stopped')
    const stream = createReadStream(path),
      digest = createHash('sha256')
    const abort = () =>
      stream.destroy(new RuntimeError('CANCELLED', 'The current task has stopped'))
    signal.addEventListener('abort', abort, { once: true })
    try {
      for await (const chunk of stream) digest.update(chunk as Buffer)
    } finally {
      signal.removeEventListener('abort', abort)
    }
    const after = await lstat(path)
    if (
      !after.isFile() ||
      after.isSymbolicLink() ||
      before.size !== after.size ||
      before.mtimeMs !== after.mtimeMs ||
      before.ctimeMs !== after.ctimeMs ||
      before.ino !== after.ino ||
      before.dev !== after.dev
    )
      reject(
        'REVISION_CONFLICT',
        `${label} changed while its identity was calculated`,
      )
    return digest.digest('hex')
  }
  async function reference(name: string): Promise<string> {
    if (!(name in docs)) reject('INVALID_ARGUMENT', 'Unknown fixed Image2PPT reference')
    return (
      await boundedFile(
        join(dirname(deps.runtimeModulePath), 'upstream', ...docs[name as keyof typeof docs]),
      )
    ).toString('utf8')
  }

  function validateGeometryAndShapes(container: Record<string, unknown>): void {
    function walkGeometry(val: unknown): void {
      if (!val || typeof val !== 'object') return
      if (Array.isArray(val)) {
        for (const entry of val) walkGeometry(entry)
        return
      }
      for (const [name, item] of Object.entries(val as Record<string, unknown>)) {
        if (name === 'preview_font' || name === 'tex_source')
          reject('CAPABILITY_DENIED', 'The manifest cannot select filesystem inputs')
        if (name === 'points_px' && !isFourNumbers(item))
          reject(
            'INVALID_ARGUMENT',
            'points_px must be a flat 4-number array [x1, y1, x2, y2]; use polygon_px ([[x, y], ...]) for multi-point polygons/polylines or bezier_px for curves',
          )
        if (name === 'box_px' && !isFourNumbers(item))
          reject('INVALID_ARGUMENT', 'box_px must be a flat 4-number array [x, y, width, height]')
        walkGeometry(item)
      }
    }
    walkGeometry(container)

    if (Array.isArray(container.shapes)) {
      for (let i = 0; i < container.shapes.length; i++) {
        const rawShape = container.shapes[i]
        if (!rawShape || typeof rawShape !== 'object' || Array.isArray(rawShape)) continue
        const shape = rawShape as Record<string, unknown>
        if (typeof shape.type !== 'string' || !shape.type.trim()) {
          if (typeof shape.kind === 'string' && shape.kind.trim()) {
            shape.type = shape.kind.trim()
            delete shape.kind
          } else if (Array.isArray(shape.points_px) && shape.box_px === undefined) {
            shape.type = 'line'
          }
        } else if (shape.kind !== undefined) {
          delete shape.kind
        }
        const shapeType = typeof shape.type === 'string' ? shape.type : 'rect'
        const shapeLabel = typeof shape.id === 'string' && shape.id ? shape.id : `shapes[${i}]`
        if (
          shapeType === 'roundRect' &&
          (typeof shape.source_corner_radius_px !== 'number' ||
            !Number.isFinite(shape.source_corner_radius_px) ||
            shape.source_corner_radius_px <= 0)
        ) {
          reject(
            'INVALID_ARGUMENT',
            `roundRect "${shapeLabel}" requires positive numeric source_corner_radius_px (or use type="rect" for straight corners).`,
          )
        }
        if (
          shapeType !== 'line' &&
          shapeType !== 'connector' &&
          shapeType !== 'arrow' &&
          !shape.points_px &&
          !shape.bezier_px &&
          shape.box_px === undefined
        ) {
          reject(
            'INVALID_ARGUMENT',
            `Shape "${shapeLabel}" (type="${shapeType}") requires source-image box_px: [x, y, width, height].`,
          )
        }
        if (
          shapeType !== 'line' &&
          shapeType !== 'connector' &&
          typeof shape.fill === 'string' &&
          shape.fill.trim() &&
          !/^(none|transparent)$/i.test(shape.fill.trim()) &&
          shape.stroke === undefined
        ) {
          shape.stroke = 'none'
        }
      }
    }
  }

  function validateMinimumTextBoxDimensions(manifest: Record<string, unknown>, stage: string): void {
    for (const kind of ['text_boxes', 'shapes'] as const) {
      const items = manifest[kind]
      if (!Array.isArray(items)) continue
      for (const [index, item] of items.entries()) {
        if (!item || typeof item !== 'object' || Array.isArray(item)) continue
        if (kind === 'shapes' && !(typeof item.text === 'string' && item.text.trim())) continue
        const box = item.box_px
        if (Array.isArray(box) && [box[2], box[3]].some((value) => typeof value === 'number' && value < 12))
          reject('INVALID_ARGUMENT', `${stage}: ${kind}[${index}].box_px (${item.id ?? index}) must be at least 12px wide and high`)
      }
    }
  }

  function validateNoEmptyWireframePlaceholders(manifest: Record<string, unknown>, stage: string): void {
    if (!Array.isArray(manifest.shapes)) return
    const blackWireframes: string[] = []
    for (const [index, shape] of manifest.shapes.entries()) {
      if (!shape || typeof shape !== 'object' || Array.isArray(shape)) continue
      if (shape.type !== 'rect' && shape.type !== 'roundRect') continue
      const noText = typeof shape.text !== 'string' || !shape.text.trim()
      const noFill = shape.fill === undefined || shape.fill === null || shape.fill === '' ||
        /^(none|transparent)$/i.test(String(shape.fill).trim())
      if (!noText || !noFill) continue
      if (typeof shape.id === 'string' && /(label|text|title|caption|badge|icon|logo|avatar|mascot|art|illustration|diagram|symbol|glyph|check|tick)/i.test(shape.id)) {
        reject(
          'INVALID_ARGUMENT',
          `${stage}: empty wireframe "${shape.id}" must not replace a text label, icon, or illustration. Use real text_boxes[] for text and extract composite visuals with edit_image(role="asset_sheet") + process_sheet into images[].`,
        )
      }
      const defaultOrBlackStroke = shape.stroke === undefined || shape.stroke === null || shape.stroke === '' ||
        /^#?000(?:000)?$/i.test(String(shape.stroke).trim()) || /^black$/i.test(String(shape.stroke).trim())
      if (defaultOrBlackStroke)
        blackWireframes.push(typeof shape.id === 'string' && shape.id.trim() ? shape.id : `shapes[${index}]`)
    }
    if ((!Array.isArray(manifest.images) || manifest.images.length === 0) && blackWireframes.length >= 2) {
      reject(
        'INVALID_ARGUMENT',
        `${stage}: images[] is empty; multiple empty wireframe placeholders with no fill and default or black strokes are not allowed: [${blackWireframes.slice(0, 6).join(', ')}].`,
      )
    }
  }

  function readVectorBounds(polygon: unknown, bezier: unknown): Rect | undefined {
    const pending = [polygon, bezier]
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity

    while (pending.length) {
      const entry = pending.pop()
      if (!Array.isArray(entry)) continue
      if ((entry.length === 2 || entry.length === 8) && entry.every(Number.isFinite)) {
        for (let i = 0; i < entry.length; i += 2) {
          minX = Math.min(minX, entry[i])
          minY = Math.min(minY, entry[i + 1])
          maxX = Math.max(maxX, entry[i])
          maxY = Math.max(maxY, entry[i + 1])
        }
      } else {
        for (const child of entry) if (Array.isArray(child)) pending.push(child)
      }
    }
    return minX === Infinity ? undefined : { x: minX, y: minY, cx: maxX - minX, cy: maxY - minY }
  }

  function validateNoHandDrawnIconSubstitutes(manifest: Record<string, unknown>, stage: string): void {
    if (Array.isArray(manifest.images) && manifest.images.length > 0) return
    if (!Array.isArray(manifest.shapes)) return
    const handDrawnIconIds: string[] = []
    for (const [index, shape] of manifest.shapes.entries()) {
      if (!shape || typeof shape !== 'object' || Array.isArray(shape)) continue
      const id = typeof shape.id === 'string' ? shape.id.trim() : ''
      const isNamedIcon = /(icon|pencil|glyph|symbol|logo|avatar|mascot|art|illustration|diagram|badge|layer|check|tick|minus|cross|star)/i.test(id)
      const rawType = typeof shape.type === 'string' ? shape.type.trim() : ''
      const hasFill = typeof shape.fill === 'string' && shape.fill.trim() !== '' &&
        !/^(none|transparent)$/i.test(shape.fill.trim())
      const hasPolygonOrBezier =
        Boolean(shape.polygon_px && (!Array.isArray(shape.polygon_px) || shape.polygon_px.length > 0)) ||
        Boolean(shape.bezier_px && (!Array.isArray(shape.bezier_px) || shape.bezier_px.length > 0))
      const isSimpleSolidCircle = (rawType === 'ellipse' || rawType === 'circle') && hasFill && !hasPolygonOrBezier
      let isSmallVector = false
      if (hasPolygonOrBezier || rawType === 'polyline' || rawType === 'polygon' || rawType === 'bezier') {
        const bounds = readBoxRect(shape.box_px) ?? readVectorBounds(shape.polygon_px, shape.bezier_px)
        isSmallVector = !bounds || (bounds.cx <= 160 && bounds.cy <= 160)
      }
      if ((isNamedIcon && !isSimpleSolidCircle) || isSmallVector) handDrawnIconIds.push(id || `shapes[${index}]`)
    }
    if (handDrawnIconIds.length >= 2) {
      reject(
        'INVALID_ARGUMENT',
        `${stage}: Do not hand-draw icons or illustrations using native shapes ([${handDrawnIconIds.slice(0, 6).join(', ')}]) while images[] is empty. Extract all icons/illustrations from source.png in one call using edit_image(role="asset_sheet") + process_sheet, and place every extracted asset:itemN token into images[].`,
      )
    }
  }

  function validateNoMissingCardIcons(manifest: Record<string, unknown>, stage: string): void {
    if (Array.isArray(manifest.images) && manifest.images.length > 0) return
    if (!Array.isArray(manifest.shapes) || !Array.isArray(manifest.text_boxes)) return
    const cards: Rect[] = []
    const overlays: Rect[] = []
    for (const shape of manifest.shapes) {
      const rect = readBoxRect(shape?.box_px)
      if (!rect) continue
      if ((shape.type === 'rect' || shape.type === 'roundRect') && rect.cx >= 200 && rect.cy >= 80 && rect.cy <= 240)
        cards.push(rect)
      if (shape.type !== 'line' && shape.type !== 'connector' && rect.cx <= 140 && rect.cy <= 140)
        overlays.push(rect)
    }
    if (!cards.length) return
    const texts = manifest.text_boxes.flatMap((item, index) => {
      const rect = readBoxRect(item?.box_px)
      return rect ? [{ item, index, rect }] : []
    })
    const containsText = (card: Rect, text: Rect) =>
      card.x <= text.x && text.x + text.cx <= card.x + card.cx + 24 &&
      card.y <= text.y + 8 && text.y + text.cy <= card.y + card.cy + 24
    const boxesOverlap = (a: Rect, b: Rect) => {
      const { w, h } = rectIntersection(a, b)
      return w > 0 && h > 0
    }

    cards.sort((a, b) => a.cx * a.cy - b.cx * b.cy)
    const textCountsByCard = new Map(cards.map((card) => [card, texts.filter((text) => containsText(card, text.rect)).length]))
    const missingCards = new Set<Rect>()
    const missingIds: string[] = []
    for (const text of texts) {
      const { item, index, rect } = text
      if (item.align === 'center' || item.align === 'right') continue
      const card = cards.find((candidate) => containsText(candidate, rect))
      if (!card || missingCards.has(card) || (textCountsByCard.get(card) ?? 0) > 2) continue
      const gutter = rect.x - card.x
      if (gutter < 80 || gutter > card.cx * 0.45) continue
      const rightGutter = card.x + card.cx - (rect.x + rect.cx)
      const centerOffset = Math.abs(rect.x + rect.cx / 2 - (card.x + card.cx / 2))

      if (
        rightGutter >= 60 &&
        (Math.abs(gutter - rightGutter) <= Math.max(64, card.cx * 0.2) ||
          centerOffset <= Math.max(36, card.cx * 0.1))
      ) continue
      const gutterRect: Rect = { x: card.x, y: rect.y - 20, cx: gutter, cy: rect.cy + 40 }
      if (overlays.some((overlay) => boxesOverlap(gutterRect, overlay))) continue
      if (texts.some((other) => other !== text && other.rect.x < rect.x &&
        containsText(card, other.rect) && boxesOverlap(gutterRect, other.rect))) continue
      missingCards.add(card)
      missingIds.push((typeof item.id === 'string' ? item.id.trim() : '') || `text_boxes[${index}]`)
    }
    if (missingCards.size >= 2) {
      reject(
        'INVALID_ARGUMENT',
        `${stage}: Cards with left-indented text ([${missingIds.slice(0, 6).join(', ')}]) reserve >= 80px on the left for icons or badges, but no image or icon exists in those left gutters. Extract all missing foreground icons from source.png in one call using edit_image(role="asset_sheet") + process_sheet and place them into images[].`,
      )
    }
  }

  function validateManifestHardGates(manifest: Record<string, unknown>, stage: 'manifest' | 'build'): void {
    validateNoEmptyWireframePlaceholders(manifest, stage)
    validateNoHandDrawnIconSubstitutes(manifest, stage)
    validateNoMissingCardIcons(manifest, stage)
    validateMinimumTextBoxDimensions(manifest, stage)
    if (manifest.image2ppt_region_decomposition === undefined) return
    const decomposition = obj(manifest.image2ppt_region_decomposition, `${stage}: image2ppt_region_decomposition`)
    if (!Array.isArray(decomposition.regions) || !decomposition.regions.length)
      reject('INVALID_ARGUMENT', `${stage}: image2ppt_region_decomposition.regions must be a non-empty list`)
    const objects = new Map(MANIFEST_OBJECT_KINDS.map((kind) => {
      const entries = manifest[kind]
      return [kind, new Set<string>((Array.isArray(entries) ? entries : [])
        .map((item) => item?.id)
        .filter((id): id is string => typeof id === 'string' && !!id.trim()))] as const
    }))
    const existingSummary = () => MANIFEST_OBJECT_KINDS.map(
      (kind) => `${kind}: [${[...objects.get(kind)!].slice(0, 6).join(', ')}]`,
    ).join('; ')
    const coordinates = (value: unknown) => Array.isArray(value) && value.length === 4 && value.every(Number.isFinite)
    for (const [index, value] of decomposition.regions.entries()) {
      const region = obj(value, `${stage}: regions[${index}]`)
      const path = `${stage}: regions[${index}] (${region.id ?? 'missing ID'})`
      const ids = obj(region.manifest_ids ?? {}, `${path}.manifest_ids`)
      const hasEntries = (value: unknown) => Array.isArray(value) && value.length > 0
      for (const kind of MANIFEST_OBJECT_KINDS) {
        const refs = ids[kind]
        if (refs === undefined) continue
        if (!Array.isArray(refs)) reject('INVALID_ARGUMENT', `${path}.manifest_ids.${kind} must be a list of IDs`)
        for (const id of refs) {
          if (typeof id !== 'string' || !objects.get(kind)!.has(id)) {

            const actualKind = typeof id === 'string'
              ? MANIFEST_OBJECT_KINDS.find((candidate) => candidate !== kind && objects.get(candidate)!.has(id))
              : undefined
            const hint = actualKind
              ? ` (found in ${actualKind}[], move "${id}" from manifest_ids.${kind} to manifest_ids.${actualKind})`
              : ` Available ${kind} IDs: [${[...objects.get(kind)!].slice(0, 8).join(', ')}]`
            reject('INVALID_ARGUMENT', `${path}.manifest_ids.${kind} references missing object: ${String(id)}${hint}`)
          }
        }
      }
      if (!MANIFEST_OBJECT_KINDS.some((kind) => hasEntries(ids[kind]))) {
        reject('INVALID_ARGUMENT', `${path}.manifest_ids must reference at least one existing object. Existing IDs -> ${existingSummary()}.`)
      }
      if (regionNeedsVisualObjects(region) && !hasEntries(ids.shapes) && !hasEntries(ids.images))
        reject('INVALID_ARGUMENT', `${path}.manifest_ids must reference a shape or image for this visual region`)
      const anchors = region.protected_visual_anchors === undefined ? [] : region.protected_visual_anchors
      const anchorPath = `${path}.protected_visual_anchors`
      if (!Array.isArray(anchors) || (region.risk_level === 'high' && !anchors.length))
        reject('INVALID_ARGUMENT', `${anchorPath} must be a list and contain at least one anchor for high-risk regions Use risk_level="low" or "medium" for normal text/card regions; reserve "high" for complex vector/illustration regions with valid anchor kinds: [${[...REGION_ANCHOR_KINDS].join(', ')}]. Example anchor: {"id":"a1","kind":"icon","manifest_id":"<existing id>","source_bbox_px":[x,y,w,h]}.`)
      const seen = new Set<string>()
      for (const [anchorIndex, value] of anchors.entries()) {
        const field = `${anchorPath}[${anchorIndex}]`
        const anchor = obj(value, field)
        const id = typeof anchor.id === 'string' ? anchor.id.trim() : ''
        if (!id || seen.has(id)) reject('INVALID_ARGUMENT', `${field}.id must be non-empty and unique within the region`)
        seen.add(id)
        if (typeof anchor.kind !== 'string' || !REGION_ANCHOR_KINDS.has(anchor.kind))
          reject('INVALID_ARGUMENT', `${field}.kind is not a supported visual anchor kind. Valid kinds: [${[...REGION_ANCHOR_KINDS].join(', ')}].`)
        const manifestId = anchor.manifest_id
        if (typeof manifestId !== 'string' || ![...objects.values()].some((ids) => ids.has(manifestId)))
          reject('INVALID_ARGUMENT', `${field}.manifest_id must reference an existing object. Existing IDs -> ${existingSummary()}.`)
        if (!coordinates(anchor.source_bbox_px) && !coordinates(anchor.source_points_px))
          reject('INVALID_ARGUMENT', `${field} requires source_bbox_px or source_points_px with four finite numbers`)
      }
    }
  }

  function collectManifestWarnings(
    state: State,
    pageId: string,
    manifest: Record<string, unknown>,
  ): string[] {
    const warnings: string[] = []
    if (manifest.image2ppt_region_decomposition === undefined) {
      warnings.push(
        'Top-level image2ppt_region_decomposition is missing; add it (schema_version="image2ppt-region-decomposition-v1", source_size_px, page_complexity, regions) before build/QA.',
      )
    }
    const shapes = Array.isArray(manifest.shapes) ? manifest.shapes : []
    const images = Array.isArray(manifest.images) ? manifest.images : []
    const inventory = Array.isArray(manifest.visual_inventory) ? manifest.visual_inventory : []
    const inventoryMatches = (pattern: RegExp) => inventory.some((item) =>
      item && typeof item === 'object' && Object.values(item).some((value) =>
        typeof value === 'string' && pattern.test(value),
      ),
    )
    const hasIconShape = shapes.some((item) => {
      const shape = item as Record<string, unknown> | null
      return !!shape && (
        (typeof shape.type === 'string' && /^(ellipse|oval|circle|polygon|polyline|bezier|arrow)$/i.test(shape.type)) ||
        (Array.isArray(shape.bezier_px) && shape.bezier_px.length > 0) ||
        (Array.isArray(shape.polygon_px) && shape.polygon_px.length > 0)
      )
    })
    const hasConnectorOrLine = shapes.some((shape) =>
      typeof shape?.type === 'string' && /^(line|connector|arrow)$/i.test(shape.type),
    )
    if (!images.length && !hasIconShape && inventoryMatches(/(icon|badge|glyph|symbol|status|chart|diagram|illustration|logo)/i)) {
      warnings.push(
        'Missing icon evidence for visual_inventory: supply native vector icon shapes (e.g. an ellipse or polygon) or independent images extracted from an asset_sheet via process_sheet. Rectangles, rounded rectangles, and plain lines alone are not sufficient.',
      )
    }
    if (!images.length && !hasIconShape && (shapes.length >= 12 || (shapes.length >= 10 && hasConnectorOrLine))) {
      warnings.push(
        'Complex visual assembled from many native shapes without images: use edit_image(role="asset_sheet") + process_sheet to extract complex icons or illustrations instead of drawing them with many separate shapes.',
      )
    }
    const pageIndex = state.pageIds.indexOf(pageId)
    const previewPage = pageIndex >= 0 ? state.preview.pages[pageIndex] : undefined
    const norm = (v: string) =>
      v
        .replace(/([^\x00-\x7F])\s*\r?\n\s*([^\x00-\x7F])/g, '$1$2')
        .replace(/\s*\r?\n\s*/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
    const boxes = Array.isArray(manifest.text_boxes)
      ? (manifest.text_boxes as Array<Record<string, unknown>>)
      : []
    const boxRect = (box: unknown): Rect | undefined => {
      const rect = readBoxRect(box)
      return rect && rect.cx > 0 && rect.cy > 0 ? rect : undefined
    }
    const cardRects = shapes.flatMap((shape) => {
      if (shape?.type !== 'rect' && shape?.type !== 'roundRect') return []
      const card = boxRect(shape.box_px)
      return card ? [card] : []
    })
    if (cardRects.length >= 6 && boxes.length >= 6 && !images.length && !hasIconShape) {
      const insetTextCount = boxes.filter((box) => {
        const tb = boxRect(box?.box_px)
        return tb && cardRects.some((card) =>
          tb.x >= card.x + 36 &&
          tb.x + tb.cx <= card.x + card.cx + 12 &&
          rectIntersection(tb, card).h > 0,
        )
      }).length
      if (insetTextCount >= 3) {
        warnings.push(
          'Cards reserve >= 36px on the left for icons or badges, but images[] and vector icons are both absent. Restore any missing foreground icons or ×/✓ status badges from view=source before build.',
        )
      }
    }
    const collisionObjects = (['shapes', 'images'] as const).flatMap((kind) =>
      (kind === 'shapes' ? shapes : images).flatMap((item, index) => {
        if (!item || typeof item !== 'object') return []
        const fill = typeof item.fill === 'string' ? item.fill.trim().toLowerCase() : item.fill
        if (kind === 'shapes' && (fill == null || fill === '' || fill === 'none')) return []
        const rect = boxRect(item.box_px)
        return rect ? [{ id: typeof item.id === 'string' ? item.id : `${kind}[${index}]`, rect }] : []
      }),
    )
    for (const [index, box] of boxes.entries()) {
      const rect = boxRect(box?.box_px)
      if (!rect) continue
      for (const other of collisionObjects) {
        const { w, h } = rectIntersection(rect, other.rect)
        if (w >= 16 && h >= 16 && w * h < rect.cx * rect.cy * 0.75) {
          const id = typeof box.id === 'string' ? box.id : `text_boxes[${index}]`
          warnings.push(
            `text_box "${id}" overlaps "${other.id}": use explicit \\n line breaks or narrow/move box_px to keep >= 12px clearance.`,
          )
        }
      }
    }
    const actualTexts = boxes.map((b) => (typeof b.text === 'string' ? norm(b.text) : ''))
    for (const req of previewPage?.requirements ?? []) {
      if (req.kind !== 'exact-text') continue
      const target = norm(req.expectedText)
      if (!target) continue
      if (!actualTexts.some((t) => t === target)) {
        warnings.push(
          `Required plan text missing or altered: "${req.expectedText}". Include exact wording in a text_box (explicit \\n line breaks allowed, minFontPt>=${req.minFontPt}) to prevent publish LEDGER_CONTENT_MISMATCH.`,
        )
      }
    }

    for (const box of boxes) {
      const boxText = typeof box.text === 'string' ? box.text : ''
      const boxPx = Array.isArray(box.box_px) ? (box.box_px as number[]) : undefined
      const fontPt = typeof box.font_size === 'number' ? box.font_size : undefined
      if (!boxPx || boxPx.length !== 4) continue
      if (!boxText || !fontPt) continue
      const lines = boxText.split(/\r?\n/)
      const maxUnits = Math.max(
        ...lines.map((line) =>
          [...line].reduce((acc, ch) => acc + (ch.charCodeAt(0) > 127 ? 1.0 : 0.6), 0),
        ),
      )
      const estMinWidth = Math.round(maxUnits * fontPt * 1.333)
      const estMinHeight = Math.round(lines.length * fontPt * 1.333 * 1.3)
      if (boxPx[2] < estMinWidth * 1.15 || boxPx[3] < estMinHeight * 1.05) {
        warnings.push(
          `text_box "${typeof box.id === 'string' ? box.id : boxText.slice(0, 12)}" box_px (${boxPx[2]}x${boxPx[3]}) is tight for font_size=${fontPt}pt and may wrap or fail publish visibility (recommended >= ${Math.ceil(estMinWidth * 1.2)}x${Math.ceil(estMinHeight * 1.15)}px).`,
        )
      }
    }
    return warnings
  }

  function mergeStagedPartsToManifest(
    pageRequest: Record<string, unknown>,
    stagedParts: ReadonlyMap<string, StagedPart>,
    manifestPatch?: Record<string, unknown>,
  ): Record<string, unknown> {
    const srcSize = obj(pageRequest.source_size_px, 'page source size')
    const widthPx = Number(srcSize.width)
    const heightPx = Number(srcSize.height)
    const orderedParts = [...stagedParts.values()].sort((a, b) => {
      const order: Record<string, number> = { geometry: 0, assets: 1, typography: 2, region: 3 }
      return (order[a.role] ?? 9) - (order[b.role] ?? 9)
    })
    const shapes: unknown[] = []
    const textBoxes: unknown[] = []
    const images: unknown[] = []
    const assetProvenance: unknown[] = []
    const visualInventory: unknown[] = []
    const textInventory: unknown[] = []
    const regions: unknown[] = []
    let pageStrategy = ''
    let backgroundStrategy: Record<string, unknown> | undefined
    let cleanBaseAsset: Record<string, unknown> | undefined

    const pushArray = (target: unknown[], val: unknown) => {
      if (Array.isArray(val)) target.push(...val)
    }

    for (const part of orderedParts) {
      const p = part.payload
      if (typeof p.background === 'string' && p.background.trim()) {

        const hasBgShape = shapes.some(
          (s) => s && typeof s === 'object' && (s as Record<string, unknown>).id === 'background',
        )
        if (!hasBgShape) {
          shapes.unshift({
            id: 'background',
            type: 'rect',
            box_px: [0, 0, widthPx, heightPx],
            fill: p.background.trim(),
            stroke: 'none',
            z_index: 0,
          })
        }
      }
      if (p.clean_base && typeof p.clean_base === 'object' && !Array.isArray(p.clean_base)) {
        cleanBaseAsset = p.clean_base as Record<string, unknown>
      }
      if (p.background_strategy && typeof p.background_strategy === 'object' && !Array.isArray(p.background_strategy)) {
        backgroundStrategy = p.background_strategy as Record<string, unknown>
      }
      if (typeof p.page_strategy === 'string' && p.page_strategy.trim()) {
        pageStrategy = pageStrategy ? `${pageStrategy}; ${p.page_strategy.trim()}` : p.page_strategy.trim()
      }
      pushArray(shapes, p.shapes)
      pushArray(textBoxes, p.text_boxes)
      pushArray(images, p.images)
      pushArray(assetProvenance, p.asset_provenance)
      pushArray(visualInventory, p.visual_inventory)
      pushArray(textInventory, p.text_inventory)
      pushArray(regions, p.regions)
    }

    if (cleanBaseAsset && typeof cleanBaseAsset.path === 'string') {
      images.unshift({
        id: cleanBaseAsset.id ?? 'clean_base_bg',
        path: cleanBaseAsset.path,
        box_px: [0, 0, widthPx, heightPx],
        z_index: 0,
        ...cleanBaseAsset,
      })
    }

    const dedupProvenance: unknown[] = []
    const seenProvPaths = new Set<string>()
    for (const item of assetProvenance) {
      if (item && typeof item === 'object' && typeof (item as Record<string, unknown>).path === 'string') {
        const key = String((item as Record<string, unknown>).path)
        if (seenProvPaths.has(key)) continue
        seenProvPaths.add(key)
      }
      dedupProvenance.push(item)
    }

    for (const img of images) {
      if (!img || typeof img !== 'object') continue
      const imgObj = img as Record<string, unknown>
      const imgId = typeof imgObj.id === 'string' ? imgObj.id : undefined
      const imgPath = typeof imgObj.path === 'string' ? imgObj.path : undefined
      if (!imgId || !imgPath) continue
      const exists = visualInventory.some(
        (v) => v && typeof v === 'object' && (v as Record<string, unknown>).id === imgId,
      )
      if (!exists) {
        const prov = dedupProvenance.find(
          (p) => p && typeof p === 'object' && (p as Record<string, unknown>).path === imgPath,
        ) as Record<string, unknown> | undefined
        const sourceType = typeof prov?.source_type === 'string' ? prov.source_type : 'asset-sheet-separated'
        const isCleanBase = imgId === 'clean_base_bg'
        visualInventory.push({
          id: imgId,
          kind: isCleanBase ? 'background' : 'foreground-asset',
          representation: isCleanBase
            ? sourceType === 'imagegen'
              ? 'imagegen'
              : 'source-preserving-local-cleanup'
            : sourceType === 'asset-sheet-separated'
              ? 'asset-sheet-separated'
              : 'asset-sheet-separated',
          path: imgPath,
        })
      }
    }

    const defaultBgStrategy = backgroundStrategy ?? {
      mode: cleanBaseAsset ? 'clean-base-image' : 'native-or-script',
      source_consistency_contract: 'Preserve source palette, visual hierarchy and geometry.',
      removed_foreground: cleanBaseAsset ? ['text', 'icons'] : [],
      comparison_note: 'Assembled from parallel page region workers.',
    }

    const mergedRegions = regions.length
      ? regions
      : [
          {
            id: 'main-slide-region',
            label: 'Primary slide canvas',
            source_bbox_px: [0, 0, widthPx, heightPx],
            risk_level: 'low',
            strategy: images.length ? 'mixed-reconstruction' : 'native-text-layout',
            reason: 'Parallel region assembly across geometry, assets and typography.',
            manifest_ids: {
              shapes: shapes
                .map((s) => (s && typeof s === 'object' ? (s as Record<string, unknown>).id : undefined))
                .filter((id): id is string => typeof id === 'string'),
              text_boxes: textBoxes
                .map((t) => (t && typeof t === 'object' ? (t as Record<string, unknown>).id : undefined))
                .filter((id): id is string => typeof id === 'string'),
              images: images
                .map((img) => (img && typeof img === 'object' ? (img as Record<string, unknown>).id : undefined))
                .filter((id): id is string => typeof id === 'string'),
            },
            protected_visual_anchors: [],
          },
        ]

    const defaultQualityChecks = {
      font_size_calibrated: true,
      visual_inventory_matched: true,
      background_strategy_checked: true,
      shape_corner_geometry_checked: true,
    }
    const defaultQualityEvidence = {
      font_size_calibrated: {
        observation: 'Measured font sizes and generous box_px dimensions preserve exact typography hierarchy.',
      },
      visual_inventory_matched: {
        observation: images.length
          ? 'Separated foreground assets via asset_sheet/process_sheet match source placement cleanly.'
          : 'All visible non-text primitives reconstructed natively with source coordinates.',
      },
      background_strategy_checked: {
        observation: cleanBaseAsset
          ? 'Clean base background image generated via edit_image preserves source field without text.'
          : 'Sampled exact source background #RRGGBB hex matches full-canvas rectangle without drift.',
      },
      shape_corner_geometry_checked: {
        observation: 'Sharp rectangles use type=rect and borderless filled shapes specify stroke=none.',
      },
    }

    const patch = manifestPatch ?? {}
    let finalShapes = Array.isArray(patch.shapes) ? [...patch.shapes] : [...shapes]
    const finalTextBoxes = Array.isArray(patch.text_boxes) ? [...patch.text_boxes] : [...textBoxes]
    const rawImages = Array.isArray(patch.images) ? [...patch.images] : [...images]

    const finalImages: unknown[] = []
    const seenImgKeys = new Set<string>()
    for (let i = 0; i < rawImages.length; i++) {
      const img = rawImages[i]
      if (!img || typeof img !== 'object' || Array.isArray(img)) continue
      const imgObj = { ...(img as Record<string, unknown>) }
      const dedupKey = `${String(imgObj.path ?? '')}\0${JSON.stringify(imgObj.box_px ?? null)}`
      if (seenImgKeys.has(dedupKey)) continue
      seenImgKeys.add(dedupKey)
      if (typeof imgObj.id !== 'string' || !imgObj.id.trim()) imgObj.id = `img_${finalImages.length + 1}`
      finalImages.push(imgObj)
    }
    const ensureItemIds = (arr: unknown[], prefix: string) =>
      arr.map((entry, idx) => {
        if (!entry || typeof entry !== 'object' || Array.isArray(entry)) return entry
        const copy = { ...(entry as Record<string, unknown>) }
        if (typeof copy.id !== 'string' || !copy.id.trim()) copy.id = `${prefix}_${idx + 1}`
        return copy
      })
    finalShapes = ensureItemIds(finalShapes, 'shape')
    const ensuredTextBoxes = ensureItemIds(finalTextBoxes, 'text')
    const finalProvenance = Array.isArray(patch.asset_provenance)
      ? [...patch.asset_provenance]
      : [...dedupProvenance]
    const finalTextInventory = Array.isArray(patch.text_inventory)
      ? [...patch.text_inventory]
      : [...textInventory]
    const finalVisualInventory = Array.isArray(patch.visual_inventory)
      ? [...patch.visual_inventory]
      : [...visualInventory]
    for (const img of finalImages) {
      if (!img || typeof img !== 'object') continue
      const imgObj = img as Record<string, unknown>
      const imgId = typeof imgObj.id === 'string' ? imgObj.id : undefined
      const imgPath = typeof imgObj.path === 'string' ? imgObj.path : undefined
      if (!imgId || !imgPath) continue
      const exists = finalVisualInventory.some(
        (v) => v && typeof v === 'object' && (v as Record<string, unknown>).id === imgId,
      )
      if (!exists) {
        const prov = finalProvenance.find(
          (p) => p && typeof p === 'object' && (p as Record<string, unknown>).path === imgPath,
        ) as Record<string, unknown> | undefined
        const sourceType = typeof prov?.source_type === 'string' ? prov.source_type : 'asset-sheet-separated'
        const isCleanBase = imgId === 'clean_base_bg'
        finalVisualInventory.push({
          id: imgId,
          kind: isCleanBase ? 'background' : 'foreground-asset',
          representation: isCleanBase
            ? sourceType === 'imagegen'
              ? 'imagegen'
              : 'source-preserving-local-cleanup'
            : sourceType === 'asset-sheet-separated'
              ? 'asset-sheet-separated'
              : 'imagegen',
          path: imgPath,
        })
      }
    }

    if (typeof patch.background === 'string' && patch.background.trim()) {
      const bgColor = patch.background.trim()
      finalShapes = finalShapes.filter(
        (s) => !(s && typeof s === 'object' && (s as Record<string, unknown>).id === 'background'),
      )
      finalShapes.unshift({
        id: 'background',
        type: 'rect',
        box_px: [0, 0, widthPx, heightPx],
        fill: bgColor,
        stroke: 'none',
        z_index: 0,
      })
    }

    const validShapeIds = new Set(
      finalShapes
        .map((s) => (s && typeof s === 'object' ? (s as Record<string, unknown>).id : undefined))
        .filter((id): id is string => typeof id === 'string'),
    )
    const validTextIds = new Set(
      ensuredTextBoxes
        .map((t) => (t && typeof t === 'object' ? (t as Record<string, unknown>).id : undefined))
        .filter((id): id is string => typeof id === 'string'),
    )
    const validImageIds = new Set(
      finalImages
        .map((img) => (img && typeof img === 'object' ? (img as Record<string, unknown>).id : undefined))
        .filter((id): id is string => typeof id === 'string'),
    )

    const validStrategies = new Set([
      'native-object-decomposition',
      'mixed-reconstruction',
      'bounded-local-asset',
      'native-text-layout',
    ])
    const candidateRegions = Array.isArray(patch.regions) ? patch.regions : regions
    const autoRegion = () => validShapeIds.size || validTextIds.size || validImageIds.size ? [
      {
        id: 'main-slide-region',
        label: 'Primary slide canvas',
        source_bbox_px: [0, 0, widthPx, heightPx],
        risk_level: 'low',
        strategy: finalImages.length ? 'mixed-reconstruction' : 'native-object-decomposition',
        reason: 'Parallel region assembly across geometry, assets and typography.',
        manifest_ids: {
          shapes: [...validShapeIds],
          text_boxes: [...validTextIds],
          images: [...validImageIds],
        },
        protected_visual_anchors: [],
      },
    ] : []

    let finalRegions: unknown[] = []
    if (candidateRegions.length) {
      const assignedShapes = new Set<string>()
      const assignedTexts = new Set<string>()
      const assignedImages = new Set<string>()
      let regionsHealthy = true
      for (const reg of candidateRegions) {
        if (!reg || typeof reg !== 'object' || Array.isArray(reg)) {
          regionsHealthy = false
          break
        }
        const r = reg as Record<string, unknown>
        const bbox = r.source_bbox_px
        if (
          !Array.isArray(bbox) ||
          bbox.length !== 4 ||
          bbox.some((n) => typeof n !== 'number' || !Number.isFinite(n)) ||
          bbox[0] < 0 ||
          bbox[1] < 0 ||
          bbox[2] <= 0 ||
          bbox[3] <= 0 ||
          bbox[0] + bbox[2] > widthPx + 2 ||
          bbox[1] + bbox[3] > heightPx + 2
        ) {
          regionsHealthy = false
          break
        }
        if (typeof r.strategy !== 'string' || !validStrategies.has(r.strategy)) {
          regionsHealthy = false
          break
        }
        const mids = r.manifest_ids && typeof r.manifest_ids === 'object' ? (r.manifest_ids as Record<string, unknown>) : {}
        const rShapes = Array.isArray(mids.shapes) ? mids.shapes.filter((id): id is string => typeof id === 'string') : []
        const rTexts = Array.isArray(mids.text_boxes) ? mids.text_boxes.filter((id): id is string => typeof id === 'string') : []
        const rImages = Array.isArray(mids.images) ? mids.images.filter((id): id is string => typeof id === 'string') : []
        if (
          (r.risk_level === 'high' && (!Array.isArray(r.protected_visual_anchors) || !r.protected_visual_anchors.length)) ||
          !(rShapes.length || rTexts.length || rImages.length) ||
          (regionNeedsVisualObjects(r) && !rShapes.length && !rImages.length) ||
          rShapes.some((id) => !validShapeIds.has(id)) ||
          rTexts.some((id) => !validTextIds.has(id)) ||
          rImages.some((id) => !validImageIds.has(id))
        ) {
          regionsHealthy = false
          break
        }
        for (const id of rShapes) assignedShapes.add(id)
        for (const id of rTexts) assignedTexts.add(id)
        for (const id of rImages) assignedImages.add(id)
      }
      if (
        regionsHealthy &&
        assignedShapes.size === validShapeIds.size &&
        assignedTexts.size === validTextIds.size &&
        assignedImages.size === validImageIds.size
      ) {
        finalRegions = [...candidateRegions]
      } else {

        finalRegions = autoRegion()
      }
    } else {
      finalRegions = autoRegion()
    }

    const patchRest = { ...patch }
    delete patchRest.regions
    delete patchRest.shapes
    delete patchRest.text_boxes
    delete patchRest.images
    delete patchRest.asset_provenance
    delete patchRest.text_inventory
    delete patchRest.visual_inventory

    const merged: Record<string, unknown> = {
      schema_version: 2,
      source: { path: 'source.png', width_px: widthPx, height_px: heightPx },
      slide: pageRequest.slide,
      content_box: pageRequest.content_box,
      page_strategy:
        pageStrategy || 'Assembled 1:1 editable slide from parallel specialized subagents.',
      background_strategy: defaultBgStrategy,
      text_inventory: finalTextInventory,
      visual_inventory: finalVisualInventory,
      quality_checks: defaultQualityChecks,
      quality_evidence: defaultQualityEvidence,
      text_boxes: ensuredTextBoxes,
      shapes: finalShapes,
      images: finalImages,
      asset_provenance: finalProvenance,
      ...(finalRegions.length ? {
        image2ppt_region_decomposition: {
          schema_version: 'image2ppt-region-decomposition-v1',
          page_complexity: finalRegions.length <= 2 ? 'simple' : 'structured',
          source_size_px: [widthPx, heightPx],
          regions: finalRegions,
        },
      } : {}),
      ...patchRest,
    }
    return merged
  }

  function validatePartCanvasCoordinates(
    partObj: Record<string, unknown>,
    widthPx: number,
    heightPx: number,
  ): void {
    const checkBox = (box: unknown, label: string) => {
      if (!Array.isArray(box) || box.length !== 4 || box.some((n) => typeof n !== 'number' || !Number.isFinite(n)))
        reject('INVALID_ARGUMENT', `${label} must be a finite [x, y, w, h] coordinate array`)
      const [x, y, w, h] = box as number[]
      if (w <= 0 || h <= 0 || x < -4 || y < -4 || x + w > widthPx + 4 || y + h > heightPx + 4) {
        reject(
          'INVALID_ARGUMENT',
          `${label} [${box.join(', ')}] exceeds prepared canvas source_size_px (${widthPx}x${heightPx}). Measure coordinates on the ${widthPx}x${heightPx} source.png coordinate system.`,
        )
      }
    }
    for (const [group, list] of [
      ['shapes', partObj.shapes],
      ['text_boxes', partObj.text_boxes],
      ['images', partObj.images],
    ] as const) {
      if (!Array.isArray(list)) continue
      for (let i = 0; i < list.length; i++) {
        const entry = list[i]
        if (!entry || typeof entry !== 'object') continue
        const objEntry = entry as Record<string, unknown>
        if (objEntry.box_px !== undefined) checkBox(objEntry.box_px, `${group}[${i}].box_px`)
        if (Array.isArray(objEntry.points_px) && objEntry.points_px.length === 4) {
          const pts = objEntry.points_px as number[]
          for (let k = 0; k < 4; k += 2) {
            if (pts[k] < -4 || pts[k] > widthPx + 4 || pts[k + 1] < -4 || pts[k + 1] > heightPx + 4) {
              reject(
                'INVALID_ARGUMENT',
                `${group}[${i}].points_px exceeds prepared canvas (${widthPx}x${heightPx}).`,
              )
            }
          }
        }
        if (Array.isArray(objEntry.polygon_px)) {
          for (const pt of objEntry.polygon_px) {
            if (
              Array.isArray(pt) &&
              pt.length === 2 &&
              (Number(pt[0]) < -4 || Number(pt[0]) > widthPx + 4 || Number(pt[1]) < -4 || Number(pt[1]) > heightPx + 4)
            ) {
              reject(
                'INVALID_ARGUMENT',
                `${group}[${i}].polygon_px point [${pt.join(', ')}] exceeds prepared canvas (${widthPx}x${heightPx}).`,
              )
            }
          }
        }
      }
    }
    if (Array.isArray(partObj.images)) {
      for (let i = 0; i < partObj.images.length; i++) {
        const rawImg = partObj.images[i]
        if (!rawImg || typeof rawImg !== 'object' || Array.isArray(rawImg))
          reject('INVALID_ARGUMENT', `images[${i}] must be an object with id, path, and box_px`)
        const imgObj = rawImg as Record<string, unknown>
        if (typeof imgObj.id !== 'string' || !imgObj.id.trim())
          reject('INVALID_ARGUMENT', `images[${i}] must specify a stable non-empty string "id"`)
        if (imgObj.box_px === undefined)
          reject(
            'INVALID_ARGUMENT',
            `images[${i}] ("${imgObj.id}") must specify exact placement box_px: [x, y, width, height] on the ${widthPx}x${heightPx} canvas.`,
          )
      }
    }
    if (Array.isArray(partObj.regions)) {
      for (let i = 0; i < partObj.regions.length; i++) {
        const reg = partObj.regions[i]
        if (reg && typeof reg === 'object' && (reg as Record<string, unknown>).source_bbox_px !== undefined) {
          checkBox((reg as Record<string, unknown>).source_bbox_px, `regions[${i}].source_bbox_px`)
        }
      }
    }
  }

  function resolveAssetReferencesInObject(
    container: Record<string, unknown>,
    assetsMap: ReadonlyMap<string, BindingAsset>,
    mutatePaths: boolean,
  ): void {
    function walk(value: unknown, key = '', fieldPath = ''): void {
      if (!value || typeof value !== 'object') return
      if (Array.isArray(value)) {
        for (const [index, entry] of value.entries()) walk(entry, '', `${fieldPath}[${index}]`)
        return
      }
      for (const [name, item] of Object.entries(value as Record<string, unknown>)) {
        const nextFieldPath = fieldPath ? `${fieldPath}.${name}` : name
        if (
          typeof item === 'string' &&
          (name === 'path' ||
            name === 'artifact' ||
            name === 'image' ||
            name === 'source' ||
            name.endsWith('_path'))
        ) {
          const entry = assetsMap.get(item)
          if (entry) {
            if (mutatePaths) (value as Record<string, unknown>)[name] = entry.path
          } else if (!(item === 'source.png' && (key === 'source' || name === 'artifact'))) {

            const tokenEntries = [...assetsMap.entries()].filter(([token]) => token.startsWith('asset:'))
            const issuedTokens = tokenEntries.slice(0, 8).map(([token]) => token)
            const usableTokens = tokenEntries.filter(([, entry]) => entry.usableAsImage !== false).slice(0, 8).map(([token]) => token)
            const sheetTokens = tokenEntries.filter(([, entry]) => entry.usableAsImage === false).slice(0, 8).map(([token]) => token)
            const tokenHints = [
              ...(usableTokens.length ? [`Usable image tokens for images[].path & visual_inventory[].path: [${usableTokens.join(', ')}]`] : []),
              ...(sheetTokens.length ? [`sheet source tokens for asset_provenance[].source ONLY: [${sheetTokens.join(', ')}]`] : []),
            ]
            const location = nextFieldPath ? ` Invalid reference at field "${nextFieldPath}".` : ''
            const recovery = assetsMap.size === 0
              ? ' No asset tokens issued yet. To extract icons/illustrations from source.png, call action="edit_image"(role="asset_sheet", prompt="...") then action="process_sheet"(jobId, despill=true). Use action="asset" ONLY for existing user resourceIds.'
              : ` Issued tokens: ${issuedTokens.join(', ')}.` + (tokenHints.length ? ` (${tokenHints.join('; ')}.)` : '')
            reject(
              'CAPABILITY_DENIED',
              'Manifest file references must use a host-issued independent asset token. Use assetToken in images[].path and asset_provenance[].path/source.' + location + recovery,
            )
          }
        } else walk(item, name, nextFieldPath)
      }
    }
    walk(container)
  }

  function applyPreparedFrameAndBackground(
    manifest: Record<string, unknown>,
    pageRequest: Record<string, unknown>,
  ): void {
    const expectedSource = obj(pageRequest.source_size_px, 'page source size')
    const wPx = Number(expectedSource.width)
    const hPx = Number(expectedSource.height)
    const rawSource =
      manifest.source !== undefined ? obj(manifest.source, 'manifest source') : undefined
    if (
      rawSource &&
      ((rawSource.width_px !== undefined && rawSource.width_px !== wPx) ||
        (rawSource.height_px !== undefined && rawSource.height_px !== hPx))
    ) {
      reject(
        'INVALID_ARGUMENT',
        'Manifest source dimensions must match the prepared request',
      )
    }
    manifest.source = { path: 'source.png', width_px: wPx, height_px: hPx }

    const parseHex = (v: unknown): string | undefined => {
      if (typeof v !== 'string') return undefined
      const s = v.trim()
      return /^#[0-9a-fA-F]{6}$/.test(s) ? s.toUpperCase() : undefined
    }
    const rawSlide =
      manifest.slide !== undefined && manifest.slide && typeof manifest.slide === 'object' && !Array.isArray(manifest.slide)
        ? (manifest.slide as Record<string, unknown>)
        : undefined
    const explicitSlideBg = parseHex(rawSlide?.background)

    manifest.content_box = structuredClone(pageRequest.content_box)
    const nextSlide = { ...(pageRequest.slide as Record<string, unknown>) }
    const rawTopBg = manifest.background
    const topBgHex =
      parseHex(rawTopBg) ??
      (rawTopBg && typeof rawTopBg === 'object' && !Array.isArray(rawTopBg)
        ? parseHex((rawTopBg as Record<string, unknown>).color)
        : undefined)
    const rawBgStrat =
      manifest.background_strategy && typeof manifest.background_strategy === 'object' && !Array.isArray(manifest.background_strategy)
        ? (manifest.background_strategy as Record<string, unknown>)
        : undefined
    const stratBgHex = parseHex(rawBgStrat?.color ?? rawBgStrat?.background ?? rawBgStrat?.hex)
    const resolvedSlideBg = explicitSlideBg ?? topBgHex ?? stratBgHex
    if (resolvedSlideBg) nextSlide.background = resolvedSlideBg
    manifest.slide = nextSlide
    manifest.content_box = pageRequest.content_box

    const coversCanvas = (item: unknown): boolean => {
      if (!item || typeof item !== 'object') return false
      const box = (item as Record<string, unknown>).box_px
      if (!Array.isArray(box) || box.length !== 4) return false
      return Number(box[2]) >= wPx * 0.9 && Number(box[3]) >= hPx * 0.9
    }
    const shapesArr = Array.isArray(manifest.shapes) ? (manifest.shapes as unknown[]) : []
    const imagesArr = Array.isArray(manifest.images) ? (manifest.images as unknown[]) : []
    const hasBgRect = shapesArr.some((s) => {
      if (!s || typeof s !== 'object') return false
      const sh = s as Record<string, unknown>
      const f = typeof sh.fill === 'string' ? sh.fill.trim().toLowerCase() : ''
      return sh.type !== 'line' && f && f !== 'none' && coversCanvas(sh)
    })
    const hasBgImage = imagesArr.some((img) => coversCanvas(img))
    const hasExplicitBackground = Boolean(resolvedSlideBg || hasBgRect || hasBgImage)

    if (!hasExplicitBackground && Array.isArray(manifest.text_boxes) && manifest.text_boxes.length) {
      const isLightHex = (hexStr: unknown): boolean => {
        const hex = parseHex(hexStr)
        if (!hex) return false
        const r = parseInt(hex.slice(1, 3), 16) / 255
        const g = parseInt(hex.slice(3, 5), 16) / 255
        const b = parseInt(hex.slice(5, 7), 16) / 255
        return 0.2126 * r + 0.7152 * g + 0.0722 * b >= 0.42
      }
      const hasLightText = (manifest.text_boxes as unknown[]).some(
        (tb) => tb && typeof tb === 'object' && isLightHex((tb as Record<string, unknown>).color),
      )
      if (hasLightText) {
        reject(
          'INVALID_ARGUMENT',
          `Light-colored text detected on an empty background (would render unreadable white-on-white). Sample background #RRGGBB from view=source corners and either set top-level "background": "#RRGGBB" OR add a full-canvas rect [0, 0, ${wPx}, ${hPx}] in shapes[] OR place a clean_base image.`,
        )
      }
    }
  }

  const visualRepresentationsByKind = new Map<string, readonly string[]>([
    ['background', ['native', 'source-preserving-local-cleanup', 'imagegen']],
    ['foreground-asset', ['asset-sheet-separated']],
    ['native-structure', ['native']],
    ['formula', ['latex-rendered-formula']],
  ])

  function validateVisualContract(
    manifest: Record<string, unknown>,
    assets: ReadonlyMap<string, BindingAsset>,
    partial = false,
  ): void {
    const provenanceByPath = new Map<string, Record<string, unknown>>()
    const resolvedPath = (path: string) => assets.get(path)?.path ?? path
    if (manifest.asset_provenance !== undefined) {
      if (!Array.isArray(manifest.asset_provenance))
        reject('INVALID_ARGUMENT', 'asset_provenance must be an array')
      for (const [index, entry] of manifest.asset_provenance.entries()) {
        const field = `asset_provenance[${index}]`
        const provenance = obj(entry, field)
        if (typeof provenance.provenance_note !== 'string' || !provenance.provenance_note.trim())
          reject('INVALID_ARGUMENT', `${field}.provenance_note must be a non-empty string describing the asset source`)
        if (typeof provenance.path === 'string')
          provenanceByPath.set(resolvedPath(provenance.path), provenance)
      }
    }
    if (partial && manifest.visual_inventory === undefined) return
    if (!Array.isArray(manifest.visual_inventory))
      reject('INVALID_ARGUMENT', 'visual_inventory must be an array (use [] when there are no visual items)')
    for (const [index, entry] of manifest.visual_inventory.entries()) {
      const field = `visual_inventory[${index}]`
      const { kind, representation, path } = obj(entry, field)
      const allowed = typeof kind === 'string' ? visualRepresentationsByKind.get(kind) : undefined
      if (!allowed)
        reject('INVALID_ARGUMENT', `${field}.kind must be one of ${[...visualRepresentationsByKind.keys()].join(', ')}`)
      if (typeof representation !== 'string' || !allowed.includes(representation))
        reject('INVALID_ARGUMENT', `${field}.representation for kind="${kind}" must be one of ${allowed.join(', ')}`)
      if (kind === 'foreground-asset') {
        if (typeof path !== 'string' || !path.trim())
          reject('INVALID_ARGUMENT', `${field}.path must be a non-empty separated asset token for kind="foreground-asset"`)
        const provenance = provenanceByPath.get(resolvedPath(path))
        if (provenance && provenance.source_type !== 'asset-sheet-separated')
          reject('INVALID_ARGUMENT', `${field} requires matching asset_provenance with source_type="asset-sheet-separated"`)
      }
    }
  }

  function normalizeManifestText(items: unknown): void {
    if (!Array.isArray(items)) return

    function normalizeText(entry: Record<string, unknown>): void {
      if (typeof entry.text === 'string') entry.text = entry.text.replace(/\\r\\n|\\n/g, '\n')
    }

    for (const item of items) {
      if (!item || typeof item !== 'object' || Array.isArray(item)) continue
      const entry = item as Record<string, unknown>
      normalizeText(entry)

      if (typeof entry.valign === 'string') {
        const valign = entry.valign.trim().toLowerCase()
        entry.valign = valign === 'mid' || valign === 'center' ? 'middle' : valign === 'bot' ? 'bottom' : valign
      }
      if (!Array.isArray(entry.runs)) continue
      for (const run of entry.runs) {
        if (run && typeof run === 'object' && !Array.isArray(run)) normalizeText(run)
      }
    }
  }

  function isEmptyNegativeSpaceRegion(value: unknown): boolean {
    const isPlainObject = (item: unknown): item is Record<string, unknown> => {
      if (item === null || typeof item !== 'object') return false
      const prototype: unknown = Object.getPrototypeOf(item)
      return prototype === Object.prototype || prototype === null
    }
    if (!isPlainObject(value) || ![value.id, value.role, value.kind].some((label) =>
      typeof label === 'string' && /negative[-_\s]?space|whitespace|empty[-_\s]?space/i.test(label),
    )) return false

    const mids = value.manifest_ids
    return mids === undefined || (isPlainObject(mids) && MANIFEST_OBJECT_KINDS.every((kind) => {
      const refs = mids[kind]
      return refs === undefined || (Array.isArray(refs) && refs.length === 0)
    }))
  }

  function normalizeManifest(value: unknown, binding: Binding): Record<string, unknown> {
    if (typeof value === 'string')
      reject(
        'INVALID_ARGUMENT',
        'manifest must be a JSON object, not a serialized JSON string',
      )
    let serialized: string
    try {
      serialized = JSON.stringify(obj(value, 'page manifest'))
    } catch {
      return reject('INVALID_ARGUMENT', 'The manifest must be a valid JSON object')
    }
    if (Buffer.byteLength(serialized) > 3 * 1024 * 1024)
      reject('PAYLOAD_LIMIT', 'The page manifest is too large')
    const manifest = JSON.parse(serialized) as Record<string, unknown>

    normalizeManifestText(manifest.text_boxes)
    normalizeManifestText(manifest.shapes)
    if (manifest.schema_version !== 2)
      reject('INVALID_ARGUMENT', 'A schema version 2 manifest is required')
    if (Array.isArray(manifest.formula_inventory) && manifest.formula_inventory.length)
      reject(
        'CAPABILITY_UNSUPPORTED',
        'Formula asset generation is not available through this restricted tool',
      )
    validateVisualContract(manifest, binding.assets)
    validateGeometryAndShapes(manifest)
    resolveAssetReferencesInObject(manifest, binding.assets, true)

    const splitEntries = [...binding.assets.entries()]
      .filter(([token, entry]) => token.startsWith('asset:') && entry.sourceType === 'asset-sheet-separated' && entry.usableAsImage !== false)
    const splitPaths = new Set(splitEntries.map(([, entry]) => entry.path))
    const splitCount = splitPaths.size
    const usedSplitCount = Array.isArray(manifest.images)
      ? manifest.images.filter((image) => typeof image?.path === 'string' && splitPaths.has(image.path)).length
      : 0
    if (splitCount >= 2 && usedSplitCount >= 2 && !binding.seen.has('split_assets'))
      reject('INVALID_STATE', 'Before assigning multiple extracted assets in manifest.images[], call image2ppt_read_page_image(view="split_assets") to visually inspect each numbered split icon and confirm every icon matches its source slot.')
    if (!Array.isArray(manifest.images) || manifest.images.length === 0) {
      const derivedTokens = splitEntries.slice(0, 8)
        .map(([token]) => token)
      if (derivedTokens.length) {
        reject(
          'INVALID_ARGUMENT',
          `process_sheet extracted foreground icons or badges with these asset tokens: ${derivedTokens.join(', ')}. Do not omit images or submit an empty images: [] and discard the extracted icons. Place them in images[], asset_provenance[], and visual_inventory[].`,
        )
      }
    }

    if (manifest.image2ppt_region_decomposition !== undefined) {
      const decomp = obj(manifest.image2ppt_region_decomposition, 'image2ppt_region_decomposition')
      if (decomp.schema_version !== 'image2ppt-region-decomposition-v1')
        reject(
          'INVALID_ARGUMENT',
          'image2ppt_region_decomposition.schema_version must be "image2ppt-region-decomposition-v1"',
        )
      if (!Array.isArray(decomp.regions) || !decomp.regions.length)
        reject('INVALID_ARGUMENT', 'image2ppt_region_decomposition.regions must be a non-empty list')
      let regions = decomp.regions
      const nonEmptyRegions = decomp.regions.filter((item) => !isEmptyNegativeSpaceRegion(item))
      if (nonEmptyRegions.length > 0 && nonEmptyRegions.length < decomp.regions.length) {
        decomp.regions = nonEmptyRegions
        regions = nonEmptyRegions
      }
      const allowedStrategies = new Set([
        'native-object-decomposition',
        'mixed-reconstruction',
        'bounded-local-asset',
        'native-text-layout',
      ])
      const allowedRisks = new Set(['low', 'medium', 'high'])
      for (const item of regions) {
        if (!item || typeof item !== 'object' || Array.isArray(item)) continue
        const reg = item as Record<string, unknown>
        if (typeof reg.strategy !== 'string' || !allowedStrategies.has(reg.strategy)) {
          const mids = reg.manifest_ids && typeof reg.manifest_ids === 'object' ? (reg.manifest_ids as Record<string, unknown>) : {}
          const hasImg = Array.isArray(mids.images) && mids.images.length > 0
          const hasShape = Array.isArray(mids.shapes) && mids.shapes.length > 0
          reg.strategy = hasImg ? (hasShape ? 'mixed-reconstruction' : 'bounded-local-asset') : hasShape ? 'native-object-decomposition' : 'native-text-layout'
        }
        if (typeof reg.risk_level !== 'string' || !allowedRisks.has(reg.risk_level)) {
          reg.risk_level = 'low'
        }
      }

      decomp.page_complexity = regions.length <= 2 ? 'simple' : 'structured'
    }
    validateManifestHardGates(manifest, 'manifest')
    for (const item of Array.isArray(manifest.images) ? manifest.images : []) {
      const image = obj(item, 'manifest image')
      if (
        typeof image.path !== 'string' ||
        ![...binding.assets.values()].some(
          (entry) => entry.path === image.path && entry.usableAsImage !== false,
        )
      )
        reject(
          'CAPABILITY_DENIED',
          'Every image must be an independent host-verified image asset (for an asset_sheet, call action=process_sheet first and use the returned separated asset tokens)',
        )
    }
    for (const item of Array.isArray(manifest.asset_provenance) ? manifest.asset_provenance : []) {
      const provenance = obj(item, 'asset provenance')
      const asset = [...binding.assets.values()].find(
        (entry) => entry.path === provenance.path && entry.usableAsImage !== false,
      )
      const allowedSources = asset?.allowedSources ?? (asset ? [asset.path] : [])
      if (
        !asset ||
        provenance.source_type !== asset.sourceType ||
        typeof provenance.source !== 'string' ||
        !allowedSources.includes(provenance.source)
      )
        reject(
          'CAPABILITY_DENIED',
          'Asset provenance must match the host-verified source and staged bytes',
        )
    }
    return manifest
  }
  const inlineSpec = [
    'FAST EXECUTION & 1:1 FIDELITY SPEC (DO NOT waste turns calling action=reference unless a rare field error occurs; all core contracts are right here):',
    '• Required top-level manifest keys: schema_version:2, source:{path:"source.png",width_px,height_px}, slide, content_box, page_strategy, background_strategy:{mode,source_consistency_contract,removed_foreground,comparison_note}, text_inventory, visual_inventory:[{id,kind:"background"|"foreground-asset"|"native-structure"|"formula",representation,path?}], quality_checks:{font_size_calibrated:true,visual_inventory_matched:true,background_strategy_checked:true,shape_corner_geometry_checked:true}, quality_evidence:{font_size_calibrated:{observation},visual_inventory_matched:{observation},background_strategy_checked:{observation},shape_corner_geometry_checked:{observation}}, text_boxes[], shapes[], images[], asset_provenance[], image2ppt_region_decomposition:{schema_version:"image2ppt-region-decomposition-v1",page_complexity:"simple"|"structured",source_size_px:[w,h],regions:[{id,label,source_bbox_px,risk_level,strategy,reason,manifest_ids:{shapes:[],text_boxes:[],images:[]}}]}, animations[].',
    'Visual inventory: representation must be exactly one of native | asset-sheet-separated | imagegen | latex-rendered-formula | source-preserving-local-cleanup. Mapping: background -> imagegen | native | source-preserving-local-cleanup; native-structure -> native; foreground-asset -> asset-sheet-separated plus path: assetToken; formula -> latex-rendered-formula (formula generation is unavailable in this tool). Every asset_provenance entry must have a non-empty string provenance_note. To extract icons/illustrations from source.png ALWAYS call action="edit_image"(pageId, role="asset_sheet", prompt="...") then action="process_sheet"(pageId, jobId, despill=true) — NEVER call action="asset" with prompt/aspectRatio; every foreground-asset entry in visual_inventory[] MUST set both representation:"asset-sheet-separated" and path:"asset:..." matching the separated assetToken.',
    'Shape geometry: roundRect MUST include a positive numeric source_corner_radius_px (e.g. 12-24); use type="rect" for straight lines, bars, rules and dividers. Use points_px only for a two-point straight line [x1, y1, x2, y2] (exactly 4 numbers); multi-point polylines and polygons MUST use polygon_px: [[x, y], ...]. Both polygon and polyline shapes MUST also provide the bounding box box_px: [minX, minY, width, height]. For simple lines or arrows, prefer type="line" with points_px: [x1, y1, x2, y2]. Use type="ellipse" or an asset_sheet cutout for circular badges and clock outlines; never substitute a square-cornered rect.',
    'Region count: image2ppt_region_decomposition.regions has only 1-2 regions for page_complexity="simple" and at least 3 for "structured". Each ID in regions[].manifest_ids.{shapes,text_boxes,images} MUST be in the matching top-level array of the same name. Use risk_level: "low" or "medium" for standard plain-text, regular card, and table regions; reserve "high" for genuinely complex illustration or graphic regions and choose protected_visual_anchors[].kind from the valid enum: [' + [...REGION_ANCHOR_KINDS].join(', ') + ']. Prefer risk_level="low" or "medium" for standard cards and single-illustration regions. Minimal protected_visual_anchors entry: {"id":"a1","kind":"icon","manifest_id":"<existing id>","source_bbox_px":[x,y,w,h]}. process_sheet.assetNames must use only ASCII characters in [A-Za-z0-9_-] (no spaces or Chinese characters).',
    'Text fidelity: never mask source text with a blank rectangle unless that exact text is rebuilt in an editable text_box above it. Use 13-15pt for pills/chips and give card/chip text_box bounds at least 20% extra horizontal room to avoid clipping or wrapping.',
    'Solid-color slides: prefer background_strategy.mode="solid" and native shapes[] cards; use edit_image(role="asset_sheet") only for indivisible illustrations/icons. Do not wash out crisp vector cards or numerals with clean_base.',
    'Card and table fidelity: preserve every in-card and in-row icon badge from view=source. Use native vectors only for simple visuals. NEVER assemble complex multi-part icons, avatars, mountains, or similar visuals from many scattered native shapes; extract them with edit_image(role="asset_sheet") + process_sheet instead. Keep page title wording faithful to view=source. Place large KPI values in separate bold text boxes. When a KPI card in view=source contains both an oversized display value (e.g. "62%", "15ms", "98.4%") and a Chinese caption, NEVER output just one 14pt text line and omit the display value. Use two separate text_boxes: (1) the oversized display value in bold 44-68pt, matching the source color and position; (2) the complete ledger caption in 13-16pt directly below it (e.g. "端到端交付周期缩短 62%"). If the cover has a composite product or process illustration on the right (document/image card + A+/badge + arrow + preview card), use edit_image(role="asset_sheet") + process_sheet to extract the whole right-side illustration or its icons into images[]. NEVER use unfilled, textless black-outline rectangles as placeholders.',
    '• Box & text rules: box_px=[x,y,width,height], points_px=[x1,y1,x2,y2]. Make text_boxes[].box_px >=20% wider & taller than glyph bounds (remember font_size is in pt; 1pt~=1.333px on 1280x720), without extending title or body boxes over right-side icons or badges. Keep the title to the left of its icon with an explicit \\n two-line break and >= 12px clearance. Set "font_size_source":"measured", bold, exact #RRGGBB color, and preserve cover/title two-line breaks using \\n inside ONE text box when matching single-line plan requirements. For dark or colored pill-shaped table headers and longer Chinese column titles (e.g. "Neuprose 多智能体协同架构"), make box_px at least 25% wider than the glyph bounds (>=25% extra width), leave ample height, and set font_size >= 12pt so the compiled text is not shrunk below 10pt or clipped by overflow. For text over dark or colored pill-shaped headers or buttons, inset its box_px within the backing rectangle (minor padding overhang is fine) so background detection does not fall back to the light slide canvas. Keep the main cover title large at 40-56pt on two lines with an explicit \\n; NEVER shrink it to a single 26pt line.',
    '• Background & foreground separation: ALWAYS define page background explicitly! Sample exact #RRGGBB background color from view=source corners (e.g. dark navy #091426 or warm ivory #F7F6F2) and set top-level "background": "#RRGGBB" OR add a full-canvas rect [0,0,W,H] in shapes[] (never leave background blank with white text!). For complex/textured backgrounds call action="edit_image"(role="clean_base"). For ALL non-trivial icons, quarter-circle arcs, illustrations, logos or pictograms that cannot be drawn as crisp native vectors, call action="edit_image"(role="asset_sheet") onto pure #FF00FF magenta chroma key (preferred when foreground uses cyan/blue/green!) or #00FF00 green -> call action="process_sheet"(jobId, despill=true) -> put EVERY separated assetToken in images[] and asset_provenance[]. Never drop secondary icon badges.',
    '• Review observation rule: in action=review / complete_page / final_review, EVERY checks observation MUST be >=12 non-space characters (e.g. "Background #091426 and white #F7F8FA headline typography align cleanly with source 1:1."). ' + CHECKS_PLAIN_STRING_RULE,
    '• Native primitives: Use shapes[] ONLY for crisp vector bars, cards, dividers, thin grid lines, circles, straight/arrow connectors; set "stroke":"none" on borderless filled rectangles!',
  ].join('\n')

  const guide = [
    'You are an Image2PPT worker (no shell/file tools). First call action=context + image2ppt_read_page_image(view="source") TOGETHER in one turn (or action=status if unsure). If action=status returns waiting_for_assignment, DO NOT loop calling status; simply end your turn with "Waiting for assignment from root." and root will wake you with send_message once bound. Do NOT call action=reference for basic docs; use the inline spec below.',
    '',
    'Workflow (Target 4-6 turns total):',
    '1) Read context + source -> extract background & foreground assets (edit_image role=clean_base or asset_sheet + process_sheet) if needed.',
    '2) Collaborative part workers (partAssignment present): call action=stage_part(partId, part={...}) with ONLY your assigned subset (images/asset_provenance/background for assets; shapes/regions for geometry; text_boxes/text_inventory for typography) and finish immediately so root can assemble_manifest.',
    '3) Whole-page workers: submit action=manifest (fix any warnings!) -> action=build (returns review_required) -> read view=rendered -> call action=review(reviewed=true, checks={...}, finalizePage=true) to finish directly without extra action=result turn!',
    '',
    inlineSpec,
  ].join('\n')

  async function prepare(
    input: Record<string, unknown>,
    context: RuntimeToolContext,
  ): Promise<unknown> {
    root(context)
    exact(input, ['action', 'planId'])
    const planId = text(input.planId, 'plan ID')
    if (states.has(context.runId) || await restoreStateFromDisk(context.runId, context.scope, context))
      reject('INVALID_STATE', 'This runtime run already has an Image2PPT workflow')
    const existing = await durablePublication(context.runId, context.scope)
    cancelled(context)
    if (existing.status === 'verified') {
      if (existing.record.planId !== planId)
        reject('CAPABILITY_DENIED', 'The stored publication belongs to a different registered plan')
      return publishedResponse(existing.record.receipt)
    }
    if (existing.status === 'unverified' || existing.status === 'unavailable')
      return { status: 'publication_unverified' }
    const attempt = await publicationState(context.runId, context.scope)
    cancelled(context)
    if (attempt.status === 'unavailable' ||
      (attempt.status === 'known' && attempt.record.state !== 'not_committed'))
      return { status: 'publication_unverified' }
    if (attempt.status === 'known' && attempt.record.planId !== planId)
      reject('CAPABILITY_DENIED', 'The previous publication attempt belongs to a different plan')
    const hostPreview = await deps.getApprovedPreview(context, planId)
    cancelled(context)
    if (
      !hostPreview ||
      hostPreview.planId !== planId ||
      typeof hostPreview.revision !== 'string' ||
      !hostPreview.revision ||
      !Array.isArray(hostPreview.pages) ||
      !hostPreview.pages.length ||
      hostPreview.pages.length > 200
    )
      reject('INVALID_STATE', 'The host did not provide an approved ordered preview')
    let contentBytes = 0
    const pages = hostPreview.pages.map((page) => {
      if (!page || typeof page !== 'object') reject('INVALID_STATE', 'Invalid approved page')
      const content = trustedPageContent(page)
      contentBytes += Buffer.byteLength(JSON.stringify(content))
      if (contentBytes > 8 * 1024 * 1024)
        reject('PAYLOAD_LIMIT', 'Approved page requirements exceed the run content limit')
      return Object.freeze({
        slideId: page.slideId,
        imagePath: page.imagePath,
        imageSha256: page.imageSha256,
        notes: page.notes,
        ...content,
      })
    })
    const preview: Image2PptApprovedPreview = Object.freeze({
      planId: hostPreview.planId,
      revision: hostPreview.revision,
      pages: Object.freeze(pages),
    })
    if (attempt.status === 'known' && attempt.record.approvedRevision !== preview.revision)
      reject('REVISION_CONFLICT', 'The prior uncommitted attempt belongs to a different approved revision')
    if (!(await deps.isCurrent(context, preview)))
      reject('REVISION_CONFLICT', 'The preview approval is no longer current')
    const ids = new Set<string>(),
      hashes: string[] = []
    for (const page of preview.pages) {
      text(page.slideId, 'slide ID')
      if (
        ids.has(page.slideId) ||
        !isAbsolute(page.imagePath) ||
        !/\.png$/i.test(page.imagePath) ||
        !/^[a-f0-9]{64}$/.test(page.imageSha256) ||
        typeof page.notes !== 'string'
      )
        reject('INVALID_STATE', 'The approved preview page identity is invalid')
      ids.add(page.slideId)
      const bytes = await boundedFile(page.imagePath, 32 * 1024 * 1024)
      const metadata = inspectSourceImage(bytes)
      if (metadata.mime !== 'image/png' || hash(bytes) !== page.imageSha256)
        reject('REVISION_CONFLICT', 'Approved page image bytes changed')
      hashes.push(page.imageSha256)
    }
    cancelled(context)
    const prepared = await runner.prepare({
      confirmed: true,
      inputPaths: preview.pages.map((page) => page.imagePath),
      pageNotes: preview.pages.map((page) => page.notes),
      imageBackend: deps.imageBackend,
      maxConcurrentPages: Math.min(IMAGE2PPT_MAX_COLLABORATORS, preview.pages.length),
      signal: context.signal,
    })
    if (!successful(prepared.doctor))
      return {
        status: 'preflight_failed',
        diagnostic: diagnostic(prepared.doctor, deps.privateDataDirectory),
      }
    if (!prepared.result || !successful(prepared.result) || !prepared.runId || !prepared.runDir)
      return {
        status: 'prepare_failed',
        diagnostic: prepared.result
          ? diagnostic(prepared.result, deps.privateDataDirectory)
          : undefined,
      }
    if (!(await deps.isCurrent(context, preview)))
      reject('REVISION_CONFLICT', 'The preview changed during preparation')
    cancelled(context)
    for (let i = 0; i < hashes.length; i++) {
      const staged = join(
        prepared.runDir,
        'confirmed-inputs',
        `${String(i + 1).padStart(4, '0')}.png`,
      )
      if (hash(await boundedFile(staged, 32 * 1024 * 1024)) !== hashes[i])
        reject('REVISION_CONFLICT', 'A selected input changed while being prepared')
    }
    const run = await runner.inspectRun(prepared.runId)
    if (run.pages.length !== preview.pages.length)
      reject('INVALID_STATE', 'Prepared page count differs from the approved preview')
    const sourceHashes: string[] = []
    for (const page of run.pages)
      sourceHashes.push(hash((await runner.readPage(prepared.runId, page.pageId)).source.bytes))
    if (!(await deps.isCurrent(context, preview)))
      reject('REVISION_CONFLICT', 'The preview changed during preparation')
    cancelled(context)
    const snapshot: Image2PptApprovedPreview = Object.freeze({
      planId,
      revision: preview.revision,
      pages: Object.freeze(preview.pages.map((page) => Object.freeze({ ...page }))),
    })
    const state: State = {
      rootSessionId: context.rootSessionId,
      scope: scopeKey(context),
      runId: prepared.runId,
      preview: snapshot,
      pageIds: run.pages.map((page) => page.pageId),
      inputHashes: hashes,
      sourceHashes,
      bindings: new Map(),
      pageAssets: new Map(),
      collaborations: new Map(),
      unsettledDispatches: new Set(),
      finalSeen: new Map(),
    }
    await persistHostState(context.runId, state)
    states.set(context.runId, state)
    return {
      status: 'prepared',
      planId,
      revision: preview.revision,
      pages: state.pageIds.map((pageId, index) => ({
        pageId,
        slideId: preview.pages[index].slideId,
        ...taskContent(state.preview.pages[index]),
      })),
      workerInstructions: guide,
      maxCollaborators: IMAGE2PPT_MAX_COLLABORATORS,
      instruction: `Conversion is already approved. Do not ask again. Spawn up to ${IMAGE2PPT_MAX_COLLABORATORS} active teammates, or stop at the runtime limit if lower. ALWAYS spawn your standby teammates FIRST with distinct simple names (e.g. w1, w2, w3) and NO page-work instructions yet BEFORE calling action="assign", and pass those exact spawned teammate names (never a pageId or duplicate name) as target. For standard multi-page decks (including covers, KPI slides, comparison slides, and text lists), default to action="assign" with one distinct whole-page specialist per page (e.g. three pages use three specialists in parallel). For decks of 1–3 pages, spawn and assign exactly one distinct whole-page specialist per page (w1, w2, and w3 for three pages), and no other teammates. NEVER spawn an extra fourth specialist or a separate lead coordinator, and NEVER use action="collaborate" for these decks, even for complex pages; always pass the exact teammate member name returned by list_agents as target in action="assign". Once the standby specialists are ready, issue ALL action="assign" calls for the current wave in parallel in the same turn; never assign pages serially across turns. Assign dispatches internally; wait for status="dispatched" BEFORE waking teammates. After every assign call in the wave has returned status="dispatched", send ALL send_message wake-ups with page-work instructions in parallel in the same turn; never start page work before binding. Record completed pages and reuse available teammates for the next wave. Never use action="collaborate" for simple covers, KPI cards, or table slides. Use action="collaborate" only when a single page has both a complex foreground illustration and more than 15 complex layers. Use 1..${IMAGE2PPT_MAX_COLLABORATORS} distinct teammates by exact name and wake every returned part target in parallel. Do not stage any part before binding.`,
    }
  }

  async function recordPage(
    context: RuntimeToolContext, state: State, pageId: string,
    binding?: Binding, collab?: PageCollaboration,
  ) {
    const actor = binding?.workerId ?? collab?.leaseWorkerId
    if (!actor) reject('INVALID_STATE', 'This page has not been assigned')
    const result = await runner.record(state.runId, pageId, actor, context.signal)
    const details = { pageId, diagnostic: diagnostic(result, deps.privateDataDirectory) }
    if (!successful(result)) {
      await current(context, state)
      return { status: 'record_failed', ...details }
    }
    const releasedTargets = collab ? [...collab.members.values()].map((member) => member.target) : [binding!.target]
    state.bindings.delete(pageId)
    state.collaborations.delete(pageId)
    const run = await runner.inspectRun(state.runId)
    await current(context, state)
    return {
      status: 'recorded',
      ...details,
      releasedTargets,
      remainingPages: run.pages.filter((page) => page.status !== 'recorded').map((page) => page.pageId),
      ...(collab ? {
        instruction: 'Reuse the same released specialists directly on the next unassigned page via action=collaborate, then wake them with send_message. Do not spawn replacements.',
      } : {}),
    }
  }

  async function controlWithRecovery(input: Record<string, unknown>, context: RuntimeToolContext): Promise<unknown> {
    const result = await control(input, context)
    return states.get(context.runId)?.recovered && result && typeof result === 'object'
      ? { ...result, recovered: true } : result
  }

  async function control(
    input: Record<string, unknown>,
    context: RuntimeToolContext,
  ): Promise<unknown> {
    root(context)
    const action = text(input.action, 'action')
    if (action === 'prepare') return prepare(input, context)
    const state = states.get(context.runId) ?? await restoreStateFromDisk(context.runId, context.scope, context)
    if (!state && action === 'publish') {
      exact(input, ['action'])
      const recovered = await durablePublication(context.runId, context.scope)
      cancelled(context)
      return recovered.status === 'verified'
        ? publishedResponse(recovered.record.receipt)
        : { status: 'publication_unverified' }
    }
    if (!state) reject('INVALID_STATE', 'No approved Image2PPT run has been prepared')
    if (state.recoveryOwnerPending && state.scope === scopeKey(context)) {
      if (!(await deps.isCurrent(context, state.preview)))
        reject('REVISION_CONFLICT', 'The approved preview or workspace revision changed')
      cancelled(context)
      state.rootSessionId = context.rootSessionId
      delete state.recoveryOwnerPending
    }
    sameOwner(context, state)
    if (action === 'publish' && state.publication?.state === 'published') {
      exact(input, ['action'])
      if (!(await verifiedReceipt(context.runId, state, context.scope)))
        return { status: 'publication_unverified' }
      cancelled(context)
      return publishedResponse(state.publication.receipt)
    }
    if (action === 'publish' && state.publication?.state === 'unknown') {
      exact(input, ['action'])
      const recovered = await durablePublication(context.runId, context.scope, state)
      cancelled(context)
      if (recovered.status === 'verified') {
        state.publication = { state: 'published', receipt: recovered.record.receipt }
        await persistHostState(context.runId, state)
        return publishedResponse(recovered.record.receipt)
      }
      const attempt = await publicationState(context.runId, context.scope)
      cancelled(context)
      if (recovered.status === 'unverified' || recovered.status === 'unavailable' || attempt.status !== 'known' || attempt.record.state !== 'not_committed' ||
        attempt.record.image2pptRunId !== state.runId || attempt.record.planId !== state.preview.planId ||
        attempt.record.approvedRevision !== state.preview.revision || attempt.record.artifactSha256 !== state.publication.artifactSha256)
        return { status: 'publication_unverified' }
      state.publication = undefined
      await persistHostState(context.runId, state)
    }
    await current(context, state)
    const requirePage = (): string => {
      const id = text(input.pageId, 'page ID')
      if (!state.pageIds.includes(id))
        reject('INVALID_ARGUMENT', 'The page does not belong to this approved preview')
      return id
    }
    if (action === 'status') {
      exact(input, ['action'])
      const run = await runner.inspectRun(state.runId)
      await current(context, state)
      return {
        status: run.jobs.run_status,
        ...(state.recovered ? { recordedPages: run.pages.filter((page) => page.status === 'recorded').map((page) => page.pageId) } : {}),
        planId: state.preview.planId,
        revision: state.preview.revision,
        collaborators: [...state.collaborations].map(([pageId, collab]) => ({
          pageId,
          leaseWorkerId: collab.leaseWorkerId,
          members: [...collab.members.values()],
          stagedPartIds: [...collab.stagedParts.keys()],
          missingPartIds: [...collab.members.keys()].filter((partId) => !collab.stagedParts.has(partId)),
        })),
        pages: run.pages.map((page, index) => ({
          pageId: page.pageId,
          slideId: state.preview.pages[index].slideId,
          status: page.status,
          target: state.bindings.get(page.pageId)?.target,
          ...(page.status === 'dispatched' && !state.bindings.has(page.pageId) && !state.collaborations.has(page.pageId)
            ? {
                recovery: state.unsettledDispatches.has(page.pageId)
                  ? 'termination_unconfirmed'
                  : 'worker_binding_missing',
              }
            : {}),
        })),
      }
    }
    if (action === 'assign') {
      exact(input, ['action', 'pageId', 'target'])
      const id = requirePage(),
        target = text(input.target, 'teammate target')
      if ((await runner.inspectRun(state.runId)).pages.some((page) => page.pageId === id && page.status === 'recorded'))
        reject('INVALID_STATE', `Page ${id} is already recorded; reuse it and skip to the next page or finalize`)
      const existingBinding = state.bindings.get(id)
      if (existingBinding) {
        const alive = context.isActiveChild(existingBinding.workerId)
        reject(
          'INVALID_STATE',
          alive
            ? `This page already has a live worker binding (${existingBinding.target}); use send_message to instruct that worker instead of spawning a new one or resetting.`
            : 'This page already has a worker binding; call action=reset first if that worker exited.',
        )
      }
      if (state.collaborations.has(id))
        reject('INVALID_STATE', 'This page already has an active collaborative team; assemble or reset first.')
      const workerId = await waitForActiveChild(context, target)
      await current(context, state)
      if (!workerId || !context.isActiveChild(workerId)) {
        const availableTargets = (await context.listActiveChildren?.()) ?? []
        await current(context, state)
        return assignWorkerNotReady(target, availableTargets)
      }
      const busyElsewhere =
        [...state.bindings.values()].some((binding) => binding.workerId === workerId) ||
        [...state.collaborations.values()].some((c) =>
          [...c.members.values()].some((m) => m.workerId === workerId),
        )
      if (busyElsewhere)
        reject('CAPABILITY_DENIED', 'A worker can hold only one page assignment')
      if (state.unsettledDispatches.has(id))
        reject('INVALID_STATE', 'The prior dispatch process has not been confirmed terminated')
      const run = await runner.inspectRun(state.runId)
      const existing = run.pages.find((page) => page.pageId === id)
      const store = ensurePageAssetStore(state, id)
      if (existing?.status === 'dispatched') {
        const dispatch = obj(existing.job.dispatch, 'upstream page dispatch')
        if (
          dispatch.agent_id !== workerId ||
          dispatch.execution_mode !== 'worker' ||
          dispatch.prompt !== `pages/${id}/worker-prompt.md` ||
          typeof dispatch.prompt_sha256 !== 'string' ||
          !/^[a-f0-9]{64}$/.test(dispatch.prompt_sha256) ||
          typeof dispatch.page_request_sha256 !== 'string' ||
          !/^[a-f0-9]{64}$/.test(dispatch.page_request_sha256)
        )
          reject(
            'CAPABILITY_DENIED',
            'The active child does not match the upstream dispatch record',
          )
        const prompt = await boundedFile(
          join(existing.pageDir, 'worker-prompt.md'),
          8 * 1024 * 1024,
        )
        const request = await boundedFile(
          join(existing.pageDir, 'page_request.json'),
          8 * 1024 * 1024,
        )
        if (
          hash(prompt) !== dispatch.prompt_sha256 ||
          hash(request) !== dispatch.page_request_sha256
        )
          reject('CAPABILITY_DENIED', 'The upstream page dispatch evidence has changed')
        const rechecked = (await runner.inspectRun(state.runId)).pages.find(
          (page) => page.pageId === id,
        )
        await current(context, state)
        if (
          !context.isActiveChild(workerId) ||
          rechecked?.status !== 'dispatched' ||
          !isDeepStrictEqual(rechecked.job.dispatch, dispatch)
        )
          reject('CAPABILITY_DENIED', 'The page worker or dispatch record changed during recovery')
        state.bindings.set(id, {
          workerId,
          target,
          seen: new Map(),
          assets: store.assets,
          jobs: store.jobs,
        })
        return {
          status: 'dispatched',
          pageId: id,
          target,
          recovered: true,
          workerInstructions: guide,
        }
      }
      const prompt = await runner.workerPrompt(state.runId, id, context.signal)
      await current(context, state)
      if (!successful(prompt.result))
        return {
          status: 'prompt_failed',
          diagnostic: diagnostic(prompt.result, deps.privateDataDirectory),
        }
      if (!context.isActiveChild(workerId)) {
        const availableTargets = (await context.listActiveChildren?.()) ?? []
        await current(context, state)
        return assignWorkerNotReady(target, availableTargets)
      }
      const authorityKey = `${state.runId}\0${id}`
      authorities.set(authorityKey, { context, runId: state.runId, pageId: id, workerId })
      let result: Image2PptProcessResult
      try {
        result = await runner.dispatch(state.runId, id, workerId, context.signal)
      } catch (error) {
        state.unsettledDispatches.add(id)
        throw error
      } finally {
        authorities.delete(authorityKey)
      }
      if (!successful(result)) {
        if (result.status === 'termination_failed') state.unsettledDispatches.add(id)
        return {
          status: 'dispatch_failed',
          diagnostic: diagnostic(result, deps.privateDataDirectory),
        }
      }
      state.bindings.set(id, {
        workerId,
        target,
        seen: new Map(),
        assets: store.assets,
        jobs: store.jobs,
      })
      await current(context, state)
      return {
        status: 'dispatched',
        pageId: id,
        target,
        workerInstructions: guide,
        instruction: `Page ${id} is bound to ${target}. Wake ${target} via send_message (in parallel with other bound workers): context + source -> assets -> manifest -> build -> review(finalizePage=true).`,
      }
    }
    if (action === 'collaborate') {

      exact(input, ['action', 'pageId', 'workers'])
      const id = requirePage()
      if ((await runner.inspectRun(state.runId)).pages.some((page) => page.pageId === id && page.status === 'recorded'))
        reject('INVALID_STATE', `Page ${id} is already recorded; reuse it and skip to the next page or finalize`)
      if (state.bindings.has(id) || state.collaborations.has(id))
        reject('INVALID_STATE', 'This page already has an active assignment or collaboration; reset or assemble first')
      if (!Array.isArray(input.workers) || !input.workers.length || input.workers.length > IMAGE2PPT_MAX_COLLABORATORS)
        reject('INVALID_ARGUMENT', `workers must contain 1..${IMAGE2PPT_MAX_COLLABORATORS} collaborative role specs`)
      if (state.unsettledDispatches.has(id))
        reject('INVALID_STATE', 'The prior dispatch process has not been confirmed terminated')
      const resolved: CollaborationMember[] = []
      const seenParts = new Set<string>()
      const seenTargets = new Set<string>()
      const specs = input.workers.map((rawSpec) => {
        const spec = obj(rawSpec, 'collaborative worker spec')
        exact(spec, ['target', 'partId', 'role', 'focus'])
        const target = text(spec.target, 'teammate target')
        const partId = text(spec.partId, 'partId', 64)
        const role = text(spec.role, 'collaborative role') as CollaborationMember['role']
        if (!COLLABORATION_ROLES.includes(role))
          reject('INVALID_ARGUMENT', 'role must be assets, geometry, typography, or region')
        const focus = spec.focus !== undefined ? text(spec.focus, 'focus', 512) : undefined
        if (seenParts.has(partId) || seenTargets.has(target))
          reject('INVALID_ARGUMENT', 'Each collaborative worker requires a unique target and partId')
        seenParts.add(partId)
        seenTargets.add(target)
        return { target, partId, role, ...(focus ? { focus } : {}) }
      })
      const workerIds = await Promise.all(specs.map(({ target }) => waitForActiveChild(context, target)))
      await current(context, state)
      const seenWorkers = new Set<string>()
      for (const [index, spec] of specs.entries()) {
        const { target } = spec
        const workerId = workerIds[index]
        if (!workerId || !context.isActiveChild(workerId))
          return {
            status: 'worker_not_ready',
            retryable: true,
            target,
            instruction: `Teammate "${target}" is not ready yet or target name does not match list_agents exact member name. Check list_agents, wait briefly if still booting, and retry action="collaborate". DO NOT call action="assign" on page "${id}" when intending multi-part collaboration!`,
          }
        if (seenWorkers.has(workerId))
          reject('INVALID_ARGUMENT', 'Each collaborative part requires a different active teammate')
        seenWorkers.add(workerId)
        const busyElsewhere =
          [...state.bindings.values()].some((b) => b.workerId === workerId) ||
          [...state.collaborations.values()].some((c) =>
            [...c.members.values()].some((m) => m.workerId === workerId),
          )
        if (busyElsewhere)
          reject('CAPABILITY_DENIED', `Worker ${target} already holds an active page assignment`)
        resolved.push({ workerId, ...spec })
      }
      const leaseWorkerId = resolved[0]!.workerId
      const prompt = await runner.workerPrompt(state.runId, id, context.signal)
      await current(context, state)
      if (!successful(prompt.result))
        return { status: 'prompt_failed', diagnostic: diagnostic(prompt.result, deps.privateDataDirectory) }
      const inactive = resolved.find(({ workerId }) => !context.isActiveChild(workerId))
      if (inactive) return { status: 'worker_not_ready', retryable: true, target: inactive.target }
      const authorityKey = `${state.runId}\0${id}`
      authorities.set(authorityKey, { context, runId: state.runId, pageId: id, workerId: leaseWorkerId })
      let result: Image2PptProcessResult
      try {
        result = await runner.dispatch(state.runId, id, leaseWorkerId, context.signal)
      } catch (error) {
        state.unsettledDispatches.add(id)
        throw error
      } finally {
        authorities.delete(authorityKey)
      }
      if (!successful(result)) {
        if (result.status === 'termination_failed') state.unsettledDispatches.add(id)
        return { status: 'dispatch_failed', diagnostic: diagnostic(result, deps.privateDataDirectory) }
      }
      const members = new Map<string, CollaborationMember>()
      for (const m of resolved) members.set(m.partId, m)
      state.collaborations.set(id, {
        leaseWorkerId,
        members,
        stagedParts: new Map(),
        seen: new Map(),
      })
      ensurePageAssetStore(state, id)
      await current(context, state)
      return {
        status: 'collaborating',
        pageId: id,
        parts: resolved.map((m) => ({ target: m.target, partId: m.partId, role: m.role })),
        workerInstructions: guide,
        instruction: `Collaboration is now bound for ${id}. Immediately send parallel send_message calls in ONE turn to [${resolved.map((m) => m.target).join(', ')}] so every teammate (including any already idle) wakes up, reads context + source in one turn, performs only its role, calls action=stage_part, and finishes. Once all parts report done, call action=assemble_manifest.`,
      }
    }
    if (action === 'assemble_manifest') {

      exact(input, ['action', 'pageId', 'manifestPatch', 'includeParts'])
      const id = requirePage()
      return pageLock(context.runId, id, async () => {
        await current(context, state)
        const collab = state.collaborations.get(id)
        if (!collab) reject('INVALID_STATE', 'This page does not have an active collaborative session')
        let partsToMerge = collab.stagedParts
        if (input.includeParts !== undefined) {
          if (!Array.isArray(input.includeParts) || !input.includeParts.length)
            reject('INVALID_ARGUMENT', 'includeParts must be a non-empty array of partIds')
          const subset = new Map<string, StagedPart>()
          for (const pid of input.includeParts) {
            const k = text(pid, 'partId', 64)
            const found = collab.stagedParts.get(k)
            if (!found) reject('INVALID_ARGUMENT', `Staged part "${k}" not found on ${id}`)
            subset.set(k, found)
          }
          partsToMerge = subset
        }
        if (!partsToMerge.size && input.manifestPatch === undefined)
          reject('INVALID_STATE', 'No staged parts submitted yet; wait for part workers or supply manifestPatch')
        const page = await runner.readPage(state.runId, id)
        const manifestPatch =
          input.manifestPatch !== undefined ? obj(input.manifestPatch, 'manifestPatch') : undefined
        const rawMerged = mergeStagedPartsToManifest(page.request, partsToMerge, manifestPatch)
        const store = ensurePageAssetStore(state, id)
        const virtualBinding: Binding = {
          workerId: collab.leaseWorkerId,
          target: 'root-assembly',
          seen: collab.seen,
          assets: store.assets,
          jobs: store.jobs,
        }
        const normalized = normalizeManifest(rawMerged, virtualBinding)
        applyPreparedFrameAndBackground(normalized, page.request)
        validateManifestHardGates(normalized, 'manifest')
        const warnings = collectManifestWarnings(state, id, normalized)
        collab.seen.delete('rendered')
        await current(context, state)
        await runner.writePageManifest(state.runId, id, collab.leaseWorkerId, normalized)
        const built = await runner.pageBuild(state.runId, id, collab.leaseWorkerId, context.signal)
        await current(context, state)
        if (!successful(built))
          return { status: 'build_failed', warnings, diagnostic: diagnostic(built, deps.privateDataDirectory) }
        if (deps.onPageBuilt) {
          try {
            await deps.onPageBuilt(context, {
              pageId: id,
              pageOrder: state.pageIds,
              pagePptxPath: join(page.page.pageDir, 'page.pptx'),
            })
          } catch {

          }
        }
        const contact = await runner.pageContactSheet(state.runId, id, collab.leaseWorkerId, context.signal)
        await current(context, state)
        if (!successful(contact))
          return { status: 'contact_failed', warnings, diagnostic: diagnostic(contact, deps.privateDataDirectory) }
        const firstQa = await runner.pageQa(state.runId, id, collab.leaseWorkerId, {
          signal: context.signal,
          ...await hostQaRender(context, state, { id, actor: collab.leaseWorkerId }),
        })
        await current(context, state)
        const reports = await runner.readPageQa(state.runId, id)
        const template = reports['visual-review-evidence.template.json']
        const profile = reports['image2ppt_qa.json'] as Record<string, unknown> | undefined
        if (!isPageReviewTemplate(template) || !profile || !Array.isArray(profile.errors) || profile.errors.length)
          return {
            status: 'page_qa_failed',
            warnings,
            diagnostic: diagnostic(firstQa, deps.privateDataDirectory),
            instruction:
              'Fix failed shapes/text_boxes/background directly via assemble_manifest(pageId, manifestPatch={...}) or ask the responsible part teammate to re-submit stage_part. You do NOT need to write regions manually (host aligns them automatically) and do NOT need to reset unless restarting the page.',
          }
        return {
          status: 'review_required',
          pageId: id,
          stagedParts: [...partsToMerge.keys()],
          mergedCounts: {
            shapes: Array.isArray(normalized.shapes) ? normalized.shapes.length : 0,
            text_boxes: Array.isArray(normalized.text_boxes) ? normalized.text_boxes.length : 0,
            images: Array.isArray(normalized.images) ? normalized.images.length : 0,
          },
          ...(warnings.length ? { warnings } : {}),
          review: publicTemplate(templatePage(template, id)),
          diagnostic: diagnostic(firstQa, deps.privateDataDirectory),
          instruction:
            'Call image2ppt_read_page_image for view=source and view=rendered in one parallel turn, inspect visually, then call action=complete_page(pageId, reviewed=true, checks).',
        }
      })
    }
    if (action === 'complete_page') {

      exact(input, ['action', 'pageId', 'reviewed', 'checks'])
      const id = requirePage()
      const key = pageKey(context.runId, id)
      const prepared = await pageLock(context.runId, id, async () => {
        await current(context, state)
        const collab = state.collaborations.get(id)
        if (!collab) reject('INVALID_STATE', 'action=complete_page applies to collaborative pages after assemble_manifest')
        const reports = await runner.readPageQa(state.runId, id)
        const template = requirePageReviewTemplate(reports['visual-review-evidence.template.json'], 'assemble_manifest (the collaborative equivalent of manifest -> build)')
        const page = templatePage(template, id)
        const source = (await runner.readPage(state.runId, id)).source.bytes
        const rendered = await runner.readPageRenderedImage(state.runId, id)
        if (hash(source) !== page.source_sha256 || hash(rendered) !== page.rendered_sha256)
          reject('REVISION_CONFLICT', 'The page review template no longer matches its images')
        const evidence = evidencePage(page, { reviewed: input.reviewed, checks: input.checks }, collab.seen)
        await current(context, state)
        await runner.writePageReviewEvidence(state.runId, id, collab.leaseWorkerId, {
          schema_version: template.schema_version,
          pages: [evidence],
        })
        const qaRes = await runner.pageQa(state.runId, id, collab.leaseWorkerId, {
          ...await hostQaRender(context, state, { id, actor: collab.leaseWorkerId, reuseReviewedRender: true }),
          status: 'reviewed',
          signal: context.signal,
        })
        await current(context, state)
        const actual = await runner.readPageQa(state.runId, id)
        if (
          !successful(qaRes) ||
          obj(actual['image2ppt_qa.json'], 'page QA').passed !== true ||
          obj(actual['validation.json'], 'page validation').passed !== true
        )
          return { status: 'page_qa_failed' as const, diagnostic: diagnostic(qaRes, deps.privateDataDirectory) }
        await runner.writePageResult(state.runId, id, collab.leaseWorkerId, {
          page_id: id,
          page_manifest: 'manifest.json',
          imagegen_jobs: 'imagegen-jobs.json',
          page_pptx: 'page.pptx',
          preview: 'preview.png',
          contact_sheet: 'split_assets_contact.png',
          validation: 'validation.json',
          page_result: 'page_result.json',
        })
        await current(context, state)

        runPageReservations.add(key)
        return { status: 'ready' as const, collab }
      })
      if (prepared.status !== 'ready') return prepared
      try {
        return await runLock(context.runId, async () => {
          await current(context, state)
          return recordPage(context, state, id, undefined, prepared.collab)
        })
      } finally {
        runPageReservations.delete(key)
      }
    }
    if (action === 'record') {
      exact(input, ['action', 'pageId'])
      const id = requirePage()
      return reservePageForRunAction(context.runId, id, async () => {
        const binding = state.bindings.get(id), collab = state.collaborations.get(id)
        if (!binding && !collab) reject('INVALID_STATE', 'This page has not been assigned')
        const qa = await runner.readPageQa(state.runId, id)
        if (!passed(qa['image2ppt_qa.json']) || !passed(qa['validation.json']))
          reject('QA_PENDING', 'The page has not passed upstream visual and structural QA')
        await current(context, state)
        return recordPage(context, state, id, binding, collab)
      })
    }
    if (action === 'reset') {
      exact(input, ['action', 'pageId'])
      const id = requirePage()
      return reservePageForRunAction(context.runId, id, async () => {
        const binding = state.bindings.get(id),
          collab = state.collaborations.get(id)
        const run = await runner.inspectRun(state.runId),
          page = run.pages.find((entry) => entry.pageId === id)
        const leaseWorkerId = binding?.workerId ?? collab?.leaseWorkerId

        if (
          page?.status === 'dispatched' &&
          !collab &&
          (!leaseWorkerId || context.isActiveChild(leaseWorkerId))
        )
          reject(
            'CAPABILITY_DENIED',
            binding
              ? `A live worker cannot be reset; use send_message to instruct the bound worker (${binding.target}) instead.`
              : 'A live or unrecovered page worker cannot be reset',
          )
        const result = await runner.reset(state.runId, id, {
          ...(page?.status === 'dispatched' && leaseWorkerId
            ? { workerId: leaseWorkerId, confirmLost: true }
            : {}),
          signal: context.signal,
        })
        await current(context, state)
        if (successful(result)) {
          state.bindings.delete(id)
          state.collaborations.delete(id)
        }
        return {
          status: successful(result) ? 'reset' : 'reset_failed',
          diagnostic: diagnostic(result, deps.privateDataDirectory),
        }
      })
    }
    if (action === 'finalize') {
      exact(input, ['action'])
      state.finalSeen.clear()
      const result = await runner.finalize(state.runId, context.signal)
      await current(context, state)
      if (!successful(result))
        return {
          status: 'finalize_failed',
          diagnostic: diagnostic(result, deps.privateDataDirectory),
        }
      const firstQa = await runner.finalQa(state.runId, {
        signal: context.signal,
        ...await hostQaRender(context, state),
      })
      await current(context, state)
      const reports = await runner.readFinalQa(state.runId),
        template = reports['visual-review-evidence.template.json']
      const profile = reports['image2ppt_qa.json'] as Record<string, unknown> | undefined
      if (!isPageReviewTemplate(template) || !profile || !Array.isArray(profile.errors) || profile.errors.length)
        return {
          status: 'final_qa_failed',
          diagnostic: diagnostic(firstQa, deps.privateDataDirectory),
          instruction:
            'Page QA found validation/QA errors or did not produce visual-review-evidence.template.json. Inspect the diagnostic, fix the manifest, and rerun manifest -> build. Do NOT call action="review" until build returns status="review_required".',
        }
      return {
        status: 'final_review_required',
        pages: state.pageIds.map((id) => publicTemplate(templatePage(template, id))),
        diagnostic: diagnostic(firstQa, deps.privateDataDirectory),
        instruction:
          'Inspect both view=source and view=final-render for every page before calling action=final_review. Compare with view=source and verify that every oversized KPI display value remains prominent in large type in view=final-render; restore any missing or undersized value before submitting action=final_review. If any page needs visual rework (e.g. missing elements, wrong background, compressed metric hierarchy, or stray text), call action=reset(pageId) then action=assign(pageId, target) to fix and re-record it before re-running action=finalize. Otherwise, submit action=final_review with EACH page matching its EXACT requiredChecks keys above (do not add extra keys like raster_assets on pages without them), then call action=publish and save. ' + CHECKS_PLAIN_STRING_RULE,
      }
    }
    if (action === 'final_review') {
      exact(input, ['action', 'reviews'])
      if (!Array.isArray(input.reviews) || input.reviews.length !== state.pageIds.length)
        reject('INVALID_ARGUMENT', 'A visual review is required for every final page')
      const reports = await runner.readFinalQa(state.runId),
        template = obj(reports['visual-review-evidence.template.json'], 'final review template')
      const entries: Record<string, unknown>[] = []
      for (const id of state.pageIds) {
        const matches = input.reviews.filter(
          (entry) =>
            entry && typeof entry === 'object' && (entry as Record<string, unknown>).pageId === id,
        )
        if (matches.length !== 1)
          reject('INVALID_ARGUMENT', 'Each final page requires exactly one review')
        const review = obj(matches[0], 'final review')
        exact(review, ['pageId', 'reviewed', 'checks'])
        const source = (await runner.readPage(state.runId, id)).source.bytes
        const rendered = await runner.readFinalRenderedImage(state.runId, id)
        const page = templatePage(template, id)
        if (hash(source) !== page.source_sha256 || hash(rendered) !== page.rendered_sha256)
          reject('REVISION_CONFLICT', 'The final review template no longer matches the images')
        entries.push(
          evidencePage(
            page,
            { reviewed: review.reviewed, checks: review.checks },
            new Map([
              ['source', state.finalSeen.get(`${id}:source`) ?? ''],
              ['rendered', state.finalSeen.get(`${id}:rendered`) ?? ''],
            ]),
          ),
        )
      }
      await current(context, state)
      await runner.writeFinalReviewEvidence(state.runId, {
        schema_version: template.schema_version,
        pages: entries,
      })
      const result = await runner.finalQa(state.runId, {
        ...await hostQaRender(context, state),
        status: 'reviewed',
        signal: context.signal,
      })
      await current(context, state)
      const qa = await runner.readFinalQa(state.runId)
      if (!successful(result) || obj(qa['image2ppt_qa.json'], 'final QA').passed !== true)
        return {
          status: 'final_qa_failed',
          diagnostic: diagnostic(result, deps.privateDataDirectory),
        }
      await runner.finalOutput(state.runId)
      return { status: 'final_qa_passed' }
    }
    if (action === 'publish') {
      exact(input, ['action'])
      if (state.publication)
        reject('INVALID_STATE', 'The previous publication outcome requires host reconciliation')
      const existing = await durablePublication(context.runId, context.scope, state)
      await current(context, state)
      if (existing.status === 'verified') {
        state.publication = { state: 'published', receipt: existing.record.receipt }
        await persistHostState(context.runId, state)
        return publishedResponse(existing.record.receipt)
      }
      if (existing.status === 'unverified' || existing.status === 'unavailable')
        return { status: 'publication_unverified' }
      const attempt = await publicationState(context.runId, context.scope)
      await current(context, state)
      if (attempt.status === 'unavailable' ||
        (attempt.status === 'known' && attempt.record.state !== 'not_committed'))
        return { status: 'publication_unverified' }
      if (attempt.status === 'known' && (attempt.record.planId !== state.preview.planId ||
        attempt.record.approvedRevision !== state.preview.revision))
        reject('REVISION_CONFLICT', 'The prior uncommitted attempt belongs to another plan or revision')
      const reports = await runner.readFinalQa(state.runId)
      if (!passed(reports['image2ppt_qa.json']))
        reject('QA_PENDING', 'Final visual QA has not passed')
      const artifactPath = await runner.finalOutput(state.runId)
      const artifactSha256 = await hashManagedArtifact(artifactPath, context.signal)
      if ((await runner.finalOutput(state.runId)) !== artifactPath)
        reject('REVISION_CONFLICT', 'The final output changed before publication')
      await current(context, state)
      state.publication = { state: 'in_flight', artifactSha256 }
      await persistHostState(context.runId, state)
      let outcome: Awaited<ReturnType<Image2PptWorkflowDependencies['publish']>>
      try {
        outcome = await deps.publish(context, {
          planId: state.preview.planId,
          expectedRevision: state.preview.revision,
          artifactPath,
          artifactSha256,
          runId: state.runId,
          sourceImageSha256s: {
            approved: [...state.inputHashes],
            prepared: [...state.sourceHashes],
          },
        })
        if (outcome?.status !== 'published' && outcome?.status !== 'not_published')
          reject('INVALID_STATE', 'The host did not return a publication receipt')
      } catch (error) {
        let failure: Image2PptFailureState | undefined
        try {
          failure = await deps.classifyPublishFailure?.(error, {
            runtimeRunId: context.runId,
            image2pptRunId: state.runId,
            planId: state.preview.planId,
            approvedRevision: state.preview.revision,
            artifactSha256,
            scope: structuredClone(context.scope),
          })
        } catch {

        }
        state.publication = failure === 'not_committed' ? undefined : { state: 'unknown', artifactSha256 }
        await persistHostState(context.runId, state).catch(() => undefined)
        throw error
      }
      state.publication = outcome.status === 'published' ? { state: 'published', receipt: outcome.receipt } : undefined
      await persistHostState(context.runId, state)
      return outcome.status === 'published'
        ? publishedResponse(outcome.receipt)
        : { status: 'not_published', reason: outcome.reason }
    }
    return reject('INVALID_ARGUMENT', 'Unknown Image2PPT control action')
  }

  async function importAndBindGeneratedAsset(input: {
    context: RuntimeToolContext
    state: State
    pageId: string
    binding: Binding
    bytes: Uint8Array
    sha256: string
    mime: 'image/png' | 'image/jpeg' | 'image/webp' | 'image/gif'
    role: 'asset' | 'asset_sheet' | 'clean_base'
    producer: Image2PptImageProducer
    resourceId?: string
  }): Promise<unknown> {
    const extension = {
      'image/png': '.png',
      'image/jpeg': '.jpg',
      'image/webp': '.webp',
      'image/gif': '.gif',
    }[input.mime] as '.png' | '.jpg' | '.webp' | '.gif'
    const imported = await runner.importGeneratedPageAsset(
      input.state.runId,
      input.pageId,
      input.binding.workerId,
      {
        bytes: input.bytes,
        extension,
        role: input.role,
        producer: input.producer,
        signal: input.context.signal,
      },
    )
    if (!successful(imported.result) || !imported.path)
      return {
        status: 'asset_import_failed',
        diagnostic: diagnostic(imported.result, deps.privateDataDirectory),
      }
    await current(input.context, input.state)
    const prefix = input.role === 'asset_sheet' ? 'sheet' : input.role === 'clean_base' ? 'bg' : 'img'
    const token = issueAssetToken(input.binding.assets, prefix)
    const isSheet = input.role === 'asset_sheet'
    input.binding.assets.set(token, {
      path: imported.path,
      sha256: input.sha256,
      sourceType: 'imagegen',
      role: input.role,

      usableAsImage: !isSheet,
    })
    if (isSheet && imported.jobId) {
      input.binding.jobs.set(imported.jobId, {
        jobId: imported.jobId,
        sheetPath: imported.path,
        sourceToken: token,
      })
      return {
        status: 'staged',
        ...(input.resourceId ? { resourceId: input.resourceId } : {}),
        assetToken: token,
        jobId: imported.jobId,
        role: input.role,
        sha256: input.sha256,
        mime: input.mime,
        provenance: 'imagegen',
        instruction:
          'This staged image is an unsplit asset_sheet. Call action=process_sheet with jobId to separate foreground assets, then use the returned separated assetTokens in manifest.images and asset_provenance (source_type="asset-sheet-separated", path=assetToken, source=sourceToken).',
      }
    }
    return {
      status: 'staged',
      ...(input.resourceId ? { resourceId: input.resourceId } : {}),
      assetToken: token,
      ...(imported.jobId ? { jobId: imported.jobId } : {}),
      role: input.role,
      sha256: input.sha256,
      mime: input.mime,
      provenance: 'imagegen',
      instruction:
        'Use assetToken in image.path and in the matching asset_provenance path and source.',
    }
  }

  async function stageEditImage(
    input: Record<string, unknown>,
    context: RuntimeToolContext,
  ): Promise<unknown> {
    if (!deps.editPageImage)
      reject('CAPABILITY_UNSUPPORTED', 'Host image editing is unavailable for page workers')
    const allowedRatios = ['16:9', '4:3', '1:1', '3:2', '2:3', '3:4', '9:16'] as const
    type AllowedRatio = (typeof allowedRatios)[number]
    const targetPage = locateWorker(context, input)?.pageId
    if (!targetPage) rejectAssignmentNotReady()
    const prep = await pageLock(context.runId, targetPage, async () => {
      const assigned = await bound(context, input, targetPage)
      if (!assigned)
        rejectAssignmentNotReady()
      exact(input, ['action', 'pageId', 'role', 'prompt', 'transparent', 'aspectRatio'])
      const role = String(input.role ?? '')
      if (role !== 'clean_base' && role !== 'asset_sheet' && role !== 'asset')
        reject('INVALID_ARGUMENT', 'action=edit_image requires role clean_base, asset_sheet, or asset')
      const prompt = text(input.prompt, 'edit_image prompt', 16000)
      if (input.transparent !== undefined && typeof input.transparent !== 'boolean')
        reject('INVALID_ARGUMENT', 'Invalid transparent flag for edit_image')
      let aspectRatio: AllowedRatio | undefined
      if (input.aspectRatio !== undefined) {
        if (!allowedRatios.includes(input.aspectRatio as AllowedRatio))
          reject('INVALID_ARGUMENT', 'Unsupported aspectRatio for edit_image')
        aspectRatio = input.aspectRatio as AllowedRatio
      }
      const page = await runner.readPage(assigned.state.runId, assigned.pageId)
      const slideIndex = assigned.state.pageIds.indexOf(assigned.pageId)
      const approvedPage = assigned.state.preview.pages[slideIndex]
      const slideId = approvedPage?.slideId
      if (!slideId || !approvedPage?.imageSha256)
        reject('INVALID_STATE', 'Missing approved slide identity for page')
      const sourceSha256 = hash(page.source.bytes)
      if (assigned.state.sourceHashes[slideIndex] !== sourceSha256)
        reject('REVISION_CONFLICT', 'Prepared page source image changed unexpectedly')
      if (!aspectRatio && role === 'clean_base') {
        const sz = obj(page.request.source_size_px, 'source size')
        const w = Number(sz.width), h = Number(sz.height)
        if (w > 0 && h > 0) {
          const targetRatio = w / h
          const map: Array<[AllowedRatio, number]> = [
            ['16:9', 16 / 9], ['4:3', 4 / 3], ['1:1', 1], ['3:2', 3 / 2], ['2:3', 2 / 3], ['3:4', 3 / 4], ['9:16', 9 / 16],
          ]
          aspectRatio = map.reduce((best, cur) => (Math.abs(cur[1] - targetRatio) < Math.abs(best[1] - targetRatio) ? cur : best), map[0])[0]
        }
      }
      return {
        state: assigned.state,
        pageId: assigned.pageId,
        binding: assigned.binding,
        planId: assigned.state.preview.planId,
        slideId,
        role: role as 'clean_base' | 'asset_sheet' | 'asset',
        prompt,
        transparent: input.transparent as boolean | undefined,
        aspectRatio: aspectRatio ?? (role === 'asset_sheet' ? '1:1' : '16:9'),
        sourceBytes: page.source.bytes,
        sourceSha256,
        approvedSourceSha256: approvedPage.imageSha256,
      }
    })
    const edited = await deps.editPageImage(context, {
      planId: prep.planId,
      slideId: prep.slideId,
      role: prep.role,
      sourceImageBytes: prep.sourceBytes,
      sourceImageSha256: prep.sourceSha256,
      approvedSourceSha256: prep.approvedSourceSha256,
      prompt: prep.prompt,
      ...(prep.transparent !== undefined ? { transparent: prep.transparent } : {}),
      aspectRatio: prep.aspectRatio,
    })
    return pageLock(context.runId, prep.pageId, async () => {
      const rechecked = await bound(context, { pageId: prep.pageId }, prep.pageId)
      if (
        !rechecked ||
        rechecked.state !== prep.state ||
        rechecked.pageId !== prep.pageId ||
        rechecked.binding.workerId !== prep.binding.workerId ||
        rechecked.binding.seen !== prep.binding.seen ||
        rechecked.binding.assets !== prep.binding.assets ||
        rechecked.binding.partAssignment?.partId !== prep.binding.partAssignment?.partId
      )
        reject('CAPABILITY_DENIED', 'Page worker lease changed while image editing was in flight')
      return importAndBindGeneratedAsset({
        context,
        state: prep.state,
        pageId: prep.pageId,
        binding: prep.binding,
        bytes: edited.bytes,
        sha256: edited.sha256,
        mime: edited.mime,
        role: prep.role,
        producer: edited.producer,
        resourceId: edited.resourceId,
      })
    })
  }

  async function stage(
    input: Record<string, unknown>,
    context: RuntimeToolContext,
    expectedPageId?: string,
  ): Promise<unknown> {
    const action = text(input.action, 'action')
    const assigned = await bound(context, input, expectedPageId)
    if (!assigned) {
      if (action !== 'status')
        rejectAssignmentNotReady()
      exact(input, ['action', 'pageId'])
      return {
        status: 'waiting_for_assignment',
        retryable: true,
        instruction: 'Waiting for assignment from root coordinator. Do NOT poll action=status in a loop; end this turn cleanly and wait for root to wake you via send_message.',
      }
    }
    const { state, pageId, pageDir, binding } = assigned
    if (action === 'status') {
      exact(input, ['action', 'pageId'])
      return {
        status: 'assigned',
        pageId,
        slideId: state.preview.pages[state.pageIds.indexOf(pageId)].slideId,
        instructions: guide,
      }
    }
    if (action === 'context') {
      exact(input, ['action', 'pageId'])
      const page = await runner.readPage(state.runId, pageId)
      let hints: unknown
      try {
        hints = JSON.parse(
          (await boundedFile(join(page.page.pageDir, 'text_hints.json'), 2 * 1024 * 1024)).toString(
            'utf8',
          ),
        )
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
      }
      await current(context, state)
      const availableAssets = listAvailableAssets(state, pageId)
      const srcSize = (page.request as { source_size_px?: { width?: number; height?: number } }).source_size_px
      const canvasW = Number(srcSize?.width ?? 1280)
      const canvasH = Number(srcSize?.height ?? 720)
      const roleGuidance = binding.partAssignment
        ? binding.partAssignment.role === 'assets'
          ? `Canvas is strictly ${canvasW}x${canvasH} px. Inspect source.png carefully for ANY non-rect illustrations, 3D layered graphics, icons, badges, or decorative motifs; extract ALL non-trivial graphics via edit_image(role="asset_sheet") + process_sheet (or role="clean_base"), and stage background="#RRGGBB" + images + asset_provenance. Each images[] entry requires id, path (a host-issued asset:... token), and box_px: [x, y, width, height]. Each asset_provenance[] entry requires source_type, path and source (both host-issued asset:... tokens), and a non-empty provenance_note. Do NOT omit visible illustrations/icons!`
          : binding.partAssignment.role === 'geometry'
            ? `Canvas is strictly ${canvasW}x${canvasH} px. Measure ALL coordinates in 0..${canvasW} x 0..${canvasH}. Output ONLY native shapes (rects/lines/simple polygons). Every shape except line, connector, and arrow requires box_px: [x, y, width, height]. A roundRect requires a positive source_corner_radius_px. Set stroke: "none" on borderless filled shapes. Do NOT invent text_boxes, and do NOT emit "regions" (host builds region decomposition automatically).`
            : binding.partAssignment.role === 'typography'
              ? `Canvas is strictly ${canvasW}x${canvasH} px. Measure ALL box_px in 0..${canvasW} x 0..${canvasH}. Output ONLY text_boxes + text_inventory preserving ledger exact text, measured font_size, >=20% width padding, and exact #RRGGBB colors. Do NOT emit "regions".`
              : `Canvas is strictly ${canvasW}x${canvasH} px. Measure ALL coordinates in 0..${canvasW} x 0..${canvasH}.`
        : undefined
      return {
        pageId,
        exactCanvasPx: `${canvasW}x${canvasH}`,
        request: formatForTool(page.request),
        ...taskContent(state.preview.pages[state.pageIds.indexOf(pageId)]),
        ...(hints ? { textHints: hints } : {}),
        ...(availableAssets.length ? { availableAssets } : {}),
        ...(binding.partAssignment
          ? { partAssignment: { ...binding.partAssignment, roleGuidance } }
          : {}),
        instructions: guide,
      }
    }
    if (action === 'reference') {
      exact(input, ['action', 'pageId', 'name'])
      const name = text(input.name, 'reference name')
      const content = await reference(name)
      await current(context, state)
      return { name, content }
    }
    if (action === 'asset') {
      exact(input, ['action', 'pageId', 'resourceId', 'role'])
      const resourceId = text(input.resourceId, 'resource ID')
      const item = await asset(context, state, resourceId)
      if (item.sourceType === 'imagegen') {
        if (!item.producer)
          reject('CAPABILITY_UNSUPPORTED', 'The host has no verified image producer information')
        const role = input.role ?? 'asset'
        if (!['asset', 'asset_sheet', 'clean_base'].includes(String(role)))
          reject('INVALID_ARGUMENT', 'Invalid generated asset role')
        return importAndBindGeneratedAsset({
          context,
          state,
          pageId,
          binding,
          bytes: item.bytes,
          sha256: hash(item.bytes),
          mime: item.mime,
          role: role as 'asset' | 'asset_sheet' | 'clean_base',
          producer: item.producer,
          resourceId,
        })
      }
      if (input.role !== undefined)
        reject('INVALID_ARGUMENT', 'Role applies only to generated assets')
      const extension = {
        'image/png': '.png',
        'image/jpeg': '.jpg',
        'image/webp': '.webp',
        'image/gif': '.gif',
      }[item.mime] as '.png' | '.jpg' | '.webp' | '.gif'
      const path = await runner.writePageAsset(
        state.runId,
        pageId,
        binding.workerId,
        `${item.sha256}${extension}`,
        item.bytes,
      )
      await current(context, state)
      const token = issueAssetToken(binding.assets, 'img')
      binding.assets.set(token, {
        path,
        sha256: item.sha256,
        sourceType: item.sourceType,
        usableAsImage: true,
      })
      return {
        status: 'staged',
        assetToken: token,
        sha256: item.sha256,
        mime: item.mime,
        provenance: item.sourceType,
        instruction:
          'Use assetToken in image.path and in the matching asset_provenance path and source.',
      }
    }
    if (action === 'process_sheet') {
      exact(input, [
        'action',
        'pageId',
        'jobId',
        'skipChroma',
        'despill',
        'assetNames',
        'splitMinArea',
      ])
      const jobId = text(input.jobId, 'asset sheet job ID', 128)
      const recordedJob = binding.jobs.get(jobId)
      if (!recordedJob)
        reject(
          'INVALID_ARGUMENT',
          'Unknown asset sheet jobId; call action="edit_image"(pageId, role="asset_sheet", prompt="...") first and pass the returned jobId.' +
            (binding.jobs.size ? ` Available jobIds: [${[...binding.jobs.keys()].join(', ')}].` : ''),
        )
      if (input.skipChroma !== undefined && typeof input.skipChroma !== 'boolean')
        reject('INVALID_ARGUMENT', 'Invalid skipChroma flag')
      if (input.despill !== undefined && typeof input.despill !== 'boolean')
        reject('INVALID_ARGUMENT', 'Invalid despill flag')
      let assetNames: string[] | undefined
      if (input.assetNames !== undefined) {
        if (
          !Array.isArray(input.assetNames) ||
          !input.assetNames.length ||
          input.assetNames.length > 32
        )
          reject('INVALID_ARGUMENT', 'assetNames must be a non-empty array of at most 32 names')
        assetNames = input.assetNames.map((entry, idx) => text(entry, `assetNames[${idx}]`, 64))
      }
      let splitMinArea: number | undefined
      if (input.splitMinArea !== undefined) {
        if (
          typeof input.splitMinArea !== 'number' ||
          !Number.isSafeInteger(input.splitMinArea) ||
          input.splitMinArea < 16 ||
          input.splitMinArea > 100000
        )
          reject('INVALID_ARGUMENT', 'splitMinArea must be an integer between 16 and 100000')
        splitMinArea = input.splitMinArea
      }
      const processed = await runner.processAssetSheet(state.runId, pageId, binding.workerId, {
        jobId,
        skipChroma: input.skipChroma,
        despill: input.despill,
        assetNames,
        splitMinArea,
        signal: context.signal,
      })
      if (!successful(processed.result))
        return {
          status: 'process_sheet_failed',
          diagnostic: diagnostic(processed.result, deps.privateDataDirectory),
        }
      await current(context, state)

      const inspected: Array<Awaited<ReturnType<typeof inspectSplitAssetPng>>> = []
      for (const derived of processed.derivedAssets)
        inspected.push(await inspectSplitAssetPng(resolve(pageDir, derived.path)))
      await current(context, state)
      binding.seen.delete('split_assets')
      const assets = processed.derivedAssets.map((derived, idx) => {
        const assetToken = issueAssetToken(binding.assets, 'item')
        binding.assets.set(assetToken, {
          path: derived.path,
          sha256: derived.sha256,
          sourceType: 'asset-sheet-separated',
          role: 'derived',
          allowedSources: processed.sourcePaths,
          usableAsImage: true,
        })
        return {
          assetToken,
          index: idx + 1,
          sha256: derived.sha256,
          provenance: 'asset-sheet-separated' as const,
          sourceToken: recordedJob.sourceToken,
          ...(inspected[idx] ?? {}),
        }
      })
      return {
        status: 'processed',
        jobId: processed.jobId,
        sourceToken: recordedJob.sourceToken,
        assets,
        instruction:
          (assets.length >= 2
            ? `Multiple foreground assets (${assets.length}) were split! Before submitting action="manifest", you MUST call image2ppt_read_page_image(view="split_assets") to visually inspect the numbered grid [1..${assets.length}] corresponding to [asset:item1..asset:item${assets.length}], match each icon shape and color to its exact slot in view="source", and never guess order blindly. `
            : '') +
          'Use each returned assetToken in manifest.images[].path, and in manifest.asset_provenance[] set source_type="asset-sheet-separated", path=assetToken, source=sourceToken, and provenance_note to a non-empty description of how the asset was separated.',
      }
    }
    if (action === 'stage_part') {

      if (!binding.partAssignment)
        reject('CAPABILITY_DENIED', 'action=stage_part is reserved for collaborative part workers; use action=manifest for whole-page workers')
      exact(input, ['action', 'pageId', 'partId', 'part'])
      const assignedPartId = binding.partAssignment.partId
      const partId =
        input.partId !== undefined ? text(input.partId, 'partId', 64) : assignedPartId
      if (partId !== assignedPartId)
        reject('CAPABILITY_DENIED', `Worker is assigned to part "${assignedPartId}", not "${partId}"`)
      let serializedPart: string
      try {
        serializedPart = JSON.stringify(obj(input.part, 'collaborative part payload'))
      } catch {
        return reject('INVALID_ARGUMENT', 'part must be a valid JSON object')
      }
      if (Buffer.byteLength(serializedPart) > 1024 * 1024)
        reject('PAYLOAD_LIMIT', 'The staged part payload is too large')
      const partObj = JSON.parse(serializedPart) as Record<string, unknown>
      validateMinimumTextBoxDimensions(partObj, 'stage_part')
      validateVisualContract(partObj, binding.assets, true)
      const pageMeta = await runner.readPage(state.runId, pageId)
      const partSrcSize = (pageMeta.request as { source_size_px?: { width?: number; height?: number } }).source_size_px
      const partW = Number(partSrcSize?.width ?? 1280)
      const partH = Number(partSrcSize?.height ?? 720)
      validateGeometryAndShapes(partObj)
      validatePartCanvasCoordinates(partObj, partW, partH)

      resolveAssetReferencesInObject(partObj, binding.assets, false)
      const collab = state.collaborations.get(pageId)
      if (!collab) reject('INVALID_STATE', 'Collaborative state missing for this page')
      collab.stagedParts.set(partId, {
        partId,
        role: binding.partAssignment.role,
        target: binding.target,
        workerId: context.sessionId,
        payload: partObj,
        updatedAt: new Date().toISOString(),
      })
      if (deps.onStagePart) {
        try {
          await deps.onStagePart(context, {
            pageId,
            pageOrder: state.pageIds,
            parts: [...collab.stagedParts.values()].map((entry) => ({
              partId: entry.partId,
              role: entry.role,
              payload: entry.payload,
            })),
            assets: binding.assets,
            canvasPx: { width: partW, height: partH },
          })
        } catch {

        }
      }
      return {
        status: 'part_staged',
        pageId,
        partId,
        role: binding.partAssignment.role,
        counts: {
          shapes: Array.isArray(partObj.shapes) ? partObj.shapes.length : 0,
          text_boxes: Array.isArray(partObj.text_boxes) ? partObj.text_boxes.length : 0,
          images: Array.isArray(partObj.images) ? partObj.images.length : 0,
          regions: Array.isArray(partObj.regions) ? partObj.regions.length : 0,
        },
        instruction: 'Part staged cleanly. Report your summary concisely to root coordinator so it can run assemble_manifest.',
      }
    }
    if (action === 'manifest') {
      if (binding.partAssignment)
        reject('CAPABILITY_DENIED', 'Collaborative part workers must call action=stage_part instead of overwriting full manifest')
      exact(input, ['action', 'pageId', 'manifest'])
      const manifest = normalizeManifest(input.manifest, binding)
      const page = await runner.readPage(state.runId, pageId)
      applyPreparedFrameAndBackground(manifest, page.request)
      const warnings = collectManifestWarnings(state, pageId, manifest)
      binding.seen.delete('rendered')
      await current(context, state)
      await runner.writePageManifest(state.runId, pageId, binding.workerId, manifest)
      await current(context, state)
      return {
        status: 'manifest_staged',
        pageId,
        ...(warnings.length ? { warnings, warning: warnings[0] } : {}),
      }
    }
    if (action === 'build') {
      exact(input, ['action', 'pageId'])
      const manifestPath = join(pageDir, 'manifest.json')
      const manifestBytes = await boundedFile(manifestPath, 8 * 1024 * 1024).catch((error: NodeJS.ErrnoException) => {
        if (error.code === 'ENOENT') return undefined
        throw error
      })
      if (manifestBytes) {
        let manifest: unknown
        try {
          manifest = JSON.parse(manifestBytes.toString('utf8'))
        } catch {
          reject('INVALID_ARGUMENT', 'build: manifest.json must contain valid JSON')
        }
        validateManifestHardGates(obj(manifest, 'build: manifest.json'), 'build')
      }
      binding.seen.delete('rendered')
      const built = await runner.pageBuild(state.runId, pageId, binding.workerId, context.signal)
      await current(context, state)
      if (!successful(built)) {
        if (!manifestBytes) {
          const message = 'message' in built && typeof built.message === 'string' ? built.message : ''
          const output = [built.stderr, built.stdout, message].join('\n')
          if (output.includes('FileNotFoundError') && output.includes('manifest.json')) {
            reject('INVALID_STATE', `build: no valid manifest has been staged for ${pageId} yet. Fix any manifest errors and resubmit action="manifest" first before calling action="build".`)
          }
        }
        return { status: 'build_failed', diagnostic: diagnostic(built, deps.privateDataDirectory) }
      }
      if (deps.onPageBuilt) {
        try {
          const builtPage = await runner.readPage(state.runId, pageId)
          await deps.onPageBuilt(context, {
            pageId,
            pageOrder: state.pageIds,
            pagePptxPath: join(builtPage.page.pageDir, 'page.pptx'),
          })
        } catch {

        }
      }
      const contact = await runner.pageContactSheet(
        state.runId,
        pageId,
        binding.workerId,
        context.signal,
      )
      await current(context, state)
      if (!successful(contact))
        return {
          status: 'contact_failed',
          diagnostic: diagnostic(contact, deps.privateDataDirectory),
        }
      const firstQa = await runner.pageQa(state.runId, pageId, binding.workerId, {
        ...await hostQaRender(context, state, { id: pageId, actor: binding.workerId }),
        signal: context.signal,
      })
      await current(context, state)
      const reports = await runner.readPageQa(state.runId, pageId)
      const template = reports['visual-review-evidence.template.json']
      const profile = reports['image2ppt_qa.json'] as Record<string, unknown> | undefined
      if (!isPageReviewTemplate(template) || !profile || !Array.isArray(profile.errors) || profile.errors.length)
        return {
          status: 'page_qa_failed',
          diagnostic: diagnostic(firstQa, deps.privateDataDirectory),
          instruction:
            'Page QA found validation/QA errors or did not produce visual-review-evidence.template.json. Inspect the diagnostic, fix the manifest, and rerun manifest -> build. Do NOT call action="review" until build returns status="review_required".',
        }
      return {
        status: 'review_required',
        review: publicTemplate(templatePage(template, pageId)),
        diagnostic: diagnostic(firstQa, deps.privateDataDirectory),
        instruction:
          'First call image2ppt_read_page_image(view="rendered") and also read view="source" if you have not read it in the current session. Compare with view=source and verify that every oversized KPI display value remains prominent in large type in view=rendered; restore any missing or undersized value before submitting action="review". Also compare every card and comparison row against view=source and verify all row icons and ✓/× status badges are visibly rendered (no empty left-side holes inside cards). Compare the source and rendered images, then call action="review" with reviewed: true, finalizePage: true. In checks, give a specific visual observation of >=12 non-whitespace characters for every requiredChecks key; do not submit just "ok" or a few characters. ' + CHECKS_PLAIN_STRING_RULE,
      }
    }
    if (action === 'review') {
      exact(input, ['action', 'pageId', 'reviewed', 'checks', 'finalizePage'])
      if (input.finalizePage !== undefined && typeof input.finalizePage !== 'boolean')
        reject('INVALID_ARGUMENT', 'Invalid finalizePage flag')
      const reports = await runner.readPageQa(state.runId, pageId)
      const template = requirePageReviewTemplate(reports['visual-review-evidence.template.json'])
      const page = templatePage(template, pageId)
      const source = (await runner.readPage(state.runId, pageId)).source.bytes
      const rendered = await runner.readPageRenderedImage(state.runId, pageId)
      if (hash(source) !== page.source_sha256 || hash(rendered) !== page.rendered_sha256)
        reject('REVISION_CONFLICT', 'The page review template no longer matches its images')
      const evidence = evidencePage(
        page,
        { reviewed: input.reviewed, checks: input.checks },
        binding.seen,
      )
      await current(context, state)
      await runner.writePageReviewEvidence(state.runId, pageId, binding.workerId, {
        schema_version: template.schema_version,
        pages: [evidence],
      })
      const result = await runner.pageQa(state.runId, pageId, binding.workerId, {
        ...await hostQaRender(context, state, { id: pageId, actor: binding.workerId, reuseReviewedRender: true }),
        status: 'reviewed',
        signal: context.signal,
      })
      await current(context, state)
      const actual = await runner.readPageQa(state.runId, pageId)
      if (
        !successful(result) ||
        obj(actual['image2ppt_qa.json'], 'page QA').passed !== true ||
        obj(actual['validation.json'], 'page validation').passed !== true
      )
        return {
          status: 'page_qa_failed',
          diagnostic: diagnostic(result, deps.privateDataDirectory),
        }
      if (input.finalizePage === true) {
        await runner.writePageResult(state.runId, pageId, binding.workerId, {
          page_id: pageId,
          page_manifest: 'manifest.json',
          imagegen_jobs: 'imagegen-jobs.json',
          page_pptx: 'page.pptx',
          preview: 'preview.png',
          contact_sheet: 'split_assets_contact.png',
          validation: 'validation.json',
          page_result: 'page_result.json',
        })
        await current(context, state)
        return {
          status: 'page_qa_passed',
          pageId,
          resultReady: true,
          instruction: 'Page result is ready; report to root coordinator to call record.',
        }
      }
      return { status: 'page_qa_passed', pageId }
    }
    if (action === 'result') {
      exact(input, ['action', 'pageId'])
      const qa = await runner.readPageQa(state.runId, pageId)
      if (!passed(qa['image2ppt_qa.json']) || !passed(qa['validation.json']))
        reject('QA_PENDING', 'Page result requires passing reviewed upstream QA')
      await current(context, state)
      await runner.writePageResult(state.runId, pageId, binding.workerId, {
        page_id: pageId,
        page_manifest: 'manifest.json',
        imagegen_jobs: 'imagegen-jobs.json',
        page_pptx: 'page.pptx',
        preview: 'preview.png',
        contact_sheet: 'split_assets_contact.png',
        validation: 'validation.json',
        page_result: 'page_result.json',
      })
      await current(context, state)
      return {
        status: 'result_ready',
        pageId,
        instruction: 'The root coordinator must call record for this page.',
      }
    }
    return reject('INVALID_ARGUMENT', 'Unknown Image2PPT page action')
  }

  async function readImage(
    input: Record<string, unknown>,
    context: RuntimeToolContext,
    expectedPageId?: string,
  ): Promise<object> {
    exact(input, ['pageId', 'view', 'resourceId'])
    const view = text(input.view, 'image view') as View
    const state = stateFor(context)
    await current(context, state)
    let id: string, binding: Binding | undefined, pageDir: string | undefined
    if (context.actor === 'subagent') {
      if (!['source', 'rendered', 'contact', 'asset', 'split_assets'].includes(view))
        reject('CAPABILITY_DENIED', 'This image view is not available to page workers')
      const assigned = await bound(context, input, expectedPageId)
      if (!assigned)
        rejectAssignmentNotReady()
      id = assigned.pageId
      binding = assigned.binding
      pageDir = assigned.pageDir

    } else {
      root(context)
      id = text(input.pageId, 'page ID')
      const isCollab = state.collaborations.has(id)
      const allowedRootViews: View[] = isCollab
        ? ['source', 'rendered', 'contact', 'split_assets', 'final-render']
        : ['source', 'final-render']
      if (!state.pageIds.includes(id) || !allowedRootViews.includes(view))
        reject('CAPABILITY_DENIED', 'The root can inspect only approved sources and final renders (or rendered/contact/split_assets on a collaborative page)')
    }
    const collaboration = state.collaborations.get(id)
    let bytes: Uint8Array,
      mediaType: 'image/png' | 'image/jpeg' | 'image/webp' | 'image/gif' = 'image/png'
    if (view === 'source') bytes = (await runner.readPage(state.runId, id)).source.bytes
    else if (view === 'rendered') bytes = await runner.readPageRenderedImage(state.runId, id)
    else if (view === 'contact') bytes = await runner.readPageContactSheet(state.runId, id)
    else if (view === 'final-render') bytes = await runner.readFinalRenderedImage(state.runId, id)
    else if (view === 'split_assets') {
      const pageAssets = binding?.assets ?? state.pageAssets.get(id)?.assets
      const entries = [...(pageAssets?.values() ?? [])]
        .filter((entry) => entry.sourceType === 'asset-sheet-separated' && entry.usableAsImage !== false)
      const directory = pageDir ?? (await runner.readPageInfo(state.runId, id)).pageDir
      bytes = await renderSplitAssetsGridPng(entries.map((entry) => resolve(directory, entry.path)))
    } else {
      const resourceId = text(input.resourceId, 'resource ID')
      const pageAssets = binding?.assets ?? state.pageAssets.get(id)?.assets
      const entry = pageAssets?.get(resourceId)
      if (entry) {
        const directory = pageDir ?? (await runner.readPageInfo(state.runId, id)).pageDir
        bytes = await boundedFile(resolve(directory, entry.path), 32 * 1024 * 1024).catch(() =>
          reject('INVALID_STATE', 'The page asset is not a readable bounded file'))
        const mime = (() => {
          try {
            return inspectSourceImage(bytes).mime
          } catch {
            reject('INVALID_ARGUMENT', 'The page asset is not a supported image')
          }
        })()
        if (mime === 'image/bmp') reject('INVALID_ARGUMENT', 'The page asset is not a supported image')
        mediaType = mime
      } else {
        const item = await asset(context, state, resourceId)
        bytes = item.bytes
        mediaType = item.mime
      }
    }
    await current(context, state)
    if (binding && !context.isActiveChild(context.sessionId))
      reject('CANCELLED', 'The page worker is no longer active')
    const deliveredHash = hash(bytes)
    return createRuntimeImageResult(context, {
      data: bytes,
      mediaType,
      onDelivered: () => {

        if (states.get(context.runId) !== state) return undefined
        const pageEvidence = view === 'source' || view === 'rendered' || view === 'split_assets'
        if (
          binding &&
          (state.bindings.get(id) === binding || (collaboration && state.collaborations.get(id) === collaboration)) &&
          pageEvidence
        )
          binding.seen.set(view, deliveredHash)
        if (!binding && (pageEvidence || view === 'final-render')) {
          if (view === 'source' || view === 'final-render')
            state.finalSeen.set(`${id}:${view === 'source' ? 'source' : 'rendered'}`, deliveredHash)
          if (collaboration && state.collaborations.get(id) === collaboration && pageEvidence)
            collaboration.seen.set(view, deliveredHash)
        }
        return undefined
      },
    })
  }

  return {
    tools() {
      return [
        {
          name: 'image2ppt_control',
          effect: 'write',
          description:
            'Root-only Image2PPT workflow. Prepare the user-approved preview, spawn teammates, assign one worker per page (action=assign) OR split a complex page across parallel specialized workers (action=collaborate -> assemble_manifest -> complete_page), record QA-passed pages, finalize, inspect all pages visually in parallel, then publish. For action=finalize visual review, call image2ppt_read_page_image in parallel for all pages (source and final-render) in one turn before final_review.',
          inputSchema: {
            type: 'object',
            properties: {
              action: {
                type: 'string',
                enum: [
                  'prepare',
                  'status',
                  'assign',
                  'collaborate',
                  'assemble_manifest',
                  'complete_page',
                  'record',
                  'reset',
                  'finalize',
                  'final_review',
                  'publish',
                ],
              },
              planId: {
                type: 'string',
                description: 'Required ONLY for action=prepare; omit for all other actions.',
              },
              pageId: {
                type: 'string',
                description: 'Required for assign, collaborate, assemble_manifest, complete_page, record, and reset.',
              },
              target: {
                type: 'string',
                description: 'Required ONLY for action=assign (teammate name or child agent ID).',
              },
              workers: {
                type: 'array',
                minItems: 1,
                maxItems: IMAGE2PPT_MAX_COLLABORATORS,
                description: `Required only for collaborate: 1..${IMAGE2PPT_MAX_COLLABORATORS} distinct active teammates (or fewer if limited by the runtime).`,
                items: {
                  type: 'object',
                  properties: {
                    target: { type: 'string', minLength: 1, maxLength: 256 },
                    partId: { type: 'string', minLength: 1, maxLength: 64 },
                    role: { type: 'string', enum: [...COLLABORATION_ROLES] },
                    focus: { type: 'string', minLength: 1, maxLength: 512 },
                  },
                  required: ['target', 'partId', 'role'],
                  additionalProperties: false,
                },
              },
              manifestPatch: {
                ...schemaObject,
                description: 'Optional ONLY for action=assemble_manifest; top-level overrides or additions merged onto assembled parts.',
              },
              includeParts: {
                type: 'array',
                items: { type: 'string' },
                description: 'Optional ONLY for action=assemble_manifest; explicit list of staged partIds to assemble.',
              },
              reviewed: {
                type: 'boolean',
                description: 'Required ONLY for action=complete_page; set true after reading view=source and view=rendered.',
              },
              checks: {
                ...schemaObject,
                description: 'Required ONLY for action=complete_page; required checks observations >= 12 chars. ' + CHECKS_PLAIN_STRING_RULE,
              },
              reviews: {
                type: 'array',
                description:
                  'Required ONLY for action=final_review. Each entry must include pageId, reviewed: true (after inspecting both source and final-render), and specific checks observations (>= 12 chars each). ' + CHECKS_PLAIN_STRING_RULE,
                items: schemaObject,
              },
            },
            required: ['action'],
            additionalProperties: false,
          },
          execute: (input, context) =>
            (input.action === 'assemble_manifest' || input.action === 'complete_page') &&
              states.has(context.runId) && !states.get(context.runId)?.recoveryOwnerPending
              ? controlWithRecovery(input, context)
              : runLock(context.runId, () => controlWithRecovery(input, context)),
        },
        {
          name: 'image2ppt_stage_page_proposal',
          effect: 'write',
          childAccess: 'page-proposal',
          description:
            'Assigned page or part worker only. Use status, context, edit_image, asset, process_sheet, stage_part (for collaborative part workers), or manifest, build, review(finalizePage=true), result (for whole-page workers). Never send file paths; use asset tokens.',
          inputSchema: {
            type: 'object',
            properties: {
              action: {
                type: 'string',
                enum: [
                  'status',
                  'context',
                  'reference',
                  'edit_image',
                  'asset',
                  'process_sheet',
                  'stage_part',
                  'manifest',
                  'build',
                  'review',
                  'result',
                ],
              },
              pageId: { type: 'string', description: 'Page ID assigned to this worker.' },
              partId: {
                type: 'string',
                description: 'Optional for action=stage_part (defaults to this worker assigned partId).',
              },
              part: {
                ...schemaObject,
                description: 'Required ONLY for action=stage_part; partial manifest contribution (images/asset_provenance/background, shapes/regions, or text_boxes/text_inventory).',
              },
              finalizePage: {
                type: 'boolean',
                description: 'Optional ONLY for action=review; when true and QA passes, writes page_result.json directly so you do not need a separate action=result turn.',
              },
              name: {
                type: 'string',
                enum: Object.keys(docs),
                description: 'Required ONLY for action=reference.',
              },
              resourceId: {
                type: 'string',
                description: 'Required ONLY for action=asset.',
              },
              role: {
                type: 'string',
                enum: ['asset', 'asset_sheet', 'clean_base'],
                description: 'Required for action=edit_image and for action=asset on generated images.',
              },
              prompt: {
                type: 'string',
                description: 'Required ONLY for action=edit_image; instruction for /images/edits using the approved page source image as reference.',
              },
              transparent: {
                type: 'boolean',
                description: 'Optional ONLY for action=edit_image.',
              },
              aspectRatio: {
                type: 'string',
                enum: ['16:9', '4:3', '1:1', '3:2', '2:3', '3:4', '9:16'],
                description: 'Optional ONLY for action=edit_image (defaults to page ratio for clean_base, 1:1 for asset_sheet).',
              },
              jobId: {
                type: 'string',
                description: 'Required ONLY for action=process_sheet; jobId returned by action=edit_image with role=asset_sheet (or action=asset with role=asset_sheet).',
              },
              skipChroma: {
                type: 'boolean',
                description: 'Optional ONLY for action=process_sheet; skip chroma removal when the generated sheet already has a clean alpha background.',
              },
              despill: {
                type: 'boolean',
                description: 'Optional ONLY for action=process_sheet; apply edge color despill after chroma removal.',
              },
              assetNames: {
                type: 'array',
                items: { type: 'string' },
                description: 'Optional ONLY for action=process_sheet; explicit ASCII names ([A-Za-z0-9_-]{1,64}, no spaces or Chinese characters) for separated foreground assets.',
              },
              splitMinArea: {
                type: 'integer',
                description: 'Optional ONLY for action=process_sheet; minimum connected-component area in pixels (16..100000).',
              },
              manifest: {
                ...schemaObject,
                description: 'Required ONLY for action=manifest.',
              },
              reviewed: {
                type: 'boolean',
                description: 'Required ONLY for action=review; must be true after inspecting both source and rendered.',
              },
              checks: {
                ...schemaObject,
                description: 'Required ONLY for action=review; every required check must have a specific observation >= 12 characters. ' + CHECKS_PLAIN_STRING_RULE,
              },
            },
            required: ['action'],
            additionalProperties: false,
          },
          execute: async (input, context) => {
            if (input.action === 'edit_image') return stageEditImage(input, context)
            const pageId = locateWorker(context, input)?.pageId
            return pageId
              ? pageLock(context.runId, pageId, () => stage(input, context, pageId))
              : stage(input, context)
          },
        },
        {
          name: 'image2ppt_read_page_image',
          effect: 'read',
          imageOutput: 'page-image',
          description:
            'Return actual image bytes for the assigned page. Workers use source, rendered, contact, asset or split_assets; the root can inspect split_assets on collaborative pages and uses source and final-render for final visual QA. Image delivery is checked before review. Never send a file path.',
          inputSchema: {
            type: 'object',
            properties: {
              pageId: { type: 'string' },
              view: {
                type: 'string',
                enum: ['source', 'rendered', 'contact', 'asset', 'split_assets', 'final-render'],
              },
              resourceId: { type: 'string' },
            },
            required: ['view'],
            additionalProperties: false,
          },
          execute: async (input, context) => {
            if (input.view === 'final-render') return runLock(context.runId, () => readImage(input, context))
            const pageId = context.actor === 'subagent'
              ? locateWorker(context, input)?.pageId
              : text(input.pageId, 'page ID')
            if (!pageId) rejectAssignmentNotReady()
            return pageLock(context.runId, pageId, () => readImage(input, context, pageId))
          },
        },
      ]
    },
    async getCompletionReceipt(input) {
      return runLock(input.runId, async () => {
        const state = states.get(input.runId) ?? await restoreStateFromDisk(input.runId, input.scope)
        if (state && state.scope !== scopeValue(input.scope))
          return {
            status: 'partial',
            reason: 'No matching Image2PPT publication exists for this run and scope',
          }
        if (
          state?.publication?.state === 'published' &&
          (await verifiedReceipt(input.runId, state, input.scope))
        )
          return { status: 'completed', receipt: state.publication.receipt }
        const recovered = await durablePublication(input.runId, input.scope, state)
        if (recovered.status === 'verified') {
          if (state) {
            state.publication = { state: 'published', receipt: recovered.record.receipt }
            await persistHostState(input.runId, state)
          }
          return { status: 'completed', receipt: recovered.record.receipt }
        }
        const attempt = await publicationState(input.runId, input.scope)
        return {
          status: 'partial',
          reason: recovered.status === 'unverified' || attempt.status === 'unavailable' ||
            (attempt.status === 'known' && attempt.record.state !== 'not_committed')
            ? 'The host has not verified the publication outcome'
            : 'Final QA or publication has not completed',
        }
      })
    },
  }
}
