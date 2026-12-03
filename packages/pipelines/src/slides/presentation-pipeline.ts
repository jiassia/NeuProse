import type { PresentationCapabilities, PresentationMode } from './presentation-mode'

export const PRESENTATION_PIPELINE_ROUTES = ['native', 'image-guided'] as const
export type PresentationPipelineRoute = (typeof PRESENTATION_PIPELINE_ROUTES)[number]

export const NATIVE_PIPELINE_STAGES = [
  'intake',
  'outline',
  'slide-plan',
  'style-directions',
  'native-specimen',
  'compile',
  'qa-repair',
  'notes',
  'publish-save',
] as const
export type NativePipelineStage = (typeof NATIVE_PIPELINE_STAGES)[number]

export const IMAGE_GUIDED_PIPELINE_STAGES = [
  'intake',
  'outline',
  'style-directions',
  'style-sample',
  'full-deck-images',
  'refine',
  'confirm',
  'convert',
  'qa',
  'publish-save',
] as const
export type ImageGuidedPipelineStage = (typeof IMAGE_GUIDED_PIPELINE_STAGES)[number]

export type PresentationPipelineStage = NativePipelineStage | ImageGuidedPipelineStage

export const PIPELINE_STATE_COLLECTION = 'presentation-pipeline-states'

export const ALLOWED_TRANSITIONS: Readonly<{
  native: Readonly<Record<NativePipelineStage, readonly NativePipelineStage[]>>
  'image-guided': Readonly<Record<ImageGuidedPipelineStage, readonly ImageGuidedPipelineStage[]>>
}> = {
  native: {
    intake: ['outline'],
    outline: ['slide-plan'],
    'slide-plan': ['style-directions'],
    'style-directions': ['native-specimen'],
    'native-specimen': ['native-specimen', 'compile'],
    compile: ['compile', 'qa-repair'],
    'qa-repair': ['qa-repair', 'compile', 'notes'],
    notes: ['notes', 'publish-save'],
    'publish-save': ['publish-save'],
  },
  'image-guided': {
    intake: ['outline'],
    outline: ['style-directions'],
    'style-directions': ['style-sample'],
    'style-sample': ['style-sample', 'full-deck-images'],
    'full-deck-images': ['full-deck-images', 'refine', 'confirm'],
    refine: ['refine', 'confirm'],
    confirm: ['convert'],
    convert: ['convert', 'qa'],
    qa: ['qa', 'convert', 'publish-save'],
    'publish-save': ['publish-save'],
  },
}

export interface PipelineStageViolationDetail {
  readonly code: 'PIPELINE_STAGE_VIOLATION'
  readonly route: PresentationPipelineRoute
  readonly currentStage: PresentationPipelineStage
  readonly expectedNextStages: readonly PresentationPipelineStage[]
  readonly requestedStage: PresentationPipelineStage
}

export class PipelineStageViolationError extends Error {
  readonly code = 'PIPELINE_STAGE_VIOLATION' as const
  readonly sideEffect = 'none' as const
  readonly route: PresentationPipelineRoute
  readonly currentStage: PresentationPipelineStage
  readonly expectedNextStages: readonly PresentationPipelineStage[]
  readonly requestedStage: PresentationPipelineStage
  readonly detail: PipelineStageViolationDetail

  constructor(
    detail: Omit<PipelineStageViolationDetail, 'code'>,
    message?: string,
  ) {
    const fullDetail: PipelineStageViolationDetail = {
      code: 'PIPELINE_STAGE_VIOLATION',
      route: detail.route,
      currentStage: detail.currentStage,
      expectedNextStages: [...detail.expectedNextStages],
      requestedStage: detail.requestedStage,
    }
    super(
      message ??
        `PIPELINE_STAGE_VIOLATION (${detail.route}): cannot transition from "${detail.currentStage}" to "${detail.requestedStage}"; expected next stage(s): ${detail.expectedNextStages.join(', ') || 'none'}`,
    )
    this.name = 'PipelineStageViolationError'
    this.route = fullDetail.route
    this.currentStage = fullDetail.currentStage
    this.expectedNextStages = fullDetail.expectedNextStages
    this.requestedStage = fullDetail.requestedStage
    this.detail = fullDetail
  }
}

export class PipelineCapabilityError extends Error {
  readonly code: string
  readonly sideEffect = 'none' as const
  readonly missingCapabilities: readonly string[]

  constructor(code: string, message: string, missingCapabilities: readonly string[] = []) {
    super(`${code}: ${message}`)
    this.name = 'PipelineCapabilityError'
    this.code = code
    this.missingCapabilities = [...missingCapabilities]
  }
}

export interface PipelineCapabilityProbe extends PresentationCapabilities {
  readonly imageHealthy?: boolean
  readonly visionHealthy?: boolean
  readonly imageError?: string
  readonly visionError?: string
}

export interface PipelineRouteDecision {
  readonly route: PresentationPipelineRoute
  readonly degraded: boolean
  readonly reason: string
  readonly missingCapabilities: readonly string[]
}

export function stagesForRoute(
  route: PresentationPipelineRoute,
): readonly PresentationPipelineStage[] {
  return route === 'native' ? NATIVE_PIPELINE_STAGES : IMAGE_GUIDED_PIPELINE_STAGES
}

export function isValidPipelineStage(
  route: PresentationPipelineRoute,
  stage: string,
): stage is PresentationPipelineStage {
  return (stagesForRoute(route) as readonly string[]).includes(stage)
}

export function allowedNextStages(
  route: PresentationPipelineRoute,
  currentStage: PresentationPipelineStage,
): readonly PresentationPipelineStage[] {
  if (route === 'native') {
    const map = ALLOWED_TRANSITIONS.native
    return map[currentStage as NativePipelineStage] ?? []
  }
  const map = ALLOWED_TRANSITIONS['image-guided']
  return map[currentStage as ImageGuidedPipelineStage] ?? []
}

export function canTransitionPipelineStage(
  route: PresentationPipelineRoute,
  from: PresentationPipelineStage,
  to: PresentationPipelineStage,
): boolean {
  if (!isValidPipelineStage(route, from) || !isValidPipelineStage(route, to)) return false
  return allowedNextStages(route, from).includes(to)
}

export function resolvePipelineRoute(
  requested: 'auto' | PresentationMode,
  capabilities: PipelineCapabilityProbe,
): PipelineRouteDecision {
  const missingCore: string[] = []
  if (!capabilities.text) missingCore.push('text')
  if (!capabilities.tools) missingCore.push('tools')
  if (!capabilities.nativeExport) missingCore.push('nativeExport')
  if (missingCore.length > 0) {
    throw new PipelineCapabilityError(
      'CAPABILITY_MISSING',
      `Core presentation capabilities missing: ${missingCore.join(', ')}.`,
      missingCore,
    )
  }

  if (requested === 'native') {
    return {
      route: 'native',
      degraded: false,
      reason: 'Native Route A explicitly requested.',
      missingCapabilities: [],
    }
  }

  const missingMedia: string[] = []
  const reasons: string[] = []
  if (!capabilities.image) {
    missingMedia.push('image')
    reasons.push('image generation is not configured')
  } else if (capabilities.imageHealthy === false) {
    missingMedia.push('image:unhealthy')
    reasons.push(
      capabilities.imageError
        ? `image generation is unhealthy (${capabilities.imageError})`
        : 'image generation health probe failed',
    )
  }
  if (!capabilities.vision) {
    missingMedia.push('vision')
    reasons.push('visual understanding is not configured')
  } else if (capabilities.visionHealthy === false) {
    missingMedia.push('vision:unhealthy')
    reasons.push(
      capabilities.visionError
        ? `visual understanding is unhealthy (${capabilities.visionError})`
        : 'visual understanding health probe failed',
    )
  }

  if (missingMedia.length === 0) {
    return {
      route: 'image-guided',
      degraded: false,
      reason: 'Image generation and visual understanding are available and healthy.',
      missingCapabilities: [],
    }
  }

  const gapMessage = `Image-guided Route B unavailable because ${reasons.join(' and ')}.`
  if (requested === 'image-guided') {
    throw new PipelineCapabilityError('CAPABILITY_MISSING', gapMessage, missingMedia)
  }

  return {
    route: 'native',
    degraded: true,
    reason: `${gapMessage} Automatically degraded to pure-LLM native Route A.`,
    missingCapabilities: missingMedia,
  }
}

export interface PipelineStateStore {
  get<T>(collection: string, id: string): T | undefined
  put<T>(collection: string, id: string, value: T): void
}

export interface PipelineStageTransitionEntry {
  readonly from: PresentationPipelineStage | null
  readonly to: PresentationPipelineStage
  readonly at: string
  readonly trigger?: string
  readonly detail?: string
}

export interface PresentationPipelineState {
  readonly schemaVersion: 1
  readonly runId: string
  readonly route: PresentationPipelineRoute
  readonly degraded: boolean
  readonly routeReason: string
  readonly currentStage: PresentationPipelineStage
  readonly completedStages: readonly PresentationPipelineStage[]
  readonly history: readonly PipelineStageTransitionEntry[]
  readonly updatedAt: string
  readonly metadata?: Readonly<Record<string, unknown>>
}

export interface InitPipelineRunInput {
  readonly runId: string
  readonly route: PresentationPipelineRoute
  readonly degraded?: boolean
  readonly routeReason?: string
  readonly initialStage?: PresentationPipelineStage
  readonly metadata?: Record<string, unknown>
}

export function initPipelineRun(
  store: PipelineStateStore,
  input: InitPipelineRunInput,
): PresentationPipelineState {
  const existing = store.get<PresentationPipelineState>(PIPELINE_STATE_COLLECTION, input.runId)
  if (existing && existing.runId === input.runId) {
    return structuredClone(existing)
  }
  const initialStage = input.initialStage ?? 'intake'
  if (!isValidPipelineStage(input.route, initialStage)) {
    throw new PipelineStageViolationError({
      route: input.route,
      currentStage: 'intake',
      expectedNextStages: ['intake'],
      requestedStage: initialStage,
    })
  }
  const now = new Date().toISOString()
  const state: PresentationPipelineState = {
    schemaVersion: 1,
    runId: input.runId,
    route: input.route,
    degraded: input.degraded ?? false,
    routeReason: input.routeReason ?? `Initialized ${input.route} pipeline`,
    currentStage: initialStage,
    completedStages: [],
    history: [
      {
        from: null,
        to: initialStage,
        at: now,
        trigger: 'init',
        detail: input.routeReason,
      },
    ],
    updatedAt: now,
    ...(input.metadata ? { metadata: structuredClone(input.metadata) } : {}),
  }
  store.put(PIPELINE_STATE_COLLECTION, input.runId, state)
  return structuredClone(state)
}

export function getPipelineState(
  store: PipelineStateStore,
  runId: string,
): PresentationPipelineState | undefined {
  const stored = store.get<PresentationPipelineState>(PIPELINE_STATE_COLLECTION, runId)
  return stored ? structuredClone(stored) : undefined
}

export interface AdvancePipelineStageOptions {
  readonly trigger?: string
  readonly detail?: string

  readonly allowSameStage?: boolean

  readonly allowSkipOptional?: boolean
  readonly metadata?: Record<string, unknown>
}

function forwardExpectedStages(
  route: PresentationPipelineRoute,
  currentStage: PresentationPipelineStage,
): PresentationPipelineStage[] {
  const next = allowedNextStages(route, currentStage).filter((s) => s !== currentStage)
  return next.length > 0 ? [...next] : [currentStage]
}

function isAuthorizedOptionalSkip(
  route: PresentationPipelineRoute,
  from: PresentationPipelineStage,
  to: PresentationPipelineStage,
): boolean {
  if (route === 'native') {
    return from === 'style-directions' && to === 'compile'
  }
  return from === 'style-directions' && to === 'full-deck-images'
}

export function advancePipelineStage(
  store: PipelineStateStore,
  runId: string,
  requestedStage: PresentationPipelineStage,
  options: AdvancePipelineStageOptions = {},
): PresentationPipelineState {
  const state = store.get<PresentationPipelineState>(PIPELINE_STATE_COLLECTION, runId)
  if (!state) {
    throw new PipelineStageViolationError(
      {
        route: 'native',
        currentStage: 'intake',
        expectedNextStages: ['intake'],
        requestedStage,
      },
      `PIPELINE_STAGE_VIOLATION: pipeline state for run "${runId}" is not initialized; expected "intake" before "${requestedStage}"`,
    )
  }

  if (!isValidPipelineStage(state.route, requestedStage)) {
    throw new PipelineStageViolationError({
      route: state.route,
      currentStage: state.currentStage,
      expectedNextStages: forwardExpectedStages(state.route, state.currentStage),
      requestedStage,
    })
  }

  const allowSameStage = options.allowSameStage ?? true
  if (requestedStage === state.currentStage) {
    if (!allowSameStage) {
      throw new PipelineStageViolationError({
        route: state.route,
        currentStage: state.currentStage,
        expectedNextStages: forwardExpectedStages(state.route, state.currentStage),
        requestedStage,
      })
    }
    const now = new Date().toISOString()
    const mergedMetadata =
      options.metadata || state.metadata
        ? { ...(state.metadata ?? {}), ...(options.metadata ?? {}) }
        : undefined
    const updated: PresentationPipelineState = {
      ...state,
      updatedAt: now,
      ...(mergedMetadata ? { metadata: structuredClone(mergedMetadata) } : {}),
    }
    store.put(PIPELINE_STATE_COLLECTION, runId, updated)
    return structuredClone(updated)
  }

  const legal =
    canTransitionPipelineStage(state.route, state.currentStage, requestedStage) ||
    (options.allowSkipOptional === true &&
      isAuthorizedOptionalSkip(state.route, state.currentStage, requestedStage))

  if (!legal) {
    throw new PipelineStageViolationError({
      route: state.route,
      currentStage: state.currentStage,
      expectedNextStages: forwardExpectedStages(state.route, state.currentStage),
      requestedStage,
    })
  }

  const now = new Date().toISOString()
  const completed = state.completedStages.includes(state.currentStage)
    ? [...state.completedStages]
    : [...state.completedStages, state.currentStage]
  const mergedMetadata =
    options.metadata || state.metadata
      ? { ...(state.metadata ?? {}), ...(options.metadata ?? {}) }
      : undefined

  const nextState: PresentationPipelineState = {
    ...state,
    currentStage: requestedStage,
    completedStages: completed,
    history: [
      ...state.history,
      {
        from: state.currentStage,
        to: requestedStage,
        at: now,
        ...(options.trigger ? { trigger: options.trigger } : {}),
        ...(options.detail ? { detail: options.detail } : {}),
      },
    ],
    updatedAt: now,
    ...(mergedMetadata ? { metadata: structuredClone(mergedMetadata) } : {}),
  }
  store.put(PIPELINE_STATE_COLLECTION, runId, nextState)
  return structuredClone(nextState)
}

export function assertPipelineStage(
  store: PipelineStateStore,
  runId: string,
  allowedStages: readonly PresentationPipelineStage[],
  requestedStageForError?: PresentationPipelineStage,
): PresentationPipelineState {
  const state = store.get<PresentationPipelineState>(PIPELINE_STATE_COLLECTION, runId)
  const fallbackRequested = requestedStageForError ?? allowedStages[0] ?? 'intake'
  if (!state) {
    throw new PipelineStageViolationError({
      route: 'native',
      currentStage: 'intake',
      expectedNextStages: ['intake'],
      requestedStage: fallbackRequested,
    })
  }
  if (!allowedStages.includes(state.currentStage)) {
    throw new PipelineStageViolationError({
      route: state.route,
      currentStage: state.currentStage,
      expectedNextStages: forwardExpectedStages(state.route, state.currentStage),
      requestedStage: fallbackRequested,
    })
  }
  return structuredClone(state)
}
