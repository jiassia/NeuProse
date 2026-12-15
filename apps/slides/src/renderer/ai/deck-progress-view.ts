import type { AgentToolArgumentProjection } from '@neuprose/ui'
import type { DeckProgressEvent, PageProgressItem, PageProgressStatus } from './slides-skill'
import type { StringKey, TFunc } from '../i18n/locale'

type StageStatus = 'running' | 'done' | 'error'

export type PresentationRoute = 'native' | 'image-guided'

export type PipelineStageStatus =
  | 'pending'
  | 'running'
  | 'waiting-user'
  | 'done'
  | 'error'
  | 'skipped'
  | 'stopped'

export interface PipelineStageSnapshot {
  key: string
  label?: string
  status: PipelineStageStatus
  summary?: string
  done?: number
  total?: number
  detail?: string
}

export interface OutlinePagePreview {
  pageIndex: number
  title: string
  conclusion?: string
  pageType?: string
  layoutVariant?: string
  tags?: string[]
}

export interface OutlinePreviewSnapshot {
  topic?: string
  coreHook?: string
  totalPages: number
  pages: OutlinePagePreview[]
}

export interface StyleDirectionPreview {
  id: string
  name: string
  recommended?: boolean
  selected?: boolean
  aestheticDirection?: string
  titleFontStyle?: string
  bodyFontStyle?: string

  palette: {
    background: string
    surface?: string
    accent: string
    secondaryAccent?: string
    text?: string
  }
}

export interface SubagentProgressSummary {
  id: string
  name: string
  role?: string
  status: 'idle' | 'running' | 'stopping' | 'completed' | 'failed' | 'stopped'
  progressText?: string
  pageIndex?: number
}

const STAGE_LABEL_KEYS: Record<string, StringKey> = {
  intake: 'aiPipelineStageIntake',
  outline: 'aiPipelineStageOutline',
  'slide-plan': 'aiPipelineStageSlidePlan',
  'style-directions': 'aiPipelineStageStyleDirections',
  'native-specimen': 'aiPipelineStageNativeSpecimen',
  'style-sample': 'aiPipelineStageStyleSample',
  'full-deck-images': 'aiPipelineStageFullDeckImages',
  refine: 'aiPipelineStageRefine',
  confirm: 'aiPipelineStageConfirm',
  compile: 'aiPipelineStageCompile',
  convert: 'aiPipelineStageConvert',
  'qa-repair': 'aiPipelineStageQaRepair',
  qa: 'aiPipelineStageQa',
  notes: 'aiPipelineStageNotes',
  'publish-save': 'aiPipelineStagePublishSave',
}

export interface DeckProgressSnapshot {
  streamLabelKey?: StringKey
  style?: { label: string; status: StageStatus; summary: string }
  plan?: { label: string; done: number; total: number; status: StageStatus; summary: string }
  images?: { label: string; done: number; total: number; status: StageStatus; summary: string }
  pages?: {
    label: string
    done: number
    total: number
    status: StageStatus
    summary: string
    items: PageProgressItem[]
  }
  finalTotal?: number
  isDone?: boolean
  doneSummary?: string
  doneOutcome?: 'failed' | 'cancelled'

  route?: PresentationRoute
  routeReason?: string
  currentStage?: string
  stages?: PipelineStageSnapshot[]
  outline?: OutlinePreviewSnapshot
  styleDirections?: StyleDirectionPreview[]
  subagents?: SubagentProgressSummary[]
  activePageIndex?: number
}

export type StepStatus = 'pending' | 'running' | 'waiting-user' | 'done' | 'error' | 'stopped'

export interface DeckProgressStepView {
  key: string
  label: string
  stepStatus: StepStatus
  summary?: string
  detail?: string
  done?: number
  total?: number
}

export interface PageProgressChipView {
  pageIndex: number
  title: string
  status: PageProgressStatus
  error?: string
  subagentRole?: string
}

export interface DeckProgressView {
  head: { text: string; tone: 'running' | 'done' | 'error' }
  steps: DeckProgressStepView[]
  route?: PresentationRoute
  routeLabel?: string
  routeReason?: string
  currentStage?: string
  outline?: OutlinePreviewSnapshot
  styleDirections?: StyleDirectionPreview[]
  pageChips?: PageProgressChipView[]
  subagents?: SubagentProgressSummary[]
  completionRatio?: number
}

function mapPipelineStatus(status: PipelineStageStatus): StepStatus {
  if (status === 'skipped' || status === 'done') return 'done'
  if (status === 'waiting-user') return 'waiting-user'
  if (status === 'error') return 'error'
  if (status === 'stopped') return 'stopped'
  if (status === 'pending') return 'pending'
  return 'running'
}

export function getStageDisplayLabel(stageKey: string, t: TFunc, fallback?: string): string {
  const i18nKey = STAGE_LABEL_KEYS[stageKey]
  if (i18nKey) return t(i18nKey)
  return fallback || stageKey
}

export function reduceDeckProgressSnapshot(
  prev: DeckProgressSnapshot | null,
  event: DeckProgressEvent,
): DeckProgressSnapshot {
  const base: DeckProgressSnapshot = prev ? { ...prev } : {}
  if (event.stage === 'style') {
    return {
      ...base,
      style: { label: event.label, status: event.status, summary: event.summary },
    }
  }
  if (event.stage === 'plan') {
    return {
      ...base,
      plan: {
        label: event.label,
        done: event.done,
        total: event.total,
        status: event.status,
        summary: event.summary,
      },
      ...(event.outlinePages || event.coreHook
        ? {
            outline: {
              ...(base.outline ?? {}),
              ...(event.coreHook ? { coreHook: event.coreHook } : {}),
              totalPages: event.total || event.outlinePages?.length || base.outline?.totalPages || 0,
              pages: event.outlinePages ?? base.outline?.pages ?? [],
            },
          }
        : {}),
    }
  }
  if (event.stage === 'images') {
    return {
      ...base,
      images: {
        label: event.label,
        done: event.done,
        total: event.total,
        status: event.status,
        summary: event.summary,
      },
    }
  }
  if (event.stage === 'pages') {
    return {
      ...base,
      pages: {
        label: event.label,
        done: event.done,
        total: event.total,
        status: event.status,
        summary: event.summary,
        items: event.pages,
      },
      ...(event.activePageIndex !== undefined ? { activePageIndex: event.activePageIndex } : {}),
    }
  }
  if (event.stage === 'pipeline') {
    return {
      ...base,
      route: event.route,
      ...(event.routeReason !== undefined ? { routeReason: event.routeReason } : {}),
      currentStage: event.currentStage,
      stages: event.stages,
      ...(event.outline ? { outline: event.outline } : {}),
      ...(event.styleDirections ? { styleDirections: event.styleDirections } : {}),
      ...(event.subagents ? { subagents: event.subagents } : {}),
      ...(event.activePageIndex !== undefined ? { activePageIndex: event.activePageIndex } : {}),
    }
  }
  return {
    ...base,
    isDone: true,
    finalTotal: event.total,
    doneSummary: event.summary,
    ...(event.outcome ? { doneOutcome: event.outcome } : {}),
  }
}

function buildPageChips(progress: DeckProgressSnapshot): PageProgressChipView[] | undefined {
  const items = progress.pages?.items
  if (!items || items.length === 0) return undefined
  const subagentByPage = new Map<number, string>()
  for (const sub of progress.subagents ?? []) {
    if (typeof sub.pageIndex === 'number' && sub.role) {
      subagentByPage.set(sub.pageIndex, sub.role)
    }
  }
  return items.map((item, idx) => {
    const role = subagentByPage.get(idx)
    return {
      pageIndex: idx,
      title: item.title,
      status: item.status,
      ...(item.error ? { error: item.error } : {}),
      ...(role ? { subagentRole: role } : {}),
    }
  })
}

function deriveDualRouteProgressView(
  progress: DeckProgressSnapshot,
  t: TFunc,
): DeckProgressView {
  const {
    route,
    routeReason,
    currentStage,
    stages = [],
    isDone,
    finalTotal,
    doneSummary,
    doneOutcome,
    outline,
    styleDirections,
    subagents,
  } = progress

  const failed = doneOutcome === 'failed'
  const cancelled = doneOutcome === 'cancelled'
  // Only the producer knows which stages exist and in what order.
  const steps: DeckProgressStepView[] = stages.map((raw) => {
    const { key } = raw
    const label = getStageDisplayLabel(key, t, raw.label)
    let stepStatus = mapPipelineStatus(raw.status)
    if (cancelled && (stepStatus === 'running' || stepStatus === 'waiting-user')) {
      stepStatus = 'stopped'
    }
    const summaryText =
      raw.summary ??
      (raw.done != null && raw.total != null && raw.total > 0
        ? t('aiStageProgressSummary', { done: raw.done, total: raw.total })
        : stepStatus === 'waiting-user'
          ? t('aiPipelineWaitingUser')
          : undefined)
    return {
      key,
      label,
      stepStatus,
      ...(summaryText ? { summary: summaryText } : {}),
      ...(raw.detail ? { detail: raw.detail } : {}),
      ...(raw.done !== undefined ? { done: raw.done } : {}),
      ...(raw.total !== undefined ? { total: raw.total } : {}),
    }
  })

  const hasError = failed || steps.some((s) => s.stepStatus === 'error')
  const waitingStep = steps.find((s) => s.stepStatus === 'waiting-user')
  const runningStep = steps.find((s) => s.stepStatus === 'running')

  let head: DeckProgressView['head']
  if (failed) {
    head = { text: doneSummary || t('aiProgressFailed'), tone: 'error' }
  } else if (cancelled && doneSummary) {
    head = { text: doneSummary, tone: 'done' }
  } else if (isDone && finalTotal != null) {
    head = { text: t('aiProgressDone', { n: finalTotal }), tone: 'done' }
  } else if (hasError) {
    head = { text: t('aiProgressFailed'), tone: 'error' }
  } else if (waitingStep) {
    head = { text: `${waitingStep.label} · ${t('aiPipelineWaitingUser')}`, tone: 'running' }
  } else if (runningStep) {
    head = { text: runningStep.summary || runningStep.label, tone: 'running' }
  } else {
    head = { text: t('aiProgressTitle'), tone: 'running' }
  }

  const doneCount = steps.filter((s) => s.stepStatus === 'done').length
  const pageChips = buildPageChips(progress)

  return {
    head,
    steps,
    ...(route ? { route } : {}),
    ...(route
      ? { routeLabel: route === 'image-guided' ? t('aiRouteImageGuided') : t('aiRouteNative') }
      : {}),
    ...(routeReason ? { routeReason } : {}),
    ...(currentStage ? { currentStage } : {}),
    ...(outline ? { outline } : {}),
    ...(styleDirections ? { styleDirections } : {}),
    ...(pageChips ? { pageChips } : {}),
    ...(subagents ? { subagents } : {}),
    ...(steps.length ? { completionRatio: doneCount / steps.length } : {}),
  }
}

export function deriveDeckProgressView(progress: DeckProgressSnapshot, t: TFunc): DeckProgressView {
  if (progress.streamLabelKey && !progress.isDone && !progress.route && !progress.stages?.length &&
      !progress.style && !progress.plan && !progress.images && !progress.pages) {
    return { head: { text: t(progress.streamLabelKey), tone: 'running' }, steps: [] }
  }
  if ((progress.stages && progress.stages.length > 0) || progress.route) {
    return deriveDualRouteProgressView(progress, t)
  }

  const { style, plan, images, pages, isDone, finalTotal, doneSummary, doneOutcome } = progress
  const failed = doneOutcome === 'failed'

  const stepView = (
    status: StageStatus,
    label: string,
    summary: string,
  ): { label: string; stepStatus: StepStatus } => ({
    label: status === 'done' ? label : summary,
    stepStatus: status === 'done' ? 'done' : status === 'error' ? 'error' : 'running',
  })

  const steps: DeckProgressView['steps'] = []
  if (style) steps.push({ key: 'style', ...stepView(style.status, style.label, style.summary) })
  if (plan) steps.push({ key: 'plan', ...stepView(plan.status, plan.label, plan.summary) })
  if (images) {
    steps.push({ key: 'images', ...stepView(images.status, images.label, images.summary) })
  }
  if (pages) {
    const cancelled = doneOutcome === 'cancelled'

    const allDone = !cancelled && (isDone || pages.status === 'done')
    const hasError = failed || pages.items.some((p) => p.status === 'error')

    const total = cancelled && finalTotal != null ? finalTotal : pages.total
    const settledLabel = `${pages.label}${total > 0 ? t('aiPagesSuffix', { n: total }) : ''}`
    steps.push({
      key: 'pages',
      label:
        failed && doneSummary
          ? doneSummary
          : allDone || cancelled
            ? settledLabel
            : pages.summary || pages.label,
      stepStatus: allDone ? (hasError ? 'error' : 'done') : cancelled ? 'stopped' : 'running',
    })
  }

  const hasStepError = steps.some((s) => s.stepStatus === 'error')
  let head: DeckProgressView['head']
  if (failed) {
    head = { text: t('aiProgressFailed'), tone: 'error' }
  } else if (doneOutcome === 'cancelled' && doneSummary) {
    head = { text: doneSummary, tone: 'done' }
  } else if (isDone && finalTotal != null) {
    head = { text: t('aiProgressDone', { n: finalTotal }), tone: 'done' }
  } else if (hasStepError) {
    head = { text: t('aiProgressFailed'), tone: 'error' }
  } else {
    head = { text: t('aiProgressTitle'), tone: 'running' }
  }

  const pageChips = buildPageChips(progress)
  const doneCount = steps.filter((s) => s.stepStatus === 'done').length
  const completionRatio = steps.length > 0 ? doneCount / steps.length : undefined

  return {
    head,
    steps,
    ...(progress.outline ? { outline: progress.outline } : {}),
    ...(progress.styleDirections ? { styleDirections: progress.styleDirections } : {}),
    ...(pageChips ? { pageChips } : {}),
    ...(progress.subagents ? { subagents: progress.subagents } : {}),
    ...(completionRatio !== undefined ? { completionRatio } : {}),
  }
}

type ToolPresentation = {
  labelKey: StringKey
  pendingPage?: boolean
}

export const TOOL_PRESENTATION: Readonly<Record<string, ToolPresentation>> = {
  slides_apply_txn: { labelKey: 'appStreamEdit', pendingPage: true },
  ppt_apply_ops: { labelKey: 'appStreamEdit', pendingPage: true },
  ppt_patch_scene: { labelKey: 'appStreamEdit', pendingPage: true },
  ppt_stage_scene_page: { labelKey: 'appStreamCompile', pendingPage: true },
  ppt_assemble_scene_pages: { labelKey: 'appStreamCompile', pendingPage: true },
  ppt_compile_scene: { labelKey: 'appStreamCompile', pendingPage: true },
  draft_put_json: { labelKey: 'appStreamContent', pendingPage: true },
  ppt_plan_design: { labelKey: 'appStreamDesign' },
  ppt_propose_plan: { labelKey: 'appStreamOutline' },
  ppt_register_plan: { labelKey: 'appStreamOutline' },
  ppt_prepare_native_sample: { labelKey: 'appStreamSample' },
  ppt_review_native_sample: { labelKey: 'appStreamSampleReview' },
  ppt_measure_layout: { labelKey: 'appStreamMeasure' },
  ppt_render: { labelKey: 'appStreamRender' },
  ppt_show_image_preview: { labelKey: 'appStreamImagePreview' },
  ppt_review_image_preview: { labelKey: 'appStreamImageReview' },
  image_generate: { labelKey: 'appStreamImage' },
  image2ppt: { labelKey: 'appStreamConvert' },
  image2ppt_control: { labelKey: 'appStreamConvert' },
  image2ppt_stage_page_proposal: { labelKey: 'appStreamConvert' },
  ppt_publish_draft: { labelKey: 'appStreamPublish' },
  ppt_finalize: { labelKey: 'appStreamFinalize' },
}

export function normalizeToolName(raw: string | undefined): string {
  const lower = (raw ?? '').toLowerCase()
  const idx = lower.lastIndexOf(':')
  return idx >= 0 ? lower.slice(idx + 1) : lower
}

export function activeSlidesStream(streams: readonly AgentToolArgumentProjection[]) {
  for (let i = streams.length - 1; i >= 0; i -= 1) {
    const candidate = streams[i]!
    if (candidate.status !== 'streaming') continue
    if (Object.hasOwn(TOOL_PRESENTATION, normalizeToolName(candidate.toolName))) {
      return candidate
    }
  }
  return undefined
}

// Tool arguments describe current activity, not workflow stages or completion.
export function mergeStreamsIntoProgressSnapshot(
  prev: DeckProgressSnapshot | null,
  streams: readonly AgentToolArgumentProjection[],
): DeckProgressSnapshot | null {
  const active = activeSlidesStream(streams)
  if (!active) {
    if (!prev?.streamLabelKey) return prev
    const { streamLabelKey: _label, ...snapshot } = prev
    return Object.keys(snapshot).length ? snapshot : null
  }
  const streamLabelKey = TOOL_PRESENTATION[normalizeToolName(active.toolName)]!.labelKey
  return prev?.streamLabelKey === streamLabelKey ? prev : { ...prev, streamLabelKey }
}
