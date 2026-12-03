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

export const ROUTE_A_STAGES = [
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

export const ROUTE_B_STAGES = [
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
  const canonicalKeys =
    route === 'image-guided'
      ? ROUTE_B_STAGES
      : route === 'native'
        ? ROUTE_A_STAGES
        : stages.map((s) => s.key)

  const byKey = new Map(stages.map((s) => [s.key, s]))
  const orderedKeys: string[] = [...canonicalKeys]
  for (const s of stages) {
    if (!orderedKeys.includes(s.key)) orderedKeys.push(s.key)
  }

  const steps: DeckProgressStepView[] = orderedKeys.map((key) => {
    const raw = byKey.get(key)
    const label = getStageDisplayLabel(key, t, raw?.label)
    if (!raw) {
      return { key, label, stepStatus: 'pending' }
    }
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
      label:
        stepStatus === 'done'
          ? label
          : summaryText || label,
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
  const completionRatio = steps.length > 0 ? doneCount / steps.length : 0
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
    completionRatio,
  }
}

export function deriveDeckProgressView(progress: DeckProgressSnapshot, t: TFunc): DeckProgressView {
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
