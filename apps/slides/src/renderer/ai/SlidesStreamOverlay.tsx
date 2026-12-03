import React, { useEffect, useState } from 'react'
import {
  V2Icon,
  extractAllStreamingJsonStrings,
  extractStreamingJsonInt,
  extractStreamingJsonString,
  useTokenPacemaker,
  type AgentToolArgumentProjection,
} from '@neuprose/ui'
import {
  ROUTE_A_STAGES,
  ROUTE_B_STAGES,
  reduceDeckProgressSnapshot,
  type DeckProgressSnapshot,
  type PipelineStageSnapshot,
  type PresentationRoute,
} from './deck-progress-view'

export interface SlidesStreamPreviewState {
  readonly callId: string
  readonly toolName: string
  readonly label: string
  readonly items: readonly string[]
  readonly closed: boolean

  readonly pendingPageDetail?: string | undefined
  readonly stageKey?: string | undefined
  readonly route?: PresentationRoute | undefined
  readonly isImageReveal?: boolean | undefined
}

const SLIDES_STREAM_TOOLS = new Set([
  'slides_apply_txn',
  'ppt_compile_scene',
  'ppt_patch_scene',
  'ppt_apply_ops',
  'image2ppt',
  'image2ppt_control',
  'image2ppt_stage_page_proposal',
  'draft_put_json',
  'ppt_plan_design',
  'ppt_propose_plan',
  'ppt_register_plan',
  'ppt_prepare_native_sample',
  'ppt_review_native_sample',
  'ppt_measure_layout',
  'ppt_render',
  'ppt_show_image_preview',
  'ppt_review_image_preview',
  'ppt_publish_draft',
  'ppt_finalize',
  'image_generate',
])

const TOOL_LABELS: Record<string, string> = {
  slides_apply_txn: '正在更新幻灯片元素',
  ppt_compile_scene: '正在编排并渲染幻灯片场景',
  ppt_patch_scene: '正在精准微调页面元素',
  ppt_apply_ops: '正在实时绘制与调整页面元素',
  image2ppt: '正在拆解并生成可编辑图形',
  image2ppt_control: '正在调度图片转可编辑 PPT',
  image2ppt_stage_page_proposal: '正在绘制页面可编辑图形',
  draft_put_json: '正在流式写入演示文稿结构',
  ppt_plan_design: '正在构思视觉版式与配色',
  ppt_propose_plan: '正在规划整套幻灯片大纲',
  ppt_register_plan: '正在登记大纲与引用账本',
  ppt_prepare_native_sample: '正在准备原生样张验证',
  ppt_review_native_sample: '正在等待原生样张确认',
  ppt_measure_layout: '正在测量页面版式与溢出',
  ppt_render: '正在渲染页面视觉校验图',
  ppt_show_image_preview: '正在投影整页视觉预览图',
  ppt_review_image_preview: '正在确认视觉预览效果',
  ppt_publish_draft: '正在发布演示文稿草稿',
  ppt_finalize: '正在完成演示文稿定稿',
  image_generate: '正在生成幻灯片配图',
}

function pendingNativePageStatus(toolName: string, raw: string): { label: string; detail: string } | undefined {
  switch (toolName) {
    case 'draft_put_json': {
      const kind = extractStreamingJsonString(raw, ['kind'])?.value
      return kind === 'scene'
        ? { label: '正在整理页面内容', detail: '内容校验并编译后，将逐页显示。' }
        : kind === 'scene-patch'
          ? { label: '正在整理页面调整', detail: '调整通过校验并编译后，将更新页面预览。' }
          : { label: '正在整理演示文稿内容', detail: '内容正在准备中。' }
    }
    case 'ppt_compile_scene':
      return { label: '正在编译页面', detail: '页面通过校验并编译后，将逐页显示。' }
    case 'ppt_patch_scene':
      return { label: '正在准备页面调整', detail: '调整通过校验并编译后，将更新页面预览。' }
    case 'slides_apply_txn':
    case 'ppt_apply_ops':
      return { label: '正在准备页面更改', detail: '操作完成后，页面将更新。' }
    default:
      return undefined
  }
}

const TOOL_STAGE_MAP: Record<string, { stageKey: string; route?: PresentationRoute; imageReveal?: boolean }> = {
  ppt_register_plan: { stageKey: 'outline' },
  ppt_propose_plan: { stageKey: 'outline' },
  ppt_plan_design: { stageKey: 'style-directions' },
  ppt_prepare_native_sample: { stageKey: 'native-specimen', route: 'native' },
  ppt_review_native_sample: { stageKey: 'native-specimen', route: 'native' },
  draft_put_json: { stageKey: 'compile', route: 'native' },
  ppt_compile_scene: { stageKey: 'compile', route: 'native' },
  ppt_measure_layout: { stageKey: 'qa-repair', route: 'native' },
  ppt_patch_scene: { stageKey: 'qa-repair', route: 'native' },
  ppt_render: { stageKey: 'qa-repair' },
  image_generate: { stageKey: 'full-deck-images', route: 'image-guided', imageReveal: true },
  ppt_show_image_preview: { stageKey: 'style-sample', route: 'image-guided', imageReveal: true },
  ppt_review_image_preview: { stageKey: 'confirm', route: 'image-guided' },
  image2ppt_control: { stageKey: 'convert', route: 'image-guided', imageReveal: true },
  image2ppt: { stageKey: 'convert', route: 'image-guided', imageReveal: true },
  image2ppt_stage_page_proposal: { stageKey: 'convert', route: 'image-guided', imageReveal: true },
  ppt_publish_draft: { stageKey: 'publish-save' },
  ppt_finalize: { stageKey: 'publish-save' },
}

function resolveToolStageKey(toolName: string, rawArgs: string | undefined): string | undefined {
  const meta = TOOL_STAGE_MAP[toolName]
  if (!meta) return undefined
  if (toolName === 'draft_put_json') {
    const kind = extractStreamingJsonString(rawArgs ?? '', ['kind'])?.value
    return kind === 'scene' ? 'compile' : 'outline'
  }
  return meta.stageKey
}
function normalizeToolName(raw: string | undefined): string {
  const lower = (raw ?? '').toLowerCase()
  const idx = lower.lastIndexOf(':')
  return idx >= 0 ? lower.slice(idx + 1) : lower
}

function samePreview(a: SlidesStreamPreviewState | null, b: SlidesStreamPreviewState | null): boolean {
  if (a === b) return true
  if (!a || !b) return false
  return (
    a.callId === b.callId &&
    a.toolName === b.toolName &&
    a.label === b.label &&
    a.closed === b.closed &&
    a.pendingPageDetail === b.pendingPageDetail &&
    a.stageKey === b.stageKey &&
    a.route === b.route &&
    a.isImageReveal === b.isImageReveal &&
    a.items.length === b.items.length &&
    a.items.every((item, idx) => item === b.items[idx])
  )
}

let currentSlidesPreview: SlidesStreamPreviewState | null = null
const slidesStreamListeners = new Set<(state: SlidesStreamPreviewState | null) => void>()

export function getSlidesStreamState(): SlidesStreamPreviewState | null {
  return currentSlidesPreview
}

export function subscribeSlidesStreamState(
  listener: (state: SlidesStreamPreviewState | null) => void,
): () => void {
  slidesStreamListeners.add(listener)
  listener(currentSlidesPreview)
  return () => {
    slidesStreamListeners.delete(listener)
  }
}

export function publishSlidesStreams(streams: readonly AgentToolArgumentProjection[]): void {
  let activeStream: AgentToolArgumentProjection | undefined
  for (let i = streams.length - 1; i >= 0; i -= 1) {
    const candidate = streams[i]!
    if (candidate.status !== 'streaming') continue
    if (SLIDES_STREAM_TOOLS.has(normalizeToolName(candidate.toolName))) {
      activeStream = candidate
      break
    }
  }

  let next: SlidesStreamPreviewState | null = null
  if (activeStream) {
    const toolName = normalizeToolName(activeStream.toolName)
    const raw = activeStream.argumentsText
    const pendingPage = pendingNativePageStatus(toolName, raw)
    const action = extractStreamingJsonString(raw, ['action', 'op'])?.value
    const slideIndexHint = extractStreamingJsonInt(raw, ['slide', 'slideIndex'])
    const partHint =
      extractStreamingJsonString(raw, ['partId', 'role', 'kind', 'layout', 'slide'])?.value ??
      (slideIndexHint !== undefined ? `第 ${slideIndexHint + 1} 页` : undefined)
    const stageArg = extractStreamingJsonString(raw, ['stage'])?.value
    const extracted = pendingPage ? [] : extractAllStreamingJsonStrings(raw, [
      'title',
      'subtitle',
      'text',
      'heading',
      'label',
      'caption',
      'shape_type',
      'latex',
      'replace',
    ])
    const items = extracted
      .map((e) => e.value.trim())
      .filter((v) => v.length > 0 && v.length < 180)
      .slice(-5)
    const closed = extracted.length > 0 ? extracted[extracted.length - 1]!.closed : false
    const labelBase = pendingPage?.label ?? TOOL_LABELS[toolName] ?? '正在实时生成演示文稿'
    const suffix = pendingPage ? '' : [action, partHint].filter(Boolean).join(' / ')
    const stageMeta = TOOL_STAGE_MAP[toolName]
    const resolvedStageKey =
      toolName === 'ppt_show_image_preview' && stageArg === 'full-deck'
        ? 'full-deck-images'
        : resolveToolStageKey(toolName, raw)

    next = {
      callId: activeStream.toolCallId,
      toolName,
      label: suffix ? `${labelBase} · ${suffix}` : labelBase,
      items,
      closed,
      ...(pendingPage ? { pendingPageDetail: pendingPage.detail } : {}),
      ...(resolvedStageKey ? { stageKey: resolvedStageKey } : {}),
      ...(stageMeta?.route ? { route: stageMeta.route } : {}),
      ...(stageMeta?.imageReveal ? { isImageReveal: true } : {}),
    }
  }

  if (samePreview(next, currentSlidesPreview)) {
    return
  }
  currentSlidesPreview = next
  for (const listener of slidesStreamListeners) listener(next)
}

let styleSampleReviewed = false

export function mergeStreamsIntoProgressSnapshot(
  prev: DeckProgressSnapshot | null,
  streams: readonly AgentToolArgumentProjection[],
): DeckProgressSnapshot | null {
  const preview = currentSlidesPreview
  if (!preview?.stageKey && streams.length === 0) return prev

  let activeToolName = preview?.toolName
  let activeStageKey = preview?.stageKey
  let route: PresentationRoute | undefined = preview?.route ?? prev?.route

  if (!activeStageKey) {
    for (let i = streams.length - 1; i >= 0; i -= 1) {
      const s = streams[i]!
      const name = normalizeToolName(s.toolName)
      const meta = TOOL_STAGE_MAP[name]
      const stageKey = resolveToolStageKey(name, s.argumentsText)
      if (meta && stageKey) {
        activeToolName = name
        activeStageKey = stageKey
        if (meta.route && !(name === 'draft_put_json' && stageKey !== 'compile')) route = meta.route
        break
      }
    }
  }

  if (!activeStageKey) return prev

  const prevStage = prev?.currentStage
  if (!prev) styleSampleReviewed = false
  const beforeStyleSample = !prevStage || ['intake', 'outline', 'style-directions'].includes(prevStage)
  if (activeToolName === 'ppt_review_image_preview' && prevStage === 'style-sample') {
    activeStageKey = 'style-sample'
    styleSampleReviewed = true
  }
  if (activeToolName === 'image_generate' || activeToolName === 'image_edit') {
    if (beforeStyleSample || (prevStage === 'style-sample' && !styleSampleReviewed))
      activeStageKey = 'style-sample'
    else if (prevStage === 'confirm' || prevStage === 'refine') activeStageKey = 'refine'
    else activeStageKey = 'full-deck-images'
  }
  if (activeToolName === 'ppt_show_image_preview' && prevStage === 'refine') activeStageKey = 'refine'

  const existingStages = new Map((prev?.stages ?? []).map((s) => [s.key, s]))

  const order: readonly string[] = route === 'image-guided' ? ROUTE_B_STAGES : ROUTE_A_STAGES
  const activeIndex = order.indexOf(activeStageKey)
  if (activeIndex >= 0) {
    order.forEach((key, index) => {
      if (index < activeIndex) {
        const before = existingStages.get(key)
        existingStages.set(key, { ...(before ?? { key }), key, status: 'done' })
      } else if (index > activeIndex) {
        existingStages.delete(key)
      }
    })
  }
  const activeStream = streams.find(
    (s) => s.status === 'streaming' && normalizeToolName(s.toolName) === activeToolName,
  )
  const isWaiting =
    activeToolName === 'ppt_review_native_sample' || activeToolName === 'ppt_review_image_preview'
  const stageStatus: PipelineStageSnapshot['status'] = activeStream
    ? isWaiting
      ? 'waiting-user'
      : 'running'
    : 'done'

  const summary = preview?.label ?? (activeToolName ? TOOL_LABELS[activeToolName] : undefined)
  existingStages.set(activeStageKey, {
    key: activeStageKey,
    status: stageStatus,
    ...(summary ? { summary } : {}),
  })

  return reduceDeckProgressSnapshot(prev, {
    stage: 'pipeline',
    route: route ?? 'native',
    currentStage: activeStageKey,
    stages: [...existingStages.values()],
  })
}

const STAGE_DISPLAY_LABELS: Record<string, string> = {
  intake: '需求理解',
  outline: '规划大纲',
  'slide-plan': '逐页编排',
  'style-directions': '视觉风格',
  'native-specimen': '原生样张',
  'style-sample': '风格样张',
  'full-deck-images': '整套配图',
  refine: '精细打磨',
  confirm: '确认方案',
  compile: '编译渲染',
  convert: '可编辑转换',
  'qa-repair': '版式巡检',
  qa: '质量巡检',
  notes: '演讲备注',
  'publish-save': '发布保存',
}

export function SlidesStreamOverlay(): React.JSX.Element | null {
  const [preview, setPreview] = useState<SlidesStreamPreviewState | null>(currentSlidesPreview)

  const [renderedPreview, setRenderedPreview] = useState<SlidesStreamPreviewState | null>(
    currentSlidesPreview,
  )
  const [exiting, setExiting] = useState(false)
  useEffect(() => subscribeSlidesStreamState(setPreview), [])

  useEffect(() => {
    if (preview) {
      setRenderedPreview(preview)
      setExiting(false)
      return undefined
    }
    if (!renderedPreview) return undefined
    setExiting(true)
    const timer = window.setTimeout(() => {
      setRenderedPreview(null)
      setExiting(false)
    }, 160)
    return () => window.clearTimeout(timer)
  }, [preview, renderedPreview !== null])

  const activePreview = preview ?? (exiting ? renderedPreview : null)
  const latestRaw = activePreview?.items.length
    ? activePreview.items[activePreview.items.length - 1]!
    : ''
  const pacedLatest = useTokenPacemaker(
    latestRaw,
    Boolean(preview && !preview.closed && latestRaw),
  )
  if (!activePreview) return null

  const stageLabel = activePreview.stageKey
    ? (STAGE_DISPLAY_LABELS[activePreview.stageKey] ?? activePreview.stageKey)
    : undefined
  const previousItems =
    activePreview.items.length > 1 ? activePreview.items.slice(0, -1).slice(-2) : []

  return (
    <aside
      className={`slides-stream-hud${exiting ? ' is-exiting' : ''}`}
      role="status"
      aria-live="polite"
    >
      <div className="slides-stream-hud-header">
        <span className="slides-stream-spinner" aria-hidden="true" />
        <span className="slides-stream-title">{activePreview.label}</span>
        {stageLabel && (
          <span className="slides-stream-stage-badge">
            <V2Icon name="sparkles" size={12} />
            <span>{stageLabel}</span>
          </span>
        )}
      </div>
      {activePreview.pendingPageDetail && (
        <div className="slides-stream-detail">{activePreview.pendingPageDetail}</div>
      )}
      {activePreview.items.length > 0 && (
        <ul className="slides-stream-list">
          {previousItems.map((item, idx) => (
            <li key={`${activePreview.callId}-prev-${idx}`}>
              <span>{item}</span>
            </li>
          ))}
          <li key={`${activePreview.callId}-latest`} className="is-latest">
            <span>{pacedLatest || latestRaw}</span>
            {!activePreview.closed && !exiting && (
              <span className="slides-stream-caret" aria-hidden="true" />
            )}
          </li>
        </ul>
      )}
      <div className="slides-stream-bar" aria-hidden="true">
        <span className="slides-stream-bar-glint" />
      </div>
    </aside>
  )
}
