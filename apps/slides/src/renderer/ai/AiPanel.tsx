import {
  AiModelPicker,
  type AiModelPickerBridge,
  AiV3RuntimePanel,
  type AiScopeQuoteData,
  type UseAgentRuntimeOptions,
} from '@neuprose/ui'
import React, { useCallback } from 'react'
import type { RenderSlide } from '@neuprose/pptx-render'
import type { AiSettings, AttachmentMeta } from '../../shared/ipc'
import { type DeckProgressEvent } from './slides-skill'
import type { DeckProgressSnapshot } from './deck-progress-view'
import { type EditQueueItem } from './edit-queue'
import { useI18n } from '../i18n/locale'
import { DeckProgressCard } from './DeckProgressCard'
import { publishSlidesStreams } from './SlidesStreamOverlay'

interface AiPanelProps {
  scopeQuote?:
    | {
        label: string
        focusToken: string
        excerpt?: string | undefined
        preview?: React.ReactNode
        selectionKey?: string | undefined
        onDismiss?: (() => void) | undefined
      }
    | undefined
  slides: RenderSlide[]
  current: number
  selectedIds: string[]

  deckEmpty?: boolean

  images: Map<string, HTMLImageElement>
  applySlide: (slideIndex: number, updated: RenderSlide) => void
  applyDeck: (slides: RenderSlide[], goTo?: number) => void
  fitWidthPx: number
  settings: AiSettings

  preset?: {
    text: string
    nonce: number
    autoRun?: boolean
    displayText?: string
    attachments?: AttachmentMeta[]
    slideShot?: boolean
    scope?: AiScopeQuoteData
  } | null

  open?: boolean

  hideRail?: boolean

  onExpand?: () => void
  onCollapse?: () => void

  onUndo?: () => void

  onPathChange?: (path: string) => void

  onBeforeRun?: () => Promise<void> | void

  onDeckProgress?: (event: DeckProgressEvent | null) => void

  deckProgressSnapshot?: DeckProgressSnapshot | null

  onJumpToSlide?: (slideIndex: number) => void

  currentFilePath?: string | null

  editQueue?: EditQueueItem[]
  onQueueEditInstruction?: (key: string, instruction: string) => void
  onQueueRemove?: (key: string) => void
  onQueueClear?: () => void

  onQueueFocus?: (key: string) => void

  onQueueConsume?: (keys: string[]) => void
}

const MODEL_BRIDGE: AiModelPickerBridge = {
  getSettings: () => window.slidesApi.getAiSettings(),
  setSettings: (settings) => window.slidesApi.setAiSettings(settings),
  onSettingsChanged: (handler) => window.slidesApi.onAiSettingsChanged(handler),
  openModelSettings: () => window.slidesApi.openAiModelSettings().catch(() => {}),
}

export function AiPanel(props: AiPanelProps): React.JSX.Element {
  const { lang, t } = useI18n()

  const handleStreams = useCallback<NonNullable<UseAgentRuntimeOptions['onToolArgumentStreams']>>(
    (streams, runtimeSnapshot) => {
      const root = runtimeSnapshot?.tasks.find(
        (task) =>
          !task.parentTaskId && ['queued', 'running', 'waiting', 'fencing'].includes(task.status),
      )
      const conversationId = runtimeSnapshot?.selectedConversationId
      if (!root || !runtimeSnapshot || !conversationId) {
        publishSlidesStreams([])
        return
      }

      const taskIds = new Set([root.taskId])
      let changed = true
      while (changed) {
        changed = false
        for (const task of runtimeSnapshot.tasks) {
          if (task.parentTaskId && taskIds.has(task.parentTaskId) && !taskIds.has(task.taskId)) {
            taskIds.add(task.taskId)
            changed = true
          }
        }
      }
      const runIds = new Set(
        runtimeSnapshot.tasks.filter((task) => taskIds.has(task.taskId)).map((task) => task.runId),
      )
      publishSlidesStreams(streams.filter((stream) => runIds.has(stream.runId)))
    },
    [],
  )

  const topBanner = props.deckProgressSnapshot ? (
    <DeckProgressCard
      snapshot={props.deckProgressSnapshot}
      currentSlideIndex={props.current}
      onJumpToSlide={props.onJumpToSlide}
      t={t}
    />
  ) : undefined

  return (
    <div className="slides-ai-panel-shell">
      <AiV3RuntimePanel
        {...props}
        topBanner={topBanner}
        presetPrompt={props.preset?.text}
        presetKey={props.preset?.nonce}
        autoRun={props.preset?.autoRun ?? false}
        onToolArgumentStreams={handleStreams}
        onOpenModelSettings={MODEL_BRIDGE.openModelSettings}
        renderModelPicker={() => <AiModelPicker bridge={MODEL_BRIDGE} lang={lang} />}
        beforeRun={props.onBeforeRun}
        onUndo={props.onUndo}
      />
    </div>
  )
}
