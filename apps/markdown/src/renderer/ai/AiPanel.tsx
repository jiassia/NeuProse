import { AiModelPicker, type AiModelPickerBridge, AiV3RuntimePanel, createFileNav, type AgentToolArgumentProjection } from '@neuprose/ui'
import { useState } from 'react'
import { setAiReviewRunActive } from '@neuprose/ui/ai-review'
import { useMarkdownStreamPreview } from './stream-preview'

import type { Editor } from '@tiptap/core'

import { useI18n } from '../i18n/locale'

import { type EditQueueItem } from './edit-queue'

import { DOC_NAV_SCHEME, navigateToBlock, parseDocNavHref } from './doc-nav'

export interface DocSnapshot {

  body: string

  frontmatter: string
}

export interface AiPreset {
  text: string
  nonce: number
}

export interface MarkdownAiDeps {
  getEditor(): Editor | null

  getFrontmatter(): string

  setFrontmatter(inner: string): void

  getSnapshot(): DocSnapshot

  restoreSnapshot(snapshot: DocSnapshot): void

  onRunDone(mutated: boolean): void
}

const MODEL_BRIDGE: AiModelPickerBridge = {
  getSettings: () => window.markdownApi.getAiSettings(),
  setSettings: (settings) => window.markdownApi.setAiSettings(settings),
  onSettingsChanged: (handler) => window.markdownApi.onAiSettingsChanged(handler),
  openModelSettings: () => window.markdownApi.openAiModelSettings().catch(() => {}),
}

export function AiPanel(props: {
  open?: boolean
  hideRail?: boolean
  focusToken: string | undefined
  selectedText: string | null
  selectionPreview?: React.ReactNode
  onDismissSelection: () => void
  deps: MarkdownAiDeps
  filePath: string | null
  preset?: AiPreset | null
  onCollapse: () => void
  editQueue?: EditQueueItem[]
  onQueueEditInstruction?: (id: string, text: string) => void
  onQueueRemove?: (id: string) => void
  onQueueClear?: () => void
  onQueueFocus?: (id: string) => void
  onQueueConsume?: (ids: string[]) => void
}): React.JSX.Element {
  const { lang } = useI18n()
  const [argumentStreams, setArgumentStreams] = useState<readonly AgentToolArgumentProjection[]>([])
  useMarkdownStreamPreview(props.deps.getEditor(), argumentStreams)
  return (
    <AiV3RuntimePanel
      {...props}
      onToolArgumentStreams={setArgumentStreams}
      onActiveRunChange={(active) => {
        const editor = props.deps.getEditor()
        if (editor && !editor.isDestroyed) setAiReviewRunActive(editor.view, active)
      }}
      {...(props.selectedText !== null && props.focusToken
        ? { scopeQuote: { label: '已选文本', excerpt: props.selectedText, selectionKey: props.focusToken, focusToken: props.focusToken, preview: props.selectionPreview, onDismiss: props.onDismissSelection } }
        : {})}
      presetPrompt={props.preset?.text}
      presetKey={props.preset?.nonce}
      autoRun={true}
      onOpenModelSettings={MODEL_BRIDGE.openModelSettings}
      renderModelPicker={() => <AiModelPicker bridge={MODEL_BRIDGE} lang={lang} />}
      navs={[
        {
          scheme: DOC_NAV_SCHEME,
          onNavigate: (href: string) => {
            const index = parseDocNavHref(href)
            const editor = props.deps.getEditor()
            if (index !== null && editor) navigateToBlock(editor, index)
          },
        },
        createFileNav((path) => {
          void window.markdownApi.openSourcePath(path)
        }),
      ]}
      onRunDone={() => props.deps.onRunDone(true)}
    />
  )
}
