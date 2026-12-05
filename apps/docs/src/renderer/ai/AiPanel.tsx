import { AiModelPicker, type AiModelPickerBridge, AiV3RuntimePanel, type AiV3RuntimePanelProps, type AgentToolArgumentProjection } from '@neuprose/ui'
import { useMemo, useState } from 'react'
import { useDocsStreamPreview } from './stream-preview'
import type { BackgroundWorkflowControls } from '@neuprose/ui'
import { setAiReviewRunActive } from '@neuprose/ui/ai-review'

import { aiRevisionAuthor } from './revision-author'

import type { Editor } from '@tiptap/core'

import type { Block } from '@neuprose/docx-engine'

import type { AiSettings } from '../../shared/ipc'

import { type NumIds } from './protocol'

import { DOC_NAV_SCHEME, navigateToBlock, parseDocNavHref } from './doc-nav'

import { type AiCommentsAccess, type AiDocExtras, type AiHeaderFooterAccess } from './tools'

import type { AiPageSetupAccess } from './page-setup'

import type { AiNotesAccess } from './note-ops'


import type { RevisionRange } from '../editor/revisions'

import type { ReviewEntry } from '../editor/revision-filters'

import { useI18n } from '../i18n/locale'

import { createFileNav } from '@neuprose/ui'

export { aiRevisionAuthor }

interface AiPanelProps {
  onBackgroundWorkflow?: (controls: BackgroundWorkflowControls) => void
  backgroundWorkflowActive?: boolean
  renderDocumentWorkflow?: () => React.ReactNode
  prepareChatPrompt?: AiV3RuntimePanelProps['prepareChatPrompt']
  undoDocumentRun?: AiV3RuntimePanelProps['undoDocumentRun']
  renderWordTemplateResult?: AiV3RuntimePanelProps['renderWordTemplateResult']
  selection: { text: string; focusToken: string; preview: React.ReactNode } | null
  onDismissSelection: () => void
  editor: Editor
  blocks: Block[]
  settings: AiSettings

  docEmpty?: boolean

  numIdFallback?: NumIds | null

  preset?: {
    text: string
    nonce: number
    autoRun?: boolean
  } | null

  open?: boolean

  hideRail?: boolean

  onExpand?: () => void

  onCollapse?: () => void

  filePath?: string | null

  commentsAccess?: AiCommentsAccess

  hfAccess?: AiHeaderFooterAccess

  pageSetupAccess?: AiPageSetupAccess

  docExtras?: AiDocExtras

  notesAccess?: AiNotesAccess

  trackChanges?: boolean

  trackChangesLocked?: boolean
  onTrackChangesToggle?: () => void

  revisionCount?: number
  onRevisions?: (action: 'accept' | 'reject') => void

  reviewEntries?: ReviewEntry[]
  activeReviewIndex?: number
  onRevisionSelect?: (rev: RevisionRange) => void
  onRevisionRange?: (action: 'accept' | 'reject', rev: RevisionRange) => void
}

const MODEL_BRIDGE: AiModelPickerBridge = {
  getSettings: () => window.desktop.getAiSettings(),
  setSettings: (settings) => window.desktop.setAiSettings(settings),
  onSettingsChanged: (handler) => window.desktop.onAiSettingsChanged(handler),
  openModelSettings: () => window.desktop.openAiModelSettings().catch(() => {}),
}

export function AiPanel(props: AiPanelProps): React.JSX.Element {
  const { lang } = useI18n()
  const { selection } = props
  const [argumentStreams, setArgumentStreams] = useState<readonly AgentToolArgumentProjection[]>([])
  const streamNumIds = useMemo(
    () => ({
      bullet: props.numIdFallback?.bullet ?? null,
      ordered: props.numIdFallback?.ordered ?? null,
    }),
    [props.numIdFallback?.bullet, props.numIdFallback?.ordered],
  )
  useDocsStreamPreview(props.editor, argumentStreams, streamNumIds)

  return (
    <AiV3RuntimePanel
      {...props}
      {...(selection !== null
        ? { scopeQuote: { label: '已选文本', excerpt: selection.text, selectionKey: selection.focusToken, focusToken: selection.focusToken, preview: selection.preview, onDismiss: props.onDismissSelection } }
        : {})}
      presetPrompt={props.preset?.text}
      presetKey={props.preset?.nonce}
      autoRun={props.preset?.autoRun ?? false}
      onToolArgumentStreams={setArgumentStreams}
      onActiveRunChange={(active) => {
        if (!props.editor.isDestroyed) setAiReviewRunActive(props.editor.view, active)
      }}
      onOpenModelSettings={MODEL_BRIDGE.openModelSettings}
      renderModelPicker={() => <AiModelPicker bridge={MODEL_BRIDGE} lang={lang} />}
      navs={[
        {
          scheme: DOC_NAV_SCHEME,
          onNavigate: (href: string) => {
            const index = parseDocNavHref(href)
            if (index !== null) navigateToBlock(props.editor, index)
          },
        },
        createFileNav((path) => {
          void window.desktop.openSourcePath(path)
        }),
      ]}
    />
  )
}
