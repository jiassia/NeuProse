import { AiModelPicker, type AiModelPickerBridge } from '@neuprose/ui'

import type { ReactElement, ReactNode } from 'react'
import { useEffect } from 'react'
import { publishPdfStreams } from './PdfStreamOverlay'

import { AiV3RuntimePanel } from '@neuprose/ui'

import { useI18n } from '../i18n/locale'

import { createFileNav } from '@neuprose/ui'

import { PDF_NAV_SCHEME, parsePdfNavHref } from './pdf-nav'

import type { PdfAppDeps } from './tools'
import type { AgentSelectionQuote } from '@neuprose/agent-runtime/ui-contracts'

const MODEL_BRIDGE: AiModelPickerBridge = {
  getSettings: () => window.pdfApi.getAiSettings(),
  setSettings: (settings) => window.pdfApi.setAiSettings(settings),
  onSettingsChanged: (handler) => window.pdfApi.onAiSettingsChanged(handler),
  openModelSettings: () => window.pdfApi.openAiModelSettings().catch(() => {}),
}

export function AiPanel(props: {
  open?: boolean
  hideRail?: boolean
  api: PdfAppDeps
  filePath?: string
  onCollapse: () => void
  onRunDone?: () => void
  onActiveRunChange?: (active: boolean) => void
  onClearSelection?: () => void
  selectionQuote?: AgentSelectionQuote & { selectionKey?: string; focusToken: string; preview?: ReactNode }
}): ReactElement {
  const { lang } = useI18n()
  useEffect(() => () => publishPdfStreams([]), [])
  return (
    <AiV3RuntimePanel
      {...props}
      onToolArgumentStreams={publishPdfStreams}
      scopeQuote={
        props.selectionQuote
          ? { ...props.selectionQuote, onDismiss: props.onClearSelection }
          : undefined
      }
      onOpenModelSettings={MODEL_BRIDGE.openModelSettings}
      renderModelPicker={() => <AiModelPicker bridge={MODEL_BRIDGE} lang={lang} />}
      navs={[
        {
          scheme: PDF_NAV_SCHEME,
          onNavigate: (href: string) => {
            const page = parsePdfNavHref(href)
            if (page !== null) props.api.gotoPage(page)
          },
        },
        createFileNav((path) => {
          void window.pdfApi.openSourcePath(path)
        }),
      ]}
    />
  )
}
