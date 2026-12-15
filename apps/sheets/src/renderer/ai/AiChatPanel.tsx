import React from 'react'
import { publishSheetsStreams } from './SheetsStreamOverlay'
import {
  AiV3RuntimePanel,
  AiModelPicker,
  createFileNav,
  type AiV3RuntimePanelProps,
  type AiModelPickerBridge,
} from '@neuprose/ui'
import { useI18n } from '../i18n/locale'
import { SHEET_NAV_SCHEME } from './sheet-nav'
import { type AiScopeQuoteData, type AiTokenUsageView } from '@neuprose/ui'

import { type AttachmentMeta } from '../../shared/desktop-api'

import { type TFunc } from '../i18n/locale'

export function scopeLabel(range: string, columns: readonly string[] | null, t: TFunc): string {
  if (columns?.length === 1) return t('aiScopeColumn', { name: columns[0] ?? '' })
  if (columns && columns.length > 1) {
    return t('aiScopeColumns', { names: columns.join(', '), count: columns.length })
  }
  return t('aiScopeRange', { range })
}

export interface AiToolChip {
  readonly summary: string
  readonly isError: boolean

  readonly running?: boolean

  readonly name?: string

  readonly output?: string
}

export interface AiChatMessage {
  readonly role: 'user' | 'assistant'
  readonly text: string
  readonly tools: readonly AiToolChip[]
  readonly streaming?: boolean | undefined
  readonly isError?: boolean | undefined

  readonly undelivered?: boolean | undefined

  readonly persisted?: boolean | undefined

  readonly autoApplied?:
    | {
        readonly opCount: number
        readonly undoSteps: number
      }
    | undefined

  readonly attachments?: readonly AttachmentMeta[] | undefined

  readonly skills?: readonly string[] | undefined

  readonly scope?: AiScopeQuoteData | undefined

  readonly usage?: AiTokenUsageView | undefined
}

const MODEL_BRIDGE: AiModelPickerBridge = {
  getSettings: () => window.desktopApi.getAiSettings(),
  setSettings: (settings) => window.desktopApi.setAiSettings(settings),
  onSettingsChanged: (handler) => window.desktopApi.onAiSettingsChanged(handler),
  openModelSettings: () => window.desktopApi.openAiModelSettings(),
}
export function AiChatPanel(
  props: AiV3RuntimePanelProps & { isOpen: boolean; onCitation?: (href: string) => void },
) {
  const { lang } = useI18n()
  React.useEffect(() => () => publishSheetsStreams([]), [])
  return (
    <AiV3RuntimePanel
      {...props}
      open={props.isOpen}
      onToolArgumentStreams={publishSheetsStreams}
      onOpenModelSettings={MODEL_BRIDGE.openModelSettings}
      renderModelPicker={() => <AiModelPicker bridge={MODEL_BRIDGE} lang={lang} />}
      navs={[
        { scheme: SHEET_NAV_SCHEME, onNavigate: (href) => props.onCitation?.(href) },
        createFileNav((path) => {
          void window.desktopApi.openSourcePath(path)
        }),
      ]}
    />
  )
}
