import React, { useState } from 'react'
import { PanelLeftOpen, PanelRightOpen } from 'lucide-react'
import type { Lang } from '@neuprose/i18n'
import { AI_PANEL_SIDE_LABELS } from './strings-ai-panel-side'
import type { AiPanelPrefs, AiPanelSide } from './ai-panel-prefs'
import { applyAiPanelPrefs, useAiPanelPrefs } from './ai-panel-prefs-store'

export function AiPanelSideButton({
  lang,
  onMove,
}: {
  lang: Lang
  onMove: (side: AiPanelSide) => Promise<AiPanelPrefs>
}) {
  const { side } = useAiPanelPrefs()
  const [pending, setPending] = useState(false)
  const destination = side === 'left' ? 'right' : 'left'
  const Icon = destination === 'left' ? PanelLeftOpen : PanelRightOpen
  const label = AI_PANEL_SIDE_LABELS[lang][destination]
  const move = async () => {
    setPending(true)
    try {
      applyAiPanelPrefs(await onMove(destination))
    } catch (error) {
      console.error('[ai-panel] Failed to save panel position:', error)
    } finally {
      setPending(false)
    }
  }
  return (
    <button
      type="button"
      className="ai-header-btn ai-panel-side-button"
      data-tip={label}
      aria-label={label}
      disabled={pending}
      onClick={() => void move()}
    >
      <Icon size={16} strokeWidth={1.75} aria-hidden="true" />
    </button>
  )
}
