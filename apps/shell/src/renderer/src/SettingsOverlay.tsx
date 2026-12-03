import { useEffect, useState } from 'react'
import { AiV3ExtensionsManager } from '@neuprose/ui'
import type { SettingsSection } from '../../shared/home-api'
import { SettingsModal } from './SettingsModal'

export function SettingsOverlay() {
  const [target, setTarget] = useState<{ section: SettingsSection } | null>(null)
  useEffect(() => window.aiOffice.onOpenSettings(setTarget), [])
  if (!target) return null
  if (target.section === 'extensions') {
    return <AiV3ExtensionsManager onClose={window.aiOffice.closeSettingsOverlay} />
  }
  return (
    <SettingsModal
      target={{ section: target.section }}
      onClose={window.aiOffice.closeSettingsOverlay}
    />
  )
}
