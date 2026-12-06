import { useMemo } from 'react'

import {
  AiV3RuntimePanel,
  AiModelPicker,
  type AiModelPickerBridge,
  createFileNav,
} from '@neuprose/ui'

import { useI18n } from './locale'

/**
 * The Home window's Agent panel. It follows whatever the runtime has bound for this window: a folder
 * workspace, or the read-only starred-files scope when no folder is open.
 */
export function KbAskPanel({
  onOpenPath,
  onOpenModelSettings,
  handoff,
}: {
  onOpenPath: (path: string) => void
  onOpenModelSettings: () => void
  /** A prompt written in the Home composer; each new nonce is sent once through the runtime. */
  handoff?: { text: string; nonce: number } | null
}): React.JSX.Element {
  const { lang } = useI18n()
  const modelBridge = useMemo<AiModelPickerBridge>(
    () => ({
      getSettings: () => window.aiOffice.aiGetSettings(),
      setSettings: (settings) => window.aiOffice.setAiSettings(settings),
      onSettingsChanged: (handler) => window.aiOffice.onAiSettingsChanged?.(handler) ?? (() => {}),
      openModelSettings: onOpenModelSettings,
    }),
    [onOpenModelSettings],
  )
  const navs = useMemo(() => [createFileNav(onOpenPath)], [onOpenPath])

  return (
    <div className="kb-ask-companion">
      <AiV3RuntimePanel
        lang={lang}
        navs={navs}
        {...(handoff ? { presetPrompt: handoff.text, presetKey: handoff.nonce, autoRun: true } : {})}
        onOpenModelSettings={modelBridge.openModelSettings}
        renderModelPicker={() => <AiModelPicker bridge={modelBridge} lang={lang} />}
      />
    </div>
  )
}
