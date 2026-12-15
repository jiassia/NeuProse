import { useMemo } from 'react'

import {
  AiV3RuntimePanel,
  AiModelPicker,
  type AiModelPickerBridge,
  createFileNav,
} from '@neuprose/ui'

import { useI18n } from './locale'
import { folderDraftTarget } from './home-agent-scope'

/**
 * The Home window's Agent panel. It follows whatever the runtime has bound for this window: a folder
 * workspace, or the read-only starred-files scope when no folder is open.
 */
export function KbAskPanel({
  onOpenPath,
  onCollapse,
  onOpenModelSettings,
  handoff,
  onDraftTarget,
}: {
  onOpenPath: (path: string) => void
  onCollapse: () => void
  onOpenModelSettings: () => void
  handoff?: { text: string; nonce: number; autoRun: boolean } | null
  onDraftTarget: (target: string | undefined) => void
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
        onCollapse={onCollapse}
        navs={navs}
        onToolArgumentStreams={(_, snapshot) => onDraftTarget(folderDraftTarget(snapshot))}
        {...(handoff ? { presetPrompt: handoff.text, presetKey: handoff.nonce, autoRun: handoff.autoRun } : {})}
        onOpenModelSettings={modelBridge.openModelSettings}
        renderModelPicker={() => <AiModelPicker bridge={modelBridge} lang={lang} />}
      />
    </div>
  )
}
