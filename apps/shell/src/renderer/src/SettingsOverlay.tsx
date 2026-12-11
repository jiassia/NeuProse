import { useCallback, useEffect, useRef, useState } from 'react'
import { AiV3ExtensionsManager, ModalDialog } from '@neuprose/ui'
import type { SettingsSection } from '../../shared/home-api'
import type { SettingsModal as SettingsModalComponent, SettingsTarget } from './SettingsModal'
import { useI18n } from './locale'

export function SettingsOverlay() {
  const { lang, t } = useI18n()
  const [target, setTarget] = useState<{ section: SettingsSection } | null>(null)
  const latestTargetRef = useRef<{ section: SettingsSection } | null>(null)
  const [SettingsModal, setSettingsModal] = useState<typeof SettingsModalComponent>()
  useEffect(
    () =>
      window.aiOffice.onOpenSettings((next) => {
        // 在 IPC 入口同步记录最新目标引用，防止 React 提交前旧关闭回调误关新视图
        latestTargetRef.current = next
        setTarget(next)
      }),
    [],
  )
  const isTargetCurrent = useCallback(
    (candidate: SettingsTarget | null | undefined) =>
      candidate != null && latestTargetRef.current === candidate,
    [],
  )

  // 扩展浮层可能被宿主重定向至普通设置，但首次打开扩展时无需下载或执行普通设置面板
  const needsSettings = target !== null && target.section !== 'extensions'
  useEffect(() => {
    if (!needsSettings || SettingsModal) return
    let active = true
    void import('./SettingsModal').then(
      ({ SettingsModal: loaded }) => {
        if (active) setSettingsModal(() => loaded)
      },
      () => {
        if (active) window.aiOffice.closeSettingsOverlay()
      },
    )
    return () => {
      active = false
    }
  }, [needsSettings, SettingsModal])

  if (!target) return null
  if (SettingsModal) {
    return (
      <SettingsModal
        target={target}
        isTargetCurrent={isTargetCurrent}
        onClose={window.aiOffice.closeSettingsOverlay}
      />
    )
  }
  if (target.section === 'extensions') {
    return <AiV3ExtensionsManager lang={lang} onClose={window.aiOffice.closeSettingsOverlay} />
  }
  return (
    <ModalDialog
      title={t('settings')}
      onClose={window.aiOffice.closeSettingsOverlay}
      showCloseButton
      closeLabel={t('setCloseSettings')}
      backdropClassName="ai-v3-extensions-backdrop"
    />
  )
}
