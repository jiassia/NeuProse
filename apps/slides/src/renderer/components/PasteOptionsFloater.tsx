import React, { useEffect, useRef, useState } from 'react'
import { V2Icon } from '@neuprose/ui'
import { useEscOverlay } from '../esc-overlay'
import type { PasteSlideMode } from '../../shared/ipc'
import { ContextMenu, type CtxItem } from './ContextMenu'
import { IconPaste } from './icons'
import { t } from '../i18n/locale'

interface Props {
  mode: PasteSlideMode
  onSelect: (mode: PasteSlideMode) => void
  onDismiss: () => void
}

export function PasteOptionsFloater({ mode, onSelect, onDismiss }: Props) {
  useEscOverlay(true)
  const btnRef = useRef<HTMLButtonElement>(null)
  const [menuPos, setMenuPos] = useState<{ x: number; y: number } | null>(null)

  useEffect(() => {
    if (menuPos) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onDismiss()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [menuPos, onDismiss])

  const items: CtxItem[] = [
    {
      label: t('appPasteOptSource'),
      checked: mode === 'source',
      onClick: () => onSelect('source'),
    },
    {
      label: t('appPasteOptTheme'),
      checked: mode === 'theme',
      onClick: () => onSelect('theme'),
    },
    {
      label: t('appCtxPasteSlideAsPicture'),
      checked: mode === 'picture',
      onClick: () => onSelect('picture'),
    },
  ]

  return (
    <>
      <button
        ref={btnRef}
        className="paste-floater-btn"
        data-tip={t('appPasteOptions')}
        aria-label={t('appPasteOptions')}

        draggable={false}
        onMouseDown={(e) => e.stopPropagation()}
        onClick={(e) => {
          e.stopPropagation()
          const r = btnRef.current?.getBoundingClientRect()
          if (r) setMenuPos({ x: r.left, y: r.bottom + 4 })
        }}
        onContextMenu={(e) => {
          e.preventDefault()
          e.stopPropagation()
        }}
      >
        <IconPaste size={14} />
        <span className="paste-floater-caret" aria-hidden="true">
          <V2Icon name="chevron-down" size={10} />
        </span>
      </button>
      {menuPos && (
        <ContextMenu x={menuPos.x} y={menuPos.y} items={items} onClose={() => setMenuPos(null)} />
      )}
    </>
  )
}
