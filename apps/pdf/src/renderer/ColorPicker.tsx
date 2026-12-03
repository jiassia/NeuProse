import { useLayoutEffect, useRef } from 'react'
import type { ReactElement } from 'react'
import { ColorPicker, VIEWPORT_SAFE_MARGIN } from '@neuprose/ui'
import { useI18n } from './i18n/locale'
import { isHexColor } from './color-presets'

interface ColorPickerPopoverProps {

  value?: string

  className?: string
  onPick: (hex: string) => void
  onClose: () => void
}

export function ColorPickerPopover({
  value,
  className,
  onPick,
  onClose,
}: ColorPickerPopoverProps): ReactElement {
  const { t } = useI18n()
  const rootRef = useRef<HTMLDivElement>(null)

  useLayoutEffect(() => {
    const el = rootRef.current
    if (!el) return
    el.style.transform = ''
    const dpr = window.devicePixelRatio || 1
    const vw = window.innerWidth || 1024
    const vh = window.innerHeight || 768
    const r = el.getBoundingClientRect()
    let shiftX = 0
    let shiftY = 0
    if (r.right > vw - VIEWPORT_SAFE_MARGIN) {
      shiftX = vw - VIEWPORT_SAFE_MARGIN - r.right
    }
    if (r.left + shiftX < VIEWPORT_SAFE_MARGIN) {
      shiftX = VIEWPORT_SAFE_MARGIN - r.left
    }
    if (r.bottom > vh - VIEWPORT_SAFE_MARGIN) {
      shiftY = vh - VIEWPORT_SAFE_MARGIN - r.bottom
    }
    if (r.top + shiftY < VIEWPORT_SAFE_MARGIN) {
      shiftY = VIEWPORT_SAFE_MARGIN - r.top
    }
    const targetLeft = r.left + shiftX
    const targetTop = r.top + shiftY
    const dx = Math.round(targetLeft * dpr) / dpr - r.left
    const dy = Math.round(targetTop * dpr) / dpr - r.top
    if (dx || dy) el.style.transform = `translate(${dx}px, ${dy}px)`
  }, [])

  return (
    <div ref={rootRef} className={`pdf-color-popover${className ? ` ${className}` : ''}`}>
      <ColorPicker
        value={value && isHexColor(value) ? value : null}
        strings={{
          themeColors: t('themeColors'),
          standardColors: t('standardColors'),
          moreColors: t('moreColors'),
        }}
        onPick={(hex) => {
          if (!hex) return
          onPick(hex.toLowerCase())
          onClose()
        }}
        moreInputProps={{

          onChange: (e) => onPick(e.currentTarget.value.toLowerCase()),
        }}
      />
    </div>
  )
}
