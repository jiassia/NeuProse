import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { ColorPicker } from '@neuprose/ui'

import { t } from './i18n/locale'

function PortalPop({
  anchor,
  popRef,
  children,
}: {
  readonly anchor: HTMLElement
  readonly popRef: React.RefObject<HTMLDivElement | null>
  readonly children: React.ReactNode
}): React.JSX.Element {
  useLayoutEffect(() => {
    const el = popRef.current
    if (!el) return
    const r = anchor.getBoundingClientRect()
    const left = Math.min(Math.max(8, r.left), window.innerWidth - el.offsetWidth - 8)
    let top = r.bottom + 4
    if (top + el.offsetHeight > window.innerHeight - 8)
      top = Math.max(8, r.top - el.offsetHeight - 4)
    el.style.left = `${left}px`
    el.style.top = `${top}px`
  }, [anchor, popRef])
  return createPortal(
    <div ref={popRef} className="sheets-color-pop-portal">
      {children}
    </div>,
    document.body,
  )
}

export function ColorDropdown({
  label,
  'data-tip': tip,
  display,
  value,
  auto,
  disabled,
  portal,
  split,
  onPick,
}: {
  readonly label: string
  readonly 'data-tip'?: string

  readonly display?: React.ReactNode

  readonly value: string

  readonly auto?: string
  readonly disabled?: boolean

  readonly portal?: boolean

  readonly split?: boolean
  readonly onPick: (hex: string | null) => void
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const wrapRef = useRef<HTMLDivElement>(null)
  const popRef = useRef<HTMLDivElement>(null)
  useLayoutEffect(() => {
    if (!open || portal) return
    const anchor = wrapRef.current
    const picker = anchor?.querySelector<HTMLElement>('.sheets-color-pop')
    if (!anchor || !picker) return

    const position = (): void => {
      const bounds = anchor.getBoundingClientRect()
      picker.style.setProperty('position-try-fallbacks', 'none')
      picker.style.bottom = 'auto'
      picker.style.left = '0px'
      picker.style.top = '0px'
      const transform = picker.style.getPropertyValue('transform')
      const transformPriority = picker.style.getPropertyPriority('transform')
      picker.style.setProperty('transform', 'none', 'important')
      const rect = picker.getBoundingClientRect()
      const scaleX = rect.width / picker.offsetWidth || 1
      const scaleY = rect.height / picker.offsetHeight || 1
      const left = Math.max(8, Math.min(bounds.left, window.innerWidth - rect.width - 8))
      const below = bounds.bottom + 4
      const above = bounds.top - rect.height - 4
      const top =
        below + rect.height <= window.innerHeight - 8
          ? below
          : above >= 8
            ? above
            : Math.max(8, window.innerHeight - rect.height - 8)
      picker.style.left = `${(left - rect.left) / scaleX}px`
      picker.style.top = `${(top - rect.top) / scaleY}px`
      if (transform) picker.style.setProperty('transform', transform, transformPriority)
      else picker.style.removeProperty('transform')
    }
    position()
    window.addEventListener('resize', position)
    window.addEventListener('scroll', position, true)
    return () => {
      window.removeEventListener('resize', position)
      window.removeEventListener('scroll', position, true)
    }
  }, [open, portal])
  useEffect(() => {
    if (!open) return
    const onDown = (event: MouseEvent): void => {
      const target = event.target as Node
      if (!wrapRef.current?.contains(target) && !popRef.current?.contains(target)) setOpen(false)
    }
    const onKey = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') setOpen(false)
    }

    window.addEventListener('pointerdown', onDown, true)
    window.addEventListener('keydown', onKey)
    const offChrome = window.desktopApi?.onChromePressed?.(() => setOpen(false))
    return () => {
      window.removeEventListener('pointerdown', onDown, true)
      window.removeEventListener('keydown', onKey)
      offChrome?.()
    }
  }, [open])
  return (
    <div ref={wrapRef} className={`menu-select${split ? ' color-split' : ''}`}>
      <button
        type="button"
        className={display ? 'color-tool' : 'color-well'}
        data-tip={tip}
        aria-label={label}
        aria-haspopup={split ? undefined : 'dialog'}
        aria-expanded={split ? undefined : open}
        disabled={disabled}
        style={display ? undefined : { background: value }}
        onClick={() => (split ? onPick(value) : setOpen((v) => !v))}
      >
        {display}
      </button>
      {split && (
        <button
          type="button"
          className={`color-tool-caret${open ? ' is-active' : ''}`}
          aria-label={`${label} options`}
          data-tip={`${label} options`}
          aria-haspopup="dialog"
          aria-expanded={open}
          disabled={disabled}
          onClick={() => setOpen((v) => !v)}
        >
          <svg
            className="chev"
            width="10"
            height="10"
            viewBox="0 0 24 24"
            fill="none"
            aria-hidden="true"
          >
            <path
              d="M5.5 9.25 12 15.75l6.5-6.5"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        </button>
      )}
      {open &&
        (() => {
          const picker = (
            <ColorPicker
              className={portal ? undefined : 'sheets-color-pop'}
              value={value}
              strings={{
                auto,
                themeColors: t('appThemeColors'),
                standardColors: t('appStandardColors'),
                moreColors: t('appMoreColors'),
              }}
              onPick={(hex) => {
                onPick(hex ? hex.toLowerCase() : null)
                setOpen(false)
              }}
              moreInputProps={{
                onChange: (e) => onPick(e.currentTarget.value.toLowerCase()),
              }}
            />
          )
          return portal && wrapRef.current ? (
            <PortalPop anchor={wrapRef.current} popRef={popRef}>
              {picker}
            </PortalPop>
          ) : (
            picker
          )
        })()}
    </div>
  )
}
