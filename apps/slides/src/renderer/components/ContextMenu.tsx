import {
  V2Icon, clampMenuPosition, clampSubmenuPosition,
  useDismissablePopover, useEscapeToClose,
} from '@neuprose/ui'
import React, { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { useEscOverlay } from '../esc-overlay'
import { platformShortcuts } from '@neuprose/i18n'

export interface CtxItem {
  label: string

  hint?: string
  disabled?: boolean
  danger?: boolean

  checked?: boolean
  onClick?: () => void

  sub?: Array<CtxItem | null>

  swatches?: string[]
  onSwatch?: (color: string) => void
}

interface Props {
  x: number
  y: number
  items: Array<CtxItem | null>
  onClose: () => void

  keepEdit?: boolean
}

function computeCheckReserves(entries: ReadonlyArray<CtxItem | null>): boolean[] {
  const reserves = new Array<boolean>(entries.length).fill(false)
  let groupStart = 0
  let groupHasCheck = false
  for (let i = 0; i <= entries.length; i++) {
    const it = i < entries.length ? entries[i] : null
    if (it === null || it === undefined) {
      if (groupHasCheck) {
        for (let k = groupStart; k < i; k++) reserves[k] = true
      }
      groupStart = i + 1
      groupHasCheck = false
    } else if (it.checked !== undefined) {
      groupHasCheck = true
    }
  }
  return reserves
}

export function ContextMenu({ x, y, items, onClose, keepEdit }: Props) {
  useEscOverlay(true)
  const ref = useRef<HTMLDivElement>(null)
  const [boxStyle, setBoxStyle] = useState<React.CSSProperties>({ left: x, top: y })
  const [openSub, setOpenSub] = useState<number | null>(null)
  const subRef = useRef<HTMLDivElement>(null)
  const subAnchor = useRef<DOMRect | null>(null)
  const subCloseTimer = useRef<number | null>(null)
  const [subStyle, setSubStyle] = useState<React.CSSProperties>()

  const cancelSubClose = useCallback(() => {
    if (subCloseTimer.current !== null) {
      window.clearTimeout(subCloseTimer.current)
      subCloseTimer.current = null
    }
  }, [])

  const scheduleSubClose = useCallback(() => {
    cancelSubClose()
    subCloseTimer.current = window.setTimeout(() => {
      subCloseTimer.current = null
      setOpenSub(null)
    }, 140)
  }, [cancelSubClose])

  useEffect(() => () => cancelSubClose(), [cancelSubClose])

  const openSubAt = (i: number, host: Element) => {
    cancelSubClose()
    subAnchor.current = host.getBoundingClientRect()
    if (openSub !== i) setSubStyle(undefined)
    setOpenSub(i)
  }

  useLayoutEffect(() => {
    const el = subRef.current
    const anchor = subAnchor.current
    if (openSub == null || !el || !anchor) return
    // Layout size, not the rect: the menu is mid-way through its scale-in when measured.
    const box = clampSubmenuPosition(
      { top: anchor.top, bottom: anchor.bottom, left: anchor.left, right: anchor.right },
      { width: el.offsetWidth, height: el.offsetHeight },
      { width: window.innerWidth, height: window.innerHeight },
    )
    setSubStyle({
      position: 'fixed',
      left: box.left,
      top: box.top,
      maxWidth: box.maxWidth,
      maxHeight: box.maxHeight,
      transformOrigin: box.transformOrigin,
      margin: 0,
    })
  }, [openSub])

  useLayoutEffect(() => {
    const el = ref.current
    if (!el) return
    const box = clampMenuPosition(
      { x, y },
      { width: el.offsetWidth, height: el.offsetHeight },
      { width: window.innerWidth, height: window.innerHeight },
    )
    setBoxStyle({
      left: box.left,
      top: box.top,
      maxWidth: box.maxWidth,
      maxHeight: box.maxHeight,
      transformOrigin: box.transformOrigin,
    })
  }, [x, y])

  const closeSubmenu = useCallback(() => {
    cancelSubClose()
    setOpenSub(null)
  }, [cancelSubClose])
  useDismissablePopover(true, onClose, {
    inside: () => [ref.current, subRef.current],
    escape: true,
  })
  useEscapeToClose(openSub !== null, closeSubmenu)

  // TextEditOverlay commits on Escape before the shared window bubble listener runs.
  useEffect(() => {
    if (!keepEdit) return
    const onEditorEscape = (e: KeyboardEvent) => {
      if (e.key !== 'Escape' || e.defaultPrevented || e.isComposing || e.keyCode === 229) return
      if (!(e.target instanceof Element) || !e.target.closest('.slide-text-editor')) return
      e.preventDefault()
      e.stopPropagation()
      if (openSub !== null) closeSubmenu()
      else onClose()
    }
    window.addEventListener('keydown', onEditorEscape, true)
    return () => window.removeEventListener('keydown', onEditorEscape, true)
  }, [keepEdit, openSub, closeSubmenu, onClose])

  useEffect(() => {
    const onWheel = (e: WheelEvent) => {
      const target = e.target as Node
      if (!ref.current?.contains(target) && !subRef.current?.contains(target)) onClose()
    }
    window.addEventListener('wheel', onWheel)
    return () => window.removeEventListener('wheel', onWheel)
  }, [onClose])

  const swatchRow = (swatches: string[], onSwatch?: (color: string) => void) => (
    <div className="ctx-swatches-row" data-doc-content="">
      {swatches.map((c) => (
        <button
          key={c}
          type="button"
          className={`ctx-swatch ${c === 'none' ? 'ctx-swatch-none' : ''}`}
          style={c === 'none' ? undefined : { background: c }}
          data-tip={c}
          aria-label={c}
          onClick={() => {
            onClose()
            onSwatch?.(c)
          }}
        >
          {c === 'none' ? <V2Icon name="close" size={12} /> : null}
        </button>
      ))}
    </div>
  )

  const plainItem = (item: CtxItem, key: number, reserveCheck: boolean, isRoot = false) => {
    const opensDialog = /(?:\u2026|\.{3})\s*$/.test(item.label)
    return (
      <button
        key={key}
        type="button"
        role={item.checked !== undefined ? 'menuitemcheckbox' : 'menuitem'}
        aria-checked={item.checked !== undefined ? Boolean(item.checked) : undefined}
        aria-haspopup={opensDialog ? 'dialog' : undefined}
        className={`as-v2-menu-item ctx-item${item.danger ? ' is-danger danger' : ''}${
          item.checked ? ' ctx-checked' : ''
        }`}
        disabled={item.disabled}
        onMouseEnter={
          isRoot
            ? closeSubmenu
            : undefined
        }
        onClick={() => {
          onClose()
          item.onClick?.()
        }}
      >

        {reserveCheck || item.checked !== undefined ? (
          <i className="as-v2-menu-check" aria-hidden="true">
            {item.checked ? <V2Icon name="check" size={14} /> : null}
          </i>
        ) : null}
        <span className="as-v2-menu-label">{item.label}</span>
        {item.hint && (
          <span className="as-v2-menu-shortcut ctx-hint">{platformShortcuts(item.hint)}</span>
        )}
      </button>
    )
  }

  const rootReserves = computeCheckReserves(items)

  return (
    <div
      ref={ref}
      role="menu"
      className="as-v2-menu as-v2-context-menu ctx-menu"
      style={boxStyle}
      onContextMenu={(e) => e.preventDefault()}
      onScroll={closeSubmenu}
      {...(keepEdit ? { 'data-keep-edit': '', onMouseDown: (e) => e.preventDefault() } : {})}
    >
      {items.map((item, i) => {
        if (item === null) {
          return <div key={i} role="separator" className="as-v2-menu-sep ctx-sep" />
        }
        if (item.swatches) {
          return (
            <div key={i} className="ctx-swatches">
              <span className="ctx-swatches-label">{item.label}</span>
              {swatchRow(item.swatches, item.onSwatch)}
            </div>
          )
        }
        if (item.sub) {
          const subReserves = computeCheckReserves(item.sub)
          const portalTarget = typeof document !== 'undefined' ? document.body : null
          const submenuNode =
            openSub === i ? (
              <div
                ref={subRef}
                role="menu"
                className="as-v2-menu as-v2-submenu as-v2-context-submenu ctx-menu ctx-submenu"
                style={{
                  ...subStyle,
                  visibility: subStyle ? 'visible' : 'hidden',
                }}
                onContextMenu={(e) => e.preventDefault()}
                onMouseEnter={cancelSubClose}
                onMouseLeave={scheduleSubClose}
                {...(keepEdit ? { 'data-keep-edit': '', onMouseDown: (e) => e.preventDefault() } : {})}
              >
                {item.sub.map((it, j) =>
                  it === null ? (
                    <div key={j} role="separator" className="as-v2-menu-sep ctx-sep" />
                  ) : (
                    plainItem(it, j, subReserves[j] ?? false)
                  ),
                )}
              </div>
            ) : null
          return (
            <div
              key={i}
              className="ctx-sub-host"
              onMouseEnter={(e) => !item.disabled && openSubAt(i, e.currentTarget)}
              onMouseLeave={scheduleSubClose}
            >
              <button
                type="button"
                role="menuitem"
                aria-haspopup="menu"
                aria-expanded={openSub === i}
                className={`as-v2-menu-item ctx-item${
                  openSub === i ? ' is-sub-open ctx-sub-open' : ''
                }`}
                disabled={item.disabled}
                onClick={(e) => openSubAt(i, e.currentTarget)}
              >
                {rootReserves[i] ? <i className="as-v2-menu-check" aria-hidden="true" /> : null}
                <span className="as-v2-menu-label">{item.label}</span>
                <i className="as-v2-menu-sub-arrow" aria-hidden="true">
                  <V2Icon name="chevron-right" size={12} />
                </i>
              </button>
              {submenuNode && (portalTarget ? createPortal(submenuNode, portalTarget) : submenuNode)}
            </div>
          )
        }
        return plainItem(item, i, rootReserves[i] ?? false, true)
      })}
    </div>
  )
}
