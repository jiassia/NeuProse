import React, { useCallback, useEffect, useId, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { installPopoverDismiss } from './popover-dismiss'
import { V2Icon, hasV2Icon, type V2IconName } from './v2-sprite'

export const VIEWPORT_SAFE_MARGIN = 8

export interface MenuPoint {
  readonly x: number
  readonly y: number
}

export interface MenuSize {
  readonly width: number
  readonly height: number
}

export interface MenuRect {
  readonly top: number
  readonly bottom: number
  readonly left: number
  readonly right: number
}

export interface ClampedMenuBox {
  readonly left: number
  readonly top: number
  readonly maxWidth: number
  readonly maxHeight: number
  readonly transformOrigin: string
  readonly flippedX: boolean
  readonly flippedY: boolean
}

export type MenuItemIcon = V2IconName | React.ReactNode

export interface MenuLeafItem {
  readonly type?: 'item' | undefined
  readonly id?: string | undefined
  readonly label: string

  readonly icon?: MenuItemIcon | undefined

  readonly checked?: boolean | undefined

  readonly shortcut?: string | undefined

  readonly hint?: string | undefined
  readonly disabled?: boolean | undefined
  readonly danger?: boolean | undefined

  readonly keepOpenOnSelect?: boolean | undefined

  readonly ariaHasPopup?: 'dialog' | boolean | undefined
  readonly onSelect?: (() => void) | undefined

  readonly onClick?: (() => void) | undefined
}

export interface MenuSeparatorItem {
  readonly type: 'separator'
  readonly id?: string | undefined
}

export interface MenuHeaderItem {
  readonly type: 'header'
  readonly id?: string | undefined
  readonly label: string
}

export interface MenuCustomItem {
  readonly type: 'custom'
  readonly id?: string | undefined
  readonly label?: string | undefined
  readonly render: (close: () => void) => React.ReactNode
}

export type SubmenuEntry =
  | MenuLeafItem
  | MenuSeparatorItem
  | MenuHeaderItem
  | MenuCustomItem
  | null

export interface MenuSubmenuItem {
  readonly type?: 'submenu' | undefined
  readonly id?: string | undefined
  readonly label: string
  readonly icon?: MenuItemIcon | undefined
  readonly checked?: boolean | undefined
  readonly shortcut?: string | undefined
  readonly hint?: string | undefined
  readonly disabled?: boolean | undefined
  readonly danger?: boolean | undefined

  readonly submenu?: ReadonlyArray<SubmenuEntry> | undefined

  readonly sub?: ReadonlyArray<SubmenuEntry> | undefined
}

export type MenuEntry =
  | MenuLeafItem
  | MenuSubmenuItem
  | MenuSeparatorItem
  | MenuHeaderItem
  | MenuCustomItem
  | null

export type NormalizedMenuRow =
  | { readonly kind: 'separator'; readonly key: string }
  | { readonly kind: 'header'; readonly key: string; readonly label: string }
  | {
      readonly kind: 'custom'
      readonly key: string
      readonly label?: string | undefined
      readonly render: (close: () => void) => React.ReactNode
    }
  | {
      readonly kind: 'item'
      readonly key: string
      readonly label: string
      readonly icon?: MenuItemIcon | undefined
      readonly checked?: boolean | undefined
      readonly reserveCheck: boolean
      readonly reserveIcon: boolean
      readonly shortcut?: string | undefined
      readonly disabled: boolean
      readonly danger: boolean
      readonly keepOpenOnSelect: boolean
      readonly ariaHasPopup?: 'dialog' | undefined
      readonly onActivate?: (() => void) | undefined
      readonly submenu?: ReadonlyArray<NormalizedMenuRow> | undefined
    }

export function clampMenuPosition(
  anchor: MenuPoint,
  menuSize: MenuSize,
  viewport: MenuSize,
  margin: number = VIEWPORT_SAFE_MARGIN,
): ClampedMenuBox {
  const safeMargin = Math.max(0, margin)
  const maxWidth = Math.max(120, viewport.width - safeMargin * 2)
  const maxHeight = Math.max(80, viewport.height - safeMargin * 2)
  const w = Math.min(Math.max(0, menuSize.width), maxWidth)
  const h = Math.min(Math.max(0, menuSize.height), maxHeight)

  let left = anchor.x
  let flippedX = false
  if (anchor.x + w > viewport.width - safeMargin) {
    if (anchor.x - w >= safeMargin) {
      left = anchor.x - w
      flippedX = true
    } else {
      left = viewport.width - w - safeMargin
    }
  }
  left = Math.max(safeMargin, Math.min(left, Math.max(safeMargin, viewport.width - w - safeMargin)))

  let top = anchor.y
  let flippedY = false
  if (anchor.y + h > viewport.height - safeMargin) {
    if (anchor.y - h >= safeMargin) {
      top = anchor.y - h
      flippedY = true
    } else {
      top = viewport.height - h - safeMargin
    }
  }
  top = Math.max(safeMargin, Math.min(top, Math.max(safeMargin, viewport.height - h - safeMargin)))

  return {
    left,
    top,
    maxWidth,
    maxHeight,
    transformOrigin: `${flippedY ? 'bottom' : 'top'} ${flippedX ? 'right' : 'left'}`,
    flippedX,
    flippedY,
  }
}

export function clampAnchorMenuPosition(
  anchorRect: MenuRect,
  menuSize: MenuSize,
  viewport: MenuSize,
  options?: {
    readonly align?: 'start' | 'end'
    readonly gap?: number
    readonly margin?: number
  },
): ClampedMenuBox {
  const safeMargin = Math.max(0, options?.margin ?? VIEWPORT_SAFE_MARGIN)
  const gap = options?.gap ?? 4
  const align = options?.align ?? 'start'
  const maxWidth = Math.max(120, viewport.width - safeMargin * 2)
  const maxHeight = Math.max(80, viewport.height - safeMargin * 2)
  const w = Math.min(Math.max(0, menuSize.width), maxWidth)
  const h = Math.min(Math.max(0, menuSize.height), maxHeight)

  const rawLeft = align === 'end' ? anchorRect.right - w : anchorRect.left
  const flippedX = align === 'end'
  const left = Math.max(
    safeMargin,
    Math.min(rawLeft, Math.max(safeMargin, viewport.width - w - safeMargin)),
  )

  const spaceBelow = viewport.height - safeMargin - (anchorRect.bottom + gap)
  const spaceAbove = anchorRect.top - gap - safeMargin
  let top = anchorRect.bottom + gap
  let flippedY = false
  if (h > spaceBelow && spaceAbove > spaceBelow) {
    flippedY = true
    top = Math.max(safeMargin, anchorRect.top - gap - h)
  } else {
    top = Math.max(
      safeMargin,
      Math.min(top, Math.max(safeMargin, viewport.height - h - safeMargin)),
    )
  }

  return {
    left,
    top,
    maxWidth,
    maxHeight,
    transformOrigin: `${flippedY ? 'bottom' : 'top'} ${flippedX ? 'right' : 'left'}`,
    flippedX,
    flippedY,
  }
}

export function clampSubmenuPosition(
  itemRect: MenuRect,
  subSize: MenuSize,
  viewport: MenuSize,
  options?: {
    readonly gap?: number
    readonly margin?: number
    readonly padOffset?: number
  },
): ClampedMenuBox {
  const safeMargin = Math.max(0, options?.margin ?? VIEWPORT_SAFE_MARGIN)
  const gap = options?.gap ?? 2
  const padOffset = options?.padOffset ?? 6
  const maxWidth = Math.max(120, viewport.width - safeMargin * 2)
  const maxHeight = Math.max(80, viewport.height - safeMargin * 2)
  const w = Math.min(Math.max(0, subSize.width), maxWidth)
  const h = Math.min(Math.max(0, subSize.height), maxHeight)

  let left = itemRect.right + gap
  let flippedX = false
  if (left + w > viewport.width - safeMargin) {
    if (itemRect.left - gap - w >= safeMargin) {
      left = itemRect.left - gap - w
      flippedX = true
    } else {
      left = viewport.width - w - safeMargin
    }
  }
  left = Math.max(safeMargin, Math.min(left, Math.max(safeMargin, viewport.width - w - safeMargin)))

  const rawTop = itemRect.top - padOffset
  const top = Math.max(
    safeMargin,
    Math.min(rawTop, Math.max(safeMargin, viewport.height - h - safeMargin)),
  )

  return {
    left,
    top,
    maxWidth,
    maxHeight,
    transformOrigin: `top ${flippedX ? 'right' : 'left'}`,
    flippedX,
    flippedY: false,
  }
}

function isSeparator(entry: MenuEntry): entry is MenuSeparatorItem | null {
  return entry === null || entry.type === 'separator'
}

function isHeader(entry: MenuEntry): entry is MenuHeaderItem {
  return entry !== null && entry.type === 'header'
}

function isCustom(entry: MenuEntry): entry is MenuCustomItem {
  return entry !== null && entry.type === 'custom'
}

function rawSubmenuOf(
  entry: MenuLeafItem | MenuSubmenuItem,
): ReadonlyArray<SubmenuEntry> | undefined {
  const candidate = entry as MenuSubmenuItem
  const list = candidate.submenu ?? candidate.sub
  return Array.isArray(list) && list.length > 0 ? list : undefined
}

function normalizeLevel(
  entries: ReadonlyArray<MenuEntry>,
  allowSubmenu: boolean,
): NormalizedMenuRow[] {

  const groupFlags: Array<{ hasCheck: boolean; hasIcon: boolean }> = []
  const itemGroupIndex = new Map<number, number>()
  let currentGroup = -1

  entries.forEach((entry, index) => {
    if (entry === null || isSeparator(entry) || isHeader(entry) || isCustom(entry)) {
      currentGroup = -1
      return
    }
    if (currentGroup < 0) {
      currentGroup = groupFlags.length
      groupFlags.push({ hasCheck: false, hasIcon: false })
    }
    itemGroupIndex.set(index, currentGroup)
    const flags = groupFlags[currentGroup]!
    if (entry.checked !== undefined) flags.hasCheck = true
    if (entry.icon !== undefined) flags.hasIcon = true
  })

  const out: NormalizedMenuRow[] = []
  entries.forEach((entry, index) => {
    if (isSeparator(entry)) {

      if (out.length === 0 || out[out.length - 1]!.kind === 'separator') return
      out.push({ kind: 'separator', key: entry?.id ?? `sep-${index}` })
      return
    }
    if (isHeader(entry)) {
      out.push({ kind: 'header', key: entry.id ?? `hdr-${index}`, label: entry.label })
      return
    }
    if (isCustom(entry)) {
      out.push({
        kind: 'custom',
        key: entry.id ?? `custom-${index}`,
        label: entry.label,
        render: entry.render,
      })
      return
    }
    const flags = groupFlags[itemGroupIndex.get(index) ?? 0] ?? { hasCheck: false, hasIcon: false }
    const subEntries = allowSubmenu ? rawSubmenuOf(entry) : undefined

    const normalizedSub = subEntries ? normalizeLevel(subEntries, false) : undefined
    const leaf = entry as MenuLeafItem
    const activatesDialog =
      leaf.ariaHasPopup === 'dialog' ||
      leaf.ariaHasPopup === true ||
      /(…|\.\.\.)$/.test(entry.label.trim())
    out.push({
      kind: 'item',
      key: entry.id ?? `item-${index}-${entry.label}`,
      label: entry.label,
      icon: entry.icon,
      checked: entry.checked,
      reserveCheck: flags.hasCheck,
      reserveIcon: flags.hasIcon,
      shortcut: entry.shortcut ?? entry.hint,
      disabled: Boolean(entry.disabled),
      danger: Boolean(entry.danger),
      keepOpenOnSelect: Boolean(leaf.keepOpenOnSelect),
      ariaHasPopup: !normalizedSub && activatesDialog ? 'dialog' : undefined,
      onActivate: normalizedSub ? undefined : (leaf.onSelect ?? leaf.onClick),
      submenu: normalizedSub && normalizedSub.length > 0 ? normalizedSub : undefined,
    })
  })

  while (out.length > 0 && out[out.length - 1]!.kind === 'separator') {
    out.pop()
  }
  return out
}

export function normalizeMenuEntries(entries: ReadonlyArray<MenuEntry>): NormalizedMenuRow[] {
  return normalizeLevel(entries, true)
}

export function nextEnabledMenuRow(
  rows: ReadonlyArray<NormalizedMenuRow>,
  start: number,
  step: 1 | -1,
): number {
  for (let i = start; i >= 0 && i < rows.length; i += step) {
    const row = rows[i]!
    if (row.kind === 'item' && !row.disabled) return i
  }
  return -1
}

function renderMenuIcon(icon: MenuItemIcon): React.ReactNode {
  if (typeof icon === 'string' && hasV2Icon(icon)) {
    return <V2Icon name={icon} size={15} />
  }
  return icon
}

export interface MenuSurfaceProps {
  readonly items: ReadonlyArray<MenuEntry>
  readonly onClose: () => void
  readonly ariaLabel?: string | undefined
  readonly className?: string | undefined
  readonly style?: React.CSSProperties | undefined

  readonly keepFocus?: boolean | undefined

  readonly autoFocus?: boolean | undefined

  readonly header?: React.ReactNode | undefined

  readonly onElementsChange?: ((elements: ReadonlyArray<HTMLElement | null>) => void) | undefined
  readonly menuRef?: React.RefObject<HTMLDivElement | null> | undefined

  /** Exit phase: the surface stays mounted for `as-pop-out` but is inert and hidden from a11y. */
  readonly closing?: boolean | undefined
}

export function MenuSurface({
  items,
  onClose,
  ariaLabel,
  className,
  style,
  keepFocus = false,
  autoFocus,
  header,
  onElementsChange,
  menuRef: externalRef,
  closing = false,
}: MenuSurfaceProps): React.JSX.Element {
  const internalRef = useRef<HTMLDivElement>(null)
  const rootRef = externalRef ?? internalRef
  const subRef = useRef<HTMLDivElement>(null)
  const itemRefs = useRef<Map<number, HTMLButtonElement>>(new Map())
  const subItemRefs = useRef<Map<number, HTMLButtonElement>>(new Map())
  const closeSubTimer = useRef<number | null>(null)
  const menuId = useId()

  const rows = useMemo(() => normalizeMenuEntries(items), [items])
  const [activeIndex, setActiveIndex] = useState<number>(() => nextEnabledMenuRow(rows, 0, 1))
  const [openSubIndex, setOpenSubIndex] = useState<number | null>(null)
  const [activeSubIndex, setActiveSubIndex] = useState<number>(-1)
  const [subBox, setSubBox] = useState<ClampedMenuBox | null>(null)

  const clearSubCloseTimer = useCallback(() => {
    if (closeSubTimer.current !== null) {
      window.clearTimeout(closeSubTimer.current)
      closeSubTimer.current = null
    }
  }, [])

  useEffect(() => clearSubCloseTimer, [clearSubCloseTimer])

  useEffect(() => {
    setActiveIndex((prev) => {
      const current = rows[prev]
      if (current && current.kind === 'item' && !current.disabled) return prev
      return nextEnabledMenuRow(rows, 0, 1)
    })
    setOpenSubIndex((prev) => {
      if (prev === null) return null
      const row = rows[prev]
      return row && row.kind === 'item' && !row.disabled && row.submenu ? prev : null
    })
  }, [rows])

  const openSubRow =
    openSubIndex !== null && rows[openSubIndex]?.kind === 'item' ? rows[openSubIndex] : null
  const subRows = openSubRow?.submenu ?? null

  useEffect(() => {
    onElementsChange?.([rootRef.current, subRows ? subRef.current : null])
  }, [onElementsChange, rootRef, subRows])

  useLayoutEffect(() => {
    if (openSubIndex === null || !subRows) {
      setSubBox(null)
      return
    }
    const anchorEl = itemRefs.current.get(openSubIndex)
    const subEl = subRef.current
    if (!anchorEl || !subEl) return
    const anchorRect = anchorEl.getBoundingClientRect()
    const subRect = subEl.getBoundingClientRect()
    const vw = window.innerWidth || 1024
    const vh = window.innerHeight || 768
    setSubBox(
      clampSubmenuPosition(
        anchorRect,
        {
          width: subEl.offsetWidth || subRect.width || 196,
          height: subEl.offsetHeight || subRect.height || 160,
        },
        { width: vw, height: vh },
      ),
    )
  }, [openSubIndex, subRows])

  const shouldFocus = autoFocus ?? !keepFocus
  useEffect(() => {
    if (!shouldFocus) return
    const el = rootRef.current
    if (el && !el.contains(document.activeElement)) {
      el.focus({ preventScroll: true })
    }
  }, [rootRef, shouldFocus])

  useEffect(() => {
    if (activeSubIndex >= 0) {
      subItemRefs.current.get(activeSubIndex)?.scrollIntoView?.({ block: 'nearest' })
    } else if (activeIndex >= 0) {
      itemRefs.current.get(activeIndex)?.scrollIntoView?.({ block: 'nearest' })
    }
  }, [activeIndex, activeSubIndex])

  const triggerRow = useCallback(
    (row: Extract<NormalizedMenuRow, { kind: 'item' }>, rowIndex: number, fromKeyboard: boolean) => {
      if (row.disabled) return
      if (row.submenu) {
        setOpenSubIndex(rowIndex)
        setActiveSubIndex(fromKeyboard ? nextEnabledMenuRow(row.submenu, 0, 1) : -1)
        return
      }
      if (!row.keepOpenOnSelect) onClose()
      row.onActivate?.()
    },
    [onClose],
  )

  const handleKeyNavigation = useCallback(
    (e: KeyboardEvent | React.KeyboardEvent): boolean => {
      if (subRows && activeSubIndex >= 0) {
        if (e.key === 'ArrowDown') {
          const next = nextEnabledMenuRow(subRows, activeSubIndex + 1, 1)
          setActiveSubIndex(next >= 0 ? next : nextEnabledMenuRow(subRows, 0, 1))
          return true
        }
        if (e.key === 'ArrowUp') {
          const prev = nextEnabledMenuRow(subRows, activeSubIndex - 1, -1)
          setActiveSubIndex(prev >= 0 ? prev : nextEnabledMenuRow(subRows, subRows.length - 1, -1))
          return true
        }
        if (e.key === 'Home') {
          setActiveSubIndex(nextEnabledMenuRow(subRows, 0, 1))
          return true
        }
        if (e.key === 'End') {
          setActiveSubIndex(nextEnabledMenuRow(subRows, subRows.length - 1, -1))
          return true
        }
        if (e.key === 'ArrowLeft' || e.key === 'Escape') {
          setOpenSubIndex(null)
          setActiveSubIndex(-1)
          return true
        }
        if (e.key === 'Enter' || e.key === ' ') {
          const subItem = subRows[activeSubIndex]
          if (subItem && subItem.kind === 'item' && !subItem.disabled) {
            if (!subItem.keepOpenOnSelect) onClose()
            subItem.onActivate?.()
          }
          return true
        }
        return false
      }

      if (e.key === 'Escape') {
        if (openSubIndex !== null) {
          setOpenSubIndex(null)
          setActiveSubIndex(-1)
        } else {
          onClose()
        }
        return true
      }
      if (e.key === 'ArrowDown') {
        const start = activeIndex < 0 ? 0 : activeIndex + 1
        const next = nextEnabledMenuRow(rows, start, 1)
        const resolved = next >= 0 ? next : nextEnabledMenuRow(rows, 0, 1)
        setActiveIndex(resolved)
        setOpenSubIndex(null)
        setActiveSubIndex(-1)
        return true
      }
      if (e.key === 'ArrowUp') {
        const start = activeIndex < 0 ? rows.length - 1 : activeIndex - 1
        const prev = nextEnabledMenuRow(rows, start, -1)
        const resolved = prev >= 0 ? prev : nextEnabledMenuRow(rows, rows.length - 1, -1)
        setActiveIndex(resolved)
        setOpenSubIndex(null)
        setActiveSubIndex(-1)
        return true
      }
      if (e.key === 'Home') {
        setActiveIndex(nextEnabledMenuRow(rows, 0, 1))
        setOpenSubIndex(null)
        setActiveSubIndex(-1)
        return true
      }
      if (e.key === 'End') {
        setActiveIndex(nextEnabledMenuRow(rows, rows.length - 1, -1))
        setOpenSubIndex(null)
        setActiveSubIndex(-1)
        return true
      }
      if (e.key === 'ArrowRight') {
        const current = rows[activeIndex]
        if (current && current.kind === 'item' && !current.disabled && current.submenu) {
          setOpenSubIndex(activeIndex)
          setActiveSubIndex(nextEnabledMenuRow(current.submenu, 0, 1))
          return true
        }
        return false
      }
      if (e.key === 'Enter' || e.key === ' ') {
        const current = rows[activeIndex]
        if (current && current.kind === 'item' && !current.disabled) {
          triggerRow(current, activeIndex, true)
          return true
        }
        return false
      }
      return false
    },
    [activeIndex, activeSubIndex, onClose, openSubIndex, rows, subRows, triggerRow],
  )

  useEffect(() => {
    if (!keepFocus || closing) return
    const onWindowKeyDown = (e: KeyboardEvent) => {
      if (handleKeyNavigation(e)) {
        e.preventDefault()
        e.stopPropagation()
      }
    }
    window.addEventListener('keydown', onWindowKeyDown, true)
    return () => window.removeEventListener('keydown', onWindowKeyDown, true)
  }, [closing, handleKeyNavigation, keepFocus])

  const renderRow = (
    row: NormalizedMenuRow,
    index: number,
    isSubmenu: boolean,
  ): React.ReactNode => {
    if (row.kind === 'separator') {
      return <div key={row.key} role="separator" className="as-v2-menu-sep" />
    }
    if (row.kind === 'header') {
      return (
        <div key={row.key} role="presentation" className="as-v2-menu-header">
          {row.label}
        </div>
      )
    }
    if (row.kind === 'custom') {
      return (
        <div key={row.key} role="presentation" className="as-v2-menu-custom">
          {row.label ? <div className="as-v2-menu-header">{row.label}</div> : null}
          {row.render(onClose)}
        </div>
      )
    }

    const hasSubmenu = !isSubmenu && Boolean(row.submenu)
    const isOpen = hasSubmenu && openSubIndex === index
    const isActive = isSubmenu
      ? activeSubIndex === index
      : activeIndex === index && activeSubIndex < 0
    const role =
      row.checked !== undefined ? 'menuitemcheckbox' : 'menuitem'
    const subMenuDomId = hasSubmenu ? `${menuId}-sub-${index}` : undefined

    return (
      <button
        key={row.key}
        ref={(el) => {
          const map = isSubmenu ? subItemRefs.current : itemRefs.current
          if (el) map.set(index, el)
          else map.delete(index)
        }}
        type="button"
        role={role}
        tabIndex={-1}
        disabled={row.disabled}
        aria-checked={row.checked !== undefined ? row.checked : undefined}
        aria-haspopup={hasSubmenu ? 'menu' : row.ariaHasPopup}
        aria-expanded={hasSubmenu ? isOpen : undefined}
        aria-controls={isOpen ? subMenuDomId : undefined}
        className={[
          'as-v2-menu-item',
          row.danger ? 'is-danger danger' : '',
          isActive ? 'is-active' : '',
          isOpen ? 'is-open' : '',
        ]
          .filter(Boolean)
          .join(' ')}
        onMouseDown={keepFocus ? (e) => e.preventDefault() : undefined}
        onMouseEnter={() => {
          clearSubCloseTimer()
          if (isSubmenu) {
            if (!row.disabled) setActiveSubIndex(index)
            return
          }
          if (!row.disabled) setActiveIndex(index)
          if (hasSubmenu && !row.disabled) {
            setOpenSubIndex(index)
            setActiveSubIndex(-1)
          } else {
            setOpenSubIndex(null)
            setActiveSubIndex(-1)
          }
        }}
        onClick={() => {
          if (row.disabled) return
          if (isSubmenu) {
            if (!row.keepOpenOnSelect) onClose()
            row.onActivate?.()
            return
          }
          triggerRow(row, index, false)
        }}
      >
        {row.reserveCheck ? (
          <span className="as-v2-menu-check" aria-hidden="true">
            {row.checked ? <V2Icon name="check" size={14} /> : null}
          </span>
        ) : null}
        {row.reserveIcon ? (
          <span className="as-v2-menu-icon" aria-hidden="true">
            {row.icon !== undefined ? renderMenuIcon(row.icon) : null}
          </span>
        ) : null}
        <span className="as-v2-menu-label">{row.label}</span>
        {row.shortcut ? (
          <span className="as-v2-menu-shortcut" aria-hidden="true">
            {row.shortcut}
          </span>
        ) : null}
        {hasSubmenu ? (
          <span className="as-v2-menu-submenu-arrow" aria-hidden="true">
            <V2Icon name="chevron-right" size={12} />
          </span>
        ) : null}
      </button>
    )
  }

  return (
    <>
      <div
        ref={rootRef}
        role="menu"
        aria-label={ariaLabel}
        tabIndex={-1}
        className={`as-v2-menu${className ? ` ${className}` : ''}${closing ? ' is-closing' : ''}`}
        style={style}
        inert={closing || undefined}
        aria-hidden={closing || undefined}
        onContextMenu={(e) => e.preventDefault()}
        onScroll={() => {
          if (openSubIndex !== null) {
            setOpenSubIndex(null)
            setActiveSubIndex(-1)
          }
        }}
        onMouseEnter={clearSubCloseTimer}
        onMouseLeave={() => {
          if (openSubIndex === null) return
          clearSubCloseTimer()
          closeSubTimer.current = window.setTimeout(() => {
            setOpenSubIndex(null)
            setActiveSubIndex(-1)
          }, 120)
        }}
        onMouseDown={keepFocus ? (e) => e.preventDefault() : undefined}
        onKeyDown={
          keepFocus
            ? undefined
            : (e) => {
                if (handleKeyNavigation(e)) {
                  e.preventDefault()
                  e.stopPropagation()
                }
              }
        }
      >
        {header}
        {rows.map((row, index) => renderRow(row, index, false))}
      </div>
      {subRows && openSubIndex !== null ? (
        <div
          ref={subRef}
          id={`${menuId}-sub-${openSubIndex}`}
          role="menu"
          aria-label={openSubRow?.label}
          tabIndex={-1}
          className={`as-v2-menu as-v2-submenu${closing ? ' is-closing' : ''}`}
          inert={closing || undefined}
          aria-hidden={closing || undefined}
          style={
            subBox
              ? {
                  left: subBox.left,
                  top: subBox.top,
                  maxWidth: subBox.maxWidth,
                  maxHeight: subBox.maxHeight,
                  transformOrigin: subBox.transformOrigin,
                }
              : { left: VIEWPORT_SAFE_MARGIN, top: VIEWPORT_SAFE_MARGIN, visibility: 'hidden' }
          }
          onContextMenu={(e) => e.preventDefault()}
          onMouseEnter={clearSubCloseTimer}
          onMouseDown={keepFocus ? (e) => e.preventDefault() : undefined}
          onKeyDown={
            keepFocus
              ? undefined
              : (e) => {
                  if (handleKeyNavigation(e)) {
                    e.preventDefault()
                    e.stopPropagation()
                  }
                }
          }
        >
          {subRows.map((subRow, subIdx) => renderRow(subRow, subIdx, true))}
        </div>
      ) : null}
    </>
  )
}

export interface ContextMenuProps {
  readonly x: number
  readonly y: number
  readonly items: ReadonlyArray<MenuEntry>
  readonly onClose: () => void
  readonly ariaLabel?: string | undefined
  readonly className?: string | undefined

  readonly keepFocus?: boolean | undefined
  readonly header?: React.ReactNode | undefined
}

export function ContextMenu({
  x,
  y,
  items,
  onClose,
  ariaLabel,
  className,
  keepFocus = false,
  header,
}: ContextMenuProps): React.JSX.Element {
  const menuRef = useRef<HTMLDivElement>(null)
  const insideElements = useRef<ReadonlyArray<HTMLElement | null>>([])
  const [box, setBox] = useState<ClampedMenuBox>(() =>
    clampMenuPosition(
      { x, y },
      { width: 200, height: 180 },
      {
        width: typeof window !== 'undefined' && window.innerWidth > 0 ? window.innerWidth : 1024,
        height: typeof window !== 'undefined' && window.innerHeight > 0 ? window.innerHeight : 768,
      },
    ),
  )

  const recomputeBox = useCallback(() => {
    const el = menuRef.current
    const rect = el?.getBoundingClientRect()
    const vw = window.innerWidth > 0 ? window.innerWidth : 1024
    const vh = window.innerHeight > 0 ? window.innerHeight : 768
    const width = el?.offsetWidth || rect?.width || 200
    const height = el?.offsetHeight || rect?.height || 180
    setBox(clampMenuPosition({ x, y }, { width, height }, { width: vw, height: vh }))
  }, [x, y])

  useLayoutEffect(() => {
    recomputeBox()
  }, [recomputeBox, items.length])

  useEffect(() => {
    const teardown = installPopoverDismiss(onClose, {
      inside: () => [menuRef.current, ...insideElements.current],
    })
    const onWheel = (e: WheelEvent) => {
      const target = e.target as Node | null
      if (target) {
        for (const root of [menuRef.current, ...insideElements.current]) {
          if (root && root.contains(target)) return
        }
      }
      onClose()
    }
    const onResize = () => recomputeBox()
    window.addEventListener('wheel', onWheel, { passive: true })
    window.addEventListener('resize', onResize)
    return () => {
      teardown()
      window.removeEventListener('wheel', onWheel)
      window.removeEventListener('resize', onResize)
    }
  }, [onClose, recomputeBox])

  return (
    <MenuSurface
      menuRef={menuRef}
      items={items}
      onClose={onClose}
      ariaLabel={ariaLabel}
      keepFocus={keepFocus}
      header={header}
      onElementsChange={(els) => {
        insideElements.current = els
      }}
      className={`as-v2-context-menu${className ? ` ${className}` : ''}`}
      style={{
        left: box.left,
        top: box.top,
        maxWidth: box.maxWidth,
        maxHeight: box.maxHeight,
        transformOrigin: box.transformOrigin,
      }}
    />
  )
}

/** Fallback exit length when the computed animation cannot be read (matches `--as-motion-exit`). */
const MENU_EXIT_FALLBACK_MS = 160

/** Length of the running exit animation (`as-pop-out`), read from the element's computed style. */
function menuExitMs(el: Element | null): number {
  if (!el || typeof getComputedStyle !== 'function') return 0
  const style = getComputedStyle(el)
  if (!style.animationName || style.animationName === 'none') return 0
  const parse = (value: string): number => {
    const v = Number.parseFloat(value)
    if (!Number.isFinite(v)) return 0
    return value.trim().endsWith('ms') ? v : v * 1000
  }
  const duration = style.animationDuration ? parse(style.animationDuration.split(',')[0]!) : NaN
  if (!Number.isFinite(duration)) return MENU_EXIT_FALLBACK_MS
  return Math.min(1000, duration + parse((style.animationDelay || '0s').split(',')[0]!))
}

export interface MenuPopoverProps {
  readonly open: boolean
  readonly anchorEl?: HTMLElement | null | undefined
  readonly anchorRect?: MenuRect | null | undefined
  readonly align?: 'start' | 'end' | undefined
  readonly items: ReadonlyArray<MenuEntry>
  readonly onClose: () => void
  readonly ariaLabel?: string | undefined
  readonly className?: string | undefined
  readonly keepFocus?: boolean | undefined
  readonly header?: React.ReactNode | undefined
}

export function MenuPopover({
  open,
  anchorEl,
  anchorRect,
  align = 'start',
  items,
  onClose,
  ariaLabel,
  className,
  keepFocus = false,
  header,
}: MenuPopoverProps): React.JSX.Element | null {
  const menuRef = useRef<HTMLDivElement>(null)
  const insideElements = useRef<ReadonlyArray<HTMLElement | null>>([])
  const [box, setBox] = useState<ClampedMenuBox | null>(null)

  const recomputeBox = useCallback(() => {
    const resolvedAnchor = anchorRect ?? anchorEl?.getBoundingClientRect() ?? null
    if (!resolvedAnchor) return
    const el = menuRef.current
    const rect = el?.getBoundingClientRect()
    const vw = window.innerWidth > 0 ? window.innerWidth : 1024
    const vh = window.innerHeight > 0 ? window.innerHeight : 768
    const width = el?.offsetWidth || rect?.width || 196
    const height = el?.offsetHeight || rect?.height || 180
    setBox(
      clampAnchorMenuPosition(
        resolvedAnchor,
        { width, height },
        { width: vw, height: vh },
        { align },
      ),
    )
  }, [align, anchorEl, anchorRect])

  useLayoutEffect(() => {
    if (!open) return
    recomputeBox()
  }, [open, recomputeBox, items.length])

  useEffect(() => {
    if (!open) return
    const teardown = installPopoverDismiss(onClose, {
      inside: () => [anchorEl ?? null, menuRef.current, ...insideElements.current],
    })
    window.addEventListener('resize', recomputeBox)
    return () => {
      teardown()
      window.removeEventListener('resize', recomputeBox)
    }
  }, [anchorEl, onClose, open, recomputeBox])

  // `present` keeps the menu mounted for its `as-pop-out` exit after `open` goes false.
  const [present, setPresent] = useState(open)
  if (open && !present) setPresent(true)
  const closing = present && !open
  useEffect(() => {
    if (!closing) return
    const ms = menuExitMs(menuRef.current)
    if (ms <= 0) {
      setPresent(false)
      return
    }
    const timer = window.setTimeout(() => setPresent(false), ms)
    return () => window.clearTimeout(timer)
  }, [closing])

  if (!present) return null

  return (
    <MenuSurface
      menuRef={menuRef}
      items={items}
      closing={closing}
      onClose={onClose}
      ariaLabel={ariaLabel}
      keepFocus={keepFocus}
      header={header}
      onElementsChange={(els) => {
        insideElements.current = els
      }}
      className={`as-v2-menu--fixed${className ? ` ${className}` : ''}`}
      style={
        box
          ? {
              left: box.left,
              top: box.top,
              maxWidth: box.maxWidth,
              maxHeight: box.maxHeight,
              transformOrigin: box.transformOrigin,
            }
          : { left: VIEWPORT_SAFE_MARGIN, top: VIEWPORT_SAFE_MARGIN }
      }
    />
  )
}
