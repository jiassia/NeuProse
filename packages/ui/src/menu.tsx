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
  readonly testId?: string | undefined
  readonly compactLabel?: string | undefined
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

export type SubmenuEntry = MenuEntry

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
      readonly testId?: string | undefined
      readonly compactLabel?: string | undefined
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
    readonly preferLeft?: boolean
  },
): ClampedMenuBox {
  const safeMargin = Math.max(0, options?.margin ?? VIEWPORT_SAFE_MARGIN)
  const gap = options?.gap ?? 2
  const padOffset = options?.padOffset ?? 6
  const maxWidth = Math.max(120, viewport.width - safeMargin * 2)
  const maxHeight = Math.max(80, viewport.height - safeMargin * 2)
  const w = Math.min(Math.max(0, subSize.width), maxWidth)
  const h = Math.min(Math.max(0, subSize.height), maxHeight)

  const spaceLeft = itemRect.left - gap - safeMargin
  const spaceRight = viewport.width - safeMargin - itemRect.right - gap
  const flippedX = spaceLeft >= w && spaceRight >= w
    ? Boolean(options?.preferLeft)
    : spaceLeft > spaceRight
  let left = flippedX ? itemRect.left - gap - w : itemRect.right + gap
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

export function normalizeMenuEntries(entries: ReadonlyArray<MenuEntry>): NormalizedMenuRow[] {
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
    const subEntries = rawSubmenuOf(entry)
    const children = subEntries && normalizeMenuEntries(subEntries)
    const normalizedSub = children?.length ? children : undefined
    const leaf = entry as MenuLeafItem
    const activatesDialog =
      leaf.ariaHasPopup === 'dialog' ||
      leaf.ariaHasPopup === true ||
      /(…|\.\.\.)$/.test(entry.label.trim())
    out.push({
      kind: 'item',
      testId: leaf.testId,
      compactLabel: leaf.compactLabel,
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
      submenu: normalizedSub,
    })
  })

  while (out.length > 0 && out[out.length - 1]!.kind === 'separator') {
    out.pop()
  }
  return out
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

  /** Exit phase: the surface stays mounted for its fade but is inert and hidden from a11y. */
  readonly closing?: boolean | undefined
}

type ItemRow = Extract<NormalizedMenuRow, { kind: 'item' }>
type MenuLevel = { rows: readonly NormalizedMenuRow[]; active: number }

function firstKey(rows: readonly NormalizedMenuRow[]): string | null {
  return rows[nextEnabledMenuRow(rows, 0, 1)]?.key ?? null
}

// Delay switching siblings only while travelling inside the triangle between
// the last point on the open item and the near edge of its child panel.
function aimsAtSubmenu(from: MenuPoint, to: MenuPoint, rect: MenuRect): boolean {
  const edge = rect.left >= from.x ? rect.left : rect.right
  const progress = (to.x - from.x) / (edge - from.x)
  if (!(progress > 0 && progress <= 1)) return false
  const y = from.y + (to.y - from.y) / progress
  return y >= rect.top - 12 && y <= rect.bottom + 12
}

export function MenuSurface(props: MenuSurfaceProps): React.JSX.Element {
  return <MenuPanels {...props} />
}

function MenuPanels({
  anchorEl,
  initialFocus,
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
}: MenuSurfaceProps & { anchorEl?: HTMLElement | null | undefined; initialFocus?: 'first' | 'last' | undefined }): React.JSX.Element {
  const internalRef = useRef<HTMLDivElement>(null)
  const rootRef = externalRef ?? internalRef
  const panels = useRef<Array<HTMLDivElement | null>>([])
  const returnFocus = useRef<HTMLElement | null>(null)
  const focusNext = useRef(false)
  const hoverTimer = useRef<number | undefined>(undefined)
  const pointer = useRef<MenuPoint | null>(null)
  const waitForPointerMove = useRef(false)
  const menuId = useId()
  const rows = useMemo(() => normalizeMenuEntries(items), [items])

  // Each key owns the next panel. The last key is the active item, or null
  // while the pointer is still crossing into a newly opened submenu.
  const [path, setPath] = useState<Array<string | null>>(() => [firstKey(rows)])
  const levels = useMemo(() => {
    const result: MenuLevel[] = []
    let entries: readonly NormalizedMenuRow[] = rows
    for (const key of path) {
      const index = entries.findIndex(row => row.key === key && row.kind === 'item' && !row.disabled)
      const active = index < 0 && key !== null ? nextEnabledMenuRow(entries, 0, 1) : index
      result.push({ rows: entries, active })
      const row = entries[index]
      if (row?.kind !== 'item' || !row.submenu) break
      entries = row.submenu
    }
    return result
  }, [rows, path])
  const depth = levels.length - 1
  const current = levels[depth]!
  const branch = levels.slice(0, depth).map(level => level.active).join('/')
  const clearHover = useCallback(() => {
    window.clearTimeout(hoverTimer.current)
    hoverTimer.current = undefined
  }, [])

  useLayoutEffect(() => {
    const elements = [rootRef.current, ...panels.current.slice(1, depth + 1)]
    onElementsChange?.(depth ? elements : [rootRef.current, null])
    if (closing || !depth) return
    const position = () => {
      const viewport = { width: window.innerWidth || 1024, height: window.innerHeight || 768 }
      let preferLeft = false
      for (let i = 1; i < elements.length; i++) {
        const anchor = elements[i - 1]?.querySelector<HTMLElement>(':scope > .as-v2-menu-item.is-open')
        const child = elements[i]
        if (!anchor || !child) break
        const rect = child.getBoundingClientRect()
        const box = clampSubmenuPosition(
          anchor.getBoundingClientRect(),
          { width: child.offsetWidth || rect.width || 196, height: child.offsetHeight || rect.height || 160 },
          viewport, { preferLeft },
        )
        anchor.toggleAttribute('data-opens-left', box.flippedX)
        preferLeft = box.flippedX
        Object.assign(child.style, {
          left: `${box.left}px`, top: `${box.top}px`,
          maxWidth: `${box.maxWidth}px`, maxHeight: `${box.maxHeight}px`,
          transformOrigin: box.transformOrigin,
        })
      }
    }
    position()
    window.addEventListener('resize', position)
    return () => window.removeEventListener('resize', position)
  }, [branch, depth, rows, closing, onElementsChange, rootRef, style?.left, style?.top])

  useLayoutEffect(() => {
    if (closing) return
    const keys = levels.map(level => level.rows[level.active]?.key ?? null)
    if (keys.length !== path.length || keys.some((key, i) => key !== path[i])) setPath(keys)
    if (focusNext.current) {
      focusNext.current = false
      const menu = depth ? panels.current[depth] : rootRef.current
      const button = menu?.querySelector<HTMLElement>(':scope > .as-v2-menu-item.is-active')
      button?.scrollIntoView?.({ block: 'nearest' })
      if (!keepFocus) (button ?? menu)?.focus({ preventScroll: true })
    }
    return clearHover
  }, [levels, path, closing, keepFocus, clearHover, depth, rootRef])

  const shouldFocus = autoFocus ?? !keepFocus
  useLayoutEffect(() => {
    const el = rootRef.current
    if (!closing && shouldFocus && el && !el.contains(document.activeElement)) {
      returnFocus.current = document.activeElement instanceof HTMLElement ? document.activeElement : null
      el.focus({ preventScroll: true })
      waitForPointerMove.current = !!initialFocus
      if (initialFocus) {
        const index = initialFocus === 'last' ? nextEnabledMenuRow(rows, rows.length - 1, -1) : nextEnabledMenuRow(rows, 0, 1)
        focusNext.current = true
        setPath([rows[index]?.key ?? null])
      }
    }
  }, [closing, rootRef, shouldFocus, initialFocus])

  useEffect(() => {
    if (closing) return
    return installPopoverDismiss(onClose, { inside: () => [anchorEl, rootRef.current, ...panels.current] })
  }, [closing, anchorEl, onClose, rootRef])

  const closeMenu = useCallback(() => {
    clearHover()
    const target = anchorEl?.isConnected ? anchorEl : returnFocus.current
    if (!keepFocus && target?.isConnected) target.focus({ preventScroll: true })
    onClose()
  }, [clearHover, keepFocus, onClose, anchorEl])

  const move = useCallback((next: Array<string | null>, keyboard: boolean) => {
    clearHover()
    focusNext.current = keyboard
    // A hovered sibling can replace the focused button even at the same depth.
    if (!keyboard && !keepFocus && panels.current.some(el => el?.contains(document.activeElement))) {
      rootRef.current?.focus({ preventScroll: true })
    }
    setPath(next)
  }, [clearHover, keepFocus, rootRef])

  const activate = useCallback((row: ItemRow, level: number, keyboard: boolean) => {
    if (row.disabled) return
    const next = [...path.slice(0, level), row.key]
    if (row.submenu) {
      move([...next, keyboard ? firstKey(row.submenu) : null], keyboard)
      return
    }
    if (row.keepOpenOnSelect) move(next, keyboard)
    else closeMenu()
    row.onActivate?.()
  }, [closeMenu, path, move])

  const handleKeyNavigation = useCallback((e: KeyboardEvent | React.KeyboardEvent) => {
    const event = 'nativeEvent' in e ? e.nativeEvent : e
    if (closing || e.defaultPrevented || event.isComposing || event.keyCode === 229) return
    const { key } = e
    const { active, rows } = current
    const row = rows[active]
    if (key === 'Escape' || (key === 'ArrowLeft' && depth)) {
      if (depth) move(path.slice(0, depth), true)
      else closeMenu()
    } else if (key === 'ArrowDown' || key === 'ArrowUp' || key === 'Home' || key === 'End') {
      const step = key === 'ArrowDown' || key === 'Home' ? 1 : -1
      const edge = step === 1 ? 0 : rows.length - 1
      const start = active < 0 || key === 'Home' || key === 'End' ? edge : active + step
      const next = nextEnabledMenuRow(rows, start, step)
      const index = next < 0 ? nextEnabledMenuRow(rows, edge, step) : next
      move([...path.slice(0, depth), rows[index]?.key ?? null], true)
    } else if (key === 'ArrowRight' || key === 'Enter' || key === ' ') {
      if (active < 0 && depth) move([...path.slice(0, depth), firstKey(rows)], true)
      else if (row?.kind === 'item' && (row.submenu || key !== 'ArrowRight')) activate(row, depth, true)
      else return
    } else return
    e.preventDefault()
    e.stopPropagation()
  }, [activate, closeMenu, closing, current, depth, move, path])

  useEffect(() => {
    if (!keepFocus || closing) return
    window.addEventListener('keydown', handleKeyNavigation, true)
    return () => window.removeEventListener('keydown', handleKeyNavigation, true)
  }, [closing, handleKeyNavigation, keepFocus])

  const hover = (row: ItemRow, level: number, event: React.MouseEvent) => {
    clearHover()
    const point = { x: event.clientX, y: event.clientY }
    const child = panels.current[level + 1]
    const previous = pointer.current
    if (path[level] === row.key && (child || !row.submenu)) {
      pointer.current = point
      return
    }
    const next = [...path.slice(0, level), row.disabled ? null : row.key]
    if (row.submenu && !row.disabled) next.push(null)
    const apply = () => move(next, false)
    if (child && previous && aimsAtSubmenu(previous, point, child.getBoundingClientRect())) {
      hoverTimer.current = window.setTimeout(apply, 300)
    } else {
      pointer.current = point
      apply()
    }
  }

  const renderRow = (
    row: NormalizedMenuRow,
    index: number,
    level: number,
    selected: boolean,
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
          {row.render(closeMenu)}
        </div>
      )
    }

    const hasSubmenu = Boolean(row.submenu)
    const isOpen = selected && level < depth
    const isActive = selected && (level === depth || (isOpen && level + 1 === depth && current.active < 0))
    const role = row.checked !== undefined ? 'menuitemcheckbox' : 'menuitem'
    const subMenuDomId = `${menuId}-sub-${level + 1}-${index}`

    return (
      <button
        key={row.key}
        type="button"
        role={role}
        data-testid={row.testId}
        aria-label={row.compactLabel ? row.label : undefined}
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
        onMouseEnter={e => {
          const label = e.currentTarget.querySelector<HTMLElement>('.as-v2-menu-label')
          if (label && label.scrollWidth > label.clientWidth + 1) e.currentTarget.title = row.label
          else e.currentTarget.removeAttribute('title')
          // Opening under a stationary cursor emits mouseenter. Keep keyboard
          // selection until the pointer actually moves, even within this row.
          if (waitForPointerMove.current) pointer.current = { x: e.clientX, y: e.clientY }
          else hover(row, level, e)
        }}
        onMouseMove={e => {
          if (waitForPointerMove.current) {
            const last = pointer.current
            if (!e.movementX && !e.movementY && last?.x === e.clientX && last.y === e.clientY) return
            waitForPointerMove.current = false
            hover(row, level, e)
          } else if (selected) pointer.current = { x: e.clientX, y: e.clientY }
        }}
        onClick={e => activate(row, level, e.detail === 0)}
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
        {row.compactLabel && <span className="as-v2-menu-label-compact" hidden>{row.compactLabel}</span>}
        {row.shortcut ? (
          <span className="as-v2-menu-shortcut" aria-hidden="true">
            {row.shortcut}
          </span>
        ) : null}
        {hasSubmenu ? (
          <span className="as-v2-menu-submenu-arrow" aria-hidden="true">
            <V2Icon name="chevron-right" size={13} strokeWidth={1.8} />
          </span>
        ) : null}
      </button>
    )
  }

  return (
    <>
      {levels.map(({ rows, active }, level) => {
        const parent = levels[level - 1]
        const owner = parent?.rows[parent.active]
        const isRoot = level === 0
        return (
          <div
            key={level}
            ref={isRoot ? rootRef : el => { panels.current[level] = el }}
            id={parent ? `${menuId}-sub-${level}-${parent.active}` : undefined}
            role="menu"
            data-menu-level={level}
            aria-label={owner?.kind === 'item' ? owner.label : ariaLabel}
            tabIndex={-1}
            className={['as-v2-menu', isRoot ? className : 'as-v2-submenu', closing && 'is-closing']
              .filter(Boolean).join(' ')}
            style={isRoot ? style : undefined}
            inert={closing || undefined}
            aria-hidden={closing || undefined}
            onContextMenu={e => e.preventDefault()}
            onScroll={() => {
              if (level < depth) move(path.slice(0, level + 1), false)
            }}
            onMouseEnter={clearHover}
            onMouseLeave={() => {
              if (!depth) return
              clearHover()
              hoverTimer.current = window.setTimeout(() => move(path.slice(0, 1), false), 300)
            }}
            onMouseDown={keepFocus ? e => e.preventDefault() : undefined}
            onKeyDown={keepFocus ? undefined : handleKeyNavigation}
          >
            {isRoot && header}
            {rows.map((row, index) => renderRow(row, index, level, active === index))}
          </div>
        )
      })}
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

export interface MenuPopoverProps {
  /** When space permits, leave this whole control visible above or below the popover. */
  readonly avoidOverlap?: HTMLElement | null | undefined
  readonly initialFocus?: 'first' | 'last' | undefined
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
  initialFocus,
  avoidOverlap,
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
  const [box, setBox] = useState<ClampedMenuBox | null>(null)

  const recomputeBox = useCallback(() => {
    const resolvedAnchor = anchorRect ?? anchorEl?.getBoundingClientRect() ?? null
    if (!resolvedAnchor) return
    const el = menuRef.current
    const vw = window.innerWidth > 0 ? window.innerWidth : 1024
    const vh = window.innerHeight > 0 ? window.innerHeight : 768
    const bounds = avoidOverlap?.getBoundingClientRect()
    const host = avoidOverlap?.closest('[data-menu-bounds]')
    const panel = host?.getBoundingClientRect()
    const top = host?.querySelector('[data-menu-header]')?.getBoundingClientRect().bottom ?? panel?.top ?? 0
    const bottom = Math.min(vh, panel?.bottom || vh)
    // The dock may be much shorter than the viewport. Size the menu before
    // measuring it, including when the panel is resized while it is open.
    const compact = !!panel && bottom - top < 350
    if (panel) el?.toggleAttribute('data-compact', compact)
    const width = el?.offsetWidth || el?.getBoundingClientRect().width || 196
    const height = el?.offsetHeight || el?.getBoundingClientRect().height || 180
    const box = clampAnchorMenuPosition(resolvedAnchor, { width, height }, { width: vw, height: vh }, { align })
    if (!bounds || !panel) return setBox(box)

    // Prefer the entire card, then protect the draft and trigger while
    // allowing the menu to cover the context row in a short panel.
    const margin = VIEWPORT_SAFE_MARGIN
    const fits = (y: number) => y >= Math.max(margin, top + 4) && y + height <= bottom - 4
    let y = [bounds.bottom + 4, bounds.top - height - 4].find(fits)
    if (y == null) {
      const input = avoidOverlap?.querySelector('[data-menu-input]')?.getBoundingClientRect()
      y = [(input?.top ?? resolvedAnchor.top) - height - 4, resolvedAnchor.bottom + 4].find(fits)
    }
    if (y == null) {
      // An unusually short floating panel may have no free row at all.
      const side = [panel.right + 4, panel.left - width - 4].find(x => x >= margin && x + width <= vw - margin)
      return setBox(side == null ? box : { ...box, left: side })
    }
    const left = Math.max(0, panel.left) + margin
    const right = Math.min(vw, panel.right) - margin
    const flippedY = y < resolvedAnchor.top
    const x = compact ? (left + right - width) / 2 : box.left
    setBox({
      ...box, top: y, flippedY, left: Math.max(left, Math.min(x, right - width)),
      maxWidth: right - left, transformOrigin: (flippedY ? 'bottom ' : 'top ') + (compact ? 'center' : 'left'),
    })
  }, [align, anchorEl, anchorRect, avoidOverlap])

  useLayoutEffect(() => {
    if (!open) return
    recomputeBox()
  }, [open, recomputeBox, items.length])

  useEffect(() => {
    if (!open) return
    const follow = (event: Event) => {
      if (event instanceof TransitionEvent && !['width', 'height', 'transform', 'translate'].includes(event.propertyName)) return
      if (anchorEl && event.target instanceof Node && event.target.contains(anchorEl)) recomputeBox()
    }
    const observer = avoidOverlap && typeof ResizeObserver !== 'undefined' ? new ResizeObserver(recomputeBox) : null
    if (observer && avoidOverlap) {
      observer.observe(avoidOverlap)
      const host = avoidOverlap.closest('[data-menu-bounds]')
      if (host) observer.observe(host)
    }
    window.addEventListener('resize', recomputeBox)
    window.addEventListener('scroll', follow, true)
    window.addEventListener('transitionend', follow, true)
    return () => {
      observer?.disconnect()
      window.removeEventListener('resize', recomputeBox)
      window.removeEventListener('scroll', follow, true)
      window.removeEventListener('transitionend', follow, true)
    }
  }, [open, anchorEl, avoidOverlap, recomputeBox])

  // Follow the actual opacity transition, including a short reversed exit.
  // Reopening invalidates the pending unmount without restarting the fade.
  const [present, setPresent] = useState(open)
  if (open && !present) setPresent(true)
  const closing = present && !open
  useLayoutEffect(() => {
    if (!closing) return
    const fade = menuRef.current?.getAnimations?.().find(
      animation => 'transitionProperty' in animation && animation.transitionProperty === 'opacity',
    )
    if (!fade) {
      setPresent(false)
      return
    }
    let cancelled = false
    const finish = () => { if (!cancelled) setPresent(false) }
    void fade.finished.then(finish, finish)
    return () => { cancelled = true }
  }, [closing])

  if (!present) return null

  return (
    <MenuPanels
      anchorEl={anchorEl}
      initialFocus={initialFocus}
      menuRef={menuRef}
      items={items}
      closing={closing}
      onClose={onClose}
      ariaLabel={ariaLabel}
      keepFocus={keepFocus}
      header={header}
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
