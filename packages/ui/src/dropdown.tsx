import React, { useEffect, useId, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { useDismissablePopover } from './popover-dismiss'
import { ChevronDown } from 'lucide-react'
import { V2Icon, hasV2Icon, type V2IconName } from './v2-sprite'

const VIEWPORT_MARGIN = 8
const MENU_GAP = 4
const MENU_MAX_HEIGHT = 320

function positionTopLayerMenu(pop: HTMLDivElement, anchor: HTMLButtonElement): void {
  const rect = anchor.getBoundingClientRect()
  const zoom = pop.currentCSSZoom || 1
  const vh = window.innerHeight
  const vw = window.innerWidth
  const above = Math.max(0, rect.top - VIEWPORT_MARGIN - MENU_GAP)
  const below = Math.max(0, vh - rect.bottom - VIEWPORT_MARGIN - MENU_GAP)
  const safeWidth = Math.max(0, vw - VIEWPORT_MARGIN * 2)
  pop.style.maxWidth = `${safeWidth / zoom}px`
  pop.style.minWidth = `${Math.min(rect.width, safeWidth) / zoom}px`

  const list = pop.classList.contains('has-search')
    ? pop.querySelector<HTMLElement>('.gs-dd-list')
    : pop
  const desiredHeight =
    Math.min(
      MENU_MAX_HEIGHT,
      pop.offsetHeight + (list ? Math.max(0, list.scrollHeight - list.clientHeight) : 0),
    ) * zoom
  const opensDown = desiredHeight <= below || below >= above
  const room = opensDown ? below : above
  pop.style.maxHeight = `${Math.min(MENU_MAX_HEIGHT, room / zoom)}px`
  const height = pop.offsetHeight * zoom
  const top = opensDown ? rect.bottom + MENU_GAP : rect.top - MENU_GAP - height
  const width = pop.offsetWidth * zoom
  const left = getComputedStyle(anchor).direction === 'rtl' ? rect.right - width : rect.left
  pop.style.top = `${Math.max(VIEWPORT_MARGIN, Math.min(top, vh - height - VIEWPORT_MARGIN)) / zoom}px`
  pop.style.left = `${Math.max(VIEWPORT_MARGIN, Math.min(left, vw - width - VIEWPORT_MARGIN)) / zoom}px`
  pop.style.transformOrigin = opensDown ? 'top center' : 'bottom center'
}

function revealMenuOption(pop: HTMLDivElement, active: number): void {
  const item = pop.querySelectorAll<HTMLElement>('.gs-dd-item')[active]
  if (!item) return
  const list = pop.classList.contains('has-search')
    ? pop.querySelector<HTMLElement>('.gs-dd-list')
    : pop
  if (!list || list.scrollHeight <= list.clientHeight || !list.offsetHeight) return
  const bounds = list.getBoundingClientRect()
  const scale = bounds.height / list.offsetHeight
  if (scale <= 0) return
  const box = item.getBoundingClientRect()
  const start = bounds.top + list.clientTop * scale
  const end = start + list.clientHeight * scale
  if (box.top < start) list.scrollTop += (box.top - start) / scale
  else if (box.bottom > end) list.scrollTop += (box.bottom - end) / scale
}

export interface DropdownOption<K extends string = string> {
  readonly value: K

  readonly label: string
  readonly render?: React.ReactNode | undefined

  readonly icon?: V2IconName | React.ReactNode | undefined

  readonly checked?: boolean | undefined

  readonly shortcut?: string | undefined

  readonly disabled?: boolean | undefined
}

export function nextEnabledIndex(
  options: ReadonlyArray<{ readonly disabled?: boolean | undefined }>,
  start: number,
  step: 1 | -1,
): number {
  for (let i = start; i >= 0 && i < options.length; i += step) {
    if (!options[i]!.disabled) return i
  }
  return -1
}

export function reconcileActiveIndex(
  options: ReadonlyArray<{
    readonly value?: string | undefined
    readonly disabled?: boolean | undefined
  }>,
  active: number,
  value?: string,
): number {
  if (active >= 0 && active < options.length && !options[active]!.disabled) return active
  if (value !== undefined) {
    const selected = options.findIndex((option) => option.value === value)
    if (selected >= 0 && !options[selected]!.disabled) return selected
  }
  const start = active >= 0 && active < options.length ? active : 0
  const forward = nextEnabledIndex(options, start, 1)
  return forward >= 0 ? forward : nextEnabledIndex(options, Math.min(start, options.length - 1), -1)
}

export function filterOptions<T extends { readonly value: string; readonly label: string }>(
  options: ReadonlyArray<T>,
  query: string,
): T[] {
  const terms = query.toLowerCase().split(/\s+/).filter(Boolean)
  return options.filter((o) => {
    const hay = `${o.value} ${o.label}`.toLowerCase()
    return terms.every((term) => hay.includes(term))
  })
}

function renderDropdownIcon(icon: V2IconName | React.ReactNode): React.ReactNode {
  if (typeof icon === 'string' && hasV2Icon(icon)) {
    return <V2Icon name={icon} size={15} />
  }
  return icon
}

export function Dropdown<K extends string>({
  value,
  options,
  onPick,
  className,
  ariaLabel,
  disabled,
  tip,
  ariaRequired,
  ariaInvalid,
  searchPlaceholder,
  showCheck,
}: {
  readonly value: K
  readonly options: ReadonlyArray<DropdownOption<K>>
  readonly onPick: (value: K) => void

  readonly className?: string | undefined

  readonly ariaLabel?: string | undefined
  readonly disabled?: boolean | undefined

  readonly tip?: string | undefined

  readonly ariaRequired?: boolean | undefined
  readonly ariaInvalid?: boolean | undefined

  readonly searchPlaceholder?: string | undefined

  readonly showCheck?: boolean | undefined
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const [active, setActive] = useState(0)
  const [query, setQuery] = useState('')
  const searchRef = useRef<HTMLInputElement>(null)
  const triggerRef = useRef<HTMLButtonElement>(null)
  const useTopLayer =
    typeof HTMLElement !== 'undefined' && typeof HTMLElement.prototype.showPopover === 'function'
  const all = options
  const visible = useMemo(
    () => (searchPlaceholder && query.trim() ? filterOptions(all, query) : all),
    [all, query, searchPlaceholder],
  )
  const hasChecks = useMemo(
    () => Boolean(showCheck) || visible.some((o) => o.checked !== undefined),
    [showCheck, visible],
  )
  const hasIcons = useMemo(() => visible.some((o) => o.icon !== undefined), [visible])
  const popRef = useRef<HTMLDivElement>(null)
  const wrapRef = useRef<HTMLSpanElement>(null)

  const listId = useId()
  const optionId = (index: number): string => `${listId}-option-${index}`

  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEffect(() => {
    if (!open) return
    const pop = popRef.current
    if (!pop) return
    if (useTopLayer) revealMenuOption(pop, active)
    else pop.querySelectorAll('.gs-dd-item')[active]?.scrollIntoView?.({ block: 'nearest' })
  }, [open, active, useTopLayer, visible])
  useLayoutEffect(() => {
    if (!open) return
    const pop = popRef.current
    if (!pop) return
    const anchor = triggerRef.current
    if (useTopLayer && anchor) {
      if (!pop.matches(':popover-open')) pop.showPopover()
      const reposition = () => positionTopLayerMenu(pop, anchor)
      const onScroll = (event: Event) => {
        if (event.target instanceof Node && event.target.contains(anchor)) setOpen(false)
      }
      const onAnimationEnd = (event: AnimationEvent) => {
        if (event.target instanceof Element && event.target.contains(anchor)) reposition()
      }

      const resized = new ResizeObserver(reposition)
      resized.observe(anchor)
      resized.observe(pop)
      const intersected = new IntersectionObserver(([entry]) => {
        if (entry && !entry.isIntersecting) setOpen(false)
      })
      intersected.observe(anchor)
      reposition()
      window.addEventListener('resize', reposition)
      window.addEventListener('scroll', onScroll, true)
      window.addEventListener('animationend', onAnimationEnd, true)
      return () => {
        resized.disconnect()
        intersected.disconnect()
        window.removeEventListener('resize', reposition)
        window.removeEventListener('scroll', onScroll, true)
        window.removeEventListener('animationend', onAnimationEnd, true)
      }
    }
    pop.style.removeProperty('left')
    pop.style.removeProperty('top')
    pop.style.removeProperty('max-height')
    const rect = pop.getBoundingClientRect()
    if (rect.width <= 0 && rect.height <= 0) return
    const vw = window.innerWidth
    const vh = window.innerHeight
    if (vw <= 0 || vh <= 0) return
    const safeMaxHeight = Math.max(80, vh - VIEWPORT_MARGIN * 2)
    if (rect.height > safeMaxHeight) {
      pop.style.maxHeight = `${safeMaxHeight}px`
    }
    const clampedRect = pop.getBoundingClientRect()
    if (clampedRect.left < VIEWPORT_MARGIN) {
      pop.style.left = `${VIEWPORT_MARGIN}px`
    } else if (clampedRect.right > vw - VIEWPORT_MARGIN) {
      pop.style.left = `${Math.max(VIEWPORT_MARGIN, vw - clampedRect.width - VIEWPORT_MARGIN)}px`
    }
    if (clampedRect.top < VIEWPORT_MARGIN) {
      pop.style.top = `${VIEWPORT_MARGIN}px`
    } else if (clampedRect.bottom > vh - VIEWPORT_MARGIN) {
      pop.style.top = `${Math.max(VIEWPORT_MARGIN, vh - clampedRect.height - VIEWPORT_MARGIN)}px`
    }
  }, [open, useTopLayer, visible.length])
  useEffect(() => {
    setActive((current) => reconcileActiveIndex(visible, current, value))
  }, [visible, value])

  const current = all.find((o) => o.value === value)

  const activeOption = open && visible[active] && !visible[active]!.disabled ? active : null
  const openList = () => {
    setQuery('')
    const i = all.findIndex((o) => o.value === value)
    setActive(reconcileActiveIndex(all, i, value))
    setOpen(true)
  }
  useEffect(() => {
    if (open && searchPlaceholder) searchRef.current?.focus({ preventScroll: true })
  }, [open, searchPlaceholder])
  const restoreTriggerFocus = () => {
    if (searchRef.current === document.activeElement)
      triggerRef.current?.focus({ preventScroll: true })
  }
  const pick = (o: DropdownOption<K>) => {
    if (o.disabled) return
    restoreTriggerFocus()
    setOpen(false)
    onPick(o.value)
  }
  const move = (step: 1 | -1) => {
    setActive((i) => {
      const current = i >= 0 && i < visible.length ? i : -1
      const start = current < 0 ? (step === 1 ? 0 : visible.length - 1) : current + step
      const next = nextEnabledIndex(visible, start, step)
      return next < 0 ? reconcileActiveIndex(visible, current, value) : next
    })
  }
  const onKeyDown = (e: React.KeyboardEvent) => {
    if (!open) {
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp' || e.key === 'Enter' || e.key === ' ') {
        e.preventDefault()
        openList()
      }
      return
    }

    if (e.target === searchRef.current && (e.key === ' ' || e.nativeEvent.isComposing)) {
      e.stopPropagation()
      return
    }
    if (e.key === 'Escape') {
      restoreTriggerFocus()
      setOpen(false)
    } else if (e.key === 'ArrowDown') move(1)
    else if (e.key === 'ArrowUp') move(-1)
    else if (e.key === 'Home') setActive(nextEnabledIndex(visible, 0, 1))
    else if (e.key === 'End') setActive(nextEnabledIndex(visible, visible.length - 1, -1))
    else if (e.key === 'Enter' || e.key === ' ') {
      const o = visible[active]
      if (o && !o.disabled) pick(o)
      else {
        const next = reconcileActiveIndex(visible, active, value)
        setActive(next)
        const nextOption = visible[next]
        if (nextOption) pick(nextOption)
      }
    } else return
    e.preventDefault()

    e.stopPropagation()
  }
  return (
    <span ref={wrapRef} className={`gs-dd${className ? ` ${className}` : ''}`}>
      <button
        type="button"
        ref={triggerRef}
        className="gs-dd-btn"
        disabled={disabled}
        data-value={value}
        data-tip={tip}
        aria-haspopup="listbox"
        aria-expanded={open}
        aria-controls={open ? listId : undefined}
        aria-activedescendant={activeOption === null ? undefined : optionId(activeOption)}
        aria-label={ariaLabel ?? current?.label ?? value}
        aria-required={ariaRequired}
        aria-invalid={ariaInvalid}
        onClick={() => (open ? setOpen(false) : openList())}
        onKeyDown={onKeyDown}
        onBlur={(e) => {
          if (!wrapRef.current?.contains(e.relatedTarget as Node)) setOpen(false)
        }}
      >
        <span className="gs-dd-value">{current ? (current.render ?? current.label) : value}</span>
        <span className="gs-dd-caret" aria-hidden="true">
          <ChevronDown size={11} strokeWidth={1.75} />
        </span>
      </button>
      {open && (
        <div
          ref={popRef}
          className={`gs-dd-pop${searchPlaceholder ? ' has-search' : ''}`}
          role="listbox"
          popover={useTopLayer ? 'manual' : undefined}
          id={listId}
        >
          {searchPlaceholder && (
            <input
              ref={searchRef}
              className="gs-dd-search"
              type="text"
              value={query}
              placeholder={searchPlaceholder}
              aria-label={searchPlaceholder}
              spellCheck={false}
              onChange={(e) => setQuery(e.target.value)}
              onKeyDown={onKeyDown}
              onBlur={(e) => {
                if (!wrapRef.current?.contains(e.relatedTarget as Node)) setOpen(false)
              }}
            />
          )}
          <div className="gs-dd-list">
            {visible.map((o, i) => {
              const isSelected = o.value === value
              const isChecked = o.checked ?? (showCheck ? isSelected : false)
              const structured = hasChecks || hasIcons || Boolean(o.shortcut)
              return (
                <button
                  key={o.value}
                  id={optionId(i)}
                  type="button"
                  role="option"

                  tabIndex={-1}
                  disabled={o.disabled}
                  aria-selected={isSelected}
                  aria-label={o.label}
                  data-value={o.value}
                  title={o.label}
                  className={`gs-dd-item${isSelected ? ' selected' : ''}${i === active && !o.disabled ? ' active' : ''}`}
                  onMouseEnter={() => {
                    if (!o.disabled) setActive(i)
                  }}

                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => pick(o)}
                >
                  {structured ? (
                    <>
                      {hasChecks && (
                        <span className="gs-dd-item-check" aria-hidden="true">
                          {isChecked ? <V2Icon name="check" size={14} /> : null}
                        </span>
                      )}
                      {hasIcons && (
                        <span className="gs-dd-item-icon" aria-hidden="true">
                          {o.icon !== undefined ? renderDropdownIcon(o.icon) : null}
                        </span>
                      )}
                      <span className="gs-dd-item-label">{o.render ?? o.label}</span>
                      {o.shortcut ? (
                        <span className="gs-dd-item-shortcut" aria-hidden="true">
                          {o.shortcut}
                        </span>
                      ) : null}
                    </>
                  ) : (
                    (o.render ?? o.label)
                  )}
                </button>
              )
            })}
          </div>
        </div>
      )}
    </span>
  )
}
