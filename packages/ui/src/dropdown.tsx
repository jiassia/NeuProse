import React, { useEffect, useId, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { useDismissablePopover } from './popover-dismiss'
import { ChevronDown } from 'lucide-react'
import { V2Icon, hasV2Icon, type V2IconName } from './v2-sprite'

const VIEWPORT_MARGIN = 8
const MENU_GAP = 4
const MENU_MAX_HEIGHT = 320
/** Widest a menu grows beyond its trigger before long options ellipsize (full text stays in `title`). */
const MENU_MAX_WIDTH = 480
/** Fallback exit length when the computed transition cannot be read (matches `--as-motion-exit`). */
const EXIT_FALLBACK_MS = 160
const TYPEAHEAD_RESET_MS = 500

function positionTopLayerMenu(pop: HTMLDivElement, anchor: HTMLButtonElement): void {
  const rect = anchor.getBoundingClientRect()
  const zoom = pop.currentCSSZoom || 1
  const vh = window.innerHeight
  const vw = window.innerWidth
  const above = Math.max(0, rect.top - VIEWPORT_MARGIN - MENU_GAP)
  const below = Math.max(0, vh - rect.bottom - VIEWPORT_MARGIN - MENU_GAP)
  const safeWidth = Math.max(0, vw - VIEWPORT_MARGIN * 2)
  pop.style.maxWidth = `${Math.min(safeWidth, Math.max(rect.width, MENU_MAX_WIDTH)) / zoom}px`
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
  const finalLeft = Math.max(VIEWPORT_MARGIN, Math.min(left, vw - width - VIEWPORT_MARGIN))
  pop.style.top = `${Math.max(VIEWPORT_MARGIN, Math.min(top, vh - height - VIEWPORT_MARGIN)) / zoom}px`
  pop.style.left = `${finalLeft / zoom}px`
  // Grow out of the trigger: horizontal origin at the trigger's centre, vertical at the edge
  // that touches it.
  const originX = Math.max(0, Math.min(width, rect.left + rect.width / 2 - finalLeft)) / zoom
  pop.style.transformOrigin = `${originX}px ${opensDown ? 'top' : 'bottom'}`
  pop.dataset.placement = opensDown ? 'bottom' : 'top'
}

function menuScroller(pop: HTMLDivElement): HTMLElement | null {
  return pop.classList.contains('has-search') ? pop.querySelector<HTMLElement>('.gs-dd-list') : pop
}

/** Scrolls the menu so `active` sits in the middle of the list (used once, on open). */
function centerMenuOption(pop: HTMLDivElement, active: number): void {
  const item = pop.querySelectorAll<HTMLElement>('.gs-dd-item')[active]
  const list = menuScroller(pop)
  if (!item || !list || list.scrollHeight <= list.clientHeight || !list.offsetHeight) return
  const bounds = list.getBoundingClientRect()
  const scale = bounds.height / list.offsetHeight
  if (scale <= 0) return
  const box = item.getBoundingClientRect()
  const itemTop = (box.top - bounds.top) / scale - list.clientTop + list.scrollTop
  const itemHeight = box.height / scale
  list.scrollTop = Math.max(0, itemTop - (list.clientHeight - itemHeight) / 2)
}

function exitDurationMs(el: Element): number {
  const style = getComputedStyle(el)
  const parse = (list: string) =>
    list.split(',').map((part) => {
      const v = Number.parseFloat(part)
      if (!Number.isFinite(v)) return 0
      return part.trim().endsWith('ms') ? v : v * 1000
    })
  const durations = parse(style.transitionDuration || '')
  const delays = parse(style.transitionDelay || '')
  let longest = 0
  durations.forEach((d, i) => {
    longest = Math.max(longest, d + (delays[i % delays.length] ?? 0))
  })
  if (!style.transitionDuration) return EXIT_FALLBACK_MS
  return Math.min(1000, longest)
}

/**
 * Native-select style typeahead. A run of one repeated character cycles through the options
 * starting with it; otherwise the first option (from `active`) whose label starts with the typed
 * prefix wins. Disabled options are skipped. Returns -1 when nothing matches.
 */
export function typeaheadIndex(
  options: ReadonlyArray<{ readonly label: string; readonly disabled?: boolean | undefined }>,
  typed: string,
  active: number,
): number {
  const query = typed.toLocaleLowerCase()
  if (!query || options.length === 0) return -1
  const repeated = [...query].every((ch) => ch === query[0])
  const needle = repeated ? query[0]! : query
  const from = active < 0 ? 0 : repeated ? active + 1 : active
  for (let n = 0; n < options.length; n++) {
    const i = (from + n) % options.length
    const option = options[i]!
    if (!option.disabled && option.label.toLocaleLowerCase().startsWith(needle)) return i
  }
  return -1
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
  placeholder,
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

  /** Shown (muted) in the trigger when `value` matches no option. Defaults to the raw value. */
  readonly placeholder?: string | undefined
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  // `present` keeps the top-layer menu mounted for its exit transition after `open` goes false.
  const [present, setPresent] = useState(false)
  if (open && !present) setPresent(true)
  const [active, setActive] = useState(0)
  const [query, setQuery] = useState('')
  const [nav, setNav] = useState<'keyboard' | 'pointer'>('pointer')
  const typeahead = useRef({ text: '', at: 0 })
  const lastPointer = useRef<{ x: number; y: number } | null>(null)
  const centerOnOpen = useRef(false)
  const valueRef = useRef<HTMLSpanElement>(null)
  const searchRef = useRef<HTMLInputElement>(null)
  const triggerRef = useRef<HTMLButtonElement>(null)
  const useTopLayer =
    typeof HTMLElement !== 'undefined' && typeof HTMLElement.prototype.showPopover === 'function'
  const all = options
  const visible = useMemo(
    () => (searchPlaceholder && query.trim() ? filterOptions(all, query) : all),
    [all, query, searchPlaceholder],
  )
  // Slot columns come from the full option list so filtering never shifts the labels sideways.
  const hasChecks = useMemo(
    () => Boolean(showCheck) || all.some((o) => o.checked !== undefined),
    [showCheck, all],
  )
  const hasIcons = useMemo(() => all.some((o) => o.icon !== undefined), [all])
  const popRef = useRef<HTMLDivElement>(null)
  const wrapRef = useRef<HTMLSpanElement>(null)

  const listId = useId()
  const optionId = (index: number): string => `${listId}-option-${index}`
  // Only the top-layer path animates out; elsewhere (tests, legacy hosts) the menu unmounts at once.
  const closing = useTopLayer && present && !open

  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEffect(() => {
    if (open || !present) return
    const pop = popRef.current
    const ms = useTopLayer && pop ? exitDurationMs(pop) : 0
    if (ms <= 0) {
      setPresent(false)
      return
    }
    const timer = window.setTimeout(() => setPresent(false), ms)
    return () => window.clearTimeout(timer)
  }, [open, present, useTopLayer])
  useEffect(() => {
    if (open && disabled) setOpen(false)
  }, [open, disabled])
  useEffect(() => {
    if (!open) return
    const pop = popRef.current
    if (!pop) return
    if (centerOnOpen.current) {
      centerOnOpen.current = false
      if (useTopLayer) centerMenuOption(pop, active)
      else pop.querySelectorAll('.gs-dd-item')[active]?.scrollIntoView?.({ block: 'center' })
      return
    }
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
      // An ancestor scroll (including the small scroll a dialog makes to keep the focused trigger in
      // view) moves the anchor: follow it. Leaving the viewport is handled by the intersection
      // observer below, so the menu never closes just because something nudged the page.
      const onScroll = (event: Event) => {
        if (event.target instanceof Node && event.target.contains(anchor)) reposition()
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
  const openList = (via: 'keyboard' | 'pointer', pointer?: { x: number; y: number }) => {
    setQuery('')
    typeahead.current = { text: '', at: 0 }
    // Seed with the opening click so a menu that appears under a resting pointer keeps the
    // selected option highlighted until the pointer actually moves.
    lastPointer.current = pointer ?? null
    const i = all.findIndex((o) => o.value === value)
    setActive(reconcileActiveIndex(all, i, value))
    setNav(via)
    // Centre the selected option the first time a fresh menu lays out; reopening a menu that is
    // still fading out keeps its scroll position.
    if (!present) centerOnOpen.current = true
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
  const pageSize = (): number => {
    const pop = popRef.current
    const list = pop ? menuScroller(pop) : null
    const item = pop?.querySelector<HTMLElement>('.gs-dd-item')
    if (!list || !item || !item.offsetHeight) return 10
    return Math.max(1, Math.floor(list.clientHeight / item.offsetHeight) - 1)
  }
  const movePage = (step: 1 | -1) => {
    const size = pageSize()
    setActive((i) => {
      const target = Math.max(0, Math.min(visible.length - 1, (i < 0 ? 0 : i) + step * size))
      const next = nextEnabledIndex(visible, target, step)
      if (next >= 0) return next
      const back = nextEnabledIndex(visible, target, step === 1 ? -1 : 1)
      return back >= 0 ? back : i
    })
  }
  const typeTo = (key: string) => {
    const now = Date.now()
    const state = typeahead.current
    const text = (now - state.at > TYPEAHEAD_RESET_MS ? '' : state.text) + key
    typeahead.current = { text, at: now }
    const next = typeaheadIndex(visible, text, active)
    if (next >= 0) setActive(next)
  }
  const typingAhead = () =>
    typeahead.current.text !== '' && Date.now() - typeahead.current.at <= TYPEAHEAD_RESET_MS
  const onKeyDown = (e: React.KeyboardEvent) => {
    if (!open) {
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp' || e.key === 'Enter' || e.key === ' ') {
        e.preventDefault()
        openList('keyboard')
      }
      return
    }

    if (e.target === searchRef.current && (e.key === ' ' || e.nativeEvent.isComposing)) {
      e.stopPropagation()
      return
    }
    const fromSearch = e.target === searchRef.current
    if (e.key === 'Escape') {
      restoreTriggerFocus()
      setOpen(false)
    } else if (e.key === 'ArrowDown') {
      setNav('keyboard')
      move(1)
    } else if (e.key === 'ArrowUp') {
      setNav('keyboard')
      move(-1)
    } else if (e.key === 'Home' && !fromSearch) {
      setNav('keyboard')
      setActive(nextEnabledIndex(visible, 0, 1))
    } else if (e.key === 'End' && !fromSearch) {
      setNav('keyboard')
      setActive(nextEnabledIndex(visible, visible.length - 1, -1))
    } else if (e.key === 'PageDown') {
      setNav('keyboard')
      movePage(1)
    } else if (e.key === 'PageUp') {
      setNav('keyboard')
      movePage(-1)
    } else if (
      !fromSearch &&
      e.key.length === 1 &&
      !e.ctrlKey &&
      !e.metaKey &&
      !e.altKey &&
      !e.nativeEvent.isComposing &&
      (e.key !== ' ' || typingAhead())
    ) {
      setNav('keyboard')
      typeTo(e.key)
    } else if (e.key === 'Enter' || e.key === ' ') {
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
  const triggerLabel = current ? current.label : placeholder || value
  const showTruncatedTitle = () => {
    const btn = triggerRef.current
    const box = valueRef.current
    if (!btn || !box || tip) return
    const text = box.querySelector<HTMLElement>('.gs-dd-value-text')
    const clipped = [box, text].some((el) => el && el.scrollWidth > el.clientWidth + 1)
    if (clipped && triggerLabel) btn.title = triggerLabel
    else btn.removeAttribute('title')
  }
  const renderPop = open || closing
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
        aria-label={ariaLabel ?? current?.label ?? (placeholder || value)}
        aria-required={ariaRequired}
        aria-invalid={ariaInvalid}
        onClick={(e) => {
          if (open) setOpen(false)
          else if (e.detail === 0) openList('keyboard')
          else openList('pointer', { x: e.clientX, y: e.clientY })
        }}
        onKeyDown={onKeyDown}
        onPointerEnter={showTruncatedTitle}
        onBlur={(e) => {
          if (!wrapRef.current?.contains(e.relatedTarget as Node)) setOpen(false)
        }}
      >
        <span
          ref={valueRef}
          className={`gs-dd-value${!current && placeholder ? ' is-placeholder' : ''}`}
        >
          {current?.render ?? <span className="gs-dd-value-text">{triggerLabel}</span>}
        </span>
        <span className="gs-dd-caret" aria-hidden="true">
          <ChevronDown size={12} strokeWidth={1.75} />
        </span>
      </button>
      {renderPop && (
        <div
          ref={popRef}
          className={`gs-dd-pop${searchPlaceholder ? ' has-search' : ''}${closing ? ' is-closing' : ''}`}
          role={closing ? undefined : 'listbox'}
          popover={useTopLayer ? 'manual' : undefined}
          id={closing ? undefined : listId}
          data-nav={nav}
          aria-hidden={closing ? true : undefined}
          inert={closing}
          onPointerMove={(e) => {
            // Ignore the synthetic moves Chromium sends when content scrolls under a still pointer,
            // so wheel/keyboard scrolling cannot steal the keyboard highlight.
            const last = lastPointer.current
            lastPointer.current = { x: e.clientX, y: e.clientY }
            if (!last || (last.x === e.clientX && last.y === e.clientY)) return
            setNav('pointer')
            const item = (e.target as Element).closest?.('.gs-dd-item')
            if (!item || !e.currentTarget.contains(item)) return
            const index = [...e.currentTarget.querySelectorAll('.gs-dd-item')].indexOf(item)
            if (index >= 0 && !visible[index]?.disabled) setActive(index)
          }}
        >
          {searchPlaceholder && (
            <input
              ref={searchRef}
              className="gs-dd-search"
              type="text"
              value={query}
              placeholder={searchPlaceholder}
              aria-label={searchPlaceholder}
              aria-controls={open ? listId : undefined}
              aria-activedescendant={activeOption === null ? undefined : optionId(activeOption)}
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
                  role={closing ? undefined : 'option'}
                  tabIndex={-1}
                  disabled={o.disabled}
                  aria-selected={closing ? undefined : isSelected}
                  aria-label={o.label}
                  data-value={o.value}
                  title={o.label}
                  className={`gs-dd-item${isSelected ? ' selected' : ''}${i === active && !o.disabled ? ' active' : ''}`}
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
                    <span className="gs-dd-item-label">{o.render ?? o.label}</span>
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
