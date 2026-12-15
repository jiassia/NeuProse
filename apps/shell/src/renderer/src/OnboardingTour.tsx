import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { CSSProperties, ReactElement } from 'react'
import { createPortal } from 'react-dom'
import { ArrowRight, FolderOpen, Layers, ListChecks } from 'lucide-react'
import appIcon from './assets/app-icon.png'
import { useI18n } from './locale'
import { tOnboarding, type OnboardingKey } from './i18n/strings-onboarding'
import './onboarding.css'

/**
 * First-run product tour for the shell Home: a welcome card, then a spotlight that walks through the
 * real Home controls (anchored by `data-tour="…"`). Steps whose anchor is not on screen are dropped, so
 * the tour adapts to whatever layout Home is currently showing.
 */

export type TourResult = 'done' | 'skip' | 'configure'

type Side = 'top' | 'bottom' | 'left' | 'right'

interface StepDef {
  readonly id: string
  /** `data-tour` values, in priority order; the first one that is visible anchors the step. */
  readonly targets: readonly string[]
  readonly title: OnboardingKey
  readonly body: OnboardingKey
  readonly side: Side
  readonly action?: OnboardingKey
}

const STEPS: readonly StepDef[] = [
  { id: 'workspace', targets: ['workspace', 'workspace-open'], title: 'stepWorkspaceTitle', body: 'stepWorkspaceBody', side: 'bottom' },
  { id: 'composer', targets: ['composer'], title: 'stepComposerTitle', body: 'stepComposerBody', side: 'bottom' },
  { id: 'create', targets: ['create'], title: 'stepCreateTitle', body: 'stepCreateBody', side: 'top' },
  { id: 'library', targets: ['library'], title: 'stepLibraryTitle', body: 'stepLibraryBody', side: 'bottom' },
  { id: 'agent', targets: ['agent'], title: 'stepAgentTitle', body: 'stepAgentBody', side: 'bottom' },
  {
    id: 'settings',
    targets: ['settings'],
    title: 'stepSettingsTitle',
    body: 'stepSettingsBody',
    side: 'bottom',
    action: 'configureModel',
  },
]

const VALUES: ReadonlyArray<{ id: string; icon: ReactElement; title: OnboardingKey; body: OnboardingKey }> = [
  { id: 'workspace', icon: <FolderOpen size={18} strokeWidth={1.7} />, title: 'valueWorkspaceTitle', body: 'valueWorkspaceBody' },
  { id: 'formats', icon: <Layers size={18} strokeWidth={1.7} />, title: 'valueFormatsTitle', body: 'valueFormatsBody' },
  { id: 'review', icon: <ListChecks size={18} strokeWidth={1.7} />, title: 'valueReviewTitle', body: 'valueReviewBody' },
]

/** Viewport gap kept around the popover and the spotlight. */
const EDGE = 16
/** Distance between the spotlight and its popover. */
const GAP = 14

interface Box {
  x: number
  y: number
  w: number
  h: number
  r: number
}

interface Placement {
  x: number
  y: number
  side: Side
  arrow: number
}

function reducedMotion(): boolean {
  return window.matchMedia('(prefers-reduced-motion: reduce)').matches
}

function cssMs(name: string, fallback: number): number {
  const raw = getComputedStyle(document.documentElement).getPropertyValue(name).trim()
  const value = Number.parseFloat(raw)
  if (!Number.isFinite(value)) return fallback
  return raw.endsWith('ms') ? value : raw.endsWith('s') ? value * 1000 : value
}

/** Solves the CSS `cubic-bezier()` named by a motion token, so JS-driven motion matches CSS motion. */
function tokenEasing(name: string): (t: number) => number {
  const raw = getComputedStyle(document.documentElement).getPropertyValue(name).trim()
  const match = /cubic-bezier\(([^)]+)\)/.exec(raw)
  const nums = match?.[1]?.split(',').map((part) => Number.parseFloat(part))
  if (!nums || nums.length !== 4 || nums.some((n) => !Number.isFinite(n))) return (t) => t
  const [x1, y1, x2, y2] = nums as [number, number, number, number]
  const bez = (t: number, a: number, b: number) => 3 * a * t * (1 - t) ** 2 + 3 * b * t * t * (1 - t) + t ** 3
  return (x) => {
    if (x <= 0) return 0
    if (x >= 1) return 1
    let lo = 0
    let hi = 1
    let t = x
    for (let i = 0; i < 24; i++) {
      t = (lo + hi) / 2
      if (bez(t, x1, x2) < x) lo = t
      else hi = t
    }
    return bez(t, y1, y2)
  }
}

function isShown(el: HTMLElement): boolean {
  if (el.closest('[inert], [aria-hidden="true"]')) return false
  const rect = el.getBoundingClientRect()
  return rect.width > 0 && rect.height > 0
}

function findTarget(step: StepDef): HTMLElement | null {
  for (const name of step.targets) {
    const nodes = document.querySelectorAll<HTMLElement>(`[data-tour="${name}"]`)
    for (const node of nodes) if (isShown(node)) return node
  }
  return null
}

/** Spotlight box for a target: padded, concentric with the target's own corners, kept on screen. */
function measure(el: HTMLElement): Box {
  const rect = el.getBoundingClientRect()
  const pad = rect.height < 48 ? 6 : 10
  const vw = window.innerWidth
  const vh = window.innerHeight
  const x = Math.max(4, rect.left - pad)
  const y = Math.max(4, rect.top - pad)
  const w = Math.min(vw - 4, rect.right + pad) - x
  const h = Math.min(vh - 4, rect.bottom + pad) - y
  const own = Number.parseFloat(getComputedStyle(el).borderTopLeftRadius) || 0
  return { x, y, w, h, r: Math.min(own + pad, h / 2, w / 2) }
}

function lerpBox(a: Box, b: Box, t: number): Box {
  const mix = (p: number, q: number) => p + (q - p) * t
  return { x: mix(a.x, b.x), y: mix(a.y, b.y), w: mix(a.w, b.w), h: mix(a.h, b.h), r: mix(a.r, b.r) }
}

const OPPOSITE: Record<Side, Side> = { top: 'bottom', bottom: 'top', left: 'right', right: 'left' }

/** Puts the card next to the hole on the preferred side, flipping or sliding so it stays in the viewport. */
function placeCard(box: Box, w: number, h: number, preferred: Side): Placement {
  const vw = window.innerWidth
  const vh = window.innerHeight
  const clamp = (v: number, min: number, max: number) => Math.min(Math.max(v, min), Math.max(min, max))
  const cx = box.x + box.w / 2
  const cy = box.y + box.h / 2
  const fits: Record<Side, boolean> = {
    bottom: box.y + box.h + GAP + h <= vh - EDGE,
    top: box.y - GAP - h >= EDGE,
    right: box.x + box.w + GAP + w <= vw - EDGE,
    left: box.x - GAP - w >= EDGE,
  }
  const order: Side[] = [preferred, OPPOSITE[preferred], 'bottom', 'top', 'right', 'left']
  const space: Record<Side, number> = {
    bottom: vh - (box.y + box.h),
    top: box.y,
    right: vw - (box.x + box.w),
    left: box.x,
  }
  const side =
    order.find((s) => fits[s]) ??
    (Object.keys(space) as Side[]).reduce((best, s) => (space[s] > space[best] ? s : best), 'bottom')
  let x: number
  let y: number
  if (side === 'bottom' || side === 'top') {
    x = clamp(cx - w / 2, EDGE, vw - EDGE - w)
    y = side === 'bottom' ? box.y + box.h + GAP : box.y - GAP - h
    y = clamp(y, EDGE, vh - EDGE - h)
  } else {
    y = clamp(cy - h / 2, EDGE, vh - EDGE - h)
    x = side === 'right' ? box.x + box.w + GAP : box.x - GAP - w
    x = clamp(x, EDGE, vw - EDGE - w)
  }
  const along = side === 'bottom' || side === 'top' ? cx - x : cy - y
  const span = side === 'bottom' || side === 'top' ? w : h
  return { x, y, side, arrow: clamp(along, 24, span - 24) }
}

function applyPlacement(card: HTMLElement, p: Placement): void {
  card.style.left = `${Math.round(p.x)}px`
  card.style.top = `${Math.round(p.y)}px`
  card.dataset.side = p.side
  card.style.setProperty('--onb-arrow', `${Math.round(p.arrow)}px`)
}

const FOCUSABLE = 'button:not([disabled]), [href], input:not([disabled]), [tabindex]:not([tabindex="-1"])'

interface LeavingCard {
  step: StepDef
  index: number
  placement: Placement
}

export function OnboardingTour({
  onClose,
}: {
  onClose: (result: TourResult) => void
}) {
  const { lang } = useI18n()
  const tr = (key: OnboardingKey, params?: Record<string, string | number>) => tOnboarding(lang, key, params)
  const [phase, setPhase] = useState<'welcome' | 'steps'>('welcome')
  const [steps, setSteps] = useState<readonly StepDef[]>([])
  const [index, setIndex] = useState(0)
  const [closing, setClosing] = useState(false)
  const [leaving, setLeaving] = useState<LeavingCard | null>(null)
  const [welcomeExit, setWelcomeExit] = useState(false)

  const welcomeRef = useRef<HTMLDivElement>(null)
  const spotRef = useRef<HTMLDivElement>(null)
  const cardRef = useRef<HTMLDivElement>(null)
  const targetRef = useRef<HTMLElement | null>(null)
  const spotBox = useRef<Box | null>(null)
  const placement = useRef<Placement | null>(null)
  const tween = useRef<{ from: Box; start: number; duration: number; ease: (t: number) => number } | null>(null)
  const frameId = useRef(0)
  const closingRef = useRef(false)
  const onCloseRef = useRef(onClose)
  onCloseRef.current = onClose
  const returnFocus = useRef<HTMLElement | null>(
    document.activeElement instanceof HTMLElement ? document.activeElement : null,
  )

  const step = phase === 'steps' ? steps[index] : undefined

  /* --------------------------------------------------------------------------------------------- */
  /* Geometry: the spotlight follows its target every frame while moving, on demand otherwise.     */
  /* --------------------------------------------------------------------------------------------- */
  const frame = useCallback(() => {
    frameId.current = 0
    const el = targetRef.current
    const spot = spotRef.current
    if (!el || !spot || !el.isConnected) return
    const live = measure(el)
    let box = live
    const tw = tween.current
    if (tw) {
      const t = tw.duration > 0 ? Math.min(1, (performance.now() - tw.start) / tw.duration) : 1
      box = lerpBox(tw.from, live, tw.ease(t))
      if (t >= 1) tween.current = null
    }
    spotBox.current = box
    spot.style.transform = `translate3d(${box.x}px, ${box.y}px, 0)`
    spot.style.width = `${box.w}px`
    spot.style.height = `${box.h}px`
    spot.style.setProperty('--onb-r', `${box.r}px`)
    const card = cardRef.current
    if (card) {
      const next = placeCard(live, card.offsetWidth, card.offsetHeight, (card.dataset.prefer as Side) || 'bottom')
      placement.current = next
      applyPlacement(card, next)
    }
    if (tween.current) frameId.current = requestAnimationFrame(frame)
  }, [])

  const schedule = useCallback(() => {
    if (!frameId.current) frameId.current = requestAnimationFrame(frame)
  }, [frame])

  useEffect(() => {
    if (phase !== 'steps') return
    window.addEventListener('resize', schedule)
    window.addEventListener('scroll', schedule, true)
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(schedule)
    observer?.observe(document.body)
    if (targetRef.current) observer?.observe(targetRef.current)
    return () => {
      window.removeEventListener('resize', schedule)
      window.removeEventListener('scroll', schedule, true)
      observer?.disconnect()
    }
  }, [phase, index, schedule])

  useEffect(() => () => cancelAnimationFrame(frameId.current), [])

  // Anchor the current step: drop it if its target vanished, bring the target on screen, start the glide.
  useLayoutEffect(() => {
    if (phase !== 'steps' || !step) return
    const el = findTarget(step)
    if (!el) {
      setSteps((prev) => prev.filter((s) => s.id !== step.id))
      setIndex((i) => Math.max(0, Math.min(i, steps.length - 2)))
      return
    }
    targetRef.current = el
    const reduce = reducedMotion()
    const rect = el.getBoundingClientRect()
    if (rect.top < 72 || rect.bottom > window.innerHeight - 24) {
      el.scrollIntoView({ block: 'center', inline: 'nearest', behavior: reduce ? 'auto' : 'smooth' })
    }
    const from = spotBox.current ?? measure(el)
    tween.current = {
      from,
      start: performance.now(),
      duration: reduce ? 0 : cssMs('--as-motion-sheet', 280),
      ease: tokenEasing('--as-spring-sheet'),
    }
    if (reduce) spotRef.current?.animate([{ opacity: 0 }, { opacity: 1 }], { duration: cssMs('--as-motion-fast', 60) })
    cancelAnimationFrame(frameId.current)
    frameId.current = 0
    frame()
  }, [phase, step, steps.length, frame])

  /* --------------------------------------------------------------------------------------------- */
  /* Flow                                                                                          */
  /* --------------------------------------------------------------------------------------------- */
  const finish = useCallback((result: TourResult) => {
    if (closingRef.current) return
    closingRef.current = true
    setClosing(true)
    const exit = cssMs('--as-motion-exit', 160)
    window.setTimeout(() => {
      if (result !== 'configure') returnFocus.current?.focus({ preventScroll: true })
      onCloseRef.current(result)
    }, exit)
  }, [])

  const start = () => {
    const available = STEPS.filter((s) => findTarget(s) !== null)
    if (available.length === 0) {
      finish('done')
      return
    }
    const card = welcomeRef.current?.getBoundingClientRect()
    if (card) {
      spotBox.current = {
        x: card.left,
        y: card.top,
        w: card.width,
        h: card.height,
        r: cssMs('--as-radius-hero', 32),
      }
    }
    setSteps(available)
    setIndex(0)
    setWelcomeExit(true)
    setPhase('steps')
  }

  const go = (delta: number) => {
    if (phase !== 'steps') return
    const next = index + delta
    if (next < 0) return
    if (next >= steps.length) {
      finish('done')
      return
    }
    const current = steps[index]
    if (current && placement.current) {
      setLeaving({ step: current, index, placement: placement.current })
    }
    setIndex(next)
  }

  // Once the step list collapses to nothing (every target vanished) the tour has nothing left to show.
  useEffect(() => {
    if (phase === 'steps' && steps.length === 0) finish('done')
  }, [phase, steps.length, finish])

  useEffect(() => {
    if (!welcomeExit) return
    const id = window.setTimeout(() => setWelcomeExit(false), cssMs('--as-motion-exit', 160))
    return () => window.clearTimeout(id)
  }, [welcomeExit])

  useEffect(() => {
    if (!leaving) return
    const id = window.setTimeout(() => setLeaving(null), cssMs('--as-motion-exit', 160))
    return () => window.clearTimeout(id)
  }, [leaving])

  // Focus the primary action of whichever card is showing.
  useEffect(() => {
    if (closing) return
    const host = phase === 'welcome' ? welcomeRef.current : cardRef.current
    const primary = host?.querySelector<HTMLElement>('[data-primary]')
    // No ring on programmatic focus; keyboard users get it as soon as they press Tab.
    primary?.focus({ preventScroll: true, focusVisible: false } as FocusOptions)
  }, [phase, index, closing])

  // The tour is modal: keys never reach Home while it is open.
  const keyState = useRef({ phase, index, total: steps.length })
  keyState.current = { phase, index, total: steps.length }
  const actions = useRef({ start, go, finish })
  actions.current = { start, go, finish }
  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      const { phase: p } = keyState.current
      const host = p === 'welcome' ? welcomeRef.current : cardRef.current
      event.stopPropagation()
      if (event.key === 'Escape') {
        event.preventDefault()
        actions.current.finish('skip')
        return
      }
      if (event.key === 'ArrowRight' || event.key === 'ArrowLeft') {
        if (event.altKey || event.ctrlKey || event.metaKey) return
        event.preventDefault()
        const rtl = document.documentElement.dir === 'rtl'
        const forward = (event.key === 'ArrowRight') !== rtl
        if (p === 'welcome') {
          if (forward) actions.current.start()
        } else {
          actions.current.go(forward ? 1 : -1)
        }
        return
      }
      if (event.key === 'Tab' && host) {
        const items = [...host.querySelectorAll<HTMLElement>(FOCUSABLE)]
        if (items.length === 0) return
        const first = items[0]!
        const last = items[items.length - 1]!
        const active = document.activeElement
        if (!host.contains(active)) {
          event.preventDefault()
          first.focus()
        } else if (event.shiftKey && active === first) {
          event.preventDefault()
          last.focus()
        } else if (!event.shiftKey && active === last) {
          event.preventDefault()
          first.focus()
        }
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])

  /* --------------------------------------------------------------------------------------------- */
  /* Render                                                                                        */
  /* --------------------------------------------------------------------------------------------- */
  const total = steps.length

  const renderCard = (def: StepDef, at: number, live: boolean) => {
    const isLast = at === total - 1
    const ids = live ? { title: 'onb-step-title', body: 'onb-step-body' } : null
    return (
      <div
        key={live ? `card-${def.id}` : `leaving-${def.id}`}
        ref={live ? cardRef : undefined}
        className={`onb-card${live ? '' : ' is-leaving'}`}
        data-prefer={def.side}
        data-testid={live ? 'onboarding-step' : undefined}
        data-step={def.id}
        role={live ? 'dialog' : undefined}
        aria-modal={live ? true : undefined}
        aria-labelledby={ids?.title}
        aria-describedby={ids?.body}
        aria-hidden={live ? undefined : true}
        inert={live ? undefined : true}
        style={
          live
            ? undefined
            : ({
                left: `${Math.round(leaving?.placement.x ?? 0)}px`,
                top: `${Math.round(leaving?.placement.y ?? 0)}px`,
                '--onb-arrow': `${Math.round(leaving?.placement.arrow ?? 0)}px`,
              } as CSSProperties)
        }
        {...(live ? {} : { 'data-side': leaving?.placement.side })}
      >
        <span className="onb-card-arrow" aria-hidden="true" />
        <div className="onb-card-head">
          <span className="onb-count" aria-live={live ? 'polite' : undefined} aria-atomic="true">
            <span aria-hidden="true">{tr('counter', { n: at + 1, total })}</span>
            <span className="onb-sr">{tr('counterAria', { n: at + 1, total })}</span>
          </span>
          <button type="button" className="onb-skip" onClick={() => finish('skip')}>
            {tr('skip')}
          </button>
        </div>
        <h2 id={ids?.title} className="onb-card-title">
          {tr(def.title)}
        </h2>
        <p id={ids?.body} className="onb-card-body">
          {tr(def.body)}
        </p>
        {def.action && (
          <button
            type="button"
            className="onb-card-action"
            data-testid={live ? 'onboarding-configure-model' : undefined}
            onClick={() => finish('configure')}
          >
            {tr(def.action)}
            <ArrowRight size={14} strokeWidth={2} aria-hidden="true" />
          </button>
        )}
        <div className="onb-card-foot">
          <span className="onb-dots" aria-hidden="true">
            {steps.map((s, i) => (
              <span key={s.id} className={`onb-dot${i === at ? ' is-active' : i < at ? ' is-done' : ''}`} />
            ))}
          </span>
          <span className="onb-card-buttons">
            {at > 0 && (
              <button type="button" className="as-v2-btn as-v2-btn--sm onb-btn" onClick={() => go(-1)}>
                {tr('prev')}
              </button>
            )}
            <button
              type="button"
              className="as-v2-btn as-v2-btn--sm is-primary onb-btn"
              data-primary=""
              data-testid={live ? 'onboarding-next' : undefined}
              onClick={() => go(1)}
            >
              {isLast ? tr('done') : tr('next')}
            </button>
          </span>
        </div>
      </div>
    )
  }

  return createPortal(
    <div
      className={`onb-root is-${phase}${closing ? ' is-closing' : ''}`}
      data-testid="onboarding-tour"
      onPointerDown={(event) => {
        // Clicks on the dimmed backdrop must not pull focus out of the card.
        if (!(event.target as Element).closest('.onb-card, .onb-welcome')) event.preventDefault()
      }}
    >
      <div className="onb-veil" aria-hidden="true" />
      <div ref={spotRef} className="onb-spot" aria-hidden="true" />

      {(phase === 'welcome' || welcomeExit) && (
        <div
          ref={welcomeRef}
          className={`onb-welcome${phase === 'welcome' ? '' : ' is-leaving'}`}
          role={phase === 'welcome' ? 'dialog' : undefined}
          aria-modal={phase === 'welcome' ? true : undefined}
          aria-hidden={phase === 'welcome' ? undefined : true}
          inert={phase === 'welcome' ? undefined : true}
          aria-labelledby="onb-welcome-title"
          aria-describedby="onb-welcome-sub"
          data-testid="onboarding-welcome"
        >
          <div className="onb-welcome-glow" aria-hidden="true" />
          <img className="onb-welcome-icon" src={appIcon} alt="" />
          <h1 id="onb-welcome-title" className="onb-welcome-title">
            {tr('welcomeTitle')}
          </h1>
          <p id="onb-welcome-sub" className="onb-welcome-sub">
            {tr('welcomeSubtitle')}
          </p>
          <ul className="onb-values">
            {VALUES.map((item, i) => (
              <li key={item.id} className="onb-value" style={{ '--onb-i': i } as CSSProperties}>
                <span className="onb-value-icon" aria-hidden="true">
                  {item.icon}
                </span>
                <span className="onb-value-text">
                  <span className="onb-value-title">{tr(item.title)}</span>
                  <span className="onb-value-body">{tr(item.body)}</span>
                </span>
              </li>
            ))}
          </ul>
          <div className="onb-welcome-foot">
            <span className="onb-hint" aria-hidden="true">
              {tr('keyHint')}
            </span>
            <button
              type="button"
              className="as-v2-btn onb-btn"
              data-testid="onboarding-skip"
              onClick={() => finish('skip')}
            >
              {tr('skip')}
            </button>
            <button
              type="button"
              className="as-v2-btn is-primary onb-btn"
              data-primary=""
              data-testid="onboarding-start"
              onClick={start}
            >
              {tr('start')}
            </button>
          </div>
        </div>
      )}

      {phase === 'steps' && leaving && renderCard(leaving.step, leaving.index, false)}
      {phase === 'steps' && step && renderCard(step, index, true)}
    </div>,
    document.body,
  )
}
