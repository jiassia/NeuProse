import { useLayoutEffect, useRef, useState } from 'react'
import type { CSSProperties, KeyboardEvent as ReactKeyboardEvent, ReactNode } from 'react'
import { createPortal } from 'react-dom';
import {
  ArrowRight,
  ArrowUp,
  ChevronDown,
  Clock,
  FileCode2,
  FileSearch2,
  FileText,
  Folder,
  FolderOpen,
  FolderPlus,
  GitCompareArrows,
  ListTree,
  Presentation,
  ShieldAlert,
  Sigma,
  Sparkles,
  Star,
  Table2,
  TriangleAlert,
} from 'lucide-react'
import type { Lang } from '@neuprose/i18n'
import { MenuPopover, type MenuEntry } from '@neuprose/ui'
import { usePromptPrediction } from '@neuprose/ui/inline-completion'
import type { HomeModule } from './file-badge'
import type { HomeAgentScope, HomeWorkspace } from './home-agent-scope'
import { tHome, type HomeStudioKey } from './i18n/strings-home-studio'

/**
 * Compact location line for a folder: the immediate parent first (what tells two "论文" folders apart),
 * then the drive. "D:\写作\甲方\年度调研" → "甲方 · D: / … / 写作". Ellipsis falls on the least useful end.
 */
export function shortParent(directory: string): string {
  const parts = directory.replace(/[\\/]+$/, '').split(/[\\/]+/).filter(Boolean)
  parts.pop()
  if (parts.length === 0) return directory
  const parent = parts[parts.length - 1]!
  const rest = parts.slice(0, -1)
  if (rest.length === 0) return parent
  const drive = /^[A-Za-z]:$/.test(rest[0]!) ? rest[0]!.toUpperCase() : rest[0]!
  const context = rest.length === 1 ? drive : `${drive} / … / ${rest[rest.length - 1]}`
  return `${parent} · ${rest.length === 2 ? `${drive} / ${rest[1]}` : context}`
}

/** Caps a folder name for inline copy (placeholders, menus) so long names never wrap the layout. */
export function clipName(name: string, max = 18): string {
  const chars = [...name]
  return chars.length > max ? `${chars.slice(0, max - 1).join('')}…` : name
}

function prefersReducedMotion(): boolean {
  return typeof window !== 'undefined' && window.matchMedia('(prefers-reduced-motion: reduce)').matches
}

/* ------------------------------------------------------------------------------------------------ */
/* Workspace switcher (top bar)                                                                      */
/* ------------------------------------------------------------------------------------------------ */

export interface WorkspaceMenuProps {
  lang: Lang
  scope: HomeAgentScope
  onOpenFolder: () => void
  onSelect: (workspace: HomeWorkspace) => void
  onRelink: (workspace: HomeWorkspace) => void
  onLeave: () => void
  onImport: () => void
}

export function workspaceMenuItems({
  lang,
  scope,
  onOpenFolder,
  onSelect,
  onRelink,
  onLeave,
  onImport,
}: WorkspaceMenuProps): MenuEntry[] {
  const current = scope.current
  return [
    ...(current?.unavailable
      ? ([
          {
            id: 'relink-current',
            label: `${tHome(lang, 'relink')} · ${current.title}`,
            icon: 'warning',
            onSelect: () => onRelink(current),
          },
          { type: 'separator', id: 'sep-0' },
        ] as MenuEntry[])
      : []),
    ...(scope.workspaces.length
      ? ([
          { type: 'header', id: 'recent', label: tHome(lang, 'menuRecentWs') },
          ...scope.workspaces.map(
            (ws): MenuEntry => ({
              id: `ws:${ws.id}`,
              label: ws.title,
              hint: ws.unavailable ? tHome(lang, 'wsUnavailable') : shortParent(ws.directory),
              icon: ws.unavailable ? 'warning' : 'folder',
              checked: current?.id === ws.id,
              onSelect: () => (ws.unavailable ? onRelink(ws) : onSelect(ws)),
            }),
          ),
          { type: 'separator', id: 'sep-1' },
        ] as MenuEntry[])
      : []),
    { id: 'open', label: tHome(lang, 'menuOpenFolder'), icon: 'folder-open', onSelect: onOpenFolder },
    { id: 'import', label: tHome(lang, 'menuImport'), icon: 'upload', onSelect: onImport },
    ...(current
      ? ([
          { type: 'separator', id: 'sep-2' },
          { id: 'leave', label: tHome(lang, 'menuLeave'), icon: 'arrow-left', onSelect: onLeave },
        ] as MenuEntry[])
      : []),
  ]
}

export function WorkspaceSwitcher(props: WorkspaceMenuProps & { pending?: boolean }) {
  const { lang, scope, onOpenFolder, pending = false } = props
  const [anchor, setAnchor] = useState<HTMLElement | null>(null)
  const current = scope.current
  const items = workspaceMenuItems(props)
  return (
    <div className={`studio-ws-switcher${current ? ' has-workspace' : ''}`} data-tour="workspace">
      <button
        type="button"
        className={`studio-ws-trigger${anchor ? ' is-open' : ''}${current?.unavailable ? ' is-unavailable' : ''}${pending ? ' is-pending' : ''}`}
        aria-haspopup="menu"
        aria-expanded={anchor !== null}
        aria-busy={pending || undefined}
        aria-label={`${tHome(lang, 'switcherAria')}: ${current ? current.title : tHome(lang, 'switcherNone')}`}
        title={current?.directory}
        data-testid="home-workspace-switcher"
        onClick={(event) => setAnchor(anchor ? null : event.currentTarget)}
      >
        <span className="studio-ws-glyph" aria-hidden="true">
          {current?.unavailable ? (
            <TriangleAlert size={15} strokeWidth={1.75} />
          ) : current ? (
            <FolderOpen size={15} strokeWidth={1.75} />
          ) : (
            <Folder size={15} strokeWidth={1.75} />
          )}
        </span>
        <span key={current?.id ?? 'none'} className="studio-ws-name">
          {current ? current.title : tHome(lang, 'switcherNone')}
        </span>
        <ChevronDown className="studio-ws-chevron" size={14} strokeWidth={1.75} aria-hidden="true" />
      </button>
      <span className="studio-ws-divider" aria-hidden="true" />
      <button
        type="button"
        className="studio-ws-add"
        data-testid="open-project-folder"
        aria-label={tHome(lang, 'openFolder')}
        data-tip={tHome(lang, 'openFolder')}
        onClick={onOpenFolder}
      >
        <FolderPlus size={15} strokeWidth={1.75} aria-hidden="true" />
      </button>
      {createPortal(
        <MenuPopover
          open={anchor !== null}
          anchorEl={anchor}
          align="start"
          ariaLabel={tHome(lang, 'switcherAria')}
          className="studio-ws-menu"
          items={items}
          onClose={() => setAnchor(null)}
        />,
        document.body,
      )}
    </div>
  )
}

/* ------------------------------------------------------------------------------------------------ */
/* Composer                                                                                          */
/* ------------------------------------------------------------------------------------------------ */

const STARTERS: ReadonlyArray<{ id: string; icon: ReactNode; label: HomeStudioKey; prompt: HomeStudioKey }> = [
  { id: 'synth', icon: <Sparkles size={13} strokeWidth={1.75} />, label: 'starterSynth', prompt: 'starterSynthPrompt' },
  { id: 'outline', icon: <ListTree size={13} strokeWidth={1.75} />, label: 'starterOutline', prompt: 'starterOutlinePrompt' },
  { id: 'compare', icon: <GitCompareArrows size={13} strokeWidth={1.75} />, label: 'starterCompare', prompt: 'starterComparePrompt' },
  { id: 'risk', icon: <ShieldAlert size={13} strokeWidth={1.75} />, label: 'starterRisk', prompt: 'starterRiskPrompt' },
]

const COMPOSER_MAX_HEIGHT = 168

export function StudioComposer({
  lang,
  scope,
  starredCount,
  disabled,
  scopeMenuOpen = false,
  onSubmit,
  onScopeClick,
}: {
  lang: Lang
  scope: HomeAgentScope
  starredCount: number | null
  disabled?: boolean
  scopeMenuOpen?: boolean
  onSubmit: (text: string, source: HTMLTextAreaElement) => void
  onScopeClick: (anchor: HTMLElement) => void
}) {
  const [text, setText] = useState('')
  const [focused, setFocused] = useState(false)
  const areaRef = useRef<HTMLTextAreaElement>(null)
  const composing = useRef(false)
  const workspace = scope.current
  const offline = workspace?.unavailable === true
  usePromptPrediction({
    ref: areaRef,
    blocked: !!disabled || offline || scopeMenuOpen,
    scopeKey: `home:${workspace?.directory ?? ''}`,
  })
  const scopeText = workspace
    ? offline
      ? `${workspace.title} · ${tHome(lang, 'wsUnavailable')}`
      : tHome(lang, 'scopeWorkspace', { name: workspace.title })
    : starredCount
      ? tHome(lang, 'scopeStarred', { n: starredCount })
      : tHome(lang, 'scopeStarredEmpty')
  const placeholder = workspace
    ? offline
      ? `${clipName(workspace.title)} · ${tHome(lang, 'wsUnavailable')} · ${tHome(lang, 'relink')}`
      : tHome(lang, 'composerPlaceholderIn', { name: clipName(workspace.title) })
    : tHome(lang, 'composerPlaceholder')
  // A folder that cannot be reached cannot receive work; the scope chip leads to relinking instead.
  const canSend = text.trim().length > 0 && !disabled && !offline

  useLayoutEffect(() => {
    const area = areaRef.current
    if (!area) return
    area.style.height = 'auto'
    area.style.height = `${Math.min(COMPOSER_MAX_HEIGHT, area.scrollHeight)}px`
  }, [text])

  const submit = () => {
    const area = areaRef.current
    if (!canSend || !area) return
    onSubmit(text.trim(), area)
    setText('')
  }

  const onKeyDown = (event: ReactKeyboardEvent<HTMLTextAreaElement>) => {
    // IME composition owns Enter until it commits (also covers Safari's keyCode 229 ordering).
    if (composing.current || event.nativeEvent.isComposing || event.keyCode === 229) return
    // Alt+Enter may be the suggestion accept key; an accepted suggestion is already defaultPrevented.
    if (event.key === 'Enter' && !event.shiftKey && !event.altKey && !event.defaultPrevented) {
      event.preventDefault()
      submit()
    }
  }

  const applyStarter = (prompt: string) => {
    setText(prompt)
    requestAnimationFrame(() => {
      const area = areaRef.current
      if (!area) return
      area.focus()
      area.setSelectionRange(area.value.length, area.value.length)
    })
  }

  return (
    <div className="studio-composer-wrap">
      <form
        className={`studio-composer${focused ? ' is-focused' : ''}${canSend ? ' can-send' : ''}`}
        data-testid="home-composer"
        data-tour="composer"
        onSubmit={(event) => {
          event.preventDefault()
          submit()
        }}
      >
        <textarea
          ref={areaRef}
          className="studio-composer-input"
          rows={2}
          value={text}
          placeholder={placeholder}
          aria-label={tHome(lang, 'composerLabel')}
          onChange={(event) => setText(event.target.value)}
          onKeyDown={onKeyDown}
          onCompositionStart={() => {
            composing.current = true
          }}
          onCompositionEnd={() => {
            composing.current = false
          }}
          onFocus={() => setFocused(true)}
          onBlur={() => setFocused(false)}
        />
        <div className="studio-composer-bar">
          <button
            type="button"
            className={`studio-scope-chip${workspace ? ' is-workspace' : ''}${offline ? ' is-unavailable' : ''}`}
            title={workspace?.directory}
            aria-haspopup="menu"
            aria-expanded={scopeMenuOpen}
            onClick={(event) => onScopeClick(event.currentTarget)}
          >
            <span className="studio-scope-dot" aria-hidden="true" />
            <span className="studio-scope-prefix">{tHome(lang, 'scopeLabel')}</span>
            <span key={scopeText} className="studio-scope-text">
              {scopeText}
            </span>
            <ChevronDown size={13} strokeWidth={1.75} aria-hidden="true" />
          </button>
          {!offline && (
            <span className="studio-composer-hint" aria-hidden="true">
              {tHome(lang, 'sendHint')}
            </span>
          )}
          <button
            type="submit"
            className="studio-send"
            disabled={!canSend}
            aria-label={tHome(lang, 'send')}
            data-tip={tHome(lang, 'send')}
          >
            <ArrowUp size={16} strokeWidth={2} aria-hidden="true" />
          </button>
        </div>
      </form>
      <div className="studio-starters" role="group" aria-label={tHome(lang, 'startersLabel')}>
        {STARTERS.map((item, index) => (
          <button
            type="button"
            key={item.id}
            className="studio-starter"
            style={{ '--studio-i': index } as CSSProperties}
            onClick={() => applyStarter(tHome(lang, item.prompt))}
          >
            <span className="studio-starter-icon" aria-hidden="true">
              {item.icon}
            </span>
            {tHome(lang, item.label)}
          </button>
        ))}
      </div>
    </div>
  )
}

/* ------------------------------------------------------------------------------------------------ */
/* Workspace shelf                                                                                   */
/* ------------------------------------------------------------------------------------------------ */

export function WorkspaceShelf({
  lang,
  scope,
  pendingId,
  onOpenFolder,
  onSelect,
  onRelink,
}: {
  lang: Lang
  scope: HomeAgentScope
  pendingId?: string | null
  onOpenFolder: () => void
  onSelect: (workspace: HomeWorkspace) => void
  onRelink: (workspace: HomeWorkspace) => void
}) {
  const current = scope.current
  const ordered = [
    ...(current ? scope.workspaces.filter((ws) => ws.id === current.id) : []),
    ...scope.workspaces.filter((ws) => ws.id !== current?.id),
  ].slice(0, 5)
  return (
    <section className="studio-section studio-shelf" aria-labelledby="studio-shelf-title">
      <header className="studio-section-head">
        <h2 id="studio-shelf-title" className="studio-section-title">
          {tHome(lang, 'secWorkspaces')}
        </h2>
        {ordered.length === 0 && <p className="studio-section-note">{tHome(lang, 'noWorkspaces')}</p>}
      </header>
      <div className="studio-shelf-grid">
        {ordered.map((ws, index) => (
          <button
            type="button"
            key={ws.id}
            className={`studio-ws-card${current?.id === ws.id ? ' is-current' : ''}${ws.unavailable ? ' is-unavailable' : ''}${pendingId === ws.id ? ' is-pending' : ''}`}
            style={{ '--studio-i': index } as CSSProperties}
            title={ws.directory}
            aria-busy={pendingId === ws.id || undefined}
            data-testid="home-workspace-card"
            onClick={(event) => {
              if (pendingId) return
              if (ws.unavailable) {
                onRelink(ws)
                return
              }
              // Exactly one element may carry a view-transition name: hand it to the clicked card.
              const card = event.currentTarget
              card.parentElement
                ?.querySelectorAll<HTMLElement>('.studio-ws-card-name')
                .forEach((node) => node.style.removeProperty('view-transition-name'))
              card.querySelector<HTMLElement>('.studio-ws-card-name')
                ?.style.setProperty('view-transition-name', WS_TITLE_TRANSITION)
              onSelect(ws)
            }}
          >
            <span className="studio-ws-card-glyph" aria-hidden="true">
              <Folder className="is-closed" size={18} strokeWidth={1.6} />
              <FolderOpen className="is-open" size={18} strokeWidth={1.6} />
            </span>
            <span className="studio-ws-card-body">
              <span
                className="studio-ws-card-name"
                style={current?.id === ws.id ? ({ viewTransitionName: WS_TITLE_TRANSITION } as CSSProperties) : undefined}
              >
                {ws.title}
              </span>
              <span className="studio-ws-card-path">
                {ws.unavailable && <TriangleAlert size={12} strokeWidth={1.75} aria-hidden="true" />}
                <span className="studio-ws-card-path-text">
                  {ws.unavailable ? tHome(lang, 'wsUnavailable') : shortParent(ws.directory)}
                </span>
              </span>
            </span>
            <span className="studio-ws-card-meta">
              {ws.unavailable ? (
                <span className="studio-ws-card-action">{tHome(lang, 'relink')}</span>
              ) : current?.id === ws.id ? (
                <span className="studio-ws-badge">{tHome(lang, 'wsCurrent')}</span>
              ) : (
                <ArrowRight className="studio-ws-card-arrow" size={15} strokeWidth={1.75} aria-hidden="true" />
              )}
            </span>
          </button>
        ))}
        <button
          type="button"
          className="studio-ws-card is-open-card"
          data-tour="workspace-open"
          style={{ '--studio-i': ordered.length } as CSSProperties}
          onClick={onOpenFolder}
        >
          <span className="studio-ws-card-glyph" aria-hidden="true">
            <FolderPlus size={18} strokeWidth={1.6} />
          </span>
          <span className="studio-ws-card-body">
            <span className="studio-ws-card-name">{tHome(lang, 'openFolder')}</span>
            <span className="studio-ws-card-path">{tHome(lang, 'openFolderHint')}</span>
          </span>
        </button>
      </div>
    </section>
  )
}

/* ------------------------------------------------------------------------------------------------ */
/* Create tiles                                                                                      */
/* ------------------------------------------------------------------------------------------------ */

export interface CreateItem {
  readonly ext: string
  readonly moduleId: HomeModule
  readonly title: string
  readonly sub: string
  readonly action: () => Promise<unknown>
}

const GLYPHS: Record<HomeModule, (size: number) => ReactNode> = {
  docs: (size) => <FileText size={size} strokeWidth={1.7} />,
  slides: (size) => <Presentation size={size} strokeWidth={1.7} />,
  sheets: (size) => <Table2 size={size} strokeWidth={1.7} />,
  markdown: (size) => <FileCode2 size={size} strokeWidth={1.7} />,
  latex: (size) => <Sigma size={size} strokeWidth={1.7} />,
  pdf: (size) => <FileSearch2 size={size} strokeWidth={1.7} />,
}

export function CreateTiles({
  lang,
  items,
  disabled,
}: {
  lang: Lang
  items: readonly CreateItem[]
  disabled?: boolean
}) {
  return (
    <section className="studio-section studio-create" aria-labelledby="studio-create-title" data-tour="create">
      <header className="studio-section-head">
        <h2 id="studio-create-title" className="studio-section-title">
          {tHome(lang, 'secCreate')}
        </h2>
      </header>
      <div className="quick-cards studio-create-grid">
        {items.map((item, index) => (
          <button
            type="button"
            key={item.ext}
            className="quick-card studio-create-tile"
            data-module={item.moduleId}
            style={{ '--studio-i': index } as CSSProperties}
            disabled={disabled}
            onClick={() => void item.action()}
          >
            <span className="studio-bento-emblem studio-create-emblem" data-module={item.moduleId}>
              {GLYPHS[item.moduleId](18)}
            </span>
            <span className="quick-title">{item.title}</span>
            <span className="studio-create-ext">{item.sub}</span>
          </button>
        ))}
      </div>
    </section>
  )
}

/* ------------------------------------------------------------------------------------------------ */
/* Library tabs (Recent / Starred)                                                                   */
/* ------------------------------------------------------------------------------------------------ */

export function LibraryTabs({
  view,
  labels,
  counts,
  onChange,
}: {
  view: 'recent' | 'starred'
  labels: { recent: string; starred: string; aria: string }
  counts: { recent: number; starred: number }
  onChange: (next: 'recent' | 'starred') => void
}) {
  const ref = useRef<HTMLDivElement>(null)
  useLayoutEffect(() => {
    const host = ref.current
    if (!host) return
    const measure = () => {
      const active = host.querySelector<HTMLElement>('.nav-item.active')
      if (!active || active.offsetWidth === 0) {
        delete host.dataset.indicatorReady
        return
      }
      host.style.setProperty('--seg-x', `${active.offsetLeft}px`)
      host.style.setProperty('--seg-w', `${active.offsetWidth}px`)
      host.dataset.indicatorReady = 'true'
    }
    measure()
    if (typeof ResizeObserver === 'undefined') return
    const observer = new ResizeObserver(measure)
    observer.observe(host)
    host.querySelectorAll('.nav-item').forEach((item) => observer.observe(item))
    return () => observer.disconnect()
  }, [view, labels.recent, labels.starred, counts.recent, counts.starred])
  const keys = ['recent', 'starred'] as const
  const onKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>) => {
    const step = event.key === 'ArrowRight' ? 1 : event.key === 'ArrowLeft' ? -1 : 0
    if (!step && event.key !== 'Home' && event.key !== 'End') return
    event.preventDefault()
    const rtl = getComputedStyle(event.currentTarget).direction === 'rtl'
    const index = keys.indexOf(view)
    const next =
      event.key === 'Home' ? 0 : event.key === 'End' ? keys.length - 1 : (index + (rtl ? -step : step) + keys.length) % keys.length
    onChange(keys[next]!)
    requestAnimationFrame(() => ref.current?.querySelectorAll<HTMLElement>('.nav-item')[next]?.focus())
  }
  return (
    <div ref={ref} className="studio-lib-tabs" role="tablist" aria-label={labels.aria} data-tour="library" onKeyDown={onKeyDown}>
      <span className="studio-lib-indicator" aria-hidden="true" />
      {(['recent', 'starred'] as const).map((key) => (
        <button
          type="button"
          role="tab"
          key={key}
          aria-selected={view === key}
          tabIndex={view === key ? 0 : -1}
          className={`nav-item${view === key ? ' active' : ''}`}
          onClick={() => onChange(key)}
        >
          {key === 'recent' ? (
            <Clock size={14} strokeWidth={1.75} aria-hidden="true" />
          ) : (
            <Star size={14} strokeWidth={1.75} aria-hidden="true" />
          )}
          <span className="nav-label">{key === 'recent' ? labels.recent : labels.starred}</span>
          <span className="nav-count">{counts[key]}</span>
        </button>
      ))}
    </div>
  )
}

/* ------------------------------------------------------------------------------------------------ */
/* Motion helpers                                                                                    */
/* ------------------------------------------------------------------------------------------------ */

function cssTime(name: string, fallback: number): number {
  const raw = getComputedStyle(document.documentElement).getPropertyValue(name).trim()
  const value = Number.parseFloat(raw)
  if (!Number.isFinite(value)) return fallback
  return raw.endsWith('s') && !raw.endsWith('ms') ? value * 1000 : value
}

let activeFlight: Animation | null = null

/**
 * Draws the submitted prompt travelling from the Home composer into the Agent panel composer, so the
 * hand-off is visible. Purely decorative: the real prompt is delivered through the runtime regardless.
 */
export function flyPrompt(
  text: string,
  from: DOMRect,
  resolveTarget: () => DOMRect | null,
  onLand: () => void,
): void {
  // Delivery must never depend on the animation: it runs exactly once, on touchdown or on any bail-out.
  let delivered = false
  const land = () => {
    if (delivered) return
    delivered = true
    onLand()
  }
  if (prefersReducedMotion() || typeof document === 'undefined') {
    land()
    return
  }
  activeFlight?.cancel()
  const ghost = document.createElement('div')
  ghost.className = 'studio-prompt-flight'
  ghost.setAttribute('aria-hidden', 'true')
  ghost.textContent = text
  ghost.style.left = `${from.left}px`
  ghost.style.top = `${from.top}px`
  ghost.style.width = `${from.width}px`
  document.body.appendChild(ghost)
  const duration = cssTime('--as-motion-sheet', 280) + cssTime('--as-motion-fast', 140)
  const easing = getComputedStyle(document.documentElement).getPropertyValue('--as-spring-sheet').trim() || 'ease-out'
  // Wait two frames so the Agent dock has started opening and its composer has a measurable box.
  requestAnimationFrame(() =>
    requestAnimationFrame(() => {
      const target = resolveTarget()
      if (!target || target.width === 0) {
        ghost.remove()
        land()
        return
      }
      const dx = target.left - from.left
      const dy = target.top - from.top
      // Keep the text legible in flight; the ghost fades out as it lands instead of shrinking to a dot.
      const scale = Math.max(0.82, Math.min(1, target.width / from.width))
      const animation = ghost.animate(
        [
          { transform: 'translate3d(0,0,0) scale(1)', opacity: 1, filter: 'blur(0px)' },
          { transform: `translate3d(${dx * 0.55}px, ${dy * 0.55 - 18}px, 0) scale(${(1 + scale) / 2})`, opacity: 0.9, offset: 0.55 },
          { transform: `translate3d(${dx}px, ${dy}px, 0) scale(${scale})`, opacity: 0, filter: 'blur(2px)' },
        ],
        { duration, easing, fill: 'forwards' },
      )
      activeFlight = animation
      // Hand over as the ghost reaches the composer, slightly before it fully fades.
      const touchdown = window.setTimeout(land, duration * 0.72)
      const done = () => {
        window.clearTimeout(touchdown)
        ghost.remove()
        land()
        if (activeFlight === animation) activeFlight = null
      }
      animation.onfinish = done
      animation.oncancel = done
    }),
  )
}

/**
 * Final on-screen box of the Agent composer inside a dock that may still be widening. The panel has a fixed
 * width and the dock grows leftwards from the window edge, so the settled position is the current one shifted
 * by the width the dock has yet to gain.
 */
export function settledComposerRect(dock: HTMLElement | null): DOMRect | null {
  const panel = dock?.querySelector<HTMLElement>('.home-agent-companion')
  const input = dock?.querySelector<HTMLElement>('.ai-v3-textarea, .ai-v3-composer-shell')
  if (!dock || !panel || !input) return null
  const box = input.getBoundingClientRect()
  const remaining = panel.offsetWidth + 16 - dock.getBoundingClientRect().width
  const shift = getComputedStyle(dock).direction === 'rtl' ? remaining : -remaining
  return new DOMRect(box.left + shift, box.top, box.width, box.height)
}

/** Shared-element name that lets a workspace title morph between the shelf card and the folder header. */
export const WS_TITLE_TRANSITION = 'studio-ws-title'

/**
 * Runs a DOM update inside a View Transition when supported and motion is allowed, otherwise directly.
 * Callers wrap React state changes in `flushSync` so the new DOM exists when the browser captures it.
 * State never waits on the animation: if the transition is skipped or interrupted the update still lands.
 */
export function withViewTransition(update: () => void): void {
  const start = (document as Document & { startViewTransition?: (cb: () => void) => unknown }).startViewTransition
  if (!start || prefersReducedMotion()) {
    update()
    return
  }
  start.call(document, update)
}

