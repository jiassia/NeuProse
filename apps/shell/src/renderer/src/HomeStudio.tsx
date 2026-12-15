import { useLayoutEffect, useRef, useState } from 'react'
import type { CSSProperties, KeyboardEvent as ReactKeyboardEvent, ReactNode, RefObject } from 'react'
import { createPortal } from 'react-dom';
import {
  ArrowUp,
  Clock3,
  House,
  Star,
  ChevronDown,
  Folder,
  FolderOpen,
  FolderPlus,
  GitCompareArrows,
  ListTree,
  ShieldAlert,
  Sparkles,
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

const closedDocks = { tree: false, agent: false }

export function useHomeDocks() {
  const [docks, setDocks] = useState(closedDocks)
  const [narrow] = useState(() => window.matchMedia?.('(max-width: 1020px)'))
  useLayoutEffect(() => {
    if (!narrow) return
    const fit = () => {
      if (narrow.matches) {
        setDocks((current) => (current.tree && current.agent ? { ...current, tree: false } : current))
      }
    }
    narrow.addEventListener('change', fit)
    return () => narrow.removeEventListener('change', fit)
  }, [narrow])

  function setDock(dock: keyof typeof closedDocks, open: boolean) {
    const exclusive = open && narrow?.matches
    setDocks((current) => {
      const next = { ...(exclusive ? closedDocks : current), [dock]: open }
      return next.tree === current.tree && next.agent === current.agent ? current : next
    })
  }

  return { folderDrawerOpen: docks.tree, companionOpen: docks.agent, setDock }
}

function prefersReducedMotion(): boolean {
  return typeof window !== 'undefined' && window.matchMedia?.('(prefers-reduced-motion: reduce)').matches === true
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
  onPasteFiles,
  onScopeClick,
}: {
  lang: Lang
  scope: HomeAgentScope
  starredCount: number | null
  disabled?: boolean
  scopeMenuOpen?: boolean
  onSubmit: (text: string) => void
  onPasteFiles: (data: DataTransfer, text: string) => boolean
  onScopeClick: (anchor: HTMLElement) => void
}) {
  const [text, setText] = useState('')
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
    if (!canSend) return
    onSubmit(text.trim())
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
        className={`studio-composer${canSend ? ' can-send' : ''}`}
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
          onPaste={(event) => {
            const data = event.clipboardData
            if (!data.files.length && !data.types.includes('Files') &&
                !Array.from(data.items).some(item => item.kind === 'file')) return
            event.preventDefault()
            event.stopPropagation()
            const { value, selectionStart, selectionEnd } = event.currentTarget
            const pasted = data.getData('text/plain')
            const draft = pasted ? value.slice(0, selectionStart) + pasted + value.slice(selectionEnd) : value
            setText(onPasteFiles(data, draft) ? '' : draft)
          }}
          onKeyDown={onKeyDown}
          onCompositionStart={() => {
            composing.current = true
          }}
          onCompositionEnd={() => {
            composing.current = false
          }}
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
/* Home commands share the shell menu's focus, keyboard navigation and viewport positioning.         */
/* ------------------------------------------------------------------------------------------------ */

export interface CreateItem {
  readonly ext: string
  readonly moduleId: HomeModule
  readonly title: string
  readonly action: () => Promise<unknown>
}

export function HomeMenuButton({
  label, items, className, children, testId, tour,
}: {
  label: string
  items: MenuEntry[]
  className: string
  children: ReactNode
  testId: string
  tour?: string
}) {
  const [anchor, setAnchor] = useState<HTMLButtonElement | null>(null)
  return (
    <>
      <button type="button" className={className} aria-haspopup="menu" aria-expanded={!!anchor}
        data-testid={testId} data-tour={tour} aria-label={label}
        onClick={event => setAnchor(anchor ? null : event.currentTarget)}
        onKeyDown={event => {
          if (event.key !== 'ArrowDown') return
          event.preventDefault()
          setAnchor(event.currentTarget)
        }}>
        {children}
      </button>
      {createPortal(
        <MenuPopover open={!!anchor} anchorEl={anchor} align="start" ariaLabel={label}
          className="studio-command-menu" items={items} onClose={() => {
            anchor?.focus({ preventScroll: true })
            setAnchor(null)
          }} />,
        document.body,
      )}
    </>
  )
}

/* ------------------------------------------------------------------------------------------------ */
/* Library tabs (Home / Recent / Starred)                                                            */
/* ------------------------------------------------------------------------------------------------ */

export function useSlidingIndicator(
  containerRef: RefObject<HTMLElement | null>,
  itemSelector: string,
  prefix: '--seg' | '--pill',
  activeKey: string | null,
  layoutKey: string,
) {
  useLayoutEffect(() => {
    const container = containerRef.current
    if (!container) return
    const measure = () => {
      const active = container.querySelector<HTMLElement>(`${itemSelector}.active`)
      if (!active || !active.offsetWidth) {
        delete container.dataset.indicatorReady
        return
      }
      // Read geometry together before changing styles during dock resizing.
      const x = active.offsetLeft
      const width = active.offsetWidth
      const y = prefix === '--pill' ? active.offsetTop : 0
      const height = prefix === '--pill' ? active.offsetHeight : 0
      const write = (axis: string, value: number) => {
        const name = prefix + '-' + axis
        const px = value + 'px'
        if (container.style.getPropertyValue(name) !== px) container.style.setProperty(name, px)
      }
      write('x', x)
      write('w', width)
      if (prefix === '--pill') {
        write('y', y)
        write('h', height)
      }
      if (!container.dataset.indicatorReady) container.dataset.indicatorReady = 'true'
    }
    measure()
    if (typeof ResizeObserver === 'undefined') return
    const observer = new ResizeObserver(measure)
    observer.observe(container)
    container.querySelectorAll(itemSelector).forEach((item) => observer.observe(item))
    return () => observer.disconnect()
  }, [containerRef, itemSelector, prefix, activeKey, layoutKey])
}

export function LibraryTabs({
  view,
  labels,
  onChange,
}: {
  view: 'home' | 'recent' | 'starred'
  labels: { home: string; recent: string; starred: string }
  onChange: (next: 'home' | 'recent' | 'starred') => void
}) {
  const ref = useRef<HTMLDivElement>(null)
  useSlidingIndicator(ref, '.nav-item', '--seg', view, labels.home)
  const keys = ['home', 'recent', 'starred'] as const
  const icons = { home: House, recent: Clock3, starred: Star }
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
    <div ref={ref} className="studio-lib-tabs" role="tablist" aria-label={keys.map(key => labels[key]).join(' / ')} data-tour="library" onKeyDown={onKeyDown}>
      <span className="studio-lib-indicator" aria-hidden="true" />
      {keys.map(key => {
        const Icon = icons[key]
        return (
          <button
            type="button"
            role="tab"
            key={key}
            data-testid={`home-tab-${key}`}
            aria-selected={view === key}
            tabIndex={view === key ? 0 : -1}
            className={`nav-item${view === key ? ' active' : ''}`}
            onClick={() => onChange(key)}
          >
            <Icon size={15} aria-hidden="true" />
            <span className="nav-label">{labels[key]}</span>
          </button>
        )
      })}
    </div>
  )
}

/* ------------------------------------------------------------------------------------------------ */
/* Motion helpers                                                                                    */
/* ------------------------------------------------------------------------------------------------ */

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

