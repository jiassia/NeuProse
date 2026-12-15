import { useEffect, useRef, useState, useSyncExternalStore } from 'react'
import type { CSSProperties, PointerEvent as ReactPointerEvent, ReactElement } from 'react'
import { MenuPopover, ModalDialog, tV3Panel, type MenuEntry, V2Icon } from '@neuprose/ui'
import type { TabsApi, TabSummary } from '../../shared/tabs-api'
import { TEAR_OFF_SLACK, insertionIndexForX, isBeyondBand } from '../../shared/tab-drag-geometry'
import { FileBadge } from './file-badge'
import { notifyFilesChanged } from './file-events'
import { useI18n } from './locale'

declare global {
  interface Window {
    aiOfficeTabs: TabsApi
  }
}

export function formatTabTooltip(tab: TabSummary): string {
  return tab.filePath ? `${tab.title}\n${tab.filePath}` : tab.title
}

const KIND_ICON: Record<TabSummary['kind'], ReactElement> = {
  home: <V2Icon name="home" size={17} />,
  docs: <FileBadge ext="docx" size={16} />,
  sheets: <FileBadge ext="xlsx" size={16} />,
  slides: <FileBadge ext="pptx" size={16} />,
  pdf: <FileBadge ext="pdf" size={16} />,
  markdown: <FileBadge ext="md" size={16} />,
  latex: <FileBadge ext="tex" size={16} />,
}

export function fileExtension(filePath: string): string {
  const name = filePath.slice(Math.max(filePath.lastIndexOf('\\'), filePath.lastIndexOf('/')) + 1)
  const dot = name.lastIndexOf('.')
  return dot > -1 ? name.slice(dot + 1) : ''
}

function hasExtension(name: string): boolean {
  return name.lastIndexOf('.') > -1
}

export function renamedFileName(currentPath: string, typedName: string): string {
  if (hasExtension(typedName)) return typedName
  const ext = fileExtension(currentPath)
  return ext ? `${typedName}.${ext}` : typedName
}

function onNetworkChange(notify: () => void) {
  window.addEventListener('online', notify)
  window.addEventListener('offline', notify)
  return () => {
    window.removeEventListener('online', notify)
    window.removeEventListener('offline', notify)
  }
}
const online = () => navigator.onLine !== false

export function TabBar() {
  const { t, lang } = useI18n()
  const isOnline = useSyncExternalStore(onNetworkChange, online)
  const [tabs, setTabs] = useState<TabSummary[]>([])
  const stripRef = useRef<HTMLDivElement>(null)
  const [overflowAnchorEl, setOverflowAnchorEl] = useState<HTMLElement | null>(null)
  const [renameError, setRenameError] = useState<string | null>(null)

  const activeTab = tabs.find((tab) => tab.active)
  const isHomeActive = !activeTab || activeTab.kind === 'home'

  useEffect(() => {
    if (!isHomeActive) setOverflowAnchorEl(null)
  }, [isHomeActive])

  const [renaming, setRenaming] = useState<{ id: string; value: string } | null>(null)
  const renamingRef = useRef(renaming)
  renamingRef.current = renaming
  const tabsRef = useRef(tabs)
  tabsRef.current = tabs

  const beginRename = (tab: TabSummary) => {
    if (tab.id === 'home' || !tab.filePath) return
    setRenaming({ id: tab.id, value: tab.title })
  }
  const beginRenameRef = useRef(beginRename)
  beginRenameRef.current = beginRename
  useEffect(
    () =>
      window.aiOfficeTabs.onStartRename?.((id) => {
        const tab = tabsRef.current.find((candidate) => candidate.id === id)
        if (tab) beginRenameRef.current(tab)
      }),
    [],
  )
  const commitRename = () => {
    const r = renamingRef.current
    renamingRef.current = null
    setRenaming(null)
    if (!r) return
    const tab = tabsRef.current.find((tb) => tb.id === r.id)
    const value = r.value.trim()
    if (!tab?.filePath || !value) return
    const newName = renamedFileName(tab.filePath, value)
    if (newName === tab.title) return
    void window.aiOffice.renameFile(tab.filePath, newName).then((result) => {
      if (!result.ok) {
        const msg = result.error ?? t('renameFailed')
        if (isHomeActive) setRenameError(msg)
        else window.alert(msg)
      } else {
        notifyFilesChanged()
      }
    })
  }

  interface DragInfo {
    pointerId: number
    id: string
    from: number
    source: HTMLDivElement
    startX: number
    startY: number
    lefts: number[]
    widths: number[]
    stripTop: number
    stripBottom: number
    target: number
    started: boolean
    tearing: boolean
    torn: boolean
  }
  const dragRef = useRef<DragInfo | null>(null)
  const [dragVisual, setDragVisual] = useState<{
    id: string
    from: number
    target: number
    width: number
  } | null>(null)
  const [dockX, setDockX] = useState<number | null>(null)

  const tabRects = () =>
    Array.from(stripRef.current?.querySelectorAll<HTMLElement>('.tab-item') ?? [], (el) => {
      const r = el.getBoundingClientRect()
      return { left: r.left, width: r.width }
    })

  const finishDrag = (pointerId: number, commit: boolean) => {
    const drag = dragRef.current
    if (!drag || pointerId !== drag.pointerId) return
    dragRef.current = null
    drag.source.style.removeProperty('--tab-drag-x')
    if (drag.tearing) setDragVisual(null)
    if (drag.torn) {
      void window.aiOfficeTabs.endTornDrag()
      return
    }
    if (drag.tearing) return
    if (!drag.started) {
      stripRef.current
        ?.querySelector('.tab-item.active')
        ?.scrollIntoView({ inline: 'nearest', block: 'nearest' })
      return
    }
    setDragVisual(null)
    if (commit && drag.target !== drag.from) {
      setTabs((prev) => {
        const fromIdx = prev.findIndex((tb) => tb.id === drag.id)
        if (fromIdx < 0) return prev
        const next = [...prev]
        const [moved] = next.splice(fromIdx, 1)
        next.splice(Math.min(Math.max(drag.target, 1), next.length), 0, moved)
        return next
      })
      void window.aiOfficeTabs.reorder(drag.id, drag.target)
    }
  }

  useEffect(() => {
    void window.aiOfficeTabs.list().then(setTabs)
    return window.aiOfficeTabs.onChanged(setTabs)
  }, [])

  useEffect(() => {
    const notify = (): void => window.aiOfficeTabs.notifyChromePressed?.()
    document.addEventListener('pointerdown', notify, true)
    return () => document.removeEventListener('pointerdown', notify, true)
  }, [])

  useEffect(() => {
    const drag = dragRef.current
    if (drag && !drag.torn && !drag.tearing && !tabs.some((tb) => tb.id === drag.id)) {
      dragRef.current = null
      drag.source.style.removeProperty('--tab-drag-x')
      setDragVisual(null)
    }
  }, [tabs])

  const wasHomeActive = useRef(false)
  useEffect(() => {
    const homeActive = tabs.some((tab) => tab.id === 'home' && tab.active)
    if (homeActive && !wasHomeActive.current) notifyFilesChanged()
    wasHomeActive.current = homeActive
  }, [tabs])

  useEffect(() => {
    return window.aiOfficeTabs.onDockPreview?.((preview) => {
      const strip = stripRef.current
      if (!preview || !strip) {
        setDockX(null)
        return
      }
      const rects = tabRects()
      const index = insertionIndexForX(rects, preview.x)
      window.aiOfficeTabs.reportDockIndex(index)
      const stripLeft = strip.getBoundingClientRect().left - strip.scrollLeft
      const slot = rects[index]
      const last = rects[rects.length - 1]
      const edge = slot ? slot.left : last ? last.left + last.width : preview.x
      setDockX(Math.round(edge - stripLeft))
    })
  }, [])

  const handleDragMove = (event: ReactPointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current
    if (!drag || event.pointerId !== drag.pointerId) return
    if (drag.torn) {
      window.aiOfficeTabs.dragTornWindow(event.screenX, event.screenY)
      if (!isBeyondBand(event.clientY, drag.stripTop, drag.stripBottom, 0)) {
        dragRef.current = null
        void window.aiOfficeTabs.dockTornWindow(insertionIndexForX(tabRects(), event.clientX))
      }
      return
    }
    if (drag.tearing) return
    let dx = event.clientX - drag.startX
    const firstMove = !drag.started
    if (firstMove) {
      if (Math.abs(dx) < 4 && Math.abs(event.clientY - drag.startY) < 4) return
      const rects = tabRects()
      drag.lefts = rects.map((r) => r.left)
      drag.widths = rects.map((r) => r.width)
      drag.started = true
    }
    if (isBeyondBand(event.clientY, drag.stripTop, drag.stripBottom, TEAR_OFF_SLACK)) {
      drag.tearing = true
      const { screenX, screenY, pointerId } = event
      void window.aiOfficeTabs.tearOff(drag.id, screenX, screenY).then((ok) => {
        const current = dragRef.current
        if (!current || current.pointerId !== pointerId) {
          if (ok) void window.aiOfficeTabs.endTornDrag()
          return
        }
        current.tearing = false
        if (!ok) return
        current.source.style.removeProperty('--tab-drag-x')
        current.torn = true
        setDragVisual(null)
      })
      return
    }
    const last = drag.lefts.length - 1
    const minDx = drag.lefts[1] - drag.lefts[drag.from]
    const maxDx =
      drag.lefts[last] + drag.widths[last] - drag.widths[drag.from] - drag.lefts[drag.from]
    dx = Math.min(Math.max(dx, minDx), Math.max(minDx, maxDx))
    const draggedLeft = drag.lefts[drag.from] + dx
    const draggedRight = draggedLeft + drag.widths[drag.from]
    let target = drag.from
    for (let i = 1; i < drag.from; i++) {
      if (draggedLeft < drag.lefts[i] + drag.widths[i] / 2) {
        target = i
        break
      }
    }
    for (let i = last; i > drag.from; i--) {
      if (draggedRight > drag.lefts[i] + drag.widths[i] / 2) {
        target = i
        break
      }
    }
    // Keep pointer tracking local. React only needs to move siblings when the slot changes.
    drag.source.style.setProperty('--tab-drag-x', dx + 'px')
    if (!firstMove && drag.target === target && dragVisual?.id === drag.id) return
    drag.target = target
    setDragVisual({
      id: drag.id,
      from: drag.from,
      target,
      width: drag.widths[drag.from],
    })
  }

  useEffect(() => {
    const strip = stripRef.current
    if (!strip) return
    const onWheel = (event: WheelEvent) => {
      if (strip.scrollWidth <= strip.clientWidth) return
      if (Math.abs(event.deltaY) <= Math.abs(event.deltaX)) return
      event.preventDefault()
      strip.scrollLeft += event.deltaY
    }
    strip.addEventListener('wheel', onWheel, { passive: false })
    return () => strip.removeEventListener('wheel', onWheel)
  }, [])

  const activeId = activeTab?.id
  useEffect(() => {
    if (dragRef.current) return
    stripRef.current
      ?.querySelector('.tab-item.active')
      ?.scrollIntoView({ inline: 'nearest', block: 'nearest' })
  }, [activeId])

  const overflowMenuItems: MenuEntry[] = !overflowAnchorEl ? [] : tabs.map((tab) => ({
    id: tab.id,
    label: tab.dirty ? `${tab.title} •` : tab.title,
    icon: KIND_ICON[tab.kind],
    checked: tab.active,
    hint: tab.dormant ? t('tabSleeping') : undefined,
    onSelect: () => void window.aiOfficeTabs.activate(tab.id),
  }))

  return (
    <>
      <div className="tab-bar">
        <div className="tab-bar-drag-spacer" />
        <div
          className={`tab-strip ${dragVisual ? 'dragging' : ''} ${dockX !== null ? 'dock-target' : ''}`}
          ref={stripRef}
          onPointerMove={handleDragMove}
          onPointerUp={(event) => finishDrag(event.pointerId, true)}
          onPointerCancel={(event) => finishDrag(event.pointerId, false)}
          onLostPointerCapture={(event) => finishDrag(event.pointerId, false)}
        >
          {dockX !== null && (
            <div className="tab-dock-indicator" style={{ left: dockX }} aria-hidden="true" />
          )}
          {tabs.map((tab, index) => {
            if (tab.kind === 'home') {
              return (
                <button
                  key={tab.id}
                  type="button"
                  className={`tab-item tab-home ${tab.active ? 'active' : ''}`}
                  data-kind={tab.kind}
                  title={t('tabHome')}
                  aria-label={t('tabHome')}
                  aria-current={tab.active ? 'page' : undefined}
                  onClick={() => {
                    if (!tab.active) void window.aiOfficeTabs.activate(tab.id)
                  }}
                  onContextMenu={(event) => {
                    event.preventDefault()
                    const rect = event.currentTarget.getBoundingClientRect()
                    void window.aiOfficeTabs.showAppMenu(
                      Math.round(rect.left),
                      Math.round(rect.bottom),
                    )
                  }}
                >
                  <span className="tab-plate" aria-hidden="true" />
                  <span className="tab-icon" aria-hidden="true">
                    {KIND_ICON.home}
                  </span>
                </button>
              )
            }
            let dragStyle: CSSProperties | undefined
            if (dragVisual && dragVisual.id !== tab.id) {
              if (dragVisual.target <= index && index < dragVisual.from) {
                dragStyle = { transform: `translateX(${dragVisual.width}px)` }
              } else if (dragVisual.from < index && index <= dragVisual.target) {
                dragStyle = { transform: `translateX(-${dragVisual.width}px)` }
              }
            }
            return (
              <div
                key={tab.id}
                data-kind={tab.kind}
                className={`tab-item ${tab.active ? 'active' : ''} ${tab.dirty ? 'dirty' : ''} ${tab.dormant ? 'tab-dormant' : ''} ${dragVisual?.id === tab.id ? 'drag-source' : ''}`}
                title={
                  tab.dormant
                    ? `${formatTabTooltip(tab)} (${t('tabSleeping')})`
                    : formatTabTooltip(tab)
                }
                style={dragStyle}
                onContextMenu={(event) => {
                  event.preventDefault()
                  void window.aiOfficeTabs.showTabMenu(
                    tab.id,
                    Math.round(event.clientX),
                    Math.round(event.clientY),
                  )
                }}
                onAuxClick={(event) => {
                  if (event.button !== 1 || !tab.closable) return
                  event.preventDefault()
                  void window.aiOfficeTabs.close(tab.id)
                }}
                onMouseDown={(event) => {
                  if (event.button === 1) {
                    event.preventDefault()
                    return
                  }
                  if (event.button !== 0 || event.detail !== 2) return
                  if (!tab.filePath) return
                  if ((event.target as HTMLElement).closest('.tab-close')) return
                  if ((event.target as HTMLElement).closest('.tab-rename-input')) return
                  event.preventDefault()
                  beginRename(tab)
                }}
                onPointerDown={(event) => {
                  if (event.button !== 0) return
                  if ((event.target as HTMLElement).closest('.tab-close')) return
                  if ((event.target as HTMLElement).closest('.tab-rename-input')) return
                  if (!tab.active) void window.aiOfficeTabs.activate(tab.id)
                  const strip = stripRef.current
                  if (!strip) return
                  const band = strip.getBoundingClientRect()
                  dragRef.current = {
                    pointerId: event.pointerId,
                    id: tab.id,
                    from: index,
                    source: event.currentTarget,
                    startX: event.clientX,
                    startY: event.clientY,
                    lefts: [],
                    widths: [],
                    stripTop: band.top,
                    stripBottom: band.bottom,
                    target: index,
                    started: false,
                    tearing: false,
                    torn: false,
                  }
                  strip.setPointerCapture(event.pointerId)
                }}
              >
                <span className="tab-plate" aria-hidden="true" />
                <span className="tab-icon">{KIND_ICON[tab.kind]}</span>
                {renaming?.id === tab.id ? (
                  <input
                    className="tab-rename-input"
                    autoFocus
                    value={renaming.value}
                    aria-label={t('rename')}
                    spellCheck={false}
                    onClick={(event) => event.stopPropagation()}
                    onDoubleClick={(event) => event.stopPropagation()}
                    onPointerDown={(event) => event.stopPropagation()}
                    onChange={(event) => setRenaming({ id: tab.id, value: event.target.value })}
                    onKeyDown={(event) => {
                      if (event.nativeEvent.isComposing) return
                      if (event.key === 'Enter') commitRename()
                      else if (event.key === 'Escape') {
                        renamingRef.current = null
                        setRenaming(null)
                      }
                    }}
                    onBlur={commitRename}
                  />
                ) : (
                  <span className="tab-title">{tab.title}</span>
                )}
                {tab.dirty && <span className="tab-dirty-dot" aria-hidden="true" />}
                {tab.closable && (
                  <button
                    type="button"
                    className="tab-close"
                    title={t('closeTab')}
                    aria-label={t('closeTab')}
                    onClick={(event) => {
                      event.stopPropagation()
                      void window.aiOfficeTabs.close(tab.id)
                    }}
                  >
                    <V2Icon name="close" size={11} />
                  </button>
                )}
              </div>
            )
          })}
          <button
            type="button"
            className="tab-new-btn"
            title={t('newTab')}
            aria-label={t('newTab')}
            onClick={(event) => {
              const rect = event.currentTarget.getBoundingClientRect()
              void window.aiOfficeTabs.showNewMenu(Math.round(rect.left), Math.round(rect.bottom))
            }}
          >
            <V2Icon name="plus" size={16} />
          </button>
        </div>
        <button
          type="button"
          className="tab-overflow-btn"
          title={t('tabList')}
          aria-label={t('tabList')}
          aria-haspopup="menu"
          aria-expanded={overflowAnchorEl !== null}
          onClick={(event) => {
            if (isHomeActive) {
              const trigger = event.currentTarget
              setOverflowAnchorEl((prev) => (prev === trigger ? null : trigger))
              return
            }
            const rect = event.currentTarget.getBoundingClientRect()
            void window.aiOfficeTabs.showMenu(Math.round(rect.left), Math.round(rect.bottom))
          }}
        >
          <V2Icon name="windows" size={16} />
        </button>
        {!isOnline && <span className="tab-offline-status" role="status"
          aria-label={tV3Panel(lang, 'offlineDetail')} title={tV3Panel(lang, 'offlineDetail')}>{tV3Panel(lang, 'offlineStatus')}</span>}
        <div className="tab-bar-caption-spacer" />
      </div>

      <MenuPopover
        open={isHomeActive && overflowAnchorEl !== null}
        anchorEl={overflowAnchorEl}
        align="end"
        ariaLabel={t('tabList')}
        items={overflowMenuItems}
        onClose={() => setOverflowAnchorEl(null)}
      />

      {isHomeActive && renameError ? (
        <ModalDialog
          role="alertdialog"
          size="sm"
          title={t('renameFailed')}
          description={renameError}
          onClose={() => setRenameError(null)}
          footer={
            <button
              type="button"
              className="as-v2-btn is-primary"
              onClick={() => setRenameError(null)}
            >
              {t('intgConfirm')}
            </button>
          }
        />
      ) : null}
    </>
  )
}
