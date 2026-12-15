import React, {
  createContext,
  useCallback,
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
} from 'react'
import type { AiPanelPrefs, AiPanelSide } from '../ai-panel-prefs'
import { applyAiPanelPrefs, useAiPanelPrefs } from '../ai-panel-prefs-store'
import {
  AI_PANEL_WIDTH_DEFAULT,
  AI_PANEL_WIDTH_MIN,
  clampAiPanelWidth,
  loadAiPanelWidth,
  maxAiPanelWidth,
  saveAiPanelWidth,
} from '../ai-panel-width'

export type AgentPanelPlacement = AiPanelSide | 'floating'
type SnapEdge = AiPanelSide | 'top' | 'bottom'
type FloatingPosition = { x: number; y: number; edge: 'top' | 'bottom' | null }
type DockState = { placement: AgentPanelPlacement; position: FloatingPosition }

export interface AgentDockControls {
  placement: AgentPanelPlacement
  moveTo: (placement: AgentPanelPlacement) => void
  beginDrag: (event: React.PointerEvent<HTMLButtonElement>) => void
}

export const AgentDockContext = createContext<AgentDockControls | null>(null)

const STORAGE_KEY = 'neuprose-agent-panel-floating-v1'
const WIDTH_STORAGE_KEY = 'neuprose-agent-panel-width-v1'
const DEFAULT_POSITION: FloatingPosition = { x: 0.5, y: 0.5, edge: null }
const clamp = (value: number, min: number, max: number) => Math.max(min, Math.min(max, value))

function readPersistedWidth(): number {
  try {
    return loadAiPanelWidth(WIDTH_STORAGE_KEY) ?? AI_PANEL_WIDTH_DEFAULT
  } catch {
    return AI_PANEL_WIDTH_DEFAULT
  }
}

function writeCssPanelWidth(width: number, dock: HTMLElement | null): void {
  const px = `${Math.round(width)}px`
  if (typeof document !== 'undefined') {
    document.documentElement.style.setProperty('--ai-panel-width', px)
    document.documentElement.style.setProperty('--copilot-width', px)
  }
  if (dock) {
    dock.style.setProperty('--ai-panel-width', px)
  }
}

function readFloatingPosition(): FloatingPosition | null {
  try {
    const value: unknown = JSON.parse(localStorage.getItem(STORAGE_KEY) ?? 'null')
    if (!value || typeof value !== 'object') return null
    const saved = value as Record<string, unknown>
    if (
      typeof saved.x !== 'number' ||
      !Number.isFinite(saved.x) ||
      typeof saved.y !== 'number' ||
      !Number.isFinite(saved.y)
    )
      return null
    return {
      x: clamp(saved.x, 0, 1),
      y: clamp(saved.y, 0, 1),
      edge: saved.edge === 'top' || saved.edge === 'bottom' ? saved.edge : null,
    }
  } catch {
    return null
  }
}

function persistFloatingPosition(position: FloatingPosition | null): void {
  try {
    if (position) localStorage.setItem(STORAGE_KEY, JSON.stringify(position))
    else localStorage.removeItem(STORAGE_KEY)
  } catch {

  }
}

type PrefsBridge = { setAiPanelPrefs: (patch: Partial<AiPanelPrefs>) => Promise<AiPanelPrefs> }
function prefsBridge(): PrefsBridge | undefined {
  const host = window as unknown as Record<string, unknown>
  for (const key of ['desktop', 'desktopApi', 'slidesApi', 'pdfApi', 'markdownApi', 'latexApi']) {
    const candidate = host[key] as Partial<PrefsBridge> | undefined
    if (typeof candidate?.setAiPanelPrefs === 'function') return candidate as PrefsBridge
  }
  return undefined
}

function geometry(workspace: HTMLElement) {
  const bounds = workspace.getBoundingClientRect()
  const width = workspace.clientWidth || bounds.width
  const height = workspace.clientHeight || bounds.height
  return {
    bounds,
    width,
    height,
    panelWidth: Math.min(360, width),
    panelHeight: Math.min(620, height, Math.max(100, height * 0.75)),
    scaleX: width ? bounds.width / width : 1,
    scaleY: height ? bounds.height / height : 1,
  }
}

export function useAiPanelDock(open: boolean) {
  const containerRef = useRef<HTMLDivElement>(null)
  const prefs = useAiPanelPrefs()
  const prefsRef = useRef(prefs)
  prefsRef.current = prefs
  const initialPosition = useRef(readFloatingPosition())
  const [state, setState] = useState<DockState>(() => ({
    placement: initialPosition.current ? 'floating' : prefs.side,
    position: initialPosition.current ?? DEFAULT_POSITION,
  }))
  const stateRef = useRef(state)
  const updateState = useCallback((next: DockState) => {
    stateRef.current = next
    setState(next)
  }, [])
  const [nodes, setNodes] = useState<{ workspace: HTMLElement; dock: HTMLElement | null } | null>(
    null,
  )
  const [dockCollapsed, setDockCollapsed] = useState(false)
  const [sizeVersion, setSizeVersion] = useState(0)
  const [snap, setSnap] = useState<SnapEdge | null>(null)
  const [panelWidth, setPanelWidth] = useState<number>(readPersistedWidth)
  const panelWidthRef = useRef(panelWidth)
  panelWidthRef.current = panelWidth
  const [resizing, setResizing] = useState(false)
  const [hasExternalResizer, setHasExternalResizer] = useState(false)
  const dragCleanup = useRef<(() => void) | null>(null)
  const resizeCleanup = useRef<(() => void) | null>(null)
  const previousSide = useRef(prefs.side)

  useLayoutEffect(() => {
    const container = containerRef.current
    if (!container) return
    const dock = container.closest<HTMLElement>('.ai-dock')
    const workspace =
      dock?.parentElement ??
      (container.parentElement?.classList.contains('sheet-body') ? container.parentElement : null)

    if (!workspace) return
    setNodes({ workspace, dock })
    const external = Boolean(dock?.querySelector('.ai-panel-resizer'))
    setHasExternalResizer(external)
    if (!external) {
      const clamped = clampAiPanelWidth(panelWidthRef.current)
      panelWidthRef.current = clamped
      setPanelWidth(clamped)
      writeCssPanelWidth(clamped, dock)
    }
    const checkCollapsed = () => setDockCollapsed(Boolean(dock?.classList.contains('collapsed')))
    checkCollapsed()
    const observer = new MutationObserver(checkCollapsed)
    if (dock) observer.observe(dock, { attributes: true, attributeFilter: ['class'] })
    const resize = new ResizeObserver(() => {
      setSizeVersion((version) => version + 1)
      if (!external) {
        const clamped = clampAiPanelWidth(panelWidthRef.current)
        if (clamped !== panelWidthRef.current) {
          panelWidthRef.current = clamped
          setPanelWidth(clamped)
          writeCssPanelWidth(clamped, dock)
        }
      }
    })
    resize.observe(workspace)
    return () => {
      dragCleanup.current?.()
      resizeCleanup.current?.()
      observer.disconnect()
      resize.disconnect()
      delete workspace.dataset.agentPlacement
      delete workspace.dataset.agentSnap
      if (dock) {
        delete dock.dataset.agentPlacement
        dock.classList.remove('is-resizing')
      }
      workspace.classList.remove('is-agent-resizing')
    }
  }, [])

  useLayoutEffect(() => {
    if (!nodes) return
    const effective = open && !dockCollapsed ? state.placement : prefs.side
    nodes.workspace.dataset.agentPlacement = effective
    if (nodes.dock) nodes.dock.dataset.agentPlacement = effective
    if (snap) nodes.workspace.dataset.agentSnap = snap
    else delete nodes.workspace.dataset.agentSnap
  }, [nodes, state.placement, prefs.side, open, dockCollapsed, snap])

  useEffect(() => {
    if (previousSide.current === prefs.side) return
    previousSide.current = prefs.side
    persistFloatingPosition(null)
    updateState({ ...stateRef.current, placement: prefs.side })
  }, [prefs.side, updateState])

  const moveTo = useCallback(
    (placement: AgentPanelPlacement) => {
      const next = { ...stateRef.current, placement }
      updateState(next)
      if (placement === 'floating') {
        persistFloatingPosition(next.position)
        return
      }
      persistFloatingPosition(null)
      if (prefsRef.current.side === placement) return
      const previous = prefsRef.current
      previousSide.current = placement
      applyAiPanelPrefs({ ...previous, side: placement })
      const bridge = prefsBridge()
      if (bridge) {
        void bridge
          .setAiPanelPrefs({ side: placement })
          .then(applyAiPanelPrefs)
          .catch((error) => {
            console.error('[ai-panel] Failed to save panel position:', error)
            previousSide.current = previous.side
            applyAiPanelPrefs(previous)
            updateState({ ...stateRef.current, placement: previous.side })
          })
      }
    },
    [updateState],
  )

  const beginDrag = useCallback(
    (event: React.PointerEvent<HTMLButtonElement>) => {
      if (!nodes || event.button !== 0 || !open || dockCollapsed) return
      event.preventDefault()
      dragCleanup.current?.()
      const pointerId = event.pointerId
      const startX = event.clientX
      const startY = event.clientY
      const original = stateRef.current
      const panelRect = containerRef.current?.getBoundingClientRect()
      if (!panelRect) return
      const xGrip = panelRect.width ? clamp((startX - panelRect.left) / panelRect.width, 0, 1) : 0.5
      const yGrip = clamp(startY - panelRect.top, 0, 40)
      let moved = false
      let target: SnapEdge | null = null
      let latest = original.position
      let frame: number | undefined

      const onMove = (pointer: PointerEvent) => {
        if (pointer.pointerId !== pointerId) return
        if (!moved && Math.hypot(pointer.clientX - startX, pointer.clientY - startY) < 5) return
        moved = true
        const g = geometry(nodes.workspace)
        const x = clamp(
          (pointer.clientX - g.bounds.left - xGrip * g.panelWidth * g.scaleX) / g.scaleX,
          0,
          Math.max(0, g.width - g.panelWidth),
        )
        const y = clamp(
          (pointer.clientY - g.bounds.top - yGrip) / g.scaleY,
          0,
          Math.max(0, g.height - g.panelHeight),
        )
        const threshold = Math.min(36, g.bounds.width / 4, g.bounds.height / 4)
        const availableX = Math.max(0, g.width - g.panelWidth)

        const sideThreshold = Math.min(40 / g.scaleX, availableX / 4)
        const side: AiPanelSide | null = availableX > 1
          ? x <= sideThreshold ? 'left' : availableX - x <= sideThreshold ? 'right' : null
          : pointer.clientX - g.bounds.left <= threshold ? 'left'
            : g.bounds.right - pointer.clientX <= threshold ? 'right' : null
        const vertical: 'top' | 'bottom' | null =
          pointer.clientY - g.bounds.top <= threshold ? 'top'
            : g.bounds.bottom - pointer.clientY <= threshold ? 'bottom' : null

        const movedTowardVertical = vertical === 'top'
          ? pointer.clientY < startY - 8
          : vertical === 'bottom' && pointer.clientY > startY + 8
        target = side && vertical ? (movedTowardVertical ? vertical : side) : side ?? vertical
        latest = {
          x: g.width > g.panelWidth ? x / (g.width - g.panelWidth) : 0,
          y: g.height > g.panelHeight ? y / (g.height - g.panelHeight) : 0,
          edge: null,
        }
        if (frame !== undefined) return
        frame = requestAnimationFrame(() => {
          frame = undefined
          setSnap(target)
          updateState({ placement: 'floating', position: latest })
        })
      }
      const cleanup = () => {
        if (frame !== undefined) cancelAnimationFrame(frame)
        window.removeEventListener('pointermove', onMove)
        window.removeEventListener('pointerup', onUp)
        window.removeEventListener('pointercancel', onCancel)
        window.removeEventListener('keydown', onKeyDown)
        window.removeEventListener('blur', onCancel)
        dragCleanup.current = null
        setSnap(null)
      }
      const onCancel = () => {
        cleanup()
        if (moved) updateState(original)
      }
      const onUp = (pointer: PointerEvent) => {
        if (pointer.pointerId !== pointerId) return
        cleanup()
        if (!moved) return
        if (target === 'left' || target === 'right') {
          moveTo(target)
          return
        }
        const position: FloatingPosition =
          target === 'top' || target === 'bottom'
            ? { ...latest, y: target === 'top' ? 0 : 1, edge: target }
            : latest
        updateState({ placement: 'floating', position })
        persistFloatingPosition(position)
      }
      const onKeyDown = (key: KeyboardEvent) => {
        if (key.key === 'Escape') {
          key.preventDefault()
          onCancel()
        }
      }
      dragCleanup.current = onCancel
      window.addEventListener('pointermove', onMove)
      window.addEventListener('pointerup', onUp)
      window.addEventListener('pointercancel', onCancel)
      window.addEventListener('keydown', onKeyDown)
      window.addEventListener('blur', onCancel)
    },
    [nodes, open, dockCollapsed, moveTo, updateState],
  )

  const applyDockedWidth = useCallback(
    (nextWidth: number, persist: boolean) => {
      const clamped = Math.round(clampAiPanelWidth(nextWidth))
      panelWidthRef.current = clamped
      setPanelWidth(clamped)
      writeCssPanelWidth(clamped, nodes?.dock ?? null)
      if (persist) {
        try {
          saveAiPanelWidth(WIDTH_STORAGE_KEY, clamped)
        } catch {

        }
      }
    },
    [nodes],
  )

  const beginResize = useCallback(
    (event: React.PointerEvent<HTMLDivElement>) => {
      if (!nodes || event.button !== 0 || !open || dockCollapsed || stateRef.current.placement === 'floating')
        return
      event.preventDefault()
      event.stopPropagation()
      resizeCleanup.current?.()
      const pointerId = event.pointerId
      const startX = event.clientX
      const direction = stateRef.current.placement === 'right' ? -1 : 1
      const scale = nodes.workspace.clientWidth
        ? nodes.workspace.getBoundingClientRect().width / nodes.workspace.clientWidth
        : 1
      const measuredStart =
        nodes.dock?.getBoundingClientRect().width ??
        containerRef.current?.getBoundingClientRect().width ??
        panelWidthRef.current
      const startWidth = clampAiPanelWidth(measuredStart / (scale || 1))
      let latestWidth = startWidth
      let frame: number | undefined

      const prevCursor = document.body.style.cursor
      const prevSelect = document.body.style.userSelect
      document.body.style.cursor = 'col-resize'
      document.body.style.userSelect = 'none'
      nodes.dock?.classList.add('is-resizing')
      nodes.workspace.classList.add('is-agent-resizing')
      setResizing(true)

      const onMove = (move: PointerEvent) => {
        if (move.pointerId !== pointerId) return
        latestWidth = Math.round(clampAiPanelWidth(startWidth + (direction * (move.clientX - startX)) / (scale || 1)))
        if (frame !== undefined) return
        frame = requestAnimationFrame(() => {
          frame = undefined
          if (latestWidth === panelWidthRef.current) return
          panelWidthRef.current = latestWidth
          writeCssPanelWidth(latestWidth, nodes.dock)
        })
      }
      const finish = (commit: boolean) => {
        if (frame !== undefined) cancelAnimationFrame(frame)
        window.removeEventListener('pointermove', onMove)
        window.removeEventListener('pointerup', onUp)
        window.removeEventListener('pointercancel', onCancel)
        window.removeEventListener('blur', onCancel)
        document.body.style.cursor = prevCursor
        document.body.style.userSelect = prevSelect
        nodes.dock?.classList.remove('is-resizing')
        nodes.workspace.classList.remove('is-agent-resizing')
        resizeCleanup.current = null
        setResizing(false)
        applyDockedWidth(commit ? latestWidth : startWidth, commit)
      }
      const onUp = (up: PointerEvent) => {
        if (up.pointerId !== pointerId) return
        finish(true)
      }
      const onCancel = (ev?: Event) => {
        if (ev?.type === 'pointercancel' && (ev as PointerEvent).pointerId !== pointerId) return
        finish(false)
      }
      resizeCleanup.current = () => finish(false)
      window.addEventListener('pointermove', onMove)
      window.addEventListener('pointerup', onUp)
      window.addEventListener('pointercancel', onCancel)
      window.addEventListener('blur', onCancel)
    },
    [nodes, open, dockCollapsed, applyDockedWidth],
  )

  const resetWidth = useCallback(() => {
    applyDockedWidth(AI_PANEL_WIDTH_DEFAULT, true)
  }, [applyDockedWidth])

  const onResizeKeyDown = useCallback(
    (event: React.KeyboardEvent<HTMLDivElement>) => {
      const direction = stateRef.current.placement === 'right' ? -1 : 1
      if (event.key === 'ArrowRight') {
        event.preventDefault()
        applyDockedWidth(panelWidthRef.current + direction * 20, true)
      } else if (event.key === 'ArrowLeft') {
        event.preventDefault()
        applyDockedWidth(panelWidthRef.current - direction * 20, true)
      } else if (event.key === 'Home') {
        event.preventDefault()
        applyDockedWidth(AI_PANEL_WIDTH_MIN, true)
      } else if (event.key === 'End') {
        event.preventDefault()
        applyDockedWidth(maxAiPanelWidth(), true)
      }
    },
    [applyDockedWidth],
  )

  let floatingStyle: React.CSSProperties = {}
  if (nodes && state.placement === 'floating' && open && !dockCollapsed) {

    void sizeVersion
    const g = geometry(nodes.workspace)
    floatingStyle = {
      position: 'absolute',
      left: Math.max(0, g.width - g.panelWidth) * state.position.x,
      top: Math.max(0, g.height - g.panelHeight) * state.position.y,
      width: g.panelWidth,
      height: g.panelHeight,
      zIndex: 30,
    }
  }
  const controls: AgentDockControls | null = nodes
    ? { placement: state.placement, moveTo, beginDrag }
    : null
  const canResize = Boolean(nodes && !hasExternalResizer && open && !dockCollapsed && state.placement !== 'floating')
  return {
    containerRef,
    controls,
    placement: state.placement,
    floatingStyle,
    panelWidth,
    resizing,
    canResize,
    beginResize,
    resetWidth,
    onResizeKeyDown,
  }
}
