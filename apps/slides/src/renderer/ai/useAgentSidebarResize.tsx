import React, { useEffect, useRef, useState } from 'react'

const WIDTH_KEY = 'ai-slides-agent-width'

const DEFAULT_WIDTH = 392
const MIN_WIDTH = 360

function maxWidth(): number {
  return Math.max(MIN_WIDTH, Math.min(720, Math.round(window.innerWidth * 0.65)))
}

function clampWidth(width: number): number {
  return Math.round(Math.max(MIN_WIDTH, Math.min(width, maxWidth())))
}

function loadWidth(): number {
  try {
    const saved = Number(localStorage.getItem(WIDTH_KEY))
    return Number.isFinite(saved) && saved > 0 ? clampWidth(saved) : clampWidth(DEFAULT_WIDTH)
  } catch {
    return clampWidth(DEFAULT_WIDTH)
  }
}

function saveWidth(width: number): void {
  try { localStorage.setItem(WIDTH_KEY, String(width)) } catch {   }
}

export function useAgentSidebarResize() {
  const [width, setWidth] = useState(loadWidth)
  const [resizing, setResizing] = useState(false)
  const cancelResize = useRef<(() => void) | null>(null)

  useEffect(() => {
    const onResize = () => setWidth((value) => clampWidth(value))
    window.addEventListener('resize', onResize)
    return () => {
      cancelResize.current?.()
      window.removeEventListener('resize', onResize)
    }
  }, [])

  const onPointerDown = (event: React.PointerEvent<HTMLDivElement>) => {
    if (event.button !== 0) return
    const dock = event.currentTarget.parentElement
    const workspace = dock?.parentElement
    if (!dock || !workspace || dock.dataset.agentPlacement === 'floating') return
    event.preventDefault()
    cancelResize.current?.()
    const direction = dock.dataset.agentPlacement === 'right' ? -1 : 1
    const pointerId = event.pointerId
    const startX = event.clientX
    const scale = workspace.clientWidth ? workspace.getBoundingClientRect().width / workspace.clientWidth : 1
    const previousCursor = document.body.style.cursor
    const previousSelection = document.body.style.userSelect
    let nextWidth = width
    document.body.style.cursor = 'col-resize'
    document.body.style.userSelect = 'none'
    setResizing(true)
    const onMove = (move: PointerEvent) => {
      if (move.pointerId !== pointerId) return
      nextWidth = clampWidth(width + direction * (move.clientX - startX) / (scale || 1))
      setWidth(nextWidth)
    }
    const cleanup = () => {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', onUp)
      window.removeEventListener('pointercancel', onCancel)
      window.removeEventListener('blur', onCancel)
      document.body.style.cursor = previousCursor
      document.body.style.userSelect = previousSelection
      cancelResize.current = null
      setResizing(false)
    }
    const onUp = (up: PointerEvent) => {
      if (up.pointerId !== pointerId) return
      cleanup()
      saveWidth(nextWidth)
    }
    const onCancel = (event?: Event) => {
      if (event?.type === 'pointercancel' && (event as PointerEvent).pointerId !== pointerId) return
      cleanup()
      setWidth(clampWidth(width))
    }
    cancelResize.current = onCancel
    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', onUp)
    window.addEventListener('pointercancel', onCancel)
    window.addEventListener('blur', onCancel)
  }

  const handle = (
    <div
      className="ai-panel-resizer"
      role="separator"
      tabIndex={0}
      aria-label="调整 Agent 侧栏宽度"
      aria-orientation="vertical"
      aria-valuemin={MIN_WIDTH}
      aria-valuemax={maxWidth()}
      aria-valuenow={width}
      onPointerDown={onPointerDown}
      onKeyDown={(event) => {
        if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return
        event.preventDefault()
        const side = event.currentTarget.parentElement?.dataset.agentPlacement
        const delta = (event.key === 'ArrowRight' ? 1 : -1) * (side === 'right' ? -1 : 1) * 16
        const next = clampWidth(width + delta)
        setWidth(next)
        saveWidth(next)
      }}
    />
  )
  return { width, resizing, handle }
}
