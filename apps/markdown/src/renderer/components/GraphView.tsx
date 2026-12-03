import { useCallback, useEffect, useRef, useState } from 'react'
import type { ReactElement } from 'react'
import { V2Icon } from '@neuprose/ui'
import { useI18n } from '../i18n/locale'
import { layoutGraph, type LayoutPoint } from './graph-layout'
import type { WikiGraph } from '../../shared/ipc'

const NODE_R = 7

const HIT_R = 14

const LABEL_ALL_BELOW = 120

interface Viewport {
  x: number
  y: number
  scale: number
}

export function GraphView({
  current,
  onClose,
  onOpen,
}: {
  current: string | null
  onClose: () => void
  onOpen: (path: string) => void
}): ReactElement {
  const { t } = useI18n()
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const wrapRef = useRef<HTMLDivElement>(null)
  const drawRef = useRef<() => void>(() => {})
  const viewportRef = useRef<Viewport>({ x: 0, y: 0, scale: 1 })
  const layoutRef = useRef<Map<string, LayoutPoint>>(new Map())
  const dragRef = useRef<{
    mode: 'node' | 'pan' | null
    path: string | null
    startX: number
    startY: number
    moved: boolean
  }>({ mode: null, path: null, startX: 0, startY: 0, moved: false })
  const [graph, setGraph] = useState<WikiGraph | null>(null)
  const [failed, setFailed] = useState(false)

  useEffect(() => {
    let cancelled = false

    if (typeof window.markdownApi?.wikiGraph !== 'function') {
      setGraph({ nodes: [], edges: [], truncated: false, totalNotes: 0 })
      return
    }
    window.markdownApi
      .wikiGraph()
      .then((g) => {
        if (!cancelled) setGraph(g)
      })
      .catch(() => {
        if (!cancelled) setFailed(true)
      })
    return () => {
      cancelled = true
    }
  }, [])

  const colors = useCallback((): { text: string; dim: string; accent: string; line: string } => {
    const el = canvasRef.current
    const style = el ? getComputedStyle(el) : null
    const pick = (name: string, fallback: string): string =>
      style?.getPropertyValue(name).trim() || fallback
    return {
      text: pick('--as-text', pick('--text', 'CanvasText')),
      dim: pick('--as-secondary', pick('--text-tertiary', 'GrayText')),
      accent: pick('--as-action', pick('--accent', 'Highlight')),
      line: pick('--as-border', pick('--border-strong', 'GrayText')),
    }
  }, [])

  useEffect(() => {
    const canvas = canvasRef.current
    const wrap = wrapRef.current
    if (!canvas || !wrap || !graph) return

    const syncAndDraw = (): void => {
      const w = wrap.clientWidth
      const h = wrap.clientHeight
      if (w === 0 || h === 0) return
      const dpr = window.devicePixelRatio || 1
      canvas.width = Math.round(w * dpr)
      canvas.height = Math.round(h * dpr)

      layoutRef.current = layoutGraph(graph.nodes, graph.edges, w, h)
      const c = colors()

      const draw = (): void => {
        const ctx = canvas.getContext('2d')
        if (!ctx) return
        const vp = viewportRef.current
        ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
        ctx.clearRect(0, 0, w, h)
        ctx.save()
        ctx.translate(vp.x, vp.y)
        ctx.scale(vp.scale, vp.scale)
        const labelEvery = graph.nodes.length <= LABEL_ALL_BELOW || vp.scale > 1.4
        ctx.strokeStyle = c.line
        ctx.lineWidth = 1 / vp.scale
        ctx.globalAlpha = 0.55
        ctx.beginPath()
        for (const edge of graph.edges) {
          const a = layoutRef.current.get(edge.from)
          const b = layoutRef.current.get(edge.to)
          if (!a || !b) continue
          ctx.moveTo(a.x, a.y)
          ctx.lineTo(b.x, b.y)
        }
        ctx.stroke()
        ctx.globalAlpha = 1
        for (const node of graph.nodes) {
          const p = layoutRef.current.get(node.path)
          if (!p) continue
          const isCurrent = node.path === current
          ctx.beginPath()
          ctx.arc(p.x, p.y, isCurrent ? NODE_R + 2 : NODE_R, 0, Math.PI * 2)
          ctx.fillStyle = isCurrent ? c.accent : c.dim
          ctx.fill()
          if (isCurrent || labelEvery) {
            ctx.fillStyle = isCurrent ? c.text : c.dim
            ctx.font = `${isCurrent ? '600 ' : ''}12px -apple-system, system-ui, sans-serif`
            ctx.textAlign = 'center'
            ctx.fillText(node.name, p.x, p.y + NODE_R + 14)
          }
        }
        ctx.restore()
      }
      drawRef.current = draw
      draw()
    }

    syncAndDraw()
    const observer =
      typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(() => syncAndDraw())
    observer?.observe(wrap)
    return () => observer?.disconnect()
  }, [graph, current, colors])

  const nodeAt = useCallback((clientX: number, clientY: number): string | null => {
    const canvas = canvasRef.current
    if (!canvas) return null
    const rect = canvas.getBoundingClientRect()
    const vp = viewportRef.current
    const x = (clientX - rect.left - vp.x) / vp.scale
    const y = (clientY - rect.top - vp.y) / vp.scale
    let best: string | null = null
    let bestD = HIT_R
    for (const [path, p] of layoutRef.current) {
      const d = Math.hypot(p.x - x, p.y - y)
      if (d <= bestD) {
        bestD = d
        best = path
      }
    }
    return best
  }, [])

  const onPointerDown = (e: React.PointerEvent<HTMLCanvasElement>): void => {
    e.currentTarget.setPointerCapture(e.pointerId)
    const path = nodeAt(e.clientX, e.clientY)
    dragRef.current = {
      mode: path ? 'node' : 'pan',
      path,
      startX: e.clientX,
      startY: e.clientY,
      moved: false,
    }
  }

  const onPointerMove = (e: React.PointerEvent<HTMLCanvasElement>): void => {
    const drag = dragRef.current
    if (!drag.mode) return
    const dx = e.clientX - drag.startX
    const dy = e.clientY - drag.startY
    if (Math.abs(dx) + Math.abs(dy) > 3) drag.moved = true
    if (drag.mode === 'pan') {
      viewportRef.current = {
        ...viewportRef.current,
        x: viewportRef.current.x + dx,
        y: viewportRef.current.y + dy,
      }
      drag.startX = e.clientX
      drag.startY = e.clientY
      drawRef.current()
      return
    }
    if (drag.mode === 'node' && drag.path && drag.moved) {
      const canvas = canvasRef.current
      if (!canvas) return
      const rect = canvas.getBoundingClientRect()
      const vp = viewportRef.current
      const p = layoutRef.current.get(drag.path)
      if (p) {
        p.x = (e.clientX - rect.left - vp.x) / vp.scale
        p.y = (e.clientY - rect.top - vp.y) / vp.scale
      }
      drawRef.current()
    }
  }

  const onPointerUp = (e: React.PointerEvent<HTMLCanvasElement>): void => {
    const drag = dragRef.current
    dragRef.current = { mode: null, path: null, startX: 0, startY: 0, moved: false }

    if (drag.mode === 'node' && !drag.moved && drag.path) onOpen(drag.path)
    e.currentTarget.releasePointerCapture(e.pointerId)
  }

  const onWheel = (e: React.WheelEvent<HTMLCanvasElement>): void => {
    const factor = e.deltaY < 0 ? 1.1 : 1 / 1.1
    const v = viewportRef.current
    const scale = Math.min(6, Math.max(0.2, v.scale * factor))

    const rect = e.currentTarget.getBoundingClientRect()
    const mx = e.clientX - rect.left
    const my = e.clientY - rect.top
    const k = scale / v.scale
    viewportRef.current = { scale, x: mx - (mx - v.x) * k, y: my - (my - v.y) * k }
    drawRef.current()
  }

  useEffect(() => {
    document.documentElement.classList.add('markdown-graph-open')
    const onKey = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') onClose()
    }
    window.addEventListener('keydown', onKey)
    return () => {
      document.documentElement.classList.remove('markdown-graph-open')
      window.removeEventListener('keydown', onKey)
    }
  }, [onClose])

  return (
    <div
      className="graph-overlay"
      role="dialog"
      aria-modal="true"
      aria-label={t('graph')}
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose()
      }}
    >
      <div className="graph-card">
        <div className="graph-head">
          <div className="graph-heading">
            <span className="graph-title">
              <V2Icon name="graph" size={16} />
              <span>{t('graph')}</span>
            </span>
            {graph?.truncated === true && (
              <span className="graph-truncated">
                {t('graphTruncated', { shown: graph.nodes.length, total: graph.totalNotes })}
              </span>
            )}
          </div>
          <button
            type="button"
            className="as-v2-modal-close graph-close"
            data-tip={t('graphClose')}
            aria-label={t('graphClose')}
            onClick={onClose}
          >
            <V2Icon name="close" size={15} />
          </button>
        </div>
        <div className="graph-body" ref={wrapRef}>
          {failed || (graph !== null && graph.nodes.length === 0) ? (
            <div className="as-v2-empty graph-empty">
              <V2Icon name="graph" size={28} />
              <span>{failed ? t('slashNoResults') : t('graphEmpty')}</span>
            </div>
          ) : graph !== null ? (
            <canvas
              ref={canvasRef}
              className="graph-canvas"
              onPointerDown={onPointerDown}
              onPointerMove={onPointerMove}
              onPointerUp={onPointerUp}
              onWheel={onWheel}
            />
          ) : null}
        </div>
      </div>
    </div>
  )
}
