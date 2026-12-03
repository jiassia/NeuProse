import { useRef } from 'react'
import type { KeyboardEvent, PointerEvent } from 'react'
import type { Lang } from '@neuprose/i18n'

interface SplitResizerProps {
  lang: Lang
  value: number
  onChange: (value: number) => void
  min?: number
  max?: number
  hint?: string
  onDragStateChange?: (active: boolean) => void
  controls?: string
}

const labels = { zh: '调整源码与预览宽度', 'zh-TW': '調整原始碼與預覽寬度', en: 'Resize source and preview' }

export function SplitResizer({ lang, value, onChange, min = 15, max = 85, controls, hint, onDragStateChange }: SplitResizerProps) {
  const drag = useRef<{ id: number; initialX: number; initialValue: number; width: number } | null>(null)
  const clamp = (next: number) => Math.min(max, Math.max(min, next))
  const start = (event: PointerEvent<HTMLDivElement>) => {
    if (event.button !== 0 || drag.current) return
    const width = event.currentTarget.parentElement?.getBoundingClientRect().width ?? 0
    if (!(width > 0)) return
    event.currentTarget.focus()
    event.currentTarget.setPointerCapture(event.pointerId)
    onDragStateChange?.(true)
    drag.current = { id: event.pointerId, initialX: event.clientX, initialValue: value, width }
    event.preventDefault()
  }
  const move = (event: PointerEvent<HTMLDivElement>) => {
    const initial = drag.current
    if (initial?.id === event.pointerId) onChange(clamp(initial.initialValue + 100 * (event.clientX - initial.initialX) / initial.width))
  }
  const stop = (event: PointerEvent<HTMLDivElement>) => {
    if (drag.current?.id !== event.pointerId) return
    drag.current = null
    onDragStateChange?.(false)
    if (event.currentTarget.hasPointerCapture(event.pointerId)) event.currentTarget.releasePointerCapture(event.pointerId)
  }
  const adjust = (event: KeyboardEvent<HTMLDivElement>) => {
    const step = event.shiftKey ? 10 : 2
    const next = event.key === 'ArrowLeft' ? value - step : event.key === 'ArrowRight' ? value + step
      : event.key === 'Home' ? min : event.key === 'End' ? max : null
    if (next === null) return
    event.preventDefault()
    onChange(clamp(next))
  }

  return <div
    className="latex-split-resizer"
    role="separator"
    tabIndex={0}
    aria-label={labels[lang === 'zh' || lang === 'zh-TW' ? lang : 'en']}
    aria-orientation="vertical"
    aria-controls={controls}
    aria-valuemin={min}
    aria-valuemax={max}
    aria-valuenow={Math.round(clamp(value))}
    aria-valuetext={`${Math.round(clamp(value))}%`}
    title={hint ?? labels[lang === 'zh' || lang === 'zh-TW' ? lang : 'en']}
    onDoubleClick={() => onChange(clamp(50))}
    onKeyDown={adjust}
    onPointerDown={start}
    onPointerMove={move}
    onPointerUp={stop}
    onPointerCancel={stop}
    onLostPointerCapture={stop}
  />
}
