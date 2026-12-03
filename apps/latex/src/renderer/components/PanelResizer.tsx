import { useRef, type PointerEvent } from 'react'

type Axis = 'horizontal' | 'vertical'

export function PanelResizer({ label, axis, size, min, max, controls, inverse = false, onDragStateChange, onResize }: {
  label: string; axis: Axis; size: number; min: number; max: number; controls: string; inverse?: boolean; onDragStateChange?: (active: boolean) => void; onResize: (size: number) => void
}) {
  const drag = useRef<{ pointer: number; position: number; size: number } | null>(null)
  const pos = (event: PointerEvent<HTMLDivElement>) => axis === 'horizontal' ? event.clientX : event.clientY
  const update = (next: number) => onResize(Math.round(Math.max(min, Math.min(max, next))))
  return <div className={`latex-panel-resizer latex-panel-resizer-${axis}`} role="separator" tabIndex={0}
    aria-label={label} aria-orientation={axis === 'horizontal' ? 'vertical' : 'horizontal'} aria-controls={controls}
    aria-valuenow={size} aria-valuemin={min} aria-valuemax={max}
    onPointerDown={(event) => {
      if (event.button !== 0 || !event.isPrimary) return
      drag.current = { pointer: event.pointerId, position: pos(event), size }
      event.currentTarget.setPointerCapture(event.pointerId)
      onDragStateChange?.(true)
      event.preventDefault()
    }}
    onPointerMove={(event) => {
      const start = drag.current
      if (start?.pointer === event.pointerId) update(start.size + (pos(event) - start.position) * (inverse ? -1 : 1))
    }}
    onLostPointerCapture={() => { drag.current = null; onDragStateChange?.(false) }}
    onKeyDown={(event) => {
      const step = event.shiftKey ? 36 : 12
      const less = axis === 'horizontal' ? 'ArrowLeft' : 'ArrowUp'
      const more = axis === 'horizontal' ? 'ArrowRight' : 'ArrowDown'
      if (![less, more, 'Home', 'End'].includes(event.key)) return
      event.preventDefault()
      update(event.key === 'Home' ? min : event.key === 'End' ? max : size + (event.key === less ? -step : step) * (inverse ? -1 : 1))
    }} />
}
