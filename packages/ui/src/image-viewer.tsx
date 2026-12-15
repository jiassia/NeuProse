import { useCallback, useEffect, useRef, useState } from 'react'
import type { MouseEvent as ReactMouseEvent, ReactNode } from 'react'
import { Download, Maximize, X, ZoomIn, ZoomOut } from 'lucide-react'
import type { Lang } from '@neuprose/i18n'
import { useImageViewerFocus } from './image-viewer-focus'
import { IMAGE_VIEWER_TITLES } from './strings-image-viewer'

const CLOSE_CONTROL = '[data-imgview-close]'

export interface ImageViewerLabels {
  zoomIn: string
  zoomOut: string
  actualSize: string
  fitToWindow: string
  save: string
  close: string
}

const MIN_SCALE = 0.05
const MAX_SCALE = 16
const STEP = 1.25

const FIT_PAD = 48
const BAR_HEIGHT = 56

export function ImageViewer({
  src,
  alt,
  labels,
  onClose,
  onSave,
  lang = 'en',
  ariaLabel,
}: {
  src: string
  alt?: string
  labels: ImageViewerLabels
  onClose: () => void
  onSave?: () => void

  lang?: Lang
  ariaLabel?: string
}) {
  const [natural, setNatural] = useState<{ w: number; h: number } | null>(null)
  const [scale, setScale] = useState(1)
  const [fit, setFit] = useState(true)
  const [offset, setOffset] = useState({ x: 0, y: 0 })
  const drag = useRef<{ x: number; y: number; ox: number; oy: number } | null>(null)
  const [dragging, setDragging] = useState(false)
  const imgRef = useRef<HTMLImageElement>(null)

  const measure = useCallback(() => {
    const el = imgRef.current
    if (el?.complete && el.naturalWidth) setNatural({ w: el.naturalWidth, h: el.naturalHeight })
  }, [])
  useEffect(() => {
    setNatural(null)
    measure()
  }, [src, measure])

  const fitScale = useCallback(() => {
    if (!natural) return 1
    const w = window.innerWidth - FIT_PAD * 2
    const h = window.innerHeight - FIT_PAD * 2 - BAR_HEIGHT
    return Math.min(1, w / natural.w, h / natural.h)
  }, [natural])

  useEffect(() => {
    if (!fit) return
    setScale(fitScale())
    setOffset({ x: 0, y: 0 })
    const onResize = () => setScale(fitScale())
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [fit, fitScale])

  const clamp = (v: number) => Math.min(MAX_SCALE, Math.max(MIN_SCALE, v))
  const zoomTo = useCallback((next: number) => {
    setFit(false)
    setScale(clamp(next))
  }, [])

  const zoomBy = useCallback((factor: number) => {
    setFit(false)
    setScale((s) => clamp(s * factor))
  }, [])

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === '+' || e.key === '=') zoomBy(STEP)
      else if (e.key === '-') zoomBy(1 / STEP)
      else if (e.key === '0') {
        setOffset({ x: 0, y: 0 })
        zoomTo(1)
      } else return
      e.preventDefault()
      e.stopPropagation()
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [zoomBy, zoomTo])

  const focus = useImageViewerFocus(onClose, CLOSE_CONTROL)

  const { ref } = focus
  useEffect(() => {
    const el = ref.current
    if (!el) return
    function zoom(event: WheelEvent) {
      event.preventDefault()
      event.stopPropagation()
      zoomBy(Math.exp(-event.deltaY * 0.002))
    }
    el.addEventListener('wheel', zoom, { passive: false })
    return () => el.removeEventListener('wheel', zoom)
  }, [ref, zoomBy])

  const onMouseDown = (e: ReactMouseEvent) => {
    if (e.button !== 0) return
    e.preventDefault()
    drag.current = { x: e.clientX, y: e.clientY, ox: offset.x, oy: offset.y }
    setDragging(true)
  }
  useEffect(() => {
    if (!dragging) return
    const onMove = (e: MouseEvent) => {
      const d = drag.current
      if (d) setOffset({ x: d.ox + e.clientX - d.x, y: d.oy + e.clientY - d.y })
    }
    const onUp = () => {
      drag.current = null
      setDragging(false)
    }
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', onUp)
    return () => {
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', onUp)
    }
  }, [dragging])

  const button = (
    label: string,
    onClick: () => void,
    icon: ReactNode,
    active = false,
    extra: { 'data-imgview-close'?: true } = {},
  ) => (
    <button
      type="button"
      className={`gs-imgview-btn${active ? ' active' : ''}`}
      aria-label={label}
      title={label}
      onClick={onClick}
      {...extra}
    >
      {icon}
    </button>
  )

  return (
    <div
      className="gs-imgview-mask"
      role="dialog"
      aria-modal="true"
      aria-label={ariaLabel ?? IMAGE_VIEWER_TITLES[lang]}
      tabIndex={-1}
      ref={focus.ref}
      onKeyDown={focus.onKeyDown}
      onBlur={focus.onBlur}
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose()
      }}
    >
      <div className="gs-imgview-bar" onClick={(e) => e.stopPropagation()}>
        {button(
          labels.zoomOut,
          () => zoomBy(1 / STEP),
          <ZoomOut size={16} strokeWidth={1.75} aria-hidden="true" />,
        )}
        <span className="gs-imgview-zoom">{Math.round(scale * 100)}%</span>
        {button(
          labels.zoomIn,
          () => zoomBy(STEP),
          <ZoomIn size={16} strokeWidth={1.75} aria-hidden="true" />,
        )}
        <span className="gs-imgview-sep" />
        {button(
          labels.actualSize,
          () => {
            setOffset({ x: 0, y: 0 })
            zoomTo(1)
          },
          <span className="gs-imgview-11">1:1</span>,
          !fit && scale === 1,
        )}
        {button(
          labels.fitToWindow,
          () => setFit(true),
          <Maximize size={16} strokeWidth={1.75} aria-hidden="true" />,
          fit,
        )}
        {onSave && (
          <>
            <span className="gs-imgview-sep" />
            {button(
              labels.save,
              onSave,
              <Download size={16} strokeWidth={1.75} aria-hidden="true" />,
            )}
          </>
        )}
        <span className="gs-imgview-sep" />
        {button(
          labels.close,
          onClose,
          <X size={16} strokeWidth={1.75} aria-hidden="true" />,
          false,
          { 'data-imgview-close': true },
        )}
      </div>
      <img
        className={`gs-imgview-img${dragging ? ' dragging' : ''}`}
        src={src}
        alt={alt ?? ''}
        ref={imgRef}
        draggable={false}
        onLoad={measure}
        onMouseDown={onMouseDown}
        onClick={(e) => e.stopPropagation()}
        style={{
          width: natural ? natural.w : undefined,
          height: natural ? natural.h : undefined,
          transform: `translate(${offset.x}px, ${offset.y}px) scale(${scale})`,
          visibility: natural ? 'visible' : 'hidden',
        }}
      />
    </div>
  )
}
