import React, { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { clampMenuPosition } from '@neuprose/ui'
import { useEscOverlay } from '../esc-overlay'
import { isLineDrawKind } from '../draw-shape'
import { SHAPE_GALLERY } from '../insert-presets'
import { ShapePreview } from './gallery-previews'

const CHANGE_SHAPE_GALLERY = SHAPE_GALLERY.map((group) => ({
  group,
  shapes: group.shapes.filter((s) => !isLineDrawKind(s.prst)),
})).filter((entry) => entry.shapes.length > 0)

interface Props {
  x: number
  y: number
  onPick: (prst: string) => void
  onClose: () => void
}

export function ShapeGalleryContent({
  onPick,
  includeLines = false,
}: Pick<Props, 'onPick'> & { includeLines?: boolean }) {

  const gallery = includeLines
    ? SHAPE_GALLERY
    : CHANGE_SHAPE_GALLERY.map(({ group, shapes }) => ({ group: group.group, shapes }))
  return (
    <div className="rb-shape-gallery">
      {gallery.map(({ group, shapes }, index) => (
        <div key={index}>
          <div className="rb-drop-title">{group}</div>
          <div className="rb-shape-grid">
            {shapes.map((s) => (
              <button
                key={s.prst}
                className="rb-shape-cell"
                data-prst={s.prst}
                data-tip={s.label}
                aria-label={s.label}
                onClick={() => onPick(s.prst)}
              >
                <ShapePreview prst={s.prst} size={18} />
              </button>
            ))}
          </div>
        </div>
      ))}
    </div>
  )
}

export function ShapeGalleryPopover({ x, y, onPick, onClose }: Props) {
  useEscOverlay(true)
  const ref = useRef<HTMLDivElement>(null)
  const [boxStyle, setBoxStyle] = useState<React.CSSProperties>({ left: x, top: y })

  useLayoutEffect(() => {
    const el = ref.current
    if (!el) return
    const r = el.getBoundingClientRect()
    const box = clampMenuPosition(
      { x, y },
      { width: r.width, height: r.height },
      { width: window.innerWidth, height: window.innerHeight },
    )
    setBoxStyle({
      left: box.left,
      top: box.top,
      maxWidth: box.maxWidth,
      maxHeight: box.maxHeight,
      transformOrigin: box.transformOrigin,
    })
  }, [x, y])

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose()
    }
    const onDown = (e: MouseEvent) => {
      if (!ref.current?.contains(e.target as Node)) onClose()
    }
    window.addEventListener('keydown', onKey)
    window.addEventListener('mousedown', onDown)
    window.addEventListener('blur', onClose)
    return () => {
      window.removeEventListener('keydown', onKey)
      window.removeEventListener('mousedown', onDown)
      window.removeEventListener('blur', onClose)
    }
  }, [onClose])

  return (
    <div
      ref={ref}
      className="as-v2-menu ctx-menu shape-gallery-pop"
      style={boxStyle}
      onContextMenu={(e) => e.preventDefault()}
    >
      <ShapeGalleryContent
        onPick={(prst) => {
          onClose()
          onPick(prst)
        }}
      />
    </div>
  )
}
