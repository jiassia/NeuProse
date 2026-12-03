import React, { useEffect, useRef } from 'react'
import { Stage, Layer, Rect } from 'react-konva'
import type Konva from 'konva'
import type { RenderSlide } from '@neuprose/pptx-render'
import { fillToKonva } from './konva-adapter'
import { StaticNode } from './NodeBody'

const THUMB_W = 126

export const SlideThumb = React.memo(function SlideThumb({
  slide,
  images,
  width = THUMB_W,
  stageRef,
}: {
  slide: RenderSlide
  images: Map<string, HTMLImageElement>

  width?: number

  stageRef?: (stage: Konva.Stage | null) => void
}) {
  const scale = width / slide.widthPx
  const h = slide.heightPx * scale
  const innerRef = useRef<Konva.Stage | null>(null)

  useEffect(() => {
    const redraw = () => {
      for (const l of innerRef.current?.getLayers() ?? []) l.batchDraw()
    }
    document.fonts?.addEventListener?.('loadingdone', redraw)
    return () => document.fonts?.removeEventListener?.('loadingdone', redraw)
  }, [])
  return (
    <Stage
      ref={(s) => {
        innerRef.current = s
        stageRef?.(s)
      }}
      width={width}
      height={h}
      listening={false}
      style={{ pointerEvents: 'none' }}
    >
      <Layer scaleX={scale} scaleY={scale} listening={false}>
        <Rect
          x={0}
          y={0}
          width={slide.widthPx}
          height={slide.heightPx}
          {...bgFill(slide, images)}
        />
        {slide.nodes.map((n) => (
          <StaticNode key={n.id} node={n} images={images} />
        ))}
      </Layer>
    </Stage>
  )
})

function bgFill(slide: RenderSlide, images: Map<string, HTMLImageElement>) {
  const f = fillToKonva(slide.background, slide.widthPx, slide.heightPx, images)
  return Object.keys(f).length ? f : { fill: '#ffffff' }
}
