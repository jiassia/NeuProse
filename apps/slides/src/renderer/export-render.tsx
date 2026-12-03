import { prepareSlideEquations } from './equation-render'

import React from 'react'
import { createRoot } from 'react-dom/client'
import type Konva from 'konva'
import { Layer, Stage } from 'react-konva'
import type { RenderNode, RenderSlide } from '@neuprose/pptx-render'
import { SlideThumb } from './SlideThumb'
import { StaticNode } from './NodeBody'
import { rotatedBounds, type NodeRaster } from './export-svg'
import { assertSlideImagesReady } from './image-loader'

const EXPORT_PIXEL_RATIO = 2

export async function renderSlidesToPngBase64(
  slides: RenderSlide[],
  images: Map<string, HTMLImageElement>,
  pixelRatio: number = EXPORT_PIXEL_RATIO,
): Promise<string[]> {
  return renderSlidesToImageBase64(slides, images, { format: 'png', pixelRatio })
}

export async function renderSlidesToImageBase64(
  slides: RenderSlide[],
  images: Map<string, HTMLImageElement>,
  opts: { format?: 'png' | 'jpg'; pixelRatio?: number } = {},
): Promise<string[]> {
  const snapshotImages = new Map(images)
  assertSlideImagesReady(slides, snapshotImages)
  await prepareSlideEquations(slides)
  const format = opts.format ?? 'png'
  const pixelRatio = opts.pixelRatio ?? EXPORT_PIXEL_RATIO

  const container = document.createElement('div')
  container.style.cssText = 'position:fixed;left:-100000px;top:0;pointer-events:none;'
  document.body.appendChild(container)
  const root = createRoot(container)
  const out: string[] = []
  try {
    for (const slide of slides) {
      const stage = await new Promise<Konva.Stage>((resolve) => {
        root.render(
          <SlideThumb
            slide={slide}
            images={snapshotImages}
            width={slide.widthPx}
            stageRef={(s) => s && resolve(s)}
          />,
        )
      })

      await new Promise((r) => requestAnimationFrame(r))
      if (format === 'jpg') {

        const src = stage.toCanvas({ pixelRatio })
        const flat = document.createElement('canvas')
        flat.width = src.width
        flat.height = src.height
        const ctx = flat.getContext('2d')
        if (!ctx) throw new Error('JPEG export: no 2d context')
        ctx.fillStyle = '#fff'
        ctx.fillRect(0, 0, flat.width, flat.height)
        ctx.drawImage(src, 0, 0)
        out.push(flat.toDataURL('image/jpeg', 0.92).replace(/^data:image\/jpeg;base64,/, ''))
      } else {
        const dataUrl = stage.toDataURL({ mimeType: 'image/png', pixelRatio })
        out.push(dataUrl.replace(/^data:image\/png;base64,/, ''))
      }
    }
  } finally {
    root.unmount()
    container.remove()
  }
  return out
}

const NODE_RASTER_PAD = 48

export async function rasterizeSlideNode(
  node: RenderNode,
  slide: RenderSlide,
  images: Map<string, HTMLImageElement>,
  pixelRatio: number = EXPORT_PIXEL_RATIO,
): Promise<NodeRaster | null> {
  await prepareSlideEquations([{ ...slide, nodes: [node] }])
  const b = rotatedBounds(node.box)
  const x = Math.floor(b.x - NODE_RASTER_PAD)
  const y = Math.floor(b.y - NODE_RASTER_PAD)
  const w = Math.ceil(b.w + 2 * NODE_RASTER_PAD)
  const h = Math.ceil(b.h + 2 * NODE_RASTER_PAD)
  if (w < 1 || h < 1) return null
  const container = document.createElement('div')
  container.style.cssText = 'position:fixed;left:-100000px;top:0;pointer-events:none;'
  document.body.appendChild(container)
  const root = createRoot(container)
  try {
    const stage = await new Promise<Konva.Stage>((resolve) => {
      root.render(
        <Stage
          width={slide.widthPx}
          height={slide.heightPx}
          listening={false}
          ref={(s) => {
            if (s) resolve(s)
          }}
        >
          <Layer listening={false}>
            <StaticNode node={node} images={images} />
          </Layer>
        </Stage>,
      )
    })
    await new Promise((r) => requestAnimationFrame(r))
    const href = stage.toDataURL({ mimeType: 'image/png', pixelRatio, x, y, width: w, height: h })
    return { href, x, y, w, h }
  } finally {
    root.unmount()
    container.remove()
  }
}
