import React, { useEffect, useLayoutEffect, useRef, useState } from 'react'
import type Konva from 'konva'
import type { RenderSlide } from '@neuprose/pptx-render'
import { SlideThumb } from '../SlideThumb'
import { collectSlideImageUrls, createImageLoader } from '../image-loader'
import { revealDraft } from './draft-reveal'
type Images = Map<string, HTMLImageElement>

// IPC clones the render trees even for a status-only update. Compare just the
// mounted pages, without serializing image URLs or retaining previous drafts.
function sameTree(a: unknown, b: unknown): boolean {
  if (a === b) return true
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false
  if (Array.isArray(a)) {
    return Array.isArray(b) && a.length === b.length && a.every((v, i) => sameTree(v, b[i]))
  }
  if (Array.isArray(b)) return false
  const left = a as Record<string, unknown>
  const right = b as Record<string, unknown>
  const keys = Object.keys(left)
  return (
    keys.length === Object.keys(right).length &&
    keys.every((k) => Object.hasOwn(right, k) && sameTree(left[k], right[k]))
  )
}

function usePageImages(slide: RenderSlide) {
  const decoded = useRef<Images>(new Map())
  const [images, setImages] = useState<Images>(() => new Map())
  useEffect(() => {
    const urls = collectSlideImageUrls([slide])
    const before = decoded.current.size
    for (const key of decoded.current.keys()) {
      if (!urls.delete(key)) decoded.current.delete(key)
    }
    if (decoded.current.size !== before) setImages(new Map(decoded.current))
    if (!urls.size) return
    const loader = createImageLoader((entries) => {
      for (const [key, value] of entries) decoded.current.set(key, value)
      setImages(new Map(decoded.current))
    })
    loader.load(urls)
    return () => loader.dispose()
  }, [slide])
  return images
}

interface Props {
  slide: RenderSlide
  width: number
  motion?: 'enter' | 'follow'
}

export const NativeDraftSheet = React.memo(
  function NativeDraftSheet({ slide, width, motion }: Props) {
    const images = usePageImages(slide)
    const stage = useRef<Konva.Stage | null>(null)
    const pending = useRef(motion === 'enter')
    const following = !!motion
    useLayoutEffect(() => {
      if (!following || !pending.current || !slide.nodes.length || !stage.current) return
      // Let the viewport settle before first paint. Resizes and content
      // replacements after that paint end the reveal without replaying it.
      let stop: (() => void) | undefined
      let cancelled = false
      queueMicrotask(() => {
        if (cancelled) return
        pending.current = false
        if (stage.current) stop = revealDraft(stage.current, slide)
      })
      return () => {
        cancelled = true
        stop?.()
      }
    }, [following, width, slide, images])
    return (
      <SlideThumb
        slide={slide}
        images={images}
        width={width}
        stageRef={(s) => { stage.current = s }}
      />
    )
  },
  // 'enter' is consumed only at mount. A status update must not interrupt a running reveal.
  (prev, next) =>
    prev.width === next.width && !!prev.motion === !!next.motion && sameTree(prev.slide, next.slide),
)
