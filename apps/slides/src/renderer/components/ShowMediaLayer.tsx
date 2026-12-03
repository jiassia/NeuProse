import React, { useEffect, useRef, useState } from 'react'
import type { PictureRenderNode, RenderSlide } from '@neuprose/pptx-render'
import type { MediaCommand } from '../animation-play'

export function ShowMediaLayer({
  slide,
  slideIndex,
  width,
  commands,
  epoch,
  mediaBase,
  muted = false,
  interactive = true,
  hiddenIds,
}: {
  slide: RenderSlide
  slideIndex: number
  width: number
  commands: MediaCommand[]

  epoch: number

  mediaBase: number

  muted?: boolean
  /** false = clicks fall through (presenter stage keeps its ink tools) */
  interactive?: boolean

  hiddenIds?: ReadonlySet<string>
}) {
  const k = width / slide.widthPx
  const nodes = slide.nodes.filter(
    (n): n is PictureRenderNode => n.type === 'picture' && !!(n as PictureRenderNode).media,
  )
  const [urls, setUrls] = useState<Record<string, { kind: 'video' | 'audio'; dataUrl: string }>>({})
  const [playing, setPlaying] = useState<Record<string, boolean>>({})
  const els = useRef(new Map<string, HTMLMediaElement>())
  useEffect(() => {
    let cancelled = false
    setUrls({})
    setPlaying({})
    for (const n of nodes) {
      void window.slidesApi.getMediaData(slideIndex, n.sourceId).then((d) => {
        if (!cancelled && d) setUrls((u) => ({ ...u, [n.sourceId]: d }))
      })
    }
    return () => {
      cancelled = true
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [slideIndex])

  const applied = useRef(0)
  const seenEpoch = useRef<number | null>(null)
  useEffect(() => {
    if (seenEpoch.current !== epoch) {
      seenEpoch.current = epoch
      applied.current = Math.max(Math.min(applied.current, commands.length), mediaBase)
    }
    while (applied.current < commands.length) {
      const c = commands[applied.current]!
      const el = els.current.get(c.sourceId)
      if (!el) {
        if (!nodes.some((n) => n.sourceId === c.sourceId)) {
          applied.current++
          continue
        }
        return
      }
      runMediaCommand(el, c.effect)
      applied.current++
    }
  }, [commands, epoch, mediaBase, urls, nodes])

  if (!nodes.length) return null
  const toggle = (el: HTMLMediaElement | null) => {
    if (!el) return
    if (el.paused) void el.play()
    else el.pause()
  }
  const ref = (id: string) => (el: HTMLMediaElement | null) => {
    if (el) els.current.set(id, el)
    else els.current.delete(id)
  }
  return (
    <>
      {nodes.map((n) => {
        const media = urls[n.sourceId]
        if (!media) return null
        const style: React.CSSProperties = {
          position: 'absolute',
          left: n.box.x * k,
          top: n.box.y * k,
          width: n.box.w * k,
          height: n.box.h * k,
          cursor: interactive ? 'pointer' : undefined,
          pointerEvents: interactive ? undefined : 'none',
        }
        const isPlaying = !!playing[n.sourceId]
        const onPlay = () => setPlaying((p) => ({ ...p, [n.sourceId]: true }))
        const onPause = () => setPlaying((p) => ({ ...p, [n.sourceId]: false }))
        if (media.kind === 'video') {
          return (
            <video
              key={n.sourceId}
              ref={ref(n.sourceId)}
              src={media.dataUrl}
              style={style}
              playsInline
              muted={muted}
              onClick={(e) => {
                e.stopPropagation()
                toggle(e.currentTarget)
              }}
              onPlay={onPlay}
              onPause={onPause}
            />
          )
        }
        if (hiddenIds?.has(n.sourceId)) {
          return (
            <audio
              key={n.sourceId}
              ref={ref(n.sourceId)}
              src={media.dataUrl}
              muted={muted}
              onPlay={onPlay}
              onPause={onPause}
            />
          )
        }

        return (
          <div
            key={n.sourceId}
            style={{ ...style, display: 'flex', alignItems: 'center', justifyContent: 'center' }}
            onClick={(e) => {
              e.stopPropagation()
              toggle(els.current.get(n.sourceId) ?? null)
            }}
          >
            <audio
              ref={ref(n.sourceId)}
              src={media.dataUrl}
              muted={muted}
              onPlay={onPlay}
              onPause={onPause}
            />
            <span
              style={{
                fontSize: Math.min(n.box.w, n.box.h) * k * 0.4,
                lineHeight: 1,
                opacity: 0.85,
              }}
            >
              {isPlaying ? '\u23F8' : '\u25B6'}
            </span>
          </div>
        )
      })}
    </>
  )
}

export function runMediaCommand(el: HTMLMediaElement, effect: MediaCommand['effect']): void {
  switch (effect) {
    case 'mediaPlay':
      el.currentTime = 0
      void el.play().catch(() => {})
      break
    case 'mediaPause':
      if (el.paused) void el.play().catch(() => {})
      else el.pause()
      break
    case 'mediaStop':
      el.pause()
      el.currentTime = 0
      break
  }
}
