import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { Stage, Layer, Rect, Group } from 'react-konva'
import type { Context } from 'konva/lib/Context'
import type { RenderNode, RenderSlide, ShapeRenderNode } from '@neuprose/pptx-render'
import type { AnimationItem } from '../../shared/ipc'
import {
  buildSteps,
  computeMediaCommands,
  computeNodeStates,
  parseParaStateKey,
  type AnimStep,
  type MediaCommand,
  type NodeAnimState,
} from '../animation-play'
import { useI18n } from '../i18n/locale'
import { fillToKonva } from '../konva-adapter'
import { StaticNode } from '../NodeBody'

export interface AnimPlayer {

  states: Map<string, NodeAnimState>

  mediaCmds: MediaCommand[]

  mediaBase: number

  playing: boolean

  pending: boolean

  played: number

  epoch: number

  advance: () => boolean

  load: (items: AnimationItem[], mode: 'fresh' | 'all') => void

  seek: (
    items: AnimationItem[],
    played: number,
    playing: boolean,
    media?: 'keep' | 'fresh' | 'all',
  ) => void
}

export function useAnimPlayer(canvasHpx: number, canvasWpx?: number): AnimPlayer {
  const [state, setState] = useState<{
    steps: AnimStep[]
    played: number
    startedAt: number | null
    epoch: number
    mediaBase: number
  }>({ steps: [], played: 0, startedAt: null, epoch: 0, mediaBase: 0 })
  const [elapsed, setElapsed] = useState(0)
  const stateRef = useRef(state)

  const commitState = useCallback(
    (
      updater:
        | typeof state
        | ((prev: typeof state) => typeof state),
    ) => {
      const next = typeof updater === 'function' ? updater(stateRef.current) : updater
      stateRef.current = next
      setState(next)
      return next
    },
    [],
  )

  useEffect(() => {
    if (state.startedAt == null) return
    const activeEpoch = state.epoch
    const activePlayed = state.played
    const activeStartedAt = state.startedAt
    let raf = 0
    const tick = () => {
      if (
        stateRef.current.epoch !== activeEpoch ||
        stateRef.current.played !== activePlayed ||
        stateRef.current.startedAt !== activeStartedAt
      ) {
        return
      }
      const t = performance.now() - activeStartedAt
      const total = state.steps[activePlayed]?.totalMs ?? 0
      if (t >= total) {
        commitState({ ...stateRef.current, played: activePlayed + 1, startedAt: null })
      } else {
        setElapsed(t)
        raf = requestAnimationFrame(tick)
      }
    }
    raf = requestAnimationFrame(tick)
    return () => cancelAnimationFrame(raf)
  }, [state, commitState])

  const load = useCallback(
    (items: AnimationItem[], mode: 'fresh' | 'all') => {
      const steps = buildSteps(items)
      setElapsed(0)
      commitState((s) =>
        mode === 'all'
          ? {
              steps,
              played: steps.length,
              startedAt: null,
              epoch: s.epoch + 1,
              mediaBase: computeMediaCommands(steps, steps.length, null).length,
            }
          : {
              steps,
              played: 0,
              startedAt: steps[0]?.auto ? performance.now() : null,
              epoch: s.epoch + 1,
              mediaBase: 0,
            },
      )
    },
    [commitState],
  )

  const seek = useCallback(
    (
      items: AnimationItem[],
      played: number,
      playing: boolean,
      media: 'keep' | 'fresh' | 'all' = 'all',
    ) => {
      const steps = buildSteps(items)
      setElapsed(0)
      commitState((s) => {
        const p = Math.max(0, Math.min(played, steps.length))
        return {
          steps,
          played: p,
          startedAt: playing && p < steps.length ? performance.now() : null,
          epoch: s.epoch + 1,
          mediaBase:
            media === 'keep'
              ? s.mediaBase
              : media === 'fresh'
                ? 0
                : computeMediaCommands(steps, p, null).length,
        }
      })
    },
    [commitState],
  )

  const advance = useCallback((): boolean => {
    const s = stateRef.current
    if (s.startedAt != null) {

      commitState({ ...s, played: s.played + 1, startedAt: null })
      return true
    }
    if (s.played < s.steps.length) {
      setElapsed(0)
      commitState({ ...s, startedAt: performance.now() })
      return true
    }
    return false
  }, [commitState])

  const states = useMemo(
    () =>
      computeNodeStates(
        state.steps,
        state.played,
        state.startedAt != null ? elapsed : null,
        canvasHpx,
        canvasWpx ?? (canvasHpx * 16) / 9,
      ),
    [state, elapsed, canvasHpx, canvasWpx],
  )

  const mediaCmds = useMemo(
    () => computeMediaCommands(state.steps, state.played, state.startedAt != null ? elapsed : null),
    [state, elapsed],
  )

  return {
    states,
    mediaCmds,
    mediaBase: state.mediaBase,
    playing: state.startedAt != null,
    pending: state.played < state.steps.length,
    played: state.played,
    epoch: state.epoch,
    advance,
    load,
    seek,
  }
}

export function AnimatedSlideStage({
  slide,
  images,
  width,
  states,
}: {
  slide: RenderSlide
  images: Map<string, HTMLImageElement>
  width: number
  states: Map<string, NodeAnimState>
}) {
  const scale = width / slide.widthPx
  const h = slide.heightPx * scale
  const bg = fillToKonva(slide.background, slide.widthPx, slide.heightPx, images)

  const paraStates = new Map<string, Array<{ para: number; st: NodeAnimState }>>()
  for (const [key, st] of states) {
    const pk = parseParaStateKey(key)
    if (!pk) continue
    const arr = paraStates.get(pk.sourceId) ?? []
    arr.push({ para: pk.para, st })
    paraStates.set(pk.sourceId, arr)
  }
  return (
    <Stage width={width} height={h} listening={false} style={{ pointerEvents: 'none' }}>
      <Layer scaleX={scale} scaleY={scale} listening={false}>
        <Rect
          x={0}
          y={0}
          width={slide.widthPx}
          height={slide.heightPx}
          {...(Object.keys(bg).length ? bg : { fill: '#ffffff' })}
        />
        {slide.nodes.map((n) => (
          <AnimNode
            key={n.id}
            node={n}
            images={images}
            st={n.decoration ? undefined : states.get(n.sourceId)}
            paraSts={n.decoration ? undefined : paraStates.get(n.sourceId)}
          />
        ))}
      </Layer>
    </Stage>
  )
}

export function AnimPreviewOverlay({
  slide,
  images,
  items,
  onDone,
}: {
  slide: RenderSlide
  images: Map<string, HTMLImageElement>
  items: AnimationItem[]
  onDone: () => void
}) {
  const { t } = useI18n()
  const player = useAnimPlayer(slide.heightPx, slide.widthPx)
  const loadRef = useRef(player.load)
  loadRef.current = player.load
  useEffect(() => {
    loadRef.current(items, 'fresh')

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  useEffect(() => {
    if (player.playing) return
    const t = window.setTimeout(
      () => {
        if (!player.advance()) onDone()
      },
      player.pending ? 350 : 600,
    )
    return () => window.clearTimeout(t)
  }, [player.playing, player.pending, player.advance, onDone]) // eslint-disable-line react-hooks/exhaustive-deps

  return (
    <div className="anim-preview-overlay" onClick={onDone} data-tip={t('paneAnimClickToEnd')}>
      <AnimatedSlideStage
        slide={slide}
        images={images}
        width={slide.widthPx}
        states={player.states}
      />
    </div>
  )
}

function stateGroupProps(st: NodeAnimState, cx: number, cy: number) {
  return {
    x: cx + st.dx,
    y: cy + st.dy,
    offsetX: cx,
    offsetY: cy,
    scaleX: st.scale * st.scaleX,
    scaleY: st.scale,
    rotation: st.rotationDeg,
    opacity: st.opacity,
    listening: false as const,
  }
}

function wipedRect(
  clip: NonNullable<NodeAnimState['clip']>,
  rect: { x: number; y: number; w: number; h: number },
  margin = 0,
): { x: number; y: number; w: number; h: number } {
  if (clip.mode === 'left' || clip.mode === 'right') {
    const visW = rect.w * clip.t
    if (clip.mode === 'left') {
      return { x: rect.x - margin, y: rect.y - margin, w: visW + margin, h: rect.h + 2 * margin }
    }
    return {
      x: rect.x + (rect.w - visW),
      y: rect.y - margin,
      w: visW + margin,
      h: rect.h + 2 * margin,
    }
  }
  const visH = rect.h * clip.t
  if (clip.mode === 'top') {
    return { x: rect.x - margin, y: rect.y - margin, w: rect.w + 2 * margin, h: visH + margin }
  }
  if (clip.mode === 'mid') {
    return {
      x: rect.x - margin,
      y: rect.y + (rect.h - visH) / 2,
      w: rect.w + 2 * margin,
      h: visH,
    }
  }
  return {
    x: rect.x - margin,
    y: rect.y + (rect.h - visH),
    w: rect.w + 2 * margin,
    h: visH + margin,
  }
}

function paragraphSpans(node: RenderNode): Array<{ y0: number; y1: number }> {
  const text = (node as ShapeRenderNode).text
  if (!text) return []
  const base = node.box.y + text.insets.t
  const spans: Array<{ y0: number; y1: number }> = []
  for (const ln of text.lines) {
    const y0 = base + ln.top
    const y1 = y0 + ln.height
    if (ln.paraStart === false && spans.length) {
      spans[spans.length - 1]!.y1 = Math.max(spans[spans.length - 1]!.y1, y1)
    } else {
      spans.push({ y0, y1 })
    }
  }
  return spans
}

function AnimNode({
  node,
  images,
  st,
  paraSts,
}: {
  node: RenderNode
  images: Map<string, HTMLImageElement>
  st?: NodeAnimState

  paraSts?: Array<{ para: number; st: NodeAnimState }>
}) {
  const b = node.box
  const spans = paraSts?.length ? paragraphSpans(node) : []

  const active = (paraSts ?? []).filter((p) => spans[p.para]).sort((x, y) => x.para - y.para)
  const cx = b.x + b.w / 2
  const cy = b.y + b.h / 2
  const m = Math.max(20, b.h * 0.1)

  if (!active.length) {
    if (!st) return <StaticNode node={node} images={images} />
    if (st.hidden) return null
    const clip = st.clip
    const clipFunc =
      clip != null
        ? (ctx: Context) => {

            const r = wipedRect(clip, { x: b.x, y: b.y, w: b.w, h: b.h }, m)
            ctx.rect(r.x, r.y, r.w, r.h)
          }
        : undefined
    return (
      <Group {...stateGroupProps(st, cx, cy)} clipFunc={clipFunc}>
        <StaticNode node={node} images={images} />
      </Group>
    )
  }

  if (st?.hidden) return null
  return (
    <Group {...(st ? stateGroupProps(st, cx, cy) : { listening: false as const })}>
      <Group
        listening={false}
        clipFunc={(ctx: Context) => {
          let y = b.y - m
          for (const p of active) {
            const s = spans[p.para]!
            if (s.y0 > y) ctx.rect(b.x - m, y, b.w + 2 * m, s.y0 - y)
            y = Math.max(y, s.y1)
          }
          const end = b.y + b.h + m
          if (end > y) ctx.rect(b.x - m, y, b.w + 2 * m, end - y)
        }}
      >
        <StaticNode node={node} images={images} />
      </Group>
      {active
        .filter((p) => !p.st.hidden)
        .map((p) => {
          const s = spans[p.para]!
          const cyP = (s.y0 + s.y1) / 2
          return (
            <Group
              key={p.para}
              {...stateGroupProps(p.st, cx, cyP)}
              clipFunc={(ctx: Context) => {

                const r = p.st.clip
                  ? wipedRect(p.st.clip, { x: b.x, y: s.y0, w: b.w, h: s.y1 - s.y0 })
                  : { x: b.x, y: s.y0, w: b.w, h: s.y1 - s.y0 }
                ctx.rect(r.x - (p.st.clip ? 0 : m), r.y, r.w + (p.st.clip ? 0 : 2 * m), r.h)
              }}
            >
              <StaticNode node={node} images={images} />
            </Group>
          )
        })}
    </Group>
  )
}
