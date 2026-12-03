import React, { useEffect, useMemo, useRef, useState } from 'react'
import { Stage, Layer, Rect, Group } from 'react-konva'
import type { RenderNode, RenderSlide } from '@neuprose/pptx-render'
import type { ShapeKey } from '../../shared/ipc'
import { fillToKonva } from '../konva-adapter'
import { StaticNode } from '../NodeBody'

const MORPH_MS = 480

function clamp01(v: number): number {
  return Math.max(0, Math.min(1, v))
}

function easeMorph(t: number): number {
  const x = clamp01(t)
  return x < 0.5 ? 16 * x * x * x * x * x : 1 - Math.pow(-2 * x + 2, 5) / 2
}

function shortestAngleDelta(fromDeg: number, toDeg: number): number {
  return ((toDeg - fromDeg + 540) % 360) - 180
}

function lerp(a: number, b: number, t: number): number {
  return a + (b - a) * t
}

interface MorphPlan {

  fromOf: Map<string, RenderNode>

  leaving: RenderNode[]
}

function buildPlan(
  from: RenderSlide,
  to: RenderSlide,
  fromKeys: ShapeKey[],
  toKeys: ShapeKey[],
): MorphPlan {
  const keyOf = (keys: ShapeKey[]) => new Map(keys.map((k) => [k.sourceId, k]))
  const fk = keyOf(fromKeys)
  const tk = keyOf(toKeys)

  const bySpid = new Map<number, RenderNode[]>()
  const byName = new Map<string, RenderNode[]>()
  for (const n of from.nodes) {
    if (n.decoration) continue
    const k = fk.get(n.sourceId)
    if (!k) continue
    if (k.spid != null) {
      const arr = bySpid.get(k.spid) ?? []
      arr.push(n)
      bySpid.set(k.spid, arr)
    }
    if (k.name) {
      const arr = byName.get(k.name) ?? []
      arr.push(n)
      byName.set(k.name, arr)
    }
  }
  const used = new Set<RenderNode>()
  const take = (arr: RenderNode[] | undefined): RenderNode | null => {
    for (const n of arr ?? []) {
      if (!used.has(n)) {
        used.add(n)
        return n
      }
    }
    return null
  }
  const fromOf = new Map<string, RenderNode>()
  for (const n of to.nodes) {
    if (n.decoration) continue
    const k = tk.get(n.sourceId)
    if (!k) continue
    const match =
      (k.spid != null ? take(bySpid.get(k.spid)) : null) ??
      (k.name ? take(byName.get(k.name)) : null)
    if (match) fromOf.set(n.sourceId, match)
  }
  const leaving = from.nodes.filter((n) => !n.decoration && !used.has(n))
  return { fromOf, leaving }
}

export function MorphStage({
  from,
  to,
  fromKeys,
  toKeys,
  images,
  width,
  onDone,
}: {
  from: RenderSlide
  to: RenderSlide
  fromKeys: ShapeKey[]
  toKeys: ShapeKey[]
  images: Map<string, HTMLImageElement>
  width: number

  onDone: () => void
}) {
  const [t, setT] = useState(0)
  const onDoneRef = useRef(onDone)
  onDoneRef.current = onDone

  useEffect(() => {
    const reduced =
      typeof window !== 'undefined' &&
      typeof window.matchMedia === 'function' &&
      window.matchMedia('(prefers-reduced-motion: reduce)').matches
    if (reduced) {
      setT(1)
      onDoneRef.current()
      return undefined
    }
    let raf = 0
    const t0 = performance.now()
    const tick = () => {
      const u = (performance.now() - t0) / MORPH_MS
      if (u >= 1) {
        setT(1)
        onDoneRef.current()
      } else {
        setT(u)
        raf = requestAnimationFrame(tick)
      }
    }
    raf = requestAnimationFrame(tick)
    return () => cancelAnimationFrame(raf)
  }, [])

  const plan = useMemo(() => buildPlan(from, to, fromKeys, toKeys), [from, to, fromKeys, toKeys])

  const scale = width / to.widthPx
  const h = to.heightPx * scale
  const bg = fillToKonva(to.background, to.widthPx, to.heightPx, images)
  const u = clamp01(t)
  const q = easeMorph(u)

  const exitOpacity = 1 - clamp01(u / 0.45)
  const enterOpacity = clamp01((u - 0.2) / 0.8)

  return (
    <Stage width={width} height={h} listening={false} style={{ pointerEvents: 'none' }}>
      <Layer scaleX={scale} scaleY={scale} listening={false}>
        <Rect
          x={0}
          y={0}
          width={to.widthPx}
          height={to.heightPx}
          {...(Object.keys(bg).length ? bg : { fill: '#ffffff' })}
        />

        {plan.leaving.map((n) => (
          <Group key={`out-${n.id}`} opacity={exitOpacity} listening={false}>
            <StaticNode node={n} images={images} />
          </Group>
        ))}

        {to.nodes.map((n) => {
          if (n.decoration) return <StaticNode key={n.id} node={n} images={images} />
          const f = plan.fromOf.get(n.sourceId)
          if (!f) {
            return (
              <Group key={n.id} opacity={enterOpacity} listening={false}>
                <StaticNode node={n} images={images} />
              </Group>
            )
          }

          const b0 = f.box
          const b1 = n.box
          return (
            <Group
              key={n.id}
              x={lerp(b0.centerX, b1.centerX, q)}
              y={lerp(b0.centerY, b1.centerY, q)}
              offsetX={b1.centerX}
              offsetY={b1.centerY}
              scaleX={lerp(b0.w / Math.max(1, b1.w), 1, q)}
              scaleY={lerp(b0.h / Math.max(1, b1.h), 1, q)}
              rotation={lerp(shortestAngleDelta(b1.rotationDeg, b0.rotationDeg), 0, q)}
              listening={false}
            >
              <StaticNode node={n} images={images} />
            </Group>
          )
        })}
      </Layer>
    </Stage>
  )
}
