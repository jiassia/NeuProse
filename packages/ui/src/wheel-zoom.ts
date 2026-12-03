export const NOTCH = 60

const GAP_MS = 200

const DISCRETE_MS = 40

const REFRACTORY_MS = 200

const RISE = 1.5

type Flip = -1 | 0 | 1

export function createWheelPager(): { feed: (deltaY: number, now: number) => Flip } {

  let mode: 'accum' | 'notch' | 'swallow' = 'accum'
  let acc = 0
  let lastTime = -Infinity
  let lastSign = 0

  let rapidSeen = 0

  let vel1 = 0
  let vel2 = 0
  let flipTime = -Infinity

  const feed = (deltaY: number, now: number): Flip => {
    if (deltaY === 0) return 0
    const sign = deltaY > 0 ? 1 : -1
    const dt = now - lastTime
    const vel = Math.abs(deltaY) / Math.max(dt, 1)
    if (dt > GAP_MS || sign !== lastSign) {
      mode = 'accum'
      acc = 0
      rapidSeen = 0
    }
    lastTime = now
    lastSign = sign

    if (
      mode === 'swallow' &&
      now - flipTime > REFRACTORY_MS &&
      Math.max(vel1, vel2) > 0 &&
      vel >= Math.max(vel1, vel2) * RISE
    ) {
      mode = 'accum'
      acc = 0
      rapidSeen = 0
    }
    vel2 = vel1
    vel1 = vel
    if (mode === 'swallow') return 0

    const rapid = dt < DISCRETE_MS
    if (!rapid && Math.abs(deltaY) >= NOTCH && rapidSeen <= 1) {

      mode = 'notch'
      acc = 0
      rapidSeen = 0
      flipTime = now
      return sign
    }
    if (mode === 'notch') {
      if (rapid && ++rapidSeen >= 2) {

        mode = 'swallow'
      }

      return 0
    }
    if (rapid) rapidSeen++
    acc += deltaY
    if (Math.abs(acc) >= NOTCH) {
      mode = 'swallow'
      acc = 0
      flipTime = now
      return sign
    }
    return 0
  }

  return { feed }
}

export type ZoomWheelIntent = 'pinch' | 'zoom-in' | 'zoom-out' | null

export function createZoomWheelClassifier(): {
  feed: (
    ev: Pick<WheelEvent, 'deltaY' | 'deltaMode' | 'ctrlKey' | 'metaKey'>,
    now: number,
  ) => ZoomWheelIntent
} {
  const pager = createWheelPager()
  const feed = (
    ev: Pick<WheelEvent, 'deltaY' | 'deltaMode' | 'ctrlKey' | 'metaKey'>,
    now: number,
  ): ZoomWheelIntent => {
    if (ev.deltaY === 0) return null
    if (
      ev.deltaMode === 0 &&
      ev.ctrlKey &&
      !ev.metaKey &&
      !Number.isInteger(ev.deltaY) &&
      Math.abs(ev.deltaY) < NOTCH
    ) {
      return 'pinch'
    }
    if (ev.deltaMode !== 0) return ev.deltaY > 0 ? 'zoom-out' : 'zoom-in'
    const flip = pager.feed(ev.deltaY, now)
    return flip === 0 ? null : flip > 0 ? 'zoom-out' : 'zoom-in'
  }
  return { feed }
}

export function clampZoom(z: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, z))
}

export function notchStep(z: number, dir: 1 | -1, min: number, max: number): number {
  return clampZoom(Math.round(z * 100 + dir * 10) / 100, min, max)
}
