import { SelectionControl } from '@univerjs/sheets-ui'

export const COPY_ANIMATION_IDLE_MS = 60_000

export interface AntLineControl {
  _startAntLineAnimation: () => void
  _stopAntLineAnimation: () => void
  _disposed?: boolean
}

export interface CopyAnimationIdleOptions {

  idleMs?: number

  isVisible?: () => boolean

  now?: () => number
}

export class CopyAnimationIdle {
  private readonly idleMs: number
  private readonly isVisible: () => boolean
  private readonly now: () => number

  private readonly tracked = new Set<WeakRef<AntLineControl>>()

  private readonly seen = new WeakSet<AntLineControl>()

  private readonly running = new WeakMap<AntLineControl, boolean>()

  private lastInteraction: number

  private hiddenAt = 0

  constructor(options: CopyAnimationIdleOptions = {}) {
    this.idleMs = options.idleMs ?? COPY_ANIMATION_IDLE_MS
    this.isVisible = options.isVisible ?? (() => !document.hidden)
    this.now = options.now ?? (() => Date.now())
    this.lastInteraction = this.now()
  }

  get animating(): boolean {
    return this.isVisible() && this.now() - this.lastInteraction < this.idleMs
  }

  frame(control: AntLineControl, start: () => void): void {
    if (!this.seen.has(control)) {

      this.seen.add(control)
      this.tracked.add(new WeakRef(control))
      this.lastInteraction = this.now()
    }
    if (!this.animating) {
      this.running.set(control, false)
      return
    }
    this.running.set(control, true)
    start()
  }

  resume(): void {
    this.lastInteraction = this.now()
    for (const ref of this.tracked) {
      const control = ref.deref()
      if (!control || control._disposed) {
        this.tracked.delete(ref)
        continue
      }
      if (this.running.get(control)) continue

      control._startAntLineAnimation()
    }
  }

  pause(): void {
    for (const ref of this.tracked) {
      const control = ref.deref()
      if (!control || control._disposed) {
        this.tracked.delete(ref)
        continue
      }
      this.running.set(control, false)
      control._stopAntLineAnimation()
    }
  }

  away(): void {
    this.hiddenAt = this.now()
    this.pause()
  }

  back(): void {
    if (this.now() - this.hiddenAt < this.idleMs) this.resume()
  }
}

const INTERACTION_EVENTS = ['pointerdown', 'pointermove', 'keydown', 'wheel', 'scroll'] as const

let installed = false

export function installCopyAnimationIdle(options: CopyAnimationIdleOptions = {}): () => void {

  if (installed) return () => {}
  installed = true

  const guard = new CopyAnimationIdle(options)
  const proto = SelectionControl.prototype as unknown as {
    _startAntLineAnimation: () => void
  }
  const origStart = proto._startAntLineAnimation

  proto._startAntLineAnimation = function (this: AntLineControl): void {
    guard.frame(this, () => origStart.call(this))
  }

  const onInteraction = (): void => {
    guard.resume()
  }
  for (const event of INTERACTION_EVENTS) {
    window.addEventListener(event, onInteraction, { passive: true })
  }
  const onVisibility = (): void => {
    if (document.hidden) guard.away()
    else guard.back()
  }
  document.addEventListener('visibilitychange', onVisibility)

  return () => {
    proto._startAntLineAnimation = origStart
    for (const event of INTERACTION_EVENTS) {
      window.removeEventListener(event, onInteraction)
    }
    document.removeEventListener('visibilitychange', onVisibility)
    installed = false
  }
}
