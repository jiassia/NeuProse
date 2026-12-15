import { useMemo, useSyncExternalStore } from 'react'

// One clock per renderer. Hidden tabs and completed tasks need no ticks.
const subscribers = new Set<() => void>()
let timer: number | undefined
let now = Date.now()

function tick() {
  now = Date.now()
  subscribers.forEach(notify => notify())
}

function syncVisibility() {
  window.clearInterval(timer)
  timer = undefined
  if (!document.hidden && subscribers.size) {
    tick()
    timer = window.setInterval(tick, 1000)
  }
}

function subscribe(notify: () => void) {
  subscribers.add(notify)
  if (subscribers.size === 1) {
    document.addEventListener('visibilitychange', syncVisibility)
    syncVisibility()
  }
  return () => {
    subscribers.delete(notify)
    if (!subscribers.size) {
      document.removeEventListener('visibilitychange', syncVisibility)
      syncVisibility()
    }
  }
}

const idle = () => () => {}
const time = () => now

export function useAgentClock(active: boolean): number {
  const snapshot = useMemo(() => {
    if (active) return time
    const stopped = Date.now()
    return () => stopped
  }, [active])
  return useSyncExternalStore(active ? subscribe : idle, snapshot, snapshot)
}
