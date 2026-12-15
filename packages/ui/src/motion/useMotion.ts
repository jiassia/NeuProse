import { useEffect, useRef, useState } from 'react'
import { SpringValue, TokenPacemaker, type SpringOptions } from './motion-runtime'

export function useReducedMotion(): boolean {
  const [reduced, setReduced] = useState<boolean>(() => {
    if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return false
    return window.matchMedia('(prefers-reduced-motion: reduce)').matches
  })

  useEffect(() => {
    if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return
    const mq = window.matchMedia('(prefers-reduced-motion: reduce)')
    const onChange = () => setReduced(mq.matches)
    mq.addEventListener('change', onChange)
    return () => mq.removeEventListener('change', onChange)
  }, [])

  return reduced
}

export function useSpringValue(target: number, options?: SpringOptions): number {
  const reduced = useReducedMotion()
  const springRef = useRef<SpringValue | null>(null)
  if (!springRef.current) {
    springRef.current = new SpringValue(target, options)
  }
  const [value, setValue] = useState<number>(target)

  useEffect(() => {
    const spring = springRef.current!
    if (reduced) {
      setValue(spring.snap(target))
      return
    }
    spring.setTarget(target)
    if (spring.settled) {
      setValue(spring.snap())
      return
    }

    let rafId = 0
    let lastTime = performance.now()
    const step = (now: number) => {
      const dt = Math.min(64, Math.max(0, now - lastTime))
      lastTime = now
      const next = spring.tick(dt)
      setValue(next)
      if (!spring.settled) {
        rafId = requestAnimationFrame(step)
      }
    }
    rafId = requestAnimationFrame(step)
    return () => cancelAnimationFrame(rafId)
  }, [target, reduced])

  return reduced ? Math.min(options?.max ?? Infinity, Math.max(options?.min ?? -Infinity, target)) : value
}

export function useTokenPacemaker(authoritativeText: string, streaming: boolean): string {
  const reduced = useReducedMotion()
  const pacemakerRef = useRef<TokenPacemaker | null>(null)
  const prevAuthRef = useRef<string | null>(null)
  const rafRef = useRef<number>(0)
  const streamingRef = useRef<boolean>(streaming && !reduced)
  streamingRef.current = streaming && !reduced
  const [displayText, setDisplayText] = useState<string>(authoritativeText)

  const ensureLoop = () => {
    if (!streamingRef.current || rafRef.current !== 0) return
    const step = (now: number) => {
      rafRef.current = 0
      const pm = pacemakerRef.current
      if (!pm || !streamingRef.current) return
      const snap = pm.tick(now)
      if (snap.pendingGraphemes > 0) {
        rafRef.current = requestAnimationFrame(step)
      }
    }
    rafRef.current = requestAnimationFrame(step)
  }

  useEffect(() => {
    if (!streaming || reduced) {
      if (rafRef.current !== 0) cancelAnimationFrame(rafRef.current)
      rafRef.current = 0
      pacemakerRef.current = null
      prevAuthRef.current = null
      return
    }
    const pm = pacemakerRef.current ??= new TokenPacemaker({
      intervalMs: 32,
      targetLagMs: 64,
      maxLagMs: 160,
      onDisplay: setDisplayText,
    })
    const now = performance.now()
    const prev = prevAuthRef.current
    // The first chunk is already visible. Seed the pacemaker with it before appending.
    if (prev !== null && authoritativeText.startsWith(prev) && authoritativeText.length > prev.length) {
      const delta = authoritativeText.slice(prev.length)
      if (pm.append(delta, now).pendingGraphemes) ensureLoop()
    } else if (authoritativeText !== prev) {
      if (rafRef.current !== 0) cancelAnimationFrame(rafRef.current)
      rafRef.current = 0
      pm.reset(authoritativeText, now)
      if (!authoritativeText) setDisplayText(authoritativeText)
    }
    prevAuthRef.current = authoritativeText
  }, [authoritativeText, streaming, reduced])

  useEffect(() => () => {
    if (rafRef.current !== 0) cancelAnimationFrame(rafRef.current)
    rafRef.current = 0
  }, [])

  return streaming && !reduced && prevAuthRef.current !== null && authoritativeText.startsWith(displayText)
    ? displayText
    : authoritativeText
}
