import { useEffect, useRef, useState } from 'react'

export interface QueuedChatMessage<M> {
  readonly id: string
  readonly text: string

  readonly meta: M
}

export interface ChatRunQueue<M> {
  readonly queued: readonly QueuedChatMessage<M>[]

  readonly paused: boolean

  enqueue: (text: string, meta: M) => void

  update: (id: string, text: string) => void

  move: (id: string, toIndex: number) => void
  remove: (id: string) => void
  clear: () => void

  setPaused: (paused: boolean) => void

  hold: () => void
  togglePaused: () => void
}

export function useChatRunQueue<M>(args: {
  busy: boolean

  submit: (text: string, meta: M) => boolean
  resetKey?: string | number
}): ChatRunQueue<M> {
  const { busy, submit, resetKey } = args
  const [queued, setQueued] = useState<QueuedChatMessage<M>[]>([])
  const [paused, setPausedState] = useState(false)

  const queuedRef = useRef(queued)
  const busyRef = useRef(busy)
  const submitRef = useRef(submit)
  const pausedRef = useRef(paused)
  const nextIdRef = useRef(0)

  const setAll = (next: QueuedChatMessage<M>[]) => {
    queuedRef.current = next
    setQueued(next)
  }

  const tryPump = () => {
    if (busyRef.current || pausedRef.current) return
    const next = queuedRef.current[0]
    if (!next) return
    if (submitRef.current(next.text, next.meta)) setAll(queuedRef.current.slice(1))
  }
  const tryPumpRef = useRef(tryPump)

  const setPaused = (next: boolean) => {
    pausedRef.current = next
    setPausedState(next)
    if (!next) tryPump()
  }

  useEffect(() => {
    submitRef.current = submit
  }, [submit])

  useEffect(() => {
    const was = busyRef.current
    busyRef.current = busy

    if (was && !busy) tryPumpRef.current()
  }, [busy])

  useEffect(() => {

    if (busy || paused || queued.length === 0) return
    const timer = window.setInterval(() => tryPumpRef.current(), 400)
    return () => window.clearInterval(timer)
  }, [busy, paused, queued.length])

  useEffect(() => {
    if (resetKey === undefined) return
    queuedRef.current = []
    setQueued([])
  }, [resetKey])

  useEffect(() => {
    if (queued.length === 0 && pausedRef.current) {
      pausedRef.current = false
      setPausedState(false)
    }
  }, [queued.length])

  return {
    queued,
    paused,
    setPaused,
    togglePaused: () => setPaused(!pausedRef.current),
    hold: () => {
      if (queuedRef.current.length > 0) setPaused(true)
    },
    enqueue: (text, meta) => {
      const trimmed = text.trim()
      if (!trimmed) return
      const id = `q${++nextIdRef.current}`
      setAll([...queuedRef.current, { id, text: trimmed, meta }])

      tryPump()
    },
    update: (id, text) => {
      const trimmed = text.trim()
      if (!trimmed) return
      setAll(queuedRef.current.map((m) => (m.id === id ? { ...m, text: trimmed } : m)))
    },
    move: (id, toIndex) => {
      const from = queuedRef.current.findIndex((m) => m.id === id)
      if (from < 0) return
      const to = Math.max(0, Math.min(queuedRef.current.length - 1, toIndex))
      if (to === from) return
      const next = queuedRef.current.slice()
      next.splice(to, 0, ...next.splice(from, 1))
      setAll(next)
    },
    remove: (id) => {
      setAll(queuedRef.current.filter((m) => m.id !== id))
    },
    clear: () => {
      setAll([])
    },
  }
}
