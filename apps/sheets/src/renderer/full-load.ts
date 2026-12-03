import { preloadEntireWorkbook } from './univer-sync'
import type { LazyWorkbookState, UniverRuntime } from './univer-state'

const inFlight = new WeakMap<LazyWorkbookState, Promise<void>>()

export function startFullLoad(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  setMessage: (message: string) => void,
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state || state.flags.preloadComplete) return Promise.resolve()
  const running = inFlight.get(state)
  if (running) return running
  const load = preloadEntireWorkbook(runtime, lazyWorkbookRef, setMessage).finally(() => {
    if (inFlight.get(state) === load) inFlight.delete(state)
  })
  inFlight.set(state, load)
  return load
}
