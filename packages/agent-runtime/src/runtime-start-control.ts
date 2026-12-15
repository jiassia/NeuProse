import { RuntimeError, type RuntimeAdapter, type RuntimeEvent, type RuntimeRun, type ResolvedScope } from './types'

export const STOP_TIMEOUT_MS = 2500
export const REQUEST_TIMEOUT_MS = 30_000

// The SDK has 60s to cold-start. Allow time to close it and report a failure.
const INITIALIZE_TIMEOUT_MS = 75_000

export type WorkerPhase = 'ownershipBeforeMs' | 'hostInitializeMs' | 'ownershipAfterMs'
export type StartPhase = WorkerPhase | 'workerJoinMs' | 'workerQueueMs' | 'warmWorkerAgeMs' | 'runtimeCheckMs' | 'beforeRunMs' | 'resolveScopeMs' | 'workerWaitMs' | 'initializeMs' | 'hostStartMs' | 'firstEventMs'
export interface RuntimeStartControl {
  signal: AbortSignal
  mark(phase: StartPhase, duration: number): void
}
export interface StartControlledAdapter extends RuntimeAdapter {
  start(run: RuntimeRun, target: ResolvedScope, prompt: string, emit: (kind: RuntimeEvent['kind'], payload: unknown) => void, control?: RuntimeStartControl): ReturnType<RuntimeAdapter['start']>
}

export function cancelledStart(): RuntimeError {
  return new RuntimeError('CANCELLED', 'Run was cancelled before runtime admission')
}

export function waitForRuntime<T>(task: PromiseLike<T> | T, options: { signal?: AbortSignal; abortError?: () => Error; timeoutMs?: number; timeoutError?: () => Error }): Promise<T> {
  const { signal, abortError = cancelledStart, timeoutMs, timeoutError } = options
  return new Promise<T>((resolve, reject) => {
    let timer: ReturnType<typeof setTimeout> | undefined
    const cleanup = () => {
      clearTimeout(timer)
      signal?.removeEventListener('abort', abort)
    }
    const fail = (error: unknown) => { cleanup(); reject(error) }
    const abort = () => fail(abortError())
    Promise.resolve(task).then(value => { cleanup(); resolve(value) }, fail)
    if (signal?.aborted) { abort(); return }
    signal?.addEventListener('abort', abort, { once: true })
    if (timeoutMs !== undefined) timer = setTimeout(() => fail(timeoutError?.() ?? new RuntimeError('RUNTIME_TIMEOUT', 'Runtime operation timed out')), timeoutMs)
  })
}

export interface WorkerRequestOptions { signal?: AbortSignal; timeoutMs?: number }
export type RpcPending = Map<string, { resolve(value: unknown): void; reject(error: Error): void }>

export function runtimeRequester(write: (frame: unknown) => void, pending: RpcPending) {
  let sequence = 0
  return (method: string, params: unknown, options: WorkerRequestOptions = {}): Promise<any> => {
    if(options.signal?.aborted)return Promise.reject(cancelledStart())
    const id = String(++sequence)
    const result = new Promise((resolve, reject) => {
      pending.set(id, { resolve, reject })
      write({ jsonrpc: '2.0', id, method, params })
    })
    return waitForRuntime(result, {
      signal: options.signal,
      timeoutMs: options.timeoutMs ?? (method === 'host.initialize' ? INITIALIZE_TIMEOUT_MS : REQUEST_TIMEOUT_MS),
      timeoutError: () => new RuntimeError(method==='host.start'?'HOST_START_TIMEOUT':'WORKER_REQUEST_TIMEOUT', `DSH ${method} did not reply before the deadline`, method==='host.start'?'may-have-occurred':'none'),
    }).finally(() => { pending.delete(id) })
  }
}
