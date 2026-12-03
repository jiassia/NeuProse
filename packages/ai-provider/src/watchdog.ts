export const AI_CONNECT_TIMEOUT_MS = 60_000

export const AI_IDLE_TIMEOUT_MS = 180_000

export const AI_CHAT_RESPONSE_TIMEOUT_MS = 180_000

export const AI_WATCHDOG_MIN_TIMEOUT_MS = 1_000

export const AI_WATCHDOG_MAX_TIMEOUT_MS = 600_000

export function normalizeWatchdogTimeout(ms: number, fallbackMs: number): number {
  if (typeof ms !== 'number' || Number.isNaN(ms) || ms <= 0) return fallbackMs
  if (!Number.isFinite(ms) || ms > AI_WATCHDOG_MAX_TIMEOUT_MS) return AI_WATCHDOG_MAX_TIMEOUT_MS
  if (ms < AI_WATCHDOG_MIN_TIMEOUT_MS) return AI_WATCHDOG_MIN_TIMEOUT_MS
  return ms
}

export class AiTimeoutError extends Error {
  constructor(ms: number) {
    super(`AI request timed out: no data received from the network for ${Math.round(ms / 1000)}s`)
    this.name = 'AiTimeoutError'
  }
}

export interface StreamWatchdog {

  signal: AbortSignal

  touch(): void

  guard<T>(run: () => Promise<T>): Promise<T>
}

export function createStreamWatchdog(
  parent?: AbortSignal,
  connectMs = AI_CONNECT_TIMEOUT_MS,
  idleMs = AI_IDLE_TIMEOUT_MS,
): StreamWatchdog {
  const normalizedConnectMs = normalizeWatchdogTimeout(connectMs, AI_CONNECT_TIMEOUT_MS)
  const normalizedIdleMs = normalizeWatchdogTimeout(idleMs, AI_IDLE_TIMEOUT_MS)
  const controller = new AbortController()
  let timedOutAfter = 0
  let timer: ReturnType<typeof setTimeout> | undefined
  const arm = (ms: number) => {
    clearTimeout(timer)
    timer = setTimeout(() => {
      timedOutAfter = ms
      controller.abort()
    }, ms)
  }
  const onParentAbort = () => controller.abort()
  if (parent?.aborted) controller.abort()
  else parent?.addEventListener('abort', onParentAbort, { once: true })
  arm(normalizedConnectMs)
  return {
    signal: controller.signal,
    touch: () => arm(normalizedIdleMs),
    async guard<T>(run: () => Promise<T>): Promise<T> {
      try {
        return await run()
      } catch (e) {
        if (timedOutAfter > 0) throw new AiTimeoutError(timedOutAfter)
        throw e
      } finally {
        clearTimeout(timer)
        parent?.removeEventListener('abort', onParentAbort)
      }
    },
  }
}
