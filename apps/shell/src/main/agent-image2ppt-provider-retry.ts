const PERMANENT_STATUS = /\b(400|401|402|403|404|405|413|415|422)\b\s*:/

export function isTransientImageProviderError(error: unknown): boolean {
  if (!error || typeof error !== 'object') return true
  const record = error as { name?: unknown; code?: unknown; message?: unknown }
  if (record.name === 'AbortError') return false
  if (record.code === 'PROTOCOL_URL_REJECTED') return false
  const message = typeof record.message === 'string' ? record.message : ''
  if (/^Only image references are supported|does not generate images|requires a Base URL/.test(message))
    return false
  return !PERMANENT_STATUS.test(message)
}

export interface ImageProviderRetryOptions {

  retries?: number

  delaysMs?: readonly number[]
  signal?: AbortSignal
  sleep?: (ms: number, signal?: AbortSignal) => Promise<void>
  onRetry?: (attempt: number, error: unknown) => void
}

function defaultSleep(ms: number, signal?: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    if (signal?.aborted) return reject(signal.reason ?? new Error('aborted'))
    const timer = setTimeout(() => {
      signal?.removeEventListener('abort', onAbort)
      resolve()
    }, ms)
    const onAbort = (): void => {
      clearTimeout(timer)
      reject(signal?.reason ?? new Error('aborted'))
    }
    signal?.addEventListener('abort', onAbort, { once: true })
  })
}

export async function withImageProviderRetry<T>(
  call: () => Promise<T>,
  options: ImageProviderRetryOptions = {},
): Promise<T> {
  const retries = Math.max(0, options.retries ?? 2)
  const delays = options.delaysMs?.length ? options.delaysMs : [4_000, 12_000]
  const sleep = options.sleep ?? defaultSleep
  for (let attempt = 0; ; attempt++) {
    try {
      return await call()
    } catch (error) {
      if (attempt >= retries || options.signal?.aborted || !isTransientImageProviderError(error))
        throw error
      options.onRetry?.(attempt + 1, error)
      await sleep(delays[Math.min(attempt, delays.length - 1)] ?? 0, options.signal)
    }
  }
}
