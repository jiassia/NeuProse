const NETWORK_ERROR_PATTERN = new RegExp(
  [
    'fetch failed',
    'socket hang up',
    'network error',
    'ECONNRESET',
    'ECONNREFUSED',
    'ECONNABORTED',
    'ETIMEDOUT',
    'ENOTFOUND',
    'EAI_AGAIN',
    'ENETUNREACH',
    'ENETDOWN',
    'EHOSTUNREACH',
    'EHOSTDOWN',
    'EPIPE',
    'UND_ERR_CONNECT_TIMEOUT',
    'UND_ERR_SOCKET',
    'UND_ERR_HEADERS_TIMEOUT',
    'UND_ERR_BODY_TIMEOUT',
    'UND_ERR_CLOSED',
    'UND_ERR_DESTROYED',
    'ERR_NETWORK',
    'ERR_INTERNET_DISCONNECTED',
    'ERR_NAME_NOT_RESOLVED',
    'ERR_CONNECTION_[A-Z_]+',
    'ERR_PROXY_CONNECTION_FAILED',
    'ERR_TIMED_OUT',
    'ERR_ADDRESS_UNREACHABLE',
  ].join('|'),
  'i',
)

export function isAiNetworkError(err: unknown): boolean {
  let current: unknown = err
  for (let depth = 0; current && depth < 5; depth++) {
    const e = current as { message?: unknown; code?: unknown; cause?: unknown }
    if (typeof e.code === 'string' && NETWORK_ERROR_PATTERN.test(e.code)) return true
    if (typeof e.message === 'string' && NETWORK_ERROR_PATTERN.test(e.message)) return true
    if (typeof current === 'string' && NETWORK_ERROR_PATTERN.test(current)) return true
    current = e.cause
  }
  return false
}
