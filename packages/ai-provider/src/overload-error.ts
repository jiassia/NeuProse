const OVERLOADED_PATTERN = new RegExp(
  [
    '\\bHTTP (429|503|529)\\b',
    'overload',
    'rate.?limit',
    'too many requests',
    'resource.{0,12}exhausted',
    'quota exceeded',
  ].join('|'),
  'i',
)

const CREDITS_PATTERN = /credit/i

const CREDITS_EXHAUSTED_PATTERN =
  /(credits?[^\n]{0,40}(exhausted|insufficient)|(exhausted|insufficient)[^\n]{0,40}credits?)/i

const HTTP_STATUS_PATTERN = /\bHTTP (429|503|529)\b/i

function matches(text: string): boolean {
  if (!OVERLOADED_PATTERN.test(text)) return false
  if (CREDITS_EXHAUSTED_PATTERN.test(text)) return false
  if (CREDITS_PATTERN.test(text) && !HTTP_STATUS_PATTERN.test(text)) return false
  return true
}

export function isAiOverloadedError(err: unknown): boolean {
  let current: unknown = err
  for (let depth = 0; current && depth < 5; depth++) {
    if (typeof current === 'string') return matches(current)
    const e = current as { message?: unknown; cause?: unknown }
    if (typeof e.message === 'string' && matches(e.message)) return true
    current = e.cause
  }
  return false
}
