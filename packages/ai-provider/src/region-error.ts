const REGION_BLOCKED_PATTERN = new RegExp(
  [
    'violation of provider terms of service',
    'unsupported_country_region_territory',
    'country, region, or territory not supported',
    'user location is not supported',
    'not (?:currently )?(?:available|supported) (?:in|for) your (?:country|region|location)',
  ].join('|'),
  'i',
)

export function isAiRegionBlockedError(err: unknown): boolean {
  let current: unknown = err
  for (let depth = 0; current && depth < 5; depth++) {
    if (typeof current === 'string') return REGION_BLOCKED_PATTERN.test(current)
    const e = current as { message?: unknown; cause?: unknown }
    if (typeof e.message === 'string' && REGION_BLOCKED_PATTERN.test(e.message)) return true
    current = e.cause
  }
  return false
}
