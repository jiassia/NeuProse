export function resolveTarget(basePart: string, target: string): string {
  if (/^[A-Za-z][A-Za-z0-9+.-]*:/.test(target)) return ''
  let decoded: string
  try {
    decoded = decodeURIComponent(target)
  } catch {
    return ''
  }
  const baseSlash = basePart.lastIndexOf('/')

  const normalized = decoded.replace(/\\/g, '/')
  const parts = normalized.startsWith('/')
    ? []
    : (baseSlash >= 0 ? basePart.slice(0, baseSlash) : '').split('/').filter(Boolean)
  for (const seg of normalized.split('/')) {
    if (seg === '.' || seg === '') continue
    if (seg === '..') {
      if (parts.length > 0) parts.pop()
    } else parts.push(seg)
  }
  return parts.join('/')
}
