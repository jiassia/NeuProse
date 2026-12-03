const MAX_PENDING = 32

const pending = new Map<string, string>()

export function rememberWikiFragment(path: string, fragment: string): void {
  if (!path) return

  if (!fragment) {
    pending.delete(path)
    return
  }
  while (pending.size >= MAX_PENDING) {
    const oldest = pending.keys().next().value
    if (oldest === undefined) break
    pending.delete(oldest)
  }
  pending.set(path, fragment)
}

export function takeWikiFragment(path: string): string {
  if (!path) return ''
  const fragment = pending.get(path) ?? ''
  pending.delete(path)
  return fragment
}
