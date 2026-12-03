const KEY = 'slides:recent-colors'
const MAX = 10

const normalize = (hex: string): string | null => {
  const m = /^#?([0-9a-f]{6})$/i.exec(hex.trim())
  return m ? `#${m[1]!.toUpperCase()}` : null
}

export function getRecentColors(): string[] {
  try {
    const raw = JSON.parse(localStorage.getItem(KEY) ?? '[]')
    if (!Array.isArray(raw)) return []

    const colors = raw.map((h) => normalize(String(h))).filter((h): h is string => h != null)
    return [...new Set(colors)].slice(0, MAX)
  } catch {
    return []
  }
}

export function pushRecentColor(hex: string): void {
  const norm = normalize(hex)
  if (!norm) return
  const next = [norm, ...getRecentColors().filter((h) => h !== norm)].slice(0, MAX)
  try {
    localStorage.setItem(KEY, JSON.stringify(next))
  } catch {

  }
}

export interface RecentColorSession {

  preview(hex: string): void

  commit(hex: string): void

  close(): void
}

export function createRecentColorSession(): RecentColorSession {
  let pending: string | null = null
  return {
    preview(hex) {
      pending = hex
    },
    commit(hex) {
      pending = null
      pushRecentColor(hex)
    },
    close() {
      if (pending !== null) pushRecentColor(pending)
      pending = null
    },
  }
}
