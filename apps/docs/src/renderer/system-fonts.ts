import { useCallback, useState } from 'react'
import { setFontAliasLookup } from './line-metrics'

let cached: readonly string[] | null = null
let pending: Promise<readonly string[]> | null = null

const aliasMap = new Map<string, readonly string[]>()
const aliasListeners = new Set<(names: readonly string[]) => void>()

interface LocalFontFace {
  readonly family: string
}

const aliasKey = (name: string): string =>
  name
    .trim()
    .replace(/^["']|["']$/g, '')
    .toLowerCase()

setFontAliasLookup((name) => aliasMap.get(aliasKey(name)) ?? null)

export function resolveFontAliases(names: readonly string[]): Promise<void> {
  if (!names.length) return Promise.resolve()
  const request = queryAliases(names)
  pendingAliases = request
  return request
}

async function queryAliases(names: readonly string[]): Promise<void> {
  let answered: Record<string, readonly string[]>
  try {
    answered = (await window.desktop.fontAliases(names)) ?? {}
  } catch {
    return
  }

  const covered: string[] = []
  for (const [name, aliases] of Object.entries(answered)) {
    if (!aliases?.length) continue
    aliasMap.set(aliasKey(name), aliases)
    covered.push(name)
  }
  if (!covered.length) return
  for (const listener of [...aliasListeners]) listener(covered)
}

export function onFontAliasesChanged(cb: (names: readonly string[]) => void): () => void {
  aliasListeners.add(cb)
  return () => {
    aliasListeners.delete(cb)
  }
}

let pendingAliases: Promise<void> = Promise.resolve()

export function fontAliasesSettled(timeoutMs = 30_000): Promise<void> {
  return Promise.race([
    pendingAliases,
    new Promise<void>((resolve) => setTimeout(resolve, timeoutMs)),
  ])
}

async function queryFamilies(): Promise<readonly string[] | null> {
  const query = (window as { queryLocalFonts?: () => Promise<readonly LocalFontFace[]> })
    .queryLocalFonts
  if (!query) return []
  try {
    const fonts = await query.call(window)
    const families = new Set<string>()
    for (const font of fonts) if (font.family) families.add(font.family)
    return [...families].sort((a, b) => a.localeCompare(b))
  } catch {

    return null
  }
}

export function loadSystemFontFamilies(): Promise<readonly string[]> {
  if (cached) return Promise.resolve(cached)
  pending ??= queryFamilies().then((families) => {
    if (families) {
      cached = families
    } else {

      pending = null
    }
    return families ?? []
  })
  return pending
}

export function useSystemFontFamilies(): {
  readonly families: readonly string[]
  readonly load: () => void
} {
  const [families, setFamilies] = useState<readonly string[]>(cached ?? [])
  const load = useCallback(() => {
    void loadSystemFontFamilies().then(setFamilies)
  }, [])
  return { families, load }
}
