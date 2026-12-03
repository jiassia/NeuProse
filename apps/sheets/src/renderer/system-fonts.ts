import { useCallback, useState } from 'react'

import { BUILTIN_FONT_FAMILIES, partitionFontFamilies } from '@neuprose/ui'

export const DEFAULT_FONT_FAMILIES: readonly string[] = BUILTIN_FONT_FAMILIES

let cached: readonly string[] | null = null
let pending: Promise<readonly string[]> | null = null

async function queryFamilies(): Promise<readonly string[]> {
  const query = (window as { queryLocalFonts?: () => Promise<{ readonly family: string }[]> })
    .queryLocalFonts
  if (!query) return []
  try {
    const fonts = await query.call(window)
    const families = new Set<string>()
    for (const font of fonts) if (font.family) families.add(font.family)
    return [...families].sort((a, b) => a.localeCompare(b))
  } catch {
    return []
  }
}

function loadSystemFontFamilies(): Promise<readonly string[]> {
  if (cached) return Promise.resolve(cached)
  pending ??= queryFamilies().then((families) => {
    cached = families
    return families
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

export function fontFamilyGroups(
  systemFamilies: readonly string[],
  echoFamily: string | null | undefined,
): { readonly common: readonly string[]; readonly system: readonly string[] } {
  const { builtin, system } = partitionFontFamilies(DEFAULT_FONT_FAMILIES, systemFamilies)
  const known = !echoFamily || builtin.includes(echoFamily) || systemFamilies.includes(echoFamily)
  return {
    common: known ? builtin : [echoFamily, ...builtin],
    system,
  }
}
