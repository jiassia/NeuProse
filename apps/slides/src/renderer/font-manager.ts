import { useCallback, useEffect, useState } from 'react'

import type { CatalogEntry as FontCatalogEntry } from '@neuprose/electron-utils/font-store'

let cached: FontCatalogEntry[] | null = null

export function useFontCatalog(): {
  readonly catalog: FontCatalogEntry[]
  readonly busy: ReadonlySet<string>
  readonly failed: ReadonlySet<string>
  readonly load: () => void
  readonly download: (family: string) => Promise<boolean>
  readonly installLocal: () => Promise<string[]>
} {
  const [catalog, setCatalog] = useState<FontCatalogEntry[]>(cached ?? [])
  const [busy, setBusy] = useState<ReadonlySet<string>>(new Set())
  const [failed, setFailed] = useState<ReadonlySet<string>>(new Set())

  const load = useCallback(() => {
    void window.slidesApi
      .fontCatalog?.()
      .then((c) => {
        cached = c
        setCatalog(c)
      })
      .catch(() => {})
  }, [])

  const download = useCallback(
    async (family: string): Promise<boolean> => {
      setBusy((s) => new Set(s).add(family))
      setFailed((s) => {
        const n = new Set(s)
        n.delete(family)
        return n
      })
      try {
        const r = await window.slidesApi.fontDownload?.(family)
        if (!r?.ok) throw new Error(r?.error)
        return true
      } catch {
        setFailed((s) => new Set(s).add(family))
        return false
      } finally {
        setBusy((s) => {
          const n = new Set(s)
          n.delete(family)
          return n
        })
        load()
      }
    },
    [load],
  )

  const installLocal = useCallback(async (): Promise<string[]> => {
    try {
      const r = await window.slidesApi.fontInstallLocal?.()
      return r?.families ?? []
    } catch {
      return []
    } finally {
      load()
    }
  }, [load])

  useEffect(() => window.slidesApi.onFontsChanged?.(load), [load])

  return { catalog, busy, failed, load, download, installLocal }
}
