import { useCallback, useEffect, useState } from 'react'
import type { UpdaterStatus } from '../../shared/app-updater'

type Api = Window['aiOffice']

function call<T>(run: (api: Api) => Promise<T> | undefined, apply?: (value: T) => void) {
  const api = window.aiOffice
  if (!api) return
  void run(api)
    ?.then((value) => apply?.(value))
    .catch(() => undefined)
}

/** Live auto-update status (pushed by main on every state change) plus the update commands. */
export function useAppUpdater() {
  const [status, setStatus] = useState<UpdaterStatus>()
  useEffect(() => {
    const api = window.aiOffice
    if (!api?.updaterStatus) return
    let live = true
    void api.updaterStatus().then(
      (next) => {
        if (live) setStatus(next)
      },
      () => undefined,
    )
    const off = api.onUpdaterChanged?.((next) => {
      if (live) setStatus(next)
    })
    return () => {
      live = false
      off?.()
    }
  }, [])
  // Results also arrive as pushes; the commands never wait for them.
  const check = useCallback((manual: boolean) => call((api) => api.updaterCheck?.(manual)), [])
  const download = useCallback(() => call((api) => api.updaterDownload?.()), [])
  const cancelDownload = useCallback(() => call((api) => api.updaterCancelDownload?.()), [])
  const quitAndInstall = useCallback(() => call((api) => api.updaterQuitAndInstall?.()), [])
  const remindLater = useCallback(() => call((api) => api.updaterRemindLater?.()), [])
  const skipVersion = useCallback((version: string) => call((api) => api.updaterSkipVersion?.(version)), [])
  const setAutoCheck = useCallback((enabled: boolean) => {
    setStatus((prev) => (prev ? { ...prev, autoCheck: enabled } : prev))
    call((api) => api.updaterSetAutoCheck?.(enabled), setStatus)
  }, [])
  const openReleases = useCallback(
    (which: 'latest' | 'all' = 'all') => call((api) => api.updaterOpenReleases?.(which)),
    [],
  )
  const openLink = useCallback((url: string) => call((api) => api.updaterOpenLink?.(url)), [])
  return {
    status,
    check,
    download,
    cancelDownload,
    quitAndInstall,
    remindLater,
    skipVersion,
    setAutoCheck,
    openReleases,
    openLink,
  }
}

export type AppUpdaterController = ReturnType<typeof useAppUpdater>

const UNITS = ['B', 'KB', 'MB', 'GB'] as const

export function formatBytes(bytes: number): string {
  let value = Math.max(0, bytes)
  let unit = 0
  while (value >= 1024 && unit < UNITS.length - 1) {
    value /= 1024
    unit++
  }
  const digits = unit === 0 || value >= 100 ? 0 : 1
  return `${value.toFixed(digits)} ${UNITS[unit]}`
}
