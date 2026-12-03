import { useCallback, useEffect, useRef, useState } from 'react'
import type { AiSettings } from '@neuprose/ai-provider'
import type { AiSettingsPatchOperation } from '../../shared/home-api'

type Update = AiSettings | ((current: AiSettings) => AiSettings)
type SaveError = { kind: 'invalid-url' } | { kind: 'write'; message: string }

function isObject(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value)
}

function changes(before: unknown, after: unknown, path: string[] = []): AiSettingsPatchOperation[] {
  if (JSON.stringify(before) === JSON.stringify(after)) return []
  if (isObject(before) && isObject(after)) {
    return [...new Set([...Object.keys(before), ...Object.keys(after)])].flatMap((key) =>
      changes(before[key], after[key], [...path, key]),
    )
  }
  return after === undefined ? [{ path, remove: true }] : [{ path, value: after }]
}

function validBaseUrl(value: string | undefined): boolean {
  if (!value?.trim()) return true
  if (value.length > 2048) return false
  try {
    const url = new URL(value)
    return (url.protocol === 'http:' || url.protocol === 'https:') && !url.username && !url.password
  } catch {
    return false
  }
}

function validUrls(settings: AiSettings): boolean {
  return (
    Object.values(settings.providers).every((provider) => validBaseUrl(provider?.baseUrl)) &&
    (settings.customEndpoints ?? []).every((endpoint) => validBaseUrl(endpoint.baseUrl)) &&
    Object.values(settings.media?.providers ?? {}).every((provider) =>
      validBaseUrl(provider?.baseUrl),
    )
  )
}

export function useAiSettingsAutosave() {
  const [settings, setSettingsState] = useState<AiSettings | null>(null)
  const [error, setError] = useState<SaveError | null>(null)
  const current = useRef<AiSettings | null>(null)
  const pending = useRef<AiSettingsPatchOperation[]>([])
  const writing = useRef<Promise<boolean> | null>(null)
  const currentBatch = useRef<AiSettingsPatchOperation[] | null>(null)
  const syncedBatches = useRef(new WeakSet<AiSettingsPatchOperation[]>())
  const timer = useRef<ReturnType<typeof setTimeout> | null>(null)
  const refreshAfterWrite = useRef(false)
  const alive = useRef(false)
  const revision = useRef(0)
  const sourceId = useRef(`settings-${crypto.randomUUID()}`)

  const load = useCallback(async () => {
    if (!window.aiOffice.getAiSettings) return
    const atStart = revision.current
    try {
      const next = await window.aiOffice.getAiSettings()
      if (!alive.current || !next) return
      if (atStart !== revision.current || pending.current.length || writing.current) {
        refreshAfterWrite.current = true
        return
      }
      current.current = next
      setSettingsState(next)
    } catch (reason) {
      if (alive.current)
        setError({
          kind: 'write',
          message: reason instanceof Error ? reason.message : String(reason),
        })
    }
  }, [])

  const flush = useCallback(async (): Promise<boolean> => {
    if (timer.current) clearTimeout(timer.current)
    timer.current = null
    if (writing.current) {
      if (!(await writing.current)) return false
      return flush()
    }
    if (!pending.current.length) {
      if (refreshAfterWrite.current) {
        refreshAfterWrite.current = false
        void load()
      }
      return true
    }
    if (current.current && !validUrls(current.current)) {
      if (alive.current) setError({ kind: 'invalid-url' })
      return false
    }
    const batch = pending.current.splice(0)
    currentBatch.current = batch
    const writePromise = window.aiOffice.patchAiSettings
      ? window.aiOffice.patchAiSettings(batch, sourceId.current)
      : current.current && window.aiOffice.setAiSettings
        ? window.aiOffice.setAiSettings(current.current)
        : Promise.resolve()
    const task = writePromise.then(
      () => true,
      (reason: unknown) => {
        if (syncedBatches.current.has(batch)) return true
        pending.current.unshift(...batch)
        if (alive.current)
          setError({
            kind: 'write',
            message: reason instanceof Error ? reason.message : String(reason),
          })
        return false
      },
    )
    writing.current = task
    const ok = await task
    if (writing.current === task) writing.current = null
    if (currentBatch.current === batch) currentBatch.current = null
    if (!ok) {
      if (alive.current && !timer.current) timer.current = setTimeout(() => void flush(), 2000)
      return false
    }
    if (alive.current) setError(null)
    return flush()
  }, [load])

  const update = useCallback(
    (value: Update) => {
      const before = current.current
      if (!before) return
      const next = typeof value === 'function' ? value(before) : value
      const operations = changes(before, next)
      if (!operations.length) return
      current.current = next
      revision.current += 1
      pending.current.push(...operations)
      setSettingsState(next)
      setError(null)
      if (timer.current) clearTimeout(timer.current)
      timer.current = setTimeout(() => void flush(), 350)
    },
    [flush],
  )

  useEffect(() => {
    alive.current = true
    void load()
    const off =
      window.aiOffice.onAiSettingsChanged?.((event) => {
        if (event?.sourceId === sourceId.current) return
        if (pending.current.length || writing.current) refreshAfterWrite.current = true
        else void load()
      }) ?? (() => {})
    const beforeUnload = (event: BeforeUnloadEvent) => {
      const batch = currentBatch.current
      const operations = [...(batch ?? []), ...pending.current]
      if (!operations.length) return
      if (current.current && !validUrls(current.current)) {
        setError({ kind: 'invalid-url' })
        event.preventDefault()
        event.returnValue = ''
        return
      }
      const result = window.aiOffice.patchAiSettingsSync?.(operations, sourceId.current) ?? {
        ok: true as const,
      }
      if (!result.ok) {
        setError({ kind: 'write', message: result.error })
        event.preventDefault()
        event.returnValue = ''
        return
      }
      if (batch) syncedBatches.current.add(batch)
      pending.current = []
    }
    window.addEventListener('beforeunload', beforeUnload)
    return () => {
      alive.current = false
      off()
      window.removeEventListener('beforeunload', beforeUnload)
      void flush()
    }
  }, [flush, load])

  return { settings, update, flush, error }
}
