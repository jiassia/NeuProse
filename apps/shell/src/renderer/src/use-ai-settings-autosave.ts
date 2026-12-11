import { useCallback, useEffect, useRef, useState } from 'react'
import type { AiSettings } from '@neuprose/ai-provider'
import type { AiSettingsPatchOperation } from '../../shared/home-api'

type Update = AiSettings | ((current: AiSettings) => AiSettings)
type SaveError = 'invalid-url' | 'read' | 'write'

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
  const failure = useRef<SaveError | null>(null)
  const current = useRef<AiSettings | null>(null)
  const pending = useRef<AiSettingsPatchOperation[]>([])
  const writing = useRef<Promise<boolean> | null>(null)
  const timer = useRef<ReturnType<typeof setTimeout> | null>(null)
  const refreshAfterWrite = useRef(false)
  const alive = useRef(false)
  const revision = useRef(0)
  const readGeneration = useRef(0)
  const sourceId = useRef(`settings-${crypto.randomUUID()}`)

  const report = useCallback((reason: SaveError | null) => {
    failure.current = reason
    if (alive.current) setError(reason)
  }, [])

  const load = useCallback(async () => {
    const generation = ++readGeneration.current
    const atStart = revision.current
    try {
      const next = await window.aiOffice.getAiSettings?.()
      if (!alive.current || generation !== readGeneration.current) return
      if (!next) throw new Error('AI settings are unavailable')
      if (atStart !== revision.current || pending.current.length || writing.current) {
        refreshAfterWrite.current = true
        return
      }
      current.current = next
      setSettingsState(next)
      report(null)
    } catch {
      // 读取失败时不重置已保存的文件，也不覆盖更新的未保存输入。
      if (
        !alive.current ||
        generation !== readGeneration.current ||
        atStart !== revision.current ||
        pending.current.length ||
        writing.current
      ) {
        return
      }
      current.current = null
      setSettingsState(null)
      report('read')
    }
  }, [report])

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
      report('invalid-url')
      return false
    }
    const batch = pending.current.splice(0)
    report(null)
    const task = (async () => {
      if (window.aiOffice.patchAiSettings) return window.aiOffice.patchAiSettings(batch, sourceId.current)
      if (current.current && window.aiOffice.setAiSettings) return window.aiOffice.setAiSettings(current.current)
      throw new Error('AI settings could not be saved')
    })().then(
      () => true,
      () => {
        pending.current.unshift(...batch)
        report('write')
        return false
      },
    )
    writing.current = task
    const ok = await task
    if (writing.current === task) writing.current = null
    if (!ok) {
      if (timer.current) clearTimeout(timer.current)
      timer.current = null
      return false
    }
    return flush()
  }, [load, report])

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
      // 写入失败后继续保留新输入，但不再静默重放旧改动，由用户显式重试。
      if (failure.current === 'write') return
      report(null)
      if (timer.current) clearTimeout(timer.current)
      timer.current = setTimeout(() => void flush(), 350)
    },
    [flush, report],
  )

  const retry = useCallback(() => (failure.current === 'read' ? load() : flush()), [flush, load])
  const discardPending = useCallback(() => {
    if (writing.current) return false
    if (timer.current) clearTimeout(timer.current)
    timer.current = null
    pending.current = []
    refreshAfterWrite.current = false
    revision.current++
    return true
  }, [])

  useEffect(() => {
    alive.current = true
    void load()
    const off =
      window.aiOffice.onAiSettingsChanged?.((event) => {
        if (event?.sourceId === sourceId.current) return
        if (pending.current.length || writing.current) refreshAfterWrite.current = true
        else void load()
      }) ?? (() => {})
    const beforeUnload = () => {
      // AI 设置可能不可用；尽力排队不能阻止应用退出，也不应在每次关闭时重试已失败的存储。
      if (failure.current) return
      // 进行中的写入已交由主进程处理，此处仅排队防抖尚未提交的尾部，避免乱序或重复投递。
      const operations = pending.current
      if (!operations.length || (current.current && !validUrls(current.current))) return
      if (timer.current) clearTimeout(timer.current)
      timer.current = null
      try {
        if (window.aiOffice.queueAiSettingsOnUnload?.(operations, sourceId.current)) pending.current = []
        else report('write')
      } catch {
        report('write')
      }
    }
    window.addEventListener('beforeunload', beforeUnload)
    return () => {
      alive.current = false
      readGeneration.current += 1
      off()
      window.removeEventListener('beforeunload', beforeUnload)
      if (timer.current) clearTimeout(timer.current)
      timer.current = null
      if (!failure.current) void flush()
    }
  }, [flush, load, report])

  return { settings, update, flush, retry, discardPending, error }
}
