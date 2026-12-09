import { statSync } from 'node:fs'
import { isAbsolute } from 'node:path'

export const RESTORE_LAST_SESSION_KEY = 'restoreLastSession'
export const LAST_SESSION_DOCUMENTS_KEY = 'lastSessionDocuments'

const MAX_RESTORED_DOCUMENTS = 50

export function restoreLastSessionEnabled(settings: Record<string, unknown>): boolean {
  return settings[RESTORE_LAST_SESSION_KEY] === true
}

export function readLastSessionDocuments(settings: Record<string, unknown>): string[] {
  const raw = settings[LAST_SESSION_DOCUMENTS_KEY]
  if (!Array.isArray(raw)) return []
  const paths = raw.filter((p): p is string => typeof p === 'string' && isAbsolute(p))
  return [...new Set(paths)].slice(0, MAX_RESTORED_DOCUMENTS)
}

function isFile(path: string): boolean {
  try {
    return statSync(path).isFile()
  } catch {
    return false
  }
}

export function launchPathsWithLastSession(
  settings: Record<string, unknown>,
  launchPaths: readonly string[],
  exists: (path: string) => boolean = isFile,
): string[] {
  if (!restoreLastSessionEnabled(settings)) return [...launchPaths]
  const restored = readLastSessionDocuments(settings).filter(
    (p) => !launchPaths.includes(p) && exists(p),
  )
  return [...restored, ...launchPaths]
}


// Capture only a stable, complete list: opening a saved window and moving a tab
// between windows generate transient empty/intermediate lists.
export function createSessionCheckpoint(save: (paths: string[]) => void | boolean, delayMs = 300) {
  let ready = false, last: string | undefined, pending: string[] | undefined
  let timer: ReturnType<typeof setTimeout> | undefined
  function cancel() {
    if (timer) clearTimeout(timer)
    timer = undefined
    pending = undefined
  }
  function saveNow(paths: string[]) {
    const key = JSON.stringify(paths)
    if (key !== last && save(paths) !== false) last = key
  }
  function unique(paths: readonly string[]) { return [...new Set(paths)].slice(0, MAX_RESTORED_DOCUMENTS) }
  return {
    start() { ready = true },
    reset() { cancel(); last = undefined },
    observe(paths: readonly string[]) {
      if (!ready) return
      const next = unique(paths), key = JSON.stringify(next)
      if (pending && JSON.stringify(pending) === key) return
      cancel()
      if (key === last) return
      pending = next
      timer = setTimeout(() => { cancel(); saveNow(next) }, delayMs)
      timer.unref?.()
    },
    flush(paths: readonly string[]) { cancel(); if (ready) saveNow(unique(paths)) },
  }
}
