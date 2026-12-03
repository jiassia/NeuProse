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
