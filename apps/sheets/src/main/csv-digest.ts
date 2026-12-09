import { statSync } from 'node:fs'
import { resolve } from 'node:path'

export function sameCsvTarget(left: string, right: string): boolean {
  const normalize = (p: string) => process.platform === 'win32' ? resolve(p).toLowerCase() : resolve(p)
  if (normalize(left) === normalize(right)) return true
  const a = fileIdentity(left)
  return a !== undefined && a === fileIdentity(right)
}

export function isBoundCsvSheet(names: ReadonlyMap<string, string>, id: string | undefined, ops: readonly {kind: string}[]): boolean {
  return !!id && names.size === 1 && names.has(id) && !ops.some(({kind}) =>
    kind === 'add-sheet' || kind === 'duplicate-sheet' || kind === 'remove-sheet')
}


export interface CsvDigestSession {
  readonly csvSourcePath?: string
  readonly csvSourceSha?: string
}

function fileIdentity(path: string): string | undefined {
  try {
    const st = statSync(path)
    if (st.ino === 0) return path
    return `${st.dev}:${st.ino}`
  } catch {
    return undefined
  }
}

export function refreshCsvDigest<T extends CsvDigestSession>(
  sessions: Map<string, T>,
  targetPath: string,
  writtenSha: string,
): void {
  const targetId = fileIdentity(targetPath)
  if (targetId === undefined) return
  for (const [sessionId, session] of sessions) {
    if (session.csvSourcePath === undefined) continue
    const sourceId = fileIdentity(session.csvSourcePath)
    if (sourceId !== undefined && sourceId === targetId) {
      sessions.set(sessionId, { ...session, csvSourceSha: writtenSha })
    }
  }
}
