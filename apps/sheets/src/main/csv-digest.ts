import { statSync } from 'node:fs'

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
