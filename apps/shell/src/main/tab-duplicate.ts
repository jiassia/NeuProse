import { existsSync } from 'node:fs'
import { basename, dirname, extname, join } from 'node:path'
import { atomicCopyFile } from './atomic-write'

export interface DuplicateFileDeps {
  copySuffix: string
  recordRecentFile(path: string): void
  onError(error: unknown): void
}

export async function duplicateDocumentFile(
  path: string,
  deps: DuplicateFileDeps,
): Promise<string | undefined> {
  const ext = extname(path)
  const base = basename(path, ext)
  for (let i = 1; ; i++) {
    const target = join(dirname(path), `${base} ${deps.copySuffix}${i === 1 ? '' : ` ${i}`}${ext}`)
    if (existsSync(target)) continue
    try {
      await atomicCopyFile(path, target)
    } catch (error) {
      deps.onError(error)
      return
    }
    deps.recordRecentFile(target)
    return target
  }
}
