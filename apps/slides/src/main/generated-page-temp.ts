import { lstat, readdir, unlink } from 'node:fs/promises'
import { join } from 'node:path'

export const GENERATED_PAGE_TTL_MS = 7 * 24 * 60 * 60 * 1000

const GENERATED_PAGE_NAME =
  /^[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}\.pptx$/i

const GENERATED_PAGE_DIRS = ['neuprose-cloud-pages', 'neuprose-local-pages']

export async function cleanupExpiredGeneratedPages(
  tempRoot: string,
  now = Date.now(),
): Promise<string[]> {
  const cutoff = now - GENERATED_PAGE_TTL_MS
  const removed: string[] = []
  for (const dirName of GENERATED_PAGE_DIRS) {
    const dir = join(tempRoot, dirName)
    let entries
    try {
      entries = await readdir(dir, { withFileTypes: true })
    } catch {

      continue
    }
    for (const entry of entries) {
      if (!entry.isFile() || !GENERATED_PAGE_NAME.test(entry.name)) continue
      const path = join(dir, entry.name)
      try {
        const info = await lstat(path)
        if (!info.isFile() || info.mtimeMs >= cutoff) continue
        await unlink(path)
        removed.push(path)
      } catch {

      }
    }
  }
  return removed
}
