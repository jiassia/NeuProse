import { constants, existsSync } from 'node:fs'
import { copyFile, link, open, unlink } from 'node:fs/promises'
import { randomUUID } from 'node:crypto'
import { basename, dirname, extname, join } from 'node:path'
// Publish a complete independent copy without replacing a concurrent winner.
async function atomicCopyFile(from: string, to: string): Promise<void> {
  const stage = join(dirname(to), '.neuprose-duplicate-' + randomUUID() + '.tmp')
  await copyFile(from, stage, constants.COPYFILE_EXCL)
  try {
    const handle = await open(stage, 'r+')
    try { await handle.sync() } finally { await handle.close() }
    await link(stage, to)
  } finally { await unlink(stage).catch(() => {}) }
}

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
      if ((error as NodeJS.ErrnoException).code === 'EEXIST') continue
      deps.onError(error)
      return
    }
    deps.recordRecentFile(target)
    return target
  }
}
