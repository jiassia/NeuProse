import { createHash } from 'node:crypto'
import { readFile } from 'node:fs/promises'

export class MarkdownSaveConflict extends Error {}

/** Call after staging and before every rename. Never use a size/mtime snapshot
 * to authorize overwriting externally changed bytes. */
export async function assertSavedMarkdownHash(path: string, expectedSha256: string): Promise<void> {
  const bytes = await readFile(path).catch((error: NodeJS.ErrnoException) => {
    if (error.code === 'ENOENT') return undefined
    throw error
  })
  if (!bytes || createHash('sha256').update(bytes).digest('hex') !== expectedSha256) {
    throw new MarkdownSaveConflict('markdown: file changed on disk')
  }
}
