import { randomBytes } from 'node:crypto'
import { linkSync } from 'node:fs'
import { open, unlink } from 'node:fs/promises'
import { dirname, join } from 'node:path'

export { atomicWriteFile } from '@neuprose/electron-utils/atomic-write'

export function looksLikeZip(bytes: Buffer): boolean {
  return bytes.length >= 4 && bytes.readUInt32LE(0) === 0x04034b50
}

/** Publish only on a free path, even if a different process creates it while we stage. */
export async function createDocxNoReplace(
  filePath: string,
  bytes: Buffer,
  assertCurrent: () => void,
): Promise<void> {
  const temp = join(dirname(filePath), '.neuprose-word-create-' + randomBytes(12).toString('hex') + '.tmp')
  const handle = await open(temp, 'wx', 0o600)
  try {
    try {
      await handle.writeFile(bytes)
      await handle.sync()
    } finally {
      await handle.close()
    }
    assertCurrent()
    // No asynchronous yield between the authority check and this atomic
    // create-if-free. Never fall back to copy or overwrite on unsupported volumes.
    linkSync(temp, filePath)
  } finally {
    await unlink(temp).catch(() => {})
  }
}
