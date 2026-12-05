import { randomBytes } from 'node:crypto'
import { linkSync } from 'node:fs'
import { open, rename, unlink, writeFile } from 'node:fs/promises'
import { basename, dirname, join } from 'node:path'

export { atomicCopyFile } from '@neuprose/electron-utils/atomic-write'

const RETRYABLE_RENAME_CODES = new Set(['EPERM', 'EACCES', 'EBUSY'])

const TOLERATED_SYNC_CODES = new Set(['EPERM', 'EACCES', 'EBUSY', 'EINVAL', 'ENOSYS'])
const RENAME_RETRIES = 4
const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

export function atomicWriteFile(filePath: string, data: Uint8Array): Promise<void> {
  return viaTemp(filePath, (tmp) => writeFile(tmp, data))
}

// Publish a fully written sibling only if the destination is still free.
export async function createNewFile(filePath: string, data: Uint8Array, assertCurrent: () => void): Promise<void> {
  const temp = join(dirname(filePath), '.neuprose-create-' + randomBytes(12).toString('hex') + '.tmp')
  const handle = await open(temp, 'wx')
  try {
    try {
      await handle.writeFile(data)
      await handle.sync()
    } finally { await handle.close() }
    assertCurrent()
    linkSync(temp, filePath)
  } finally { await unlink(temp).catch(() => {}) }
}

async function viaTemp(filePath: string, fill: (tmp: string) => Promise<void>): Promise<void> {
  const tmp = join(dirname(filePath), `${basename(filePath)}.${randomBytes(6).toString('hex')}.tmp`)
  try {
    await fill(tmp)
    await fsyncPath(tmp)
    for (let attempt = 0; ; attempt += 1) {
      try {
        await rename(tmp, filePath)

        if (process.platform !== 'win32') await fsyncPath(dirname(filePath), true)
        return
      } catch (error) {
        const code = (error as NodeJS.ErrnoException).code ?? ''
        if (!RETRYABLE_RENAME_CODES.has(code) || attempt >= RENAME_RETRIES) throw error
        await sleep(50 * 2 ** attempt)
      }
    }
  } catch (error) {
    await unlink(tmp).catch(() => {})
    throw error
  }
}

async function fsyncPath(path: string, tolerateAll = false): Promise<void> {
  const tolerated = (error: unknown) =>
    tolerateAll || TOLERATED_SYNC_CODES.has((error as NodeJS.ErrnoException).code ?? '')
  let handle
  try {
    handle = await open(path, 'r')
  } catch (error) {
    if (tolerated(error)) return
    throw error
  }
  try {
    await handle.sync()
  } catch (error) {
    if (!tolerated(error)) throw error
  } finally {
    await handle.close()
  }
}
