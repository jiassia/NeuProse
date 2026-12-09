import { randomBytes } from 'node:crypto'
import { constants, linkSync } from 'node:fs'
import { copyFile, open, rename, unlink, writeFile } from 'node:fs/promises'
import { basename, dirname, join } from 'node:path'

export { atomicCopyFile } from '@neuprose/electron-utils/atomic-write'

const RETRYABLE_RENAME_CODES = new Set(['EPERM', 'EACCES', 'EBUSY'])

const TOLERATED_SYNC_CODES = new Set(['EPERM', 'EACCES', 'EBUSY', 'EINVAL', 'ENOSYS'])
const RENAME_RETRIES = 4
const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

export interface ShellPublication {
  beforeCommit?: () => void
  /** Expected absent target: publish exclusively, never fall back to a direct write. */
  exclusive?: boolean
}

export function atomicWriteFile(filePath: string, data: Uint8Array, publication?: ShellPublication): Promise<void> {
  return viaTemp(filePath, (tmp) => writeFile(tmp, data, { flag: 'wx', mode: 0o600 }), publication)
}

export function publishExportCopy(source: string, filePath: string, publication: ShellPublication): Promise<void> {
  return viaTemp(filePath, tmp => copyFile(source, tmp, constants.COPYFILE_EXCL), publication)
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

async function viaTemp(filePath: string, fill: (tmp: string) => Promise<void>, publication?: ShellPublication): Promise<void> {
  const tmp = join(dirname(filePath), `${basename(filePath)}.${randomBytes(6).toString('hex')}.tmp`)
  try {
    await fill(tmp)
    await fsyncPath(tmp)
  } catch (error) {
    if ((error as NodeJS.ErrnoException)?.code !== 'EEXIST') await unlink(tmp).catch(() => {})
    throw error
  }
  if (publication?.exclusive) {
    try {
      publication.beforeCommit?.()
      linkSync(tmp, filePath)
    } finally { await unlink(tmp).catch(() => {}) }
    return
  }
  for (let attempt = 0; ; attempt += 1) {
    try { publication?.beforeCommit?.() } catch (denial) {
      await unlink(tmp).catch(() => {})
      throw denial
    }
    try {
      await rename(tmp, filePath)
      break
    } catch (error) {
      const code = (error as NodeJS.ErrnoException)?.code ?? ''
      if (!RETRYABLE_RENAME_CODES.has(code) || attempt >= RENAME_RETRIES) {
        // Shell uses this helper for reproducible exports and blank documents, not
        // authoritative edits. Do not strand redundant user content on failed export.
        await unlink(tmp).catch(() => {})
        throw error
      }
      await sleep(50 * 2 ** attempt)
    }
  }
  // Publication has succeeded. A directory flush failure is not a failed rename.
  if (process.platform !== 'win32') await fsyncPath(dirname(filePath), true).catch(error =>
    console.warn('[shell] published file but failed to flush parent directory:', error))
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
