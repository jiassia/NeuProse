import { randomBytes } from 'node:crypto'
import {
  closeSync,
  constants,
  statSync,
  fsyncSync,
  mkdirSync,
  openSync,
  renameSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { copyFile, link, open, rename, stat, unlink, writeFile } from 'node:fs/promises'
import { basename, dirname, join } from 'node:path'

const RETRYABLE_RENAME_CODES = new Set(['EPERM', 'EACCES', 'EBUSY'])
const RENAME_RETRY_DELAYS_MS = [50, 100, 200, 400]

const TOLERATED_SYNC_CODES = new Set(['EPERM', 'EACCES', 'EBUSY', 'EINVAL', 'ENOSYS', 'ENOTSUP'])

const errorCode = (error: unknown) => (error as NodeJS.ErrnoException | null | undefined)?.code ?? ''
const isRetryableRename = (error: unknown) => RETRYABLE_RENAME_CODES.has(errorCode(error))
const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))
const sleepSync = (ms: number) => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms)

const tempPathBeside = (filePath: string) =>
  join(dirname(filePath), `${basename(filePath)}.${randomBytes(12).toString('hex')}.unsaved.tmp`)

/** A complete stage exists but was not committed. Never substitute an in-place write. */
export class AtomicWriteCommitError extends Error {
  readonly committed = false
  readonly code: string
  constructor(cause: unknown, readonly recoveryPath?: string) {
    const message = cause instanceof Error ? cause.message : String(cause)
    super(recoveryPath ? `${message} (uncommitted copy: ${recoveryPath})` : message, { cause })
    this.name = 'AtomicWriteCommitError'
    this.code = errorCode(cause) || 'ATOMIC_COMMIT_FAILED'
  }
}

type CommitGuard = () => void | Promise<void>
export interface AtomicPublicationOptions { exclusive?: boolean }
async function discardUnapprovedStage(path: string, denial: unknown): Promise<never> {
  try { await unlink(path) } catch (cleanup) {
    if (errorCode(cleanup) !== 'ENOENT') {
      const message = denial instanceof Error ? denial.message : String(denial)
      throw new AtomicWriteCommitError(Object.assign(new Error(message + '; could not remove denied stage', { cause: denial }), { code: errorCode(denial) }), path)
    }
  }
  throw denial
}

async function syncFileBestEffort(path: string): Promise<void> {
  let handle
  try {
    handle = await open(path, 'r+')
  } catch (error) {
    if (TOLERATED_SYNC_CODES.has(errorCode(error))) return
    throw error
  }
  try {
    await handle.sync()
  } catch (error) {
    if (!TOLERATED_SYNC_CODES.has(errorCode(error))) throw error
  } finally {
    await handle.close()
  }
}

function syncFileBestEffortSync(path: string): void {
  let descriptor: number
  try {
    descriptor = openSync(path, 'r+')
  } catch (error) {
    if (TOLERATED_SYNC_CODES.has(errorCode(error))) return
    throw error
  }
  try {
    fsyncSync(descriptor)
  } catch (error) {
    if (!TOLERATED_SYNC_CODES.has(errorCode(error))) throw error
  } finally {
    closeSync(descriptor)
  }
}

export async function atomicWriteFile(filePath: string, data: Buffer, beforeCommit?: CommitGuard, options?: AtomicPublicationOptions): Promise<void> {
  return atomicWriteVia(filePath, tmp => writeFile(tmp, data, { flag: 'wx', mode: 0o600 }), beforeCommit, options)
}

export async function atomicCopyFile(source: string, filePath: string, beforeCommit?: CommitGuard, options?: AtomicPublicationOptions): Promise<void> {
  return atomicWriteVia(filePath, tmp => copyFile(source, tmp, constants.COPYFILE_EXCL), beforeCommit, options)
}

export async function atomicWriteVia(
  filePath: string,
  write: (tempPath: string) => Promise<void>,
  beforeCommit?: CommitGuard,
  options?: AtomicPublicationOptions,
): Promise<void> {
  const tmp = tempPathBeside(filePath)
  try {
    await write(tmp)
    await syncFileBestEffort(tmp)
  } catch (error) {
    if (errorCode(error) !== 'EEXIST') await unlink(tmp).catch(() => {})
    throw error
  }
  for (let attempt = 0; ; attempt++) {
    if (beforeCommit) {
      try {
        await beforeCommit()
      } catch (denial) {
        // Authorization, generation or encryption intent changed. A denied plaintext
        // stage is NOT a recovery copy: remove only this invocation's stage.
        return discardUnapprovedStage(tmp, denial)
      }
    }
    try {
      if (options?.exclusive) {
        await link(tmp, filePath)
        // The complete inode has already been published. Cleanup cannot unpublish it.
        await unlink(tmp).catch(() => {})
      } else await rename(tmp, filePath)
      return
    } catch (error) {
      if (options?.exclusive && errorCode(error) === 'EEXIST') return discardUnapprovedStage(tmp, error)
      if (options?.exclusive || !isRetryableRename(error) || attempt >= RENAME_RETRY_DELAYS_MS.length) {
        const complete = await stat(tmp).then(s => s.isFile(), () => false)
        throw new AtomicWriteCommitError(error, complete ? tmp : undefined)
      }
      await sleep(RENAME_RETRY_DELAYS_MS[attempt] ?? 0)
    }
  }
}

export function writeJsonAtomic(filePath: string, value: unknown, beforeCommit?: (temporaryPath: string) => void): void {
  mkdirSync(dirname(filePath), { recursive: true })
  const json = JSON.stringify(value, null, 2)
  const tmp = tempPathBeside(filePath)
  try {
    writeFileSync(tmp, json, { encoding: 'utf8', flag: 'wx', mode: 0o600 })
    syncFileBestEffortSync(tmp)
  } catch (error) {
    if (errorCode(error) !== 'EEXIST') try { unlinkSync(tmp) } catch { /* nothing to recover */ }
    throw error
  }
  for (let attempt = 0; ; attempt++) {
    if (beforeCommit) {
      try { beforeCommit(tmp) } catch (denial) {
        try { unlinkSync(tmp) } catch (cleanup) {
          if (errorCode(cleanup) !== 'ENOENT') {
            const message = denial instanceof Error ? denial.message : String(denial)
            throw new AtomicWriteCommitError(Object.assign(new Error(message + '; could not remove denied stage', { cause: denial }), { code: errorCode(denial) }), tmp)
          }
        }
        throw denial
      }
    }
    try {
      renameSync(tmp, filePath)
      return
    } catch (error) {
      if (!isRetryableRename(error) || attempt >= RENAME_RETRY_DELAYS_MS.length) {
        let complete = false
        try { complete = statSync(tmp).isFile() } catch { /* stage unavailable */ }
        throw new AtomicWriteCommitError(error, complete ? tmp : undefined)
      }
      sleepSync(RENAME_RETRY_DELAYS_MS[attempt] ?? 0)
    }
  }
}
