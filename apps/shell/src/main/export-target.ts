import { lstatSync, realpathSync, type BigIntStats } from 'node:fs'
import { basename, dirname, extname, join, resolve } from 'node:path'
import { createNewFile, type ShellPublication } from './atomic-write'

function destinationVersion(path: string): BigIntStats | undefined {
  let value: BigIntStats
  try { value = lstatSync(path, { bigint: true }) } catch (error) {
    if ((error as NodeJS.ErrnoException)?.code === 'ENOENT') return undefined
    throw error
  }
  if (!value.isFile() || value.isSymbolicLink()) throw new Error('Choose a regular file for the output.')
  return value
}

function sameVersion(a: BigIntStats | undefined, b: BigIntStats | undefined): boolean {
  if (!a || !b) return a === b
  return a.dev === b.dev && a.ino === b.ino && a.size === b.size && a.mtimeNs === b.mtimeNs && a.ctimeNs === b.ctimeNs
}

function realParent(path: string) {
  return realpathSync.native(dirname(path))
}

/** Bind the save pick to the directory and file state the user actually saw. */
export function planExportTarget(filePath: string, isOpen: (path: string) => boolean, messages: { open: string; changed: string }): ShellPublication {
  const path = resolve(filePath)
  if (isOpen(path)) throw new Error(messages.open)
  const parent = realParent(path)
  const parentVersion = lstatSync(parent, { bigint: true })
  const baseline = destinationVersion(path)
  return {
    exclusive: baseline === undefined,
    beforeCommit() {
      if (isOpen(path)) throw new Error(messages.open)
      const now = realParent(path)
      const dir = lstatSync(now, { bigint: true })
      const sameParent = process.platform === 'win32' ? now.toLowerCase() === parent.toLowerCase() : now === parent
      if (!sameParent || dir.dev !== parentVersion.dev || dir.ino !== parentVersion.ino || !sameVersion(baseline, destinationVersion(path)))
        throw new Error(messages.changed)
    },
  }
}

/** A free-looking name is not reserved. On collisions, publish a new name instead. */
export async function publishNewBlank(preferred: string, data: Uint8Array, unavailable: (path: string) => boolean): Promise<string> {
  const parent = dirname(preferred), ext = extname(preferred), base = basename(preferred, ext)
  for (let n = 1; n <= 1000; n++) {
    const path = n === 1 ? preferred : join(parent, `${base} ${n}${ext}`)
    if (unavailable(path)) continue
    try {
      await createNewFile(path, data, () => {
        if (unavailable(path)) throw Object.assign(new Error('The suggested name is no longer free.'), { code: 'EEXIST' })
      })
      return path
    } catch (error) {
      if ((error as NodeJS.ErrnoException)?.code !== 'EEXIST') throw error
    }
  }
  throw new Error('Could not find a free name for a new document.')
}
