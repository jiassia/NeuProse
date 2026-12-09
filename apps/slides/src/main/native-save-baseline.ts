import { createHash } from 'node:crypto'
import { createReadStream } from 'node:fs'
import { realpath, stat } from 'node:fs/promises'
import { resolve } from 'node:path'
import type { Session } from './session-state'

export function recordSlidesNativeDiskBaseline(
  session: Session,
  path: string,
  bytes: Uint8Array | string,
): void {
  session.nativeDiskBaseline = {
    path: resolve(path),
    sha256: typeof bytes === 'string' ? bytes : createHash('sha256').update(bytes).digest('hex'),
  }
}

export async function slidesFileDigest(path: string): Promise<string> {
  const hash = createHash('sha256')
  for await (const chunk of createReadStream(path)) hash.update(chunk)
  return hash.digest('hex')
}

function normalizePath(path: string): string {
  const absolute = resolve(path)
  return process.platform === 'win32' ? absolute.toLowerCase() : absolute
}

export async function sameSlidesDiskPath(left: string, right: string): Promise<boolean> {
  const lexical = normalizePath(left) === normalizePath(right)
  if (lexical) return true
  try {
    const [resolvedA, resolvedB] = await Promise.all([realpath(left), realpath(right)])
    if (normalizePath(resolvedA) === normalizePath(resolvedB)) return true
    const [a, b] = await Promise.all([stat(resolvedA, { bigint: true }), stat(resolvedB, { bigint: true })])
    return a.ino !== 0n && a.dev === b.dev && a.ino === b.ino
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return false
    throw error
  }
}

/** Captures the disk generation before serializing; reused before each atomic publish. */
export async function slidesDiskGuard(
  session: Session, path: string, expectNew = false, allowCommittedCopy = false,
): Promise<() => Promise<void>> {
  const sourcePath = session.path
  const committedPath = session.nativeSaveCommittedPath
  const pendingMessage = session.nativeSaveNeedsReopen
  const touches = async (value: string | undefined) => !!value && await sameSlidesDiskPath(value, path)
  const current = await touches(sourcePath)
  if (pendingMessage && (!allowCommittedCopy || current || await touches(committedPath))) throw new Error(pendingMessage)
  const digest = async (): Promise<string | undefined> => {
    try { return await slidesFileDigest(path) }
    catch (error) { if ((error as NodeJS.ErrnoException).code === 'ENOENT') return undefined; throw error }
  }
  const baseline = session.nativeDiskBaseline
  if (current && (!baseline || !(await sameSlidesDiskPath(baseline.path, path))))
    throw new Error('SAVE_CONFLICT: no trusted baseline; save a copy instead')
  const expected = expectNew ? undefined : current ? baseline!.sha256 : await digest()
  const verify = async () => {
    if (current !== await touches(sourcePath) || (pendingMessage && await touches(committedPath)) ||
        (await digest()) !== expected)
      throw new Error('SAVE_CONFLICT: presentation changed on disk; save a copy instead')
  }
  await verify()
  return verify
}

export function slidesCommittedNeedsReopen(session: Session, path: string, cause: unknown): string {
  const message = 'SAVE_COMMITTED_REOPEN: ' + path +
    '\nFile was saved. Reopen it before continuing; do not repeat this save. (' + String(cause) + ')'
  session.nativeSaveNeedsReopen = message
  session.nativeSaveCommittedPath = resolve(path)
  return message
}
