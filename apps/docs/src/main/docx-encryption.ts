import {
  decryptOoxml as decryptDocx,
  encryptOoxml as encryptDocx,
  isEncryptedOoxml as isEncryptedDocx,
  OoxmlDecryptError as DocxDecryptError,
  type OoxmlDecryptFailReason as DecryptFailReason,
} from '@neuprose/electron-utils'

export { decryptDocx, encryptDocx, isEncryptedDocx, DocxDecryptError, type DecryptFailReason }

const diskPasswords = new Map<number, Map<string, string>>()

interface PasswordIntent {
  password: string | null
  revision: number
}

const desiredPasswords = new Map<number, Map<string, PasswordIntent>>()

const pendingNewDocPasswords = new Map<number, PasswordIntent>()
let nextIntentRevision = 1

const diskEncryptedPaths = new Map<number, Set<string>>()

function setDiskPassword(wcId: number, filePath: string, password: string | null): void {
  const forWc = diskPasswords.get(wcId) ?? new Map<string, string>()
  if (password) forWc.set(filePath, password)
  else forWc.delete(filePath)
  if (forWc.size > 0) diskPasswords.set(wcId, forWc)
  else diskPasswords.delete(wcId)
}

export function rememberDocPassword(wcId: number, filePath: string, password: string | null): void {
  setDiskPassword(wcId, filePath, password)
}

export function docPasswordFor(wcId: number, filePath: string | null | undefined): string | null {
  if (!filePath) return null
  return diskPasswords.get(wcId)?.get(filePath) ?? null
}

export function setDocPassword(
  wcId: number,
  filePath: string | null,
  password: string | null,
): void {
  const intent = { password, revision: nextIntentRevision++ }
  if (filePath) {
    const forWc = desiredPasswords.get(wcId) ?? new Map<string, PasswordIntent>()
    forWc.set(filePath, intent)
    desiredPasswords.set(wcId, forWc)
    return
  }
  pendingNewDocPasswords.set(wcId, intent)
}

export function currentDocPasswordIntentRevision(): number {
  return nextIntentRevision - 1
}

export function discardDocPasswordIntents(
  wcId: number,
  throughRevision = Number.MAX_SAFE_INTEGER,
): void {
  const forWc = desiredPasswords.get(wcId)
  if (forWc) {
    for (const [path, intent] of forWc) {
      if (intent.revision <= throughRevision) forWc.delete(path)
    }
    if (forWc.size === 0) desiredPasswords.delete(wcId)
  }
  const pending = pendingNewDocPasswords.get(wcId)
  if (pending && pending.revision <= throughRevision) pendingNewDocPasswords.delete(wcId)
}

export interface DocPasswordSaveSnapshot {
  readonly sourcePath: string | null
  readonly password: string | null
  readonly intentRevision: number | null
}

export function snapshotDocPassword(
  wcId: number,
  filePath: string | null,
): DocPasswordSaveSnapshot {
  const intent = filePath
    ? desiredPasswords.get(wcId)?.get(filePath)
    : pendingNewDocPasswords.get(wcId)
  return {
    sourcePath: filePath,
    password: intent ? intent.password : docPasswordFor(wcId, filePath),
    intentRevision: intent?.revision ?? null,
  }
}

export function commitDocPasswordSave(
  wcId: number,
  snapshot: DocPasswordSaveSnapshot,
  savedPath: string,
): boolean {
  setDiskPassword(wcId, savedPath, snapshot.password)
  markDiskEncrypted(wcId, savedPath, snapshot.password !== null)

  const sourcePath = snapshot.sourcePath
  const forWc = desiredPasswords.get(wcId) ?? new Map<string, PasswordIntent>()

  if (sourcePath === null) {
    const current = pendingNewDocPasswords.get(wcId)

    forWc.delete(savedPath)
    if (current?.revision === snapshot.intentRevision) {
      pendingNewDocPasswords.delete(wcId)
    } else if (current) {
      pendingNewDocPasswords.delete(wcId)
      forWc.set(savedPath, current)
    }
  } else if (sourcePath === savedPath) {
    const current = forWc.get(sourcePath)
    if (current?.revision === snapshot.intentRevision) forWc.delete(sourcePath)
  } else {
    const current = forWc.get(sourcePath)
    forWc.delete(sourcePath)
    forWc.delete(savedPath)
    if (current && current.revision !== snapshot.intentRevision) {
      forWc.set(savedPath, current)
    }
  }

  if (forWc.size > 0) desiredPasswords.set(wcId, forWc)
  else desiredPasswords.delete(wcId)
  return forWc.has(savedPath)
}

export function prepareRecoveryDocx(
  wcId: number,
  filePath: string,
  plainBytes: Buffer,
): Buffer | null {
  if (!isDiskEncrypted(wcId, filePath)) return plainBytes
  const password = docPasswordFor(wcId, filePath)
  return password ? encryptDocx(plainBytes, password) : null
}

export async function decryptRecoveryCopy(
  wcId: number,
  filePath: string,
  bytes: Buffer,
): Promise<Buffer> {
  if (!isEncryptedDocx(bytes)) return bytes
  const password = docPasswordFor(wcId, filePath)
  if (!password) {
    throw new DocxDecryptError('unsupported', 'missing password for encrypted recovery copy')
  }
  return decryptDocx(bytes, password)
}

export function renameDocPassword(wcId: number, oldPath: string, newPath: string): void {
  const forWc = diskPasswords.get(wcId)
  const password = forWc?.get(oldPath)
  if (forWc && password !== undefined) {
    forWc.delete(oldPath)
    forWc.set(newPath, password)
  }
  const desiredForWc = desiredPasswords.get(wcId)
  const desired = desiredForWc?.get(oldPath)
  if (desiredForWc && desired) {
    desiredForWc.delete(oldPath)
    desiredForWc.set(newPath, desired)
  }
  const encSet = diskEncryptedPaths.get(wcId)
  if (encSet?.delete(oldPath)) encSet.add(newPath)
}

export function markDiskEncrypted(wcId: number, filePath: string, encrypted: boolean): void {
  const forWc = diskEncryptedPaths.get(wcId) ?? new Set<string>()
  if (encrypted) forWc.add(filePath)
  else forWc.delete(filePath)
  diskEncryptedPaths.set(wcId, forWc)
}

export function isDiskEncrypted(wcId: number, filePath: string): boolean {
  return diskEncryptedPaths.get(wcId)?.has(filePath) ?? false
}

export function forgetDocPasswords(wcId: number): void {
  diskPasswords.delete(wcId)
  desiredPasswords.delete(wcId)
  pendingNewDocPasswords.delete(wcId)
  diskEncryptedPaths.delete(wcId)
}
