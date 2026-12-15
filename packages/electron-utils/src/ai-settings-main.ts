import { createHash } from 'node:crypto'
import { closeSync, fstatSync, openSync, readSync } from 'node:fs'
import { resolve } from 'node:path'
import {
  decodeAiSettingsVault,
  decodeAiSettingsVaultSync,
  encodeAiSettingsVault,
  isAiSettingsVault,
  MAX_AI_SETTINGS_BYTES,
  MAX_AI_SETTINGS_CIPHERTEXT_BYTES,
  type SettingsVaultCipher,
} from '../../ai-provider/src/settings-vault'
import { stopWindowsDpapiWorkers, windowsDpapiAsyncCipher, windowsDpapiCipher } from '../../ai-provider/src/settings-vault-dpapi'
import { defaultAiSettings, resolveAiSettings, type AiSettings } from '@neuprose/ai-provider'
import { writeJsonAtomic } from './atomic-write'

const MAX_LEGACY_BYTES = MAX_AI_SETTINGS_BYTES
const MAX_DISK_BYTES = Math.ceil(MAX_AI_SETTINGS_CIPHERTEXT_BYTES / 3) * 4 + 1024
const hash = (bytes: Buffer) => createHash('sha256').update(bytes).digest('hex')

interface ReadSnapshot {
  digest: string | null
  encrypted: boolean
  settings: unknown
}

interface VaultOptions {
  readonly enableEncryption: boolean
  readonly cipher: SettingsVaultCipher
}
const defaults = (): VaultOptions => ({
  // Windows settings use the current user's credential store by default. Legacy
  // files are left untouched on read and migrated only by a successful save.
  enableEncryption: process.platform === 'win32' || process.env.NEUPROSE_AI_SETTINGS_VAULT === '1',
  cipher: windowsDpapiAsyncCipher,
})

type EncodedSnapshot = { digest: string; encrypted: true; envelope: unknown }
let cached: { path: string; cipher: SettingsVaultCipher; digest: string; settings: unknown } | undefined
let decrypting: { path: string; cipher: SettingsVaultCipher; digest: string; read: Promise<ReadSnapshot> } | undefined
const cacheCipher = (cipher: SettingsVaultCipher) => cipher === windowsDpapiAsyncCipher ? windowsDpapiCipher : cipher
const writes = new Map<string, Promise<void>>()
let writeState: 'open' | 'draining' | 'closed' = 'open'
export const canQueueElectronAiSettingsWrite = () => writeState === 'open'

function readSettingsBytes(path: string): Buffer | null {
  let descriptor: number
  try { descriptor = openSync(path, 'r') }
  catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return null
    throw new Error('Unable to open AI settings', { cause: error })
  }
  try {
    const info = fstatSync(descriptor)
    if (!info.isFile() || info.size > MAX_DISK_BYTES) throw new Error('Invalid AI settings size')
    const bytes = Buffer.alloc(info.size + 1)
    let length = 0
    while (length < bytes.length) {
      const count = readSync(descriptor, bytes, length, bytes.length - length, length)
      if (count === 0) break
      length += count
    }
    if (length !== info.size) throw new Error('AI settings changed while reading')
    return bytes.subarray(0, length)
  } finally {
    closeSync(descriptor)
  }
}

function parse(bytes: Buffer): unknown {
  try {
    const value = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes)) as unknown
    if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error()
    return value
  } catch {
    // JSON.parse diagnostics may echo credential values.
    throw new Error('Invalid AI settings format')
  }
}

function inspectSnapshot(path: string, cipher: SettingsVaultCipher): ReadSnapshot | EncodedSnapshot {
  const bytes = readSettingsBytes(path)
  if (!bytes) return { digest: null, encrypted: false, settings: {} }
  const digest = hash(bytes)
  const prior = cached
  if (prior?.path === path && prior.cipher === cacheCipher(cipher) && prior.digest === digest) {
    return { digest, encrypted: true, settings: structuredClone(prior.settings) }
  }
  const raw = parse(bytes)
  if (!isAiSettingsVault(raw)) {
    if (bytes.length > MAX_LEGACY_BYTES) throw new Error('AI settings exceed the application limit')
    return { digest, encrypted: false, settings: raw }
  }
  return { digest, encrypted: true, envelope: raw }
}

function remember(path: string, cipher: SettingsVaultCipher, digest: string, settings: unknown): ReadSnapshot {
  cached = { path, cipher: cacheCipher(cipher), digest, settings: structuredClone(settings) }
  return { digest, encrypted: true, settings }
}

/** Compatibility for synchronous runtime callbacks; ordinary Settings IPC uses the async reader below. */
export function readStoredAiSettings(path: string): unknown {
  const result = inspectSnapshot(path, windowsDpapiCipher)
  return 'envelope' in result
    ? remember(path, windowsDpapiCipher, result.digest, decodeAiSettingsVaultSync(result.envelope, windowsDpapiCipher)).settings
    : result.settings
}

export function loadElectronAiSettings(path: string): AiSettings {
  return resolveAiSettings(readStoredAiSettings(path), defaultAiSettings())
}

async function readSnapshot(path: string, cipher: SettingsVaultCipher): Promise<ReadSnapshot> {
  const result = inspectSnapshot(path, cipher)
  if (!('envelope' in result)) return result
  const key = cacheCipher(cipher)
  let pending = decrypting
  if (pending?.path !== path || pending.digest !== result.digest || pending.cipher !== key) {
    const read = decodeAiSettingsVault(result.envelope, cipher)
      .then(settings => remember(path, cipher, result.digest, settings))
      .finally(() => { if (decrypting?.read === read) decrypting = undefined })
    pending = decrypting = { path, cipher: key, digest: result.digest, read }
  }
  const snapshot = await pending.read
  return { ...snapshot, settings: structuredClone(snapshot.settings) }
}

export async function loadElectronAiSettingsAsync(path: string): Promise<AiSettings> {
  return resolveAiSettings((await readSnapshot(path, windowsDpapiAsyncCipher)).settings, defaultAiSettings())
}

/** One in-memory owner per file, shared by normal saves and the unload handoff. */
export function updateElectronAiSettings(
  path: string,
  update: (settings: unknown) => unknown,
  options: VaultOptions = defaults(),
): Promise<void> {
  if (!canQueueElectronAiSettingsWrite()) return Promise.reject(new Error('AI settings are closing'))
  const absolute = resolve(path)
  const key = process.platform === 'win32' ? absolute.toLowerCase() : absolute
  const previous = writes.get(key)
  const commit = (previous?.catch(() => {}) ?? Promise.resolve()).then(() => commitSettings(absolute, update, options))
  writes.set(key, commit)
  return commit.finally(() => { if (writes.get(key) === commit) writes.delete(key) })
}

/** The existing application quit path gives already admitted saves a bounded chance to finish. */
export async function drainElectronAiSettingsWrites(timeoutMs = 6000): Promise<void> {
  writeState = 'draining'
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    if (writes.size) await Promise.race([
      Promise.allSettled([...writes.values()]),
      new Promise<void>(done => { timer = setTimeout(done, timeoutMs) }),
    ])
  } finally {
    if (timer) clearTimeout(timer)
    writeState = 'closed'
    await stopWindowsDpapiWorkers()
  }
}

function assertSettingsWriteStillOpen(): void {
  if (writeState === 'closed') throw new Error('AI settings are closing')
}

async function commitSettings(path: string, update: (settings: unknown) => unknown, options: VaultOptions): Promise<void> {
  assertSettingsWriteStillOpen()
  const before = await readSnapshot(path, options.cipher)
  assertSettingsWriteStillOpen()
  const next = update(before.settings)
  let stored = next
  const encrypt = before.encrypted || options.enableEncryption
  let serialized: string | undefined
  try { serialized = JSON.stringify(next) }
  catch { throw new Error('Invalid AI settings value') }
  if (!serialized || Buffer.byteLength(serialized) > MAX_LEGACY_BYTES) {
    throw new Error('AI settings exceed the application limit')
  }
  const validated = parse(Buffer.from(serialized))
  if (isAiSettingsVault(validated)) throw new Error('AI settings already contain a vault envelope')
  if (encrypt) {
    stored = await encodeAiSettingsVault(next, options.cipher)
    assertSettingsWriteStillOpen()
    const restored = await decodeAiSettingsVault(stored, options.cipher)
    if (JSON.stringify(restored) !== serialized) throw new Error('AI settings encryption verification failed')
  }
  const encoded = Buffer.from(JSON.stringify(stored, null, 2))
  if (encoded.length > (encrypt ? MAX_DISK_BYTES : MAX_LEGACY_BYTES)) {
    throw new Error('AI settings exceed the application limit')
  }
  assertSettingsWriteStillOpen()
  let stageVerified = false
  writeJsonAtomic(path, stored, stage => {
    if (!stageVerified) {
      const staged = readSettingsBytes(stage)
      if (!staged?.equals(encoded)) throw new Error('AI settings staging verification failed')
      stageVerified = true
    }
    const current = readSettingsBytes(path)
    if ((current ? hash(current) : null) !== before.digest) {
      throw new Error('AI settings changed on disk; reload and retry')
    }
  })
  if (encrypt) remember(path, options.cipher, hash(encoded), validated)
  else if (cached?.path === path) cached = undefined
}
