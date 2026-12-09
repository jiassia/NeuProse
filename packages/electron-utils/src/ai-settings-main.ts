import { createHash } from 'node:crypto'
import { closeSync, fstatSync, openSync, readSync } from 'node:fs'
import {
  decodeAiSettingsVaultSync,
  encodeAiSettingsVaultSync,
  isAiSettingsVault,
  MAX_AI_SETTINGS_BYTES,
  MAX_AI_SETTINGS_CIPHERTEXT_BYTES,
  type SettingsVaultSyncCipher,
} from '../../ai-provider/src/settings-vault'
import { windowsDpapiCipher } from '../../ai-provider/src/settings-vault-dpapi'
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
  readonly cipher: SettingsVaultSyncCipher
}
const defaults = (): VaultOptions => ({
  // Preview writes require explicit opt-in. An encrypted file always remains
  // encrypted, even if a later launch does not opt in again.
  enableEncryption: process.env.NEUPROSE_AI_SETTINGS_VAULT === '1',
  cipher: windowsDpapiCipher,
})

let cached: { path: string; cipher: SettingsVaultSyncCipher; digest: string; settings: unknown } | undefined

function readSettingsBytes(path: string): Buffer | null {
  let descriptor: number
  try { descriptor = openSync(path, 'r') }
  catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return null
    throw new Error('Unable to open AI settings')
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

function readSnapshot(path: string, cipher: SettingsVaultSyncCipher): ReadSnapshot {
  const bytes = readSettingsBytes(path)
  if (!bytes) return { digest: null, encrypted: false, settings: {} }
  const digest = hash(bytes)
  const prior = cached
  if (prior?.path === path && prior.cipher === cipher && prior.digest === digest) {
    return { digest, encrypted: true, settings: structuredClone(prior.settings) }
  }
  const raw = parse(bytes)
  if (!isAiSettingsVault(raw)) {
    if (bytes.length > MAX_LEGACY_BYTES) throw new Error('AI settings exceed the application limit')
    return { digest, encrypted: false, settings: raw }
  }
  const settings = decodeAiSettingsVaultSync(raw, cipher)
  cached = { path, cipher, digest, settings: structuredClone(settings) }
  return { digest, encrypted: true, settings }
}

/** Reads both formats. Invalid/locked settings are never silently replaced with defaults. */
export function readStoredAiSettings(path: string): unknown {
  return readSnapshot(path, defaults().cipher).settings
}

export function loadElectronAiSettings(path: string): AiSettings {
  return resolveAiSettings(readStoredAiSettings(path), defaultAiSettings())
}

/** Synchronous: the Settings UI has a sync flush path at window unload. */
export function updateElectronAiSettings(
  path: string,
  update: (settings: unknown) => unknown,
  options: VaultOptions = defaults(),
): void {
  const before = readSnapshot(path, options.cipher)
  const next = update(before.settings)
  let stored = next
  const optIn = before.encrypted || options.enableEncryption
  let serialized: string | undefined
  try { serialized = JSON.stringify(next) }
  catch { throw new Error('Invalid AI settings value') }
  if (!serialized || Buffer.byteLength(serialized) > MAX_LEGACY_BYTES) {
    throw new Error('AI settings exceed the application limit')
  }
  const validated = parse(Buffer.from(serialized))
  if (isAiSettingsVault(validated)) throw new Error('AI settings already contain a vault envelope')
  if (optIn) {
    stored = encodeAiSettingsVaultSync(next, options.cipher)
    const restored = decodeAiSettingsVaultSync(stored, options.cipher)
    if (JSON.stringify(restored) !== serialized) throw new Error('AI settings encryption verification failed')
  }
  const encoded = Buffer.from(JSON.stringify(stored, null, 2))
  if (encoded.length > (optIn ? MAX_DISK_BYTES : MAX_LEGACY_BYTES)) {
    throw new Error('AI settings exceed the application limit')
  }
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
  if (optIn) cached = { path, cipher: options.cipher, digest: hash(encoded), settings: validated }
  else if (cached?.path === path) cached = undefined
}
