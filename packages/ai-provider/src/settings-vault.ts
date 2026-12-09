// Main process / CLI only. Do not export this module from the browser entry.
import { Buffer } from 'node:buffer'

export const AI_SETTINGS_VAULT_MARKER = '$neuproseAiSettingsVault'
export const AI_SETTINGS_VAULT_VERSION = 1
export const MAX_AI_SETTINGS_BYTES = 4 * 1024 * 1024
export const MAX_AI_SETTINGS_CIPHERTEXT_BYTES = MAX_AI_SETTINGS_BYTES + 64 * 1024

const CONTEXT = 'NeuProse/ai-settings/v1\n'
const B64_MAX = Math.ceil(MAX_AI_SETTINGS_CIPHERTEXT_BYTES / 3) * 4
const BYTE_ENCODING = /^[A-Za-z0-9+/]+={0,2}$/
const CIPHER_ID = /^[a-z0-9][a-z0-9.-]{0,63}$/
const DEPLOYED_CIPHER_ID = 'windows-dpapi-current-user-v1'
const MAX_DEPTH = 60
const MAX_NODES = 256_000

export interface SettingsVaultCipher {
  readonly id: string
  seal(plaintext: Uint8Array): Uint8Array | Promise<Uint8Array>
  open(ciphertext: Uint8Array): Uint8Array | Promise<Uint8Array>
}

export interface SettingsVaultSyncCipher extends SettingsVaultCipher {
  seal(plaintext: Uint8Array): Uint8Array
  open(ciphertext: Uint8Array): Uint8Array
}

export interface AiSettingsVaultEnvelope {
  readonly [AI_SETTINGS_VAULT_MARKER]: typeof AI_SETTINGS_VAULT_VERSION
  readonly cipher: string
  readonly payload: string
}

export type AiSettingsVaultErrorCode =
  | 'invalid-settings'
  | 'invalid-envelope'
  | 'unsupported-version'
  | 'cipher-unavailable'
  | 'cipher-mismatch'
  | 'seal-failed'
  | 'open-failed'
  | 'size-limit'

const errors: Record<AiSettingsVaultErrorCode, string> = {
  'invalid-settings': 'AI settings are not a valid JSON object.',
  'invalid-envelope': 'Encrypted AI settings have an invalid format.',
  'unsupported-version': 'Encrypted AI settings were written in an unsupported version.',
  'cipher-unavailable': 'The AI settings credential store is unavailable.',
  'cipher-mismatch': 'The AI settings require a different credential store.',
  'seal-failed': 'The credential store could not encrypt the AI settings.',
  'open-failed': 'The credential store could not decrypt the AI settings.',
  'size-limit': 'The AI settings are too large.',
}

export class AiSettingsVaultError extends Error {
  readonly name = 'AiSettingsVaultError'
  constructor(readonly code: AiSettingsVaultErrorCode) { super(errors[code]) }
}

function invalid(code: AiSettingsVaultErrorCode): never {
  // Never include raw settings, ciphertext, or adapter/JSON parser error text.
  throw new AiSettingsVaultError(code)
}

function record(value: unknown): value is Record<string, unknown> {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return false
  const proto = Object.getPrototypeOf(value)
  return proto === Object.prototype || proto === null
}

/** Detect a marked envelope (any version), or one missing its marker but still
 * carrying the deployed credential-store identifier and payload property.
 * Ordinary legacy extensions using unrelated names/values remain valid data. */
export function isAiSettingsVault(value: unknown): boolean {
  if (!record(value)) return false
  if (Object.hasOwn(value, AI_SETTINGS_VAULT_MARKER)) return true
  const algorithm = Object.getOwnPropertyDescriptor(value, 'cipher')
  return algorithm?.value === DEPLOYED_CIPHER_ID && Object.hasOwn(value, 'payload')
}

function parsePayload(value: Record<string, unknown>): { id: string; ciphertext: Buffer } {
  const version = Object.getOwnPropertyDescriptor(value, AI_SETTINGS_VAULT_MARKER)
  if (!version?.enumerable || !('value' in version)) invalid('invalid-envelope')
  if (version.value !== AI_SETTINGS_VAULT_VERSION) invalid('unsupported-version')
  const algorithm = Object.getOwnPropertyDescriptor(value, 'cipher')
  const blob = Object.getOwnPropertyDescriptor(value, 'payload')
  if (Reflect.ownKeys(value).length !== 3 || !algorithm?.enumerable || !blob?.enumerable ||
      !('value' in algorithm) || !('value' in blob)) invalid('invalid-envelope')
  const cipher: unknown = algorithm.value, payload: unknown = blob.value
  if (typeof cipher !== 'string' || !CIPHER_ID.test(cipher) || typeof payload !== 'string')
    invalid('invalid-envelope')
  if (payload.length > B64_MAX) invalid('size-limit')
  if (payload.length % 4 !== 0 || !BYTE_ENCODING.test(payload)) invalid('invalid-envelope')
  const ciphertext = Buffer.from(payload, 'base64')
  if (!ciphertext.length || ciphertext.toString('base64') !== payload) invalid('invalid-envelope')
  if (ciphertext.length > MAX_AI_SETTINGS_CIPHERTEXT_BYTES) invalid('size-limit')
  return { id: cipher, ciphertext }
}

/**
 * Encrypt the whole JSON record rather than assuming an exhaustive secret allowlist:
 * root/provider/customEndpoint/search/media API keys, completion.apiKeys, media OCR
 * tokens and request headers are known examples. Endpoint URLs/headers/body extras
 * and unrecognized or future extension fields can also contain credentials.
 * apiKeyEnv remains an unresolved reference and no environment values are read.
 */
function settingsPlaintext(value: unknown): Uint8Array {
  if (!record(value) || isAiSettingsVault(value)) invalid('invalid-settings')
  let nodes = 0
  let minimumBytes = Buffer.byteLength(CONTEXT, 'utf8')
  // Accumulate a lower bound before materializing the JSON string. For example,
  // many references to one long string must not fan out past the memory budget.
  const charge = (bytes: number): void => {
    minimumBytes += bytes
    if (minimumBytes > MAX_AI_SETTINGS_BYTES) invalid('size-limit')
  }
  const visit = (entry: unknown, depth: number): unknown => {
    if (++nodes > MAX_NODES || depth > MAX_DEPTH) invalid('size-limit')
    if (typeof entry === 'string') {
      charge(Buffer.byteLength(entry, 'utf8') + 2)
      return entry
    }
    charge(1)
    if (entry === null || typeof entry === 'boolean') return entry
    if (typeof entry === 'number' && Number.isFinite(entry)) return entry
    if (Array.isArray(entry)) {
      if (entry.length > MAX_NODES - nodes) invalid('size-limit')
      if (Object.getPrototypeOf(entry) !== Array.prototype || Reflect.ownKeys(entry).length !== entry.length + 1)
        invalid('invalid-settings')
      const list: unknown[] = []
      for (let i = 0; i < entry.length; i++) {
        const item = Object.getOwnPropertyDescriptor(entry, String(i))
        if (!item?.enumerable || !('value' in item)) invalid('invalid-settings')
        list.push(visit(item.value, depth + 1))
      }
      return list
    }
    if (!record(entry)) invalid('invalid-settings')
    const copy: Record<string, unknown> = Object.create(null)
    for (const key of Reflect.ownKeys(entry)) {
      if (typeof key !== 'string') invalid('invalid-settings')
      const item = Object.getOwnPropertyDescriptor(entry, key)
      if (!item?.enumerable || !('value' in item)) invalid('invalid-settings')
      // Optional object fields made undefined by the application's old settings
      // sanitizer were omitted by JSON.stringify. No persisted field is lost.
      if (item.value !== undefined) {
        charge(Buffer.byteLength(key, 'utf8') + 3)
        copy[key] = visit(item.value, depth + 1)
      }
    }
    return copy
  }
  const payload = CONTEXT + JSON.stringify(visit(value, 0))
  const bytes = Buffer.byteLength(payload, 'utf8')
  if (bytes > MAX_AI_SETTINGS_BYTES) invalid('size-limit')
  return Buffer.from(payload, 'utf8')
}

function readSettings(plaintext: Uint8Array): unknown {
  if (!(plaintext instanceof Uint8Array) || !plaintext.byteLength) invalid('open-failed')
  if (plaintext.byteLength > MAX_AI_SETTINGS_BYTES) invalid('size-limit')
  let value: unknown
  try {
    const decoded = new TextDecoder('utf-8', { fatal: true }).decode(plaintext)
    if (!decoded.startsWith(CONTEXT)) invalid('open-failed')
    value = JSON.parse(decoded.slice(CONTEXT.length)) as unknown
  } catch { invalid('open-failed') }
  if (!record(value) || isAiSettingsVault(value)) invalid('open-failed')
  return value
}

function envelope(cipher: string, bytes: Uint8Array): AiSettingsVaultEnvelope {
  if (!(bytes instanceof Uint8Array) || !bytes.byteLength) invalid('seal-failed')
  if (bytes.byteLength > MAX_AI_SETTINGS_CIPHERTEXT_BYTES) invalid('size-limit')
  return { [AI_SETTINGS_VAULT_MARKER]: AI_SETTINGS_VAULT_VERSION,
    cipher, payload: Buffer.from(bytes).toString('base64') }
}

function requireCipher<T extends SettingsVaultCipher>(cipher?: T, id?: string): T {
  if (!cipher || typeof cipher.id !== 'string' || !CIPHER_ID.test(cipher.id)) invalid('cipher-unavailable')
  if (id !== undefined && cipher.id !== id) invalid('cipher-mismatch')
  return cipher
}

export function decodeAiSettingsVaultSync(value: unknown, adapter?: SettingsVaultSyncCipher): unknown {
  if (!record(value)) invalid('invalid-settings')
  if (!isAiSettingsVault(value)) return value
  const { id, ciphertext } = parsePayload(value)
  const cipher = requireCipher(adapter, id)
  let opened: Uint8Array
  try { opened = cipher.open(ciphertext) } catch { invalid('open-failed') }
  try { return readSettings(opened) } finally { if (opened instanceof Uint8Array) opened.fill(0) }
}

export async function decodeAiSettingsVault(value: unknown, adapter?: SettingsVaultCipher): Promise<unknown> {
  if (!record(value)) invalid('invalid-settings')
  if (!isAiSettingsVault(value)) return value
  const { id, ciphertext } = parsePayload(value)
  const cipher = requireCipher(adapter, id)
  let opened: Uint8Array
  try { opened = await cipher.open(ciphertext) } catch { invalid('open-failed') }
  try { return readSettings(opened) } finally { if (opened instanceof Uint8Array) opened.fill(0) }
}

export function encodeAiSettingsVaultSync(value: unknown, adapter: SettingsVaultSyncCipher): AiSettingsVaultEnvelope {
  const cipher = requireCipher(adapter)
  const plain = settingsPlaintext(value)
  try {
    let bytes: Uint8Array
    try { bytes = cipher.seal(plain) } catch { invalid('seal-failed') }
    return envelope(cipher.id, bytes)
  } finally { plain.fill(0) }
}

export async function encodeAiSettingsVault(value: unknown, adapter: SettingsVaultCipher): Promise<AiSettingsVaultEnvelope> {
  const cipher = requireCipher(adapter)
  const plain = settingsPlaintext(value)
  try {
    let bytes: Uint8Array
    try { bytes = await cipher.seal(plain) } catch { invalid('seal-failed') }
    return envelope(cipher.id, bytes)
  } finally { plain.fill(0) }
}
