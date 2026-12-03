import type { DocProtection } from './types'

export const DEFAULT_SPIN_COUNT = 100000

export const MAX_SPIN_COUNT = 1000000

export function resolveSpinCount(raw: unknown): number {
  if (raw === undefined || raw === null || raw === '') return DEFAULT_SPIN_COUNT
  const value = typeof raw === 'string' ? Number(raw.trim()) : (raw as number)
  if (typeof value !== 'number' || !Number.isFinite(value)) {
    throw new Error(`invalid spinCount: ${String(raw)}`)
  }
  if (!Number.isInteger(value)) {
    throw new Error(`invalid spinCount: ${String(raw)}`)
  }
  if (value < 0) {
    throw new Error(`invalid spinCount: ${String(raw)}`)
  }

  if (value > MAX_SPIN_COUNT) return MAX_SPIN_COUNT
  return value
}

function toBase64(bytes: Uint8Array): string {
  let bin = ''
  for (const b of bytes) bin += String.fromCharCode(b)
  return btoa(bin)
}

function fromBase64(b64: string): Uint8Array | null {
  try {
    const bin = atob(b64)
    const out = new Uint8Array(bin.length)
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i)
    return out
  } catch {
    return null
  }
}

function utf16le(text: string): Uint8Array {
  const out = new Uint8Array(text.length * 2)
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i)
    out[i * 2] = code & 0xff
    out[i * 2 + 1] = code >> 8
  }
  return out
}

function concat(a: Uint8Array, b: Uint8Array): Uint8Array {
  const out = new Uint8Array(a.length + b.length)
  out.set(a, 0)
  out.set(b, a.length)
  return out
}

async function iteratedSha512(
  password: string,
  salt: Uint8Array,
  spinCount: number,
): Promise<Uint8Array> {
  const subtle = globalThis.crypto.subtle
  const digest = async (bytes: Uint8Array) =>
    new Uint8Array(await subtle.digest('SHA-512', bytes as unknown as ArrayBuffer))
  let hash = await digest(concat(salt, utf16le(password)))
  const iter = new Uint8Array(4)
  const view = new DataView(iter.buffer)
  for (let i = 0; i < spinCount; i++) {
    view.setUint32(0, i, true)
    hash = await digest(concat(hash, iter))
  }
  return hash
}

export async function hashProtectionPassword(
  password: string,
  spinCount = DEFAULT_SPIN_COUNT,
): Promise<{ hash: string; salt: string; spinCount: number; algorithmSid: number }> {

  const resolved = resolveSpinCount(spinCount)
  const salt = globalThis.crypto.getRandomValues(new Uint8Array(16))
  const hash = await iteratedSha512(password, salt, resolved)
  return { hash: toBase64(hash), salt: toBase64(salt), spinCount: resolved, algorithmSid: 14 }
}

export async function verifyProtectionPassword(
  password: string,
  protection: Pick<DocProtection, 'hash' | 'salt' | 'spinCount' | 'algorithmSid'>,
): Promise<boolean> {
  if (!protection.hash) return true
  if ((protection.algorithmSid ?? 14) !== 14) return false

  if (!protection.salt) {
    return false
  }

  const rawSpin = protection.spinCount ?? DEFAULT_SPIN_COUNT
  const numericSpin = typeof rawSpin === 'string' ? Number(String(rawSpin).trim()) : rawSpin
  if (
    typeof numericSpin === 'number' &&
    Number.isFinite(numericSpin) &&
    numericSpin > MAX_SPIN_COUNT
  ) {
    return false
  }
  const spinCount = resolveSpinCount(rawSpin)
  const salt = fromBase64(protection.salt)
  if (!salt) return false
  const hash = await iteratedSha512(password, salt, spinCount)
  return toBase64(hash) === protection.hash
}
