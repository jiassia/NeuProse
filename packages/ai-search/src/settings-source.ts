import { createReadStream } from 'node:fs'
import { defaultAiSettings, resolveAiSettings, type AiSettings } from '@neuprose/ai-provider'
import {
  AiSettingsVaultError,
  decodeAiSettingsVault,
  MAX_AI_SETTINGS_CIPHERTEXT_BYTES,
  type SettingsVaultCipher,
} from '../../ai-provider/src/settings-vault'

/** The host owns decryption. Tools consume only a resolved in-memory snapshot. */
export type AiSettingsSource = string | (() => AiSettings | Promise<AiSettings>)

const MAX_FILE_BYTES = Math.ceil(MAX_AI_SETTINGS_CIPHERTEXT_BYTES / 3) * 4 + 4096

async function readSettingsText(path: string): Promise<string | null> {
  // The inclusive end offset allows one extra byte to detect an oversized file
  // without allocating for an arbitrarily large override path.
  const stream = createReadStream(path, { end: MAX_FILE_BYTES })
  const chunks: Buffer[] = []
  let total = 0
  try {
    for await (const chunk of stream) {
      total += chunk.length
      if (total > MAX_FILE_BYTES) throw new AiSettingsVaultError('size-limit')
      chunks.push(chunk)
    }
    return new TextDecoder('utf-8', { fatal: true }).decode(Buffer.concat(chunks, total))
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return null
    if (error instanceof AiSettingsVaultError) throw error
    throw new Error('AI settings file could not be read', { cause: error })
  } finally {
    stream.destroy()
  }
}

export async function readAiSettingsFile(path: string, cipher?: SettingsVaultCipher): Promise<AiSettings> {
  const text = await readSettingsText(path)
  if (text === null) return resolveAiSettings({}, defaultAiSettings())
  let stored: unknown
  try {
    stored = JSON.parse(text)
  } catch {
    // V8 may include input bytes in a SyntaxError; never expose the file contents.
    throw new Error('AI settings file is not valid JSON')
  }
  // Never treat a locked/unsupported envelope as an empty plaintext settings file.
  const settings = await decodeAiSettingsVault(stored, cipher)
  try {
    return resolveAiSettings(settings, defaultAiSettings())
  } catch {
    throw new Error('AI settings file has an invalid settings object')
  }
}

export async function loadAiSettingsSource(source: AiSettingsSource): Promise<AiSettings> {
  return typeof source === 'function' ? source() : readAiSettingsFile(source)
}
