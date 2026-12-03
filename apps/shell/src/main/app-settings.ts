import { randomUUID } from 'node:crypto'
import { readFileSync, renameSync, unlinkSync, writeFileSync } from 'node:fs'
import { COMMAND_MODES, COMMAND_MODE_DEFAULT, type CommandMode } from '../shared/home-api'

export function readAppSettings(path: string): Record<string, unknown> {
  try {
    const raw: unknown = JSON.parse(readFileSync(path, 'utf8'))
    if (raw && typeof raw === 'object' && !Array.isArray(raw)) {
      return raw as Record<string, unknown>
    }
  } catch {

  }
  return {}
}

function replaceSettingsFile(tempPath: string, path: string): void {
  for (let attempt = 0; ; attempt++) {
    try {
      renameSync(tempPath, path)
      return
    } catch (error) {
      const code = (error as NodeJS.ErrnoException).code
      if (attempt >= 2 || (code !== 'EPERM' && code !== 'EBUSY')) throw error

      Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 10 * (attempt + 1))
    }
  }
}

export function writeAppSettings(path: string, updates: Record<string, unknown>): void {
  const settings = { ...readAppSettings(path), ...updates }
  const tempPath = `${path}.${process.pid}.${randomUUID()}.tmp`
  try {
    writeFileSync(tempPath, JSON.stringify(settings, null, 2), {
      encoding: 'utf8',
      flag: 'wx',
      flush: true,
    })
    replaceSettingsFile(tempPath, path)
  } catch (error) {
    try {
      unlinkSync(tempPath)
    } catch {

    }
    throw error
  }
}

export function writeAppSetting(path: string, key: string, value: unknown): void {
  writeAppSettings(path, { [key]: value })
}

function isCommandMode(value: unknown): value is CommandMode {
  return COMMAND_MODES.some((mode) => mode === value)
}

export function readCommandModeSetting(path: string): CommandMode {
  const value = readAppSettings(path).commandMode
  return isCommandMode(value) ? value : COMMAND_MODE_DEFAULT
}

export function writeCommandModeSetting(path: string, mode: unknown): boolean {
  if (!isCommandMode(mode)) return false
  writeAppSettings(path, { commandMode: mode })
  return true
}

export function writeAppSettingThen<T>(
  path: string,
  key: string,
  value: T,
  apply: (value: T) => void,
): void {
  writeAppSetting(path, key, value)
  apply(value)
}
