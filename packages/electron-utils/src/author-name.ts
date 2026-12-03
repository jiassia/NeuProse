import { readFileSync } from 'node:fs'
import { userInfo } from 'node:os'
import { join } from 'node:path'

export const AUTHOR_NAME_KEY = 'authorName'
export const AUTHOR_NAME_MAX = 120
const FALLBACK = 'User'

export function sanitizeAuthorName(value: unknown): string {
  if (typeof value !== 'string') return ''
  return value.trim().replace(/\s+/g, ' ').slice(0, AUTHOR_NAME_MAX)
}

export function readAuthorNameSetting(settingsPath: string): string {
  try {
    const raw: unknown = JSON.parse(readFileSync(settingsPath, 'utf8'))
    if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return ''
    return sanitizeAuthorName((raw as Record<string, unknown>)[AUTHOR_NAME_KEY])
  } catch {
    return ''
  }
}

export function systemAuthorName(): string {
  try {
    return sanitizeAuthorName(userInfo().username) || FALLBACK
  } catch {
    return FALLBACK
  }
}

export function resolveAuthorName(settingsPath: string): string {
  return readAuthorNameSetting(settingsPath) || systemAuthorName()
}

export function configuredAuthorName(app: { getPath(name: 'userData'): string }): string {
  return resolveAuthorName(join(app.getPath('userData'), 'app-settings.json'))
}
