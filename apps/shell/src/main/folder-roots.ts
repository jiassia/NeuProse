import { accessSync, closeSync, constants, openSync, statSync } from 'node:fs'
import { basename, isAbsolute, resolve } from 'node:path'
import type { FolderRoot } from '../shared/home-api'

export const FOLDER_ROOTS_KEY = 'folderRoots'

export function readExtraRoots(settings: Record<string, unknown>, defaultDir: string): string[] {
  const raw = settings[FOLDER_ROOTS_KEY]
  if (!Array.isArray(raw)) return []
  const seen = new Set([resolve(defaultDir)])
  const out: string[] = []
  for (const entry of raw) {
    if (typeof entry !== 'string' || !isAbsolute(entry)) continue
    const key = resolve(entry)
    if (seen.has(key)) continue
    seen.add(key)
    out.push(entry)
  }
  return out
}

export function withExtraRoot(
  extras: readonly string[],
  defaultDir: string,
  path: string,
): string[] | null {
  const key = resolve(path)
  if (key === resolve(defaultDir) || extras.some((e) => resolve(e) === key)) return null
  return [...extras, path]
}

export function withoutExtraRoot(extras: readonly string[], path: string): string[] {
  const key = resolve(path)
  return extras.filter((e) => resolve(e) !== key)
}

export function describeExtraRoot(path: string): FolderRoot {
  const root: FolderRoot = { path, name: basename(path) || path, readable: false, usable: false, removable: true }
  try {
    if (!statSync(path).isDirectory()) return root
    if (process.platform === 'win32') {
      // Windows accessSync does not check the directory ACL. Open handles without
      // creation or truncation so Windows checks access without changing the folder.
      closeSync(openSync(path, constants.O_RDONLY))
      root.readable = true
      closeSync(openSync(path, constants.O_WRONLY))
    } else {
      accessSync(path, constants.R_OK)
      root.readable = true
      accessSync(path, constants.W_OK)
    }
    root.usable = true
  } catch { /* Retain any confirmed read access. */ }
  return root
}
