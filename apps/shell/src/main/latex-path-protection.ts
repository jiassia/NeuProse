import { realpathSync } from 'node:fs'
import { resolve, sep } from 'node:path'

export interface ProtectedLatexPath {
  path: string
  directory: boolean
}

function comparablePath(path: string): string {
  let value: string
  try {
    value = realpathSync.native(path)
  } catch {
    value = resolve(path)
  }
  return process.platform === 'win32' ? value.toLowerCase() : value
}

function containsPath(parent: string, child: string): boolean {
  const root = comparablePath(parent)
  const target = comparablePath(child)
  return target === root || target.startsWith(root.endsWith(sep) ? root : root + sep)
}

export function changesOpenLatex(path: string, entries: Iterable<ProtectedLatexPath>): boolean {
  for (const entry of entries) {
    if (containsPath(path, entry.path) || (entry.directory && containsPath(entry.path, path))) {
      return true
    }
  }
  return false
}
