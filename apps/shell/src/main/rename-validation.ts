import { statSync } from 'node:fs'





// eslint-disable-next-line no-control-regex -- the C0 range IS the check: Windows forbids controls in names.
export const RENAME_ILLEGAL_NAME_CHARS = /[\\/:*?"<>|\u0000-\u001f]/

const RENAME_RESERVED_BASE = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])(\..*)?$/i

export function isValidRawRenameName(newName: string): boolean {
  if (newName !== newName.trim()) return false
  return isValidRenameName(newName.trim())
}

export function isValidRenameName(name: string): boolean {
  if (name.length === 0 || name.length > 255) return false
  if (RENAME_ILLEGAL_NAME_CHARS.test(name)) return false

  if (name.endsWith('.') || name.endsWith(' ')) return false
  if (RENAME_RESERVED_BASE.test(name)) return false
  return true
}

export function isSameFile(a: string, b: string): boolean {
  try {
    const sa = statSync(a)
    const sb = statSync(b)
    return sa.dev === sb.dev && sa.ino === sb.ino
  } catch {
    return false
  }
}

export function pdfSaveAsTarget(
  picked: { canceled: boolean; filePath?: string },
  currentPath: string,
): string | null {
  if (picked.canceled || !picked.filePath) return null
  if (picked.filePath === currentPath || isSameFile(picked.filePath, currentPath)) return null
  return picked.filePath
}
