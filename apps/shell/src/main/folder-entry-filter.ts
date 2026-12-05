import { existsSync } from 'node:fs'
import { extname, join } from 'node:path'
import { ALL_DOCUMENT_EXTENSIONS } from './app-routing'

export const TREE_FILE_EXTENSIONS: ReadonlySet<string> = new Set(ALL_DOCUMENT_EXTENSIONS)

const HIDDEN_DIR_NAMES = new Set(['node_modules', '__macosx'])
const HIDDEN_FILE_NAMES = new Set(['thumbs.db', 'desktop.ini'])

const MD_ASSET_MANIFEST = '.neuprose-assets.json'

export function isSupportedTreeFile(name: string): boolean {
  return TREE_FILE_EXTENSIONS.has(extname(name).slice(1).toLowerCase())
}

export function isHiddenEntry(dir: string, name: string, isDir: boolean): boolean {
  if (name.startsWith('.') || name.startsWith('~$')) return true
  const lower = name.toLowerCase()
  if (isDir) {
    if (HIDDEN_DIR_NAMES.has(lower)) return true
    if (lower === 'assets' && existsSync(join(dir, name, MD_ASSET_MANIFEST))) return true
    return false
  }
  return HIDDEN_FILE_NAMES.has(lower)
}
