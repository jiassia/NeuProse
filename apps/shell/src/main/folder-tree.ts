import {
  cpSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  realpathSync,
  renameSync,
  rmSync,
  statSync,
  watch,
  type FSWatcher,
} from 'node:fs'
import { basename, dirname, extname, join, resolve, sep } from 'node:path'
import type {
  FolderEntry,
  FolderListing,
  FolderRoot,
  MoveConflictPolicy,
  MoveResult,
  RecentEntry,
  RenameResult,
} from '../shared/home-api'
import { isValidRenameName } from './rename-validation'
import { statPathEntries } from './recent-files'
import { mkdirDirs } from '@neuprose/electron-utils'

import { isHiddenEntry, isSupportedTreeFile } from './folder-entry-filter'
import { describeExtraRoot } from './folder-roots'
export { isHiddenEntry, isSupportedTreeFile, TREE_FILE_EXTENSIONS } from './folder-entry-filter'

function realOrResolved(path: string): string {
  try {
    return realpathSync.native(path)
  } catch {
    return resolve(path)
  }
}

const withTrailingSep = (dir: string): string => (dir.endsWith(sep) ? dir : dir + sep)

export function isInsideRoot(root: string, path: string): boolean {
  const realRoot = realOrResolved(root)
  let probe = resolve(path)
  const missing: string[] = []
  while (!existsSync(probe)) {
    const parent = dirname(probe)
    if (parent === probe) return false
    missing.unshift(basename(probe))
    probe = parent
  }
  const real = join(realOrResolved(probe), ...missing)
  return real === realRoot || real.startsWith(withTrailingSep(realRoot))
}

export function describeRoot(root: string): FolderRoot {
  try {
    mkdirDirs(root)
  } catch { /* A missing default root is reported below. */ }
  return { ...describeExtraRoot(root), removable: false }
}

function hasVisibleSubfolder(dir: string): boolean {
  try {
    return readdirSync(dir, { withFileTypes: true }).some(
      (d) => d.isDirectory() && !isHiddenEntry(dir, d.name, true),
    )
  } catch {
    return false
  }
}

export function listFolder(dir: string, starredPaths: ReadonlySet<string>): FolderListing {
  const folders: FolderEntry[] = []
  const filePaths: string[] = []
  let dirents: import('node:fs').Dirent[]
  try {
    dirents = readdirSync(dir, { withFileTypes: true })
  } catch {
    return { dir, folders: [], files: [], missing: true }
  }
  for (const d of dirents) {
    const path = join(dir, d.name)
    if (d.isDirectory()) {
      if (isHiddenEntry(dir, d.name, true)) continue
      let mtimeMs: number
      try {
        mtimeMs = statSync(path).mtimeMs
      } catch {
        continue
      }
      folders.push({ path, name: d.name, mtimeMs, hasSubfolders: hasVisibleSubfolder(path) })
    } else if (d.isFile() && !isHiddenEntry(dir, d.name, false) && isSupportedTreeFile(d.name)) {
      filePaths.push(path)
    }
  }
  folders.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }))
  const files: RecentEntry[] = statPathEntries(filePaths, starredPaths)
    .filter((e) => !e.missing)
    .sort((a, b) => b.mtimeMs - a.mtimeMs)
  return { dir, folders, files }
}

export function pathsUnder(dir: string, candidates: Iterable<string>): string[] {
  const base = resolve(dir)
  const prefix = withTrailingSep(base)
  const out = new Set<string>()
  for (const path of candidates) {
    const resolved = resolve(path)
    if (resolved !== base && resolved.startsWith(prefix)) {
      out.add(path)
    }
  }
  return [...out]
}

export interface FolderErrors {
  badArgs: string
  badName: string
  missing: string
  exists: string
  failed: string
}

export function createFolder(parent: string, name: string, errors: FolderErrors): RenameResult {
  const trimmed = name.trim()
  if (!isValidRenameName(trimmed)) return { ok: false, error: errors.badName }
  if (!existsSync(parent)) return { ok: false, error: errors.missing }
  const target = join(parent, trimmed)
  if (existsSync(target)) return { ok: false, error: errors.exists }
  try {
    mkdirSync(target)
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : errors.failed }
  }
  return { ok: true, path: target }
}

export function uniqueNameIn(dir: string, name: string, isDir = false): string {
  if (!existsSync(join(dir, name))) return name
  const ext = isDir ? '' : extname(name)
  const base = name.slice(0, name.length - ext.length)
  for (let i = 2; ; i++) {
    const candidate = `${base} (${i})${ext}`
    if (!existsSync(join(dir, candidate))) return candidate
  }
}

export function moveOnDisk(from: string, to: string): void {
  try {
    renameSync(from, to)
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'EXDEV') throw err
    const owned = mkdtempSync(join(dirname(to), '.neuprose-move-'))
    const candidate = join(owned, 'content')
    try {
      cpSync(from, candidate, { recursive: true, errorOnExist: true, force: false, verbatimSymlinks: true })
      if (existsSync(to)) throw new Error('Move destination appeared before publication: ' + to, { cause: err })
      renameSync(candidate, to)
      // Never remove the source before a complete copy has reached its final name.
      rmSync(from, { recursive: true, force: false })
    } finally {
      try { rmSync(owned, { recursive: true, force: true }) } catch { /* private staging only */ }
    }
  }
}

export interface ReplacedItem {
  commit: () => void
  rollback: () => void
}

export interface MoveOptions {

  replaceExisting: (path: string) => ReplacedItem
}

export function isSelfOrDescendant(path: string, dir: string): boolean {
  const a = resolve(path)
  const b = resolve(dir)
  return a === b || b.startsWith(withTrailingSep(a))
}

export function movePathsInto(
  paths: readonly string[],
  targetDir: string,
  policy: MoveConflictPolicy,
  errors: FolderErrors,
  options: MoveOptions,
): MoveResult {
  const result: MoveResult = { moved: [], conflicts: [], failed: [] }
  if (!existsSync(targetDir)) {
    for (const p of paths) result.failed.push({ path: p, error: errors.missing })
    return result
  }
  for (const from of paths) {
    if (!existsSync(from)) {
      result.failed.push({ path: from, error: errors.missing })
      continue
    }
    if (dirname(resolve(from)) === resolve(targetDir)) continue
    let isDir: boolean
    try {
      isDir = statSync(from).isDirectory()
    } catch {
      result.failed.push({ path: from, error: errors.missing })
      continue
    }
    if (isDir && isSelfOrDescendant(from, targetDir)) {
      result.failed.push({ path: from, error: errors.badArgs })
      continue
    }
    const name = basename(from)
    let to = join(targetDir, name)
    let replaced: ReplacedItem | undefined
    if (existsSync(to)) {
      if (policy === 'ask' || policy === 'skip') {
        result.conflicts.push(from)
        continue
      }
      if (policy === 'keepBoth') {
        to = join(targetDir, uniqueNameIn(targetDir, name, isDir))
      } else {
        try {
          replaced = options.replaceExisting(to)
        } catch (err) {
          result.failed.push({
            path: from,
            error: err instanceof Error ? err.message : errors.failed,
          })
          continue
        }
      }
    }
    try {
      moveOnDisk(from, to)
    } catch (err) {

      let detail = err instanceof Error ? err.message : errors.failed
      if (replaced) {
        try { replaced.rollback() } catch (rollbackError) {
          detail += '; ' + (rollbackError instanceof Error ? rollbackError.message : errors.failed)
        }
      }
      result.failed.push({ path: from, error: detail })
      continue
    }
    // The move has committed; a recent-files or UI bookkeeping failure is not
    // authority to restore the old target over the user's newly moved item.
    result.moved.push({ from, to })
    try { replaced?.commit() } catch (error) {
      result.failed.push({ path: to, error: 'Moved, but post-move bookkeeping failed: ' + (error instanceof Error ? error.message : errors.failed) })
    }
  }
  return result
}

export function renameFolder(dir: string, newName: string, errors: FolderErrors): RenameResult {
  const name = newName.trim()
  if (!isValidRenameName(name)) return { ok: false, error: errors.badName }
  if (!existsSync(dir)) return { ok: false, error: errors.missing }
  const target = join(dirname(dir), name)
  if (target === dir) return { ok: true, path: dir }
  if (existsSync(target) && !isSameEntry(dir, target)) return { ok: false, error: errors.exists }
  try {
    renameSync(dir, target)
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : errors.failed }
  }
  return { ok: true, path: target }
}

function isSameEntry(a: string, b: string): boolean {
  try {
    const sa = statSync(a)
    const sb = statSync(b)
    return sa.dev === sb.dev && sa.ino === sb.ino
  } catch {
    return false
  }
}

export function rebasePath(path: string, oldDir: string, newDir: string): string {
  const abs = resolve(path)
  const base = resolve(oldDir)

  if (abs !== base && !abs.startsWith(withTrailingSep(base))) return path
  return join(newDir, abs.slice(base.length))
}

const WATCH_DEBOUNCE_MS = 250

export class FolderWatcher {
  private watcher: FSWatcher | null = null
  private pending = new Set<string>()
  private timer: NodeJS.Timeout | null = null

  get active(): boolean {
    return this.watcher !== null
  }

  constructor(
    private readonly root: string,
    private readonly onChange: (dirs: string[]) => void,
  ) {
    try {
      this.watcher = watch(root, { recursive: true, persistent: false }, (_event, filename) => {
        this.note(filename)
      })
      this.watcher.on('error', () => this.close())
    } catch {
      this.watcher = null
    }
  }

  private note(filename: string | Buffer | null): void {
    const rel = filename == null ? '' : filename.toString()
    const changed = rel ? join(this.root, rel) : this.root

    this.pending.add(dirname(changed))
    let isDir: boolean
    try {
      isDir = statSync(changed).isDirectory()
    } catch {
      isDir = false
    }
    if (isDir) this.pending.add(changed)
    if (this.timer) clearTimeout(this.timer)
    this.timer = setTimeout(() => {
      this.timer = null
      const dirs = [...this.pending]
      this.pending.clear()
      this.onChange(dirs)
    }, WATCH_DEBOUNCE_MS)
  }

  close(): void {
    if (this.timer) clearTimeout(this.timer)
    this.timer = null
    this.watcher?.close()
    this.watcher = null
  }
}
