import { readdir, stat } from 'node:fs/promises'
import { basename, dirname, extname, isAbsolute, join, relative, sep } from 'node:path'

export interface Listing {
  files: string[]
  dirs: string[]
}

export interface WikiFs {
  isFile(path: string): Promise<boolean>
  list(dir: string): Promise<Listing>
}

export const SKIP_DIRS = new Set([
  '.git',
  '.obsidian',
  '.trash',
  'node_modules',
  '.venv',
  'venv',
  '__pycache__',
  '.DS_Store',
])

const NOTE_EXTS = ['.md', '.markdown', '.txt']

export const MAX_DEPTH = 6

const MAX_ENTRIES = 20000

const LISTING_TTL_MS = 2000

const MAX_CACHED_DIRS = 8000

interface CachedListing extends Listing {
  mtimeMs: number
  checkedAt: number
}

export function nodeFs(): WikiFs {
  const cache = new Map<string, CachedListing>()
  return {
    isFile: async (path) => {
      try {
        return (await stat(path)).isFile()
      } catch {
        return false
      }
    },
    list: async (dir) => {
      const now = Date.now()
      const hit = cache.get(dir)
      if (hit && now - hit.checkedAt < LISTING_TTL_MS) return hit
      const mtimeMs = (await stat(dir)).mtimeMs
      if (hit && hit.mtimeMs === mtimeMs) {
        hit.checkedAt = now
        return hit
      }
      const files: string[] = []
      const dirs: string[] = []
      for (const entry of await readdir(dir, { withFileTypes: true })) {
        if (entry.isDirectory()) dirs.push(entry.name)
        else if (entry.isFile()) files.push(entry.name)
      }
      if (cache.size >= MAX_CACHED_DIRS) cache.clear()
      const listing = { files, dirs, mtimeMs, checkedAt: now }
      cache.set(dir, listing)
      return listing
    },
  }
}

export interface SplitTarget {

  name: string

  fragment: string
}

export function splitTarget(raw: string): SplitTarget {
  const hash = raw.indexOf('#')
  if (hash < 0) return { name: raw.trim(), fragment: '' }
  return { name: raw.slice(0, hash).trim(), fragment: raw.slice(hash + 1).trim() }
}

export interface ResolvedLink {

  path: string
  fragment: string

  found: boolean
}

function escapesVault(name: string): boolean {
  if (name === '') return true
  if (isAbsolute(name)) return true
  return name.split(/[\\/]/).some((segment) => segment === '..')
}

function candidatePaths(dir: string, name: string): string[] {
  if (extname(name)) return [join(dir, name)]
  return NOTE_EXTS.map((ext) => join(dir, `${name}${ext}`))
}

async function firstExisting(fs: WikiFs, dir: string, name: string): Promise<string | null> {
  for (const candidate of candidatePaths(dir, name)) {
    if (await fs.isFile(candidate)) return candidate
  }
  return null
}

const hasDir = (name: string): boolean => /[\\/]/.test(name)

const slashes = (path: string): string => path.split(sep).join('/')

export interface ResolveOptions {

  fromPath: string

  root: string
}

export async function resolveWikiLinks(
  targets: readonly string[],
  options: ResolveOptions,
  fs: WikiFs = nodeFs(),
): Promise<Map<string, ResolvedLink>> {
  const out = new Map<string, ResolvedLink>()
  if (targets.length === 0) return out

  const pending: { raw: string; name: string; fragment: string }[] = []
  for (const raw of targets) {
    if (out.has(raw)) continue
    const { name, fragment } = splitTarget(raw)
    out.set(raw, { path: '', fragment, found: false })

    if (name === '') {
      out.set(raw, { path: options.fromPath, fragment, found: options.fromPath !== '' })
      continue
    }

    if (escapesVault(name)) continue
    pending.push({ raw, name, fragment })
  }
  if (pending.length === 0) return out

  const remaining: typeof pending = []
  const bases = [options.fromPath ? dirname(options.fromPath) : '', options.root].filter(Boolean)
  for (const item of pending) {
    let hit: string | null = null
    for (const base of bases) {
      if (base === options.root && !hasDir(item.name)) continue
      hit = await firstExisting(fs, base, item.name)
      if (hit) break
    }
    if (hit) out.set(item.raw, { path: hit, fragment: item.fragment, found: true })
    else remaining.push(item)
  }

  if (remaining.length > 0 && options.root) {
    const wanted = new Map<string, typeof remaining>()

    const wantedPaths: string[] = []
    for (const item of remaining) {
      const key = hasDir(item.name) ? slashes(item.name) : item.name
      const list = wanted.get(key)
      if (list) list.push(item)
      else {
        wanted.set(key, [item])
        if (hasDir(key)) wantedPaths.push(key)
      }
    }
    if (wanted.size > 0) {
      let queue: { dir: string; depth: number }[] = [{ dir: options.root, depth: 0 }]
      let budget = MAX_ENTRIES
      while (queue.length > 0 && wanted.size > 0 && budget > 0) {
        const next: typeof queue = []
        const listings = await Promise.all(

          queue.map((step) => fs.list(step.dir).catch((): Listing => ({ files: [], dirs: [] }))),
        )
        for (const [i, { dir, depth }] of queue.entries()) {
          const listing = listings[i]!
          budget -= listing.files.length + listing.dirs.length
          const relDir = slashes(relative(options.root, dir))
          for (const file of listing.files) {

            const stem = basename(file, extname(file))
            const names = new Set([file, stem])
            if (wantedPaths.length > 0 && relDir) {
              for (const key of wantedPaths) {
                if (!wanted.has(key)) continue
                const tail = `/${key}`
                for (const spelled of [`${relDir}/${file}`, `${relDir}/${stem}`]) {
                  if (spelled.endsWith(tail)) names.add(key)
                }
              }
            }
            const satisfied: string[] = []
            for (const key of names) {
              const items = wanted.get(key)
              if (!items) continue
              for (const item of items) {
                if (out.get(item.raw)?.found) continue
                out.set(item.raw, { path: join(dir, file), fragment: item.fragment, found: true })
                if (!satisfied.includes(key)) satisfied.push(key)
              }
            }
            if (satisfied.length === 0) continue
            for (const key of satisfied) wanted.delete(key)
            if (wanted.size === 0) break
          }
          if (wanted.size === 0 || budget <= 0 || depth + 1 > MAX_DEPTH) continue
          for (const sub of listing.dirs) {
            if (SKIP_DIRS.has(sub)) continue
            next.push({ dir: join(dir, sub), depth: depth + 1 })
          }
        }
        queue = next
      }
    }
  }

  return out
}
