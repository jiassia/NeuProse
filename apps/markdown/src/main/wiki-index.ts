import { readFile, stat } from 'node:fs/promises'
import { basename, extname, join, relative } from 'node:path'

import { MAX_DEPTH, SKIP_DIRS, nodeFs, resolveWikiLinks } from './wiki-resolve'
import type { WikiFs } from './wiki-resolve'

const NOTE_EXTS = new Set(['.md', '.markdown', '.txt'])

export const MAX_INDEX_FILES = 2000

export interface VaultFs extends WikiFs {
  read(path: string): Promise<string>
  mtimeMs(path: string): Promise<number>
}

export function nodeVaultFs(): VaultFs {
  const fs = nodeFs()
  return {
    ...fs,
    read: (path) => readFile(path, 'utf8'),
    mtimeMs: (path) =>
      stat(path)
        .then((s) => s.mtimeMs)
        .catch(() => 0),
  }
}

import { extractTags, extractWikiTargets } from '../shared/wiki-extract'
export { extractTags, extractWikiTargets }

export interface VaultFileEntry {
  path: string
  mtimeMs: number

  targets: string[]

  tags: string[]
}

interface IndexState {
  files: Map<string, VaultFileEntry>

  edges: Map<string, { mtimeMs: number; to: { target: string; path: string }[] }>
}

const indexes = new Map<string, IndexState>()

const building = new Map<string, Promise<unknown>>()

function indexFor(root: string): IndexState {
  let state = indexes.get(root)
  if (!state) {
    state = { files: new Map(), edges: new Map() }
    indexes.set(root, state)
  }
  return state
}

function refreshFiles(root: string, fs: VaultFs): Promise<IndexState> {
  const state = indexFor(root)
  const seen = new Set<string>()

  const before = new Set(state.files.keys())
  let setMoved = false
  let queue: { dir: string; depth: number }[] = [{ dir: root, depth: 0 }]
  let budget = MAX_INDEX_FILES * 4
  return (async () => {
    while (queue.length > 0 && seen.size < MAX_INDEX_FILES && budget > 0) {
      const next: typeof queue = []
      for (const { dir, depth } of queue) {
        let listing: { files: string[]; dirs: string[] }
        try {
          listing = await fs.list(dir)
        } catch {
          continue
        }
        budget -= listing.files.length + listing.dirs.length
        for (const file of listing.files) {
          if (!NOTE_EXTS.has(extname(file).toLowerCase())) continue
          const path = join(dir, file)
          if (seen.has(path)) continue
          seen.add(path)
          const mtimeMs = await fs.mtimeMs(path)
          const known = state.files.get(path)
          if (known && known.mtimeMs === mtimeMs) continue
          let targets: string[]
          let tags: string[]
          try {
            const text = await fs.read(path)
            targets = extractWikiTargets(text)
            tags = extractTags(text)
          } catch {
            continue
          }
          state.files.set(path, { path, mtimeMs, targets, tags })
          state.edges.delete(path)
        }
        if (seen.size >= MAX_INDEX_FILES || depth + 1 > MAX_DEPTH) continue
        for (const sub of listing.dirs) {
          if (SKIP_DIRS.has(sub)) continue
          next.push({ dir: join(dir, sub), depth: depth + 1 })
        }
      }
      queue = next
    }

    for (const path of [...state.files.keys()]) {
      if (!seen.has(path)) {
        state.files.delete(path)
        setMoved = true
      }
    }

    for (const path of seen) {
      if (!before.has(path)) {
        setMoved = true
        break
      }
    }
    if (setMoved) state.edges.clear()
    return state
  })()
}

function chained<T>(root: string, work: () => Promise<T>): Promise<T> {
  const previous = building.get(root) ?? Promise.resolve()
  const next = previous.catch(() => undefined).then(work)
  building.set(root, next)
  return next.finally(() => {
    if (building.get(root) === next) building.delete(root)
  })
}

function refreshEdges(
  root: string,
  fs: VaultFs,
): Promise<Map<string, { target: string; path: string }[]>> {
  return chained(root, async () => {
    const state = await refreshFiles(root, fs)
    const out = new Map<string, { target: string; path: string }[]>()
    for (const [path, entry] of state.files) {
      const done = state.edges.get(path)
      if (done && done.mtimeMs === entry.mtimeMs) {
        out.set(path, done.to)
        continue
      }
      const answers =
        entry.targets.length > 0
          ? await resolveWikiLinks(entry.targets, { fromPath: path, root }, fs)
          : new Map()
      const to: { target: string; path: string }[] = []
      for (const [target, answer] of answers) {
        if (answer.found && answer.path && answer.path !== path) {
          to.push({ target, path: answer.path })
        }
      }
      state.edges.set(path, { mtimeMs: entry.mtimeMs, to })
      out.set(path, to)
    }
    return out
  })
}

export interface WikiBacklink {

  source: string

  target: string
}

export async function wikiBacklinks(
  root: string,
  path: string,
  fs: VaultFs,
): Promise<WikiBacklink[]> {
  if (!path) return []
  const edges = await refreshEdges(root, fs)
  const out: WikiBacklink[] = []
  const seen = new Set<string>()
  for (const [source, list] of edges) {
    for (const edge of list) {
      if (edge.path !== path) continue
      const key = `${source}\u0000${edge.target}`
      if (seen.has(key)) continue
      seen.add(key)
      out.push({ source, target: edge.target })
    }
  }
  return out
}

export interface WikiTagEntry {
  tag: string

  files: string[]
}

export async function wikiTags(root: string, fs: VaultFs): Promise<WikiTagEntry[]> {
  const state = await chained(root, () => refreshFiles(root, fs))
  const byTag = new Map<string, string[]>()
  for (const [path, entry] of state.files) {
    for (const tag of entry.tags) {
      const list = byTag.get(tag)
      if (list) list.push(path)
      else byTag.set(tag, [path])
    }
  }
  return [...byTag.entries()]
    .map(([tag, files]) => ({ tag, files: files.sort() }))
    .sort((a, b) => b.files.length - a.files.length || (a.tag < b.tag ? -1 : 1))
}

export interface WikiGraphNode {
  path: string

  name: string

  relPath: string
}

export interface WikiGraphEdge {
  from: string
  to: string
}

export interface WikiGraph {
  nodes: WikiGraphNode[]
  edges: WikiGraphEdge[]

  truncated: boolean

  totalNotes: number
}

export const MAX_GRAPH_NODES = 400

export async function wikiGraph(root: string, fs: VaultFs): Promise<WikiGraph> {
  const edges = await refreshEdges(root, fs)
  const nodes: WikiGraphNode[] = []
  const state = indexFor(root)
  const totalNotes = state.files.size
  for (const path of state.files.keys()) {
    nodes.push({
      path,
      name: basename(path, extname(path)),
      relPath: relative(root, path),
    })
    if (nodes.length >= MAX_GRAPH_NODES) break
  }
  const nodeSet = new Set(nodes.map((n) => n.path))
  const out: WikiGraphEdge[] = []
  const seen = new Set<string>()
  for (const [from, list] of edges) {
    if (!nodeSet.has(from)) continue
    for (const edge of list) {
      if (!nodeSet.has(edge.path)) continue
      const key = `${from}\u0000${edge.path}`
      if (seen.has(key)) continue
      seen.add(key)
      out.push({ from, to: edge.path })
    }
  }

  return { nodes, edges: out, truncated: totalNotes > nodes.length, totalNotes }
}

export function warmWikiIndex(root: string, fs: VaultFs = nodeVaultFs()): void {
  if (!root) return
  void refreshEdges(root, fs).catch(() => undefined)
}
