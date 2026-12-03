import { existsSync, readFileSync } from 'node:fs'
import { writeJsonAtomic } from '@neuprose/electron-utils/atomic-write'

export interface StarredItem {
  path: string
  group?: string
}

export interface StarredStore {
  version: 1
  items: StarredItem[]
}

function readJson(path: string): unknown {
  try {
    if (existsSync(path)) return JSON.parse(readFileSync(path, 'utf-8'))
  } catch {

  }
  return null
}

function parseStarredItem(entry: unknown): StarredItem | null {
  if (typeof entry === 'string') return { path: entry }
  if (!entry || typeof entry !== 'object' || typeof (entry as StarredItem).path !== 'string') {
    return null
  }
  const { path, group } = entry as StarredItem
  return typeof group === 'string' && group.trim() ? { path, group: group.trim() } : { path }
}

export function parseStarredItems(raw: unknown): StarredItem[] {
  let entries: unknown[] | null = null
  if (Array.isArray(raw)) {

    entries = raw
  } else if (raw && typeof raw === 'object' && Array.isArray((raw as { items?: unknown }).items)) {
    entries = (raw as { items: unknown[] }).items
  }
  if (!entries) return []
  return entries.flatMap((entry) => {
    const item = parseStarredItem(entry)
    return item ? [item] : []
  })
}

export function readStarredItems(filePath: string): StarredItem[] {
  return parseStarredItems(readJson(filePath))
}

export function writeStarredItems(filePath: string, items: StarredItem[]): void {
  const store: StarredStore = { version: 1, items }
  writeJsonAtomic(filePath, store)
}

export function toggleStarredItem(items: StarredItem[], filePath: string): StarredItem[] {
  return items.some((item) => item.path === filePath)
    ? items.filter((item) => item.path !== filePath)
    : [...items, { path: filePath }]
}

export function dropStarredItems(items: StarredItem[], filePaths: string[]): StarredItem[] | null {
  const drop = new Set(filePaths)
  if (drop.size === 0) return null
  const next = items.filter((item) => !drop.has(item.path))
  return next.length !== items.length ? next : null
}

export function assignStarredGroup(
  items: StarredItem[],
  filePaths: string[],
  group: string | null,
): StarredItem[] | null {
  const targets = new Set(filePaths)
  if (targets.size === 0) return null
  const name = group?.trim() ?? ''
  let changed = false
  const next = items.map((item) => {
    if (!targets.has(item.path)) return item
    if ((item.group ?? '') === name) return item
    changed = true
    return name ? { path: item.path, group: name } : { path: item.path }
  })
  return changed ? next : null
}

export function renameStarredItem(
  items: StarredItem[],
  oldPath: string,
  newPath: string,
): StarredItem[] | null {
  if (!items.some((item) => item.path === oldPath)) return null
  return items.map((item) => (item.path === oldPath ? { ...item, path: newPath } : item))
}

export function starredGroupNames(items: StarredItem[]): string[] {
  const names: string[] = []
  for (const item of items) {
    if (item.group && !names.includes(item.group)) names.push(item.group)
  }
  return names
}

export function starredGroupMap(items: StarredItem[]): Map<string, string> {
  const map = new Map<string, string>()
  for (const item of items) {
    if (item.group) map.set(item.path, item.group)
  }
  return map
}
