import { statSync } from 'node:fs'
import { stat } from 'node:fs/promises'
import { basename, extname } from 'node:path'
import type { RecentEntry, RecentPage, RecentQuery } from '../shared/home-api'

const RECENT_PAGE_DEFAULT = 50
const RECENT_PAGE_MAX = 200

function toRecentEntry(
  path: string,
  starredPaths: ReadonlySet<string>,
  info?: { mtimeMs: number; size: number },
): RecentEntry {
  return {
    path,
    name: basename(path),
    ext: extname(path).slice(1).toLowerCase(),
    mtimeMs: info?.mtimeMs ?? 0,
    sizeBytes: info?.size ?? 0,
    starred: starredPaths.has(path),
    ...(info ? {} : { missing: true }),
  }
}

export function statPathEntries(
  paths: readonly string[],
  starredPaths: ReadonlySet<string>,
): RecentEntry[] {
  return paths.map((path) => {
    try {
      return toRecentEntry(path, starredPaths, statSync(path))
    } catch {
      return toRecentEntry(path, starredPaths)
    }
  })
}

export function statPathEntriesAsync(
  paths: readonly string[],
  starredPaths: ReadonlySet<string>,
): Promise<RecentEntry[]> {
  return Promise.all(
    paths.map(async (path) => {
      try {
        return toRecentEntry(path, starredPaths, await stat(path))
      } catch {

        return toRecentEntry(path, starredPaths)
      }
    }),
  )
}

export const STAT_PATHS_MAX = RECENT_PAGE_MAX

export function capStatPaths(paths: readonly string[]): string[] {
  return paths.slice(0, STAT_PATHS_MAX)
}

export function normalizeRecentQuery(
  raw: unknown,
): Required<Omit<RecentQuery, 'ext' | 'group'>> & { ext?: string } {
  const query = (raw ?? {}) as RecentQuery

  const rawOffset = Number(query.offset)
  const rawLimit = Number(query.limit)
  const offset = Number.isFinite(rawOffset) ? Math.max(0, Math.floor(rawOffset)) : 0
  const limit = Number.isFinite(rawLimit)
    ? Math.min(RECENT_PAGE_MAX, Math.max(0, Math.floor(rawLimit)))
    : RECENT_PAGE_DEFAULT

  const rawExt =
    typeof query.ext === 'string' ? query.ext.trim().toLowerCase().replace(/^\.+/, '') : ''
  const ext = rawExt ? rawExt : undefined
  return { offset, limit, ext }
}

export const EXT_FAMILY: Record<string, readonly string[]> = {

  docx: ['docx', 'doc', 'dot', 'odt', 'ott', 'hwpx', 'hwp'],

  xlsx: ['xlsx', 'xlsm', 'xls', 'csv', 'tsv', 'ods', 'ots'],
  pptx: ['pptx', 'ppt', 'odp', 'otp'],

  md: ['md', 'markdown', 'txt', 'json'],
}

export function matchesExtFamily(entryExt: string, filterExt: string): boolean {
  const family = EXT_FAMILY[filterExt]
  return family ? family.includes(entryExt) : entryExt === filterExt
}

export async function pageRecentPaths(
  paths: readonly string[],
  raw: unknown,
  starredPaths: ReadonlySet<string>,
): Promise<RecentPage> {
  const { offset, limit, ext } = normalizeRecentQuery(raw)

  const filtered = ext
    ? paths.filter((p) => matchesExtFamily(extname(p).slice(1).toLowerCase(), ext))
    : paths
  const page = limit === 0 ? [] : filtered.slice(offset, offset + limit)
  return {
    entries: await statPathEntriesAsync(page, starredPaths),
    total: filtered.length,
    totalAll: paths.length,
  }
}
