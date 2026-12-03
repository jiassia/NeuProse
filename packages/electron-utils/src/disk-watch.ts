import { stat, unwatchFile, watchFile, type Stats } from 'node:fs'

export interface DiskStamp {
  mtimeMs: number
  size: number
}

type StatsLike = Pick<Stats, 'mtimeMs' | 'size' | 'nlink'>

export interface DiskWatchFs {
  watchFile(path: string, interval: number, listener: (curr: StatsLike) => void): void
  unwatchFile(path: string, listener: (curr: StatsLike) => void): void
  stat(path: string): Promise<StatsLike | null>
}

export const nodeDiskWatchFs: DiskWatchFs = {
  watchFile: (path, interval, listener) =>
    watchFile(path, { persistent: false, interval }, listener as (curr: Stats) => void),
  unwatchFile: (path, listener) => unwatchFile(path, listener as (curr: Stats) => void),
  stat: (path) => new Promise((resolveStat) => stat(path, (err, s) => resolveStat(err ? null : s))),
}

export interface DocumentDiskWatcher {

  watch(path: string | null): Promise<void>

  beginOwnWrite(): void
  endOwnWrite(path: string): Promise<void>

  acknowledge(): Promise<void>

  isCurrent(): Promise<boolean>
  dispose(): void
}

const isGone = (s: StatsLike) => s.nlink === 0 || (s.mtimeMs === 0 && s.size === 0)
const sameStamp = (a: DiskStamp | null, b: StatsLike) =>
  a !== null && a.mtimeMs === b.mtimeMs && a.size === b.size

export function createDocumentDiskWatcher(
  onChanged: (path: string) => void,
  options: { intervalMs?: number; fs?: DiskWatchFs } = {},
): DocumentDiskWatcher {
  const fs = options.fs ?? nodeDiskWatchFs
  const intervalMs = options.intervalMs ?? 1000
  let path: string | null = null
  let baseline: DiskStamp | null = null

  let reported: DiskStamp | null = null
  let ownWrites = 0
  let listener: ((curr: StatsLike) => void) | null = null

  const stop = () => {
    if (path && listener) fs.unwatchFile(path, listener)
    listener = null
  }

  const onTick = (watched: string) => (curr: StatsLike) => {
    if (ownWrites > 0 || watched !== path || isGone(curr)) return
    if (sameStamp(baseline, curr) || sameStamp(reported, curr)) return

    reported = { mtimeMs: curr.mtimeMs, size: curr.size }
    onChanged(watched)
  }

  const watcher: DocumentDiskWatcher = {
    async watch(next) {
      if (next === path) return
      stop()
      path = next
      baseline = null
      reported = null
      if (!next) return
      const s = await fs.stat(next)
      if (path !== next) return
      baseline = s && !isGone(s) ? { mtimeMs: s.mtimeMs, size: s.size } : null
      listener = onTick(next)
      fs.watchFile(next, intervalMs, listener)
    },
    beginOwnWrite() {
      ownWrites++
    },
    async endOwnWrite(written) {
      try {
        if (written !== path) { await watcher.watch(written); return }
        const s = await fs.stat(written)
        if (path !== written) return
        if (s && !isGone(s)) baseline = { mtimeMs: s.mtimeMs, size: s.size }
        reported = null
      } finally {
        ownWrites = Math.max(0, ownWrites - 1)
      }
    },
    async acknowledge() {
      if (!path) return
      const s = await fs.stat(path)
      if (s && !isGone(s)) baseline = { mtimeMs: s.mtimeMs, size: s.size }
      reported = null
    },
    async isCurrent() {
      if (!path || !baseline) return true
      const s = await fs.stat(path)
      return !s || isGone(s) || sameStamp(baseline, s)
    },
    dispose() {
      stop()
      path = null
      baseline = null
      reported = null
    },
  }
  return watcher
}
