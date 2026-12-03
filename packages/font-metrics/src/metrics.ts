import { closeSync, mkdirSync, openSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'

import { getFontIndex, norm, readTable, readTableDir, styleScore } from './sfnt'

export interface FaceVerticalMetrics {
  unitsPerEm: number
  hheaAscender: number
  hheaDescender: number
  hheaLineGap: number
  typoAscender: number | null
  typoDescender: number | null
  typoLineGap: number | null
  winAscent: number | null
  winDescent: number | null

  useTypoMetrics: boolean
  xAvgCharWidth: number | null

  codePageRange1: number | null
}

function parseFaceMetrics(fd: number, offset: number): FaceVerticalMetrics | null {
  const tables = readTableDir(fd, offset)
  if (!tables) return null

  const head = readTable(fd, tables, 'head', 512)
  const hhea = readTable(fd, tables, 'hhea', 512)
  if (!head || head.length < 20 || !hhea || hhea.length < 10) return null
  const unitsPerEm = head.readUInt16BE(18)
  if (unitsPerEm === 0) return null
  const os2 = readTable(fd, tables, 'OS/2', 512)
  const hasTypo = !!os2 && os2.length >= 74
  const hasWin = !!os2 && os2.length >= 78
  return {
    unitsPerEm,
    hheaAscender: hhea.readInt16BE(4),
    hheaDescender: hhea.readInt16BE(6),
    hheaLineGap: hhea.readInt16BE(8),
    typoAscender: hasTypo ? os2.readInt16BE(68) : null,
    typoDescender: hasTypo ? os2.readInt16BE(70) : null,
    typoLineGap: hasTypo ? os2.readInt16BE(72) : null,
    winAscent: hasWin ? os2.readUInt16BE(74) : null,
    winDescent: hasWin ? os2.readUInt16BE(76) : null,
    useTypoMetrics: !!os2 && os2.length >= 64 && (os2.readUInt16BE(62) & 0x80) !== 0,
    xAvgCharWidth: os2 && os2.length >= 4 ? os2.readInt16BE(2) : null,
    codePageRange1: os2 && os2.length >= 82 ? os2.readUInt32BE(78) : null,
  }
}

interface CacheEntry {
  path: string
  offset: number
  mtimeMs: number
  size: number

  m: FaceVerticalMetrics | null
}

let cacheFile: string | null = null
let persisted: Record<string, CacheEntry> | null = null
const misses = new Set<string>()

export function configureMetricsCache(dir: string): void {
  cacheFile = join(dir, 'font-vertical-metrics.json')
  persisted = null
  misses.clear()
}

function loadCache(): Record<string, CacheEntry> {
  if (persisted) return persisted
  persisted = {}
  if (cacheFile) {
    try {
      const parsed: unknown = JSON.parse(readFileSync(cacheFile, 'utf8'))
      if (parsed && typeof parsed === 'object') persisted = parsed as Record<string, CacheEntry>
    } catch {

    }
  }
  return persisted
}

function saveCache(): void {
  if (!cacheFile || !persisted) return
  try {
    mkdirSync(dirname(cacheFile), { recursive: true })
    writeFileSync(cacheFile, JSON.stringify(persisted))
  } catch {

  }
}

function cacheValid(entry: CacheEntry): boolean {

  if (entry.m && !('codePageRange1' in entry.m)) return false
  try {
    const st = statSync(entry.path)
    return st.mtimeMs === entry.mtimeMs && st.size === entry.size
  } catch {
    return false
  }
}

export function familyVerticalMetrics(family: string): FaceVerticalMetrics | null {
  const key = norm(family)
  if (!key) return null
  if (misses.has(key)) return null
  const cache = loadCache()
  const hit = cache[key]
  if (hit && cacheValid(hit)) return hit.m

  const candidates = getFontIndex().byFamily.get(key)
  const face = candidates?.length
    ? [...candidates].sort((a, b) => styleScore(b, []) - styleScore(a, []))[0]
    : undefined
  if (!face) {
    misses.add(key)
    if (hit) {
      delete cache[key]
      saveCache()
    }
    return null
  }

  let metrics: FaceVerticalMetrics | null = null
  let st: { mtimeMs: number; size: number } | null = null
  let parsed = false
  try {
    st = statSync(face.path)
    const fd = openSync(face.path, 'r')
    try {

      metrics = parseFaceMetrics(fd, face.offset)
      parsed = true
    } finally {
      closeSync(fd)
    }
  } catch {

  }
  if (st && parsed) {
    cache[key] = {
      path: face.path,
      offset: face.offset,
      mtimeMs: st.mtimeMs,
      size: st.size,
      m: metrics,
    }
    saveCache()
  }
  return metrics
}
