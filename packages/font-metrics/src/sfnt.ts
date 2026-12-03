import { closeSync, openSync, readdirSync, readSync, statSync } from 'node:fs'
import type { Dirent } from 'node:fs'
import { homedir } from 'node:os'
import { join } from 'node:path'

export const norm = (s: string) =>
  s
    .normalize('NFKC')
    .toLowerCase()
    .replace(/[\s\-_]/g, '')

export function appleFontAssetRoots(assetsV2 = '/System/Library/AssetsV2'): string[] {
  const roots: Array<{ path: string; ver: number }> = []
  for (const base of [assetsV2, join(assetsV2, 'PreinstalledAssetsV2/InstallWithOs')]) {
    let names: string[]
    try {
      names = readdirSync(base)
    } catch {
      continue
    }
    for (const d of names) {
      const m = /^com_apple_MobileAsset_Font(\d+)$/.exec(d)
      if (m) roots.push({ path: join(base, d), ver: Number(m[1]) })
    }
  }

  return roots.sort((a, b) => b.ver - a.ver).map((r) => r.path)
}

function fontDirs(): string[] {
  switch (process.platform) {
    case 'darwin':
      return [
        '/System/Library/Fonts',
        '/System/Library/Fonts/Supplemental',
        '/Library/Fonts',
        join(homedir(), 'Library/Fonts'),

        ...appleFontAssetRoots(),
      ]
    case 'win32':
      return ['C:\\Windows\\Fonts', join(homedir(), 'AppData/Local/Microsoft/Windows/Fonts')]
    default:
      return ['/usr/share/fonts', '/usr/local/share/fonts', join(homedir(), '.fonts')]
  }
}

export const TTC_TAG = 0x74746366
export const OTTO_TAG = 0x4f54544f
const SFNT_FLAVORS = new Set([0x00010000, 0x74727565, OTTO_TAG])

export function readAt(fd: number, pos: number, len: number): Buffer {
  const buf = Buffer.alloc(len)
  if (readSync(fd, buf, 0, len, pos) !== len) throw new Error('short read')
  return buf
}

export interface FamilyNameRecord {

  name: string

  nameId: number

  platform: number

  language: number
}

export interface FaceNames {
  ps: string[]
  families: string[]
  subfamilies: string[]

  familyRecords: FamilyNameRecord[]
}

function isCanonicalRecord(platform: number, language: number): boolean {
  if (platform === 0) return language === 0 || language === 0x0409
  if (platform === 3) return language === 0 || language === 0x0409
  if (platform === 1) return language === 0
  return false
}

function canonicalFamily(names: FaceNames): string {
  for (const record of names.familyRecords) {
    if (isCanonicalRecord(record.platform, record.language)) return record.name
  }
  return names.families[0] ?? ''
}

function parseNames(buf: Buffer): FaceNames {
  const out: FaceNames = { ps: [], families: [], subfamilies: [], familyRecords: [] }
  const count = buf.readUInt16BE(2)
  const strBase = buf.readUInt16BE(4)
  for (let i = 0; i < count; i++) {
    const r = 6 + 12 * i
    if (r + 12 > buf.length) break
    const platform = buf.readUInt16BE(r)
    const encoding = buf.readUInt16BE(r + 2)
    const language = buf.readUInt16BE(r + 4)
    const nameId = buf.readUInt16BE(r + 6)
    const isFamily = nameId === 1 || nameId === 16
    const list =
      nameId === 6
        ? out.ps
        : isFamily
          ? out.families
          : nameId === 2 || nameId === 17
            ? out.subfamilies
            : null
    if (!list) continue
    const len = buf.readUInt16BE(r + 8)
    const off = strBase + buf.readUInt16BE(r + 10)
    if (off + len > buf.length) continue
    let s: string
    if (platform === 0 || platform === 3) {
      s = Buffer.from(buf.subarray(off, off + len))
        .swap16()
        .toString('utf16le')
    } else if (platform === 1 && encoding === 0) {
      s = buf.toString('latin1', off, off + len)
    } else {
      continue
    }
    if (!s) continue
    if (!list.includes(s)) list.push(s)
    if (isFamily) out.familyRecords.push({ name: s, nameId, platform, language })
  }
  return out
}

export function readTableDir(
  fd: number,
  offset: number,
): Map<string, { off: number; len: number }> | null {
  const head = readAt(fd, offset, 12)
  if (!SFNT_FLAVORS.has(head.readUInt32BE(0))) return null
  const numTables = head.readUInt16BE(4)
  if (numTables === 0 || numTables > 64) return null
  const dir = readAt(fd, offset + 12, 16 * numTables)
  const tables = new Map<string, { off: number; len: number }>()
  for (let t = 0; t < numTables; t++) {
    tables.set(dir.toString('latin1', 16 * t, 16 * t + 4), {
      off: dir.readUInt32BE(16 * t + 8),
      len: dir.readUInt32BE(16 * t + 12),
    })
  }
  return tables
}

export function readTable(
  fd: number,
  tables: Map<string, { off: number; len: number }>,
  tag: string,
  maxLen: number,
): Buffer | null {
  const entry = tables.get(tag)
  if (!entry || entry.len < 2 || entry.len > maxLen) return null
  return readAt(fd, entry.off, entry.len)
}

export function readFaceNames(fd: number, offset: number): FaceNames | null {
  const tables = readTableDir(fd, offset)
  if (!tables) return null
  const name = readTable(fd, tables, 'name', 1 << 20)
  return name && name.length >= 6 ? parseNames(name) : null
}

export interface FaceRef {
  path: string

  offset: number

  style: string

  families: readonly string[]

  canonical: string

  familyRecords: readonly FamilyNameRecord[]
}

export interface FontIndex {
  byPs: Map<string, FaceRef>
  byFamily: Map<string, FaceRef[]>
}

function* fontFiles(dir: string, depth: number): Generator<string> {
  let entries: Dirent[]
  try {
    entries = readdirSync(dir, { withFileTypes: true })
  } catch {
    return
  }
  for (const e of entries) {
    const full = join(dir, e.name)
    let isDir = e.isDirectory()
    let isFile = e.isFile()
    if (e.isSymbolicLink()) {
      try {
        const st = statSync(full)
        isDir = st.isDirectory()
        isFile = st.isFile()
      } catch {
        continue
      }
    }
    if (isDir && depth > 0) yield* fontFiles(full, depth - 1)
    else if (isFile && /\.(ttf|otf|ttc|otc)$/i.test(e.name)) yield full
  }
}

export function faceOffsets(fd: number): number[] {
  if (readAt(fd, 0, 4).readUInt32BE(0) !== TTC_TAG) return [0]
  const n = readAt(fd, 8, 4).readUInt32BE(0)
  if (n > 64) return []
  const o = readAt(fd, 12, 4 * n)
  return Array.from({ length: n }, (_, i) => o.readUInt32BE(4 * i))
}

function indexFile(path: string, index: FontIndex): void {
  let fd: number
  try {
    fd = openSync(path, 'r')
  } catch {
    return
  }
  try {
    for (const offset of faceOffsets(fd)) {
      let names: FaceNames | null
      try {
        names = readFaceNames(fd, offset)
      } catch {
        names = null
      }
      if (!names) continue
      const face: FaceRef = {
        path,
        offset,
        style: norm([...names.families, ...names.subfamilies].join(' ')),
        families: [...names.families],
        canonical: canonicalFamily(names),
        familyRecords: [...names.familyRecords],
      }
      for (const p of names.ps) if (!index.byPs.has(norm(p))) index.byPs.set(norm(p), face)
      for (const f of names.families) {
        const k = norm(f)
        index.byFamily.set(k, [...(index.byFamily.get(k) ?? []), face])
      }
    }
  } catch {

  } finally {
    closeSync(fd)
  }
}

let index: FontIndex | null = null

export function indexFontDirectory(dir: string, index: FontIndex): void {
  for (const path of fontFiles(dir, 2)) indexFile(path, index)
}

export function getFontIndex(): FontIndex {
  if (!index) {
    index = { byPs: new Map(), byFamily: new Map() }
    for (const dir of fontDirs()) indexFontDirectory(dir, index)
  }
  return index
}

export function familyAliases(name: string, index: FontIndex = getFontIndex()): readonly string[] {
  const key = norm(name)
  if (!key) return []
  const faces = index.byFamily.get(key)
  if (!faces?.length) return []
  const canonical: string[] = []
  const localized: string[] = []
  const seen = new Set<string>([key])
  for (const face of faces) {
    const records = face.familyRecords ?? []

    const matchedSlots = new Set<string>()
    for (const record of records) {
      if (norm(record.name) === key) matchedSlots.add(`${record.platform}:${record.nameId}`)
    }
    if (matchedSlots.size === 0) continue
    for (const record of records) {
      if (!matchedSlots.has(`${record.platform}:${record.nameId}`)) continue
      const recordKey = norm(record.name)
      if (seen.has(recordKey)) continue
      seen.add(recordKey)
      if (isCanonicalRecord(record.platform, record.language)) canonical.push(record.name)
      else localized.push(record.name)
    }
  }
  return [...canonical, ...localized]
}

export const styleTokens = (ps: string): string[] =>
  (
    norm(ps).match(
      /semibold|extrabold|demibold|demi|bold|italic|oblique|light|thin|medium|heavy|black|regular|w\d/g,
    ) ?? []
  ).map((t) => (t === 'oblique' ? 'italic' : t === 'demi' ? 'demibold' : t))

const REGULARISH = ['regular', 'medium', 'w3', 'w4']
const BOLDISH = ['bold', 'semibold', 'demibold', 'extrabold']

export function styleScore(face: FaceRef, want: string[]): number {
  const have = styleTokens(face.style)
  const wanted = want.length > 0 ? want : REGULARISH
  const hits = want.filter((t) => have.includes(t)).length

  const nearWeight =
    want.some((t) => BOLDISH.includes(t) && !have.includes(t)) &&
    have.some((t) => BOLDISH.includes(t) && !want.includes(t))
      ? 1
      : 0
  const extras = have.filter(
    (t) => !wanted.includes(t) && !(nearWeight && BOLDISH.includes(t)),
  ).length
  const regularBonus = want.length === 0 && have.some((t) => REGULARISH.includes(t)) ? 1 : 0
  return hits * 4 + nearWeight * 2 - extras + regularBonus
}
