import { createHash, randomBytes } from 'node:crypto'
import { crc32, inflateRawSync } from 'node:zlib'
import { protocol } from 'electron'
import { DOCX_MEDIA_SCHEME_PRIVILEGE } from '@neuprose/electron-utils'
import { takeHandoff } from './byte-handoff'
import {
  LAZY_MEDIA_SCHEME,
  isLazyMediaPart,
  parseLazyMediaUrl,
} from '@neuprose/docx-engine/lazy-media'
import {
  bufferSource,
  lazyMediaHashesIn,
  materializeDocx,
  openZipFile,
  readZipEntries,
  slimDocx,
  type ZipEntry,
  type ZipFile,
} from '@neuprose/docx-engine/zip-splice'

const LAZY_MEDIA_MIN_BYTES = 1024 * 1024

interface Source {
  path: string
  owners: Set<number>
  expected?: Map<string, ZipEntry>

  bytes?: Buffer

  memTable?: { bytes: Buffer; entries: Map<string, ZipEntry> }
}

const sources = new Map<string, Source>()

const MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
}

async function sha256Zip(zip: ZipFile): Promise<string> {
  const digest = createHash('sha256')
  const chunk = 1024 * 1024
  for (let i = 0; i < zip.size; i += chunk) {
    digest.update(await zip.read(i, Math.min(chunk, zip.size - i)))
  }
  return digest.digest('hex')
}

function registerSource(hash: string, path: string, wcId: number): void {
  const source = sources.get(hash)
  if (source) {
    if (!source.owners.has(wcId) && source.path !== path) {
      throw new Error('lazy media reference belongs to a different document')
    }
    source.path = path
    source.owners.add(wcId)
  } else {
    sources.set(hash, { path, owners: new Set([wcId]) })
  }
}

export async function prepareLazyDocx(
  filePath: string,
): Promise<{ bytes: Buffer; hash: string; adopt(wcId: number): void } | null> {
  let zip: ZipFile
  try {
    zip = await openZipFile(filePath)
  } catch {
    return null
  }
  try {
    let media = 0
    for (const e of zip.entries.values()) if (isLazyMediaPart(e.name)) media += e.usize
    if (media < LAZY_MEDIA_MIN_BYTES) return null
    // The digest identifies file contents for external-change detection. The
    // reference identifies an editor's source, even when two files are identical.
    const hash = await sha256Zip(zip)
    const reference = randomBytes(32).toString('hex')
    const slim = await slimDocx(zip, reference, LAZY_MEDIA_MIN_BYTES)
    if (!slim) return null
    const expected = zip.entries
    return {
      bytes: slim.bytes,
      hash,
      adopt(wcId) {
        sources.set(reference, { path: filePath, owners: new Set([wcId]), expected })
      },
    }
  } catch {
    return null
  } finally {
    await zip.close()
  }
}

export async function openLazyDocx(
  filePath: string,
  wcId: number,
): Promise<{ bytes: Buffer; hash: string } | null> {
  const prepared = await prepareLazyDocx(filePath)
  prepared?.adopt(wcId)
  return prepared
}

export async function prepareLazyMediaAdoption(
  bytes: Buffer,
  filePath: string,
): Promise<(wcId: number) => void> {
  const hashes = await lazyMediaHashesIn(bytes).catch(() => [])
  return (wcId) => {
    try {
      for (const hash of hashes) registerSource(hash, filePath, wcId)
    } catch {
      // A legacy recovery checkpoint may refer to another live document.
    }
  }
}

export function moveLazyMediaSource(oldPath: string, newPath: string): void {
  for (const source of sources.values()) {
    if (source.path !== oldPath) continue
    source.path = newPath
  }
}

export function forgetLazyMediaOwner(wcId: number): void {
  for (const [hash, source] of sources) {
    source.owners.delete(wcId)
    if (source.owners.size === 0) sources.delete(hash)
  }
}

async function sourceZip(hash: string): Promise<ZipFile | null> {
  const source = sources.get(hash)
  if (!source) return null
  let zip: ZipFile
  if (source.bytes) {
    const bytes = source.bytes
    const src = bufferSource(bytes)
    let mem = source.memTable
    if (!mem || mem.bytes !== bytes) {
      const entries = new Map<string, ZipEntry>()
      for (const e of await readZipEntries(src)) entries.set(e.name, e)
      source.memTable = mem = { bytes, entries }
    }
    zip = { ...src, entries: mem.entries, close: async () => {} }
  } else {
    // Parse offsets and read from the same file handle, not a later occupant of the path.
    zip = await openZipFile(source.path)
  }
  const entries = new Map<string, ZipEntry>()
  const ranges = new Map<number, ZipEntry>()
  for (const entry of zip.entries.values()) {
    const original = source.expected?.get(entry.name)
    if (!isLazyMediaPart(entry.name) || (source.expected &&
      (!original || original.crc !== entry.crc || original.usize !== entry.usize))) continue
    entries.set(entry.name, entry)
    ranges.set(entry.dataOffset, entry)
  }
  return { ...zip, entries, read: async (offset, length) => {
    const entry = ranges.get(offset)
    if (!entry || entry.csize !== length) throw new Error('lazy media: invalid part range')
    const raw = await zip.read(offset, length)
    const decoded = entry.method === 0 ? raw : entry.method === 8
      ? inflateRawSync(raw, { maxOutputLength: Math.max(1, entry.usize) }) : null
    if (!decoded || decoded.length !== entry.usize || crc32(decoded) !== entry.crc) {
      throw new Error('lazy media: source contents changed')
    }
    return raw
  } }
}

export async function materializeLazyDocx(
  bytes: Buffer,
): Promise<{ bytes: Buffer; hashes: Set<string> }> {
  const hashes = await lazyMediaHashesIn(bytes).catch(() => new Set<string>())
  if (hashes.size === 0) return { bytes, hashes }
  const opened = new Map<string, Promise<ZipFile | null>>()
  const full = await materializeDocx(bytes, (hash) => {
    let zip = opened.get(hash)
    if (!zip) opened.set(hash, (zip = sourceZip(hash)))
    return zip
  })
  return { bytes: full, hashes }
}

export function pointLazyMediaAt(
  hashes: Set<string>,
  filePath: string,
  wcId: number,
  plain?: Buffer,
): void {
  for (const hash of hashes) {
    registerSource(hash, filePath, wcId)
    const source = sources.get(hash)
    if (source) {
      source.bytes = plain
      source.memTable = undefined
    }
  }
}

export async function readLazyMedia(url: string): Promise<{ body: Buffer; mime: string } | null> {
  const ref = parseLazyMediaUrl(url)
  if (!ref || !isLazyMediaPart(ref.partPath)) return null
  const zip = await sourceZip(ref.hash)
  if (!zip) return null
  try {
    const entry = zip.entries.get(ref.partPath)
    if (!entry || (entry.method !== 0 && entry.method !== 8)) return null
    const raw = await zip.read(entry.dataOffset, entry.csize)
    const ext = ref.partPath.split('.').pop()?.toLowerCase() ?? ''
    return {
      body: entry.method === 0 ? raw : inflateRawSync(raw, { maxOutputLength: Math.max(1, entry.usize) }),
      mime: MIME[ext] ?? 'application/octet-stream',
    }
  } finally {
    await zip.close()
  }
}

export function registerLazyMediaProtocol(): void {
  if (DOCX_MEDIA_SCHEME_PRIVILEGE.scheme !== LAZY_MEDIA_SCHEME) {
    throw new Error('lazy media scheme privilege registered under another name')
  }
  if (protocol.isProtocolHandled(LAZY_MEDIA_SCHEME)) return
  protocol.handle(LAZY_MEDIA_SCHEME, async (request) => {
    const handed = takeHandoff(request.url)
    if (handed) {
      return new Response(new Uint8Array(handed), {
        headers: {
          'Content-Type': 'application/octet-stream',
          'Content-Length': String(handed.byteLength),
          'Access-Control-Allow-Origin': '*',
        },
      })
    }
    const media = await readLazyMedia(request.url)
    if (!media) return new Response(null, { status: 404 })
    return new Response(new Uint8Array(media.body), { headers: { 'Content-Type': media.mime } })
  })
}
