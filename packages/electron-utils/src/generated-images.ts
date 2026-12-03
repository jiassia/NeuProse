import { randomUUID } from 'node:crypto'
import { mkdirSync, readFileSync, readdirSync, statSync, unlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, join, resolve, sep } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

export const GENERATED_IMAGE_DIR = join(tmpdir(), 'neuprose-ai-images')

const MIME_BY_EXT: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
}
const EXT_BY_MIME: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/jpg': 'jpg',
  'image/gif': 'gif',
  'image/webp': 'webp',
}
const FILE_NAME_RE =
  /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\.(png|jpg|gif|webp)$/

const MAX_AGE_MS = 24 * 60 * 60 * 1000

export const MAX_GENERATED_IMAGE_BYTES = 25 * 1024 * 1024

const MAX_MIME_LENGTH = 128

function pruneOld(now = Date.now()): void {
  let names: string[]
  try {
    names = readdirSync(GENERATED_IMAGE_DIR)
  } catch {
    return
  }
  for (const name of names) {
    if (!FILE_NAME_RE.test(name)) continue
    const path = join(GENERATED_IMAGE_DIR, name)
    try {
      if (now - statSync(path).mtimeMs > MAX_AGE_MS) unlinkSync(path)
    } catch {

    }
  }
}

export function storeGeneratedImage(bytes: Uint8Array, mime: string): string {
  if (!(bytes instanceof Uint8Array) || bytes.length === 0) {
    throw new Error('generated image bytes must be a non-empty buffer')
  }
  if (bytes.length > MAX_GENERATED_IMAGE_BYTES) {
    throw new Error(`generated image too large (limit ${MAX_GENERATED_IMAGE_BYTES} bytes)`)
  }
  const label = typeof mime === 'string' && mime.length <= MAX_MIME_LENGTH ? mime : ''
  const ext = EXT_BY_MIME[label.toLowerCase()] ?? 'png'
  mkdirSync(GENERATED_IMAGE_DIR, { recursive: true })
  pruneOld()
  const path = join(GENERATED_IMAGE_DIR, `${randomUUID()}.${ext}`)
  writeFileSync(path, bytes)
  return pathToFileURL(path).toString()
}

export function readGeneratedImage(rawUrl: string): { bytes: Buffer; mime: string } | null {
  let path: string
  try {
    const url = new URL(rawUrl)
    if (url.protocol !== 'file:') return null
    path = resolve(fileURLToPath(url))
  } catch {
    return null
  }
  const dir = resolve(GENERATED_IMAGE_DIR)
  if (!path.startsWith(dir + sep)) return null
  const name = basename(path)
  if (!FILE_NAME_RE.test(name) || path !== join(dir, name)) return null
  try {
    const bytes = readFileSync(path)
    return { bytes, mime: MIME_BY_EXT[name.slice(name.lastIndexOf('.') + 1)] ?? 'image/png' }
  } catch {
    return null
  }
}
