import { existsSync, readFileSync, realpathSync, statSync } from 'node:fs'
import { basename, dirname, extname, sep } from 'node:path'
import {
  activeMediaConfig,
  analyzeMediaWithProvider,
  defaultAiSettings,
  generateImageWithProvider,
  mediaReuseError,
  resolveAiSettings,
  type AiSettings,
  type LegacyAiSettings,
  type MediaBlob,
} from '@neuprose/ai-provider'

import {
  readGeneratedImage,
  storeGeneratedImage,
} from '@neuprose/electron-utils/generated-images'
import {
  ResponseTooLargeError,
  fetchRemoteImage,
  readBodyCapped,
} from '@neuprose/electron-utils/remote-image'
import { fetchWithSsrfGuard } from '@neuprose/electron-utils/safe-remote-url'

export const NO_IMAGE_PROVIDER_ERROR =
  'No BYOK image provider is configured; configure one under Settings (AI Media) to use this tool'
export const NO_ANALYSIS_PROVIDER_ERROR =
  'No BYOK media analysis provider is configured; configure one under Settings (AI Media) to use this tool'

const MAX_MEDIA_BYTES = 200 * 1024 * 1024

const MAX_MEDIA_TOTAL_BYTES = 200 * 1024 * 1024

const MAX_MEDIA_ITEMS = 12

const MEDIA_LOAD_CONCURRENCY = 3

export const MEDIA_BUDGET = {
  maxItems: MAX_MEDIA_ITEMS,
  maxItemBytes: MAX_MEDIA_BYTES,
  maxTotalBytes: MAX_MEDIA_TOTAL_BYTES,
  concurrency: MEDIA_LOAD_CONCURRENCY,
} as const

export class MediaTooLargeError extends Error {}

export class MediaBudgetExceededError extends MediaTooLargeError {}

function assertMediaItemCount(count: number, maxItems: number): void {
  if (count > maxItems) {
    throw new MediaBudgetExceededError(
      `Too many media items in one request (${count}, limit ${maxItems}); analyze them in smaller batches`,
    )
  }
}

const MIME_BY_EXT: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.bmp': 'image/bmp',
  '.heic': 'image/heic',
}

const DATA_URL_RE = /^data:([^;,]+);base64,([\s\S]*)$/

function dataUrlDecodedSize(ref: string): number {
  if (!ref.startsWith('data:')) return 0
  const match = DATA_URL_RE.exec(ref)
  if (!match) return 0
  const b64 = match[2] ?? ''
  return Math.floor((b64.length * 3) / 4)
}

export function readAiSettingsFile(path: string): AiSettings {
  let stored: Partial<AiSettings> & LegacyAiSettings = {}
  try {
    if (existsSync(path)) stored = JSON.parse(readFileSync(path, 'utf-8'))
  } catch {

  }
  return resolveAiSettings(stored, defaultAiSettings())
}

const NO_MEDIA_ROOTS: readonly string[] = []

export function localMediaRoots(...roots: (string | undefined | null)[]): string[] {
  return roots.filter((root): root is string => Boolean(root))
}

export function documentMediaRoots(
  docPath: string | undefined | null,
  attachmentDir: string | undefined | null,
): string[] {
  return localMediaRoots(docPath ? dirname(docPath) : undefined, attachmentDir)
}

function verifiedLocalPath(ref: string, roots: readonly string[]): string | null {
  let real: string
  try {
    real = realpathSync(ref)
  } catch {
    return null
  }
  if (roots.length === 0) return real
  for (const root of roots) {
    let realRoot: string
    try {
      realRoot = realpathSync(root)
    } catch {
      continue
    }
    const prefix = realRoot.endsWith(sep) ? realRoot : `${realRoot}${sep}`
    if (real === realRoot || real.startsWith(prefix)) return real
  }
  return null
}

export function isLocalMediaPathAllowed(
  ref: string,
  roots: readonly string[] = NO_MEDIA_ROOTS,
): boolean {
  return verifiedLocalPath(ref, roots) !== null
}

function errorText(err: unknown): string {
  return err instanceof Error ? err.message : String(err)
}

export async function loadMediaReference(
  ref: string,
  roots: readonly string[] = NO_MEDIA_ROOTS,
): Promise<MediaBlob> {
  if (/^https?:\/\//i.test(ref)) {
    const resp = await (ref.match(/\.(png|jpe?g|gif|webp)(\?|$)/i)
      ? fetchRemoteImage(ref)
      : fetchWithSsrfGuard(ref, { headers: { 'User-Agent': 'Mozilla/5.0' } }))
    if (!resp || !resp.ok) throw new Error(`Could not download ${ref}`)
    const rawCt = resp.headers.get('content-type')?.split(';')[0]?.trim().toLowerCase()
    const ct = rawCt && rawCt !== 'application/octet-stream' ? rawCt : undefined
    const name = basename(new URL(ref).pathname) || undefined
    const mime = ct ?? MIME_BY_EXT[extname(name ?? '').toLowerCase()]
    if (!mime || !mime.startsWith('image/'))
      throw new Error('Only image analysis and image references are supported')
    let bytes: Uint8Array
    try {
      bytes = await readBodyCapped(resp, MAX_MEDIA_BYTES)
    } catch (err) {
      if (err instanceof ResponseTooLargeError) {
        throw new MediaTooLargeError(`${ref} is too large to analyze`)
      }
      throw err
    }
    return { bytes, mime, ...(name ? { name } : {}) }
  }

  if (ref.startsWith('data:')) {
    const m = DATA_URL_RE.exec(ref)
    if (!m) throw new Error('Unsupported data URL: only base64-encoded media can be analyzed')
    const [, mime = '', b64 = ''] = m
    if (!mime.toLowerCase().startsWith('image/'))
      throw new Error('Only image analysis and image references are supported')
    const bytes = new Uint8Array(Buffer.from(b64.replace(/\s+/g, ''), 'base64'))
    if (bytes.byteLength > MAX_MEDIA_BYTES) {
      throw new MediaTooLargeError('data URL is too large to analyze')
    }
    return { bytes, mime: mime.toLowerCase() }
  }
  if (ref.startsWith('file:')) {
    const local = readGeneratedImage(ref)
    if (!local) throw new Error(`Not an accessible image: ${ref}`)
    return { bytes: new Uint8Array(local.bytes), mime: local.mime }
  }
  const mime = MIME_BY_EXT[extname(ref).toLowerCase()]
  if (!mime) throw new Error(`Unsupported media file: ${ref} (images only)`)
  if (!existsSync(ref)) throw new Error(`File not found: ${ref}`)

  const local = verifiedLocalPath(ref, roots)
  if (!local) {
    throw new Error(
      `Refusing to read a local media file outside the allowed directories: ${ref} (allowed: ${roots.join(', ')})`,
    )
  }
  const stat = statSync(local)
  if (!stat.isFile()) throw new Error(`Not a regular file: ${ref}`)
  if (stat.size > MAX_MEDIA_BYTES) {
    throw new MediaTooLargeError(`${ref} is too large to analyze`)
  }
  return { bytes: new Uint8Array(readFileSync(local)), mime, name: basename(ref) }
}

export interface MediaToolOptions {

  notConfiguredError?: string

  mediaRoots?: readonly string[]
}

export interface MediaBudget {
  maxItems?: number
  maxItemBytes?: number
  maxTotalBytes?: number
  concurrency?: number
}

export async function loadMediaReferences(
  refs: readonly string[],
  budget: MediaBudget = MEDIA_BUDGET,
  roots: readonly string[] = NO_MEDIA_ROOTS,
): Promise<MediaBlob[]> {
  const maxItems = budget.maxItems ?? MAX_MEDIA_ITEMS
  const maxItemBytes = budget.maxItemBytes ?? MAX_MEDIA_BYTES
  const maxTotalBytes = budget.maxTotalBytes ?? MAX_MEDIA_TOTAL_BYTES
  const concurrency = Math.max(1, budget.concurrency ?? MEDIA_LOAD_CONCURRENCY)
  assertMediaItemCount(refs.length, maxItems)
  const declared = refs.map(dataUrlDecodedSize)
  for (const bytes of declared) {
    if (bytes > maxItemBytes) {
      throw new MediaTooLargeError(`data URL is too large to analyze (limit ${maxItemBytes} bytes)`)
    }
  }
  const declaredTotal = declared.reduce((n, bytes) => n + bytes, 0)
  if (declaredTotal > maxTotalBytes) {
    throw new MediaBudgetExceededError(
      `Media in one request is too large to analyze (${declaredTotal} bytes, limit ${maxTotalBytes}); analyze it in smaller batches`,
    )
  }
  const blobs: MediaBlob[] = new Array(refs.length)
  let next = 0
  let landed = 0
  const worker = async (): Promise<void> => {
    while (next < refs.length) {
      const index = next++
      const blob = await loadMediaReference(refs[index]!, roots)
      landed += blob.bytes.byteLength
      if (landed > maxTotalBytes) {
        throw new MediaBudgetExceededError(
          `Media in one request is too large to analyze (over ${maxTotalBytes} bytes); analyze it in smaller batches`,
        )
      }
      blobs[index] = blob
    }
  }
  await Promise.all(Array.from({ length: Math.min(concurrency, refs.length) }, () => worker()))
  return blobs
}

export interface GenerateImageToolOp {
  prompt: string
  aspectRatio?: string
  referenceImageUrls?: string[]

  transparentBackground?: boolean
}

export async function generateImageTool(
  settingsPath: string,
  op: GenerateImageToolOp,
  options: MediaToolOptions = {},
): Promise<{ url?: string; error?: string }> {
  const prompt = String(op.prompt ?? '').trim()
  if (!prompt) return { error: 'prompt must not be empty' }
  const mediaRoots = options.mediaRoots ?? NO_MEDIA_ROOTS
  const settings = readAiSettingsFile(settingsPath)
  const byok = activeMediaConfig(settings, 'image')
  if (!byok) {
    return {
      error:
        mediaReuseError(settings, 'image') ?? options.notConfiguredError ?? NO_IMAGE_PROVIDER_ERROR,
    }
  }
  try {
    const references = await loadMediaReferences(
      op.referenceImageUrls ?? [],
      MEDIA_BUDGET,
      mediaRoots,
    )
    const image = await generateImageWithProvider(byok.provider, byok.config, {
      prompt,
      aspectRatio: op.aspectRatio,
      references,
      transparent: op.transparentBackground === true,
    })
    return { url: storeGeneratedImage(image.bytes, image.mime) }
  } catch (err) {
    return { error: errorText(err) }
  }
}

export async function analyzeMediaTool(
  settingsPath: string,
  op: { mediaUrls: string[]; requirements: string },
  options: MediaToolOptions = {},
): Promise<{ text?: string; error?: string }> {
  const mediaUrls = (op.mediaUrls ?? []).map(String).filter(Boolean)
  const requirements = String(op.requirements ?? '').trim()
  if (!mediaUrls.length) return { error: 'mediaUrls must not be empty' }
  if (!requirements) return { error: 'requirements must not be empty' }
  const mediaRoots = options.mediaRoots ?? NO_MEDIA_ROOTS
  const settings = readAiSettingsFile(settingsPath)
  const byok = activeMediaConfig(settings, 'analysis')
  if (!byok) {
    return {
      error:
        mediaReuseError(settings, 'analysis') ??
        options.notConfiguredError ??
        NO_ANALYSIS_PROVIDER_ERROR,
    }
  }
  try {
    const media = await loadMediaReferences(mediaUrls, MEDIA_BUDGET, mediaRoots)
    return {
      text: await analyzeMediaWithProvider(byok.provider, byok.config, { media, requirements }),
    }
  } catch (err) {
    return { error: errorText(err) }
  }
}
