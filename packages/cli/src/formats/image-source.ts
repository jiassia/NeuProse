import { existsSync, readFileSync } from 'node:fs'
import { extname, isAbsolute, resolve } from 'node:path'
import {
  MAX_REMOTE_IMAGE_BYTES,
  ResponseTooLargeError,
  fetchRemoteImage,
  readBodyCapped,
} from '@neuprose/electron-utils/remote-image'
import { assertAllowed, type PathContext } from '../fs'
import { imageSize } from './image-size'

export interface ImageSource {
  bytes: Uint8Array
  ext: string
  mime: string | null
}

const MAX_DATA_URL_BASE64_CHARS = Math.ceil((MAX_REMOTE_IMAGE_BYTES * 4) / 3)

export async function readImageSource(
  url: string,
  ctx: PathContext,
  baseDir?: string,
): Promise<ImageSource | null> {
  if (url.startsWith('data:')) {
    const m = /^data:image\/([a-z0-9.+-]+);base64,(.*)$/is.exec(url)
    if (!m) return null

    if (m[2]!.length > MAX_DATA_URL_BASE64_CHARS) return null
    const bytes = new Uint8Array(Buffer.from(m[2]!, 'base64'))
    return withType(bytes, m[1]!.toLowerCase())
  }
  if (/^https?:\/\//i.test(url)) {
    const resp = await fetchRemoteImage(url)
    if (!resp || !resp.ok) return null
    const bytes = await readBodyCapped(resp, MAX_REMOTE_IMAGE_BYTES).catch((err: unknown) => {
      if (err instanceof ResponseTooLargeError) return null
      throw err
    })
    if (!bytes) return null
    const declared = (resp.headers.get('content-type') ?? '').split('/')[1]?.split(';')[0] ?? ''
    return withType(bytes, declared)
  }
  const candidates = isAbsolute(url)
    ? [url]
    : [resolve(ctx.cwd, url), ...(baseDir ? [resolve(baseDir, url)] : [])]
  const path = candidates.find((p) => existsSync(p))
  if (!path) return null
  assertAllowed(path, ctx.env, 'read')
  const bytes = new Uint8Array(readFileSync(path))
  return withType(bytes, extname(path).slice(1).toLowerCase())
}

function withType(bytes: Uint8Array, declared: string): ImageSource {
  const mime = imageSize(bytes)?.mime ?? null
  const ext =
    mime === 'image/png'
      ? 'png'
      : mime === 'image/jpeg'
        ? 'jpg'
        : mime === 'image/gif'
          ? 'gif'
          : declared === 'jpeg'
            ? 'jpg'
            : declared || 'png'
  return { bytes, ext, mime }
}
