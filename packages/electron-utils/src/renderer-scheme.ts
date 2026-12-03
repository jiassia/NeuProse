import type { CustomScheme } from 'electron'
import { resolve, sep } from 'node:path'

export const RENDERER_SCHEME = 'neuprose-app'

export const RENDERER_SCHEME_PRIVILEGE: CustomScheme = {
  scheme: RENDERER_SCHEME,
  privileges: {
    standard: true,
    secure: true,
    supportFetchAPI: true,
    corsEnabled: true,
    stream: true,
    codeCache: true,
  },
}

export const DOCX_MEDIA_SCHEME_PRIVILEGE: CustomScheme = {
  scheme: 'neuprose-docx-media',
  privileges: {
    standard: true,
    secure: true,
    supportFetchAPI: true,
    corsEnabled: true,
    stream: true,
  },
}

export const SLIDE_MEDIA_SCHEME_PRIVILEGE: CustomScheme = {
  scheme: 'neuprose-slide-media',
  privileges: {
    standard: true,
    secure: true,
    supportFetchAPI: true,
    corsEnabled: true,
    stream: true,
  },
}

export type RendererHost = 'docs' | 'sheets' | 'slides' | 'pdf' | 'markdown' | 'latex' | 'help'

export const MAX_RENDERER_QUERY_ENTRIES = 20
export const MAX_RENDERER_QUERY_CHARS = 4_000

export function rendererUrl(
  devUrl: string | undefined,
  host: RendererHost,
  query?: Record<string, string>,
): string {
  let url: URL
  try {
    url = new URL(devUrl ?? `${RENDERER_SCHEME}://${host}/index.html`)
  } catch {
    throw new Error(`Invalid dev URL for renderer "${host}": "${devUrl}"`)
  }
  const entries = Object.entries(query ?? {})
  if (entries.length > MAX_RENDERER_QUERY_ENTRIES) {
    throw new Error(
      `Too many renderer query params (${entries.length}, cap ${MAX_RENDERER_QUERY_ENTRIES})`,
    )
  }
  for (const [key, value] of entries) {
    if (key.length > 256 || value.length > MAX_RENDERER_QUERY_CHARS) {
      throw new Error('Renderer query param too long')
    }
    url.searchParams.set(key, value)
  }
  return url.toString()
}

export function resolveRendererFile(
  roots: ReadonlyMap<string, string>,
  requestUrl: string,
): string | null {
  let url: URL
  try {
    url = new URL(requestUrl)
  } catch {
    return null
  }
  const root = roots.get(url.hostname)
  if (!root) return null
  let pathname: string
  try {
    pathname = decodeURIComponent(url.pathname)
  } catch {
    return null
  }
  if (pathname.length > 4096 || pathname.includes('\0')) return null

  const relative = pathname.replace(/\\/g, '/').replace(/^\/+/, '')

  const base = resolve(root)
  const file = resolve(base, relative)

  if (file === base) return null
  return file.startsWith(base + sep) ? file : null
}
