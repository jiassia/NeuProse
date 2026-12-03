import type { MarkdownNav } from './Markdown'

export const FILE_NAV_SCHEME = 'filenav://'

export function fileNavHref(path: string): string {
  const encoded = encodeURIComponent(path)
    .replace(/%2F/g, '/')
    .replace(/\(/g, '%28')
    .replace(/\)/g, '%29')
  return FILE_NAV_SCHEME + encoded
}

export function parseFileNavHref(href: string): string | null {
  if (!href.startsWith(FILE_NAV_SCHEME)) return null
  const encoded = href.slice(FILE_NAV_SCHEME.length)
  if (!encoded) return null
  try {
    return decodeURIComponent(encoded)
  } catch {

    return encoded
  }
}

export function createFileNav(openPath: (path: string) => void): MarkdownNav {
  return {
    scheme: FILE_NAV_SCHEME,
    onNavigate: (href) => {
      const path = parseFileNavHref(href)
      if (path !== null) openPath(path)
    },
  }
}
