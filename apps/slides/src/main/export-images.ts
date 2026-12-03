import { join } from 'node:path'

export function buildExportImagePaths(
  dir: string,
  baseName: string,
  count: number,
  ext: 'png' | 'jpg',
): string[] {
  const pad = count >= 100 ? 3 : 2
  return Array.from({ length: Math.max(0, count) }, (_, i) =>
    join(dir, `${baseName}-${String(i + 1).padStart(pad, '0')}.${ext}`),
  )
}
