import { realpath, stat } from 'node:fs/promises'
import { dirname, isAbsolute, relative, resolve, sep } from 'node:path'

export type LocalResourceStatus = 'present' | 'missing' | 'unchecked'

/** Keep ordinary local link checks within the document's named directory and its actual directory. */
export async function checkMarkdownResourcePaths(documentPath: string | undefined, paths: string[]): Promise<LocalResourceStatus[]> {
  if (!documentPath) return paths.map(() => 'unchecked')
  const root = dirname(resolve(documentPath))
  const actualRoot = await realpath(root).catch(() => undefined)
  if (!actualRoot) return paths.map(() => 'unchecked')
  const inside = (base: string, path: string) => {
    const rel = relative(base, path)
    return !isAbsolute(rel) && rel !== '..' && !rel.startsWith('..' + sep)
  }
  return Promise.all(paths.map(async raw => {
    let path: string
    try { path = decodeURIComponent(raw) } catch { return 'unchecked' }
    if (!path || path.includes('\0') || /^([/\\~]|[a-z][a-z\d+.-]*:)/i.test(path)) return 'unchecked'
    const target = resolve(root, path)
    if (!inside(root, target)) return 'unchecked'
    try {
      const actual = await realpath(target)
      if (!inside(actualRoot, actual)) return 'unchecked'
      return (await stat(actual)).isFile() ? 'present' : 'unchecked'
    } catch (error) {
      // Returning "missing" for an external symlink would disclose its target.
      let parent = dirname(target)
      while (inside(root, parent)) {
        const real = await realpath(parent).catch(() => null)
        if (real) return inside(actualRoot, real) && ['ENOENT', 'ENOTDIR'].includes((error as NodeJS.ErrnoException).code ?? '') ? 'missing' : 'unchecked'
        const next = dirname(parent)
        if (next === parent) break
        parent = next
      }
      return 'unchecked'
    }
  }))
}
