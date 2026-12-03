import { constants, type Stats } from 'node:fs'
import { lstat, open, opendir, realpath } from 'node:fs/promises'
import { basename, extname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'

export const DIRECTORY_LIMITS = { files: 32, depth: 4, entries: 1024 } as const
const supported = new Set(
  'txt md markdown csv tsv json xml html htm log py pdf doc docx ppt pptx xlsx xlsm png jpg jpeg gif webp'.split(
    ' ',
  ),
)
const excluded =
  /^(?:node_modules|garbage|__pycache__|credentials?|secrets?|private[-_]?keys?|tokens?|passwords?)(?:\..*)?$/i
const samePath = (a: string, b: string) =>
  process.platform === 'win32' ? a.toLowerCase() === b.toLowerCase() : a === b
const sameIdentity = (a: Stats, b: Stats) =>
  a.dev === b.dev && a.ino === b.ino && a.birthtimeMs === b.birthtimeMs
const unchangedFile = (a: Stats, b: Stats) =>
  sameIdentity(a, b) && a.size === b.size && a.mtimeMs === b.mtimeMs && a.ctimeMs === b.ctimeMs
const changed = () => {
  throw new RuntimeError('SOURCE_CHANGED', 'The selected source identity changed while copying.')
}
function validPath(path: string): void {
  if (!isAbsolute(path) || /^(?:\\\\[?.]\\|\\\?\?\\)/.test(path) || path.includes('\0'))
    throw new RuntimeError('INVALID_ATTACHMENT', 'The selected source path is not supported.')
}
interface Identity {
  path: string
  canonical: string
  info: Stats
}
export interface ChosenSource {
  path: string
  name: string
  identity: Identity
  ancestors: Identity[]
  directorySnapshot: boolean
}
export interface DirectoryNotice {
  code: string
  message: string
  name?: string
}
async function identity(path: string, directory: boolean): Promise<Identity> {
  validPath(path)
  const info = await lstat(path)
  const canonical = await realpath(path)
  if (
    info.isSymbolicLink() ||
    !samePath(resolve(path), canonical) ||
    (directory ? !info.isDirectory() : !info.isFile())
  )
    throw new RuntimeError(
      'UNSAFE_ATTACHMENT',
      'Linked, redirected or non-regular sources cannot enter an attachment snapshot.',
    )
  return { path, canonical, info }
}
async function verify(expected: Identity, directory: boolean): Promise<void> {
  const current = await identity(expected.path, directory)
  if (
    !samePath(current.canonical, expected.canonical) ||
    !(directory
      ? sameIdentity(current.info, expected.info)
      : unchangedFile(current.info, expected.info))
  )
    changed()
}
function contained(root: string, path: string): boolean {
  const suffix = relative(root, path)
  return suffix !== '' && suffix !== '..' && !suffix.startsWith(`..${sep}`) && !isAbsolute(suffix)
}
export async function chosenFile(path: string): Promise<ChosenSource> {
  validPath(path)

  const canonical = await realpath(path)
  return {
    path: canonical,
    name: basename(path).slice(0, 1024),
    identity: await identity(canonical, false),
    ancestors: [],
    directorySnapshot: false,
  }
}

export async function chosenDirectory(path: string): Promise<{
  sources: ChosenSource[]
  notices: DirectoryNotice[]
}> {
  const root = await identity(path, true)
  const label = basename(root.canonical) || 'selected-directory'
  const sources: ChosenSource[] = []
  const counts = new Map<string, number>()
  let entries = 0,
    stopped = false
  const omit = (code: string) => counts.set(code, (counts.get(code) ?? 0) + 1)
  if (label.startsWith('.') || excluded.test(label))
    throw new RuntimeError(
      'UNSAFE_ATTACHMENT',
      'The selected directory contains protected metadata.',
    )
  async function visit(parent: Identity, ancestors: Identity[], depth: number): Promise<void> {
    for (const ancestor of ancestors) await verify(ancestor, true)
    await verify(parent, true)
    const handle = await opendir(parent.path)
    try {
      for (;;) {
        const entry = await handle.read()
        if (!entry) break
        if (entries >= DIRECTORY_LIMITS.entries || sources.length >= DIRECTORY_LIMITS.files) {
          omit('DIRECTORY_SCAN_LIMIT')
          stopped = true
          break
        }
        entries++
        if (entry.name.startsWith('.') || excluded.test(entry.name)) {
          omit('DIRECTORY_EXCLUDED')
          continue
        }
        const child = join(parent.path, entry.name)
        try {
          const info = await lstat(child)
          if (info.isSymbolicLink() || (!info.isDirectory() && !info.isFile())) {
            omit('DIRECTORY_UNSAFE_ENTRY')
            continue
          }
          const item = await identity(child, info.isDirectory())
          if (!contained(root.canonical, item.canonical)) {
            omit('DIRECTORY_UNSAFE_ENTRY')
            continue
          }
          if (info.isDirectory()) {
            if (depth >= DIRECTORY_LIMITS.depth) omit('DIRECTORY_DEPTH_LIMIT')
            else await visit(item, [...ancestors, parent], depth + 1)
          } else if (!supported.has(extname(entry.name).slice(1).toLowerCase())) {
            omit('DIRECTORY_UNSUPPORTED')
          } else {
            sources.push({
              path: child,
              name: `${label}/${relative(root.canonical, item.canonical).split(sep).join('/')}`,
              identity: item,
              ancestors: [...ancestors, parent],
              directorySnapshot: true,
            })
          }
        } catch (error) {
          if (error instanceof RuntimeError && error.code === 'SOURCE_CHANGED') throw error
          omit('DIRECTORY_UNSAFE_ENTRY')
        }
        if (stopped) break
      }
    } finally {
      await handle.close()
    }
    await verify(parent, true)
  }
  await visit(root, [], 0)
  return {
    sources,
    notices: [...counts].map(([code, count]) => ({
      code,
      name: label,
      message: `${count} directory entries or subtrees were omitted (${code}); only the returned file references were imported. The snapshot does not cover the entire directory or future files.`,
    })),
  }
}
export async function boundedReadChosenSource(
  source: ChosenSource,
  remaining: number,
  maxBytes: number,
): Promise<Uint8Array> {
  for (const ancestor of source.ancestors) await verify(ancestor, true)
  await verify(source.identity, false)
  const flags = constants.O_RDONLY | (process.platform === 'win32' ? 0 : constants.O_NOFOLLOW)
  const handle = await open(source.path, flags)
  try {
    const before = await handle.stat()
    if (!before.isFile() || !unchangedFile(source.identity.info, before)) changed()
    if (before.size > maxBytes || before.size > remaining)
      throw new RuntimeError(
        'ATTACHMENT_LIMIT',
        'The selected files exceed the 50 MiB attachment budget.',
      )
    for (const ancestor of source.ancestors) await verify(ancestor, true)
    await verify(source.identity, false)
    const bytes = new Uint8Array(before.size)
    let offset = 0
    while (offset < bytes.length) {
      const result = await handle.read(bytes, offset, bytes.length - offset, offset)
      if (!result.bytesRead) changed()
      offset += result.bytesRead
    }
    if (!unchangedFile(before, await handle.stat())) changed()
    await verify(source.identity, false)
    for (const ancestor of source.ancestors) await verify(ancestor, true)
    if (
      source.directorySnapshot &&
      ((bytes[0] === 0x4d && bytes[1] === 0x5a) ||
        (bytes[0] === 0x7f && bytes[1] === 0x45 && bytes[2] === 0x4c && bytes[3] === 0x46))
    )
      throw new RuntimeError(
        'UNSAFE_ATTACHMENT',
        'Executable content was omitted from the directory snapshot.',
      )
    return bytes
  } finally {
    await handle.close()
  }
}
