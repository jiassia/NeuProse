import { mkdir, stat } from 'node:fs/promises'
import { dirname, extname, isAbsolute, join } from 'node:path'

import { atomicWriteFile } from './atomic-write'
import { splitTarget } from './wiki-resolve'

const ILLEGAL_NAME_CHARS = /[/\\:*?"<>|]/g

function sanitizeSegment(segment: string): string {
  const cleaned = segment.replace(ILLEGAL_NAME_CHARS, '_').replace(/[. ]+$/, '')
  return cleaned === '' ? '_' : cleaned
}

export interface CreateNoteOptions {

  root: string

  fromDir: string
}

export interface CreatedNote {

  path: string

  target: string

  fragment: string

  created: boolean
}

async function fileExists(path: string): Promise<boolean> {
  try {
    return (await stat(path)).isFile()
  } catch {
    return false
  }
}

export async function createWikiNote(
  target: string,
  options: CreateNoteOptions,
): Promise<CreatedNote | null> {
  const { name, fragment } = splitTarget(target)
  if (!name) return null

  if (isAbsolute(name) || name.split(/[\\/]/).includes('..')) return null
  const segments = name
    .split(/[\\/]/)
    .filter((segment) => segment !== '' && segment !== '.')
    .map(sanitizeSegment)
  if (segments.length === 0) return null
  const base = segments[segments.length - 1]!

  const fileName = extname(base) ? base : `${base}.md`
  const dir =
    segments.length > 1
      ? options.root
        ? join(options.root, ...segments.slice(0, -1))
        : null
      : options.fromDir || options.root
  if (!dir) return null
  const path = join(dir, fileName)
  const linkTarget = [...segments.slice(0, -1), base].join('/')

  if (await fileExists(path)) return { path, target: linkTarget, fragment, created: false }
  await mkdir(dirname(path), { recursive: true })
  await atomicWriteFile(path, Buffer.alloc(0))
  return { path, target: linkTarget, fragment, created: true }
}
