import { existsSync, lstatSync, realpathSync } from 'node:fs'
import { dirname, isAbsolute, join, parse, relative, resolve, sep } from 'node:path'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'

export type AccessRight = 'read' | 'create' | 'replace' | 'delete'

export interface AccessGrant {
  readonly root: string
  readonly rights: ReadonlySet<AccessRight>

  readonly kind: 'authorized-folder' | 'workspace' | 'document-folder' | 'document'
}

export interface AccessPolicySources {

  authorizedRoots(): readonly string[]

  workspace?(): string | undefined

  documentPath?(): string | undefined
}

const FOLDER_RIGHTS: ReadonlySet<AccessRight> = new Set(['read', 'create', 'replace'])
const WORKSPACE_RIGHTS: ReadonlySet<AccessRight> = new Set(['read', 'create', 'replace', 'delete'])
const DOCUMENT_FOLDER_RIGHTS: ReadonlySet<AccessRight> = new Set(['read', 'create'])
const DOCUMENT_RIGHTS: ReadonlySet<AccessRight> = new Set(['read', 'replace'])

const win = process.platform === 'win32'
const key = (path: string) => (win ? path.toLowerCase() : path)

function assertPlainPath(path: string): void {
  if (typeof path !== 'string' || !path || path.includes('\0') || path.length > 4096)
    throw new RuntimeError('INVALID_ARGUMENT', 'A non-empty file path is required.')
  if (!isAbsolute(path)) throw new RuntimeError('INVALID_ARGUMENT', 'An absolute file path is required.')
  if (win) {
    if (/^\\\\[?.]\\/.test(path)) throw new RuntimeError('CAPABILITY_DENIED', 'Device and namespace paths are not allowed.')
    const { root } = parse(path)
    const rest = path.slice(root.length)

    if (rest.includes(':')) throw new RuntimeError('CAPABILITY_DENIED', 'Alternate data streams are not allowed.')

    if (rest.split(/[\\/]+/).some((part) => part !== '' && /[. ]$/.test(part) && part !== '.' && part !== '..'))
      throw new RuntimeError('CAPABILITY_DENIED', 'Path segments may not end with a dot or space.')
  }
}

export function canonicalPath(path: string): string {
  assertPlainPath(path)
  let current = resolve(path)
  const tail: string[] = []
  while (!existsSync(current)) {
    const parent = dirname(current)
    if (parent === current) break
    tail.unshift(current.slice(parent.length).replace(/^[\\/]+/, ''))
    current = parent
  }
  let real: string
  try {
    real = realpathSync.native(current)
  } catch {
    throw new RuntimeError('RESOURCE_UNAVAILABLE', `Path is not accessible: ${path}`)
  }
  return tail.length ? join(real, ...tail) : real
}

function inside(root: string, path: string): boolean {
  const rel = relative(key(root), key(path))
  return rel === '' || (!rel.startsWith('..') && !isAbsolute(rel))
}

function assertNoReparseBetween(root: string, path: string): void {
  const rel = relative(root, path)
  if (!rel) return
  let current = root
  for (const part of rel.split(sep)) {
    current = join(current, part)
    if (!existsSync(current)) return
    if (lstatSync(current).isSymbolicLink())
      throw new RuntimeError('CAPABILITY_DENIED', `Links and junctions are not followed: ${current}`)
  }
}

export interface AccessDecision {

  readonly path: string
  readonly grant: AccessGrant
}

export function createAccessPolicy(sources: AccessPolicySources) {
  function grants(): AccessGrant[] {
    const list: AccessGrant[] = []
    const add = (root: string | undefined, rights: ReadonlySet<AccessRight>, kind: AccessGrant['kind']) => {
      if (!root || !isAbsolute(root) || !existsSync(root)) return
      try {
        list.push({ root: realpathSync.native(root), rights, kind })
      } catch {

      }
    }
    const document = sources.documentPath?.()
    if (document) {
      add(document, DOCUMENT_RIGHTS, 'document')
      add(dirname(document), DOCUMENT_FOLDER_RIGHTS, 'document-folder')
    }
    add(sources.workspace?.(), WORKSPACE_RIGHTS, 'workspace')
    for (const root of sources.authorizedRoots()) add(root, FOLDER_RIGHTS, 'authorized-folder')
    return list
  }

  function check(path: string, right: AccessRight): AccessDecision {
    const target = canonicalPath(path)
    const matches = grants().filter((grant) =>
      grant.kind === 'document' ? key(grant.root) === key(target) : inside(grant.root, target),
    )
    const grant = matches.find((candidate) => candidate.rights.has(right))
    if (!grant) {
      const reason = matches.length
        ? `The ${right} right is not granted for this location.`
        : 'The path is outside the authorized folders, the open document folder and the task workspace.'
      throw new RuntimeError('CAPABILITY_DENIED', `${reason} (${target})`)
    }
    if (grant.kind !== 'document') assertNoReparseBetween(grant.root, target)
    else if (existsSync(target) && lstatSync(target).isSymbolicLink())
      throw new RuntimeError('CAPABILITY_DENIED', 'Links are not followed.')
    return { path: target, grant }
  }

  return { grants, check }
}

export type AccessPolicy = ReturnType<typeof createAccessPolicy>
