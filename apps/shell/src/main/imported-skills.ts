import {
  cpSync,
  existsSync,
  lstatSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  realpathSync,
  readdirSync,
  renameSync,
  rmSync,
  statSync,
  writeFileSync,
  type Dirent,
} from 'node:fs'
import { readFile, readdir } from 'node:fs/promises'
import { basename, dirname, isAbsolute, join, resolve, sep } from 'node:path'
import JSZip from 'jszip'
import { classifySkill, parseSkillFrontmatter } from '@neuprose/agent-core'
import type { FoundSkill } from '../shared/found-skill'
import { clearImportedSkillEnablement, readSkillEnablement } from './skill-catalog'

export type { FoundSkill }

export function skillsRoot(userDataDir: string): string {
  return join(userDataDir, 'skills')
}

function describe(name: string, path: string, text: string): FoundSkill | null {
  const fm = parseSkillFrontmatter(text)
  if (!fm) return null
  return {
    name,
    description: fm.description,
    path,
    relevance: classifySkill(fm.name, fm.description),
  }
}

export async function usableSkills(userDataDir: string): Promise<FoundSkill[]> {
  const root = skillsRoot(userDataDir)
  const enabled = readSkillEnablement(userDataDir)
  let entries: string[]
  try {
    entries = await readdir(root)
  } catch {
    return []
  }
  const out: FoundSkill[] = []
  for (const name of entries.sort()) {
    if (name.startsWith('.')) continue
    if (enabled[`imported:${name}`] === false) continue
    const path = join(root, name, 'SKILL.md')
    if (!isKnownSkillPath(path, root)) continue
    let text: string
    try {
      if (lstatSync(path).size > MAX_FILE_BYTES) continue
      text = await readFile(path, 'utf8')
    } catch {
      continue
    }
    const skill = describe(name, path, text)
    if (skill) out.push(skill)
  }
  return out
}

export function readSkillBody(path: string): string {
  const stat = lstatSync(path)
  if (!stat.isFile() || stat.size > MAX_FILE_BYTES) {
    throw new Error('unsafe or oversized skill')
  }
  const fm = parseSkillFrontmatter(readFileSync(path, 'utf8'))
  return fm?.body ?? ''
}

const MAX_IMPORT_BYTES = 10 * 1024 * 1024
const MAX_FILE_BYTES = 2 * 1024 * 1024
const MAX_ENTRIES = 2000

function validateFileSize(size: number): void {
  if (size > MAX_FILE_BYTES) throw new Error('the file exceeds the 2 MB import cap')
}

function inspectSkillDir(dir: string): void {
  let rootIsLink: boolean
  try {
    rootIsLink = lstatSync(dir).isSymbolicLink()
  } catch {
    throw new Error('the skill directory could not be read')
  }
  if (rootIsLink) throw new Error('the skill directory is a symlink, and imports refuse those')
  let total = 0
  let count = 0
  const stack: string[] = [dir]
  while (stack.length > 0) {
    const cur = stack.pop()!
    let entries: Dirent[]
    try {
      entries = readdirSync(cur, { withFileTypes: true })
    } catch {
      throw new Error('the skill directory could not be read')
    }
    for (const entry of entries) {
      if (++count > MAX_ENTRIES) throw new Error('SKILL_SIZE_LIMIT')
      if (entry.isSymbolicLink()) {
        throw new Error('the skill contains a symlink, and imports refuse those')
      }
      const full = join(cur, entry.name)
      if (entry.isDirectory()) {
        stack.push(full)
        continue
      }
      if (!entry.isFile()) throw new Error('SKILL_PATH_DENIED')
      let size: number
      try {
        size = statSync(full).size
      } catch {
        throw new Error('the skill directory could not be read')
      }
      validateFileSize(size)
      total += size
      if (total > MAX_IMPORT_BYTES) {
        throw new Error('the skill is larger than the 10 MB import cap')
      }
    }
  }
}

function readBack(dest: string): FoundSkill {
  const skill = describe(
    basename(dest),
    join(dest, 'SKILL.md'),
    readFileSync(join(dest, 'SKILL.md'), 'utf8'),
  )
  if (!skill) throw new Error('the skill could not be read back')
  return skill
}

function requireSkillMd(dir: string): void {
  let text: string
  const path = join(dir, 'SKILL.md')
  try {
    text = readFileSync(path, 'utf8')
  } catch {
    throw new Error('the folder has no SKILL.md')
  }
  if (!parseSkillFrontmatter(text)) {
    throw new Error('SKILL.md needs name and description frontmatter')
  }
}

export function importSkillDir(skillDir: string, userDataDir: string): FoundSkill {
  const name = basename(skillDir)
  if (!isSkillName(name)) throw new Error('SKILL_PATH_DENIED')
  const root = skillsRoot(userDataDir)
  const dest = join(root, name)
  if (existsSync(dest)) throw new Error('a skill of that name is already there')
  inspectSkillDir(skillDir)
  requireSkillMd(skillDir)
  mkdirSync(root, { recursive: true })
  const scratch = mkdtempSync(join(root, '.import-'))
  try {
    cpSync(skillDir, scratch, { recursive: true })
    inspectSkillDir(scratch)
    requireSkillMd(scratch)
    renameSync(scratch, dest)
  } catch (error) {
    rmSync(scratch, { recursive: true, force: true })
    throw error
  }
  return readBack(dest)
}

export function importSkillMd(mdPath: string, userDataDir: string, installName?: string): FoundSkill {
  const stat = statSync(mdPath)
  if (!stat.isFile()) throw new Error('SKILL_PATH_DENIED')
  validateFileSize(stat.size)
  let text: string
  try {
    text = readFileSync(mdPath, 'utf8')
  } catch {
    throw new Error('the file could not be read')
  }
  validateFileSize(Buffer.byteLength(text))
  const fm = parseSkillFrontmatter(text)
  if (!fm) throw new Error('SKILL.md needs name and description frontmatter')
  const stem = basename(mdPath).replace(/\.md$/i, '')
  const name = installName ?? [fm.name.trim(), stem].find((n) => isSkillName(n))
  if (!name || !isSkillName(name)) throw new Error('SKILL_PATH_DENIED')
  const dest = join(skillsRoot(userDataDir), name)
  if (existsSync(dest)) throw new Error('a skill of that name is already there')
  mkdirSync(skillsRoot(userDataDir), { recursive: true })
  const scratch = mkdtempSync(join(skillsRoot(userDataDir), '.import-'))
  try {
    writeFileSync(join(scratch, 'SKILL.md'), text)
    renameSync(scratch, dest)
  } catch (e) {
    rmSync(scratch, { recursive: true, force: true })
    throw e
  }
  return readBack(dest)
}

function isSkillName(name: string): boolean {
  return safePathSegment(name) && isListedName(name)
}

function safePathSegment(name: string): boolean {
  return (
    name.length > 0 &&
    name.length <= 255 &&
    !/[/\\:*?"<>|]/.test(name) &&
    [...name].every((char) => char.charCodeAt(0) >= 32) &&
    !/[. ]$/.test(name) &&
    !/^(con|prn|aux|nul|com[1-9¹²³]|lpt[1-9¹²³])(?:\.|$)/i.test(name)
  )
}

function isListedName(name: string): boolean {
  return name.length > 0 && !/[/\\]/.test(name) && !name.startsWith('.')
}

function inflateWithin(entry: JSZip.JSZipObject, limit: number): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = []
    let size = 0
    const stream = entry.nodeStream('nodebuffer')
    stream
      .on('data', (chunk: Buffer) => {
        size += chunk.length
        if (size > limit) {
          stream.pause()
          stream.removeAllListeners('data')
          reject(new Error('the skill exceeds the import cap (2 MB per file, 10 MB total)'))
          return
        }
        chunks.push(chunk)
      })
      .on('error', reject)
      .on('end', () => resolve(Buffer.concat(chunks)))
  })
}

const S_IFMT = 0o170000
const S_IFLNK = 0o120000

export async function importSkillZip(
  zipPath: string,
  userDataDir: string,
  beforeCommit?: () => void,
  installName?: string,
): Promise<FoundSkill> {
  const stat = statSync(zipPath)
  if (!stat.isFile()) throw new Error('SKILL_PATH_DENIED')
  if (stat.size > MAX_IMPORT_BYTES) {
    mkdirSync(skillsRoot(userDataDir), { recursive: true })
    throw new Error('the ZIP exceeds the 10 MB import cap')
  }
  let zip: JSZip
  try {
    zip = await JSZip.loadAsync(await readFile(zipPath))
  } catch {
    throw new Error('the file is not a zip archive')
  }
  const entries = Object.values(zip.files)
  if (entries.length > MAX_ENTRIES) throw new Error('SKILL_SIZE_LIMIT')
  const files = entries.filter((f) => !f.dir && !f.name.startsWith('__MACOSX/'))
  const usedPaths = new Set<string>()
  for (const f of files) {
    const pathKey = f.name.toLowerCase()
    if (
      (f.unsafeOriginalName !== undefined && f.unsafeOriginalName !== f.name) ||
      f.name.split('/').some((part) => !safePathSegment(part)) ||
      usedPaths.has(pathKey)
    ) {
      throw new Error(`the archive has an unsafe entry name: ${f.name}`)
    }
    usedPaths.add(pathKey)
    if (f.unixPermissions != null && (Number(f.unixPermissions) & S_IFMT) === S_IFLNK) {
      throw new Error('the archive contains a symlink, and imports refuse those')
    }
  }
  const atRoot = files.find((f) => f.name === 'SKILL.md')
  const tops = new Set(files.map((f) => f.name.split('/')[0]))
  let prefix = ''
  let name: string
  if (atRoot) {
    name = basename(zipPath).replace(/\.zip$/i, '')
  } else if (tops.size === 1 && files.some((f) => f.name === `${[...tops][0]}/SKILL.md`)) {
    prefix = `${[...tops][0]}/`
    name = [...tops][0]
  } else {
    throw new Error('the archive has no SKILL.md at its root or under one folder')
  }
  name = installName ?? name
  if (!isSkillName(name)) {
    throw new Error('the archive name cannot be used as a skill name')
  }
  const dest = join(skillsRoot(userDataDir), name)
  if (existsSync(dest)) throw new Error('a skill of that name is already there')

  mkdirSync(skillsRoot(userDataDir), { recursive: true })
  const scratch = mkdtempSync(join(skillsRoot(userDataDir), '.import-'))
  try {
    let total = 0
    for (const f of files) {
      const bytes = await inflateWithin(f, Math.min(MAX_FILE_BYTES, MAX_IMPORT_BYTES - total))
      total += bytes.length
      const rel = f.name.slice(prefix.length).split('/').join(sep)
      const target = join(scratch, rel)
      mkdirSync(dirname(target), { recursive: true })
      writeFileSync(target, bytes, { flag: 'wx' })
    }
    requireSkillMd(scratch)
    beforeCommit?.()
    if (existsSync(dest)) throw new Error('a skill of that name is already there')
    renameSync(scratch, dest)
  } catch (e) {
    rmSync(scratch, { recursive: true, force: true })
    throw e
  }
  return readBack(dest)
}

export function removeSkill(name: string, userDataDir: string): void {
  if (typeof name !== 'string' || !isListedName(name)) throw new Error('unknown skill')
  const dir = join(skillsRoot(userDataDir), name)
  if (!isKnownSkillPath(join(dir, 'SKILL.md'), skillsRoot(userDataDir)))
    throw new Error('unknown skill')
  rmSync(dir, { recursive: true, force: true })
  clearImportedSkillEnablement(userDataDir, name)
}

export function isKnownSkillPath(path: unknown, root: string): path is string {
  if (typeof path !== 'string' || path === '' || !isAbsolute(path)) return false
  const file = resolve(path)
  if (basename(file) !== 'SKILL.md') return false
  if (resolve(root) !== dirname(dirname(file))) return false
  try {
    if (
      lstatSync(root).isSymbolicLink() ||
      lstatSync(dirname(file)).isSymbolicLink() ||
      lstatSync(file).isSymbolicLink()
    )
      return false
    return realpathSync(root) === dirname(dirname(realpathSync(file))) && lstatSync(file).isFile()
  } catch {
    return false
  }
}
