import { createHash, randomUUID } from 'node:crypto'
import {
  existsSync,
  lstatSync,
  mkdirSync,
  readFileSync,
  readdirSync,
  realpathSync,
  rmSync,
  renameSync,
  writeFileSync,
  type Dirent,
} from 'node:fs'
import { dirname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import { parseSkillFrontmatter } from '@neuprose/agent-core'

export interface SkillCatalogEntry {
  skillId: string
  name: string
  description: string
  version: string
  sourceHash: string
  source: 'builtin' | 'imported'
  path: string
  enabled: boolean
  trust: 'content-only'
  modelInvocable: boolean
  userInvocable: boolean
  diagnostic?: string

  unavailable?: boolean
}
export interface PinnedSkillCatalog {
  runId: string
  catalogHash: string
  skills: SkillCatalogEntry[]
}
interface State {
  version: 1
  enabled: Record<string, boolean>
}
const MAX_FILE_BYTES = 2 * 1024 * 1024
const MAX_PACKAGE_BYTES = 10 * 1024 * 1024
const MAX_PINNED_BYTES = 64 * 1024 * 1024
const MAX_PINNED_RUNS = 128
const hash = (value: string | Buffer) => createHash('sha256').update(value).digest('hex')
function retryOnce<T>(read: () => T): T {
  try {
    return read()
  } catch {
    return read()
  }
}
function diagnosticCode(error: unknown): string {
  const value = error as { code?: unknown; message?: unknown } | null
  const code = typeof value?.code === 'string' ? value.code : value?.message
  return typeof code === 'string' && /^[A-Z][A-Z0-9_]{0,63}$/.test(code)
    ? code
    : 'READ_FAILED'
}
function statePath(userData: string): string {
  return join(userData, 'skill-state.v1.json')
}
export function readSkillEnablement(userData: string): Record<string, boolean> {
  if (!existsSync(statePath(userData))) return {}
  const bytes = readFileSync(statePath(userData))
  if (bytes.length > MAX_FILE_BYTES) throw new Error('SKILL_STATE_TOO_LARGE')
  const state = JSON.parse(bytes.toString('utf8')) as State
  if (
    state.version !== 1 ||
    !state.enabled ||
    Object.values(state.enabled).some((v) => typeof v !== 'boolean')
  )
    throw new Error('SKILL_STATE_CORRUPT')
  return state.enabled
}

function writeSkillEnablement(userData: string, enabled: Record<string, boolean>): void {
  mkdirSync(userData, { recursive: true })
  const path = statePath(userData)
  const temp = `${path}.${randomUUID()}.tmp`
  try {
    const state: State = { version: 1, enabled }
    writeFileSync(temp, JSON.stringify(state), { mode: 0o600, flag: 'wx' })
    renameSync(temp, path)
  } finally {
    rmSync(temp, { force: true })
  }
}

export function clearImportedSkillEnablement(userData: string, name: string): void {
  const enabled = readSkillEnablement(userData)
  const id = `imported:${name}`
  if (!Object.hasOwn(enabled, id)) return
  delete enabled[id]
  writeSkillEnablement(userData, enabled)
}
function safeFile(root: string, file: string): string {
  const rootPath = resolve(root),
    target = resolve(file)
  const rel = relative(rootPath, target)
  if (!rel || isAbsolute(rel) || rel === '..' || rel.startsWith(`..${sep}`))
    throw new Error('SKILL_PATH_DENIED')
  let current = rootPath
  if (lstatSync(current).isSymbolicLink()) throw new Error('SKILL_LINK_DENIED')
  for (const part of rel.split(sep)) {
    current = join(current, part)
    if (lstatSync(current).isSymbolicLink()) throw new Error('SKILL_LINK_DENIED')
  }
  const rootReal = realpathSync(rootPath),
    targetReal = realpathSync(target)
  const realRel = relative(rootReal, targetReal)
  if (isAbsolute(realRel) || realRel === '..' || realRel.startsWith(`..${sep}`))
    throw new Error('SKILL_PATH_DENIED')
  const stat = lstatSync(targetReal)
  if (!stat.isFile()) throw new Error('SKILL_FILE_REQUIRED')
  if (stat.size > MAX_FILE_BYTES) throw new Error('SKILL_FILE_TOO_LARGE')
  return targetReal
}
function packageFiles(root: string): string[] {
  if (lstatSync(root).isSymbolicLink()) throw new Error('SKILL_LINK_DENIED')
  const files: string[] = []
  const stack = [root]
  let total = 0
  while (stack.length) {
    const dir = stack.pop()!
    for (const entry of readdirSync(dir, { withFileTypes: true })) {
      if (entry.isSymbolicLink()) throw new Error('SKILL_LINK_DENIED')
      const file = join(dir, entry.name)
      if (entry.isDirectory()) {
        stack.push(file)
        continue
      }
      safeFile(root, file)
      total += lstatSync(file).size
      if (total > MAX_PACKAGE_BYTES || files.length >= 2000)
        throw new Error('SKILL_PACKAGE_TOO_LARGE')
      files.push(file)
    }
  }
  return files.sort((a, b) => relative(root, a).localeCompare(relative(root, b)))
}
function packageHash(root: string): string {
  const digest = createHash('sha256')
  for (const file of packageFiles(root)) {
    const bytes = readFileSync(file)
    digest.update(JSON.stringify(relative(root, file).split(sep).join('/')))
    digest.update(String(bytes.length))
    digest.update('\0')
    digest.update(bytes)
  }
  return digest.digest('hex')
}

interface SkillVersionSnapshot {
  files: Map<string, Buffer>
  bytes: number
  runs: Set<string>
}
function capturePackage(root: string, expectedHash: string): SkillVersionSnapshot {
  const digest = createHash('sha256')
  const snapshot: SkillVersionSnapshot = { files: new Map(), bytes: 0, runs: new Set() }
  for (const file of packageFiles(root)) {
    const bytes = readFileSync(safeFile(root, file))
    snapshot.bytes += bytes.length
    if (bytes.length > MAX_FILE_BYTES || snapshot.bytes > MAX_PACKAGE_BYTES)
      throw new Error('SKILL_PACKAGE_TOO_LARGE')
    const path = relative(root, file).split(sep).join('/')
    digest.update(JSON.stringify(path))
    digest.update(String(bytes.length))
    digest.update('\0')
    digest.update(bytes)
    snapshot.files.set(path, bytes)
  }
  if (digest.digest('hex') !== expectedHash) throw new Error('SKILL_VERSION_CHANGED')
  return snapshot
}

export class SkillCatalog {
  private readonly runs = new Map<string, PinnedSkillCatalog>()
  private readonly versions = new Map<string, SkillVersionSnapshot>()
  private pinnedBytes = 0
  constructor(
    readonly userData: string,
    readonly builtinRoot?: string,
  ) {}
  list(
    options: { includeDisabled?: boolean; query?: string; offset?: number; limit?: number } = {},
  ): SkillCatalogEntry[] {
    const enabled = readSkillEnablement(this.userData),
      items: SkillCatalogEntry[] = []
    for (const [source, root] of [
      ['builtin', this.builtinRoot],
      ['imported', join(this.userData, 'skills')],
    ] as const) {
      if (!root) continue
      const unavailable = (name: string, path: string, error: unknown): SkillCatalogEntry => ({
        skillId: `${source}:${name}`,
        name,
        description: 'Skill metadata could not be read.',
        version: 'unavailable',
        sourceHash: '',
        source,
        path,
        enabled: enabled[`${source}:${name}`] !== false,
        trust: 'content-only',
        modelInvocable: false,
        userInvocable: false,
        diagnostic: `SKILL_UNAVAILABLE: ${diagnosticCode(error)}`,
        unavailable: true,
      })
      let entries: Dirent[]
      try {
        entries = retryOnce(() => readdirSync(root, { withFileTypes: true }))
      } catch (error) {
        if ((error as NodeJS.ErrnoException)?.code !== 'ENOENT')
          items.push(unavailable('__unavailable_catalog__', root, error))
        continue
      }
      for (const entry of entries.sort((a, b) => a.name.localeCompare(b.name))) {
        if (!entry.isDirectory() || entry.name.startsWith('.') || entry.name === 'locales') continue
        const folder = join(root, entry.name),
          path = join(folder, 'SKILL.md')
        const skillId = `${source}:${entry.name}`
        try {
          retryOnce(() => lstatSync(path))
        } catch (error) {
          items.push(unavailable(entry.name, path, error))
          continue
        }
        try {
          const { fm, sourceHash } = retryOnce(() => {
            const fm = parseSkillFrontmatter(readFileSync(safeFile(folder, path), 'utf8'))
            if (!fm) throw new Error('SKILL_INVALID_FRONTMATTER')
            return { fm, sourceHash: packageHash(folder) }
          })
          const versionField = /(?:^|\s)version:\s*(?:"([^"]*)"|'([^']*)'|([^\s]+))/.exec(
            fm.extra.metadata ?? '',
          )
          const version =
            (versionField?.[1] ?? versionField?.[2] ?? versionField?.[3])?.trim() || 'unversioned'
          items.push({
            skillId,
            name: fm.name,
            description: fm.description,
            version,
            sourceHash,
            source,
            path,
            enabled: enabled[skillId] !== false,
            trust: 'content-only',
            modelInvocable: fm.extra['disable-model-invocation']?.trim() !== 'true',
            userInvocable: fm.extra['user-invocable']?.trim() !== 'false',
          })
        } catch (error) {
          items.push(unavailable(entry.name, path, error))
        }
      }
    }
    const names = new Map<string, number>()
    for (const item of items)
      names.set(item.name.toLocaleLowerCase(), (names.get(item.name.toLocaleLowerCase()) ?? 0) + 1)
    for (const item of items)
      if ((names.get(item.name.toLocaleLowerCase()) ?? 0) > 1)
        item.diagnostic = [item.diagnostic, 'SKILL_NAME_CONFLICT_USE_QUALIFIED_ID']
          .filter(Boolean).join('; ')
    const offset = options.offset ?? 0,
      limit = options.limit ?? 200
    if (
      !Number.isSafeInteger(offset) ||
      offset < 0 ||
      !Number.isSafeInteger(limit) ||
      limit < 1 ||
      limit > 1000
    )
      throw new Error('INVALID_SKILL_PAGE')
    const query = options.query?.toLocaleLowerCase() ?? ''
    return items
      .filter(
        (s) =>
          (options.includeDisabled || s.enabled) &&
          (s.unavailable || `${s.name}\n${s.description}`.toLocaleLowerCase().includes(query)),
      )
      .slice(offset, offset + limit)
  }
  setEnabled(skillId: string, enabled: boolean): void {
    if (typeof enabled !== 'boolean') throw new Error('INVALID_SKILL_ENABLED')
    if (!this.all().some((s) => s.skillId === skillId)) throw new Error('SKILL_NOT_FOUND')
    const current = readSkillEnablement(this.userData)
    current[skillId] = enabled
    writeSkillEnablement(this.userData, current)
  }
  private all(): SkillCatalogEntry[] {
    const all: SkillCatalogEntry[] = []
    for (let offset = 0; ; offset += 1000) {
      const page = this.list({ includeDisabled: true, offset, limit: 1000 })
      all.push(...page)
      if (page.length < 1000) return all
    }
  }
  pinRun(runId: string): PinnedSkillCatalog {
    if (!runId || runId.length > 512) throw new Error('INVALID_RUN_ID')
    const old = this.runs.get(runId)
    if (old) return structuredClone(old)
    if (this.runs.size >= MAX_PINNED_RUNS) throw new Error('SKILL_PIN_BUDGET_EXCEEDED')
    const skills = this.all().filter((s) => s.enabled)
    const added = new Map<string, SkillVersionSnapshot>()
    let addedBytes = 0
    for (let index = 0; index < skills.length; index++) {
      const skill = skills[index]!
      if (skill.unavailable) continue
      if (this.versions.has(skill.sourceHash) || added.has(skill.sourceHash)) continue
      let snapshot: SkillVersionSnapshot
      try {
        snapshot = retryOnce(() => capturePackage(dirname(skill.path), skill.sourceHash))
      } catch (error) {
        skills[index] = { ...skill, sourceHash: '', unavailable: true, modelInvocable: false,
          userInvocable: false, diagnostic: `SKILL_UNAVAILABLE: ${diagnosticCode(error)}` }
        continue
      }
      addedBytes += snapshot.bytes
      if (this.pinnedBytes + addedBytes > MAX_PINNED_BYTES)
        throw new Error('SKILL_PIN_BUDGET_EXCEEDED')
      added.set(skill.sourceHash, snapshot)
    }
    const pinned = {
      runId,
      catalogHash: hash(JSON.stringify(skills.map((s) => ({ id: s.skillId, hash: s.sourceHash, diagnostic: s.diagnostic })))),
      skills,
    }
    for (const [sourceHash, snapshot] of added) this.versions.set(sourceHash, snapshot)
    this.pinnedBytes += addedBytes
    for (const skill of skills) if (!skill.unavailable) this.versions.get(skill.sourceHash)!.runs.add(runId)
    this.runs.set(runId, pinned)
    return structuredClone(pinned)
  }
  releaseRun(runId: string): void {
    const pinned = this.runs.get(runId)
    if (!pinned) return
    this.runs.delete(runId)
    for (const sourceHash of new Set(pinned.skills.map((skill) => skill.sourceHash))) {
      const version = this.versions.get(sourceHash)
      if (!version) continue
      version.runs.delete(runId)
      if (!version.runs.size) {
        this.pinnedBytes -= version.bytes
        this.versions.delete(sourceHash)
      }
    }
  }
  read(
    runId: string,
    skillId: string,
    reference = 'SKILL.md',
    invocation: 'model' | 'user' = 'model',
  ): { text: string; sourceHash: string; relativePath: string } {
    const pinned = this.runs.get(runId)?.skills.find((s) => s.skillId === skillId)
    if (!pinned) throw new Error('SKILL_NOT_PINNED')
    if (pinned.unavailable) throw new Error(pinned.diagnostic ?? 'SKILL_UNAVAILABLE')
    if (readSkillEnablement(this.userData)[skillId] === false)
      throw new Error('SKILL_DISABLED_OR_REMOVED')
    if (
      (invocation === 'model' && !pinned.modelInvocable) ||
      (invocation === 'user' && !pinned.userInvocable)
    )
      throw new Error('SKILL_INVOCATION_DENIED')
    if (reference === '') reference = 'SKILL.md'
    if (
      !reference ||
      isAbsolute(reference) ||
      reference.includes('\\') ||
      reference.split('/').some((p) => p === '..' || !p)
    )
      throw new Error('SKILL_PATH_DENIED')

    const relativePath = reference
      .split('/')
      .filter((part) => part !== '.')
      .join('/')
    if (!relativePath) throw new Error('SKILL_PATH_DENIED')
    const bytes = this.versions.get(pinned.sourceHash)?.files.get(relativePath)
    if (!bytes) throw new Error('SKILL_REFERENCE_NOT_FOUND')
    const body = bytes.toString('utf8')
    return {
      text: relativePath === 'SKILL.md' ? (parseSkillFrontmatter(body)?.body ?? '') : body,
      sourceHash: pinned.sourceHash,
      relativePath,
    }
  }
}

export interface SkillActionRequirement {
  actionId: string
  requiredCapabilities: string[]
  targetWorkspaceId?: string
}
export interface SkillCapabilityTarget {
  workspaceId: string
  capabilities: readonly string[]
  authorized: boolean
  available: boolean
}

export function preflightSkill(input: {
  requirementsCompleteness: 'known' | 'unknown'
  actions: SkillActionRequirement[]
  targets: SkillCapabilityTarget[]
}) {
  const allowedActionIds: string[] = [],
    gaps: {
      actionId: string
      reason: string
      missingCapabilities: string[]
      explanation: string
    }[] = []
  for (const action of input.actions) {
    const target = input.targets.find((t) => t.workspaceId === action.targetWorkspaceId)
    const missing = action.requiredCapabilities.filter((c) => !target?.capabilities.includes(c))
    if (!target || !target.available || !target.authorized || missing.length)
      gaps.push({
        actionId: action.actionId,
        reason: !target
          ? 'no-target'
          : !target.available
            ? 'resource-unavailable'
            : !target.authorized
              ? 'not-authorized'
              : 'not-implemented',
        missingCapabilities: missing,
        explanation: !target
          ? 'No target workspace is bound.'
          : !target.available
            ? 'The target is closed or unavailable.'
            : !target.authorized
              ? 'The target operation is not authorized.'
              : `Missing target capabilities: ${missing.join(', ')}`,
      })
    else allowedActionIds.push(action.actionId)
  }
  const status = gaps.length
    ? allowedActionIds.length
      ? 'partial'
      : 'blocked'
    : input.requirementsCompleteness === 'unknown'
      ? 'unknown'
      : 'ready'
  return {
    status,
    allowedActionIds,
    gaps,
    sideEffects: 'none' as const,
    finalToolGuardRequired: true as const,
    userNotice:
      status === 'unknown'
        ? 'Skill requirements are incomplete. Tool capability checks remain necessary.'
        : gaps.map((g) => g.explanation).join(' '),
  }
}
