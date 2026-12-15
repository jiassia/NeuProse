import { createHash } from 'node:crypto'
import {
  existsSync,
  lstatSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  rmSync,
  statSync,
  writeFileSync,
  type Stats,
} from 'node:fs'
import { homedir } from 'node:os'
import { dirname, join } from 'node:path'
import JSZip from 'jszip'

export const SKILL_NAME = 'neuprose'
export const ACADEMIC_SKILL_NAME = 'neuprose-ppt'
export type BundledSkillName = typeof SKILL_NAME | typeof ACADEMIC_SKILL_NAME

export const LEDGER_KEY = 'agentSkillInstalls'

export type AgentId =
  | 'claude-code'
  | 'agents'
  | 'codex'
  | 'cursor'
  | 'gemini'
  | 'windsurf'
  | 'openclaw'
  | 'copilot'
  | 'opencode'
  | 'dsh'

export interface AgentTarget {
  id: AgentId

  label: string

  skillsDir: string
}

export type SkillInstallStatus =

  | 'missing'

  | 'installed'

  | 'outdated'

  | 'modified'

  | 'foreign'

  | 'newer'

  | 'occupied'

export interface SkillInstallState {
  status: SkillInstallStatus

  path: string
  installedVersion?: string

  older?: boolean
}

interface AgentDef {
  id: AgentId
  label: string

  probe: (env: NodeJS.ProcessEnv, home: string) => string

  skills: (probe: string, env: NodeJS.ProcessEnv, home: string) => string

  skillsTarget: boolean
}

const AGENTS: readonly AgentDef[] = [
  {
    id: 'claude-code',
    label: 'Claude Code',
    probe: (env, home) => env.CLAUDE_CONFIG_DIR || join(home, '.claude'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: true,
  },
  {

    id: 'agents',
    label: '.agents (Codex / Cursor / Gemini CLI / Copilot / OpenCode / dsh …)',
    probe: (env, home) =>
      [
        join(home, '.agents'),
        env.CODEX_HOME || join(home, '.codex'),
        join(home, '.cursor'),
        join(home, '.gemini'),
        join(home, '.copilot'),
        join(home, '.dsh'),
        join(env.XDG_CONFIG_HOME || join(home, '.config'), 'opencode'),
      ].find(isDir) ?? join(home, '.agents'),
    skills: (_p, _env, home) => join(home, '.agents', 'skills'),
    skillsTarget: true,
  },
  {
    id: 'windsurf',
    label: 'Windsurf',
    probe: (_env, home) => join(home, '.codeium', 'windsurf'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: true,
  },
  {
    id: 'openclaw',
    label: 'OpenClaw',
    probe: (_env, home) => join(home, '.openclaw'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: true,
  },
  {
    id: 'codex',
    label: 'Codex',
    probe: (env, home) => env.CODEX_HOME || join(home, '.codex'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {
    id: 'cursor',
    label: 'Cursor',
    probe: (_env, home) => join(home, '.cursor'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {
    id: 'gemini',
    label: 'Gemini CLI',
    probe: (_env, home) => join(home, '.gemini'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {
    id: 'copilot',
    label: 'GitHub Copilot',
    probe: (_env, home) => join(home, '.copilot'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {
    id: 'opencode',
    label: 'OpenCode',
    probe: (env, home) => join(env.XDG_CONFIG_HOME || join(home, '.config'), 'opencode'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {

    id: 'dsh',
    label: 'DeepSeek Harness (dsh)',
    probe: (env, home) => env.DSH_HOME || join(home, '.dsh'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
]

const LEGACY_SKILL_DIRS: readonly {
  id: AgentId
  dir: (env: NodeJS.ProcessEnv, home: string) => string
}[] = [
  { id: 'codex', dir: (env, home) => join(env.CODEX_HOME || join(home, '.codex'), 'skills') },
  { id: 'cursor', dir: (_env, home) => join(home, '.cursor', 'skills') },
  { id: 'gemini', dir: (_env, home) => join(home, '.gemini', 'skills') },
  { id: 'copilot', dir: (_env, home) => join(home, '.copilot', 'skills') },
  {
    id: 'opencode',
    dir: (env, home) => join(env.XDG_CONFIG_HOME || join(home, '.config'), 'opencode', 'skills'),
  },
]

export function agentIds(): AgentId[] {
  return AGENTS.filter((a) => a.skillsTarget).map((a) => a.id)
}

export function detectAgents(
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): AgentTarget[] {
  const out: AgentTarget[] = []
  for (const a of AGENTS) {
    if (!a.skillsTarget) continue
    const probe = a.probe(env, home)
    if (isDir(probe)) out.push({ id: a.id, label: a.label, skillsDir: a.skills(probe, env, home) })
  }
  return out
}

export function agentConfigDir(
  id: AgentId,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): string | null {
  const a = AGENTS.find((x) => x.id === id)
  return a ? a.probe(env, home) : null
}

export function agentLabel(id: AgentId): string {
  return AGENTS.find((x) => x.id === id)?.label ?? id
}

export function agentPresent(
  id: AgentId,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): boolean {
  const a = AGENTS.find((x) => x.id === id)
  return a ? isDir(a.probe(env, home)) : false
}

export function agentTarget(
  id: AgentId,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): AgentTarget | null {
  const a = AGENTS.find((x) => x.id === id)
  if (!a || !a.skillsTarget) return null
  return { id: a.id, label: a.label, skillsDir: a.skills(a.probe(env, home), env, home) }
}

export interface SkillFrontmatter {
  name: string
  version: string
}

export function parseSkillFrontmatter(text: string): SkillFrontmatter | null {
  const m = /^---\r?\n([\s\S]*?)\r?\n---/.exec(text)
  if (!m) return null
  const name = /^name:\s*(\S+)\s*$/m.exec(m[1]!)?.[1]
  const version = /^\s+version:\s*['"]?(\d+\.\d+\.\d+)['"]?\s*$/m.exec(m[1]!)?.[1] ?? ''
  return name ? { name, version } : null
}

export function sha256(bytes: Uint8Array | string): string {
  return createHash('sha256').update(bytes).digest('hex')
}

export function compareVersions(a: string, b: string): -1 | 0 | 1 {
  const pa = parts(a)
  const pb = parts(b)
  for (let i = 0; i < 3; i++) {
    if (pa[i]! < pb[i]!) return -1
    if (pa[i]! > pb[i]!) return 1
  }
  return 0
}

function parts(v: string): number[] {
  const m = /^(\d+)\.(\d+)\.(\d+)/.exec(v.trim())
  return m ? [Number(m[1]), Number(m[2]), Number(m[3])] : [-1, -1, -1]
}

export interface LedgerEntry {
  version: string
  sha256: string
  at: string
  channel: 'app' | 'zip' | 'cli'
}

export type SkillLedger = Record<string, LedgerEntry>

export function ledgerFromSettings(settings: Record<string, unknown>): SkillLedger {
  const raw = settings[LEDGER_KEY]
  return raw && typeof raw === 'object' && !Array.isArray(raw) ? { ...(raw as SkillLedger) } : {}
}

export interface BundledSkill {
  name?: BundledSkillName
  bytes: Uint8Array
  text: string
  version: string
  sha256: string
}

export function bundledSkillFrom(bytes: Uint8Array): BundledSkill {
  const text = Buffer.from(bytes).toString('utf-8')
  const fm = parseSkillFrontmatter(text)
  return {
    bytes, text, version: fm?.version ?? '0.0.0', sha256: sha256(bytes),
    ...(fm?.name === ACADEMIC_SKILL_NAME ? { name: ACADEMIC_SKILL_NAME } : {}),
  }
}

export function skillFilePath(skillsDir: string, name: BundledSkillName = SKILL_NAME): string {
  return join(skillsDir, name, 'SKILL.md')
}

export function readInstallState(
  skillsDir: string,
  bundled: BundledSkill,
  ledger: SkillLedger,
): SkillInstallState {
  const name = bundled.name ?? SKILL_NAME
  const path = skillFilePath(skillsDir, name)
  const dir = dirname(path)
  if (!existsSync(dir)) return { status: 'missing', path }
  let text: string
  try {
    text = readFileSync(path, 'utf-8')
  } catch {
    return { status: 'occupied', path }
  }
  const fm = parseSkillFrontmatter(text)
  if (!fm || fm.name !== name) return { status: 'occupied', path }
  const installedVersion = fm.version
  const cmp = compareVersions(installedVersion, bundled.version)
  if (cmp > 0) return { status: 'newer', path, installedVersion }
  const ours = ledger[path]
  if (!ours) return { status: 'foreign', path, installedVersion, older: cmp < 0 }
  if (sha256(text) !== ours.sha256)
    return { status: 'modified', path, installedVersion, older: cmp < 0 }
  if (cmp < 0) return { status: 'outdated', path, installedVersion, older: true }
  return { status: 'installed', path, installedVersion }
}

export function installSkill(
  skillsDir: string,
  bundled: BundledSkill,
  ledger: SkillLedger,
  channel: LedgerEntry['channel'] = 'app',
): string {
  const path = skillFilePath(skillsDir, bundled.name)
  const dir = dirname(path)
  if (bundled.name === ACADEMIC_SKILL_NAME && lstatSync(dir, { throwIfNoEntry: false })?.isSymbolicLink()) {
    throw new Error(dir + ' is a symlink. Choose another skills directory.')
  }
  let existing: Stats | undefined
  try {
    existing = lstatSync(path)
  } catch {}
  if (existing?.isSymbolicLink()) {
    throw new Error(`${path} is a symlink; refusing to overwrite whatever it points at`)
  }
  mkdirSync(dir, { recursive: true })
  writeFileSync(path, bundled.bytes)
  ledger[path] = {
    version: bundled.version,
    sha256: bundled.sha256,
    at: new Date().toISOString(),
    channel,
  }
  return path
}

export function uninstallSkill(skillsDir: string, ledger: SkillLedger): boolean {
  const path = skillFilePath(skillsDir)
  if (!ledger[path]) return false
  rmSync(path, { force: true })
  const dir = join(skillsDir, SKILL_NAME)
  try {
    if (readdirSync(dir).length === 0) rmSync(dir, { recursive: true })
  } catch {}
  delete ledger[path]
  return true
}

export interface LegacySkillCopy {

  agent: AgentId

  label: string

  skillsDir: string

  path: string

  ours: boolean
}

export interface LegacySweep {

  removed: LegacySkillCopy[]

  kept: LegacySkillCopy[]
}

export function findLegacySkillCopies(
  ledger: SkillLedger,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): LegacySkillCopy[] {
  const out: LegacySkillCopy[] = []
  for (const legacy of LEGACY_SKILL_DIRS) {
    const skillsDir = legacy.dir(env, home)
    const path = skillFilePath(skillsDir)
    const entry = ledger[path]
    if (!entry) continue
    if (!existsSync(path)) {
      delete ledger[path]
      continue
    }
    let ours = false
    try {
      ours = sha256(readFileSync(path, 'utf-8')) === entry.sha256
    } catch {}
    out.push({ agent: legacy.id, label: agentLabel(legacy.id), skillsDir, path, ours })
  }
  return out
}

export function sweepLegacySkillCopies(
  ledger: SkillLedger,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): LegacySweep {
  const removed: LegacySkillCopy[] = []
  const kept: LegacySkillCopy[] = []
  for (const copy of findLegacySkillCopies(ledger, env, home)) {
    if (!copy.ours) {
      kept.push(copy)
      continue
    }
    rmSync(copy.path, { force: true })
    const dir = join(copy.skillsDir, SKILL_NAME)
    try {
      if (readdirSync(dir).length === 0) rmSync(dir, { recursive: true })
    } catch {}
    delete ledger[copy.path]
    removed.push(copy)
  }
  return { removed, kept }
}

export function currentSkillInstalled(
  ledger: SkillLedger,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): boolean {
  const shared = AGENTS.find((a) => a.id === 'agents')
  if (!shared) return false
  const path = skillFilePath(shared.skills(shared.probe(env, home), env, home))
  return Boolean(ledger[path]) && existsSync(path)
}

export async function buildSkillZip(bundled: BundledSkill): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(`${SKILL_NAME}/SKILL.md`, bundled.bytes, { date: new Date(0) })
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

function isDir(path: string): boolean {
  try {
    return statSync(path).isDirectory()
  } catch {
    return false
  }
}
