import { mkdirSync, readFileSync, renameSync, unlinkSync, writeFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import {
  agentIds,
  agentLabel,
  agentPresent,
  agentTarget,
  ACADEMIC_SKILL_NAME,
  SKILL_NAME,
  bundledSkillFrom,
  currentSkillInstalled,
  detectAgents,
  findLegacySkillCopies,
  installSkill,
  LEDGER_KEY,
  ledgerFromSettings,
  readInstallState,
  sweepLegacySkillCopies,
  type AgentId,
  type AgentTarget,
  type BundledSkill,
  type BundledSkillName,
  type LegacySkillCopy,
  type SkillInstallState,
  type SkillLedger,
} from '../agent-skills'
import { flagBool, flagString } from '../args'
import { neuproseUserDataDir } from '../gui'
import type { CommandContext, CommandDef } from '../registry'
import { bundledSkillPath } from '../resources'
import { CliError, EXIT, type Warning } from '../result'
import { didYouMean } from '../suggest'

export const skillCommand: CommandDef = {
  name: 'skill',
  summary:
    'List coding agents and install the bundled neuprose or neuprose-ppt skill.',
  usage: 'skill list [--skill <name>] | skill install <agent|all> [--skill <name>] [--dir <path>] [--force] | skill path [--skill <name>]',
  options: [
    { name: 'list', description: 'same as `skill list`' },
    { name: 'skill', value: 'name', description: 'select neuprose (default) or neuprose-ppt' },
    {
      name: 'dir',
      value: 'path',
      description: 'install: write into this skills directory instead',
    },
    {
      name: 'force',
      description:
        'install: also write when the agent is not detected, the installed copy is newer, or it was edited by hand',
    },
  ],
  async run(args, ctx) {
    const sub = flagBool(args, 'list') ? 'list' : (args.positionals[0] ?? 'list')
    const name = flagString(args, 'skill') ?? SKILL_NAME
    if (name !== SKILL_NAME && name !== ACADEMIC_SKILL_NAME)
      throw new CliError(EXIT.usage, 'Unknown bundled skill: ' + name, { supported: [SKILL_NAME, ACADEMIC_SKILL_NAME] }, {
        reason: 'invalid_argument',
      })
    switch (sub) {
      case 'list':
        return list(ctx, name)
      case 'path': {
        const path = skillFile(name)
        return { summary: path, detail: { path, version: bundled(name).version } }
      }
      case 'install':
        return install(args.positionals[1], flagString(args, 'dir'), flagBool(args, 'force'), ctx, name)
      default:
        throw new CliError(
          EXIT.usage,
          `unknown skill subcommand: ${sub}`,
          { supported: ['list', 'install', 'path'] },
          {
            reason: 'invalid_argument',
            suggestion: didYouMean(sub, ['list', 'install', 'path'])
              ? `did you mean \`${didYouMean(sub, ['list', 'install', 'path'])}\`?`
              : 'use `skill list`, `skill install <agent|all>` or `skill path`',
          },
        )
    }
  },
}

interface AgentRow {

  agent: AgentId | null
  label: string
  detected: boolean
  skills_dir: string
  status: SkillInstallState['status']
  installed_version: string | null
  up_to_date: boolean
}

interface LegacyRow {
  agent: AgentId
  label: string
  skills_dir: string
  path: string

  ours: boolean
}

function legacyRow(copy: LegacySkillCopy): LegacyRow {
  return {
    agent: copy.agent,
    label: copy.label,
    skills_dir: copy.skillsDir,
    path: copy.path,
    ours: copy.ours,
  }
}

function list(ctx: CommandContext, name: BundledSkillName) {
  const skill = bundled(name)
  const ledger = readLedger(ctx.env)
  const detected = new Set(detectAgents(ctx.env, home(ctx.env)).map((a) => a.id))
  const agents: AgentRow[] = agentIds().map((id) => {
    const target = agentTarget(id, ctx.env, home(ctx.env))!
    return row(target, detected.has(id), readInstallState(target.skillsDir, skill, ledger))
  })
  const current = agents.filter((a) => a.detected && a.up_to_date).length
  const found = agents.filter((a) => a.detected)
  const legacy = name === SKILL_NAME ? findLegacySkillCopies(ledger, ctx.env, home(ctx.env)).map(legacyRow) : []
  return {
    summary: [
      found.length
        ? `${found.length} agent(s) detected, ${current} with skill ${skill.version}: ${found
            .map((a) => `${a.agent} ${a.installed_version ?? '-'}`)
            .join(', ')}`
        : 'no coding agent detected on this machine',
      legacy.length ? `${legacy.length} legacy per-tool skill copy/copies left over` : '',
    ]
      .filter(Boolean)
      .join('; '),
    detail: { bundled_version: skill.version, skill_path: skillFile(name), agents, legacy },
  }
}

function install(
  name: string | undefined,
  dir: string | undefined,
  force: boolean,
  ctx: CommandContext,
  skillName: BundledSkillName,
) {
  const academic = skillName === ACADEMIC_SKILL_NAME
  const supported = academic ? [...agentIds(), 'codex', 'cursor'] : agentIds()
  if (!name && !dir) {
    throw new CliError(
      EXIT.usage,
      'skill install needs an agent name, `all`, or --dir',
      undefined,
      {
        reason: 'missing_argument',
        suggestion: `agents: ${supported.join(', ')}`,
      },
    )
  }
  const skill = bundled(skillName)
  const ledger = readLedger(ctx.env)
  const detected = new Set(detectAgents(ctx.env, home(ctx.env)).map((a) => a.id))
  const targets: Array<{ target: AgentTarget | null; skillsDir: string; detected: boolean }> = []
  if (dir) {
    targets.push({ target: null, skillsDir: resolve(ctx.cwd, dir), detected: true })
  } else if (name === 'all') {
    for (const id of agentIds()) {
      if (!detected.has(id)) continue
      const t = agentTarget(id, ctx.env, home(ctx.env))!
      targets.push({ target: t, skillsDir: t.skillsDir, detected: true })
    }
    if (!targets.length) {
      throw new CliError(EXIT.usage, 'no coding agent detected on this machine', undefined, {
        reason: 'unsupported',
        suggestion: 'install into a folder with --dir <skills directory>',
      })
    }
  } else {
    // Codex and Cursor discover the same user-level .agents/skills directory.
    const alias = academic && (name === 'codex' || name === 'cursor') ? name : undefined
    const shared = alias ? agentTarget('agents', ctx.env, home(ctx.env)) : undefined
    const t: AgentTarget | null = alias && shared ? { ...shared, id: alias, label: agentLabel(alias) }
      : agentTarget(name as AgentId, ctx.env, home(ctx.env))
    if (!t) {
      const guess = didYouMean(name!, supported)
      throw new CliError(
        EXIT.usage,
        `unknown agent: ${name}`,
        { supported: [...supported, 'all'] },
        {
          reason: 'unsupported',
          suggestion: guess
            ? `did you mean \`${guess}\`?`
            : `agents: ${supported.join(', ')}, or all`,
        },
      )
    }
    const isDetected = alias ? agentPresent(alias, ctx.env, home(ctx.env)) : detected.has(t.id)
    if (!isDetected && !force) {
      throw new CliError(
        EXIT.usage,
        `${t.label} is not installed on this machine (${t.skillsDir} would be created)`,
        { agent: t.id, skills_dir: t.skillsDir },
        { reason: 'unsupported', suggestion: 'repeat with --force to create the folder anyway' },
      )
    }
    targets.push({ target: t, skillsDir: t.skillsDir, detected: isDetected })
  }

  for (const t of targets) {
    const before = readInstallState(t.skillsDir, skill, ledger)
    const blocked = refusal(before, force, skillName)
    if (blocked) {
      throw new CliError(
        EXIT.file,
        `${t.target?.id ?? t.skillsDir}: ${blocked} (${before.path})`,
        { agent: t.target?.id ?? null, skills_dir: t.skillsDir, status: before.status },
        { reason: 'output_exists', suggestion: refusalHint(before.status) },
      )
    }
  }
  const warnings: Warning[] = []
  const written: string[] = []
  const rows: Array<AgentRow & { action: 'written' | 'unchanged' }> = []
  let dirty = false
  for (const t of targets) {
    const label = t.target?.id ?? t.skillsDir
    let action: 'written' | 'unchanged' = 'unchanged'
    if (readInstallState(t.skillsDir, skill, ledger).status === 'installed') {
      warnings.push({
        code: 'already_up_to_date',
        message: `${label}: skill ${skill.version} already installed`,
      })
    } else {
      installSkill(t.skillsDir, skill, ledger, 'cli')
      dirty = true
      action = 'written'
      written.push(label)
    }
    rows.push({
      ...row(t.target, t.detected, readInstallState(t.skillsDir, skill, ledger)),
      action,
    })
  }

  const sweep = skillName === SKILL_NAME && currentSkillInstalled(ledger, ctx.env, home(ctx.env))
    ? sweepLegacySkillCopies(ledger, ctx.env, home(ctx.env))
    : { removed: [], kept: [] }
  for (const c of sweep.removed) {
    warnings.push({
      code: 'legacy_copy_removed',
      message: `${c.label}: removed the stale copy at ${c.path}`,
    })
  }
  for (const c of sweep.kept) {
    warnings.push({
      code: 'legacy_copy_kept',
      message: `${c.label}: the copy at ${c.path} was edited by hand; left in place`,
      suggestion: 'delete it yourself if the tool still reads it',
    })
  }
  if (dirty || sweep.removed.length) writeLedger(ctx.env, ledger)
  return {
    summary: written.length
      ? `installed skill ${skill.version} for ${written.join(', ')}`
      : `skill ${skill.version} already up to date`,
    ...(warnings.length ? { warnings } : {}),
    detail: { bundled_version: skill.version, agents: rows },
  }
}
function refusal(state: SkillInstallState, force: boolean, name: BundledSkillName): string | null {
  if (state.status === 'occupied') return `the ${name} folder there holds something else`
  if (force) return null
  if (state.status === 'newer')
    return `a newer skill ${state.installedVersion} is installed; not downgrading`
  if (state.status === 'modified') return 'the installed skill was edited by hand; not overwriting'
  if (state.status === 'foreign' && name === ACADEMIC_SKILL_NAME)
    return 'a separately installed academic skill is present'
  return null
}

function refusalHint(status: SkillInstallState['status']): string {
  if (status === 'occupied') return 'move that folder away, or install with --dir elsewhere'
  return 'repeat with --force to replace it'
}

function row(target: AgentTarget | null, detected: boolean, state: SkillInstallState): AgentRow {
  return {
    agent: target?.id ?? null,
    label: target?.label ?? state.path,
    detected,
    skills_dir: target?.skillsDir ?? dirname(dirname(state.path)),
    status: state.status,
    installed_version: state.installedVersion ?? null,
    up_to_date: state.status === 'installed' || state.status === 'newer',
  }
}

function home(env: NodeJS.ProcessEnv): string {
  return env.NEUPROSE_HOME || homedir()
}

function skillFile(name: BundledSkillName): string {
  const path = bundledSkillPath(name)
  if (!path)
    throw new CliError(EXIT.app, `the bundled skill (skills/${name}/SKILL.md) was not found`)
  return path
}

function bundled(name: BundledSkillName): BundledSkill {
  const skill = bundledSkillFrom(readFileSync(skillFile(name)))
  if (name === ACADEMIC_SKILL_NAME && skill.name !== name)
    throw new CliError(EXIT.app, 'The bundled academic Skill has invalid frontmatter.')
  return skill
}

function settingsPath(env: NodeJS.ProcessEnv): string {
  return join(neuproseUserDataDir(env), 'app-settings.json')
}

function readSettings(env: NodeJS.ProcessEnv): Record<string, unknown> {
  try {
    const raw: unknown = JSON.parse(readFileSync(settingsPath(env), 'utf8'))
    if (raw && typeof raw === 'object' && !Array.isArray(raw)) return raw as Record<string, unknown>
  } catch {}
  return {}
}

function readLedger(env: NodeJS.ProcessEnv): SkillLedger {
  return ledgerFromSettings(readSettings(env))
}

function writeLedger(env: NodeJS.ProcessEnv, ledger: SkillLedger): void {
  const path = settingsPath(env)
  const next = { ...readSettings(env), [LEDGER_KEY]: ledger }
  const tmp = `${path}.${process.pid}.tmp`
  mkdirSync(dirname(path), { recursive: true })
  try {
    writeFileSync(tmp, JSON.stringify(next, null, 2), { encoding: 'utf8', flag: 'wx' })
    renameSync(tmp, path)
  } catch (err) {
    try {
      unlinkSync(tmp)
    } catch {}
    throw err
  }
}
