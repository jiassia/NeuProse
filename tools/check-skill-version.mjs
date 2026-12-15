import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { basename, dirname, join, resolve } from 'node:path'
import { spawnSync } from 'node:child_process'

const args = process.argv.slice(2)
let baseRef = process.env.FORMAT_BASE_REF || ''
if (args[0] === '--base') {
  args.shift()
  baseRef = args.shift() || ''
}
if (/^0+$/.test(baseRef)) baseRef = ''
if (args.length > 0) {
  console.error(`Unexpected argument: ${args[0]}`)
  process.exit(2)
}

const SKILL_ROOTS = ['skills', 'packages/cli/skills']
const SKILL_FILE = /^(?:packages\/cli\/)?skills\/.+\/SKILL\.md$/

function git(commandArgs, { allowFailure = false } = {}) {
  const result = spawnSync('git', commandArgs, {
    encoding: 'utf8',
    stdio: ['ignore', 'pipe', allowFailure ? 'pipe' : 'inherit'],
  })
  if (result.status !== 0 && !allowFailure) process.exit(result.status ?? 1)
  return result
}

const top = git(['rev-parse', '--show-toplevel'], { allowFailure: true })
const inGitRepo = top.status === 0
const repoRoot = inGitRepo ? top.stdout.trim() : resolve(import.meta.dirname, '..')
if (!baseRef) baseRef = 'HEAD'

function collectSkillFiles(dir, prefix, out) {
  if (!existsSync(dir)) return
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    if (entry.name === 'node_modules' || entry.name === 'locales') continue
    const full = join(dir, entry.name)
    const rel = `${prefix}/${entry.name}`
    if (entry.isDirectory()) collectSkillFiles(full, rel, out)
    else if (entry.name === 'SKILL.md' && SKILL_FILE.test(rel)) out.push(rel)
  }
}

const changed = inGitRepo
  ? [
      ...git(['diff', '--name-only', '--diff-filter=AMR', baseRef]).stdout.split('\n'),

      ...git(['ls-files', '--others', '--exclude-standard', ...SKILL_ROOTS]).stdout.split('\n'),
    ].filter((f) => SKILL_FILE.test(f))
  : (() => {

      const out = []
      for (const root of SKILL_ROOTS) collectSkillFiles(join(repoRoot, root), root, out)
      return out.sort()
    })()

export function parseSkill(text) {
  const m = /^---\r?\n([\s\S]*?)\r?\n---\r?\n?([\s\S]*)$/.exec(text)
  if (!m) return { name: null, version: null, body: text.trim() }
  const front = m[1]
  const name = /^name:\s*(\S+)\s*$/m.exec(front)?.[1] ?? null
  const version = /^\s+version:\s*['"]?(\d+\.\d+\.\d+)['"]?\s*$/m.exec(front)?.[1] ?? null
  return { name, version, body: m[2].trim() }
}

export function compareSemver(a, b) {
  const pa = a.split('.').map(Number)
  const pb = b.split('.').map(Number)
  for (let i = 0; i < 3; i++) if (pa[i] !== pb[i]) return pa[i] - pb[i]
  return 0
}

const problems = []
for (const file of changed) {
  const head = parseSkill(readFileSync(join(repoRoot, file), 'utf8'))
  const dir = basename(dirname(file))
  if (!head.name) problems.push(`${file}: frontmatter needs a name`)
  else if (head.name !== dir)
    problems.push(`${file}: name "${head.name}" must match its directory "${dir}"`)
  if (!head.version) {
    problems.push(`${file}: frontmatter needs metadata.version (x.y.z)`)
    continue
  }
  const base = git(['show', `${baseRef}:${file}`], { allowFailure: true })
  if (base.status !== 0) continue
  const prev = parseSkill(base.stdout)
  if (!prev.version) continue
  const cmp = compareSemver(head.version, prev.version)
  if (cmp < 0)
    problems.push(`${file}: metadata.version went backwards (${prev.version} -> ${head.version})`)
  else if (cmp === 0 && head.body !== prev.body)
    problems.push(`${file}: body changed but metadata.version is still ${prev.version}; bump it`)
}

if (problems.length) {
  console.error('Skill version check failed:')
  for (const p of problems) console.error(`  ${p}`)
  process.exit(1)
}
console.log(`Skill version check passed (${changed.length} file(s) checked).`)
