import { statSync } from 'node:fs'
import { copyFile, mkdir, writeFile } from 'node:fs/promises'
import {
  basename,
  delimiter,
  dirname,
  isAbsolute,
  join,
  normalize,
  relative,
  resolve,
  sep,
} from 'node:path'
import { parseArgs, type ParsedArgs } from '@neuprose/cli/args'
import type { CliRunRequest, CliRunResult, CliStagedFile } from '@neuprose/agent-core'
import type { CliRunner } from './mcp/cli-runner'

export const HOME_CLI_COMMANDS: readonly string[] = [
  'info',
  'convert',
  'create',
  'slides',
  'sheet',
  'docs',
  'merge',
  'pdf',
  'render',
  'guide',
  'search',
  'image',
  'media',
  'capabilities',
]

const MAX_ARGS = 32
const MAX_ARG_CHARS = 1000
const MAX_FILES = 64
const MAX_FILE_CHARS = 4_000_000
const MAX_STD_CHARS = 64_000
const SESSION_ID = /^[A-Za-z0-9][A-Za-z0-9_-]{0,63}$/

export class HomeCliError extends Error {}

export function validateHomeCliArgs(raw: unknown, longArgHint = 'stage it as a file'): string[] {
  if (!Array.isArray(raw) || raw.length === 0) {
    throw new HomeCliError('args must be a non-empty array of strings')
  }
  if (raw.length > MAX_ARGS) throw new HomeCliError(`at most ${MAX_ARGS} arguments`)
  const args: string[] = []
  for (const item of raw) {
    if (typeof item !== 'string' || item.trim() === '') {
      throw new HomeCliError('every argument must be a non-empty string')
    }
    if (item.length > MAX_ARG_CHARS) {
      throw new HomeCliError(
        `an argument is longer than ${MAX_ARG_CHARS} characters; ${longArgHint}`,
      )
    }

    if (item === '--json') continue
    args.push(item)
  }
  const command = args[0]
  if (command === undefined) throw new HomeCliError('args must name a command')
  if (command !== '--help' && !HOME_CLI_COMMANDS.includes(command)) {
    throw new HomeCliError(
      `"${command}" is not available here; commands: ${HOME_CLI_COMMANDS.join(', ')}`,
    )
  }
  if (args.includes('--force')) {
    throw new HomeCliError('--force is not allowed: choose a file name that does not exist yet')
  }
  return args
}

const BOOLEAN_FLAGS = new Set([
  'dry-run',
  'track',
  'best-effort',
  'stop-on-error',
  'help',
  'force',
  'json',
])

export function inPlaceTarget(args: readonly string[]): string | null {
  const sub = args[1]
  if (sub !== 'apply' && sub !== 'replace') return null
  let parsed: ParsedArgs
  try {
    parsed = parseArgs(args.slice(2), BOOLEAN_FLAGS)
  } catch (err) {
    throw new HomeCliError(err instanceof Error ? err.message : String(err))
  }
  if (parsed.flags.out !== undefined || parsed.flags.help !== undefined) return null
  const target = parsed.positionals[0]
  if (target === undefined) {
    throw new HomeCliError(`${args[0]} ${sub} needs the file to edit as an argument`)
  }
  return target
}

function isInside(root: string, path: string): boolean {
  const rel = relative(resolve(root), resolve(path))
  return rel === '' || (!rel.startsWith('..') && !isAbsolute(rel))
}

export function validateSessionId(raw: unknown): string {
  if (typeof raw !== 'string' || !SESSION_ID.test(raw)) throw new HomeCliError('bad session id')
  return raw
}

export function stagedPath(workDir: string, name: string): string {
  if (isAbsolute(name) || /^[A-Za-z]:/.test(name)) {
    throw new HomeCliError(`staged file names are relative to the work directory: ${name}`)
  }
  const rel = normalize(name.replace(/\\/g, '/'))
  if (rel === '.' || rel.split(sep).includes('..')) {
    throw new HomeCliError(`staged file name escapes the work directory: ${name}`)
  }
  return join(workDir, rel)
}

export function validateStagedFiles(raw: unknown): CliStagedFile[] {
  if (raw === undefined || raw === null) return []
  if (!Array.isArray(raw)) throw new HomeCliError('files must be an array')
  if (raw.length > MAX_FILES) throw new HomeCliError(`at most ${MAX_FILES} files per call`)
  const out: CliStagedFile[] = []
  for (const item of raw) {
    const { name, content } = (item && typeof item === 'object' ? item : {}) as Record<
      string,
      unknown
    >
    if (typeof name !== 'string' || !name.trim() || typeof content !== 'string') {
      throw new HomeCliError('every file needs a string name and string content')
    }
    if (content.length > MAX_FILE_CHARS) throw new HomeCliError(`${name} is too large to stage`)
    out.push({ name, content })
  }
  return out
}

export interface HomeCliDeps {
  runner: () => CliRunner

  workRoot: () => string

  outDir: () => string

  sourcePaths: () => readonly string[]
  recordRecent: (path: string) => void
}

export interface HomeCliRunRequest extends CliRunRequest {

  sources?: string[]
}

export function validateSources(raw: unknown): string[] {
  if (!Array.isArray(raw)) return []
  const out: string[] = []
  for (const item of raw) {
    if (typeof item !== 'string' || !isAbsolute(item)) continue
    try {
      if (statSync(item).isFile()) out.push(item)
    } catch {

    }
  }
  return out
}

export interface HomeCliContext {
  workDir: string
  outDir: string
}

export function homeCliContext(deps: HomeCliDeps, sessionId: string): HomeCliContext {
  return { workDir: join(deps.workRoot(), validateSessionId(sessionId)), outDir: deps.outDir() }
}

export function allowedRootsFor(ctx: HomeCliContext, sourcePaths: readonly string[]): string {
  const roots = new Set<string>([resolve(ctx.workDir), resolve(ctx.outDir)])
  for (const path of sourcePaths) roots.add(resolve(dirname(path)))
  return [...roots].join(delimiter)
}

function clip(text: string): string {
  return text.length > MAX_STD_CHARS
    ? `${text.slice(0, MAX_STD_CHARS)}\n…(+${text.length - MAX_STD_CHARS} chars)`
    : text
}

export async function runHomeCli(
  deps: HomeCliDeps,
  sessionId: string,
  request: HomeCliRunRequest,
): Promise<CliRunResult> {
  const ctx = homeCliContext(deps, sessionId)
  const args = validateHomeCliArgs(request.args)
  const files = validateStagedFiles(request.files)
  await mkdir(ctx.workDir, { recursive: true })
  for (const file of files) {
    const path = stagedPath(ctx.workDir, file.name)
    await mkdir(dirname(path), { recursive: true })
    await writeFile(path, file.content, 'utf8')
  }
  const inPlace = inPlaceTarget(args)
  if (inPlace) {
    const target = resolve(ctx.workDir, inPlace)
    if (!isInside(ctx.outDir, target)) {
      throw new HomeCliError(
        `${args[0]} ${args[1]} rewrites ${inPlace} in place; that is only allowed inside the output directory — add --out <path under the output directory>`,
      )
    }
    const backupDir = join(ctx.workDir, '.backup')
    await mkdir(backupDir, { recursive: true })
    await copyFile(target, join(backupDir, `${Date.now()}-${basename(target)}`)).catch(() => {
      throw new HomeCliError(`${inPlace} does not exist`)
    })
  }
  const outcome = await deps.runner().run(args, {
    cwd: ctx.workDir,
    env: {
      NEUPROSE_ALLOWED_ROOTS: allowedRootsFor(ctx, [
        ...deps.sourcePaths(),
        ...validateSources(request.sources),
      ]),
    },
    timeoutMs: 300_000,
  })
  const out = outcome.json?.status === 'ok' ? outcome.json.output_path : undefined
  if (out && resolve(dirname(out)) === resolve(ctx.outDir)) deps.recordRecent(out)
  return {
    ok: outcome.ok,
    code: outcome.code,
    json: outcome.json,
    stdout: clip(outcome.stdout),
    stderr: clip(outcome.stderr),
  }
}
