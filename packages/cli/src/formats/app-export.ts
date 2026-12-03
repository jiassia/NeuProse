import { spawn as nodeSpawn, type ChildProcess } from 'node:child_process'
import { existsSync } from 'node:fs'
import { appLaunch } from '../resources'
import { CliError, EXIT } from '../result'

export type AppExportTarget = 'pdf' | 'docx' | 'html'

export interface AppExportOptions {
  env?: NodeJS.ProcessEnv
  log?: (message: string) => void
  timeoutMs?: number

  killGraceMs?: number

  spawn?: typeof nodeSpawn
}

export interface AppExportResult {
  outputPath: string
  summary: string
}

const DEFAULT_TIMEOUT_MS = 180_000
const STDIO_DRAIN_MS = 500

export async function exportViaApp(
  input: string,
  target: AppExportTarget,
  outputPath: string,
  opts: AppExportOptions = {},
): Promise<AppExportResult> {
  const env = opts.env ?? process.env
  const launch = appLaunch(env)
  if (!launch) {
    throw new CliError(EXIT.app, 'Neuprose app not found (needed for this conversion)', {
      hint: 'install Neuprose, or set NEUPROSE_APP_BIN to its executable',
    })
  }
  const args = [
    ...launch.args,
    '--headless-export',
    input,
    '--to',
    target,
    '--out',
    outputPath,
    '--json',
  ]
  const childEnv = { ...env }
  delete childEnv.ELECTRON_RUN_AS_NODE
  opts.log?.(`starting Neuprose for ${target} export`)
  const spawn = opts.spawn ?? nodeSpawn
  const child = spawn(launch.command, args, { env: childEnv, stdio: ['ignore', 'pipe', 'pipe'] })
  const { code, signal, stdout, stderr, timedOut } = await waitFor(
    child,
    opts.timeoutMs ?? DEFAULT_TIMEOUT_MS,
    opts.killGraceMs ?? 2000,
  )
  const envelope = parseEnvelope(stdout)

  if (envelope?.status === 'ok' && existsSync(outputPath)) {
    if (timedOut) opts.log?.('export finished but Neuprose had to be terminated on quit')
    else if (code !== 0)
      opts.log?.(`export finished but Neuprose ${describeExit(code, signal)} while quitting`)
    return { outputPath, summary: envelope.summary ?? `exported to ${outputPath}` }
  }
  if (timedOut) {
    throw new CliError(
      EXIT.conversion,
      `Neuprose did not finish the export within ${Math.round((opts.timeoutMs ?? DEFAULT_TIMEOUT_MS) / 1000)}s`,
      {
        app: launch.command,
      },
    )
  }
  const tail = stderr.trim().split('\n').filter(Boolean).slice(-3).join(' ')
  if (!envelope && (signal || code === null)) {
    throw new CliError(
      EXIT.app,
      `Neuprose ${describeExit(code, signal)} while exporting ${input}${tail ? `: ${tail}` : ''}`,
      { app: launch.command, exit_code: code, signal },
      {
        reason: 'app_crashed',
        suggestion:
          'retry once; if it crashes again, report it with the document and the crash log (macOS: ~/Library/Logs/DiagnosticReports)',
      },
    )
  }
  const message =
    envelope?.error ??
    envelope?.summary ??
    (tail ||
      (code === 0
        ? 'Neuprose exited without writing the file; this Neuprose version may not support --headless-export'
        : `Neuprose exited with code ${code}`))
  throw new CliError(exitCodeFor(code), message, {
    app: launch.command,
    exit_code: code,
  })
}

function describeExit(code: number | null, signal: NodeJS.Signals | null): string {
  return signal ? `crashed (${signal})` : `exited with code ${code}`
}

function exitCodeFor(
  code: number | null,
): typeof EXIT.file | typeof EXIT.conversion | typeof EXIT.app {
  if (code === 2) return EXIT.file
  if (code === 3 || code === 1) return EXIT.conversion
  return EXIT.app
}

export interface HeadlessEnvelope {
  status: 'ok' | 'error'
  summary?: string
  output_path?: string
  error?: string
}

export function parseEnvelope(stdout: string): HeadlessEnvelope | null {
  const lines = stdout
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean)
  for (let i = lines.length - 1; i >= 0; i--) {
    const line = lines[i]!
    if (!line.startsWith('{')) continue
    try {
      const parsed = JSON.parse(line) as HeadlessEnvelope
      if (parsed && (parsed.status === 'ok' || parsed.status === 'error')) return parsed
    } catch {}
  }
  return null
}

function waitFor(
  child: ChildProcess,
  timeoutMs: number,
  killGraceMs: number,
): Promise<{
  code: number | null
  signal: NodeJS.Signals | null
  stdout: string
  stderr: string
  timedOut: boolean
}> {
  return new Promise((resolve) => {
    let stdout = ''
    let stderr = ''
    let settled = false
    let timedOut = false
    child.stdout?.on('data', (d) => (stdout += String(d)))
    child.stderr?.on('data', (d) => (stderr += String(d)))
    const finish = (code: number | null, signal: NodeJS.Signals | null = null) => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      child.stdout?.destroy()
      child.stderr?.destroy()
      resolve({ code, signal, stdout, stderr, timedOut })
    }

    const timer = setTimeout(() => {
      timedOut = true
      child.kill('SIGTERM')
      setTimeout(() => {
        if (settled) return
        child.kill('SIGKILL')
        setTimeout(() => finish(null), 1000)
      }, killGraceMs)
    }, timeoutMs)
    child.once('error', (err) => {
      stderr += `\n${err.message}`
      finish(null)
    })
    child.once('close', (code, signal) => finish(code, signal))

    child.once('exit', (code, signal) => setTimeout(() => finish(code, signal), STDIO_DRAIN_MS))
  })
}
