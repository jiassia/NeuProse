import { spawn } from 'node:child_process'

export interface CliJsonOk {
  status: 'ok'
  command: string
  summary: string
  output_path?: string
  detail?: Record<string, unknown>
}

export interface CliJsonError {
  status: 'error'
  command: string | null
  code: number
  message: string
  detail?: Record<string, unknown>
}

export interface CliRunOutcome {
  ok: boolean

  code: number
  json?: CliJsonOk | CliJsonError
  stdout: string
  stderr: string
}

export interface CliRunOptions {

  input?: string

  timeoutMs?: number

  cwd?: string

  env?: NodeJS.ProcessEnv
}

export interface CliRunner {

  run(args: string[], options?: CliRunOptions): Promise<CliRunOutcome>
}

export interface CliRunnerPaths {

  executable: string

  entry: string

  env?: NodeJS.ProcessEnv
}

function parseJson(stdout: string): CliJsonOk | CliJsonError | undefined {
  const text = stdout.trim()
  if (!text) return undefined

  const lastLine = text.split('\n').filter(Boolean).at(-1) ?? text
  try {
    const parsed = JSON.parse(lastLine) as CliJsonOk | CliJsonError
    return parsed && typeof parsed === 'object' && 'status' in parsed ? parsed : undefined
  } catch {
    return undefined
  }
}

export const MAX_CLI_OUTPUT_BYTES = 64 * 1024 * 1024

export function createCliRunner(paths: CliRunnerPaths): CliRunner {
  return {
    run(args, options = {}) {

      const timeoutMs = Number.isFinite(options.timeoutMs)
        ? Math.min(Math.max(1000, Math.floor(options.timeoutMs as number)), 600_000)
        : 120_000
      return new Promise<CliRunOutcome>((resolve) => {
        const child = spawn(paths.executable, [paths.entry, ...args, '--json'], {
          env: { ...process.env, ELECTRON_RUN_AS_NODE: '1', ...paths.env, ...options.env },
          ...(options.cwd ? { cwd: options.cwd } : {}),
          windowsHide: true,
        })
        let stdout = ''
        let stderr = ''
        let settled = false
        let truncated = false
        const finish = (outcome: CliRunOutcome): void => {
          if (settled) return
          settled = true
          clearTimeout(timer)
          resolve(outcome)
        }

        const onChunk = (chunk: Buffer, stream: 'out' | 'err'): void => {
          if (stream === 'out') stdout += chunk.toString()
          else stderr += chunk.toString()
          if (stdout.length + stderr.length > MAX_CLI_OUTPUT_BYTES && !truncated) {
            truncated = true
            child.kill()
            stdout = stdout.slice(0, MAX_CLI_OUTPUT_BYTES)
            stderr = `${stderr.slice(0, 1000)}\n…output truncated past ${MAX_CLI_OUTPUT_BYTES} bytes`
            finish({ ok: false, code: -1, stdout, stderr })
          }
        }
        const timer = setTimeout(() => {
          child.kill()
          finish({ ok: false, code: -1, stdout, stderr: `${stderr}\nneuprose timed out` })
        }, timeoutMs)
        child.stdout?.on('data', (chunk: Buffer) => onChunk(chunk, 'out'))
        child.stderr?.on('data', (chunk: Buffer) => onChunk(chunk, 'err'))
        child.on('error', (err) => {
          finish({ ok: false, code: -1, stdout, stderr: `${stderr}\n${String(err)}` })
        })
        child.on('close', (code) => {
          const json = parseJson(stdout)
          finish({
            ok: code === 0 && json?.status === 'ok',
            code: code ?? -1,
            json,
            stdout,
            stderr,
          })
        })
        if (options.input !== undefined) child.stdin?.end(options.input)
        else child.stdin?.end()
      })
    },
  }
}

export function cliErrorMessage(outcome: CliRunOutcome): string {
  if (outcome.json && outcome.json.status === 'error') return outcome.json.message
  const detail = outcome.stderr.trim() || outcome.stdout.trim()
  return detail ? `neuprose failed: ${detail}` : `neuprose exited with code ${outcome.code}`
}
