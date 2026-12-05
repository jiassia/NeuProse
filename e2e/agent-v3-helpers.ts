import {
  _electron as electron,
  expect,
  type ElectronApplication,
  type Page,
} from '@playwright/test'
import { existsSync, readFileSync } from 'node:fs'
import { copyFile, mkdir, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { randomUUID } from 'node:crypto'
import { execFile } from 'node:child_process'
import { dirname, join, resolve, relative, isAbsolute } from 'node:path'
import type { LaunchedApp } from './helpers'
import type { AppProcessEvidence } from './agent-v3-process-ownership'
import type {
  AgentDocumentKind,
  AgentUiCommand,
  AgentUiReply,
  AgentRuntimeSnapshot,
} from '../packages/agent-runtime/src/ui-contracts'

export const ROOT = resolve(__dirname, '..')
export const SHELL = join(ROOT, 'apps/shell')
export const KINDS: AgentDocumentKind[] = ['docs', 'slides', 'sheets', 'markdown', 'pdf']
export const PACKAGED_EXECUTABLE = process.env.NEUPROSE_E2E_EXECUTABLE
export async function boundedAgentOperation<T>(
  operation: Promise<T>,
  label: string,
  timeoutMs = 30_000,
): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    return await Promise.race([
      operation,
      new Promise<never>((_, reject) => {
        timer = setTimeout(
          () => reject(new Error(`${label} did not finish within ${timeoutMs} ms`)),
          timeoutMs,
        )
      }),
    ])
  } finally {
    if (timer) clearTimeout(timer)
  }
}
export interface AgentNormalClose {
  appClosed: boolean
  launcherPid: number | undefined
  launcherExitCode: number | null
  launcherSignalCode: NodeJS.Signals | null
  forceTerminationUsed: false
  dialogSetupVerified?: boolean
  dialogSetupAttempts?: number
  dialogSetupFailureCode?: 'EVALUATE_PROMISE_GC' | 'DIALOG_SETUP_FAILED'
}

export async function closeAgentIsolated(launched: LaunchedApp): Promise<AgentNormalClose> {
  let dialogSetupVerified = false
  let dialogSetupAttempts = 0
  let dialogSetupFailureCode: AgentNormalClose['dialogSetupFailureCode']
  for (let attempt = 1; attempt <= 3; attempt++) {
    dialogSetupAttempts = attempt
    try {
      await boundedAgentOperation(
        launched.app.evaluate(({ dialog }) => {
          dialog.showMessageBox = (async () => ({
            response: 1,
            checkboxChecked: false,
          })) as typeof dialog.showMessageBox
          return { dialogSetupInstalled: true }
        }),
        'Owned fixture close-dialog setup',
        5_000,
      )
      dialogSetupVerified = true
      dialogSetupFailureCode = undefined
      break
    } catch (error) {
      const exactGc =
        error instanceof Error &&
        /^electronApplication\.evaluate: Resulting promise was garbage collected\.?$/.test(
          error.message,
        )
      dialogSetupFailureCode = exactGc ? 'EVALUATE_PROMISE_GC' : 'DIALOG_SETUP_FAILED'
      if (!exactGc || attempt === 3) break
      await new Promise((resolve) => setTimeout(resolve, 100))
    }
  }

  const child = launched.app.process()
  const exited =
    child.exitCode !== null || child.signalCode !== null
      ? Promise.resolve()
      : new Promise<void>((resolve) => child.once('exit', () => resolve()))
  await boundedAgentOperation(launched.app.close(), 'Owned application normal close')
  await boundedAgentOperation(exited, 'Owned application launcher exit', 5_000)
  const result: AgentNormalClose = {
    appClosed: true,
    launcherPid: child.pid,
    launcherExitCode: child.exitCode,
    launcherSignalCode: child.signalCode,
    forceTerminationUsed: false,
    dialogSetupVerified,
    dialogSetupAttempts,
    ...(dialogSetupFailureCode ? { dialogSetupFailureCode } : {}),
  }
  if (child.exitCode !== 0 || child.signalCode !== null)
    throw new Error(`Owned application did not exit normally: ${JSON.stringify(result)}`)
  return result
}
const isolatedLaunches = new WeakMap<
  ElectronApplication,
  { launchId: string; launchStartedAt: number; userData: string; mainPid?: number }
>()

export async function captureIsolatedProcessEvidence(
  app: ElectronApplication,
): Promise<AppProcessEvidence> {
  const launch = isolatedLaunches.get(app)
  if (!launch) throw new Error('This application has no captured isolated launch lifecycle')
  for (let attempt = 1; attempt <= 3; attempt++) {
    try {
      const observed = await app.evaluate(({ app: instance }) => {
        const metrics = instance.getAppMetrics().map((metric) => ({
          pid: metric.pid,
          creationTime: metric.creationTime,
          type: metric.type,
        }))
        return {
          userData: instance.getPath('userData'),
          mainPid: process.pid,
          metrics,
          capturedAt: Date.now(),
        }
      })
      const normalize = (path: string) =>
        process.platform === 'win32' ? resolve(path).toLowerCase() : resolve(path)
      if (
        normalize(observed.userData) !== normalize(launch.userData) ||
        (launch.mainPid !== undefined && observed.mainPid !== launch.mainPid)
      )
        throw new Error('The measured process does not match this isolated application lifecycle')
      launch.mainPid = observed.mainPid
      const child = app.process()
      return {
        ...observed,
        launchId: launch.launchId,
        launchStartedAt: launch.launchStartedAt,
        launcherPid: child.pid,
        launcherRunning: child.exitCode === null && child.signalCode === null,
      }
    } catch (error) {
      if (
        !(error instanceof Error) ||
        !error.message.includes('Resulting promise was garbage collected') ||
        attempt === 3
      )
        throw error
      await new Promise((resolve) => setTimeout(resolve, 100))
    }
  }
  throw new Error('Unable to capture this isolated application identity')
}
export type CliRunner = (
  argv: readonly string[],
  options: {
    cwd: string
    env: NodeJS.ProcessEnv
    io: { stdout(text: string): void; stderr(text: string): void }
  },
) => Promise<number>

export function agentCliRunner(isolationRoot: string): CliRunner {
  if (!PACKAGED_EXECUTABLE) {
    const require = createRequire(join(ROOT, 'packages/cli/package.json'))
    return (require(join(ROOT, 'packages/cli/dist/neuprose.cjs')) as { runCli: CliRunner }).runCli
  }
  const cli = join(dirname(PACKAGED_EXECUTABLE), 'resources/cli/neuprose.cjs')
  if (!existsSync(cli)) throw new Error('The selected package does not contain its CLI bundle')
  const executable = resolve(PACKAGED_EXECUTABLE)
  const windows = process.env.SystemRoot ?? 'C:\\Windows'
  return async (argv, options) => {
    await Promise.all(
      ['home', 'appdata', 'localappdata', 'tmp'].map((name) =>
        mkdir(join(isolationRoot, name), { recursive: true }),
      ),
    )
    return new Promise<number>((resolve, reject) => {
      execFile(
        executable,
        [cli, ...argv],
        {
          cwd: options.cwd,
          windowsHide: true,
          shell: false,
          timeout: 60_000,
          maxBuffer: 4 * 1024 * 1024,
          env: {
            SystemRoot: windows,
            WINDIR: windows,
            PATH: join(windows, 'System32'),
            HOME: join(isolationRoot, 'home'),
            USERPROFILE: join(isolationRoot, 'home'),
            APPDATA: join(isolationRoot, 'appdata'),
            LOCALAPPDATA: join(isolationRoot, 'localappdata'),
            TEMP: join(isolationRoot, 'tmp'),
            TMP: join(isolationRoot, 'tmp'),
            ...options.env,
            ELECTRON_RUN_AS_NODE: '1',
          },
        },
        (error, stdout, stderr) => {
          if (stdout) options.io.stdout(stdout)
          if (stderr) options.io.stderr(stderr)
          if (!error) resolve(0)
          else if (typeof error.code === 'number') resolve(error.code)
          else reject(error)
        },
      )
    })
  }
}

export interface IsolatedLaunchOptions {
  aiSettings?: unknown
  onDiagnostic?(event: { type: string; url?: string; message: string }): void
}

export function assertCurrentAgentBuild(): void {
  for (const kind of ['shell', ...KINDS]) {
    const entry = join(ROOT, `apps/${kind}/out/${kind === 'shell' ? 'main' : 'preload'}/index.js`)
    if (
      !existsSync(entry) ||
      !readFileSync(entry, 'utf8').includes('neuprose:runtime:invoke')
    ) {
      throw new Error(
        `Build the current ${kind} runtime bridge before running this acceptance smoke`,
      )
    }
  }
}

export async function launchIsolated(
  root: string,
  files: Record<AgentDocumentKind, string>,
  mcpPort: number,
  options: IsolatedLaunchOptions = {},
): Promise<LaunchedApp> {
  assertCurrentAgentBuild()
  const userDataDir = join(root, 'user-data')
  const home = join(root, 'home')
  for (const path of [
    userDataDir,
    home,
    join(home, 'Documents'),
    join(home, 'Desktop'),
    join(home, 'Downloads'),
    join(root, 'tmp'),
    join(home, 'AppData/Roaming'),
    join(home, 'AppData/Local'),
  ])
    await mkdir(path, { recursive: true })
  const settingsPath = join(userDataDir, 'app-settings.json')
  if (!existsSync(settingsPath))
    await writeFile(
      settingsPath,
      JSON.stringify({
        onboardingSeen: true,
        restoreLastSession: false,
        defaultSaveDir: join(root, 'files'),
        mcpEnabled: true,
        mcpPort,
        mcpBackground: false,
        mcpLogging: false,
      }),
    )

  if (options.aiSettings !== undefined)
    await writeFile(join(userDataDir, 'ai-settings.json'), JSON.stringify(options.aiSettings))
  else if (!existsSync(join(userDataDir, 'ai-settings.json')))
    await writeFile(join(userDataDir, 'ai-settings.json'), '{}')
  const env: Record<string, string> = {}
  for (const key of [
    'SystemRoot',
    'WINDIR',
    'COMSPEC',
    'PATHEXT',
    'DISPLAY',
    'WAYLAND_DISPLAY',
    'XAUTHORITY',
    'DBUS_SESSION_BUS_ADDRESS',
  ]) {
    if (process.env[key]) env[key] = process.env[key]!
  }
  Object.assign(env, {
    HOME: home,
    USERPROFILE: home,
    APPDATA: join(home, 'AppData/Roaming'),
    LOCALAPPDATA: join(home, 'AppData/Local'),
    TEMP: join(root, 'tmp'),
    TMP: join(root, 'tmp'),
    NEUPROSE_AUTH_DIR: join(home, '.neuprose'),
    NEUPROSE_USER_DATA: userDataDir,
    NEUPROSE_NO_SPARE_VIEW: '1',
    NEUPROSE_LANG: 'en',
    NEUPROSE_AUDIT_LOG: 'off',
    PATH:
      process.platform === 'win32'
        ? join(process.env.SystemRoot ?? 'C:\\Windows', 'System32')
        : '/usr/bin:/bin',
  })
  const require = createRequire(join(SHELL, 'package.json'))
  const executablePath = PACKAGED_EXECUTABLE
    ? resolve(PACKAGED_EXECUTABLE)
    : (require('electron') as string)
  if (PACKAGED_EXECUTABLE) {
    const scope = relative(join(ROOT, 'docs/agent-ppt-implementation/artifacts'), executablePath)
    if (scope.startsWith('..') || isAbsolute(scope) || !existsSync(executablePath))
      throw new Error(
        'Packaged smoke executable must be an existing artifact inside this task workspace',
      )
  }
  const args = [...(PACKAGED_EXECUTABLE ? [] : [SHELL]), ...KINDS.map((kind) => files[kind])]
  if (process.platform === 'linux') args.unshift('--no-sandbox', '--disable-gpu')
  const launchStartedAt = Date.now()
  const app = await electron.launch({ executablePath, args, env, timeout: 45_000 })
  isolatedLaunches.set(app, { launchId: randomUUID(), launchStartedAt, userData: userDataDir })
  if (options.onDiagnostic) {
    const attach = (page: Page) => {
      page.on('pageerror', (error) =>
        options.onDiagnostic!({ type: 'pageerror', url: page.url(), message: error.message }),
      )
      page.on('console', (entry) => {
        if (entry.type() === 'error' || entry.type() === 'warning')
          options.onDiagnostic!({ type: entry.type(), url: page.url(), message: entry.text() })
      })
    }
    app.on('window', attach)
    app.windows().forEach(attach)
    app
      .process()
      .stderr?.on('data', (chunk: Buffer) =>
        options.onDiagnostic!({ type: 'main-stderr', message: chunk.toString('utf8') }),
      )
  }
  try {
    let observed: { userData: string; isPackaged: boolean; mainPid: number } | undefined
    for (let attempt = 1; attempt <= 3; attempt++) {
      try {
        observed = await app.evaluate(({ app: instance }) => ({
          userData: instance.getPath('userData'),
          isPackaged: instance.isPackaged,
          mainPid: process.pid,
        }))
        break
      } catch (error) {
        if (
          !(error instanceof Error) ||
          !error.message.includes('Resulting promise was garbage collected') ||
          attempt === 3
        )
          throw error
        options.onDiagnostic?.({
          type: 'read-only-main-retry',
          message: `Startup profile read hit the exact CDP promise-GC error; retry ${attempt}/2 on the same application.`,
        })
        await new Promise((resolve) => setTimeout(resolve, 100))
      }
    }
    const normalizePath = (value: string) =>
      process.platform === 'win32' ? resolve(value).toLowerCase() : resolve(value)
    if (
      !observed ||
      normalizePath(observed.userData) !== normalizePath(userDataDir) ||
      observed.isPackaged !== Boolean(PACKAGED_EXECUTABLE)
    )
      throw new Error('The launched application did not honor the isolated profile or launch mode')
    isolatedLaunches.get(app)!.mainPid = observed.mainPid

    let shellPage: Page | undefined
    await expect
      .poll(
        async () => {
          for (const candidate of app.windows()) {
            if (
              await candidate
                .evaluate(() => {
                  const api = (window as unknown as { aiOfficeTabs?: { list?: unknown } })
                    .aiOfficeTabs
                  return typeof api?.list === 'function'
                })
                .catch(() => false)
            ) {
              shellPage = candidate
              return true
            }
          }
          return false
        },
        { timeout: 30_000, message: 'The isolated shell must expose its actual tab API' },
      )
      .toBe(true)
    return { app, page: shellPage!, userDataDir }
  } catch (error) {
    const urls = app.windows().map((page) => page.url())
    let closeCompleted = false
    let closeTimer: ReturnType<typeof setTimeout> | undefined
    try {
      await Promise.race([
        app
          .close()
          .then(() => {
            closeCompleted = true
          })
          .catch(() => {}),
        new Promise<void>((resolve) => {
          closeTimer = setTimeout(resolve, 5000)
        }),
      ])
    } finally {
      if (closeTimer) clearTimeout(closeTimer)
    }
    const failure = new Error(`Isolated shell readiness failed; pages=${JSON.stringify(urls)}`, {
      cause: error,
    })

    Object.defineProperties(failure, {
      ownedElectronApplication: { value: app, enumerable: false },
      ownedElectronCloseCompleted: { value: closeCompleted, enumerable: false },
    })
    throw failure
  }
}

export async function invoke(page: Page, command: AgentUiCommand): Promise<AgentUiReply> {
  return page.evaluate(async (input) => {
    if (!window.agentRuntime)
      throw new Error('The built preload has no document Agent runtime bridge')
    return window.agentRuntime.invoke(input)
  }, command)
}

export function snapshot(reply: AgentUiReply): AgentRuntimeSnapshot {
  if (!reply.ok) throw new Error(`${reply.error.code}: ${reply.error.message}`)
  if (!reply.snapshot) throw new Error('The runtime reply did not include the requested snapshot')
  return reply.snapshot
}

export async function editor(app: ElectronApplication, kind: AgentDocumentKind): Promise<Page> {
  let found: Page | undefined
  await expect
    .poll(
      async () => {
        for (const page of app.windows()) {
          const url = page.url() || (await page.evaluate(() => location.href).catch(() => ''))
          if (url.includes(`://${kind}/`)) {
            found = page
            return true
          }
        }
        return false
      },
      { timeout: 35_000 },
    )
    .toBe(true)
  return found!
}

export async function activate(shell: Page, kind: AgentDocumentKind): Promise<void> {
  await shell.evaluate(async (targetKind) => {
    const api = (
      window as unknown as {
        aiOfficeTabs: {
          list(): Promise<{ id: string; kind: string }[]>
          activate(id: string): Promise<void>
        }
      }
    ).aiOfficeTabs
    const tab = (await api.list()).find((item) => item.kind === targetKind)
    if (!tab) throw new Error(`No ${targetKind} tab exists`)
    await api.activate(tab.id)
  }, kind)
}

export function minimalPdf(): Buffer {
  const content = 'BT /F1 18 Tf 72 700 Td (Neuprose public smoke fixture) Tj ET'
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [4 0 R] /Count 1 >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> >> /Contents 5 0 R >>',
    `<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
  ]
  let body = '%PDF-1.4\n'
  const offsets = [0]
  for (const [index, value] of objects.entries()) {
    offsets.push(Buffer.byteLength(body))
    body += `${index + 1} 0 obj\n${value}\nendobj\n`
  }
  const start = Buffer.byteLength(body)
  body += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`
  for (const offset of offsets.slice(1)) body += `${String(offset).padStart(10, '0')} 00000 n \n`
  return Buffer.from(
    body + `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${start}\n%%EOF\n`,
  )
}

export async function fixtures(
  root: string,
  runCli: CliRunner,
): Promise<Record<AgentDocumentKind, string>> {
  const directory = join(root, 'files')
  await mkdir(directory, { recursive: true })
  const files = {
    docs: join(directory, 'agent-smoke-docs.docx'),
    slides: join(directory, 'agent-smoke-slides.pptx'),
    sheets: join(directory, 'agent-smoke-sheets.xlsx'),
    markdown: join(directory, 'agent-smoke-markdown.md'),
    pdf: join(directory, 'agent-smoke-pdf.pdf'),
  }
  await copyFile(
    join(ROOT, 'apps/docs/tests/pagination-corpus/docx/01-simple-english.docx'),
    files.docs,
  )
  await copyFile(
    join(ROOT, 'packages/pptx-engine/tests/fixtures/01_standard_business.pptx'),
    files.slides,
  )
  await writeFile(
    files.markdown,
    '# Public smoke fixture\r\n\r\nA source paragraph with emoji 😀.\r\n',
  )
  await writeFile(files.pdf, minimalPdf())
  const rows = join(directory, 'table.json')
  await writeFile(
    rows,
    JSON.stringify([
      ['Name', 'Value'],
      ['Alpha', 10],
      ['Beta', 20],
    ]),
  )
  const errors: string[] = []
  const result = await runCli(
    ['create', '--type', 'xlsx', '--from', rows, '--out', files.sheets, '--json'],
    {
      cwd: root,
      env: {
        NEUPROSE_USER_DATA: join(root, 'fixture-cli-userdata'),
        NEUPROSE_AUDIT_LOG: 'off',
        NEUPROSE_AUTH_DIR: join(root, 'home/.neuprose'),
      },
      io: {
        stdout() {},
        stderr(text) {
          errors.push(text)
        },
      },
    },
  )
  if (result !== 0)
    throw new Error(`Failed to create the public workbook fixture: ${errors.join('\n')}`)
  return files
}

export async function callCli(
  runCli: CliRunner,
  launched: LaunchedApp,
  argv: string[],
): Promise<Record<string, unknown>> {
  const output: string[] = []
  const code = await runCli([...argv, '--json'], {
    cwd: ROOT,
    env: { NEUPROSE_USER_DATA: launched.userDataDir, NEUPROSE_AUDIT_LOG: 'off' },
    io: {
      stdout(text) {
        output.push(text)
      },
      stderr() {},
    },
  })
  const result = JSON.parse(output.join('\n'))
  expect(code, JSON.stringify(result)).toBe(0)
  return result.detail
}

export function mcpValue(value: unknown): Record<string, unknown> {
  const result = value as { isError?: boolean; content?: { type: string; text?: string }[] }
  if (result.isError)
    throw new Error(result.content?.find((item) => item.type === 'text')?.text ?? 'MCP task failed')
  const text = result.content?.find((item) => item.type === 'text')?.text
  if (!text) throw new Error('MCP task reply contains no result')
  return JSON.parse(text)
}
