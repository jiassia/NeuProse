import { _electron as electron, type ElectronApplication, type Page } from '@playwright/test'
import { mkdir, mkdtemp, writeFile } from 'node:fs/promises'
import { existsSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import { createServer } from 'node:net'

export const SHELL_DIR = resolve(__dirname, '../apps/shell')
export const ARTIFACTS_DIR = resolve(__dirname, 'artifacts')

const SHELL_MAIN = join(SHELL_DIR, 'out/main/index.js')

interface LaunchOptions {

  userDataDir?: string

  lang?: string

  onboardingSeen?: boolean

  settings?: Record<string, unknown>

  videoDir: string

  openFile?: string

  env?: Record<string, string>
}

export interface LaunchedApp {
  app: ElectronApplication
  page: Page
  userDataDir: string
}

export async function launchShell(options: LaunchOptions): Promise<LaunchedApp> {
  const packagedExecutable = process.env.NEUPROSE_E2E_PACKAGED_EXE
  if (!packagedExecutable && !existsSync(SHELL_MAIN)) {
    throw new Error(`Missing build output at ${SHELL_MAIN} — run \`npm run build:all\` first`)
  }
  const userDataDir = options.userDataDir ?? (await mkdtemp(join(tmpdir(), 'neuprose-e2e-')))
  if (options.userDataDir) await mkdir(userDataDir, { recursive: true })
  if (options.onboardingSeen || options.settings) {
    await writeFile(
      join(userDataDir, 'app-settings.json'),
      JSON.stringify({
        ...(options.onboardingSeen ? { onboardingSeen: true } : {}),
        ...options.settings,
      }),
    )
  }
  const require = createRequire(join(SHELL_DIR, 'package.json'))
  const executablePath = packagedExecutable ?? require('electron') as string

  const { ELECTRON_RUN_AS_NODE: _electronRunAsNode, ...hostEnv } = process.env

  const args: string[] = []
  if (process.platform === 'linux') args.push('--no-sandbox', '--disable-gpu')
  if (!packagedExecutable) args.push(SHELL_DIR)
  if (options.openFile) args.push(options.openFile)
  const app = await electron.launch({
    executablePath,
    args,
    env: {
      ...hostEnv,
      NEUPROSE_USER_DATA: userDataDir,
      NEUPROSE_NO_SPARE_VIEW: '1',
      // Suppresses the first-run tour; onboarding specs pass NEUPROSE_E2E_ONBOARDING=1 to see it.
      NEUPROSE_E2E: '1',
      NEUPROSE_LANG: options.lang ?? 'en',
      ...(options.env ?? {}),
      ...(process.platform === 'linux' ? { ELECTRON_DISABLE_SANDBOX: '1' } : {}),
    },

    recordVideo:
      process.platform === 'linux' || process.env.NEUPROSE_E2E_NO_VIDEO === '1'
        ? undefined
        : {
            dir: join(ARTIFACTS_DIR, options.videoDir),
            size: { width: 1280, height: 800 },
          },
  })
  try {
    const page = await waitForDocumentReady(app)
    return { app, page, userDataDir }
  } catch (error) {
    await app.close().catch(() => app.process().kill())
    throw error
  }
}

async function waitForDocumentReady(
  app: ElectronApplication,
  timeoutMs = 30_000,
): Promise<Page> {
  const deadline = Date.now() + timeoutMs
  while (Date.now() < deadline) {
    const page = app.windows().find((candidate) => {
      const url = candidate.url()
      return url.startsWith('file:') || /^https?:/.test(url)
    })
    if (page) {
      await page.waitForLoadState('domcontentloaded', { timeout: Math.max(1, deadline - Date.now()) })
      return page
    }
    await new Promise((resolve) => setTimeout(resolve, 100))
  }

  const diag = await app
    .evaluate(({ app: electronApp, BrowserWindow }) => ({
      processes: electronApp.getAppMetrics().map((m) => m.type),
      contents: BrowserWindow.getAllWindows().map((w) => w.webContents.getURL()),
    }))
    .catch((e) => String(e))
  throw new Error(`Shell window never loaded (diag: ${JSON.stringify(diag)})`)
}

export async function closeAndSaveVideo(
  launched: LaunchedApp,
  name: string,
  closeTimeoutMs = 20_000,
): Promise<string | undefined> {
  const video = launched.page.video()
  const child = launched.app.process()
  const killTimer = setTimeout(() => {

    if (child.exitCode === null && child.signalCode === null) child.kill('SIGKILL')
  }, closeTimeoutMs)
  try {
    await launched.app
      .evaluate(({ dialog }) => {
        dialog.showMessageBox = (async () => ({
          response: 1,
          checkboxChecked: false,
        })) as typeof dialog.showMessageBox
      })
      .catch(() => {})
    await launched.app.close()
  } finally {
    clearTimeout(killTimer)
  }
  if (!video) return undefined
  const target = join(ARTIFACTS_DIR, 'videos', `${name}.webm`)
  try {
    await video.saveAs(target)
    return target
  } catch {
    return undefined
  }
}

export function screenshotPath(name: string): string {
  return join(ARTIFACTS_DIR, 'screenshots', `${name}.png`)
}

export async function waitForPageWithUrl(
  app: ElectronApplication,
  urlPart: string,
  timeoutMs = 30_000,
): Promise<Page> {
  const deadline = Date.now() + timeoutMs
  for (;;) {
    for (const candidate of app.windows()) {
      if (candidate.url().includes(urlPart)) return candidate

      const href = await candidate.evaluate(() => window.location.href).catch(() => '')
      if (href.includes(urlPart)) return candidate
    }
    const remaining = deadline - Date.now()
    if (remaining <= 0) throw new Error(`No window with URL containing "${urlPart}"`)
    await app.waitForEvent('window', { timeout: Math.min(remaining, 1_000) }).catch(() => {})
  }
}

export async function freeMcpPort(): Promise<number> {
  for (let attempt = 0; attempt < 50; attempt++) {
    const port = 20000 + Math.floor(Math.random() * 12000)
    const free = await new Promise<boolean>((resolve) => {
      const server = createServer()
      server.once('error', () => resolve(false))
      server.listen(port, '127.0.0.1', () => server.close(() => resolve(true)))
    })
    if (free) return port
  }
  throw new Error('no free port found below the ephemeral range')
}

export async function handleOptionalTexSetup(page: Page): Promise<void> {
  const prompt = page.getByRole('dialog', { name: 'Configure TeX Live' })
  await page.addLocatorHandler(prompt, () => prompt.getByRole('button', { name: 'Later' }).click())
}

export async function selectFirstSheetCell(page: Page): Promise<void> {
  await page.locator('[data-u-comp="defined-name"] input').waitFor({ state: 'visible' })
  const point = await page.waitForFunction(() => {
    const bounds = [...document.querySelectorAll('#univer-container canvas')].map(canvas => canvas.getBoundingClientRect())
      .filter(rect => rect.width > 180 && rect.height > 100).sort((a, b) => b.width * b.height - a.width * a.height)[0]
    return bounds ? { x: bounds.left + 89, y: bounds.top + 36 } : null
  })
  const cell = await point.jsonValue()
  await page.mouse.click(cell!.x, cell!.y)
  await page.waitForFunction(() => document.querySelector<HTMLInputElement>('[data-u-comp="defined-name"] input')?.value === 'A1')
}
