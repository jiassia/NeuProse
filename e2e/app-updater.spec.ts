import { expect, test, type Page } from '@playwright/test'
import { createHash, randomBytes } from 'node:crypto'
import { createServer, type Server, type ServerResponse } from 'node:http'
import { mkdir, readFile, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell, type LaunchedApp } from './helpers'

/**
 * Update dialog, Settings → About and the Home pill against a real electron-updater talking to a
 * local generic feed. The dev build honours NEUPROSE_UPDATE_FEED_URL because helpers.launchShell sets
 * NEUPROSE_E2E=1. The "installer" is random bytes with a matching sha512, so the download completes
 * but an unpackaged run never installs it.
 */

const SHOTS = join(process.env.TEMP ?? process.env.TMPDIR ?? '.', 'np-updater')
const INSTALLER = 'Neuprose-Setup-1.0.1.exe'
const PAYLOAD = randomBytes(3 * 1024 * 1024)
const SHA512 = createHash('sha512').update(PAYLOAD).digest('base64')
const NOTES = [
  '## 新功能',
  '',
  '- **自动更新**：发现新版本时提示更新，增量下载后重启即可安装',
  '- 设置 → 关于 中可查看更新状态，并手动「检查更新」',
  '',
  '## 改进',
  '',
  '- 首页打开最近文件更快',
  '- 最近文件列表加载更稳定',
  '',
  '## 修复',
  '',
  '- 修复深色模式下 PDF 批注颜色偏暗的问题',
  '- 修复部分 `.docx` 页眉在导出时丢失的问题',
  '',
  '完整更新日志：[v1.0.0...v1.0.1](https://github.com/jiassia/NeuProse/compare/v1.0.0...v1.0.1)',
]

type FeedMode = 'error' | 'current' | 'update'
const fixture = {
  feed: 'update' as FeedMode,
  installerStatus: 200,
  holdFeed: false,
  feedWaiters: [] as Array<() => void>,
  holdDownload: false,
  downloadWaiters: [] as Array<() => void>,
  requests: [] as string[],
}

function latestYml(version: string): string {
  return [
    `version: ${version}`,
    'files:',
    `  - url: ${INSTALLER}`,
    `    sha512: ${SHA512}`,
    `    size: ${PAYLOAD.length}`,
    `path: ${INSTALLER}`,
    `sha512: ${SHA512}`,
    `releaseDate: '2026-12-08T08:00:00.000Z'`,
    'releaseNotes: |',
    ...NOTES.map((line) => `  ${line}`),
    '',
  ].join('\n')
}

const wait = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

async function sendInstaller(res: ServerResponse) {
  res.writeHead(200, { 'Content-Type': 'application/octet-stream', 'Content-Length': PAYLOAD.length })
  const chunk = 64 * 1024
  const pauseAt = Math.floor(PAYLOAD.length * 0.42)
  for (let offset = 0; offset < PAYLOAD.length; offset += chunk) {
    if (res.destroyed) return
    if (fixture.holdDownload && offset >= pauseAt) {
      await new Promise<void>((resolve) => fixture.downloadWaiters.push(resolve))
      if (res.destroyed) return
    }
    res.write(PAYLOAD.subarray(offset, Math.min(PAYLOAD.length, offset + chunk)))
    await wait(70)
  }
  res.end()
}

let server: Server
let feedUrl = ''

test.beforeAll(async () => {
  await mkdir(SHOTS, { recursive: true })
  server = createServer((req, res) => {
    const path = new URL(req.url ?? '/', 'http://127.0.0.1').pathname
    fixture.requests.push(path)
    if (path === '/latest.yml') {
      const respond = () => {
        if (fixture.feed === 'error') {
          res.writeHead(503, { 'Content-Type': 'text/plain' })
          res.end('feed unavailable')
          return
        }
        res.writeHead(200, { 'Content-Type': 'text/yaml; charset=utf-8' })
        res.end(latestYml(fixture.feed === 'update' ? '1.0.1' : '1.0.0'))
      }
      if (fixture.holdFeed) fixture.feedWaiters.push(respond)
      else respond()
      return
    }
    if (path === `/${INSTALLER}`) {
      if (fixture.installerStatus !== 200) {
        res.writeHead(fixture.installerStatus)
        res.end()
        return
      }
      void sendInstaller(res)
      return
    }
    res.writeHead(404)
    res.end()
  })
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
  const address = server.address()
  if (!address || typeof address === 'string') throw new Error('no port')
  feedUrl = `http://127.0.0.1:${address.port}/`
})

test.beforeEach(async () => {
  // electron-updater reuses a verified download from its cache; every test starts without one.
  const cache = process.env.LOCALAPPDATA
  if (cache) await rm(join(cache, 'neuprose-test-updater'), { recursive: true, force: true })
})

test.afterAll(async () => {
  for (const release of fixture.downloadWaiters.splice(0)) release()
  await new Promise<void>((resolve) => server.close(() => resolve()))
  const cache = process.env.LOCALAPPDATA
  if (cache) await rm(join(cache, 'neuprose-test-updater'), { recursive: true, force: true })
})

async function setTheme(page: Page, theme: 'light' | 'dark') {
  await page.evaluate((value) => window.aiOffice.setTheme(value), theme)
  await expect(page.locator('html')).toHaveAttribute('data-theme', theme)
}

async function sizeWindow(launched: LaunchedApp) {
  await launched.app.evaluate(({ BrowserWindow }) => {
    const win = BrowserWindow.getAllWindows().find((candidate) => !candidate.isDestroyed())
    win?.setContentSize(1440, 900)
    win?.center()
  })
  await launched.page.waitForTimeout(400)
}

async function shotBoth(page: Page, name: string) {
  for (const theme of ['light', 'dark'] as const) {
    await setTheme(page, theme)
    await page.waitForTimeout(500)
    await page.screenshot({ path: join(SHOTS, `${name}-${theme}.png`) })
  }
  await setTheme(page, 'light')
}

const savedSettings = async (launched: LaunchedApp) =>
  JSON.parse(await readFile(join(launched.userDataDir, 'app-settings.json'), 'utf8')) as Record<string, unknown>

const dialog = (page: Page) => page.getByTestId('update-dialog')
const status = (page: Page) => page.getByTestId('updater-status')

async function openAbout(page: Page) {
  await page.locator('[data-tour="settings"]').click()
  await page.locator('.set-nav-item', { hasText: '关于' }).click()
  await expect(status(page)).toBeVisible()
}

async function closeSettings(page: Page) {
  await page.locator('.set-close').click()
  await expect(page.locator('.set-dialog')).toHaveCount(0)
}

const launch = (
  profile: string,
  env: Record<string, string> = {},
  extra: { onboardingSeen?: boolean; settings?: Record<string, unknown> } = {},
) =>
  launchShell({
    lang: 'zh',
    userDataDir: profile,
    onboardingSeen: extra.onboardingSeen ?? true,
    videoDir: 'app-updater',
    // launchShell rewrites app-settings.json; a relaunch passes the saved settings back in.
    settings: { theme: 'light', restoreLastSession: false, ...extra.settings },
    env: { NEUPROSE_UPDATE_FEED_URL: feedUrl, NEUPROSE_UPDATE_CHECK_DELAY_MS: '1500', ...env },
  })

test.describe.configure({ mode: 'serial' })

test('the automatic check prompts; the dialog downloads, backgrounds, cancels and gets ready', async ({}, info) => {
  test.setTimeout(240_000)
  fixture.feed = 'update'
  fixture.installerStatus = 200
  const launched = await launch(info.outputPath('profile'))
  const { page } = launched
  try {
    await sizeWindow(launched)
    // Offer.
    await expect(dialog(page)).toBeVisible({ timeout: 20_000 })
    await expect(dialog(page)).toHaveAttribute('data-phase', 'offer')
    await expect(page.getByRole('dialog', { name: '发现新版本 v1.0.1' })).toBeVisible()
    await expect(page.getByTestId('update-title')).toHaveText('发现新版本 v1.0.1')
    await expect(page.getByTestId('update-subtitle')).toHaveText(/^当前版本 v\d+\.\d+\.\d+ · 发布于 2026年12月8日$/)
    const notes = page.getByTestId('update-notes')
    await expect(notes.locator('.ai-md-h').first()).toHaveText('新功能')
    await expect(notes.locator('li')).toHaveCount(6)
    await expect(notes.locator('strong').first()).toHaveText('自动更新')
    await expect(notes.locator('a')).toHaveText('v1.0.0...v1.0.1')
    await expect(page.getByTestId('update-now')).toBeFocused()
    // Focus stays trapped inside the dialog.
    for (let i = 0; i < 8; i++) await page.keyboard.press('Tab')
    expect(await page.evaluate(() => !!document.activeElement?.closest('[data-testid="update-dialog"]'))).toBe(true)
    await page.getByTestId('update-now').focus()
    await shotBoth(page, 'dialog-available')

    // The automatic-check checkbox persists.
    const autoCheck = dialog(page).getByRole('checkbox', { name: '自动检查更新' })
    await expect(autoCheck).toHaveAttribute('aria-checked', 'true')
    await autoCheck.click()
    await expect(autoCheck).toHaveAttribute('aria-checked', 'false')
    await expect.poll(async () => (await savedSettings(launched)).updateAutoCheck).toBe(false)
    await autoCheck.click()
    await expect.poll(async () => (await savedSettings(launched)).updateAutoCheck).toBe(true)

    // Esc = remind me later.
    await page.keyboard.press('Escape')
    await expect(dialog(page)).toHaveCount(0)
    await expect.poll(async () => typeof (await savedSettings(launched)).updateRemindAfter).toBe('number')

    // Settings → About offers "view", which reopens the dialog above Settings.
    await openAbout(page)
    await expect(status(page)).toHaveAttribute('data-state', 'available')
    await expect(status(page)).toHaveText('发现新版本 v1.0.1')
    await shotBoth(page, 'about-available')
    await page.getByTestId('updater-view').click()
    await expect(dialog(page)).toBeVisible()

    // Download, paused part-way so the progress state stays on screen.
    fixture.holdDownload = true
    await page.getByTestId('update-now').click()
    await expect(dialog(page)).toHaveAttribute('data-phase', 'downloading')
    await expect
      .poll(async () => Number(await dialog(page).getByRole('progressbar').getAttribute('aria-valuenow')), { timeout: 30_000 })
      .toBeGreaterThan(20)
    await expect(page.getByTestId('update-progress-meta')).toHaveText(/^\d[\d.]* [KM]B \/ 3\.0 MB · .+\/s$/)
    await expect(page.getByTestId('update-background')).toBeFocused()
    await shotBoth(page, 'dialog-downloading')

    // Background: the dialog closes, Settings and the Home pill keep showing progress.
    await page.getByTestId('update-background').click()
    await expect(dialog(page)).toHaveCount(0)
    await expect(page.locator('.set-dialog')).toBeVisible()
    await expect(status(page)).toHaveAttribute('data-state', 'downloading')
    await expect(status(page)).toContainText('正在下载 v1.0.1 · ')
    await shotBoth(page, 'about-downloading')
    await closeSettings(page)
    const pill = page.getByTestId('home-update-pill')
    await expect(pill).toHaveAttribute('data-state', 'downloading')
    await shotBoth(page, 'home-downloading')

    // Cancel from the dialog returns to the offer.
    await pill.click()
    await expect(dialog(page)).toHaveAttribute('data-phase', 'downloading')
    await page.getByTestId('update-cancel').click()
    await expect(dialog(page)).toHaveAttribute('data-phase', 'offer')
    await expect(pill).toHaveCount(0)

    // Download again to the end → ready.
    fixture.holdDownload = false
    for (const release of fixture.downloadWaiters.splice(0)) release()
    await page.getByTestId('update-now').click()
    await expect(dialog(page)).toHaveAttribute('data-phase', 'ready', { timeout: 60_000 })
    await expect(page.getByTestId('update-title')).toHaveText('更新已就绪')
    await expect(page.getByTestId('update-restart')).toHaveText('立即重启并安装')
    await expect(page.getByTestId('update-install-later')).toHaveText('下次启动时安装')
    await expect(page.getByTestId('update-percent')).toHaveText('100%')
    await shotBoth(page, 'dialog-downloaded')
    await page.getByTestId('update-install-later').click()
    await expect(dialog(page)).toHaveCount(0)
    await expect(pill).toHaveAttribute('data-state', 'downloaded')
    await expect(pill).toHaveText('v1.0.1 已就绪 · 重启更新')
    await shotBoth(page, 'home-ready-pill')
    await pill.click()
    await expect(dialog(page)).toHaveAttribute('data-phase', 'ready')
    await page.keyboard.press('Escape')
    await expect(dialog(page)).toHaveCount(0)

    await openAbout(page)
    await expect(status(page)).toHaveAttribute('data-state', 'downloaded')
    await expect(status(page)).toHaveText('v1.0.1 已就绪')
    await expect(page.getByTestId('updater-restart')).toHaveText('重启')
    await shotBoth(page, 'about-downloaded')

    const log = await readFile(join(launched.userDataDir, 'logs', 'updater.log'), 'utf8')
    expect(log).toContain('update available: 1.0.1 (auto check)')
    expect(log).toContain('download cancelled: 1.0.1')
    expect(log).toContain('update downloaded: 1.0.1')
    expect(log).not.toMatch(/gh[pousr]_|authorization:/i)
  } finally {
    fixture.holdDownload = false
    for (const release of fixture.downloadWaiters.splice(0)) release()
    await closeAndSaveVideo(launched, 'app-updater')
  }
})

test('download and check failures show inline alerts with retry', async ({}, info) => {
  test.setTimeout(180_000)
  fixture.feed = 'update'
  fixture.installerStatus = 500
  const launched = await launch(info.outputPath('profile'))
  const { page } = launched
  try {
    await sizeWindow(launched)
    await expect(dialog(page)).toBeVisible({ timeout: 20_000 })
    await page.getByTestId('update-now').click()
    const alert = page.getByTestId('update-error')
    await expect(alert).toBeVisible({ timeout: 30_000 })
    await expect(alert).toContainText('下载更新失败')
    await expect(page.getByTestId('update-retry')).toHaveText('重试')
    await expect(page.getByTestId('update-open-page')).toHaveText('前往下载页')
    await shotBoth(page, 'dialog-error')
    // Retry succeeds once the server recovers.
    fixture.installerStatus = 200
    await page.getByTestId('update-retry').click()
    await expect(dialog(page)).toHaveAttribute('data-phase', 'downloading')
    await expect(dialog(page)).toHaveAttribute('data-phase', 'ready', { timeout: 60_000 })
    await page.getByTestId('update-install-later').click()
    await expect(dialog(page)).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'app-updater')
  }

  // Settings: checking → failed → retry → up to date.
  fixture.feed = 'error'
  const second = await launch(info.outputPath('profile-2'), { NEUPROSE_UPDATE_CHECK_DELAY_MS: '600000' })
  try {
    await sizeWindow(second)
    const p = second.page
    await openAbout(p)
    await expect(status(p)).toHaveAttribute('data-state', 'idle')
    await expect(status(p)).toHaveText('尚未检查更新')
    await shotBoth(p, 'about-idle')
    fixture.holdFeed = true
    await p.getByTestId('updater-check').click()
    await expect(status(p)).toHaveAttribute('data-state', 'checking')
    await expect(status(p)).toHaveText('正在检查更新…')
    await shotBoth(p, 'about-checking')
    fixture.holdFeed = false
    for (const respond of fixture.feedWaiters.splice(0)) respond()
    await expect(status(p)).toHaveAttribute('data-state', 'error')
    await expect(status(p)).toHaveText('检查更新失败')
    await expect(p.getByTestId('updater-retry')).toHaveText('重试')
    await expect(p.getByTestId('update-dialog')).toHaveCount(0)
    await shotBoth(p, 'about-error')
    fixture.feed = 'current'
    await p.getByTestId('updater-retry').click()
    await expect(status(p)).toHaveAttribute('data-state', 'not-available')
    await expect(status(p)).toHaveText('已是最新版本')
    await expect(p.getByTestId('updater-detail')).toContainText('上次检查')
    await shotBoth(p, 'about-up-to-date')
    // A manual check that finds an update always opens the dialog.
    fixture.feed = 'update'
    await p.getByTestId('updater-check').click()
    await expect(dialog(p)).toBeVisible()
  } finally {
    fixture.holdFeed = false
    for (const respond of fixture.feedWaiters.splice(0)) respond()
    await closeAndSaveVideo(second, 'app-updater')
  }
})

test('the prompt waits for the first-run tour, and a skipped version stays quiet', async ({}, info) => {
  test.setTimeout(180_000)
  fixture.feed = 'update'
  fixture.installerStatus = 200
  const profile = info.outputPath('profile')
  const first = await launch(profile, { NEUPROSE_E2E_ONBOARDING: '1', NEUPROSE_UPDATE_CHECK_DELAY_MS: '0' }, { onboardingSeen: false })
  try {
    const { page } = first
    await expect(page.getByTestId('onboarding-welcome')).toBeVisible({ timeout: 20_000 })
    // The check has long finished; the dialog is still deferred behind the tour.
    await expect.poll(async () => (await readFile(join(profile, 'logs', 'updater.log'), 'utf8').catch(() => '')).includes('update available: 1.0.1'), { timeout: 20_000 }).toBe(true)
    await page.waitForTimeout(800)
    await expect(dialog(page)).toHaveCount(0)
    await page.getByTestId('onboarding-skip').click()
    await expect(page.getByTestId('onboarding-tour')).toHaveCount(0)
    await expect(dialog(page)).toBeVisible()
    await page.getByTestId('update-skip').click()
    await expect(dialog(page)).toHaveCount(0)
    await expect.poll(async () => (await savedSettings(first)).updateSkippedVersion).toBe('1.0.1')
  } finally {
    await closeAndSaveVideo(first, 'app-updater')
  }

  // Relaunch: the automatic check finds 1.0.1 again but does not prompt.
  await writeFile(join(profile, 'logs', 'updater.log'), '')
  const saved = JSON.parse(await readFile(join(profile, 'app-settings.json'), 'utf8')) as Record<string, unknown>
  const second = await launch(profile, { NEUPROSE_UPDATE_CHECK_DELAY_MS: '0' }, { settings: saved })
  try {
    const { page } = second
    await expect.poll(async () => await readFile(join(profile, 'logs', 'updater.log'), 'utf8'), { timeout: 20_000 }).toContain('not prompting: 1.0.1 was skipped')
    await page.waitForTimeout(1000)
    await expect(dialog(page)).toHaveCount(0)
    await openAbout(page)
    await expect(status(page)).toHaveText('发现新版本 v1.0.1')
    await expect(page.getByTestId('updater-detail')).toHaveText('你已跳过此版本，仍可手动更新')
  } finally {
    await closeAndSaveVideo(second, 'app-updater')
  }
})
