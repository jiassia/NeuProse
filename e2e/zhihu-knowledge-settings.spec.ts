import { expect, test } from '@playwright/test'
import { access, mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('uses the real system credential store and one Zhihu settings page across the shell and Markdown', async ({}, info) => {
  test.setTimeout(120_000)
  const profile = info.outputPath('profile'), folder = info.outputPath('zhihu-settings')
  const secret = 'fixture-desktop-zhihu-settings-secret'
  await mkdir(folder, { recursive: true })
  const source = join(folder, 'notes.md')
  await writeFile(source, '# Local manuscript\n\nThe project can be edited with Zhihu disabled.\n')
  const launched = await launchShell({ lang: 'en', userDataDir: profile, onboardingSeen: true, videoDir: 'zhihu-knowledge-settings' })
  const credentialPath = join(profile, 'zhihu-service', 'settings.v1.json')
  try {
    const { app, page } = launched
    await page.getByRole('button', { name: 'Settings', exact: true }).click()
    await page.getByRole('button', { name: 'External Knowledge', exact: true }).click()
    await expect(page.locator('.set-pane-title')).toHaveText('External Knowledge')
    const serviceSwitch = page.getByRole('switch', { name: 'Enable Zhihu' })
    await expect(serviceSwitch).toHaveAttribute('aria-checked', 'false')
    const input = page.getByLabel('Access Secret', { exact: true })
    await expect(input).toHaveAttribute('type', 'password')
    await input.fill(secret)
    await serviceSwitch.click()
    await page.getByRole('button', { name: 'Save', exact: true }).click()
    await expect(input).toHaveValue('')
    await expect(serviceSwitch).toHaveAttribute('aria-checked', 'true')
    const saved = await page.evaluate(() => window.zhihuKnowledgeSettings?.status())
    expect(saved).toMatchObject({ configured: true, enabled: true, connection: 'unverified' })
    expect(JSON.stringify(saved)).not.toContain(secret)
    if (process.platform === 'win32') {
      expect(saved?.storage).toBe('system')
      const record = await readFile(credentialPath, 'utf8')
      expect(record).not.toContain(secret)
      expect(JSON.parse(record)).toMatchObject({ version: 1, enabled: true, ciphertext: expect.any(String) })
    }
    await page.screenshot({ path: info.outputPath('知乎凭证与状态.png') })
    await serviceSwitch.click()
    await expect(serviceSwitch).toHaveAttribute('aria-checked', 'false')
    if (saved?.storage === 'system') {
      await expect.poll(async () => JSON.parse(await readFile(credentialPath, 'utf8')).enabled).toBe(false)
    }
    await page.locator('.set-close').click()
    await app.evaluate(({ dialog }, path) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] })
    }, folder)
    await page.getByTestId('open-project-folder').click()
    await page.locator('.recent-list .recent-name').filter({ hasText: 'notes.md' }).click()
    const editor = await waitForPageWithUrl(app, '://markdown/')
    expect(await editor.evaluate(() => typeof window.zhihuKnowledgeSettings)).toBe('undefined')
    await expect.poll(() => editor.evaluate(() => window.zhihuKnowledge?.status())).toMatchObject({ enabled: false, configured: true })
    expect(await editor.evaluate(() => window.zhihuKnowledge?.search('only when enabled'))).toMatchObject({ ok: false, error: { code: 'disabled' } })
    expect(await editor.evaluate(() => window.zhihuKnowledge?.openSettings())).toBe(true)
    await expect.poll(async () => {
      for (const candidate of app.windows())
        if (await candidate.locator('.set-pane-title').filter({ hasText: 'External Knowledge' }).isVisible().catch(() => false)) return candidate.url()
      return ''
    }).not.toBe('')
    const overlays = await Promise.all(app.windows().map(async candidate => ({
      candidate, visible: await candidate.locator('.set-pane-title').filter({ hasText: 'External Knowledge' }).isVisible().catch(() => false),
    })))
    const overlay = overlays.find(item => item.visible)?.candidate
    expect(overlay).toBeDefined()
    await overlay!.getByRole('button', { name: 'Delete', exact: true }).click()
    await overlay!.getByRole('alertdialog').getByRole('button', { name: 'Delete', exact: true }).click()
    await expect.poll(() => editor.evaluate(() => window.zhihuKnowledge?.status())).toMatchObject({ enabled: false, configured: false })
    await expect(access(credentialPath)).rejects.toMatchObject({ code: 'ENOENT' })
    expect(await editor.evaluate(() => window.zhihuKnowledge?.search('only when configured'))).toMatchObject({ ok: false, error: { code: 'notConfigured' } })
  } finally {
    await closeAndSaveVideo(launched, 'zhihu-knowledge-settings')
  }
})
