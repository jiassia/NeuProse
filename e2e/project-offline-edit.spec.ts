import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('offline workspace can open, edit, save and cold reopen a local text file', async ({}, info) => {
  test.setTimeout(150_000)
  const folder = info.outputPath('offline'), profile = info.outputPath('profile')
  await mkdir(folder, { recursive: true })
  await mkdir(profile, { recursive: true })
  const file = join(folder, 'notes.txt')
  await writeFile(file, '\uFEFFFirst\r\nSecond')
  const launch = () => launchShell({ lang: 'en', onboardingSeen: true, userDataDir: profile,
    settings: { restoreLastSession: false }, videoDir: 'project-offline-edit' })
  let launched = await launch()
  try {
    for (const editing of [true, false]) {
      const { app, page } = launched
      const network = page.context()
      await network.setOffline(true)
      await expect(page.locator('.tab-offline-status')).toHaveText('Offline')
      await app.evaluate(({ dialog }, path) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] }) }, folder)
      await page.getByTestId('open-project-folder').click()
      await page.locator('.recent-list .recent-name').filter({ hasText: 'notes.txt' }).click()
      const editor = await waitForPageWithUrl(app, '://markdown/')
      const content = editor.locator('.source-editor .cm-content')
      await expect(content).toContainText(editing ? 'Second' : 'Second offline edit')
      if (editing) {
        await content.click()
        await editor.keyboard.press('ControlOrMeta+End')
        await editor.keyboard.type(' offline edit')
        await editor.keyboard.press('ControlOrMeta+s')
        await expect.poll(() => readFile(file, 'utf8')).toBe('\uFEFFFirst\r\nSecond offline edit')
        await closeAndSaveVideo(launched, 'offline-save')
        launched = await launch()
      } else {
        await network.setOffline(false)
        await expect(page.locator('.tab-offline-status')).toHaveCount(0)
        expect(await readFile(file, 'utf8')).toBe('\uFEFFFirst\r\nSecond offline edit')
      }
    }
  } finally { await closeAndSaveVideo(launched, 'offline-reopened') }
})
