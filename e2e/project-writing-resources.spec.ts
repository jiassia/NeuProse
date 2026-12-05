import { expect, test } from '@playwright/test'
import { mkdir, readFile, rename, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

test('Markdown resource checks locate the source after moving the draft with its materials', async ({}, info) => {
  test.setTimeout(180_000)
  const draft = info.outputPath('before'), moved = info.outputPath('after'), profile = info.outputPath('profile')
  await mkdir(join(draft, 'assets'), { recursive: true })
  await mkdir(profile, { recursive: true })
  const text = '# Results\n\n[Appendix](assets/notes.txt) ![missing](lost.png)\n\n[external](https://example.invalid/notes)\n'
  await writeFile(join(draft, 'report.md'), text)
  await writeFile(join(draft, 'assets', 'notes.txt'), 'Appendix')
  let app: LaunchedApp | undefined
  const open = async (folder: string) => {
    app = await launchShell({ userDataDir: profile, openFile: join(folder, 'report.md'), lang: 'en',
      onboardingSeen: true, videoDir: 'markdown-resource-check' })
    const page = await waitForPageWithUrl(app.app, '://markdown/')
    const group = page.locator('[data-ribbon-group="view"]')
    await expect(group).toBeVisible()
    if (await group.getAttribute('data-collapsed') === 'true') await group.getByRole('button', { name: 'View & tools' }).click()
    await page.getByRole('button', { name: 'Check resources', exact: true }).click()
    const dialog = page.getByRole('dialog', { name: 'Check resources' })
    await expect(dialog).toContainText('Checked · 2')
    await expect(dialog).toContainText('Unchecked · https://example.invalid/notes')
    await dialog.getByRole('button', { name: 'Missing file · lost.png' }).click()
    const area = page.locator('.source-textarea')
    await expect(area).toBeVisible()
    await expect.poll(() => area.evaluate((node: HTMLTextAreaElement) => node.value.slice(node.selectionStart, node.selectionEnd))).toBe('![missing](lost.png)')
    return page
  }
  try {
    await open(draft)
    await closeAndSaveVideo(app!, 'resource-before-move')
    app = undefined
    await rename(draft, moved)
    const page = await open(moved)
    expect(await readFile(join(moved, 'report.md'), 'utf8')).toBe(text)
    await page.screenshot({ path: info.outputPath('资源定位.png') })
  } finally { if (app) await closeAndSaveVideo(app, 'resource-after-move') }
})
