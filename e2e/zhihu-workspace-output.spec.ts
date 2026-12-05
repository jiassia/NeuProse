import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import type { HomeApi } from '../apps/shell/src/shared/home-api'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

for (const mode of ['folder', 'unnamed'] as const)
  test(
    mode + ' writes the answer to the actual workspace and surfaces explicit save errors',
    async ({}, info) => {
      test.setTimeout(90000)
      const persistent = info.outputPath('persistent'),
        root = info.outputPath('folder'),
        nested = join(root, 'sources'),
        file = join(nested, 'draft.md')
      await Promise.all([
        mkdir(persistent, { recursive: true }),
        mkdir(nested, { recursive: true }),
      ])
      const text = '这是作者确认过的演示材料。'
      await writeFile(file, text)
      const app = await launchShell({
        lang: 'zh',
        userDataDir: info.outputPath('profile'),
        onboardingSeen: true,
        settings: { defaultSaveDir: persistent },
        videoDir: 'zhihu-location',
      })
      try {
        if (mode === 'folder') {
          await app.app.evaluate(({ dialog }, dir) => {
            dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [dir] })
          }, root)
          await app.page.getByTestId('open-project-folder').click()
          await expect(app.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText(
            'folder',
          )
          await app.page.evaluate(
            async (path) => (window.aiOffice as unknown as HomeApi).openPath(path),
            file,
          )
        } else await app.page.evaluate(() => (window.aiOffice as unknown as HomeApi).newMarkdown())
        const page = await waitForPageWithUrl(app.app, '://markdown/')
        if (mode === 'unnamed') {
          await page.locator('.tiptap').first().click()
          await page.keyboard.insertText(text)
        }
        await page.getByRole('button', { name: '知乎写作', exact: true }).click()
        const panel = page.getByTestId('zhihu-writing-panel')
        await panel.getByLabel('问题标题', { exact: true }).fill('演示：如何说明适用条件？')
        await panel
          .getByLabel('问题链接', { exact: true })
          .fill('https://www.zhihu.com/question/23456789')
        await panel.getByRole('button', { name: '选用此问题' }).click()
        await panel.getByRole('checkbox', { name: text, exact: true }).check()
        await app.app.evaluate(
          ({ dialog }, path) => {
            dialog.showSaveDialog = async () => ({ canceled: false, filePath: path })
          },
          info.outputPath('does-not-exist', 'answer.md'),
        )
        await panel.getByRole('button', { name: '选择保存位置', exact: true }).click()
        await expect(panel.getByRole('alert')).toBeVisible()
        expect(
          await page.evaluate(async () => (await window.zhihuWriting!.load()).output),
        ).toBeUndefined()
        await panel.getByRole('button', { name: '保存答稿', exact: true }).click()
        await expect(panel.getByRole('button', { name: '打开答稿', exact: true })).toBeVisible()
        const output = await page.evaluate(async () => (await window.zhihuWriting!.load()).output!)
        expect(dirname(output)).toBe(mode === 'folder' ? root : persistent)
        expect(await readFile(output, 'utf8')).toContain(text)
      } finally {
        await closeAndSaveVideo(app, 'zhihu-location-' + mode)
      }
    },
  )
