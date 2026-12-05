import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('previews conversion from the file menu, rejects a stale source and reopens the converted Word document', async ({}, info) => {
  const root = info.outputPath('原稿')
  await mkdir(root, { recursive: true })
  const original = '# 表达式\n\n计算 $x^2$ 的结果。\n'
  const src = join(root, '报告.md'), target = join(root, '报告.docx')
  await writeFile(src, original)
  const session = await launchShell({ userDataDir: info.outputPath('profile'), lang: 'zh', onboardingSeen: true, videoDir: 'format-copy' })
  const page = session.page
  try {
    await session.app.evaluate(({ dialog }, p) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [p] }) }, root)
    await page.getByTestId('open-project-folder').click()
    await page.getByText('报告.md', { exact: true }).first().click({ button: 'right' })
    await page.getByRole('menuitem', { name: '继续在另一格式编辑' }).click()
    const modal = page.getByRole('dialog', { name: '继续在另一格式编辑' })
    await expect(modal.getByRole('textbox')).toHaveValue('报告.docx')
    const preview = modal.getByRole('button', { name: '预览转换' })
    await preview.click()
    await expect(modal.getByRole('status')).toContainText('Math · 1 → 1')
    await writeFile(src, original + '\n用户补写。\n')
    await modal.getByRole('button', { name: '创建副本' }).click()
    await expect(modal.getByRole('alert')).toContainText('源稿已改动')
    await expect(readFile(target)).rejects.toThrow()
    await preview.click()
    await modal.getByRole('button', { name: '创建副本' }).click()
    await modal.getByRole('button', { name: '打开', exact: true }).click()
    const word = await waitForPageWithUrl(session.app, '://docs/')
    await expect(word.locator('.tiptap').first()).toContainText('格式迁移核对')
    const xml = await (await JSZip.loadAsync(await readFile(target))).file('word/document.xml')!.async('string')
    expect(xml).toContain('用户补写。')
    expect(await readFile(src, 'utf8')).toBe(original + '\n用户补写。\n')
  } finally { await closeAndSaveVideo(session, 'converted') }
})
