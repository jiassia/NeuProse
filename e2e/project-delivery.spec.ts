import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import JSZip from 'jszip'
import { PDFDocument } from 'pdf-lib'
import { closeAndSaveVideo, launchShell } from './helpers'

test('folder selection creates a versioned local delivery and requests a fresh preview after an external edit', async ({}, info) => {
  test.setTimeout(150_000)
  const root = info.outputPath('工作区')
  await mkdir(join(root, '交付'), { recursive: true })
  await writeFile(join(root, '成果.md'), '# 已确认\r\n')
  await writeFile(join(root, '草稿.md'), '不在交付范围')
  const reference = await PDFDocument.create()
  reference.addPage()
  await writeFile(join(root, '原稿.pdf'), await reference.save())
  const session = await launchShell({ lang: 'zh', onboardingSeen: true, videoDir: 'project-delivery' })
  const page = session.page
  try {
    await session.app.evaluate(({ dialog }, folder) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [folder] })
    }, root)
    await page.getByTestId('open-project-folder').click()
    await page.getByRole('checkbox', { name: /成果\.md/ }).check()
    await page.getByRole('button', { name: '准备交付' }).click()
    const modal = page.getByRole('dialog', { name: '准备交付' })
    const save = modal.getByRole('button', { name: '创建交付包' })
    await expect(save).toBeEnabled()
    await expect(modal).not.toContainText('草稿.md')
    await modal.getByRole('textbox', { name: /交付包名称/ }).fill('交付/确认稿.zip')
    await modal.locator('summary').click()
    await modal.getByRole('textbox', { name: /每行填/ }).fill('原稿.pdf | 1')
    await modal.getByRole('button', { name: '重新检查' }).click()
    await expect(save).toBeEnabled()
    await writeFile(join(root, '成果.md'), '# 更新后的确认稿\r\n')
    await save.click()
    await expect(modal.locator('[role="alert"]')).toContainText('成果.md')
    await expect(readFile(join(root, '交付', '确认稿.zip'))).rejects.toMatchObject({ code: 'ENOENT' })
    await modal.getByRole('button', { name: '重新检查' }).click()
    await expect(save).toBeEnabled()
    await save.click()
    await expect(modal.getByRole('status')).toHaveText(join(root, '交付', '确认稿.zip'))
    await page.screenshot({ path: info.outputPath('交付完成.png') })
    const zip = await JSZip.loadAsync(await readFile(join(root, '交付', '确认稿.zip')), { checkCRC32: true })
    expect(Object.keys(zip.files).sort()).toEqual(['MANIFEST.json', '成果.md'])
    const manifest = JSON.parse(await zip.file('MANIFEST.json')!.async('string'))
    expect(manifest.references).toMatchObject([{ path: '原稿.pdf', page: 1, pages: 1 }])
    expect(await zip.file('成果.md')!.async('string')).toBe('# 更新后的确认稿\r\n')
  } finally { await closeAndSaveVideo(session, 'delivery') }
})
