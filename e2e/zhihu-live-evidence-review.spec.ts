import { copyFile, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Document, Packer, Paragraph } from 'docx'
import { PDFDocument } from 'pdf-lib'
import { expect, test } from '@playwright/test'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

test('Word reviews a synthetic author paragraph with an actual model and retains the cited PDF page in its answer', async () => {
  const info = test.info()
  const config = process.env.NEUPROSE_STYLE_TEST_SETTINGS
  test.skip(!config, 'Requires an explicitly selected test model')
  test.setTimeout(220_000)
  const profile = await mkdtemp(join(tmpdir(), 'neu-zhihu-author-'))
  const path = info.outputPath('答主原稿.docx'), material = info.outputPath('外部小组记录.pdf')
  const paragraph = '外部小组在本市观察了设备。是否适用于外地，需要进一步核对。'
  const title = '这项设备观察覆盖什么范围？'
  const pdf = await PDFDocument.create()
  pdf.addPage().drawText('Other page: 86 devices in a different study.')
  pdf.addPage().drawText('Independent team B observed 17 devices in this city for four days.')
  const paper = await pdf.save()
  await writeFile(material, paper)
  const bytes = await Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph(paragraph)] }] }))
  await writeFile(path, bytes)
  let app: LaunchedApp | undefined
  try {
    await copyFile(config!, join(profile, 'ai-settings.json'))
    app = await launchShell({ userDataDir: profile, openFile: path, lang: 'zh', onboardingSeen: true, videoDir: 'zhihu-real-review' })
    await app.app.evaluate(({ dialog }, file) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [file] }) }, material)
    const editor = await waitForPageWithUrl(app.app, '://docs/')
    await editor.getByRole('button', { name: '知乎写作', exact: true }).click()
    const panel = editor.getByTestId('zhihu-writing-panel')
    await panel.getByLabel('问题标题', { exact: true }).fill(title)
    await panel.getByLabel('问题链接', { exact: true }).fill('https://www.zhihu.com/question/23456789')
    await panel.getByRole('button', { name: '选用此问题' }).click()
    await panel.getByLabel('页码、行号或工作表范围').fill('2')
    await panel.getByRole('button', { name: '加入本地材料' }).click()
    await panel.getByRole('checkbox', { name: '外部小组记录.pdf' }).check()
    const source = panel.locator('article').filter({ hasText: '外部小组记录.pdf' })
    await expect(source).toContainText('17 devices')
    await expect(source).not.toContainText('86 devices')
    await panel.getByRole('combobox').first().selectOption(paragraph)
    await panel.getByLabel('作者证据或适用条件').fill('请说明外部小组的数据和适用范围。作者仅整理资料，未亲自测试。')
    await panel.getByRole('button', { name: '请写作模型审阅' }).click()
    const field = panel.getByLabel('修改后的段落')
    await expect(field).toHaveValue(/17|十七/, { timeout: 100_000 })
    const revision = await field.inputValue()
    await writeFile(info.outputPath('review.txt'), revision)
    expect(revision).not.toMatch(/86|八十六|我亲(?:测|自测试)|据知乎网友一致/)
    expect(revision).toMatch(/外部|独立|小组|团队/)
    await panel.getByRole('button', { name: '保存为待审修订' }).click()
    const card = panel.getByTestId('zhihu-review').first()
    await expect(card).toContainText('模型判断')
    expect(await readFile(path)).toEqual(bytes)
    await card.getByRole('button', { name: '接受', exact: true }).click()
    await panel.getByRole('checkbox', { name: revision, exact: true }).check()
    await panel.getByRole('button', { name: '保存答稿', exact: true }).click()
    await panel.getByRole('button', { name: '打开答稿', exact: true }).click()
    const session = app
    await expect(async () => {
      for (const page of session.app.windows()) {
        if (!page.url().includes('://docs/')) continue
        const ctx = await page.evaluate(() => window.zhihuWriting?.load())
        if (!ctx?.mirror) continue
        expect(ctx.task.question?.title).toBe(title)
        expect(ctx.task.sources.some(s => s.title === '外部小组记录.pdf' && s.excerpt.includes('17 devices'))).toBe(true)
        return
      }
      throw new Error('Waiting for generated answer document')
    }).toPass({ timeout: 40_000 })
    expect(await readFile(material)).toEqual(Buffer.from(paper))
  } finally {
    try { if (app) await closeAndSaveVideo(app, 'zhihu-real-evidence') }
    finally { await rm(profile, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 }) }
  }
})
