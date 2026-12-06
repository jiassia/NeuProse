import { test, expect } from '@playwright/test'
import { copyFile, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Document, Packer, Paragraph } from 'docx'
import { parseDocx } from '@neuprose/docx-engine'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

const sourceProfile = process.env.NEUPROSE_ZHIHU_TEST_PROFILE

for (const kind of ['docs', 'markdown'] as const) {
  test(`real Zhihu question selection and answer pagination in a directly opened ${kind} file`, async () => {
    const info = test.info()
    test.skip(!sourceProfile, 'Requires an explicitly provided profile with a configured Zhihu account')
    test.setTimeout(120_000)
    const temp = await mkdtemp(join(tmpdir(), 'neu-zhihu-read-')), profile = join(temp, 'profile')
    let app: LaunchedApp | undefined
    try {
      await mkdir(join(profile, 'zhihu-service'), { recursive: true })
      await copyFile(join(sourceProfile!, 'zhihu-service/settings.v1.json'), join(profile, 'zhihu-service/settings.v1.json'))
      await copyFile(join(sourceProfile!, 'Local State'), join(profile, 'Local State'))
      const file = join(temp, kind === 'docs' ? '服务验收.docx' : '服务验收.md')
      const paragraph = '这份读书笔记记录了本周的阅读。'
      const revision = '这份读书笔记按阅读顺序整理。'
      const untouched = '另外一段保留原样。'
      if (kind === 'docs') await writeFile(file, await Packer.toBuffer(new Document({
        sections: [{ children: [new Paragraph(paragraph), new Paragraph(untouched)] }],
      })))
      else await writeFile(file, '# 服务验证\n\n' + paragraph + '\n\n' + untouched + '\n\n```ts\nconst value = 20\n```\n')
      const original = await readFile(file)
      app = await launchShell({ lang: 'zh', onboardingSeen: true, openFile: file, userDataDir: profile, videoDir: 'zhihu-live-reading' })
      const page = await waitForPageWithUrl(app.app, '://' + kind + '/')
      await page.getByRole('button', { name: '知乎写作', exact: true }).click()
      const panel = page.getByTestId('zhihu-writing-panel')
      await panel.getByLabel('发送给知乎的关键词').fill('读书笔记')
      await panel.getByRole('button', { name: '搜索知乎', exact: true }).click()
      const first = panel.locator('article').filter({ has: page.getByRole('button', { name: '目标问题', exact: true }) }).first()
      await expect(first).toBeVisible({ timeout: 25_000 })
      await expect(first.locator('small').first()).toContainText('摘要')
      await first.getByRole('button', { name: '目标问题', exact: true }).click()
      const questionUrl = await panel.getByLabel('问题链接').inputValue()
      expect(questionUrl).toMatch(/^https:\/\/www\.zhihu\.com\/question\/\d+$/)
      const titleField = panel.getByLabel('问题标题')
      const officialTitle = Boolean(await titleField.inputValue())
      if (!officialTitle) await titleField.fill('本次复核选定的问题')
      await panel.getByRole('button', { name: '选用此问题' }).click()
      await panel.getByRole('button', { name: '读取回答摘要' }).click()
      const listing = panel.locator('section').filter({ has: page.getByRole('heading', { name: '查找相关问题' }) })
      const more = listing.getByRole('button', { name: '下一页' })
      const rows = listing.locator('article')
      await expect(rows).toHaveCount(5, { timeout: 25_000 })
      for (const size of [10, 15, 20]) {
        await more.click()
        await expect(rows).toHaveCount(size)
      }
      await more.click()
      await expect.poll(() => rows.count(), { timeout: 25_000 }).toBeGreaterThan(20)
      expect(await readFile(file)).toEqual(original)
      await panel.getByRole('combobox').first().selectOption(paragraph)
      await panel.getByLabel('修改后的段落').fill(revision)
      await panel.getByRole('button', { name: '保存为待审修订' }).click()
      const card = panel.getByTestId('zhihu-review').first()
      await card.getByRole('button', { name: '定位原文' }).click()
      await card.getByRole('button', { name: '接受', exact: true }).click()
      await expect(card).toContainText('已接受')
      await page.keyboard.press('Control+s')
      if (kind === 'docs') {
        await expect.poll(async () => (await parseDocx(await readFile(file))).blocks
          .map(b => b.runs?.map(r => r.text).join('')).filter(Boolean)).toEqual([revision, untouched])
      } else {
        await expect.poll(() => readFile(file, 'utf8')).toBe(original.toString('utf8').replace(paragraph, revision))
      }
      await info.attach('live-read-status', { body: JSON.stringify({ module: kind, officialTitle, choseQuestion: true, advancedAnswerPage: true, readOnlyBeforeDecision: true, targetedRevisionSaved: true }), contentType: 'application/json' })
    } finally {
      try { if (app) await closeAndSaveVideo(app, 'zhihu-live-reading') }
      finally { await rm(temp, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 }) }
    }
  })
}
