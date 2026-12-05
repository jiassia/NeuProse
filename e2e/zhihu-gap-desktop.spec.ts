import { expect, test } from '@playwright/test'
import { createServer } from 'node:http'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('reviews three previewed paragraphs without transmitting the other text, and keeps independent decisions', async ({}, info) => {
  const paragraphs = [
    '电池在低温环境启动。',
    '电池在低温环境运行。',
    '低温影响电池的表现。',
    '附录包含私人的出行安排。',
  ]
  const profile = info.outputPath('profile'),
    path = info.outputPath('作者的原稿.md')
  await mkdir(profile, { recursive: true })
  await writeFile(path, paragraphs.join('\n\n'))
  let submitted: string[] = []
  const model = createServer(async (req, res) => {
    let text = ''
    for await (const part of req) text += part
    const body = JSON.parse(text)
    const payload = JSON.parse(
      body.messages.findLast((message: { role: string }) => message.role === 'user').content,
    )
    submitted = payload.passages.map((passage: { text: string }) => passage.text)
    const findings = submitted.map((p, i) => ({
      paragraph: i + 1,
      after: p + '适用范围仍需核对。',
      reason: '请说明测试环境。',
      sources: [],
    }))
    res.writeHead(200, { 'content-type': 'application/json' })
    res.end(
      JSON.stringify({
        choices: [
          {
            message: { role: 'assistant', content: JSON.stringify({ findings }) },
            finish_reason: 'stop',
          },
        ],
      }),
    )
  })
  await new Promise<void>((r) => model.listen(0, '127.0.0.1', r))
  try {
    const port = model.address()
    if (!port || typeof port === 'string') throw new Error('No local model port')
    const provider = {
      baseUrl: 'http://127.0.0.1:' + port.port + '/v1',
      apiKey: 'local-demo',
      model: 'writer',
    }
    await writeFile(
      join(profile, 'ai-settings.json'),
      JSON.stringify({
        provider: 'custom',
        customEndpoint: 'writing-test',
        customEndpoints: [{ id: 'writing-test', name: 'Local test', ...provider }],
        providers: { custom: provider },
      }),
    )
    const app = await launchShell({
      lang: 'zh',
      onboardingSeen: true,
      openFile: path,
      userDataDir: profile,
      videoDir: 'zhihu-priority',
    })
    try {
      const page = await waitForPageWithUrl(app.app, '://markdown/')
      await page.getByRole('button', { name: '知乎写作', exact: true }).click()
      const panel = page.getByTestId('zhihu-writing-panel')
      await panel.getByLabel('问题标题', { exact: true }).fill('演示：低温环境如何影响电池？')
      await panel
        .getByLabel('问题链接', { exact: true })
        .fill('https://www.zhihu.com/question/23456789')
      await panel.getByRole('button', { name: '选用此问题' }).click()
      await panel.getByRole('button', { name: '审阅重点缺口', exact: true }).click()
      expect(submitted).toEqual([])
      await panel.getByRole('button', { name: '发送勾选的段落', exact: true }).click()
      const cards = panel.getByTestId('zhihu-review')
      await expect(cards.filter({ hasText: '待审阅' })).toHaveCount(3)
      expect(new Set(submitted)).toEqual(new Set(paragraphs.slice(0, 3)))
      expect(await readFile(path, 'utf8')).toBe(paragraphs.join('\n\n'))
      for (const text of submitted.slice(0, 2)) {
        const card = cards.filter({ has: page.locator('del', { hasText: text }) })
        await card.getByRole('button', { name: '定位原文' }).click()
        await card.getByRole('button', { name: '接受', exact: true }).click()
        await expect(card).toContainText('已接受')
      }
      await cards
        .filter({ hasText: '待审阅' })
        .getByRole('button', { name: '拒绝', exact: true })
        .click()
      await expect(cards.filter({ hasText: '已拒绝' })).toHaveCount(1)
      await page.keyboard.press('Control+s')
      const expected = paragraphs.map((p) =>
        submitted.slice(0, 2).includes(p) ? p + '适用范围仍需核对。' : p,
      )
      await expect.poll(() => readFile(path, 'utf8')).toBe(expected.join('\n\n'))
      await panel.screenshot({ path: info.outputPath('重点缺口逐项审阅.png') })
    } finally {
      await closeAndSaveVideo(app, 'zhihu-priority')
    }
  } finally {
    model.closeAllConnections()
    await new Promise<void>((r) => model.close(() => r()))
  }
})
