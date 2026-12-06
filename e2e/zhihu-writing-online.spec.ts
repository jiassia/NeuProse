import { expect, test } from '@playwright/test'
import { createServer } from 'node:http'
import { mkdir, writeFile, readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'
import { recordWordWindow } from './word-window-recording'

test('explicit simulated Zhihu response exercises retry, a real model HTTP request, stale source-mode review and attachment navigation', async ({}, info) => {
  test.setTimeout(140000)
  const path = info.outputPath('演示原稿.md'),
    attachment = info.outputPath('演示作者记录.txt'),
    profile = info.outputPath('profile')
  await mkdir(profile, { recursive: true })
  const base = '作者记录显示旧设备可在低温环境启动。',
    after = base + ' 本次仅记录了三天。',
    manual = '人工复核后补记：只涵盖旧设备。'
  const untouched =
    '\r\n\r\n~~~ts\r\nconst sample = 259;\r\n~~~\r\n\r\n[说明](./notes.md)与脚注[^a]。\r\n\r\n[^a]: 保留。\r\n'
  await writeFile(path, base + untouched)
  await writeFile(attachment, '记录日期\n作者在低温环境记录了三天。\n')
  const prompts: string[] = []
  let holdNextRequest = false,
    heldRequests = 0,
    cancelledRequests = 0
  const model = createServer(async (req, res) => {
    let raw = ''
    for await (const part of req) raw += part
    const body = JSON.parse(raw)
    prompts.push(JSON.stringify(body.messages))
    if (holdNextRequest) {
      holdNextRequest = false
      heldRequests++
      res.once('close', () => {
        cancelledRequests++
      })
      return
    }
    const composed = String(body.messages[0]?.content).includes('original response')
    res.writeHead(200, { 'content-type': 'application/json' })
    res.end(
      JSON.stringify({
        model: 'writer',
        choices: [
          {
            message: {
              role: 'assistant',
              content: JSON.stringify(
                composed
                  ? { paragraphs: ['低温启动的结论仅适用于这批旧设备，观察时长为三天。'] }
                  : { reason: '演示模型建议注明记录周期和条件。', after },
              ),
            },
            finish_reason: 'stop',
          },
        ],
      }),
    )
  })
  await new Promise<void>((r) => model.listen(0, '127.0.0.1', r))
  const addr = model.address()
  if (!addr || typeof addr === 'string') throw new Error('Missing model port')
  const endpoint = 'http://127.0.0.1:' + addr.port + '/v1',
    key = 'demo-local'
  await writeFile(
    join(profile, 'ai-settings.json'),
    JSON.stringify({
      provider: 'custom',
      customEndpoint: 'suite',
      customEndpoints: [
        { id: 'suite', name: 'Local fixture', baseUrl: endpoint, apiKey: key, model: 'writer' },
      ],
      providers: { custom: { baseUrl: endpoint, apiKey: key, model: 'writer' } },
    }),
  )
  const app = await launchShell({
    lang: 'zh',
    onboardingSeen: true,
    openFile: path,
    userDataDir: profile,
    videoDir: 'zhihu-verified-demo',
  })
  let finishRecording: (() => Promise<void>) | undefined
  try {
    await app.app.evaluate(({ ipcMain, dialog }, file) => {
      for (const action of ['status', 'search', 'answers'])
        ipcMain.removeHandler('zhihu-knowledge:' + action)
      ipcMain.handle('zhihu-knowledge:status', () => ({
        configured: true,
        enabled: true,
        storage: 'session',
        connection: 'connected',
        capabilities: {},
      }))
      const date = '2026-12-05T00:00:00Z',
        q = 'https://www.zhihu.com/question/12345678'
      const page = (items: unknown[], nextCursor?: string) => ({
        ok: true,
        value: { items, nextCursor, complete: !nextCursor, fetchedAt: date },
      })
      ipcMain.handle('zhihu-knowledge:search', (_e, v) => {
        if (v === '空') return page([])
        if (v === '限额')
          return { ok: false, error: { code: 'rateLimited', retryAfterSeconds: 45 } }
        if (v !== '低温设备') return { ok: false, error: { code: 'invalidInput' } }
        return page([
          {
            kind: 'question',
            id: '12345678',
            questionUrl: q,
            title: '演示问题：低温设备有哪些限制？',
            url: q,
            coverage: 'unknown',
            provider: 'zhihu',
            fetchedAt: date,
          },
        ])
      })
      ipcMain.handle('zhihu-knowledge:answers', (_e, _url, cursor) =>
        page(
          [
            {
              kind: 'answer',
              title: cursor ? '演示回答二' : '演示回答一',
              url: q + '/answer/' + (cursor ? '222' : '111'),
              questionUrl: q,
              excerpt: cursor ? '演示摘要：电源条件也会影响结果。' : '演示摘要：请说明环境温度。',
              coverage: 'summary',
              provider: 'zhihu',
              fetchedAt: date,
            },
          ],
          cursor ? undefined : 'next',
        ),
      )
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [file] })
    }, attachment)
    const page = await waitForPageWithUrl(app.app, '://markdown/')
    let recordedPage = page
    const holdForDemo = async () => {
      if (finishRecording) await new Promise((resolve) => setTimeout(resolve, 3200))
    }
    if (process.env.NEUPROSE_ZHIHU_RECORD_DEMO === '1') {
      finishRecording = await recordWordWindow(
        () => recordedPage,
        info.outputDir,
        '明确标记样例的双来源审稿.mp4',
      )
    }
    await holdForDemo()
    await page.getByRole('button', { name: '知乎写作', exact: true }).click()
    const panel = page.getByTestId('zhihu-writing-panel'),
      query = panel.getByLabel('发送给知乎的关键词')
    const search = async (s: string) => {
      await query.fill(s)
      await panel.getByRole('button', { name: '搜索知乎', exact: true }).click()
    }
    await search('限额')
    await expect(panel.getByRole('alert')).toContainText(/rateLimited|限流|频率/)
    await search('空')
    await expect(panel.getByRole('status')).toContainText('没有返回')
    await search('低温设备')
    const item = panel.locator('article').filter({ hasText: '演示问题' })
    await item.scrollIntoViewIfNeeded()
    await holdForDemo()
    await item.getByRole('button', { name: '目标问题' }).click()
    await panel.getByRole('button', { name: '选用此问题' }).click()
    await panel.getByRole('button', { name: '读取回答摘要' }).click()
    await panel
      .locator('article')
      .filter({ hasText: '演示回答一' })
      .getByRole('button', { name: '添加', exact: true })
      .click()
    await panel.getByRole('button', { name: '下一页' }).click()
    await expect(panel.getByText('演示回答二', { exact: true })).toBeVisible()
    await holdForDemo()
    await panel.getByLabel('页码、行号或工作表范围').fill('2')
    await panel.getByRole('button', { name: '加入本地材料' }).click()
    await panel.getByRole('checkbox', { name: '演示作者记录.txt', exact: true }).check()
    const record = panel.locator('article').filter({ hasText: '演示作者记录.txt' })
    await record.getByRole('button', { name: '查看来源' }).click()
    await expect.poll(async () => {
      const tabs = await app.page.evaluate(async () => (window as unknown as {
        aiOfficeTabs: { list(): Promise<{ active: boolean; filePath?: string }[]> }
      }).aiOfficeTabs.list())
      return tabs.find(tab => tab.active)?.filePath
    }).toBe(attachment)
    await expect.poll(async () => {
      for (const candidate of app.app.windows()) {
        const selected = await candidate.evaluate(() => {
          if (!window.location.href.includes('://markdown/')) return undefined
          const controller = (window as unknown as {
            __neuproseControl?: (cmd: unknown) => { result?: { text?: string } }
          }).__neuproseControl
          return controller?.({ cmd: 'selection' })?.result?.text
        }).catch(() => undefined)
        if (selected === '作者在低温环境记录了三天。') {
          recordedPage = candidate
          return selected
        }
      }
    }, { timeout: 30_000 }).toBe('作者在低温环境记录了三天。')
    await holdForDemo()
    await app.page.evaluate(async () => {
      const tabs = (
        window as unknown as {
          aiOfficeTabs: {
            list(): Promise<{ id: string; filePath?: string }[]>
            activate(id: string): Promise<void>
          }
        }
      ).aiOfficeTabs
      const original = (await tabs.list()).find((t) => t.filePath?.endsWith('演示原稿.md'))
      if (!original) throw new Error('Missing original manuscript')
      await tabs.activate(original.id)
    })
    recordedPage = page
    await panel.getByRole('checkbox', { name: '演示回答一', exact: true }).check()
    async function cancelModelRun(label: string) {
      const expected = heldRequests + 1
      holdNextRequest = true
      await panel.getByRole('button', { name: label, exact: true }).click()
      await expect.poll(() => heldRequests).toBe(expected)
      await panel.getByRole('button', { name: '取消', exact: true }).click()
      await expect.poll(() => cancelledRequests).toBe(expected)
    }
    await cancelModelRun('请写作模型审阅')
    await expect(panel.getByTestId('zhihu-review')).toHaveCount(0)
    await panel.getByRole('button', { name: '请写作模型审阅' }).click()
    await expect(panel.getByLabel('修改后的段落')).toHaveValue(after)
    expect(prompts.join()).toContain('演示摘要')
    expect(prompts.join()).not.toContain('const sample')
    await panel.getByRole('button', { name: '保存为待审修订' }).click()
    const card = panel.getByTestId('zhihu-review').first()
    await expect(card).toContainText('模型判断')
    await card.scrollIntoViewIfNeeded()
    await holdForDemo()
    if (!(await page.locator('.source-textarea').isVisible()))
      await page.keyboard.press('ControlOrMeta+e')
    const area = page.locator('.source-textarea')
    await area.fill(manual + '\n\n' + (await area.inputValue()))
    await card.getByRole('button', { name: '接受', exact: true }).click()
    await expect(panel.getByRole('alert')).toContainText('版本已变化')
    await holdForDemo()
    await card.getByRole('button', { name: '拒绝', exact: true }).click()
    await expect(card).toContainText('已拒绝')
    await panel.getByRole('button', { name: '重读原稿并复核' }).click()
    await panel.getByLabel('原稿段落', { exact: true }).selectOption(base)
    await panel.getByRole('button', { name: '请写作模型审阅' }).click()
    await expect(panel.getByLabel('修改后的段落')).toHaveValue(after)
    await panel.getByRole('button', { name: '保存为待审修订' }).click()
    await panel
      .getByTestId('zhihu-review')
      .filter({ hasText: '待审阅' })
      .getByRole('button', { name: '接受', exact: true })
      .click()
    await expect(panel.getByTestId('zhihu-review').filter({ hasText: '已接受' })).toHaveCount(1)
    await holdForDemo()
    await page.keyboard.press('Control+s')
    await expect.poll(() => readFile(path, 'utf8')).toBe(manual + '\r\n\r\n' + after + untouched)
    await panel.getByRole('checkbox', { name: after, exact: true }).check()
    await cancelModelRun('按选段拟写答稿')
    await expect(panel.getByRole('checkbox', { name: '采用这份已审阅答稿' })).toHaveCount(0)
    await panel.getByRole('button', { name: '按选段拟写答稿', exact: true }).click()
    await panel.getByRole('checkbox', { name: '采用这份已审阅答稿' }).check()
    await holdForDemo()
    await panel.getByRole('button', { name: '保存答稿', exact: true }).click()
    await expect(panel.getByRole('button', { name: '打开答稿' })).toBeVisible()
    const output = await page.evaluate(async () => (await window.zhihuWriting!.load()).output!)
    expect(await readFile(output, 'utf8')).toContain(
      '低温启动的结论仅适用于这批旧设备，观察时长为三天。 [',
    )
    await panel.screenshot({ path: info.outputPath('模型审稿与答稿.png') })
    await panel.getByRole('button', { name: '打开答稿' }).click()
    await expect(async () => {
      for (const candidate of app.app.context().pages()) {
        if (!candidate.url().includes('://markdown/')) continue
        const state = await candidate
          .evaluate(async () => window.zhihuWriting?.load())
          .catch(() => undefined)
        if (state?.mirror && state.output === output) {
          await expect(candidate.locator('.tiptap').first()).toContainText('观察时长为三天')
          recordedPage = candidate
          return
        }
      }
      throw new Error('The saved answer is not open yet.')
    }).toPass({ timeout: 30000 })
    await holdForDemo()
  } finally {
    try {
      try {
        await finishRecording?.()
      } finally {
        await closeAndSaveVideo(app, 'zhihu-online-demo')
      }
    } finally {
      model.closeAllConnections()
      await new Promise<void>((r) => model.close(() => r()))
    }
  }
})
