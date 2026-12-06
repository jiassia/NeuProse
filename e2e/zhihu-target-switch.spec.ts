import { expect, test } from '@playwright/test'
import { Document, Packer, Paragraph } from 'docx'
import { PDFDocument } from 'pdf-lib'
import { createServer } from 'node:http'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import type { HomeApi } from '../apps/shell/src/shared/home-api'
import { blankXlsxBuffer } from '../packages/xlsx-gateway/src/gateway/csv-import-xlsx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

for (const kind of ['docs', 'markdown'] as const) {
  test(kind + ' keeps a delayed Zhihu review on its manuscript after switching to another project and a source tab', async ({}, info) => {
    test.setTimeout(130000)
    const profile = info.outputPath('profile'), alpha = info.outputPath('作者'), beta = info.outputPath('材料')
    await Promise.all([profile, alpha, beta].map(dir => mkdir(dir, { recursive: true })))
    const own = '电池在低温条件下的表现来自本次观察。', foreign = '其他作者独立撰写的课程安排。'
    const word = (text: string) => Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph(text)] }] }))
    const file = join(alpha, kind === 'docs' ? '原稿.docx' : '原稿.md')
    const neighbour = join(beta, kind === 'docs' ? '另一份.md' : '另一份.docx')
    const material = join(beta, kind === 'docs' ? '表格.xlsx' : '材料.pdf')
    const pdf = await PDFDocument.create()
    pdf.addPage().drawText('Source document')
    const original = kind === 'docs' ? await word(own) : Buffer.from(own)
    const other = kind === 'docs' ? Buffer.from(foreign) : await word(foreign)
    const source = kind === 'docs' ? await blankXlsxBuffer('Sheet1') : Buffer.from(await pdf.save())
    await Promise.all([writeFile(file, original), writeFile(neighbour, other), writeFile(material, source)])
    const requests: string[] = []
    let release!: () => void
    const gate = new Promise<void>(resolve => { release = resolve })
    const server = createServer(async (req, res) => {
      let body = ''
      for await (const chunk of req) body += chunk
      requests.push(body)
      await gate
      res.writeHead(200, { 'content-type': 'application/json' })
      res.end(JSON.stringify({ choices: [{ message: { role: 'assistant', content: JSON.stringify({
        findings: [{ paragraph: 1, after: own + '仍需核对适用条件。', reason: '应说明环境。', sources: [] }],
      }) }, finish_reason: 'stop' }] }))
    })
    await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve))
    const port = (server.address() as { port: number }).port
    const provider = { baseUrl: 'http://127.0.0.1:' + port + '/v1', model: 'writer', apiKey: 'local-fixture' }
    await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', customEndpoint: 'local',
      customEndpoints: [{ id: 'local', name: 'Local', ...provider }], providers: { custom: provider } }))
    const app = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'zhihu-target' })
    const openDir = async (dir: string) => {
      await app.app.evaluate(({ dialog }, path) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] }) }, dir)
      await app.page.getByTestId('open-project-folder').click()
    }
    const open = (path: string) => app.page.evaluate(path => (window.aiOffice as unknown as HomeApi).openPath(path), path)
    try {
      await openDir(alpha)
      await open(file)
      const author = await waitForPageWithUrl(app.app, '://' + kind + '/')
      await author.getByRole('button', { name: '知乎写作', exact: true }).click()
      const panel = author.getByTestId('zhihu-writing-panel')
      await panel.getByLabel('问题标题', { exact: true }).fill('低温环境如何影响电池？')
      await panel.getByLabel('问题链接', { exact: true }).fill('https://www.zhihu.com/question/23456789')
      await panel.getByRole('button', { name: '选用此问题' }).click()
      await panel.getByRole('button', { name: '审阅重点缺口', exact: true }).click()
      await panel.getByRole('button', { name: '发送勾选的段落', exact: true }).click()
      await expect.poll(() => requests.length).toBe(1)
      await app.page.evaluate(() => (window as unknown as { aiOfficeTabs: { activate(id: string): Promise<void> } }).aiOfficeTabs.activate('home'))
      await openDir(beta)
      await open(neighbour)
      const next = await waitForPageWithUrl(app.app, kind === 'docs' ? '://markdown/' : '://docs/')
      await expect(next.locator('.tiptap').first()).toContainText(foreign)
      await open(material)
      const attachment = await waitForPageWithUrl(app.app, kind === 'docs' ? '://sheets/' : '://pdf/')
      await expect(attachment.locator(kind === 'docs' ? '#univer-container canvas' : '.pdf-page').first()).toBeVisible()
      release()
      await open(file)
      await expect(panel.getByTestId('zhihu-gap-cancel')).toHaveCount(0, { timeout: 35000 })
      expect(requests[0]).toContain(own)
      expect(requests[0]).not.toContain(foreign)
      const results = panel.getByTestId('zhihu-review')
      if (await results.count()) await expect(results.first().locator('del')).toHaveText(own)
      await open(neighbour)
      await next.getByRole('button', { name: '知乎写作', exact: true }).click()
      const foreignPanel = next.getByTestId('zhihu-writing-panel')
      await expect(foreignPanel).toBeVisible()
      await expect(foreignPanel.getByTestId('zhihu-review')).toHaveCount(0)
      await expect(next.locator('.tiptap').first()).toContainText(foreign)
      expect(await readFile(file)).toEqual(original)
      expect(await readFile(neighbour)).toEqual(other)
      expect(await readFile(material)).toEqual(source)
    } finally {
      release()
      await closeAndSaveVideo(app, 'zhihu-target-' + kind)
      server.closeAllConnections()
      await new Promise<void>(resolve => server.close(() => resolve()))
    }
  })
}
