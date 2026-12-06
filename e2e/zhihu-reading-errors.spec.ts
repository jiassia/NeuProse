import { readFile, writeFile } from 'node:fs/promises'
import { Document, Packer, Paragraph } from 'docx'
import { expect, test } from '@playwright/test'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

for (const kind of ['docs', 'markdown'] as const) {
  test(kind + ' retains selected Zhihu materials across empty, failed and cancelled lookups', async () => {
    const info = test.info()
    const text = '合成稿：天气观察需要注明地点。'
    const original = kind === 'docs' ? await Packer.toBuffer(new Document({
      sections: [{ children: [new Paragraph(text)] }],
    })) : Buffer.from(text + '\n')
    const path = info.outputPath(kind === 'docs' ? '核对.docx' : '核对.md')
    await writeFile(path, original)
    const app = await launchShell({ openFile: path, userDataDir: info.outputPath('profile'), lang: 'zh',
      onboardingSeen: true, videoDir: 'zhihu-reading-errors' })
    try {
      // Only the remote knowledge response is simulated. Selection, persistence and editor navigation use the app.
      await app.app.evaluate(({ ipcMain }) => {
        for (const name of ['status', 'search', 'cancel']) ipcMain.removeHandler('zhihu-knowledge:' + name)
        ipcMain.handle('zhihu-knowledge:status', () => ({ configured: true, enabled: true,
          storage: 'session', connection: 'connected', capabilities: {} }))
        const page = (title?: string) => ({ ok: true, value: { complete: true, fetchedAt: '2026-12-01',
          items: title ? [{ id: '12345678', kind: 'question', title, questionTitle: title,
            url: 'https://www.zhihu.com/question/12345678', questionUrl: 'https://www.zhihu.com/question/12345678',
            provider: 'zhihu', fetchedAt: '2026-12-01T00:00:00Z', coverage: 'summary',
            excerpt: '模拟摘要内容', fields: { CommentCount: 8 } }] : [] } })
        let respond: (() => void) | undefined
        ipcMain.handle('zhihu-knowledge:search', (_event, query) => {
          if (query === '恢复') return page('模拟观察问题')
          if (query === '空') return page()
          if (query === '延迟') return new Promise(resolve => { respond = () => resolve(page('已取消的旧结果')) })
          return { ok: false, error: { code: query, ...(query === 'rateLimited' ? { retryAfterSeconds: 45 } : {}) } }
        })
        ipcMain.handle('zhihu-knowledge:cancel', () => { respond?.(); respond = undefined; return true })
      })
      const editor = await waitForPageWithUrl(app.app, '://' + kind + '/')
      await editor.getByRole('button', { name: '知乎写作', exact: true }).click()
      const panel = editor.getByTestId('zhihu-writing-panel'), query = panel.getByLabel('发送给知乎的关键词')
      const search = async (value: string) => {
        await query.fill(value)
        await panel.getByRole('button', { name: '搜索知乎', exact: true }).click()
      }
      await search('恢复')
      const result = panel.locator('article').filter({ has: editor.getByRole('button', { name: '目标问题', exact: true }) })
      await expect(result).toContainText('模拟观察问题')
      await expect(result).toContainText('摘要')
      await result.getByRole('button', { name: '目标问题' }).click()
      await panel.getByRole('button', { name: '选用此问题' }).click()
      const retainedSource = panel.getByRole('checkbox', { name: '模拟观察问题', exact: true })
      await retainedSource.check()
      for (const code of ['offline', 'timeout', 'quotaExceeded', 'rateLimited']) {
        await search(code)
        await expect(panel.getByRole('alert')).toContainText(code)
        if (code === 'rateLimited') await expect(panel.getByRole('alert')).toContainText('45')
        await expect(retainedSource).toBeChecked()
      }
      await search('延迟')
      await panel.getByRole('button', { name: '取消', exact: true }).click()
      await search('空')
      await expect(panel.getByRole('status')).toContainText('没有返回')
      await expect(result).toHaveCount(0)
      await expect(panel.getByText('已取消的旧结果')).toHaveCount(0)
      await search('恢复')
      await expect(result).toContainText('模拟观察问题')
      await expect(retainedSource).toBeChecked()
      expect(await readFile(path)).toEqual(original)
    } finally { await closeAndSaveVideo(app, 'zhihu-reading-errors') }
  })

  test(kind + ' appends a second nonempty page of simulated own comments and stops at the last page', async () => {
    const info = test.info()
    const file = info.outputPath(kind === 'docs' ? '分页.docx' : '分页.md')
    const original = kind === 'docs'
      ? await Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph('合成分页测试稿')] }] }))
      : Buffer.from('合成分页测试稿\n')
    await writeFile(file, original)
    const app = await launchShell({ openFile: file, userDataDir: info.outputPath('profile'), lang: 'zh',
      onboardingSeen: true, videoDir: 'zhihu-own-pages' })
    try {
      await app.app.evaluate(({ ipcMain }) => {
        const work = { selectionId: 'fixture-work', title: '模拟本人作品', url: 'https://zhuanlan.zhihu.com/p/123456789' }
        const fetchedAt = '2026-12-05T00:00:00Z'
        for (const channel of ['status', 'own-works', 'own-comments']) ipcMain.removeHandler('zhihu-knowledge:' + channel)
        ipcMain.handle('zhihu-knowledge:status', () => ({ configured: true, enabled: true, storage: 'session', connection: 'connected', capabilities: {} }))
        ipcMain.handle('zhihu-knowledge:own-works', () => ({ ok: true, value: { items: [work], complete: true, fetchedAt } }))
        ipcMain.handle('zhihu-knowledge:own-comments', (_event, selection, cursor) => {
          if (selection !== work.selectionId || (cursor !== undefined && cursor !== 'second-page')) throw new Error('Unexpected own-comment selection or cursor')
          const second = cursor === 'second-page'
          return { ok: true, value: { fetchedAt, complete: second, nextCursor: second ? undefined : 'second-page',
            items: [{ id: second ? '43' : '31', coverage: 'own-comments', author: second ? '作者乙' : '作者甲',
              title: work.title, excerpt: second ? '第二页合成评论' : '第一页合成评论', url: work.url }] } }
        })
      })
      const editor = await waitForPageWithUrl(app.app, '://' + kind + '/')
      await editor.getByRole('button', { name: '知乎写作', exact: true }).click()
      const own = editor.getByTestId('zhihu-own-feedback')
      await own.getByRole('button', { name: '读取本人作品' }).click()
      await own.getByRole('combobox').selectOption('fixture-work')
      await own.getByRole('button', { name: '读取此作品评论' }).click()
      const comments = own.locator('article'), next = own.getByRole('button', { name: '下一页' })
      await expect(comments).toHaveCount(1)
      await expect(comments.first()).toContainText('第一页合成评论')
      await next.click()
      await expect(comments).toHaveCount(2)
      await expect(comments.first()).toContainText('作者甲')
      await expect(comments.last()).toContainText('第二页合成评论')
      await expect(comments.last()).toContainText('作者乙')
      await expect(next).toHaveCount(0)
      await own.getByRole('button', { name: '撤销访问' }).click()
      await expect(comments).toHaveCount(0)
      expect(await readFile(file)).toEqual(original)
    } finally { await closeAndSaveVideo(app, 'zhihu-own-pages') }
  })
}
