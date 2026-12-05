import { expect, test } from '@playwright/test'
import { mkdir, rename, unlink, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo } from './helpers'

test('file count, filters and fluid search stay on one row when the window or its docks resize', async ({}, info) => {
  const folder = info.outputPath('报告')
  await mkdir(folder, { recursive: true })
  await writeFile(join(folder, '方法.md'), '# 方法')
  await writeFile(join(folder, '材料.txt'), '正文')
  const session = await launchShell({ lang: 'zh', onboardingSeen: true, videoDir: 'home-file-toolbar' })
  const page = session.page
  try {
    const win = await session.app.browserWindow(page)
    const resize = async (width: number) => {
      await win.evaluate((w, size) => { w.unmaximize(); w.setContentSize(size, 850) }, width)
      await expect.poll(() => page.evaluate(() => innerWidth)).toBe(width)
    }
    await resize(1360)
    await session.app.evaluate(({ dialog }, path) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] })
    }, folder)
    await page.getByTestId('open-project-folder').click()
    const row = page.locator('.recents-toolbar')
    const input = row.getByRole('searchbox')
    await expect(row.locator('.file-count')).toContainText('2')
    async function measure() {
      const layout = () => row.evaluate(el => {
        const box = (selector: string) => el.querySelector(selector)!.getBoundingClientRect()
        const count = box('.recents-heading'), filters = box(':scope > .toolbar-filters, :scope > .filter-pills'), search = box('.file-search')
        const centers = [count, filters, search].map(rect => rect.top + rect.height / 2)
        return { width: search.width, inline: Math.max(...centers) - Math.min(...centers) < 2 &&
          count.right <= filters.left + 1 && filters.right <= search.left + 1 &&
          el.scrollWidth <= el.clientWidth + 1 && search.width >= 60 }
      })
      await expect.poll(async () => (await layout()).inline).toBe(true)
      return (await layout()).width
    }
    const agent = page.getByTestId('home-agent-toggle')
    if (await agent.getAttribute('aria-expanded') !== 'true') await agent.click()
    const settled = () => page.evaluate(async () => {
      await new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve())))
      await Promise.allSettled(document.getAnimations().filter(animation =>
        animation.playState === 'running' && Number.isFinite(animation.effect?.getComputedTiming().endTime),
      ).map(animation => animation.finished))
    })
    await settled()
    const both = await measure()
    await page.screenshot({ path: info.outputPath('双侧栏.png') })
    const widthBeforeFocus = await measure()
    await input.focus()
    expect(await measure()).toBeCloseTo(widthBeforeFocus, 0)
    const handle = await page.locator('.sidebar-resizer:not(.companion-resizer)').boundingBox()
    expect(handle).toBeTruthy()
    const x = handle!.x + handle!.width / 2, y = handle!.y + handle!.height / 2
    await page.mouse.move(x, y)
    await page.mouse.down()
    await page.mouse.move(x - 50, y, { steps: 8 })
    await page.mouse.up()
    await expect.poll(measure).toBeGreaterThan(both + 15)
    await agent.click()
    await expect.poll(measure).toBeGreaterThan(both + 80)
    const folders = page.locator('.studio-topbar-actions .studio-pill-toggle[aria-expanded]')
    await folders.click()
    await expect.poll(measure).toBeGreaterThan(both + 200)
    await settled()
    const openArea = await measure()
    await page.screenshot({ path: info.outputPath('收起侧栏.png') })
    await folders.click()
    await agent.click()
    await resize(1120)
    await measure()
    await resize(960)
    await settled()
    const narrow = await measure()
    expect(narrow).toBeGreaterThanOrEqual(110)
    await row.getByRole('tab', { name: 'LaTeX' }).click()
    await expect(row.getByRole('tab', { name: 'LaTeX' })).toHaveAttribute('aria-selected', 'true')
    await row.getByRole('tab', { name: '全部' }).click()
    await input.fill('方法')
    await expect(page.locator('.search-results')).toContainText('方法.md')
    await input.fill('正文')
    await expect(page.locator('.search-results')).toContainText('材料.txt')
    await measure()
    expect(await input.evaluate(el => el.clientWidth)).toBeGreaterThan(35)
    await writeFile(info.outputPath('布局实测.json'), JSON.stringify({ both, openArea, narrow }, null, 2))
    await page.screenshot({ path: info.outputPath('窄窗口.png') })
    await page.locator('.nav-item').filter({ hasText: '最近' }).click()
    await measure()
    await page.locator('.nav-item').filter({ hasText: '收藏' }).click()
    await measure()
  } finally { await closeAndSaveVideo(session, 'home-file-toolbar') }
})

test('external folder edits update the visible listing and full-text index', async ({}, info) => {
  const root = info.outputPath('目录监听')
  await mkdir(root, { recursive: true })
  const session = await launchShell({ lang: 'zh', onboardingSeen: true, videoDir: 'folder-search-changes' })
  const page = session.page
  try {
    await session.app.evaluate(({ dialog }, path) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] })
    }, root)
    await page.getByTestId('open-project-folder').click()
    const listing = page.locator('.recent-name')
    const matching = (query: string) => page.evaluate(async q => {
      const api = (window as unknown as { aiOffice: {
        searchFiles(args: { q: string; limit: number }): Promise<{ hits: { name: string }[] }>
      } }).aiOffice
      return (await api.searchFiles({ q, limit: 20 })).hits.map(hit => hit.name)
    }, query)
    const first = join(root, '第一稿.md'), second = join(root, '改名稿.md')
    await writeFile(first, '藏青色样本索引')
    await expect(listing.filter({ hasText: '第一稿.md' })).toBeVisible()
    await expect.poll(() => matching('藏青色样本索引')).toContain('第一稿.md')
    await writeFile(first, '星图复核标记')
    await expect.poll(() => matching('星图复核标记')).toContain('第一稿.md')
    await rename(first, second)
    await expect(listing.filter({ hasText: '改名稿.md' })).toBeVisible()
    await expect.poll(() => matching('星图复核标记')).toEqual(['改名稿.md'])
    await unlink(second)
    await expect(listing.filter({ hasText: '改名稿.md' })).toHaveCount(0)
    await expect.poll(() => matching('星图复核标记')).toEqual([])
  } finally { await closeAndSaveVideo(session, 'folder-search-changes') }
})
