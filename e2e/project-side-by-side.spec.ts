import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'
import { invoke, snapshot } from './agent-v3-helpers'

test('keeps the source PDF at its page and the writer in the same project while editing beside it', async ({}, info) => {
  const root = info.outputPath('project'), pdfPath = join(root, 'source.pdf'), draft = join(root, 'draft.txt')
  await mkdir(root, { recursive: true })
  const pdf = await PDFDocument.create()
  for (const text of ['Cover', 'Quoted evidence', 'Appendix']) pdf.addPage([420, 650]).drawText(text)
  const original = Buffer.from(await pdf.save())
  await writeFile(pdfPath, original)
  await writeFile(draft, 'Evidence: ')
  const session = await launchShell({ lang: 'en', onboardingSeen: true, videoDir: 'project-beside' })
  try {
    const { app, page } = session
    await app.evaluate(({ dialog }, path) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] }) }, root)
    await page.getByTestId('open-project-folder').click()
    await expect(page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('project')
    const initial = snapshot(await invoke(page, { type: 'bootstrap' }))
    await page.locator('.recent-name').filter({ hasText: 'source.pdf' }).click()
    const source = await waitForPageWithUrl(app, '://pdf/')
    const sourcePage = () => source.evaluate(() => (window as any).__neuproseControl({ cmd: 'selection' }).result.page)
    await source.locator('.pdf-thumb').nth(1).click()
    await expect.poll(sourcePage).toBe(2)
    await page.evaluate(() => (window as any).aiOfficeTabs.activate('home'))
    await page.locator('.recent-name').filter({ hasText: 'draft.txt' }).click()
    const writer = await waitForPageWithUrl(app, '://markdown/')
    await app.evaluate(({ Menu }) => {
      Menu.prototype.popup = function () {
        const split = this.items.find(item => item.label === 'Split side by side')
        if (!split?.enabled) throw new Error('Split beside is unavailable.')
        split.click(undefined as never, undefined as never, undefined as never)
      }
    })
    await page.evaluate(async () => {
      const tabs = (window as any).aiOfficeTabs
      const writer = (await tabs.list()).find((tab: { title: string }) => tab.title === 'draft.txt')
      await tabs.showTabMenu(writer.id, 0, 0)
    })
    await expect.poll(() => app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()
      .filter(w => w.isVisible()).map(w => w.getBounds().x).sort((a, b) => a - b)
      .filter((n, i, xs) => i === 0 || n !== xs[i - 1]).length)).toBe(2)
    const input = writer.locator('.source-editor .cm-content')
    await input.click()
    await writer.keyboard.press('ControlOrMeta+End')
    await writer.keyboard.type('Quoted evidence')
    await writer.keyboard.press('ControlOrMeta+s')
    await expect.poll(() => readFile(draft, 'utf8')).toBe('Evidence: Quoted evidence')
    await expect.poll(sourcePage).toBe(2)
    const writing = snapshot(await invoke(writer, { type: 'bootstrap' }))
    expect(writing.projectWorkspaceId).toBe(initial.projectWorkspaceId)
    expect(writing.selectedConversationId).toBe(initial.selectedConversationId)
    expect((await readFile(pdfPath)).equals(original)).toBe(true)
  } finally { await closeAndSaveVideo(session, 'side-by-side') }
})
