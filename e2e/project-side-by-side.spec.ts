import { expect, test } from '@playwright/test'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { projectCitationHref } from '../packages/agent-runtime/src/ui-contracts'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'
import { invoke, snapshot } from './agent-v3-helpers'

test('keeps the source PDF at its page and the writer in the same project while editing beside it', async ({}, info) => {
  const root = info.outputPath('project'), pdfPath = join(root, 'source.pdf'), draft = join(root, 'draft.txt')
  await mkdir(root, { recursive: true })
  const pdf = await PDFDocument.create()
  for (const text of ['Cover', 'Quoted evidence', 'Appendix']) pdf.addPage([420, 650]).drawText(text)
  for (let page = 4; page <= 80; page++) pdf.addPage([420, 650]).drawText('Source page ' + page)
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
    await input.focus()
    await source.locator('.pdf-scroll').evaluate(el => el.scrollTo(0, el.scrollHeight))
    await expect.poll(sourcePage).toBeGreaterThan(70)
    await expect(input).toBeFocused()
    await writer.keyboard.type(' while consulting the appendix.')
    await writer.keyboard.press('ControlOrMeta+s')
    await expect.poll(() => readFile(draft, 'utf8')).toBe('Evidence: Quoted evidence while consulting the appendix.')
    expect((await readFile(pdfPath)).equals(original)).toBe(true)
  } finally { await closeAndSaveVideo(session, 'side-by-side') }
})

test('return to the manuscript after a source anchor is missing without moving either editor', async () => {
  const info = test.info()
  const root = info.outputPath('materials'), draft = join(root, 'draft.md'), path = join(root, 'source.pdf')
  await mkdir(root, { recursive: true })
  const pdf = await PDFDocument.create()
  pdf.addPage([420, 650]).drawText('Cover')
  pdf.addPage([420, 650]).drawText('The source remains here')
  const bytes = Buffer.from(await pdf.save())
  const citation = projectCitationHref('source.pdf', 'disk:' + createHash('sha256').update(bytes).digest('hex'), 'p. 3')
  const original = '# Draft\n\nPrevious text\n\n[Open missing page](' + citation + ')\n'
  await Promise.all([writeFile(path, bytes), writeFile(draft, original)])
  const session = await launchShell({ userDataDir: info.outputPath('profile'), lang: 'en', onboardingSeen: true, videoDir: 'missing-source-anchor' })
  try {
    const { app, page: home } = session
    await app.evaluate(({ dialog, Menu }, directory) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [directory] })
      Menu.prototype.popup = function () {
        const split = this.items.find(item => item.label === 'Split side by side')
        if (!split?.enabled) throw new Error('Cannot split this tab')
        split.click(undefined as never, undefined as never, undefined as never)
      }
    }, root)
    await home.getByTestId('open-project-folder').click()
    await expect(home.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('materials')
    await home.locator('.recent-name').filter({ hasText: 'source.pdf' }).click()
    const source = await waitForPageWithUrl(app, '://pdf/')
    await source.locator('.pdf-thumb').nth(1).click()
    const sourcePage = () => source.evaluate(() => (window as any).__neuproseControl({ cmd: 'selection' }).result.page)
    await expect.poll(sourcePage).toBe(2)
    await home.evaluate(() => (window as any).aiOfficeTabs.activate('home'))
    await home.locator('.recent-name').filter({ hasText: 'draft.md' }).click()
    const writer = await waitForPageWithUrl(app, '://markdown/')
    await home.evaluate(async () => {
      const tabs = (window as any).aiOfficeTabs
      const draft = (await tabs.list()).find((tab: { title: string }) => tab.title === 'draft.md')
      await tabs.showTabMenu(draft.id, 0, 0)
    })
    const link = writer.locator('.tiptap a', { hasText: 'Open missing page' })
    await expect(link).toHaveAttribute('href', citation)
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async (_parent, options) => {
        if (!options.message.includes('page 3 is out of range') || options.buttons?.[0] !== 'Return to manuscript')
          throw new Error('Expected a missing-anchor prompt with an explicit return action')
        ;(globalThis as { seenCitationReturn?: boolean }).seenCitationReturn = true
        return { response: 0, checkboxChecked: false }
      }
    })
    await writer.getByText('Previous text', { exact: true }).click()
    await writer.keyboard.press('End')
    const caret = () => writer.evaluate(() => {
      const selection = getSelection()
      return { text: selection?.anchorNode?.textContent, offset: selection?.anchorOffset }
    })
    const originalCaret = await caret()
    await link.click({ modifiers: ['Control'] })
    await expect.poll(() => app.evaluate(() => (globalThis as { seenCitationReturn?: boolean }).seenCitationReturn)).toBe(true)
    await expect.poll(() => writer.evaluate(() => document.hasFocus())).toBe(true)
    expect(await caret()).toEqual(originalCaret)
    expect(await sourcePage()).toBe(2)
    expect(await readFile(draft, 'utf8')).toBe(original)
    expect(await readFile(path)).toEqual(bytes)
  } finally { await closeAndSaveVideo(session, 'missing-source-anchor') }
})
