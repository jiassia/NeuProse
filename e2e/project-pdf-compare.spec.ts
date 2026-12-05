import { expect, test } from '@playwright/test'
import { readFile, writeFile } from 'node:fs/promises'
import { PDFDocument } from 'pdf-lib'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('PDF comparison aligns inserted pages, marks image-only pages and exports reviewed changes', async ({}, info) => {
  test.setTimeout(150_000)
  const old = info.outputPath('original.pdf'), updated = info.outputPath('updated.pdf')
  const report = info.outputPath('changes.json')
  for (const [path, labels] of [[old, ['Intro', 'Price 42', 'End', '']], [updated, ['Cover', 'Intro', 'Price 43', 'End', '']]] as const) {
    const doc = await PDFDocument.create()
    for (const label of labels) {
      const page = doc.addPage([420, 600])
      if (label) page.drawText(label)
      else page.drawRectangle({ x: 100, y: 100, width: 40, height: 40 })
    }
    await writeFile(path, await doc.save())
  }
  const running = await launchShell({ openFile: old, lang: 'en', onboardingSeen: true, videoDir: 'pdf-compare' })
  try {
    await running.app.evaluate(({ dialog }, destinations) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [destinations.updated] })
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: destinations.report })
    }, { updated, report })
    const page = await waitForPageWithUrl(running.app, '://pdf/')
    await expect(page.locator('.pdf-thumb')).toHaveCount(4)
    await page.getByRole('tab', { name: 'View', exact: true }).click()
    await page.getByRole('button', { name: 'Compare', exact: true }).click()
    const panel = page.locator('.pdf-compare')
    await panel.getByRole('button', { name: /Compare with another PDF/ }).click()
    await expect(panel.locator('.pdf-compare-list > li')).toHaveCount(3)
    await expect(panel).toContainText('No comparable text')
    const item = panel.locator('li').filter({ hasText: 'Page 2 → Page 3' })
    await item.locator('summary').click()
    await expect(item).toContainText('Price 42')
    await expect(item).toContainText('Price 43')
    await item.getByRole('checkbox').check()
    await panel.getByRole('button', { name: 'Export review list' }).click()
    await expect.poll(() => readFile(report, 'utf8').catch(() => '')).toContain('extracted-page-text')
    const saved = JSON.parse(await readFile(report, 'utf8'))
    expect(saved).toMatchObject({ original: 'original.pdf', revised: 'updated.pdf', equalText: false })
    expect(saved.pages.map((p: {change: string}) => p.change)).toEqual(['added', 'changed', 'unreadable'])
    expect(saved.pages[1]).toMatchObject({ reviewed: true, originalPage: 2, revisedPage: 3 })
    await panel.getByRole('button', { name: 'Swap old and new' }).click()
    const swapped = panel.locator('li').filter({ hasText: 'Page 3 → Page 2' })
    await expect(swapped.getByRole('checkbox')).toBeChecked()
    await swapped.getByRole('button').click()
    await expect.poll(() => page.evaluate(() => (window as any).__neuproseControl({ cmd: 'selection' }).result.page)).toBe(2)
    await page.screenshot({ path: info.outputPath('PDF版本比较.png') })
  } finally { await closeAndSaveVideo(running, 'pdf-compare') }
})
