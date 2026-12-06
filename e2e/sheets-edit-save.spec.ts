import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import JSZip from 'jszip'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { ElectronApplication, Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, screenshotPath } from './helpers'
import { sheetCsvToXlsxBuffer } from '../packages/xlsx-gateway/src/gateway/csv-import-xlsx'

async function waitForWorkbook(page: Page): Promise<void> {

  await page.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
    timeout: 30_000,
  })

  await page.waitForTimeout(1_500)
}

async function cellA1(page: Page): Promise<{ x: number; y: number }> {
  const grid = await page.evaluate(() => {
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
    }
    return null
  })
  if (!grid) throw new Error('worksheet canvas not found')
  return { x: grid.x + 46 + 43, y: grid.y + 24 + 12 }
}

async function expectActiveCell(page: Page, app: ElectronApplication, text: string) {
  await app.evaluate(({ clipboard }) => clipboard.clear())
  await page.keyboard.press('ControlOrMeta+c')
  await expect.poll(() => app.evaluate(({ clipboard }) => clipboard.readText().trim())).toBe(text)
}

async function sheetXml(workbookPath: string): Promise<string> {
  const archive = await JSZip.loadAsync(await readFile(workbookPath))
  return archive.file('xl/worksheets/sheet1.xml')!.async('string')
}

test.describe('sheets: edit and save an external workbook', () => {
  test('cell edit round-trips through save and reopen', async () => {
    test.setTimeout(180_000)
    const scratch = await mkdtemp(join(tmpdir(), 'neuprose-sheets-e2e-'))
    const workbook = join(scratch, 'edit-save.xlsx')
    await writeFile(workbook, await sheetCsvToXlsxBuffer('Item,Value\nOriginal,10'))

    const first = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-edit-save',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(first.app, '://sheets/')
      await waitForWorkbook(sheets)

      const a1 = await cellA1(sheets)
      await sheets.mouse.click(a1.x, a1.y)
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('A1')

      await sheets.keyboard.type('Hello', { delay: 50 })
      await sheets.keyboard.press('Enter')

      await sheets.mouse.click(a1.x, a1.y)
      await expectActiveCell(sheets, first.app, 'Hello')
      await sheets.screenshot({ path: screenshotPath('sheets-edited') })

      await first.app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })
      await expect.poll(() => sheetXml(workbook), { timeout: 15_000 }).toContain('Hello')

      expect(await sheetXml(workbook)).toContain('<v>10</v>')
    } finally {
      await closeAndSaveVideo(first, 'sheets-edit-save')
    }

    const second = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-reopen',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(second.app, '://sheets/')
      await waitForWorkbook(sheets)

      const a1 = await cellA1(sheets)
      await sheets.mouse.click(a1.x, a1.y)
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('A1')
      await expectActiveCell(sheets, second.app, 'Hello')
      await sheets.screenshot({ path: screenshotPath('sheets-reopened') })
    } finally {
      await closeAndSaveVideo(second, 'sheets-reopen')
    }
  })
})
