import { expect, test, type Locator, type Page } from '@playwright/test'
import { readFile, writeFile } from 'node:fs/promises'
import { PDFDocument, rgb } from 'pdf-lib'
import { PNG } from 'pngjs'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

async function extractionPanel(renderer: Page) {
  await renderer.getByRole('tab', { name: 'View', exact: true }).click()
  await renderer.getByRole('button', { name: 'Extract and review' }).click()
  return renderer.getByRole('complementary', { name: 'Extract and review' })
}

async function selectRegion(renderer: Page, pane: Locator, rect: [number, number, number, number]) {
  await pane.getByRole('button', { name: 'Select region' }).click()
  const layer = renderer.locator('.pdf-page[data-page="0"] .pdf-extraction-selection')
  await expect(layer).toBeVisible()
  const page = await layer.boundingBox()
  if (!page) throw new Error('PDF selection layer did not render')
  const [x1, y1, x2, y2] = rect
  await renderer.mouse.move(page.x + page.width * x1, page.y + page.height * y1)
  await renderer.mouse.down()
  await renderer.mouse.move(page.x + page.width * x2, page.y + page.height * y2, { steps: 9 })
  await renderer.mouse.up()
}

test('table candidates can be located, corrected, confirmed and exported as numeric data', async ({ browserName: _browserName }, info) => {
  test.setTimeout(120_000)
  const source = info.outputPath('table.pdf'), output = info.outputPath('reviewed.csv')
  const fixture = await PDFDocument.create()
  const page = fixture.addPage([450, 600])
  const data = [['Metric', 'Amount (USD)', 'Share'], ['Net', '(1,234.50)', '25%'], ['Extra', '2,000', ''], ['Total', '800', '25%']]
  data.forEach((row, r) => row.forEach((text, c) => {
    if (text) page.drawText(text, { x: [54, 215, 351][c], y: 550 - r * 32, size: 12 })
  }))
  const original = Buffer.from(await fixture.save())
  await writeFile(source, original)

  const running = await launchShell({ openFile: source, lang: 'en', onboardingSeen: true, videoDir: 'pdf-extraction' })
  try {
    await running.app.evaluate(({ dialog }, target) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: target })
    }, output)
    const renderer = await waitForPageWithUrl(running.app, '://pdf/')
    const pane = await extractionPanel(renderer)
    await selectRegion(renderer, pane, [0.08, 0.045, 0.92, 0.27])
    await pane.getByRole('button', { name: 'Read cells' }).click()
    const cell = (row: number, col: number) => pane.getByRole('textbox', { name: `R${row}C${col}`, exact: true })
    await expect(cell(2, 2)).toHaveValue('(1,234.50)')
    await expect(cell(2, 3)).toHaveValue('25%')
    await expect(cell(3, 2)).toHaveValue('2,000')
    await expect(cell(3, 3)).toHaveValue('')
    await expect(cell(3, 3).locator('../..')).toHaveAttribute('data-uncertain', 'true')
    await expect(pane.getByText('The last-row totals differ in columns 2.')).toBeVisible()
    await pane.getByRole('button', { name: 'R2C2', exact: true }).click()
    const mark = renderer.locator('.pdf-page[data-page="0"] > .pdf-extraction-mark')
    const first = await mark.boundingBox()
    expect(first?.width).toBeGreaterThan(0)
    await pane.getByRole('button', { name: 'R3C3', exact: true }).click()
    const second = await mark.boundingBox()
    expect(second!.x).toBeGreaterThan(first!.x)
    expect(second!.y).toBeGreaterThan(first!.y)
    await cell(4, 2).fill('765.50')
    await expect(pane.getByText('The last-row totals differ in columns 2.')).toHaveCount(0)
    const exportButton = pane.getByRole('button', { name: 'Export reviewed CSV' })
    const workbookButton = pane.getByRole('button', { name: 'Export to a new Excel worksheet' })
    await expect(exportButton).toBeDisabled()
    await expect(workbookButton).toBeDisabled()
    for (const checkbox of await pane.getByRole('checkbox').all()) await checkbox.check()
    await expect(exportButton).toBeEnabled()
    await cell(4, 2).fill('765.5')
    await expect(exportButton).toBeDisabled()
    await pane.getByRole('checkbox', { name: 'Confirm R4C2' }).check()
    await exportButton.click()
    await expect.poll(() => readFile(output, 'utf8').catch(() => '')).toBe(
      '\uFEFF"Metric","Amount (USD)","Share"\r\n"Net",-1234.5,0.25\r\n"Extra",2000,""\r\n"Total",765.5,0.25\r\n',
    )
    const workbook = info.outputPath('reviewed.xlsx')
    await running.app.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath })
    }, workbook)
    await workbookButton.click()
    await expect(renderer.getByText(workbook + ' · PDF', { exact: false })).toBeVisible()
    const before = await JSZip.loadAsync(await readFile(workbook))
    const sheet = await before.file('xl/worksheets/sheet1.xml')!.async('string')
    expect(sheet).toMatch(/r="B2"[^>]*>\s*<v>-1234\.5<\/v>/)
    expect(sheet).toMatch(/r="C2"[^>]*>\s*<v>0\.25<\/v>/)
    await workbookButton.click()
    await expect(renderer.getByText(workbook + ' · PDF 2', { exact: false })).toBeVisible()
    const after = await JSZip.loadAsync(await readFile(workbook))
    expect(await after.file('xl/worksheets/sheet1.xml')!.async('string')).toBe(sheet)
    expect(await after.file('xl/workbook.xml')!.async('string')).toContain('name="PDF 2"')
    expect(await after.file('xl/worksheets/sheet2.xml')!.async('string')).toContain('-1234.5')
    await running.app.evaluate(({ dialog }, target) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: target })
    }, source)
    await exportButton.click()
    await expect(renderer.getByText('The export destination cannot be the source PDF.')).toBeVisible()
    expect((await readFile(source)).equals(original)).toBe(true)
    await renderer.screenshot({ path: info.outputPath('PDF表格复核.png') })
  } finally { await closeAndSaveVideo(running, 'pdf-reviewed-table') }
})

test('two photo-only feedback regions retain separate images, anchors and states', async ({ browserName: _browserName }, info) => {
  test.setTimeout(120_000)
  const source = info.outputPath('scanned.pdf'), output = info.outputPath('feedback.json')
  const manuscript = info.outputPath('draft.md'), manuscriptText = '# Results\n\nOriginal study paragraph.\n'
  await writeFile(manuscript, manuscriptText)
  const fixture = await PDFDocument.create()
  const scan = new PNG({ width: 280, height: 230 })
  scan.data.fill(255)
  for (let x = 20; x < 225; x++) {
    const y = Math.round(55 + 9 * Math.sin(x / 9))
    for (let w = 0; w < 4; w++) scan.data.fill(35, ((y + w) * scan.width + x) * 4, ((y + w) * scan.width + x) * 4 + 3)
  }
  const image = await fixture.embedPng(PNG.sync.write(scan))
  const page = fixture.addPage([440, 600])
  page.drawImage(image, { x: 35, y: 430, width: 140, height: 115 })
  page.drawImage(image, { x: 235, y: 385, width: 140, height: 115 })
  page.drawRectangle({ x: 235, y: 465, width: 130, height: 3, color: rgb(0.2, 0.2, 0.7) })
  const original = Buffer.from(await fixture.save())
  await writeFile(source, original)
  const running = await launchShell({ openFile: source, lang: 'en', onboardingSeen: true, videoDir: 'pdf-extraction' })
  try {
    await running.app.evaluate(({ dialog }, target) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: target })
    }, output)
    const renderer = await waitForPageWithUrl(running.app, '://pdf/')
    const pane = await extractionPanel(renderer)
    await pane.getByRole('button', { name: 'Scanned feedback' }).click()
    await selectRegion(renderer, pane, [0.075, 0.085, 0.415, 0.29])
    const first = pane.getByRole('article').first()
    await expect(first.getByRole('img')).toBeVisible()
    await first.getByLabel('Manual transcription').fill('Check the sample size.')
    await first.getByLabel('Manuscript file and paragraph').fill('draft.md / Results / paragraph 1')
    await first.getByLabel('Review status').selectOption('modified')
    await selectRegion(renderer, pane, [0.52, 0.16, 0.88, 0.36])
    const second = pane.getByRole('article').nth(1)
    await second.getByLabel('Manual transcription').fill('Incorrect guess')
    await second.getByRole('checkbox', { name: 'Unreadable' }).check()
    await expect(second.getByLabel('Manual transcription')).toHaveValue('')
    await second.getByLabel('Manuscript file and paragraph').fill('draft.md / Results / paragraph 2')
    const mark = renderer.locator('.pdf-page[data-page="0"] > .pdf-extraction-mark')
    await second.getByRole('button', { name: 'Show source region' }).click()
    const secondX = (await mark.boundingBox())!.x
    await first.getByRole('button', { name: 'Show source region' }).click()
    expect((await mark.boundingBox())!.x).toBeLessThan(secondX)
    await selectRegion(renderer, pane, [0.12, 0.09, 0.36, 0.275])
    await expect(pane.getByRole('article')).toHaveCount(3)
    await pane.getByRole('article').nth(2).getByRole('button', { name: 'Delete item' }).click()
    await second.getByRole('button', { name: 'Show source region' }).click()
    await pane.getByRole('button', { name: 'Export feedback JSON' }).click()
    await expect.poll(() => readFile(output, 'utf8').catch(() => '')).toContain('pdf-user-space')
    const report = JSON.parse(await readFile(output, 'utf8'))
    expect(report.items).toHaveLength(2)
    expect(report.items[0]).toMatchObject({ page: 1, status: 'modified', target: 'draft.md / Results / paragraph 1', transcription: 'Check the sample size.' })
    expect(report.items[1]).toMatchObject({ page: 1, status: 'pending', target: 'draft.md / Results / paragraph 2', transcription: null, unreadable: true })
    expect(report.items[0].rect).not.toEqual(report.items[1].rect)
    for (const item of report.items) {
      const crop = PNG.sync.read(Buffer.from(item.image.split(',')[1], 'base64'))
      expect(crop.width).toBeGreaterThan(200)
      expect(crop.data.some((byte, i) => i % 4 !== 3 && byte < 200)).toBe(true)
    }
    expect(await readFile(manuscript, 'utf8')).toBe(manuscriptText)
    expect((await readFile(source)).equals(original)).toBe(true)
    await renderer.screenshot({ path: info.outputPath('PDF扫描批注.png') })
  } finally { await closeAndSaveVideo(running, 'pdf-scan-feedback') }
})
