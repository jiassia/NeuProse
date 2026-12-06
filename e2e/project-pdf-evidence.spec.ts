import { expect, test, type Locator, type Page } from '@playwright/test'
import { readFile, writeFile } from 'node:fs/promises'
import { PDFDocument } from 'pdf-lib'
import { PNG } from 'pngjs'
import type { ControlRequest, ControlReply } from '../apps/pdf/src/renderer/control'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

async function readingPane(renderer: Page) {
  await renderer.getByRole('tab', { name: 'View', exact: true }).click()
  await renderer.getByRole('button', { name: 'Review page text' }).click()
  return renderer.locator('.pdf-reading-review')
}

async function find(renderer: Page, term: string) {
  const field = renderer.locator('.pdf-search-input')
  if (!(await field.isVisible())) await renderer.keyboard.press('Control+f')
  await field.fill(term)
  return renderer.locator('.pdf-search-count')
}

async function chooseRegion(renderer: Page, pane: Locator, region: [number, number, number, number]) {
  await pane.getByRole('button', { name: 'Select region' }).click()
  const layer = renderer.locator('.pdf-page[data-page="0"] .pdf-extraction-selection')
  await expect(layer).toBeVisible()
  const box = (await layer.boundingBox())!
  const [left, top, right, bottom] = region
  await renderer.mouse.move(box.x + box.width * left, box.y + box.height * top)
  await renderer.mouse.down()
  await renderer.mouse.move(box.x + box.width * right, box.y + box.height * bottom, { steps: 9 })
  await renderer.mouse.up()
}

test('two-column PDF reading stays in column order, reports unread scans, and invalidates a correction after replacement', async ({}, info) => {
  test.setTimeout(120000)
  const path = info.outputPath('双栏论文.pdf')
  const fixture = await PDFDocument.create()
  const left = ['Left begins with the trial.', 'The follow-up was monthly.', 'The final cohort was stable.']
  const right = ['Right begins with context.', 'The control period was brief.', 'The limitations follow here.']
  const page = fixture.addPage([500, 600])
  page.drawText('Results and discussion', { x: 34, y: 565, size: 18 })
  for (const [index, content] of left.entries()) {
    page.drawText(content, { x: 36, y: 510 - index * 23, size: 12 })
    page.drawText(right[index]!, { x: 275, y: 510 - index * 23, size: 12 })
  }
  page.drawText('Journal footer', { x: 34, y: 35, size: 9 })
  const image = new PNG({ width: 160, height: 120 })
  image.data.fill(255)
  const scan = await fixture.embedPng(PNG.sync.write(image))
  fixture.addPage([500, 600]).drawImage(scan, { x: 100, y: 430, width: 150, height: 95 })
  const original = Buffer.from(await fixture.save())
  await writeFile(path, original)
  const launch = () => launchShell({ openFile: path, userDataDir: info.outputPath('profile'), lang: 'en', onboardingSeen: true, videoDir: 'pdf-evidence' })
  let opened = await launch()
  try {
    let renderer = await waitForPageWithUrl(opened.app, '://pdf/')
    let pane = await readingPane(renderer)
    const text = pane.getByRole('textbox')
    await expect(text).toHaveValue(new RegExp(left.concat(right).map(line => line.replace('.', '\\.')).join('\\s+')))
    await renderer.screenshot({ path: info.outputPath('双栏阅读顺序.png') })
    const jump = async (page: number) => renderer.evaluate(page => {
      const control = (window as unknown as { __neuproseControl: (req: ControlRequest) => ControlReply }).__neuproseControl
      return control({ cmd: 'goto', target: { kind: 'pdf', page } })
    }, page)
    expect(await jump(2)).toMatchObject({ status: 'ok' })
    await expect(pane.getByText('Partially read. This scanned page has no reliable text yet.')).toBeVisible()
    expect(await jump(1)).toMatchObject({ status: 'ok' })
    await expect(text).toHaveValue(/Left begins/)
    await text.fill([...left, ...right, 'Reviewed reading token 261.'].join('\n'))
    await pane.getByRole('button', { name: 'Save local reading text' }).click()
    await expect(pane.getByRole('button', { name: 'Remove correction' })).toBeVisible()
    await expect(await find(renderer, 'Reviewed reading token 261')).toHaveText('1 / 1')
    await expect(await find(renderer, 'Journal footer')).toHaveText('No results')
    expect(await readFile(path)).toEqual(original)
    await closeAndSaveVideo(opened, 'pdf-evidence-reviewed')

    const replacement = await PDFDocument.create()
    replacement.addPage([500, 600]).drawText('Replacement edition 307.', { x: 32, y: 550, size: 16 })
    await writeFile(path, await replacement.save())
    opened = await launch()
    renderer = await waitForPageWithUrl(opened.app, '://pdf/')
    pane = await readingPane(renderer)
    await expect(pane.getByText('The file version changed. Review the page again.')).toBeVisible()
    await expect(pane.getByRole('textbox')).toHaveValue(/Replacement edition 307/)
    await expect(await find(renderer, 'Reviewed reading token 261')).toHaveText('No results')
  } finally { await closeAndSaveVideo(opened, 'pdf-evidence-replacement') }
})

test('regional OCR shows evidence and failure, then locates corrected text after reopening', async ({}, info) => {
  test.skip(process.platform !== 'win32', 'Uses the installed Windows OCR helper and its documented lack of confidence scores.')
  test.setTimeout(120000)
  const path = info.outputPath('区域证据.pdf')
  const fixture = await PDFDocument.create()
  const page = fixture.addPage([440, 600])
  page.drawText('Evidence 259', { x: 49, y: 507, size: 23 })
  const original = await fixture.save()
  await writeFile(path, original)
  const launch = () => launchShell({ openFile: path, userDataDir: info.outputPath('profile'), lang: 'en', onboardingSeen: true, videoDir: 'pdf-region-ocr' })
  const openFeedback = async (renderer: Page) => {
    await renderer.getByRole('tab', { name: 'View', exact: true }).click()
    await renderer.getByRole('button', { name: 'Extract and review' }).click()
    const pane = renderer.getByRole('complementary', { name: 'Extract and review' })
    await pane.getByRole('button', { name: 'Scanned feedback' }).click()
    return pane
  }
  let opened = await launch()
  try {
    let renderer = await waitForPageWithUrl(opened.app, '://pdf/')
    let pane = await openFeedback(renderer)
    await chooseRegion(renderer, pane, [0.075, 0.08, 0.465, 0.192])
    const first = pane.getByRole('article').first()
    await expect(first.getByRole('img')).toBeVisible()
    await first.getByRole('button', { name: 'Recognize selected region' }).click()
    await expect(first.getByRole('button', { name: /Evidence 259/i })).toBeVisible({ timeout: 30000 })
    await expect(first.getByText('Some OCR results need review. Check the original image.')).toBeVisible()
    await first.getByRole('button', { name: /Evidence 259/i }).click()
    await expect(renderer.locator('.pdf-page[data-page="0"] > .pdf-extraction-mark')).toBeVisible()
    await chooseRegion(renderer, pane, [0.54, 0.08, 0.90, 0.19])
    const second = pane.getByRole('article').nth(1)
    await second.getByRole('button', { name: 'Recognize selected region' }).click()
    await expect(second.getByText('No reliable text was recognized. Transcribe from the selected image.')).toBeVisible()
    await first.getByLabel('Manual transcription').fill('Confirmed regional evidence 261')
    await first.getByLabel('Manuscript file and paragraph').fill('draft.md / Results')
    await first.getByLabel('Review status').selectOption('modified')
    await first.getByRole('button', { name: 'Save for search' }).click()
    await expect(first.getByText('Reviewed', { exact: true })).toBeVisible()
    await second.getByLabel('Manual transcription').fill('unconfirmed guess 987')
    await second.getByRole('checkbox', { name: 'Unreadable' }).check()
    await second.getByLabel('Manuscript file and paragraph').fill('draft.md / Appendix')
    await second.getByRole('button', { name: 'Save', exact: true }).click()
    await expect(second.getByText('Reviewed', { exact: true })).toBeVisible()
    await expect(await find(renderer, 'Confirmed regional evidence 261')).toHaveText('1 / 1')
    await expect(renderer.locator('.pdf-page[data-page="0"] .pdf-search-hit')).toBeVisible()
    await renderer.screenshot({ path: info.outputPath('区域识别与纠正.png') })
    await closeAndSaveVideo(opened, 'pdf-region-ocr-corrected')
    opened = await launch()
    renderer = await waitForPageWithUrl(opened.app, '://pdf/')
    pane = await openFeedback(renderer)
    const restored = pane.getByRole('article').first()
    await expect(restored.getByLabel('Manuscript file and paragraph')).toHaveValue('draft.md / Results')
    await expect(restored.getByLabel('Review status')).toHaveValue('modified')
    const unreadable = pane.getByRole('article').nth(1)
    await expect(unreadable.getByRole('checkbox', { name: 'Unreadable' })).toBeChecked()
    await expect(unreadable.getByLabel('Manual transcription')).toHaveValue('')
    await expect(unreadable.getByLabel('Manuscript file and paragraph')).toHaveValue('draft.md / Appendix')
    await expect(await find(renderer, 'unconfirmed guess 987')).toHaveText('No results')
    await expect(restored.getByLabel('Manual transcription')).toHaveValue('Confirmed regional evidence 261')
    await restored.getByRole('button', { name: 'Show source region' }).click()
    await expect(restored.getByRole('img')).toBeVisible()
    await expect(await find(renderer, 'Confirmed regional evidence 261')).toHaveText('1 / 1')
    expect(await readFile(path)).toEqual(Buffer.from(original))
    await closeAndSaveVideo(opened, 'pdf-region-ocr-reopened')
    const replacement = await PDFDocument.create()
    replacement.addPage([440, 600]).drawText('Replacement region.', { x: 45, y: 502, size: 19 })
    await writeFile(path, await replacement.save())
    opened = await launch()
    renderer = await waitForPageWithUrl(opened.app, '://pdf/')
    pane = await openFeedback(renderer)
    await expect(pane.getByText('The file version changed. Review the page again.')).toBeVisible()
    await expect(pane.getByRole('article')).toHaveCount(0)
    await expect(await find(renderer, 'Confirmed regional evidence 261')).toHaveText('No results')
  } finally { await closeAndSaveVideo(opened, 'pdf-region-ocr-replacement') }
})
