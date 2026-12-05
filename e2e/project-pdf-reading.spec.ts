import { expect, test, type Page } from '@playwright/test'
import { readFile, writeFile } from 'node:fs/promises'
import { PDFDocument } from 'pdf-lib'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('reading corrections survive a cold reopen, can be removed, and leave the source PDF intact', async ({}, info) => {
  const file = info.outputPath('reading.pdf')
  const doc = await PDFDocument.create()
  const page = doc.addPage([450, 650])
  page.drawText('Header')
  page.drawText('Left column result 259.', { x: 12, y: 520, size: 12 })
  page.drawText('Right column context.', { x: 210, y: 520, size: 12 })
  const original = Buffer.from(await doc.save())
  await writeFile(file, original)
  const open = () => launchShell({ openFile: file, userDataDir: info.outputPath('profile'), lang: 'en', onboardingSeen: true, videoDir: 'pdf-reading' })
  async function pane(renderer: Page) {
    await renderer.getByRole('tab', { name: 'View', exact: true }).click()
    await renderer.getByRole('button', { name: 'Review page text' }).click()
    return renderer.locator('.pdf-reading-review')
  }
  let session = await open()
  try {
    let panel = await pane(await waitForPageWithUrl(session.app, '://pdf/'))
    const corrected = 'Left column result 259.\nRight column context.'
    await panel.getByRole('textbox').fill(corrected)
    await panel.getByRole('button', { name: 'Save local reading text' }).click()
    await expect(panel.getByRole('button', { name: 'Remove correction' })).toBeVisible()
    await closeAndSaveVideo(session, 'pdf-reading-saved')
    session = await open()
    const renderer = await waitForPageWithUrl(session.app, '://pdf/')
    panel = await pane(renderer)
    await expect(panel.getByRole('textbox')).toHaveValue(corrected)
    await panel.locator('summary').click()
    await expect(panel.locator('pre')).toContainText('Header')
    await renderer.screenshot({ path: info.outputPath('PDF阅读校正.png') })
    await panel.getByRole('button', { name: 'Remove correction' }).click()
    await expect(panel.getByRole('textbox')).toHaveValue(/Header/)
    expect((await readFile(file)).equals(original)).toBe(true)
  } finally { await closeAndSaveVideo(session, 'pdf-reading-reopened') }
})
