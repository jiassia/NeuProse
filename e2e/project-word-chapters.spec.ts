import { expect, test, type Page } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { Document, HeadingLevel, Packer, Paragraph, Table, TableCell, TableRow } from 'docx'
import JSZip from 'jszip'
import { join } from 'node:path'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('native chapter card stays with a renamed and reordered heading across cold reopen', async ({}, info) => {
  test.setTimeout(240_000)
  const path = info.outputPath('章节卡.docx')
  await writeFile(path, await Packer.toBuffer(new Document({ sections: [{ children: [
    new Paragraph({ heading: HeadingLevel.HEADING_1, text: 'Intro' }), new Paragraph('Original introduction'),
    new Paragraph({ heading: HeadingLevel.HEADING_1, text: 'Methods' }),
    new Table({ rows: [new TableRow({ children: [new TableCell({ children: [new Paragraph('Methods evidence 42')] })] })] }),
  ] }] })))
  const profile = info.outputPath('profile')
  await mkdir(profile, { recursive: true })
  const model = createAgentScriptedProvider({ nativePlans: [{
    marker: 'Draft only the selected chapter', goal: 'revise the introduction', tools: [
      { name: 'read_blocks', input: { startBlockIndex: 3, endBlockIndex: 3 } },
      { name: 'replace_selection', input: { html: 'Revised introduction only.' } },
    ], completionText: 'CHAPTER_DRAFTED',
  }] })
  const port = await model.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  const start = () => launchShell({ openFile: path, lang: 'en', userDataDir: profile, onboardingSeen: true, videoDir: 'word-chapters' })
  const openCards = async (page: Page) => {
    await expect(page.locator('.doc-page h1').first()).toBeVisible()
    await page.locator('[role="tab"][data-tab="view"]').click()
    const pane = page.locator('.nav-pane')
    if (!(await pane.isVisible())) await page.locator('.rb-big').filter({ hasText: /^Navigation Pane$/ }).click()
    await pane.getByRole('tab', { name: 'Chapter cards' }).click()
    return pane
  }
  let launched = await start()
  try {
    let page = await waitForPageWithUrl(launched.app, '://docs/')
    let pane = await openCards(page)
    await pane.getByRole('combobox').selectOption({ label: 'Methods' })
    const notes = 'Compare both cohorts.\nSource: materials/cohort.xlsx. Target: 400 words.'
    await pane.getByRole('textbox', { name: /Goal, summary/ }).fill(notes)
    await pane.getByLabel('Chapter complete').check()
    const heading = page.locator('.doc-page h1').filter({ hasText: 'Methods' }).first()
    await heading.dblclick()
    await expect.poll(() => page.evaluate(() => window.getSelection()?.toString())).toBe('Methods')
    await page.keyboard.insertText('Approach')
    await expect(heading).toHaveCount(0)
    await expect(page.locator('.doc-page h1').filter({ hasText: /^Approach$/ }).first()).toBeVisible()
    await expect(pane.getByRole('textbox', { name: /Goal, summary/ })).toHaveValue(notes)
    await pane.getByRole('tab', { name: 'Headings' }).click()
    const rows = pane.locator('.nav-row')
    const transfer = await page.evaluateHandle(() => new DataTransfer())
    const box = await rows.first().boundingBox()
    if (!box) throw new Error('Missing first heading')
    await rows.nth(1).dispatchEvent('dragstart', { dataTransfer: transfer })
    await rows.first().dispatchEvent('dragover', { dataTransfer: transfer, clientX: box.x + 3, clientY: box.y + 1 })
    await rows.first().dispatchEvent('drop', { dataTransfer: transfer })
    await expect(rows.first()).toContainText('Approach')
    await page.keyboard.press('ControlOrMeta+s')
    await expect.poll(async () => {
      const zip = await JSZip.loadAsync(await readFile(path))
      return zip.file('word/comments.xml')?.async('string')
    }).toContain('materials/cohort.xlsx')
    const zip = await JSZip.loadAsync(await readFile(path))
    const xml = await zip.file('word/document.xml')!.async('string')
    expect(xml).toContain('NPChapter_')
    expect(xml.indexOf('Approach')).toBeLessThan(xml.indexOf('Methods evidence 42'))
    expect(xml.indexOf('Methods evidence 42')).toBeLessThan(xml.indexOf('Original introduction'))
    await closeAndSaveVideo(launched, 'chapter-saved')
    launched = await start()
    page = await waitForPageWithUrl(launched.app, '://docs/')
    pane = await openCards(page)
    await pane.getByRole('combobox').selectOption({ label: 'Approach' })
    await expect(pane.getByRole('textbox', { name: /Goal, summary/ })).toHaveValue(notes)
    await expect(pane.getByLabel('Chapter complete')).toBeChecked()
    await page.screenshot({ path: info.outputPath('章节卡重开.png') })
    await pane.getByRole('combobox').selectOption({ label: 'Intro' })
    await expect(pane.getByRole('textbox', { name: /Goal, summary/ })).toHaveValue('')
    await pane.getByRole('button', { name: 'Draft this chapter' }).click()
    const composer = page.locator('.ai-dock .ai-v3-textarea')
    await expect(composer).toHaveValue(/Draft only the selected chapter/)
    await composer.press('Enter')
    await expect(page.locator('.doc-page p').filter({ hasText: 'Revised introduction only.' }).first()).toBeVisible({ timeout: 60000 })
    await page.keyboard.press('ControlOrMeta+s')
    await expect.poll(async () => (await JSZip.loadAsync(await readFile(path))).file('word/document.xml')!.async('string')).toContain('Revised introduction only.')
    const revised = (await JSZip.loadAsync(await readFile(path))).file('word/document.xml')!
    const revisedXml = await revised.async('string')
    expect(revisedXml).toContain('Methods evidence 42')
    expect(revisedXml).toContain('Approach')
    expect(revisedXml).toContain('NPChapter_')
  } finally { await closeAndSaveVideo(launched, 'chapter-reopened'); await model.close() }
})
