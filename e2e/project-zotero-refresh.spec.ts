import { expect, test } from '@playwright/test'
import { readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { parseDocx, saveDocx } from '@neuprose/docx-engine'
import JSZip from 'jszip'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('installed Zotero refreshes two real library items and preserves an unrelated native field after reopening', async ({}, info) => {
  test.skip(!process.env.NEUPROSE_ZOTERO_FIXTURE, 'Requires a dedicated running Zotero profile containing two synthetic items.')
  test.setTimeout(120000)
  const { localUserKey, items } = JSON.parse(await readFile(process.env.NEUPROSE_ZOTERO_FIXTURE!, 'utf8'))
  const nativeField = (code: string, display: string) => '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ' +
    code.replace(/&/g,'&amp;').replace(/</g,'&lt;') + ' </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>' +
    display + '</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
  const body = items.map((item: { id: number; key: string }, index: number) => nativeField('ADDIN ZOTERO_ITEM CSL_CITATION ' +
    JSON.stringify({ citationID: 'neuInterop' + index, properties: { formattedCitation: 'OLD' + index, plainCitation: 'OLD' + index, noteIndex: 0 },
      citationItems: [{ id: item.id, uris: ['http://zotero.org/users/local/' + localUserKey + '/items/' + item.key] }],
      schema: 'https://github.com/citation-style-language/schema/raw/master/csl-citation.json' }), 'OLD' + index)).join('')
  const parsed = await parseDocx(await buildDocx({ bodyXml: body + nativeField('DOCPROPERTY InteropMarker', 'Keep me') }))
  const data = '<data data-version="3" zotero-version="7.0"><session id="neuprose-interop"/><style id="http://www.zotero.org/styles/apa" locale="en-US" hasBibliography="1" bibliographyStyleHasBeenSet="0"/><prefs><pref name="fieldType" value="Field"/></prefs></data>'
  const bytes = await saveDocx(parsed, parsed.blocks.filter(block => !block.hidden).map(block => ({ kind: 'original', docxIndex: block.docxIndex! })), { zoteroDocumentData: data })
  const path = join(info.outputPath(''), '实测引用.docx')
  await writeFile(path, bytes)
  const launch = () => launchShell({ openFile: path, userDataDir: info.outputPath('profile'), lang: 'en', onboardingSeen: true, videoDir: 'zotero-refresh' })
  let session = await launch()
  try {
    for (let i = 0; i < 2; i++) {
      const page = await waitForPageWithUrl(session.app, '://docs/')
      await expect(page.locator('.tiptap').first()).toContainText('Keep me')
      const reply = await page.evaluate(() => (window as any).desktop.zoteroCommand('refresh'))
      expect(reply, JSON.stringify(reply)).toMatchObject({ ok: true })
      await expect(page.locator('.tiptap').first()).toContainText('2025')
      await expect(page.locator('.tiptap').first()).not.toContainText('OLD')
      await page.getByText('Keep me', { exact: true }).first().click()
      await page.keyboard.press('ControlOrMeta+s')
      await expect.poll(async () => (await JSZip.loadAsync(await readFile(path))).file('word/document.xml')!.async('string'), { timeout: 20000 }).toContain('2025')
      await expect.poll(async () => (await parseDocx(await readFile(path))).zoteroDocumentData).toContain('Field')
      if (i === 0) { await closeAndSaveVideo(session, 'zotero-first-refresh'); session = await launch() }
    }
    const word = await (await JSZip.loadAsync(await readFile(path))).file('word/document.xml')!.async('string')
    for (const item of items) expect(word).toContain(item.key)
    expect(word).toContain('DOCPROPERTY InteropMarker')
    expect(word).toContain('2025')
  } finally { await closeAndSaveVideo(session, 'zotero-refresh') }
})
