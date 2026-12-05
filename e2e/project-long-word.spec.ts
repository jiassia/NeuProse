import { expect, test } from '@playwright/test'
import { readFile, writeFile } from 'node:fs/promises'
import JSZip from 'jszip'
import { Document, Packer, Paragraph, TextRun, ImageRun, FootnoteReferenceRun, Table, TableRow, TableCell, InsertedTextRun, DeletedTextRun, Math as OfficeMath, MathFraction, MathRun } from 'docx'
import { launchShell, waitForPageWithUrl, closeAndSaveVideo } from './helpers'

test('mixed review decisions preserve a long Word manuscript including floating art, an equation and a citation field', async ({}, info) => {
  test.setTimeout(150000)
  const path = info.outputPath('长稿.docx'), original = info.outputPath('审阅前.docx')
  const change = { author: '审稿人', date: '2026-01-01T00:00:00Z' }
  const image = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+k1S8AAAAASUVORK5CYII=', 'base64')
  const book = new Document({
    footnotes: { 1: { children: [new Paragraph('唯一脚注：证据来自附表。')] } },
    sections: [{ children: [
      new Paragraph({ children: [new TextRun('方法。'), new InsertedTextRun({ ...change, id: 1, text: '保留的新增' })] }),
      new Paragraph({ children: [new TextRun('结果。'), new DeletedTextRun({ ...change, id: 2, text: '应当删除的旧句' })] }),
      new Paragraph({ children: [new TextRun('讨论。'), new InsertedTextRun({ ...change, id: 3, text: '不采纳的新增' })] }),
      new Paragraph({ children: [new TextRun('资料来源'), new FootnoteReferenceRun(1)] }),
      new Table({ rows: [new TableRow({ children: [new TableCell({ children: [new Paragraph('原始数据 123.45')] })] })] }),
      new Paragraph({ children: [new ImageRun({ type: 'png', data: image, transformation: { width: 24, height: 24 } })] }),
      new Paragraph({ children: [new ImageRun({ type: 'png', data: image, transformation: { width: 46, height: 35 },
        floating: { horizontalPosition: { relative: 'column', offset: 42321 }, verticalPosition: { relative: 'paragraph', offset: 92000 } } })] }),
      new Paragraph({ children: [new OfficeMath({ children: [new MathFraction({ numerator: [new MathRun('x+1')], denominator: [new MathRun('2')] })] })] }),
      new Paragraph('CITATION_PLACEHOLDER'),
      ...Array.from({ length: 14 }, (_, i) => new Paragraph({ text: '章节甲 ' + (i + 1), pageBreakBefore: true })),
    ] }, { children: Array.from({ length: 15 }, (_, i) => new Paragraph({ text: '章节乙 ' + (i + 1), pageBreakBefore: i > 0 })) }],
  })
  const fixture = await JSZip.loadAsync(await Packer.toBuffer(book))
  const citation = 'ADDIN ZOTERO_ITEM CSL_CITATION ' + JSON.stringify({ citationID: 'project-test',
    citationItems: [{ id: 'one', itemData: { id: 'one', type: 'book', title: '资料记录', author: [{ family: '王' }], issued: { 'date-parts': [[2026]] } } }],
    properties: { formattedCitation: '(王, 2026)', plainCitation: '(王, 2026)', noteIndex: 0 } })
  const inputXml = await fixture.file('word/document.xml')!.async('string')
  const run = /<w:r><w:t(?: [^>]*)?>CITATION_PLACEHOLDER<\/w:t><\/w:r>/
  expect(inputXml).toMatch(run)
  fixture.file('word/document.xml', inputXml.replace(run, () =>
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ' + citation +
    ' </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>(王, 2026)</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'))
  const bytes = await fixture.generateAsync({ type: 'nodebuffer' })
  await writeFile(path, bytes)
  await writeFile(original, bytes)
  const start = () => launchShell({ onboardingSeen: true, lang: 'en', openFile: path, videoDir: 'folder-long-word' })
  let launched = await start()
  try {
    let page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('.doc-page').first()).toContainText('方法。')
    await page.locator('.ribbon-tab', { hasText: /^Review$/ }).click()
    await page.getByRole('button', { name: 'Reviewing Pane', exact: true }).click()
    const rows = page.locator('.review-pane .review-row')
    await expect(rows).toHaveCount(3)
    for (const [text, action] of [['保留的新增', 'Accept'], ['应当删除的旧句', 'Accept'], ['不采纳的新增', 'Reject']] as const) {
      const row = rows.filter({ hasText: text })
      await row.getByText(text, { exact: true }).click()
      await expect(row).toHaveClass(/active/)
      await row.getByRole('button', { name: new RegExp(action) }).click()
    }
    await expect(rows).toHaveCount(0)
    await page.keyboard.press('ControlOrMeta+s')
    const parts = async () => JSZip.loadAsync(await readFile(path))
    await expect.poll(async () => (await (await parts()).file('word/document.xml')!.async('string')).includes('不采纳的新增')).toBe(false)
    const saved = await parts(), before = await JSZip.loadAsync(bytes)
    const xml = await saved.file('word/document.xml')!.async('string')
    for (const text of ['保留的新增', '原始数据 123.45', '章节甲 14', '章节乙 15', '<w:footnoteReference', '<w:drawing']) expect(xml).toContain(text)
    expect(xml).not.toContain('应当删除的旧句')
    expect(xml.match(/<w:sectPr\b/g)?.length).toBe(2)
    for (const protectedObject of [/<wp:anchor\b[\s\S]*?<\/wp:anchor>/, /<m:oMath>[\s\S]*?<\/m:oMath>/, /<w:instrText\b[^>]*>[^<]*ZOTERO_ITEM[^<]*<\/w:instrText>/]) {
      const originalObject = (await fixture.file('word/document.xml')!.async('string')).match(protectedObject)?.[0]
      expect(originalObject).toBeTruthy()
      expect(xml.match(protectedObject)?.[0]).toBe(originalObject)
    }
    expect(await saved.file('word/footnotes.xml')!.async('string')).toContain('证据来自附表')
    const media = Object.keys(before.files).filter(name => name.startsWith('word/media/') && !before.files[name]!.dir)
    expect(media).toHaveLength(1)
    expect(await saved.file(media[0]!)!.async('nodebuffer')).toEqual(image)
    await closeAndSaveVideo(launched, 'long-word-edited')
    launched = await start()
    page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('.doc-page').first()).toContainText('保留的新增')
    await page.screenshot({ path: info.outputPath('长稿重开.png') })
  } finally { await closeAndSaveVideo(launched, 'long-word-reopen') }
})
