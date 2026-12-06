import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { defaultAiSettings } from '@neuprose/ai-provider'
import { expect, test, type Locator } from '@playwright/test'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'
import { CompletionEndpoint } from './markdown-inline-completion-helpers'

const wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const relationships = 'http://schemas.openxmlformats.org/package/2006/relationships'
const marker = '可编辑边界检查'
const manual = '继续'
const chinese = '我们将在每次复核结束以后补齐图表说明并登记观察结果，同时检查分页、列宽和原始数据的对应关系。'.repeat(2)
const noSpaces = 'WorkingDocumentInlinePreviewABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789'.repeat(3)

async function boundsFixture(columns: number, spacers: number, secondPage: boolean): Promise<Buffer> {
  const file = new JSZip()
  file.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  file.file('_rels/.rels', `<Relationships xmlns="${relationships}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`)
  const filler = Array.from({ length: spacers }, (_, i) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="exact"/></w:pPr><w:r><w:t>校对记录 ${i + 1}</w:t></w:r></w:p>`).join('')
  const firstPage = secondPage ? '<w:p><w:r><w:t>前页的独立内容</w:t><w:br w:type="page"/></w:r></w:p>' : ''
  file.file('word/document.xml', `<w:document xmlns:w="${wordNs}"><w:body>${firstPage}${filler}` +
    `<w:p><w:pPr><w:jc w:val="right"/><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:t>${marker}</w:t></w:r></w:p>` +
    `<w:sectPr><w:pgSz w:w="9000" w:h="7200"/><w:pgMar w:top="750" w:right="1200" w:bottom="750" w:left="1200"/>` +
    `<w:cols w:num="${columns}" w:space="520"/></w:sectPr></w:body></w:document>`)
  return file.generateAsync({ type: 'nodebuffer' })
}

async function editorGeometry(target: Locator) {
  return target.evaluate(element => {
    const paper = element.closest<HTMLElement>('.doc-page.ProseMirror')!
    const zoom = Number.parseFloat(getComputedStyle(paper.closest('.doc-zoom')!).zoom) || 1
    const style = getComputedStyle(paper)
    const paperBox = paper.getBoundingClientRect()
    const paragraph = element.getBoundingClientRect()
    const gap = Array.from(paper.querySelectorAll('.page-gap')).map(el => el.getBoundingClientRect())
      .filter(rect => rect.bottom <= paragraph.top + 2).at(-1)
    const paddingTop = Number.parseFloat(style.paddingTop), paddingBottom = Number.parseFloat(style.paddingBottom)
    const bodyTop = gap?.bottom ?? paperBox.top + paddingTop * zoom
    const range = window.getSelection()!.getRangeAt(0).getBoundingClientRect()
    return {
      zoom, caret: range.left, paperWidth: paperBox.width,
      pageGaps: paper.querySelectorAll('.page-gap').length,
      documentText: paper.innerText,
      bodyWidth: paperBox.width - (Number.parseFloat(style.paddingLeft) + Number.parseFloat(style.paddingRight)) * zoom,
      bodyTop,
      // The fixture's paper height is 7,200 twips (480 CSS pixels).
      bodyBottom: bodyTop + (480 - paddingTop - paddingBottom) * zoom,
      paragraph: { left: paragraph.left, right: paragraph.right, top: paragraph.top, bottom: paragraph.bottom, width: paragraph.width },
    }
  })
}

for (const fixture of [
  { name: 'long Chinese suggestion at the lower right edge', columns: 1, spacers: 11, zoom: false, candidate: chinese },
  { name: 'long Chinese suggestion near the bottom of a later page', columns: 1, spacers: 11, zoom: false, candidate: chinese, secondPage: true },
  { name: 'unbroken suggestion inside a zoomed narrow column', columns: 2, spacers: 0, zoom: true, candidate: noSpaces },
]) {
  test(`Word fits ${fixture.name} without changing layout or disk state`, async () => {
    const info = test.info()
    const endpoint = new CompletionEndpoint()
    const file = info.outputPath('bounds.docx')
    const profile = info.outputPath('profile')
    const candidate = fixture.candidate
    endpoint.fallback = { kind: 'hold' }
    await mkdir(profile, { recursive: true })
    const settings = defaultAiSettings()
    settings.customEndpoints = [{ id: 'bounds', name: 'Bounds regression', apiKey: '', model: 'bounds-fixture', baseUrl: await endpoint.listen() }]
    settings.completion = { enabled: true, provider: 'custom', customEndpointId: 'bounds', model: 'bounds-fixture', thinking: 'auto' }
    await writeFile(join(profile, 'ai-settings.json'), JSON.stringify(settings))
    await writeFile(file, await boundsFixture(fixture.columns, fixture.spacers, !!fixture.secondPage))
    const app = await launchShell({ userDataDir: profile, openFile: file, onboardingSeen: true, lang: 'zh',
      settings: { restoreLastSession: false }, videoDir: 'docs-inline-completion-bounds' })
    try {
      const page = await waitForPageWithUrl(app.app, '://docs/')
      const target = page.locator('.doc-live .doc-page.ProseMirror p', { hasText: marker }).first()
      const ghost = page.locator('.neuprose-inline-completion-ghost')
      await expect(target).toBeVisible()
      if (fixture.zoom) await page.locator('.zoom-slider').press('ArrowRight')
      await target.click()
      await page.keyboard.press('End')
      await page.keyboard.insertText(manual)
      await expect(target).toHaveText(marker + manual)
      await expect.poll(() => endpoint.held.length).toBe(1)
      let stableSince = 0
      let lastGeometry = ''
      await expect.poll(async () => {
        const geometry = JSON.stringify(await editorGeometry(target))
        if (geometry !== lastGeometry) { lastGeometry = geometry; stableSince = Date.now() }
        return Date.now() - stableSince >= 300
      }, { intervals: [100, 150, 200] }).toBe(true)
      const before = await editorGeometry(target)
      if (fixture.secondPage) expect(before.pageGaps).toBeGreaterThan(0)
      expect(Math.abs(before.caret - before.paragraph.right)).toBeLessThan(8)
      if (fixture.spacers) expect(before.bodyBottom - before.paragraph.bottom).toBeLessThan(24)
      if (fixture.columns > 1) expect(before.paragraph.width).toBeLessThan(before.bodyWidth * 0.65)
      if (fixture.zoom) expect(before.zoom).toBeGreaterThan(1)
      expect(endpoint.finishHeld(0, candidate)).toBe(true)
      await expect(ghost).toBeVisible()
      const bbox = await ghost.boundingBox()
      expect(bbox).not.toBeNull()
      const { glyphs, rows } = await ghost.evaluate(element => {
        const text = document.createTreeWalker(element, NodeFilter.SHOW_TEXT).nextNode()!
        const length = text.textContent!.length
        const all = Array.from({ length }, (_, offset) => {
          const range = document.createRange()
          range.setStart(text, offset)
          range.setEnd(text, offset + 1)
          const { left, right, top, bottom } = range.getBoundingClientRect()
          return { offset, left, right, top, bottom }
        })
        const rows: { top: number; bottom: number }[] = []
        for (const { top, bottom } of [...all].sort((a, b) => a.top - b.top)) {
          const lastRow = rows.at(-1)
          if (lastRow && top - lastRow.top < 4) lastRow.bottom = Math.max(lastRow.bottom, bottom)
          else rows.push({ top, bottom })
        }
        return { glyphs: [all[0]!, all[Math.floor(length / 2)]!, all[length - 1]!], rows }
      })
      const after = await editorGeometry(target)
      expect(after).toEqual(before)
      expect(bbox!.x).toBeGreaterThanOrEqual(after.paragraph.left - 1)
      expect(bbox!.x + bbox!.width).toBeLessThanOrEqual(after.paragraph.right + 1)
      expect(bbox!.y).toBeGreaterThanOrEqual(after.bodyTop - 1)
      expect(bbox!.y + bbox!.height).toBeLessThanOrEqual(after.bodyBottom + 1)
      for (const glyph of glyphs) {
        expect(glyph.left, `character ${glyph.offset}`).toBeGreaterThanOrEqual(bbox!.x - 1)
        expect(glyph.right, `character ${glyph.offset}`).toBeLessThanOrEqual(bbox!.x + bbox!.width + 1)
        expect(glyph.top, `character ${glyph.offset}`).toBeGreaterThanOrEqual(bbox!.y - 3)
        expect(glyph.bottom, `character ${glyph.offset}`).toBeLessThanOrEqual(bbox!.y + bbox!.height + 3)
      }
      for (let row = 1; row < rows.length; row++) expect(rows[row]!.top).toBeGreaterThanOrEqual(rows[row - 1]!.bottom - 1)
      await page.screenshot({ path: info.outputPath('bounded-preview.png') })
      await writeFile(info.outputPath('bounds.json'), JSON.stringify({ before, after, bbox, glyphs, rows }, null, 2))

      const readDocument = async () => (await JSZip.loadAsync(await readFile(file))).file('word/document.xml')!.async('string')
      await page.keyboard.press('ControlOrMeta+s')
      await expect.poll(readDocument).toContain(marker + manual)
      expect(await readDocument()).not.toContain(candidate)
      await page.keyboard.press('Tab')
      await expect(target).toHaveText(marker + manual + candidate)
      await page.keyboard.press('ControlOrMeta+z')
      await expect(target).toHaveText(marker + manual)
      await expect.poll(async () => {
        const restored = await editorGeometry(target)
        return { text: restored.documentText, pageGaps: restored.pageGaps, paragraphWidth: restored.paragraph.width }
      }).toEqual({ text: before.documentText, pageGaps: before.pageGaps, paragraphWidth: before.paragraph.width })
    } finally {
      await endpoint.close()
      await closeAndSaveVideo(app, 'docs-inline-completion-bounds')
    }
  })
}
