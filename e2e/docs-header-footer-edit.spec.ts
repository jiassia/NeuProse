import { test, expect } from '@playwright/test'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, screenshotPath, waitForPageWithUrl } from './helpers'

interface AidocsWindow {
  __aidocs?: { editor?: unknown; save?: () => Promise<unknown> }
}

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const SECT_PR =
  '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'

async function twoSectionDocx(): Promise<Buffer> {
  const para = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
  const filler = (label: string) =>
    Array.from({ length: 70 }, (_, i) => para(`${label} paragraph ${i + 1}`)).join('')
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>',
  )
  zip.file(
    'word/header1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${W}><w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t>Plain header</w:t></w:r></w:p></w:hdr>`,
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${W} ${R}><w:body>${filler('First')}` +
      `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId5"/>${SECT_PR}</w:sectPr></w:pPr></w:p>` +
      `${filler('Second')}<w:sectPr>${SECT_PR}</w:sectPr></w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function noFooterDocx(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await twoSectionDocx())
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${W} ${R}><w:body>` +
      '<w:p><w:r><w:t>Page one</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Page two</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Page three</w:t></w:r></w:p>' +
      `<w:sectPr><w:headerReference w:type="default" r:id="rId5"/>${SECT_PR}</w:sectPr></w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function tableHeaderDocx(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>',
  )
  zip.file(
    'word/_rels/header1.xml.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/></Relationships>',
  )
  zip.file('word/media/logo.png', Buffer.from(PNG_1X1, 'base64'))
  const pic =
    '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><wp:extent cx="1512000" cy="375622"/><wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1512000" cy="375622"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
  zip.file(
    'word/header1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${W} ${R}><w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2835"/><w:gridCol w:w="7370"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2835" w:type="dxa"/></w:tcPr><w:p>${pic}</w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="7370" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Letterhead Company Ltd</w:t></w:r></w:p><w:p><w:r><w:t>LETTERHEAD SCIENCE AND TECHNOLOGY</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="000000"/></w:pBdr></w:pPr></w:p></w:hdr>`,
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${W} ${R}><w:body><w:p><w:r><w:t>Body placeholder</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId5"/>${SECT_PR}</w:sectPr></w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

const PNG_1X1 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

async function part(path: string, name: string): Promise<string> {
  const zip = await JSZip.loadAsync(readFileSync(path))
  return (await zip.file(name)?.async('string')) ?? ''
}

test.describe('docs header/footer rich editing', () => {
  let dir: string
  let docPath: string

  test.beforeEach(async () => {
    dir = realpathSync(mkdtempSync(join(tmpdir(), 'neuprose-e2e-hf-')))
    docPath = join(dir, 'sections.docx')
    writeFileSync(docPath, await twoSectionDocx())
  })

  test.afterEach(() => {
    rmSync(dir, { recursive: true, force: true })
  })

  test('bold header text, page field, unlinked section header and header distance save', async () => {
    test.setTimeout(180_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-header-footer-edit',
      openFile: docPath,
    })
    const { app } = launched
    try {
      const page = await waitForPageWithUrl(app, '://docs/')
      await page.waitForFunction(
        () => Boolean((window as unknown as AidocsWindow).__aidocs?.editor),
        undefined,
        { timeout: 30_000 },
      )
      const header = page.locator('.page-wrap > .page-hf-header')
      await expect(header).toContainText('Plain header')

      await page.waitForTimeout(1500)
      await header.dblclick()
      const editor = header.locator('.page-hf-editor')
      await expect(editor).toBeVisible()

      const hfTab = page.getByRole('tab', { name: 'Header & Footer', exact: true })
      await expect(hfTab).toBeVisible()
      await page.keyboard.press('End')
      await page.keyboard.type(' ')

      await page.getByRole('tab', { name: 'Compose', exact: true }).click()
      const boldButton = page.locator('.ribbon [data-tip^="Bold"]').first()
      await boldButton.click()
      await expect(editor).toBeFocused()
      await page.keyboard.type('Bold')
      await boldButton.click()
      await expect(editor).toBeFocused()
      await page.keyboard.type(' ')
      await expect(editor.locator('strong')).toHaveText('Bold')
      await hfTab.click()
      await page.getByRole('button', { name: 'Page Number', exact: true }).click()
      await page.getByRole('button', { name: 'Current Position' }).click()
      await expect(editor.locator('.hf-field[data-hf-num="1"]')).toHaveCount(1)
      await page.screenshot({ path: screenshotPath('docs-header-footer-edit') })

      const dist = page.getByLabel('Header from Top')
      await dist.fill('2 cm')
      await dist.press('Enter')
      await page.getByRole('button', { name: 'Close Header and Footer' }).click()
      await expect(editor).toHaveCount(0)
      await expect(header).toContainText('Plain header Bold 1')

      const gapHeader = page.locator('.page-gap-hf.page-hf-header[data-hf-section="1"]').first()
      await gapHeader.scrollIntoViewIfNeeded()
      await expect(gapHeader).toContainText('Plain header Bold')
      await gapHeader.dblclick()
      const gapEditor = gapHeader.locator('.page-hf-editor')
      await expect(gapEditor).toBeVisible()
      const link = page.getByRole('button', { name: 'Link to Previous' })
      await expect(link).toHaveClass(/active/)
      await link.click()
      await expect(link).not.toHaveClass(/active/)

      await expect(gapHeader.locator('.page-hf-editor')).toBeFocused()
      await page.keyboard.press('ControlOrMeta+a')
      await page.keyboard.type('Second section header')
      await page.getByRole('button', { name: 'Close Header and Footer' }).click()
      await expect(page.locator('.page-wrap > .page-hf-header')).toContainText(
        'Plain header Bold 1',
      )

      expect(await page.evaluate(() => (window as unknown as AidocsWindow).__aidocs!.save!())).toBe(
        true,
      )
      await expect
        .poll(() => part(docPath, 'word/header1.xml'), { timeout: 15_000 })
        .toContain('<w:b/>')
      const hdr1 = await part(docPath, 'word/header1.xml')
      expect(hdr1).toMatch(/<w:rPr><w:b\/>(<w:bCs\/>)?<\/w:rPr><w:t[^>]*>Bold<\/w:t>/)
      expect(hdr1).toContain('<w:instrText xml:space="preserve"> PAGE </w:instrText>')
      const doc = await part(docPath, 'word/document.xml')

      const sectPrs = doc.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/g) ?? []
      expect(sectPrs).toHaveLength(2)
      expect(sectPrs[0]).toContain('r:id="rId5"')
      expect(sectPrs[0]).toContain('w:header="1134"')
      expect(sectPrs[1]).toMatch(/<w:headerReference w:type="default" r:id="rId\d+"\/>/)
      const rId = /<w:headerReference w:type="default" r:id="(rId\d+)"\/>/.exec(sectPrs[1])![1]
      const rels = await part(docPath, 'word/_rels/document.xml.rels')
      const target = new RegExp(`Id="${rId}"[^>]*Target="([^"]+)"`).exec(rels)?.[1]
      expect(target).toBeTruthy()
      expect(await part(docPath, `word/${target}`)).toContain('Second section header')

      await expect(gapHeader).toContainText('Second section header')
      await gapHeader.dblclick()
      await expect(gapHeader.locator('.page-hf-editor')).toBeVisible()
      await page.keyboard.press('End')
      await page.keyboard.type(' junk')
      page.once('dialog', (d) => void d.accept())
      await page.getByRole('button', { name: 'Link to Previous' }).click()
      await expect(gapHeader.locator('.page-hf-editor')).toHaveCount(0)
      await expect(gapHeader).toContainText('Plain header Bold')
      await expect(gapHeader).not.toContainText('junk')
      await expect(page.locator('.page-wrap > .page-hf-header')).toContainText(
        'Plain header Bold 1',
      )
      expect(await page.evaluate(() => (window as unknown as AidocsWindow).__aidocs!.save!())).toBe(
        true,
      )
      const trailingSectPr = async () =>
        (await part(docPath, 'word/document.xml')).match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/g)!.at(-1)!
      await expect
        .poll(async () => (await trailingSectPr()).includes('headerReference'), { timeout: 15_000 })
        .toBe(false)
      const hdr1After = await part(docPath, 'word/header1.xml')
      expect(hdr1After).not.toContain('junk')
      expect(hdr1After).not.toContain('Second section header')
      expect(hdr1After).toMatch(/<w:t[^>]*>Bold<\/w:t>/)
    } finally {
      await closeAndSaveVideo(launched, 'docs-header-footer-edit')
    }
  })

  test('header and footer options keep editing on the current page and save each variant', async () => {
    test.setTimeout(180_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-header-footer-options',
      openFile: docPath,
    })
    const { app } = launched
    try {
      const page = await waitForPageWithUrl(app, '://docs/')
      await page.waitForFunction(
        () => Boolean((window as unknown as AidocsWindow).__aidocs?.editor),
        undefined,
        { timeout: 30_000 },
      )
      const header = page.locator('.page-wrap > .page-hf-header')
      await expect(header).toContainText('Plain header')
      await page.waitForTimeout(1500)
      await header.dblclick()
      const firstEditor = header.locator('.page-hf-editor')
      await expect(firstEditor).toBeFocused()
      await page.keyboard.press('End')
      await page.keyboard.type(' default-edit')

      const first = page.getByRole('button', { name: 'Different First Page' })
      const oddEven = page.getByRole('button', { name: 'Different Odd & Even Pages' })
      await first.click()
      await expect(first).toHaveClass(/active/)
      await expect(firstEditor).toBeFocused()
      await expect(firstEditor).not.toContainText('Plain header')
      await page.keyboard.type('First header edit')

      await oddEven.click()
      await expect(oddEven).toHaveClass(/active/)
      await expect(firstEditor).toBeFocused()
      await expect(firstEditor).toContainText('First header edit')
      const distance = page.getByLabel('Header from Top')
      await distance.fill('2 cm')
      await distance.press('Enter')
      await expect(firstEditor).toBeFocused()
      await page.keyboard.type(' after-distance')

      await first.click()
      await expect(firstEditor).toBeFocused()
      await expect(firstEditor).toContainText('Plain header default-edit')
      await first.click()
      await expect(firstEditor).toBeFocused()
      await expect(firstEditor).toContainText('First header edit after-distance')
      await page.getByRole('button', { name: 'Close Header and Footer' }).click()

      const evenHeader = page.locator('.page-gap-hf.page-hf-header[data-hf-page-idx="1"]')
      await evenHeader.scrollIntoViewIfNeeded()
      await evenHeader.dblclick()
      const evenEditor = evenHeader.locator('.page-hf-editor')
      await expect(evenEditor).toBeFocused()
      await page.keyboard.type('Even header edit')
      await oddEven.click()
      await expect(evenHeader.locator('.page-hf-editor')).toBeFocused()
      await expect(evenHeader.locator('.page-hf-editor')).toContainText('Plain header default-edit')
      await oddEven.click()
      await expect(evenHeader.locator('.page-hf-editor')).toBeFocused()
      await expect(evenHeader.locator('.page-hf-editor')).toContainText('Even header edit')
      await page.getByRole('button', { name: 'Close Header and Footer' }).click()

      const firstFooter = page.locator('.page-gap-hf.page-hf-footer[data-hf-page-idx="0"]')
      await firstFooter.scrollIntoViewIfNeeded()
      await firstFooter.dblclick()
      await expect(firstFooter.locator('.page-hf-editor')).toBeFocused()
      await page.keyboard.type('First footer edit')
      await first.click()
      await expect(firstFooter.locator('.page-hf-editor')).toBeFocused()
      await page.keyboard.type('Default footer edit')
      await first.click()
      await expect(firstFooter.locator('.page-hf-editor')).toBeFocused()
      await expect(firstFooter.locator('.page-hf-editor')).toContainText('First footer edit')
      await page.getByRole('button', { name: 'Close Header and Footer' }).click()

      expect(await page.evaluate(() => (window as unknown as AidocsWindow).__aidocs!.save!())).toBe(
        true,
      )
      const doc = await part(docPath, 'word/document.xml')
      const sectPrs = doc.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/g) ?? []
      expect(sectPrs).toHaveLength(2)
      expect(sectPrs[0]).toMatch(/<w:titlePg(?:\s*\/>|>)/)
      expect(sectPrs[1]).not.toContain('<w:titlePg')
      expect(sectPrs[0]).toContain('w:header="1134"')
      expect(await part(docPath, 'word/settings.xml')).toContain('<w:evenAndOddHeaders')
      const textOf = (xml: string) => xml.replace(/<[^>]*>/g, '')
      expect(textOf(await part(docPath, 'word/header1.xml'))).toContain('Plain header default-edit')

      const rels = await part(docPath, 'word/_rels/document.xml.rels')
      const savedVariant = async (kind: 'header' | 'footer', variant: 'first' | 'even' | 'default') => {
        const id = new RegExp(`<w:${kind}Reference w:type="${variant}" r:id="(rId\\d+)"`).exec(sectPrs[0])?.[1]
        expect(id).toBeTruthy()
        const target = new RegExp(`Id="${id}"[^>]*Target="([^"]+)"`).exec(rels)?.[1]
        expect(target).toBeTruthy()
        return part(docPath, `word/${target}`)
      }
      expect(textOf(await savedVariant('header', 'first'))).toContain('First header edit after-distance')
      expect(textOf(await savedVariant('header', 'even'))).toContain('Even header edit')
      expect(textOf(await savedVariant('footer', 'first'))).toContain('First footer edit')
      expect(textOf(await savedVariant('footer', 'default'))).toContain('Default footer edit')
    } finally {
      await closeAndSaveVideo(launched, 'docs-header-footer-options')
    }
  })

  test('Go to Footer opens an empty footer on the same page', async () => {
    test.setTimeout(120_000)
    writeFileSync(docPath, await noFooterDocx())
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-header-footer-empty-navigation',
      openFile: docPath,
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://docs/')
      await page.waitForFunction(
        () => Boolean((window as unknown as AidocsWindow).__aidocs?.editor),
        undefined,
        { timeout: 30_000 },
      )
      await expect(page.locator('.doc-page .page-gap')).toHaveCount(2)
      const header = page.locator('.page-wrap > .page-hf-header')
      const firstFooter = page.locator('.page-gap-hf.page-hf-footer[data-hf-page-idx="0"]')
      await expect(firstFooter).toHaveCount(0)
      await page.waitForTimeout(1500)
      await header.dblclick()
      await expect(header.locator('.page-hf-editor')).toBeFocused()
      await page.getByRole('button', { name: 'Go to Footer', exact: true }).click()
      await expect(firstFooter.locator('.page-hf-editor')).toBeFocused()
      await page.keyboard.type('First page footer')
      await page.getByRole('button', { name: 'Go to Header', exact: true }).click()
      await expect(header.locator('.page-hf-editor')).toBeFocused()
      await expect(page.locator('.doc-page .page-gap')).toHaveCount(2)
    } finally {
      await closeAndSaveVideo(launched, 'docs-header-footer-empty-navigation')
    }
  })

  test('a layout-table header edits in place: cell text, a picture from file, saved into the table', async () => {
    test.setTimeout(150_000)
    const tablePath = join(dir, 'letterhead.docx')
    writeFileSync(tablePath, await tableHeaderDocx())
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-header-footer-edit-table',
      openFile: tablePath,
    })
    const { app } = launched
    try {
      const page = await waitForPageWithUrl(app, '://docs/')
      await page.waitForFunction(
        () => Boolean((window as unknown as AidocsWindow).__aidocs?.editor),
        undefined,
        { timeout: 30_000 },
      )
      const header = page.locator('.page-wrap > .page-hf-header')
      await expect(header).toContainText('Letterhead Company Ltd')
      await page.waitForTimeout(1500)
      await header.dblclick()
      const editor = header.locator('.page-hf-editor')
      await expect(editor).toBeVisible()

      const row = editor.locator('.page-hf-row')
      await expect(row).toBeVisible()
      await expect(row.locator('img.doc-inline-img')).toHaveCount(1)
      const title = row.locator('.page-hf-cell').nth(1).locator('.doc-textbox-para').first()
      await expect(title).toHaveText('Letterhead Company Ltd')
      await title.click()
      await page.keyboard.press('End')
      await page.keyboard.type(' Group')
      await expect(title).toHaveText('Letterhead Company Ltd Group')

      await page.keyboard.press('Home')
      await page.keyboard.press('Backspace')
      await expect(row.locator('.page-hf-cell')).toHaveCount(2)
      await expect(title).toHaveText('Letterhead Company Ltd Group')

      await page.keyboard.press('End')
      await page.waitForTimeout(600)
      expect(await page.evaluate(() => document.querySelector('.editor-scroll')!.scrollTop)).toBe(0)

      const logo = row.locator('.page-hf-cell').nth(0).locator('img.doc-inline-img')
      const logoBefore = (await logo.boundingBox())!
      await logo.click()
      const seHandle = row.locator('.doc-inline-pic.ProseMirror-selectednode .img-resize-handle-se')
      await expect(seHandle).toBeVisible()
      await expect(page.getByRole('tab', { name: 'Picture Format', exact: true })).toBeVisible()
      const seBox = (await seHandle.boundingBox())!
      await page.mouse.move(seBox.x + seBox.width / 2, seBox.y + seBox.height / 2)
      await page.mouse.down()

      await page.mouse.move(seBox.x + 25, seBox.y + 6, { steps: 8 })
      await page.mouse.up()
      await expect
        .poll(async () => (await logo.boundingBox())!.width)
        .toBeGreaterThan(logoBefore.width + 15)
      const logoAfter = (await logo.boundingBox())!
      expect(logoAfter.height / logoAfter.width).toBeCloseTo(
        logoBefore.height / logoBefore.width,
        1,
      )

      await expect(row.locator('.page-hf-cell').nth(0).locator('img.doc-inline-img')).toHaveCount(1)

      await title.click()
      await page.keyboard.press('End')
      await expect(page.getByRole('tab', { name: 'Picture Format', exact: true })).toHaveCount(0)

      const sealPath = join(dir, 'seal.png')
      writeFileSync(sealPath, Buffer.from(PNG_1X1, 'base64'))
      await app.evaluate(({ dialog }, file) => {
        dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [file] })
      }, sealPath)

      await expect(page.getByRole('tab', { name: 'Header & Footer', exact: true })).toBeVisible()
      await page.getByRole('button', { name: 'Picture', exact: true }).click()
      await expect(row.locator('.page-hf-cell').nth(1).locator('img.doc-inline-img')).toHaveCount(1)
      await page.screenshot({ path: screenshotPath('docs-header-footer-edit-table') })
      await page.getByRole('button', { name: 'Close Header and Footer' }).click()
      await expect(editor).toHaveCount(0)
      await expect(header).toContainText('Letterhead Company Ltd Group')
      await expect(header.locator('.page-hf-row img')).toHaveCount(2)

      expect(await page.evaluate(() => (window as unknown as AidocsWindow).__aidocs!.save!())).toBe(
        true,
      )
      await expect
        .poll(() => part(tablePath, 'word/header1.xml'), { timeout: 15_000 })
        .toContain('Letterhead Company Ltd Group')
      const hdr = await part(tablePath, 'word/header1.xml')

      expect(hdr).toContain('<a:blip r:embed="rId1"/>')
      expect(hdr).not.toContain('<wp:extent cx="1512000" cy="375622"/>')
      const logoCx = Number(/<wp:extent cx="(\d+)"/.exec(hdr)?.[1])
      expect(logoCx).toBeGreaterThan(1512000 * 1.1)
      expect((hdr.match(/<w:tbl>/g) ?? []).length).toBe(1)
      expect((hdr.match(/<a:blip /g) ?? []).length).toBe(2)
      expect(hdr).not.toContain('aidocs-new-pic-')
      const rels = await part(tablePath, 'word/_rels/header1.xml.rels')
      expect((rels.match(/relationships\/image"/g) ?? []).length).toBe(2)
    } finally {
      await closeAndSaveVideo(launched, 'docs-header-footer-edit-table')
    }
  })
})
