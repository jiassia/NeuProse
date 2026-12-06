import { expect, test, type Page } from '@playwright/test'
import { defaultAiSettings, resolveCustomEndpoints } from '@neuprose/ai-provider'
import { parseDocx } from '@neuprose/docx-engine'
import { createServer } from 'node:http'
import { mkdtemp, readFile, readdir, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import JSZip from 'jszip'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { parseSlide } from '../packages/pptx-engine/src/index'
import { setRedactExt } from '../packages/pptx-engine/src/redaction-xml'
import { sheetCsvToXlsxBuffer } from '../packages/xlsx-gateway/src/gateway/csv-import-xlsx'
import { freeMcpPort, type LaunchedApp } from './helpers'
import {
  activate,
  agentCliRunner,
  closeAgentIsolated,
  editor,
  fixtures,
  invoke,
  launchIsolated,
  snapshot,
} from './agent-v3-helpers'

const ALPHA = 'PUBLIC_ALPHA_SELECTION'
const BETA = 'PUBLIC_BETA_SELECTION'
const SECRET = 'SYNTHETIC_SECRET_5731'
const LABEL = 'private-fixture'
const THIRD_ROW = 'PUBLIC_THIRD_ROW'
const VISUAL_OBJECT = 'PUBLIC_VISUAL_OBJECT'
const LINE = `${ALPHA} ${SECRET} ${BETA}`
const LONG = '😀'.repeat(8000) + 'A'.repeat(8000) + 'TRUNCATED_TAIL'
const NOTICE = '（引用内容仅包含前 16,000 个字符）'

function messageText(value: unknown): string {
  if (typeof value === 'string') return value
  if (Array.isArray(value))
    return value
      .map((item) => {
        if (typeof item === 'string') return item
        if (item && typeof item === 'object' && 'text' in item) return String(item.text ?? '')
        return ''
      })
      .join('')
  return ''
}

function localProvider() {
  const requests: {
    users: string[]
    raw: string
    messages: { role?: string; content?: unknown }[]
  }[] = []
  const server = createServer(async (req, res) => {
    if (req.method === 'GET' && req.url === '/v1/models') {
      res.writeHead(200, { 'content-type': 'application/json' })
      res.end(JSON.stringify({ data: [{ id: 'gpt-local-fixture', object: 'model' }] }))
      return
    }
    if (req.method !== 'POST' || req.url !== '/v1/chat/completions') {
      res.writeHead(404).end()
      return
    }
    let raw = ''
    for await (const chunk of req) {
      raw += String(chunk)
      if (raw.length > 4_000_000) {
        res.writeHead(413).end()
        return
      }
    }
    try {
      const body = JSON.parse(raw) as { messages?: { role?: string; content?: unknown }[] }
      requests.push({
        raw,
        messages: body.messages ?? [],
        users: (body.messages ?? [])
          .filter((m) => m.role === 'user')
          .map((m) => messageText(m.content)),
      })
      const id = `fixture-${requests.length}`
      const event = (delta: unknown, finish_reason: string | null) =>
        `data: ${JSON.stringify({ id, object: 'chat.completion.chunk', created: 1, model: 'gpt-local-fixture', choices: [{ index: 0, delta, finish_reason }] })}\n\n`
      res.writeHead(200, { 'content-type': 'text/event-stream', 'cache-control': 'no-cache' })
      res.write(event({ role: 'assistant', content: 'Local fixture received the request.' }, null))
      res.end(event({}, 'stop') + 'data: [DONE]\n\n')
    } catch {
      res.writeHead(400).end()
    }
  })
  return {
    requests,
    async start() {
      await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
      return (server.address() as { port: number }).port
    },
    async close() {
      server.closeAllConnections()
      await new Promise<void>((resolve) => server.close(() => resolve()))
    },
  }
}

function fixturePdf(): Buffer {
  const content = `BT /F1 11 Tf 72 700 Td (${LINE}) Tj ET`
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [4 0 R] /Count 1 >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> >> /Contents 5 0 R >>',
    `<< /Length ${Buffer.byteLength(content)} >>\nstream\n${content}\nendstream`,
  ]
  let body = '%PDF-1.4\n'
  const offsets = [0]
  for (const [i, item] of objects.entries()) {
    offsets.push(Buffer.byteLength(body))
    body += `${i + 1} 0 obj\n${item}\nendobj\n`
  }
  const xref = Buffer.byteLength(body)
  body += `xref\n0 ${offsets.length}\n0000000000 65535 f \n`
  body += offsets
    .slice(1)
    .map((offset) => `${String(offset).padStart(10, '0')} 00000 n \n`)
    .join('')
  body += `trailer\n<< /Size ${offsets.length} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`
  return Buffer.from(body)
}

async function protectedFixtures(files: Awaited<ReturnType<typeof fixtures>>): Promise<void> {
  await writeFile(
    files.docs,
    await buildDocx({
      docRootExtraAttrs: 'xmlns:go="urn:neuprose:redaction:2026"',
      bodyXml:
        '<w:p>' +
        `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${ALPHA} </w:t></w:r>` +
        `<w:r><w:rPr><w:bdr w:val="single" w:sz="6" w:color="6B4FC0"/><go:redact w:label="${LABEL}"/></w:rPr><w:t>${SECRET}</w:t></w:r>` +
        `<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> ${BETA}</w:t></w:r></w:p>`,
    }),
  )
  await writeFile(
    files.markdown,
    `**${ALPHA}** <span data-redaction="" data-label="${LABEL}">${SECRET}</span> *${BETA}*\n\n${LONG}\n`,
  )
  await writeFile(files.pdf, fixturePdf())

  const workbook = await JSZip.loadAsync(
    await sheetCsvToXlsxBuffer(
      `${ALPHA},${SECRET}\n${BETA},PUBLIC_END\n${THIRD_ROW},42\n`,
      'Sheet1',
    ),
  )

  const styles = await workbook.file('xl/styles.xml')!.async('string')
  workbook.file(
    'xl/styles.xml',
    styles
      .replace('<fonts count="1">', '<fonts count="2">')
      .replace('</fonts>', '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>')
      .replace('<fills count="2">', '<fills count="3">')
      .replace(
        '</fills>',
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDAEED8"/><bgColor indexed="64"/></patternFill></fill></fills>',
      )
      .replace('<cellXfs count="1">', '<cellXfs count="2">')
      .replace(
        '</cellXfs>',
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>',
      ),
  )
  const worksheet = await workbook.file('xl/worksheets/sheet1.xml')!.async('string')
  workbook.file('xl/worksheets/sheet1.xml', worksheet.replace('<c r="A1" ', '<c r="A1" s="1" '))
  workbook.file(
    'xl/gxRedactions.json',
    JSON.stringify({
      version: 1,
      sheets: [
        {
          name: 'Sheet1',
          marks: [{ startRow: 0, endRow: 0, startColumn: 1, endColumn: 1, label: LABEL }],
        },
      ],
    }),
  )
  const contentTypes = await workbook.file('[Content_Types].xml')!.async('string')
  workbook.file(
    '[Content_Types].xml',
    contentTypes.replace(
      '</Types>',
      '<Override PartName="/xl/gxRedactions.json" ContentType="application/json"/></Types>',
    ),
  )
  const relationships = await workbook.file('xl/_rels/workbook.xml.rels')!.async('string')
  workbook.file(
    'xl/_rels/workbook.xml.rels',
    relationships.replace(
      '</Relationships>',
      '<Relationship Id="rId4" Type="urn:neuprose:relationships:redactions:2026" Target="gxRedactions.json"/></Relationships>',
    ),
  )
  await writeFile(files.sheets, await workbook.generateAsync({ type: 'nodebuffer' }))

  const slideZip = new JSZip()
  const source = resolve(__dirname, 'assets/font-manager-rubik')
  async function addDirectory(dir: string, prefix = ''): Promise<void> {
    for (const entry of await readdir(dir, { withFileTypes: true })) {
      const name = prefix ? `${prefix}/${entry.name}` : entry.name
      const path = join(dir, entry.name)
      if (entry.isDirectory()) await addDirectory(path, name)
      else if (entry.isFile()) {
        const bytes = await readFile(path)
        if (name !== 'ppt/slides/slide1.xml') slideZip.file(name, bytes)
        else {
          const props = '<a:rPr lang="en-US" sz="3200"><a:latin typeface="Arial"/></a:rPr>'
          const runs =
            `<a:r>${props}<a:t xml:space="preserve">${ALPHA} </a:t></a:r>` +
            `<a:r>${setRedactExt(props, LABEL)}<a:t>${SECRET}</a:t></a:r>` +
            `<a:r>${props}<a:t xml:space="preserve"> ${BETA}</a:t></a:r>`
          const visualShape =
            '<p:sp><p:nvSpPr><p:cNvPr id="100" name="PublicVisualObject"/>' +
            '<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
            '<a:xfrm><a:off x="914400" y="3657600"/><a:ext cx="6096000" cy="1143000"/></a:xfrm>' +
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
            '<a:solidFill><a:srgbClr val="376AB5"/></a:solidFill></p:spPr>' +
            `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r>${props}<a:t>${VISUAL_OBJECT}</a:t></a:r></a:p></p:txBody></p:sp>`
          slideZip.file(
            name,
            bytes
              .toString('utf8')
              .replace(/<a:r><a:rPr[\s\S]*?<\/a:r>/, runs)
              .replace('</p:spTree>', `${visualShape}</p:spTree>`),
          )
        }
      }
    }
  }
  await addDirectory(source)
  await writeFile(files.slides, await slideZip.generateAsync({ type: 'nodebuffer' }))
}

test('synthetic redaction fixtures retain their marks when parsed', async () => {
  const root = await mkdtemp(join(tmpdir(), 'neuprose-quote-fixture-'))
  const files = {
    docs: join(root, 'fixture.docx'),
    sheets: join(root, 'fixture.xlsx'),
    slides: join(root, 'fixture.pptx'),
    markdown: join(root, 'fixture.md'),
    pdf: join(root, 'fixture.pdf'),
  }
  await protectedFixtures(files)
  const doc = await parseDocx(await readFile(files.docs))
  const docText = JSON.stringify(doc.blocks)
  expect(docText).toContain(SECRET)
  expect(docText).toContain('go:redact')
  expect(docText).toContain(LABEL)

  const presentation = await JSZip.loadAsync(await readFile(files.slides))
  const slideXml = await presentation.file('ppt/slides/slide1.xml')!.async('string')
  const slide = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml, ctx: {} })
  const slideText = JSON.stringify(slide.elements)
  expect(slideText).toContain(SECRET)
  expect(slideText).toContain(`"redact":"${LABEL}"`)
  expect(slideText).toContain(VISUAL_OBJECT)

  const workbook = await JSZip.loadAsync(await readFile(files.sheets))
  const marks = JSON.parse(await workbook.file('xl/gxRedactions.json')!.async('string'))
  expect(marks.sheets[0].marks[0]).toMatchObject({ startRow: 0, startColumn: 1, label: LABEL })
  const sheetXml = await workbook.file('xl/worksheets/sheet1.xml')!.async('string')
  expect(sheetXml).toContain(SECRET)
  expect(sheetXml).toContain(THIRD_ROW)
  expect(sheetXml).toContain('<c r="A1" s="1"')
  expect(await workbook.file('xl/styles.xml')!.async('string')).toContain('FFDAEED8')
  expect(await readFile(files.markdown, 'utf8')).toContain(`data-label="${LABEL}">${SECRET}`)
})

async function selectText(
  page: Page,
  rootSelector: string,
  text: string,
  pdf = false,
): Promise<{ x: number; y: number }> {
  await expect(page.locator(rootSelector).first()).toBeVisible({ timeout: 35_000 })
  const result = await page.evaluate(
    ({ selector, value }) => {
      const root = document.querySelector<HTMLElement>(selector)
      if (!root) throw new Error(`No selection surface: ${selector}`)
      if (root.isContentEditable) root.focus()
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
      const nodes: { node: Node; start: number; end: number }[] = []
      let all = '',
        node: Node | null
      while ((node = walker.nextNode())) {
        const part = node.textContent ?? ''
        nodes.push({ node, start: all.length, end: all.length + part.length })
        all += part
      }
      const start = all.indexOf(value),
        end = start + value.length
      const first = nodes.find((n) => n.start <= start && start < n.end)
      const last = nodes.find((n) => n.start < end && end <= n.end)
      if (start < 0 || !first || !last) throw new Error('Fixture selection text is missing')
      const range = document.createRange()
      range.setStart(first.node, start - first.start)
      range.setEnd(last.node, end - last.start)
      const sel = window.getSelection()!
      sel.removeAllRanges()
      sel.addRange(range)
      const rect = Array.from(range.getClientRects()).find((part) =>
        part.width > 1 && part.height > 1 && part.bottom > 0 && part.right > 0 &&
        part.left < innerWidth && part.top < innerHeight,
      )
      if (!rect) throw new Error('Selected text has no visible client rectangle')
      return { text: sel.toString(), x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 }
    },
    { selector: rootSelector, value: text },
  )
  expect(result.text).toBe(text)
  if (pdf) {
    await page.mouse.move(result.x, result.y)
    await page.mouse.up()
  }
  return result
}

async function insertSelection(page: Page, point: { x: number; y: number }): Promise<void> {
  await page.mouse.click(point.x, point.y, { button: 'right' })
  const label = /^(Insert into chat|插入到对话|插入到對話)$/
  const menuItem = page.getByRole('menuitem', { name: label })
  const visibleLabel = page.getByText(label, { exact: true }).filter({ visible: true })
  await menuItem.or(visibleLabel).last().click()
}

async function insertTextQuote(page: Page, root: string, text: string, pdf = false): Promise<void> {
  await insertSelection(page, await selectText(page, root, text, pdf))
}

async function send(
  page: Page,
  provider: ReturnType<typeof localProvider>,
  marker: string,
  expectedPreview?: string,
): Promise<{ text: string; raw: string }> {
  const composer = page.getByRole('textbox', { name: '输入指令' })
  await expect(composer).toBeVisible()
  const quote = page.locator('.ai-v3-composer-quote')
  if (expectedPreview) await expect(quote).toContainText(expectedPreview)
  await composer.fill(marker)
  if (expectedPreview) await expect(quote).toContainText(expectedPreview)
  await page.getByTestId('agent-send').click()
  try {
    await expect
      .poll(() => provider.requests.some((r) => r.users.some((m) => m.includes(marker))), {
        timeout: 60_000,
      })
      .toBe(true)
  } catch (error) {
    await capture(page, `send-failed-${marker}`)
    const visible = await page.locator('body').innerText()
    const state = await invoke(page, { type: 'bootstrap' }).catch(() => undefined)
    await test.info().attach(`send-failed-${marker}-state`, {
      body: JSON.stringify({ visible, state, requestCount: provider.requests.length }, null, 2),
      contentType: 'application/json',
    })
    throw error
  }
  const request = provider.requests.find((r) => r.users.some((m) => m.includes(marker)))!
  const text = request.users.findLast((m) => m.includes(marker))!
  for (const message of request.messages.filter((item) => item.role === 'user')) {

    expect(typeof message.content).toBe('string')
  }
  expect(JSON.stringify(request.messages)).not.toMatch(/data:image\//i)
  expect(request.raw).not.toMatch(/data:image\/[a-z0-9.+-]+;base64,/i)
  await expect(page.getByTestId('agent-stop')).toBeHidden({ timeout: 60_000 })
  return { text, raw: request.raw }
}

async function capture(page: Page, name: string): Promise<void> {
  const info = test.info(),
    path = info.outputPath(`${name}.png`)
  await page.screenshot({ path, animations: 'disabled' })
  await info.attach(name, { path, contentType: 'image/png' })
}

async function assertSentQuote(page: Page, marker: string, excerpts: string[]): Promise<void> {
  const message = page.locator('.ai-v3-message.user').filter({ hasText: marker })
  await expect(message).toHaveCount(1, { timeout: 30_000 })
  const reference = message.locator('.ai-v3-message-quote')
  await expect(reference).toBeVisible({ timeout: 30_000 })
  for (const excerpt of excerpts) await expect(reference).toContainText(excerpt)
  await expect(reference).not.toContainText(SECRET)
  await expect(message.locator('.ai-v3-user-text')).toHaveText(marker)
  await message.scrollIntoViewIfNeeded()
}

async function assertNarrowPreview(page: Page, name: string): Promise<void> {

  const dock = page.locator(name === 'sheets' ? '.sheet-body' : '.ai-dock').first()
  const property = name === 'sheets' ? '--copilot-width' : '--ai-panel-width'
  const panel = page.getByTestId('agent-runtime-panel')
  const quote = page.locator('.ai-v3-composer-quote')
  const previous = await dock.evaluate(
    (element, key) => element.style.getPropertyValue(key),
    property,
  )
  await dock.evaluate((element, key) => element.style.setProperty(key, '320px'), property)
  try {
    const narrow = await panel.boundingBox()
    expect(narrow!.width).toBeGreaterThanOrEqual(280)
    expect(narrow!.width).toBeLessThanOrEqual(320)
    const panelBox = await panel.boundingBox()
    const quoteBox = await quote.boundingBox()
    expect(panelBox).not.toBeNull()
    expect(quoteBox).not.toBeNull()
    expect(quoteBox!.x).toBeGreaterThanOrEqual(panelBox!.x - 1)
    expect(quoteBox!.x + quoteBox!.width).toBeLessThanOrEqual(panelBox!.x + panelBox!.width + 1)
    await expect(quote.getByRole('button', { name: '清除选区引用' })).toBeVisible()
    await expect(page.getByRole('textbox', { name: '输入指令' })).toBeVisible()
    await capture(page, `${name}-narrow-preview`)
  } finally {
    await dock.evaluate(
      (element, { key, value }) => {
        if (value) element.style.setProperty(key, value)
        else element.style.removeProperty(key)
      },
      { key: property, value: previous },
    )
  }
}

async function assertPdfPreviewHasInk(page: Page): Promise<void> {
  const image = page.locator('.ai-v3-composer-quote-preview img[data-pdf-selection-preview]')
  await expect(image).toBeVisible()
  await expect
    .poll(() =>
      image.evaluate(
        (element: HTMLImageElement) =>
          element.complete && element.naturalWidth > 0 && element.naturalHeight > 0,
      ),
    )
    .toBe(true)
  const ink = await image.evaluate((element: HTMLImageElement) => {
    const canvas = document.createElement('canvas')
    canvas.width = element.naturalWidth
    canvas.height = element.naturalHeight
    const context = canvas.getContext('2d')!
    context.drawImage(element, 0, 0)
    const pixels = context.getImageData(0, 0, canvas.width, canvas.height).data
    let count = 0
    for (let i = 0; i < pixels.length; i += 4) {
      if (pixels[i + 3]! > 0 && (pixels[i]! < 220 || pixels[i + 1]! < 220 || pixels[i + 2]! < 220))
        count++
    }
    return count
  })
  expect(ink).toBeGreaterThan(10)
}

type Kind = 'docs' | 'sheets' | 'slides' | 'markdown' | 'pdf'

async function runCase(
  kind: Kind,
  check: (page: Page, model: ReturnType<typeof localProvider>) => Promise<void>,
): Promise<void> {
  const root = await mkdtemp(join(tmpdir(), `neuprose-quote-${kind}-`))
  const model = localProvider()
  let app: LaunchedApp | undefined
  try {
    const port = await model.start()
    const files = await fixtures(root, agentCliRunner(root))
    await protectedFixtures(files)
    const settings = defaultAiSettings()
    settings.provider = 'custom'
    settings.providers.custom = {
      apiKey: 'public-local-fixture',
      model: 'gpt-local-fixture',
      baseUrl: `http://127.0.0.1:${port}/v1`,
      profile: { api: 'openai-compatible', idleTimeoutMs: 60_000 },
    }
    app = await launchIsolated(root, files, await freeMcpPort(), {
      aiSettings: resolveCustomEndpoints(settings),
    })
    await activate(app.page, kind)
    const page = await editor(app.app, kind)
    await expect(page.getByTestId('agent-runtime-panel')).toHaveAttribute('data-agent-module', kind, { timeout: 35_000 })
    await expect
      .poll(
        async () => {
          const state = snapshot(await invoke(page, { type: 'bootstrap' }))
          return state.runtime.state === 'ready' && state.document.kind === kind && state.document.revision !== 'unknown'
        },
        { timeout: 60_000 },
      )
      .toBe(true)
    await check(page, model)
  } finally {
    try {
      if (app) await closeAgentIsolated(app)
    } finally {
      await model.close()
    }
  }
}

async function openSlideText(page: Page): Promise<void> {
  const stage = page.locator('.stage-rel')
  await expect(stage).toBeVisible({ timeout: 35_000 })
  const bounds = await stage.boundingBox()
  if (!bounds) throw new Error('No presentation stage geometry')
  await page.mouse.click(bounds.x + bounds.width * 0.18, bounds.y + bounds.height * 0.18)
  const overlay = page.locator('.slide-text-editor[contenteditable="true"]')
  if (!(await overlay.isVisible())) {
    await page.mouse.dblclick(bounds.x + bounds.width * 0.18, bounds.y + bounds.height * 0.18)
  }
  await expect(overlay).toBeVisible()
  await expect(overlay).toContainText(SECRET)
}

for (const kind of ['docs', 'markdown', 'pdf', 'slides'] as const) {
  test(`${kind} real selection reaches the local model and can be replaced or cleared`, async () => {
    test.setTimeout(240_000)
    await runCase(kind, async (page, model) => {
      if (kind === 'slides') await openSlideText(page)
      const root =
        kind === 'pdf'
          ? '.pdf-page[data-page="0"] .textLayer'
          : kind === 'slides'
            ? '.slide-text-editor[contenteditable="true"]'
            : '.editor-scroll .ProseMirror'
      const quote = page.locator('.ai-v3-composer-quote')
      const initialSelection = await selectText(page, root, kind === 'pdf' ? ALPHA : LINE, kind === 'pdf')
      await expect(quote).toHaveCount(0)
      await insertSelection(page, initialSelection)
      if (kind !== 'pdf') {
        await expect(quote).toContainText(ALPHA)
        await expect(quote).toContainText(`{{${LABEL}}}`)
        await expect(quote).toContainText(BETA)
        await expect(quote).not.toContainText(SECRET)
        const preview = quote.locator('.ai-v3-composer-quote-preview')
        await expect(preview).toBeVisible()
        expect(await preview.innerHTML()).not.toContain(SECRET)
        if (kind === 'docs' || kind === 'markdown') {
          const visual = preview.locator(
            kind === 'docs' ? '.word-selection-preview' : '.markdown-selection-preview',
          )
          const redacted = visual.locator(
            kind === 'docs' ? '.word-quote-withheld' : '.markdown-quote-withheld',
          )
          await expect(visual).toBeVisible()
          await expect(redacted).toHaveText(`{{${LABEL}}}`)
          await expect(visual.locator('span', { hasText: ALPHA })).toHaveCSS('font-weight', '700')
          await expect(visual.locator('span', { hasText: BETA })).toHaveCSS('font-style', 'italic')
          if (kind === 'docs') await assertNarrowPreview(page, kind)
        } else {
          await expect(preview).toContainText(ALPHA)
          await expect(preview).not.toContainText(SECRET)
          await expect(preview.locator('canvas')).toHaveCount(0)
        }
        await capture(page, `${kind}-protected-quote`)
        const protectedRequest = await send(page, model, `QUOTE_${kind}_PROTECTED`)
        expect(protectedRequest.text).toContain(ALPHA)
        expect(protectedRequest.text).toContain(`{{${LABEL}}}`)
        expect(protectedRequest.text).toContain(BETA)
        expect(protectedRequest.raw).not.toContain(SECRET)
        await assertSentQuote(page, `QUOTE_${kind}_PROTECTED`, [ALPHA, `{{${LABEL}}}`, BETA])
        await capture(page, `${kind}-sent-reference`)
        if (kind === 'slides') await openSlideText(page)
      }
      if (kind !== 'pdf') await insertTextQuote(page, root, ALPHA)
      if (kind === 'pdf') {
        await expect(quote.locator('img[data-pdf-selection-preview]')).toHaveAttribute('alt', ALPHA)
        await assertPdfPreviewHasInk(page)
      } else await expect(quote).toContainText(ALPHA)
      await page.getByRole('textbox', { name: '输入指令' }).focus()
      if (kind === 'pdf')
        await expect(quote.locator('img[data-pdf-selection-preview]')).toHaveAttribute('alt', ALPHA)
      else await expect(quote).toContainText(ALPHA)
      await capture(page, `${kind}-first-quote`)
      expect((await send(page, model, `QUOTE_${kind}_FIRST`)).text).toContain(ALPHA)
      await assertSentQuote(page, `QUOTE_${kind}_FIRST`, [ALPHA])
      if (kind === 'slides') await openSlideText(page)
      await insertTextQuote(page, root, BETA, kind === 'pdf')
      if (kind === 'pdf') {
        await expect(quote.locator('img[data-pdf-selection-preview]')).toHaveAttribute('alt', BETA)
        await assertPdfPreviewHasInk(page)
      } else {
        await expect(quote).toContainText(BETA)
        await expect(quote).not.toContainText(ALPHA)
      }
      await capture(page, `${kind}-updated-quote`)
      await quote.getByRole('button', { name: '清除选区引用' }).click()
      await expect(quote).toHaveCount(0)
      const cleared = await send(page, model, `QUOTE_${kind}_CLEARED`)
      expect(cleared.text).not.toContain('引用内容：')
      expect(cleared.text).not.toContain(ALPHA)
      expect(cleared.text).not.toContain(BETA)
    })
  })
}

test('slides renders the selected public object in the quote preview', async () => {
  test.setTimeout(240_000)
  await runCase('slides', async (page, model) => {
    const stage = page.locator('.stage-rel')
    await expect(stage).toBeVisible({ timeout: 35_000 })
    const bounds = await stage.boundingBox()
    if (!bounds) throw new Error('No presentation stage geometry')
    const point = { x: bounds.x + bounds.width * 0.20, y: bounds.y + bounds.height * 0.58 }
    await expect(page.locator('.ai-v3-composer-quote')).toHaveCount(0)
    await insertSelection(page, point)
    await capture(page, 'slides-object-before-assert')
    const quote = page.locator('.ai-v3-composer-quote')
    const preview = quote.locator('.ai-v3-composer-quote-preview')
    await expect(preview.getByRole('img', { name: '选区缩略图' })).toBeVisible()
    await expect(preview).toContainText(VISUAL_OBJECT)
    await expect(quote).not.toContainText(ALPHA)
    expect(await preview.innerHTML()).not.toContain(SECRET)
    const canvas = preview.locator('.konvajs-content canvas').first()
    await expect(canvas).toBeVisible()
    await expect
      .poll(() =>
        canvas.evaluate((element: HTMLCanvasElement) => {
          const pixels = element
            .getContext('2d')!
            .getImageData(0, 0, element.width, element.height).data
          let blue = 0
          for (let i = 0; i < pixels.length; i += 4) {
            if (
              pixels[i + 3]! > 0 &&
              pixels[i + 2]! > 100 &&
              pixels[i + 2]! > pixels[i]! * 1.15 &&
              pixels[i + 2]! > pixels[i + 1]! * 1.05
            )
              blue++
          }
          return blue
        }),
      )
      .toBeGreaterThan(100)
    await capture(page, 'slides-public-object-preview')
    const request = await send(page, model, 'QUOTE_slides_PUBLIC_OBJECT')
    expect(request.text).toContain(VISUAL_OBJECT)
    expect(request.text).not.toContain(ALPHA)
    expect(request.raw).not.toContain(SECRET)
    await assertSentQuote(page, 'QUOTE_slides_PUBLIC_OBJECT', [VISUAL_OBJECT])
    await expect(quote).toHaveCount(0)
  })
})

test('slides sends text selected immediately after editing', async () => {
  test.setTimeout(240_000)
  await runCase('slides', async (page, model) => {
    await openSlideText(page)
    await page.keyboard.press('Control+End')
    await page.keyboard.type(' NEWLY_TYPED_SELECTION')
    await insertTextQuote(page, '.slide-text-editor[contenteditable="true"]', 'NEWLY_TYPED_SELECTION')
    const quote = page.locator('.ai-v3-composer-quote')
    await expect(quote).toContainText('NEWLY_TYPED_SELECTION')
    const request = await send(page, model, 'QUOTE_slides_NEW_TEXT')
    expect(request.text).toContain('NEWLY_TYPED_SELECTION')
  })
})

async function selectSheetRow(page: Page, row: 0 | 1): Promise<void> {
  await expect(page.locator('canvas').first()).toBeVisible({ timeout: 35_000 })
  await page.waitForFunction(
    () =>
      [...document.querySelectorAll('canvas')].some((canvas) => {
        const rect = canvas.getBoundingClientRect()
        return rect.width > 500 && rect.height > 300
      }),
    { timeout: 35_000 },
  )
  const grid = await page.evaluate(() => {
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
    }
    return null
  })
  if (!grid) throw new Error('The worksheet canvas is not visible')
  await page.mouse.click(grid.x + 46 + 43, grid.y + 24 + 10 + 20 * row)
  await page.keyboard.press('Shift+ArrowRight')
}

async function sheetCellPoint(page: Page, row: 0 | 1, column: 0 | 1) {
  await page.waitForFunction(
    () =>
      [...document.querySelectorAll('canvas')].some((canvas) => {
        const rect = canvas.getBoundingClientRect()
        return rect.width > 500 && rect.height > 300
      }),
    { timeout: 35_000 },
  )
  const grid = await page.evaluate(() => {
    const canvas = [...document.querySelectorAll('canvas')].find((item) => {
      const rect = item.getBoundingClientRect()
      return rect.width > 500 && rect.height > 300
    })!
    const rect = canvas.getBoundingClientRect()
    return { x: rect.x, y: rect.y }
  })
  return { x: grid.x + 46 + 43 + 70 * column, y: grid.y + 24 + 10 + 20 * row }
}

async function clickSheetCell(page: Page, row: 0 | 1, column: 0 | 1): Promise<void> {
  const point = await sheetCellPoint(page, row, column)
  await page.mouse.click(point.x, point.y)
}

test('sheets quotes a deliberately selected single cell', async () => {
  test.setTimeout(240_000)
  await runCase('sheets', async (page, model) => {
    const quote = page.locator('.ai-v3-composer-quote')
    await expect(page.locator('[data-u-comp="defined-name"] input')).toBeVisible({
      timeout: 35_000,
    })
    await expect(quote).toHaveCount(0)
    await clickSheetCell(page, 0, 0)
    await expect(quote).toHaveCount(0)
    await insertSelection(page, await sheetCellPoint(page, 0, 0))
    await expect(quote).toContainText(ALPHA)
    await quote.getByRole('button', { name: '清除选区引用' }).click()
    await expect(quote).toHaveCount(0)

    await page.waitForTimeout(700)
    await clickSheetCell(page, 0, 0)
    await insertSelection(page, await sheetCellPoint(page, 0, 0))
    await expect(quote).toContainText(ALPHA)
    await clickSheetCell(page, 0, 0)
    await page.keyboard.press('ArrowDown')
    await insertSelection(page, await sheetCellPoint(page, 1, 0))
    await expect(quote).toContainText(BETA)
    await clickSheetCell(page, 0, 1)
    await insertSelection(page, await sheetCellPoint(page, 0, 1))
    await expect(quote).toContainText(`{{${LABEL}}}`)
    await expect(quote).not.toContainText(SECRET)
    const request = await send(page, model, 'QUOTE_sheets_SINGLE')
    expect(request.text).toContain(`{{${LABEL}}}`)
    expect(request.raw).not.toContain(SECRET)
  })
})

test('sheets selected cells reach the model with redaction and can be cleared', async () => {
  test.setTimeout(240_000)
  await runCase('sheets', async (page, model) => {
    const quote = page.locator('.ai-v3-composer-quote')
    await selectSheetRow(page, 0)
    await page.keyboard.press('Shift+ArrowDown')
    await page.keyboard.press('Shift+ArrowDown')
    await insertSelection(page, await sheetCellPoint(page, 0, 0))
    await expect(quote).toContainText(ALPHA)
    await expect(quote).toContainText(`{{${LABEL}}}`)
    await expect(quote).not.toContainText(SECRET)
    const preview = quote.locator('.ai-v3-composer-quote-preview')
    const grid = preview.locator('.sheet-quote-grid')
    await expect(grid).toBeVisible()
    await expect(grid.locator('thead th[scope="col"]')).toHaveText(['A', 'B'])
    await expect(grid.locator('tbody tr > th')).toHaveText(['1', '2', '3'])
    const rows = grid.locator('tbody tr')
    await expect(rows.nth(0).locator('td')).toHaveText([ALPHA, `{{${LABEL}}}`])
    await expect(rows.nth(1).locator('td')).toHaveText([BETA, 'PUBLIC_END'])
    await expect(rows.nth(2).locator('td')).toHaveText([THIRD_ROW, '42'])
    await expect(rows.nth(0).locator('td').first()).toHaveCSS('font-weight', '700')
    await expect(rows.nth(0).locator('td').first()).toHaveCSS(
      'background-color',
      'rgb(218, 238, 216)',
    )
    expect(await preview.innerHTML()).not.toContain(SECRET)
    await assertNarrowPreview(page, 'sheets')
    await capture(page, 'sheets-protected-quote')
    const request = await send(page, model, 'QUOTE_sheets_PROTECTED', ALPHA)
    expect(request.text).toContain(ALPHA)
    expect(request.text).toContain(`{{${LABEL}}}`)
    expect(request.text).toContain(BETA)
    expect(request.text).toContain(THIRD_ROW)
    expect(request.raw).not.toContain(SECRET)
    await assertSentQuote(page, 'QUOTE_sheets_PROTECTED', [ALPHA, `{{${LABEL}}}`, BETA, THIRD_ROW])
    await capture(page, 'sheets-sent-reference')
    await selectSheetRow(page, 1)
    await insertSelection(page, await sheetCellPoint(page, 1, 0))
    await expect(quote).toContainText(BETA)
    await expect(quote).not.toContainText(ALPHA)
    await quote.getByRole('button', { name: '清除选区引用' }).click()
    await expect(quote).toHaveCount(0)
    const cleared = await send(page, model, 'QUOTE_sheets_CLEARED')
    expect(cleared.text).not.toContain('引用内容：')
    expect(cleared.text).not.toContain(BETA)
  })
})

test('sheets refreshes the same selected range after an edit and undo', async () => {
  test.setTimeout(240_000)
  const updated = 'PUBLIC_UPDATED_A2'
  await runCase('sheets', async (page, model) => {
    await expect(page.locator('[data-u-comp="defined-name"] input')).toBeVisible({
      timeout: 35_000,
    })
    const quote = page.locator('.ai-v3-composer-quote')
    const grid = quote.locator('.sheet-quote-grid')
    const expectRange = async (firstCell: string) => {
      await expect(grid).toBeVisible()
      await expect(grid.locator('thead th[scope="col"]')).toHaveText(['A', 'B'])
      await expect(grid.locator('tbody tr > th')).toHaveText(['2'])
      await expect(grid.locator('tbody tr > td')).toHaveText([firstCell, 'PUBLIC_END'])
    }

    await selectSheetRow(page, 1)
    await insertSelection(page, await sheetCellPoint(page, 1, 0))
    await expectRange(BETA)
    await capture(page, 'sheets-same-range-before-edit')
    const before = await send(page, model, 'QUOTE_sheets_BEFORE_EDIT')
    expect(before.text).toContain(BETA)
    expect(before.text).toContain('PUBLIC_END')
    expect(before.text).not.toContain(updated)

    await page.waitForTimeout(700)
    await clickSheetCell(page, 1, 0)
    await expect(page.locator('[data-u-comp="defined-name"] input')).toHaveValue('A2')
    await page.keyboard.type(updated, { delay: 30 })
    await page.keyboard.press('Enter')
    await selectSheetRow(page, 1)
    await insertSelection(page, await sheetCellPoint(page, 1, 0))
    await expectRange(updated)
    await expect(quote).not.toContainText(BETA)
    await capture(page, 'sheets-same-range-after-edit')
    const after = await send(page, model, 'QUOTE_sheets_AFTER_EDIT')
    expect(after.text).toContain(updated)
    expect(after.text).toContain('PUBLIC_END')
    expect(after.text).not.toContain(BETA)

    await page.waitForTimeout(700)
    await clickSheetCell(page, 1, 0)
    await page.keyboard.press('ControlOrMeta+z')
    await page.waitForTimeout(700)
    await selectSheetRow(page, 1)
    await insertSelection(page, await sheetCellPoint(page, 1, 0))
    await expectRange(BETA)
    await expect(quote).not.toContainText(updated)
    await capture(page, 'sheets-same-range-after-undo')
    const undone = await send(page, model, 'QUOTE_sheets_AFTER_UNDO')
    expect(undone.text).toContain(BETA)
    expect(undone.text).toContain('PUBLIC_END')
    expect(undone.text).not.toContain(updated)
    expect(undone.raw).not.toContain(SECRET)
  })
})

test('PDF pending redaction suppresses an unsafe page selection', async () => {
  test.setTimeout(240_000)
  await runCase('pdf', async (page, model) => {
    const root = '.pdf-page[data-page="0"] .textLayer'
    await insertTextQuote(page, root, LINE, true)
    await expect(
      page.locator('.ai-v3-composer-quote img[data-pdf-selection-preview]'),
    ).toHaveAttribute('alt', LINE)

    const secretBox = await page.evaluate(
      ({ selector, value }) => {
        const element = document.querySelector(selector)
        if (!element) throw new Error('No PDF text layer')
        const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT)
        for (let node = walker.nextNode(); node; node = walker.nextNode()) {
          const index = node.textContent?.indexOf(value) ?? -1
          if (index < 0) continue
          const range = document.createRange()
          range.setStart(node, index)
          range.setEnd(node, index + value.length)
          const rect = range.getBoundingClientRect()
          return { x: rect.x, y: rect.y, width: rect.width, height: rect.height }
        }
        throw new Error('PDF secret fixture is missing')
      },
      { selector: root, value: SECRET },
    )
    await page.getByRole('tab', { name: 'Annotate', exact: true }).click()
    const redact = page.getByRole('button', { name: 'Redact area', exact: true })
    await redact.click()
    await page.mouse.move(secretBox.x - 2, secretBox.y - 2)
    await page.mouse.down()
    await page.mouse.move(secretBox.x + secretBox.width + 2, secretBox.y + secretBox.height + 2)
    await page.mouse.up()
    await expect(page.locator('.pdf-redaction-mark')).toHaveCount(1)
    await redact.click()
    const blocked = await selectText(page, root, LINE, true)
    await page.mouse.click(blocked.x, blocked.y, { button: 'right' })
    const add = page.getByRole('menuitem', { name: /Insert into chat|插入到对话|插入到對話/ })
    if (await add.isVisible()) await expect(add).toBeDisabled()
    await page.keyboard.press('Escape')
    await expect(page.locator('.ai-v3-composer-quote')).toHaveCount(0)
    await capture(page, 'pdf-pending-redaction')
    const request = await send(page, model, 'QUOTE_pdf_PENDING_REDACTION')
    expect(request.text).not.toContain('引用内容：')
    expect(request.raw).not.toContain(SECRET)
  })
})

test('markdown long selection shows and sends the Unicode truncation notice', async () => {
  test.setTimeout(240_000)
  await runCase('markdown', async (page, model) => {
    await insertTextQuote(page, '.editor-scroll .ProseMirror', LONG)
    const excerpt = page.getByRole('region', { name: '引用内容预览' })
    await expect(excerpt).toContainText(NOTICE)
    await expect(excerpt).not.toContainText('TRUNCATED_TAIL')
    const shown = await excerpt.textContent()
    expect(Array.from(shown!).slice(0, 16_000).join('')).toBe(
      Array.from(LONG).slice(0, 16_000).join(''),
    )
    await capture(page, 'markdown-long-quote')
    const request = await send(page, model, 'QUOTE_MARKDOWN_LONG')
    expect(request.text).toContain(NOTICE)
    expect(request.text).not.toContain('TRUNCATED_TAIL')
  })
})
