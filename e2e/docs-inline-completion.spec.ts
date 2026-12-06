import { mkdtemp, readFile, realpath, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { defaultAiSettings, resolveCustomEndpoints, type AiSettings } from '@neuprose/ai-provider'
import { expect, test } from '@playwright/test'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'
import { CompletionEndpoint } from './markdown-inline-completion-helpers'

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const partType = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const relNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const pkgNs = 'http://schemas.openxmlformats.org/package/2006/relationships'
const seed = '每天晚饭后，我会读十分钟纸质书。读完以后，我会'
const manual = '在笔记本里'
const finalManual = manual + '先'
const fixtureText = '记下当天的阅读内容和感想。'

async function docxSample(): Promise<Buffer> {
  const zip = new JSZip()
  const parts = ['document', 'comments', 'numbering']
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${parts.map(part => `<Override PartName="/word/${part}.xml" ContentType="${partType}.${part === 'document' ? 'document.main' : part}+xml"/>`).join('')}</Types>`)
  zip.file('_rels/.rels', `<Relationships xmlns="${pkgNs}"><Relationship Id="rId1" Type="${relNs}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="${pkgNs}">${parts.slice(1).map((part, i) => `<Relationship Id="rId${i + 1}" Type="${relNs}/${part}" Target="${part}.xml"/>`).join('')}</Relationships>`)
  zip.file('word/comments.xml', `<w:comments xmlns:w="${ns}"><w:comment w:id="0" w:author="Reviewer"><w:p><w:r><w:t>Keep this comment.</w:t></w:r></w:p></w:comment></w:comments>`)
  zip.file('word/numbering.xml', `<w:numbering xmlns:w="${ns}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`)
  zip.file('word/document.xml', `<w:document xmlns:w="${ns}"><w:body>` +
    `<w:p><w:pPr><w:spacing w:after="240"/></w:pPr><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>${seed}</w:t></w:r></w:p>` +
    `<w:p><w:bookmarkStart w:id="0" w:name="ReadingNotes"/><w:commentRangeStart w:id="0"/><w:r><w:t>Reference paragraph.</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:bookmarkEnd w:id="0"/></w:p>` +
    `<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second page.</w:t></w:r></w:p>` +
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>List entry.</w:t></w:r></w:p>` +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>')
  return zip.generateAsync({ type: 'nodebuffer' })
}

function liveSelection() {
  const path = process.env.NEUPROSE_INLINE_LIVE_SETTINGS
  const url = process.env.NEUPROSE_INLINE_LIVE_BASE_URL
  const model = process.env.NEUPROSE_INLINE_LIVE_MODEL
  return path && url && model ? { path, url, model } : null
}

for (const live of [false, true]) {
  test(`Word ${live ? 'live Chinese continuation' : 'inline completion'} preserves real DOCX layout, formatting and revisions`, async ({}, info) => {
    const selection = liveSelection()
    test.skip(live && !selection, 'Requires an explicitly selected local connection and model')
    test.setTimeout(120_000)
    const profile = await mkdtemp(join(tmpdir(), 'np-docx-inline-'))
    const file = join(profile, 'reading.docx')
    const endpoint = live ? undefined : new CompletionEndpoint()
    let launched: LaunchedApp | undefined
    const launch = () => launchShell({ userDataDir: profile, onboardingSeen: true, openFile: file,
      settings: { restoreLastSession: false }, env: { NEUPROSE_AUTH_DIR: join(profile, 'auth') }, videoDir: 'docs-inline-completion',
    })
    const readZip = async () => JSZip.loadAsync(await readFile(file))
    const readBody = async () => (await readZip()).file('word/document.xml')!.async('string')
    try {
      let config = defaultAiSettings()
      if (endpoint) {
        config.provider = 'custom'
        config.providers.custom = { apiKey: 'fixture-only', baseUrl: await endpoint.listen(), model: 'chat-fixture', profile: { api: 'openai-compatible' } }
        config = resolveCustomEndpoints(config)
        endpoint.fallback = { kind: 'complete', text: fixtureText }
      } else if (selection) {
        const local = JSON.parse(await readFile(selection.path, 'utf8')) as AiSettings
        const connection = local.customEndpoints?.find(item => item.baseUrl.replace(/\/+$/, '') === selection.url)
        if (!connection) throw new Error('The selected connection is missing from local settings')
        config.customEndpoints = [connection]
      }
      config.completion = { enabled: true, provider: 'custom', customEndpointId: config.customEndpoints![0]!.id, model: live ? selection!.model : 'completion-fixture', thinking: 'auto' }
      await writeFile(join(profile, 'ai-settings.json'), JSON.stringify(config))
      await writeFile(file, await docxSample())
      launched = await launch()
      let page = await waitForPageWithUrl(launched.app, '://docs/')
      const paragraph = () => page.locator('.doc-page.ProseMirror p', { hasText: seed }).first()
      const pageBreaks = page.locator('.doc-page.ProseMirror .page-gap')
      await expect(paragraph()).toBeVisible()
      await expect(pageBreaks).toHaveCount(1)
      await paragraph().click()
      await page.keyboard.press('End')
      await page.keyboard.press('ControlOrMeta+Shift+E')
      await page.keyboard.insertText(manual)
      const ghost = page.locator('.neuprose-inline-completion-ghost')
      await expect(ghost).toBeInViewport({ timeout: 65_000 })
      const preview = await ghost.textContent() ?? ''
      expect(preview).toMatch(/\p{Script=Han}/u)
      await expect(pageBreaks).toHaveCount(1)
      await expect(paragraph()).not.toContainText(preview)
      await expect(paragraph().locator('.doc-ins')).toContainText(manual)
      await page.keyboard.press('ControlOrMeta+s')
      await expect.poll(readBody).toContain(manual)
      expect(await readBody()).not.toContain(preview)
      if (endpoint) endpoint.fallback = { kind: 'complete', text: seed + finalManual + fixtureText }
      await paragraph().click()
      await page.keyboard.press('End')
      await page.keyboard.insertText('先')
      const stoppedAt = performance.now()
      await expect(ghost).toBeInViewport({ timeout: 65_000 })
      const latencyMs = Math.round(performance.now() - stoppedAt)
      const candidate = await ghost.textContent() ?? ''
      expect(candidate).toMatch(/\p{Script=Han}/u)
      expect(candidate).not.toContain(seed)
      if (endpoint) {
        expect(candidate).toBe(fixtureText)
        expect(JSON.stringify(endpoint.requests.at(-1)?.messages)).toContain(seed + finalManual)
      }
      await page.keyboard.press('Tab')
      await expect(paragraph()).toContainText(finalManual + candidate)
      if (endpoint) endpoint.fallback = { kind: 'empty' }
      await page.keyboard.insertText(' 后续')
      await page.keyboard.press('ControlOrMeta+z')
      await expect(paragraph()).toContainText(finalManual + candidate)
      await expect(paragraph()).not.toContainText('后续')
      await page.keyboard.press('ControlOrMeta+z')
      await expect(paragraph()).toContainText(finalManual)
      await expect(paragraph()).not.toContainText(candidate)
      await page.keyboard.press('ControlOrMeta+y')
      await expect(paragraph()).toContainText(finalManual + candidate)
      await page.keyboard.press('ControlOrMeta+s')
      await expect.poll(readBody).toContain(candidate)
      const xml = await readBody()
      const insertion = [...xml.matchAll(/<w:ins\b[^>]*>([\s\S]*?)<\/w:ins>/g)].find(match => match[1]!.includes(candidate))?.[1]
      expect(insertion).toMatch(/<w:b(?:\s|\/|>)/)
      expect(insertion).toMatch(/<w:i(?:\s|\/|>)/)
      expect(xml).toContain('w:after="240"')
      expect(xml).toContain('w:name="ReadingNotes"')
      expect(xml).toContain('<w:commentRangeStart')
      expect(xml).toContain('<w:numPr>')
      expect(await (await readZip()).file('word/comments.xml')!.async('string')).toContain('Keep this comment.')
      await closeAndSaveVideo(launched, 'docs-inline-completion')
      launched = undefined
      launched = await launch()
      page = await waitForPageWithUrl(launched.app, '://docs/')
      await expect(paragraph()).toContainText(finalManual + candidate)
      await expect(paragraph().locator('.doc-ins', { hasText: candidate })).toBeVisible()
      await expect(page.locator('.doc-page.ProseMirror .doc-li')).toHaveAttribute('data-marker', '1.')
      await expect(page.locator('.doc-page.ProseMirror .page-gap')).toHaveCount(1)
      if (live) {
        const observation = JSON.stringify({ surface: 'word', model: selection!.model, latencyMs, candidate })
        await info.attach('live-completion', { body: observation, contentType: 'application/json' })
        console.log(observation)
      }
    } finally {
      try {
        if (launched) await closeAndSaveVideo(launched, 'docs-inline-completion-reopen')
      } finally {
        await endpoint?.close()
        const target = await realpath(profile)
        if (dirname(target) !== await realpath(tmpdir()) || !basename(target).startsWith('np-docx-inline-')) throw new Error('Unsafe fixture cleanup path')
        await rm(target, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 })
      }
    }
  })
}
