import { copyFile, mkdir, readFile, writeFile } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import { defaultAiSettings } from '@neuprose/ai-provider'
import { expect, test, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

const positiveOnly = process.env.NEUPROSE_WORD_LIVE_POSITIVE === '1'
const positiveSeed = '每天整理完材料后，我会读十分钟打印稿。读完以后，我会'
const reviewerNote = '复核附记。检查图表和正文的对应关系时，先按页码记录疑点，再回到原始材料逐项确认。'
const cases = positiveOnly ? [
  { id: 'CN01-new', file: '长稿.docx', marker: positiveSeed, minimumPageGaps: 24 },
] : [
  { id: 'CN01', file: 'CN01-spatial-study.docx', marker: '3.2 本段是合成验证材料。', minimumPageGaps: 9 },
  { id: 'CN02', file: 'CN02-geographic-review.docx', marker: '2.2 本段是合成验证材料。', minimumPageGaps: 1 },
]
const prompt = positiveOnly ? '在笔记本里' : '下一轮复核时，我们首先需要核对'
const followup = positiveOnly ? '先' : '各组的'
const origin = process.env.NEUPROSE_WORD_LIVE_ORIGIN
const model = process.env.NEUPROSE_INLINE_LIVE_MODEL
const maxOutput = Number(process.env.NEUPROSE_WORD_LIVE_MAX_OUTPUT ?? 0)
const captureOnly = process.env.NEUPROSE_WORD_LIVE_CAPTURE_ONLY === '1'
const replayCheck = process.env.NEUPROSE_WORD_LIVE_EXPECT_REPLAY === '1'
const wireLog = process.env.NEUPROSE_WORD_LIVE_STREAM
const replayParagraph = '本段是合成验证材料。模拟样点在三种观测窗口中重复采样，逐项核对记录并保留原始数据，用于检查自动排版后的正文格式、分页和对象完整性。'
const replayTitle = '样点观测窗口研究综述'

async function modelResponses(): Promise<{ raw: string, number: number }[]> {
  if (!wireLog) return []
  const body = await readFile(wireLog, 'utf8').catch(error => {
    if (error.code === 'ENOENT') return ''
    throw error
  })
  return body.trim().split('\n').filter(Boolean).map(line => JSON.parse(line))
}

async function modelTokens() {
  const response = await fetch(`${origin}/metrics`)
  if (!response.ok) throw new Error(`Local metrics returned HTTP ${response.status}`)
  const metric = (await response.text()).match(/^llamacpp:tokens_predicted_total\s+([0-9.]+)/m)?.[1]
  if (metric === undefined) throw new Error('Server did not expose predicted token counter')
  return Number(metric)
}

async function snapshotBody(page: Page) {
  return page.locator('.doc-live .doc-page.ProseMirror').first().evaluate(editor => ({
    pageGaps: editor.querySelectorAll('.page-gap').length,
    sections: editor.querySelectorAll('.doc-sect-break-mark').length,
    tables: editor.querySelectorAll('table:not(.page-gap table)').length,
    images: editor.querySelectorAll('img:not(.page-gap img)').length,
    headings: [...editor.querySelectorAll('h1,h2,h3,h4,h5,h6')].map(heading => heading.textContent),
  }))
}

for (const sample of cases) {
  test(`${sample.id} real Chinese model continuation on a Word manuscript`, async () => {
    const info = test.info()
    test.skip(!origin || !model, 'Requires an explicitly selected local model server')
    test.setTimeout(240_000)
    const target = info.outputPath('accepted.docx')
    const untouched = info.outputPath('original.docx')
    const previewOnly = info.outputPath('manual-only.docx')
    const profile = info.outputPath('profile')
    const custom = { id: 'word-live-llama', name: 'Local llama.cpp', baseUrl: `${origin}/v1`, apiKey: '', model: model!, api: 'openai-compatible' as const, idleTimeoutMs: 100_000,
      ...(maxOutput > 0 ? { modelProfiles: [{ id: model!, maxTokens: maxOutput, ...(positiveOnly ? { omitTemperature: true } : {}) }] } : {}),
    }
    expect(new URL(custom.baseUrl).hostname).toBe('127.0.0.1')
    const settings = defaultAiSettings()
    settings.customEndpoints = [custom]
    settings.completion = { enabled: true, provider: 'custom', customEndpointId: custom.id, model: model!, thinking: 'auto' }
    const start = () => launchShell({ userDataDir: profile, openFile: target, onboardingSeen: true,
      lang: 'zh', settings: { restoreLastSession: false }, env: { NEUPROSE_AUTH_DIR: join(profile, 'auth') }, videoDir: 'word-live-manuscript' })
    const bodyOnDisk = async () => (await JSZip.loadAsync(await readFile(target))).file('word/document.xml')!.async('string')
    let app: LaunchedApp | undefined
    const metricsStart = await modelTokens()
    const responsesBefore = await modelResponses()
    try {
      const fixture = positiveOnly ? resolve('思路/功能完善 (1)/功能完善/本地验证/长稿.docx') : resolve('测试/word-formatting-v2/samples', sample.file)
      await copyFile(fixture, untouched)
      if (positiveOnly) {
        // Seed a natural editing location without replacing the manuscript or its authored objects.
        const source = await JSZip.loadAsync(await readFile(untouched))
        const xml = await source.file('word/document.xml')!.async('string')
        const closingSection = xml.lastIndexOf('<w:sectPr')
        expect(closingSection).toBeGreaterThan(-1)
        source.file('word/document.xml', xml.slice(0, closingSection) + `<w:p><w:r><w:t>${reviewerNote}</w:t></w:r></w:p><w:p><w:r><w:t>${positiveSeed}</w:t></w:r></w:p>` + xml.slice(closingSection))
        await writeFile(untouched, await source.generateAsync({ type: 'nodebuffer' }))
      }
      await copyFile(untouched, target)
      await mkdir(profile, { recursive: true })
      await writeFile(join(profile, 'ai-settings.json'), JSON.stringify(settings))
      app = await start()
      let page = await waitForPageWithUrl(app.app, '://docs/')
      const paragraph = () => page.locator('.doc-live .doc-page.ProseMirror > p', { hasText: sample.marker }).first()
      const ghost = () => page.locator('.neuprose-inline-completion-ghost')
      await expect(paragraph()).toBeVisible()
      const priorText = await paragraph().textContent() ?? ''
      await paragraph().click()
      await page.keyboard.press('End')
      const endOffset = await paragraph().evaluate(element => {
        const selection = window.getSelection()!
        if (!selection.anchorNode || !element.contains(selection.anchorNode)) return -1
        const range = document.createRange()
        range.setStart(element, 0)
        range.setEnd(selection.anchorNode, selection.anchorOffset)
        return range.toString().length
      })
      if (endOffset !== priorText.length) {
        await paragraph().evaluate(element => {
          const range = document.createRange()
          range.selectNodeContents(element)
          range.collapse(false)
          const selection = window.getSelection()!
          selection.removeAllRanges()
          selection.addRange(range)
        })
      }
      await expect.poll(async () => (await snapshotBody(page)).pageGaps).toBeGreaterThanOrEqual(sample.minimumPageGaps)
      const initial = await snapshotBody(page)
      const paragraphsInXml = (xml: string) => page.evaluate(xml => {
        const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        const doc = new DOMParser().parseFromString(xml, 'text/xml')
        return Array.from(doc.getElementsByTagNameNS(ns, 'p'), paragraph =>
          Array.from(paragraph.getElementsByTagNameNS(ns, 't'), node => node.textContent).join(''),
        )
      }, xml)
      const originalXml = await bodyOnDisk()
      const readWrittenParagraph = async () => (await paragraphsInXml(await bodyOnDisk())).find(text => text.startsWith(sample.marker))
      await page.keyboard.insertText(prompt)
      const t0 = performance.now()
      await expect(paragraph()).toHaveText(priorText + prompt)
      if (replayCheck) {
        expect(wireLog).toBeTruthy()
        await expect.poll(async () => (await modelResponses()).length, { timeout: 110_000 }).toBe(responsesBefore.length + 1)
        const wire = (await modelResponses()).at(-1)!
        const lines = wire.raw.trim().split('\n').map(line => line.trim()).filter(Boolean)
        const originalParagraphs = await paragraphsInXml(originalXml)
        expect(originalParagraphs).toContain(lines[0])
        if (sample.id === 'CN02') {
          expect(lines[0]).toBe(replayTitle)
          expect(lines).toContain(replayParagraph)
          expect(originalParagraphs).toContain(replayParagraph)
        } else {
          expect(lines).toHaveLength(1)
          expect(lines[0]).toContain(replayParagraph)
        }
        const replayBecameVisible = await ghost().waitFor({ state: 'visible', timeout: 700 }).then(() => true, () => false)
        expect(replayBecameVisible).toBe(false)
        await expect(ghost()).toHaveCount(0)
        await page.keyboard.press('ControlOrMeta+s')
        await expect.poll(readWrittenParagraph).toBe(priorText + prompt)
        await copyFile(target, previewOnly)
        const afterTyping = await snapshotBody(page)
        await closeAndSaveVideo(app, 'word-live-manuscript')
        app = undefined
        app = await start()
        page = await waitForPageWithUrl(app.app, '://docs/')
        await expect(paragraph()).toHaveText(priorText + prompt)
        await paragraph().scrollIntoViewIfNeeded()
        await expect.poll(() => snapshotBody(page)).toEqual(afterTyping)
        expect((await modelResponses()).length).toBe(responsesBefore.length + 1)
        const metricsEnd = await modelTokens()
        expect(metricsEnd).toBeGreaterThan(metricsStart)
        const result = { mode: 'replay-suppressed', sample, model, priorText, prompt, followup: '', candidate: '', unaccepted: wire.raw,
          recognitionLatencyMs: Math.round(performance.now() - t0), metricsStart, metricsEnd, initial, acceptedSnapshot: afterTyping,
          reopened: await snapshotBody(page), modelResponseNumber: wire.number }
        await page.screenshot({ path: info.outputPath('reopened.png') })
        await writeFile(info.outputPath('result.json'), JSON.stringify(result, null, 2))
        console.log(JSON.stringify(result))
        return
      }
      await expect(ghost()).toBeInViewport({ timeout: 85_000 })
      const previewLatencyMs = Math.round(performance.now() - t0)
      const unaccepted = await ghost().textContent() ?? ''
      expect(unaccepted.match(/\p{Script=Han}/gu)?.length ?? 0).toBeGreaterThan(3)
      if (captureOnly) {
        await writeFile(info.outputPath('observation.json'), JSON.stringify({ sample, unaccepted, previewLatencyMs }, null, 2))
        return
      }
      const previewSnapshot = await snapshotBody(page)
      expect({ ...previewSnapshot, pageGaps: initial.pageGaps }).toEqual(initial)
      await page.screenshot({ path: info.outputPath('preview.png') })
      await page.keyboard.press('ControlOrMeta+s')
      await expect.poll(readWrittenParagraph).toBe(priorText + prompt)
      await copyFile(target, previewOnly)
      await page.keyboard.insertText(followup)
      const t1 = performance.now()
      await expect(paragraph()).toHaveText(priorText + prompt + followup)
      await expect(ghost()).toBeInViewport({ timeout: 85_000 })
      const acceptedLatencyMs = Math.round(performance.now() - t1)
      const candidate = await ghost().textContent() ?? ''
      expect(candidate.match(/\p{Script=Han}/gu)?.length ?? 0).toBeGreaterThan(3)
      expect(candidate).not.toMatch(/[\r\n]/)
      if (positiveOnly) {
        const prose = (text: string) => text.replace(/[\p{P}\p{Z}\s]/gu, '')
        expect(prose((await paragraphsInXml(originalXml)).join('')).includes(prose(candidate))).toBe(false)
        expect(candidate).not.toContain(positiveSeed)
      }
      const finalText = priorText + prompt + followup + candidate
      await page.keyboard.press('Tab')
      await expect(paragraph()).toHaveText(finalText)
      await page.keyboard.press('ControlOrMeta+z')
      await expect(paragraph()).toHaveText(priorText + prompt + followup)
      await page.keyboard.press('ControlOrMeta+y')
      await expect(paragraph()).toHaveText(finalText)
      await page.keyboard.press('ControlOrMeta+s')
      await expect.poll(readWrittenParagraph).toBe(finalText)
      const acceptedSnapshot = await snapshotBody(page)
      expect({ ...acceptedSnapshot, pageGaps: initial.pageGaps }).toEqual(initial)
      await closeAndSaveVideo(app, 'word-live-manuscript')
      app = undefined
      app = await start()
      page = await waitForPageWithUrl(app.app, '://docs/')
      await expect(paragraph()).toHaveText(finalText)
      await paragraph().scrollIntoViewIfNeeded()
      await expect.poll(() => snapshotBody(page)).toEqual(acceptedSnapshot)
      await page.screenshot({ path: info.outputPath('reopened.png') })
      const metricsEnd = await modelTokens()
      expect(metricsEnd).toBeGreaterThan(metricsStart)
      const result = { sample, model, priorText, prompt, followup, unaccepted, candidate, previewLatencyMs, acceptedLatencyMs,
        metricsStart, metricsEnd, initial, previewSnapshot, acceptedSnapshot, reopened: await snapshotBody(page) }
      await writeFile(info.outputPath('result.json'), JSON.stringify(result, null, 2))
      console.log(JSON.stringify(result))
    } finally {
      if (app) await closeAndSaveVideo(app, 'word-live-manuscript')
    }
  })
}
