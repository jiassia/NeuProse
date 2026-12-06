import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import PptxGenJS from 'pptxgenjs'
import JSZip from 'jszip'
import { addMedia, elementDurableId, elementSpid, matchesElementRef, openPptx, savePptx, setSlideAnimations, setSlideTransition } from '@neuprose/pptx-engine'
import { launchShell, waitForPageWithUrl, closeAndSaveVideo } from './helpers'
import { invoke, snapshot } from './agent-v3-helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'

async function protectedDeck() {
  const deck = new PptxGenJS()
  for (let n = 1; n <= 15; n++) {
    const slide = deck.addSlide()
    slide.addText('项目数据与结论 ' + n, { x: 1, y: 1, w: 7, h: 1 })
    slide.addNotes('第 ' + n + ' 页的原始备注')
    if (n === 4) slide.addChart(deck.ChartType.bar, [{ name: '合计', labels: ['001', '002'], values: [150, 60] }], { x: 1, y: 2, w: 6, h: 3 })
  }
  const opened = await openPptx(Buffer.from(await deck.write({ outputType: 'arraybuffer' }) as ArrayBuffer))
  const video = await readFile(resolve(__dirname, 'assets/click-sequence-video.mp4'))
  const added = addMedia(opened, 11, { kind: 'video', ext: 'mp4', bytes: video,
    offset: { x: 100000, y: 900000, cx: 3100000, cy: 1800000 }, name: '演讲素材' })!
  const mediaSlide = opened.deck.slides[11]!
  setSlideTransition(mediaSlide, 'fade')
  const spid = elementSpid(mediaSlide.elements.find(element => element.id === added.elementId)!)!
  setSlideAnimations(mediaSlide, [{ spid, effect: 'mediaPlay', trigger: 'onClick', durationMs: 0, delayMs: 0, mediaKind: 'video' }])
  return savePptx(opened)
}

test('saving one slide note preserves 15 slides, the native chart, embedded video, animation and transition', async ({}, info) => {
  test.setTimeout(90000)
  const path = info.outputPath('汇报.pptx'), bytes = await protectedDeck()
  await writeFile(path, bytes)
  const before = await JSZip.loadAsync(bytes)
  const launch = () => launchShell({ openFile: path, lang: 'en', onboardingSeen: true, videoDir: 'folder-slides-roundtrip' })
  let session = await launch()
  const note = '复核第 8 页：合计 210。'
  try {
    for (const editing of [true, false]) {
      const page = await waitForPageWithUrl(session.app, '://slides/')
      // A presenter with no microphone must still be able to edit and save speaker notes.
      if (editing) await page.evaluate(() => {
        Object.defineProperty(navigator, 'mediaDevices', { configurable: true, value: {
          enumerateDevices: async () => [],
          getUserMedia: async () => { throw new DOMException('No microphone', 'NotFoundError') },
        } })
      })
      await page.locator('.thumb').filter({ has: page.locator('.thumb-num', { hasText: /^8$/ }) }).click()
      const notes = page.locator('.notes-pane textarea')
      if (!(await notes.isVisible())) await page.locator('.status-notes-btn').click()
      await expect(notes).toHaveValue(editing ? /第 8 页的原始备注/ : note)
      if (!editing) {
        await page.screenshot({ path: info.outputPath('演示重开.png') })
        break
      }
      await notes.fill(note)
      await page.getByRole('button', { name: /^Save \(/ }).click()
      const unpack = async () => JSZip.loadAsync(await readFile(path))
      await expect.poll(async () => (await (await unpack()).file('ppt/notesSlides/notesSlide8.xml')!.async('string')).includes(note)).toBe(true)
      const saved = await unpack()
      expect(Object.keys(saved.files).filter(name => /^ppt\/slides\/slide\d+\.xml$/.test(name))).toHaveLength(15)
      const protectedParts = Object.keys(before.files).filter(name => /^ppt\/(slides\/slide\d+\.xml|notesSlides\/notesSlide(?!8\.)\d+\.xml|charts\/chart\d+\.xml|media\/.+\.mp4)$/.test(name))
      expect(protectedParts).toContain('ppt/charts/chart1.xml')
      expect(protectedParts.some(name => name.endsWith('.mp4'))).toBe(true)
      for (const part of protectedParts) expect(await saved.file(part)!.async('nodebuffer'), part).toEqual(await before.file(part)!.async('nodebuffer'))
      expect(await saved.file('ppt/slides/slide12.xml')!.async('string')).toMatch(/<p:timing\b/)
      expect(await saved.file('ppt/slides/slide12.xml')!.async('string')).toMatch(/<p:transition\b/)
      await closeAndSaveVideo(session, 'slides-edited')
      session = await launch()
    }
  } finally { await closeAndSaveVideo(session, 'slides-reopened') }
})

test('the native agent previews and rewrites just the chosen slide title while preserving all notes and other slides', async ({}, info) => {
  test.setTimeout(120000)
  const path = info.outputPath('选页稿.pptx'), profile = info.outputPath('profile'), title = '范围已复核的项目数据'
  const bytes = await protectedDeck(), before = await JSZip.loadAsync(bytes)
  const deck = await openPptx(bytes), original = deck.deck.slides[7].elements[0], id = elementDurableId(original)!
  const ops = [{ op: 'setText', target: { slide: 's_8', el: id }, paragraphs: [{ runs: [{ text: title }] }] }]
  let inspected = '', preview = ''
  const model = createAgentScriptedProvider({ nativePlans: [{
    marker: 'REVISE_TITLE_EIGHT', goal: 'single-slide-revision', tools: [
      { name: 'slides_read', input: { start: 7, count: 1 } }, { name: 'slides_apply_txn', input: { ops, dryRun: true } },
      { name: 'slides_apply_txn', input: { ops } },
    ], beforeTool: async (i, r) => {
      if (i === 1) inspected = String(r[0])
      if (i === 2) { preview = String(r[1]); expect(await readFile(path)).toEqual(Buffer.from(bytes)) }
    }, completionText: '指定页标题已改写。',
  }] })
  const port = await model.start()
  await mkdir(profile, { recursive: true })
  await writeFile(path, bytes)
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: {
    custom: { model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1' },
  } }))
  const start = () => launchShell({ openFile: path, userDataDir: profile, lang: 'en', onboardingSeen: true, videoDir: 'one-slide-agent' })
  let session = await start()
  try {
    const page = await waitForPageWithUrl(session.app, '://slides/')
    await page.locator('.thumb').filter({ has: page.locator('.thumb-num', { hasText: /^8$/ }) }).click()
    const get = async () => snapshot(await invoke(page, { type: 'bootstrap' }))
    const state = await get()
    expect((await invoke(page, { type: 'run.start', conversationId: state.selectedConversationId!, requestId: 'change-title',
      editTargetDocumentId: state.document.documentId, prompt: 'REVISE_TITLE_EIGHT 只修改第八页已有标题，先预览再应用。' })).ok).toBe(true)
    await expect.poll(async () => (await get()).messages.map(m => m.text), { timeout: 60000 }).toContain('指定页标题已改写。')
    expect(inspected).toContain('项目数据与结论 8')
    expect(preview).toMatch(/"dryRun"\s*:\s*true/)
    await page.getByRole('button', { name: /^Save \(/ }).click()
    await expect.poll(async () => (await JSZip.loadAsync(await readFile(path))).file('ppt/slides/slide8.xml')!.async('string')).toContain(title)
    const after = await JSZip.loadAsync(await readFile(path))
    for (const part of Object.keys(before.files).filter(p => /^(ppt\/(slides\/slide\d+\.xml|notesSlides\/notesSlide\d+\.xml|charts\/chart\d+\.xml|media\/.+\.mp4))$/.test(p) && p !== 'ppt/slides/slide8.xml'))
      expect(await after.file(part)!.async('nodebuffer'), part).toEqual(await before.file(part)!.async('nodebuffer'))
    await closeAndSaveVideo(session, 'edited-title')
    session = await start()
    const reopened = await waitForPageWithUrl(session.app, '://slides/')
    await reopened.locator('.thumb').filter({ has: reopened.locator('.thumb-num', { hasText: /^8$/ }) }).click()
    const savedTitle = (await openPptx(await readFile(path))).deck.slides[7].elements[0]
    expect(elementSpid(savedTitle)).toBe(elementSpid(original))
    expect(matchesElementRef(savedTitle, id)).toBe(true)
  } finally { await closeAndSaveVideo(session, 'reopened-title'); await model.close() }
})
