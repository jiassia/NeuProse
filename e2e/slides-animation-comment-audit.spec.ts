import { expect, test, type Page } from '@playwright/test'
import { readFile, writeFile } from 'node:fs/promises'
import PptxGenJS from 'pptxgenjs'
import { addSlideComment, elementSpid, getSlideAnimations, getSlideComments, openPptx, savePptx, setSlideAnimations } from '@neuprose/pptx-engine'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

const animationTitle = 'Revenue narrative'
const comparisonTitle = 'Operating costs'
const secondSlideComment = 'Leave the operating-cost calculation unchanged.'
const editorComment = 'Confirm the footnote when n < 5 & totals are rounded.'

async function createFixture(path: string) {
  const deck = new PptxGenJS()
  deck.layout = 'LAYOUT_WIDE'
  const slide = deck.addSlide()
  slide.addText([
    { text: 'Revenue grew this period.', options: { breakLine: true } },
    { text: 'The baseline is January.' },
  ], { objectName: animationTitle, x: 1, y: 1, w: 5, h: 1.8, fill: { color: 'E0EDFF' }, fontSize: 22 })
  slide.addText('Operating costs were stable.', { objectName: comparisonTitle, x: 7, y: 1, w: 5, h: 1.8, fill: { color: 'F6E2CE' }, fontSize: 22 })
  deck.addSlide().addText('Appendix', { x: 1, y: 1, w: 5, h: 1 })
  const opened = await openPptx(Buffer.from(await deck.write({ outputType: 'arraybuffer' }) as ArrayBuffer))
  const [first, second] = opened.deck.slides[0].elements.map(element => elementSpid(element)!)
  expect(first).toBeGreaterThan(0)
  expect(second).toBeGreaterThan(first)
  setSlideAnimations(opened.deck.slides[0], [
    { spid: first, effect: 'fade', trigger: 'onClick', durationMs: 500, delayMs: 0 },
    { spid: second, effect: 'flyIn', trigger: 'withPrev', durationMs: 700, delayMs: 200, direction: 'left' },
  ])
  addSlideComment(opened, 0, { author: 'Reviewer A', initials: 'RA', text: 'The opening slide is approved.' })
  addSlideComment(opened, 1, { author: 'Reviewer B', initials: 'RB', text: secondSlideComment })
  await writeFile(path, await savePptx(opened))
  return { first, second }
}

async function showRibbonGroup(page: Page, control: ReturnType<Page['getByRole']>, group: RegExp) {
  if (await control.isVisible()) return
  const trigger = page.getByRole('button', { name: group }).and(page.locator('.np-rg-trigger')).first()
  if (await trigger.isVisible()) await trigger.click()
  else {
    const overflow = page.getByTestId('ribbon-overflow-more')
    if (await overflow.isVisible()) {
      await overflow.click()
      await page.getByRole('menuitem', { name: group }).click()
    }
  }
  await expect(control).toBeVisible()
}

async function openAnimationPane(page: Page) {
  await page.locator('[role="tab"][data-tab="animations"]').click()
  const pane = page.getByRole('button', { name: 'Animation Pane', exact: true })
  await showRibbonGroup(page, pane, /^Advanced Animation$/)
  await pane.click()
  await expect(page.locator('.anim-pane')).toBeVisible()
}

async function selectSlide(page: Page, number: number) {
  await page.locator('.thumb').filter({ has: page.locator('.thumb-num', { hasText: new RegExp(`^${number}$`) }) }).click()
}

test('animation pane adds, removes, reorders and previews a paragraph sequence that persists in PPTX', async ({}, info) => {
  test.setTimeout(145_000)
  const path = info.outputPath('animation-sequence.pptx'), ids = await createFixture(path)
  const before = await openPptx(await readFile(path))
  const start = () => launchShell({ openFile: path, lang: 'en', onboardingSeen: true, videoDir: 'slides-animation-audit' })
  let session: LaunchedApp | undefined = await start()
  try {
    const page = await waitForPageWithUrl(session.app, '://slides/')
    await selectSlide(page, 1)
    await openAnimationPane(page)
    const rows = page.locator('.anim-pane .anim-row')
    await expect(rows.locator('.anim-row-target')).toHaveText([animationTitle, comparisonTitle])

    const stage = page.locator('.stage-rel').first()
    const box = await stage.boundingBox()
    if (!box) throw new Error('Slide editing canvas is unavailable')
    await page.mouse.click(box.x + box.width * (3 / 13.333333), box.y + box.height * (1.7 / 7.5))
    const add = page.getByRole('button', { name: 'Add Animation', exact: true })
    await showRibbonGroup(page, add, /^Advanced Animation$/)
    await add.click()
    await page.locator('.rb-anim-menu').getByRole('button', { name: 'Pulse', exact: true }).click()
    await expect(rows.locator('.anim-row-effect')).toHaveText(['Fade', 'Fly In', 'Pulse'])
    await rows.nth(2).hover()
    await rows.nth(2).getByRole('button', { name: 'Remove this animation' }).click()
    await expect(rows).toHaveCount(2)

    const byParagraph = page.getByRole('button', { name: 'By Paragraph', exact: true })
    await showRibbonGroup(page, byParagraph, /^Advanced Animation$/)
    await byParagraph.click()
    const fade = page.getByRole('button', { name: 'Fade', exact: true })
    await showRibbonGroup(page, fade, /^Animation$/)
    await fade.click()
    const targets = rows.locator('.anim-row-target')
    await expect(targets).toHaveText([comparisonTitle, `${animationTitle} · paragraph 1`, `${animationTitle} · paragraph 2`])
    await rows.first().hover()
    await rows.first().getByRole('button', { name: 'Move Down' }).click()
    await expect(targets).toHaveText([`${animationTitle} · paragraph 1`, comparisonTitle, `${animationTitle} · paragraph 2`])
    await rows.nth(1).hover()
    await rows.nth(1).getByRole('button', { name: 'Move Down' }).click()
    const order = [`${animationTitle} · paragraph 1`, `${animationTitle} · paragraph 2`, comparisonTitle]
    await expect(targets).toHaveText(order)

    await rows.last().click()
    const timing = page.locator('.rb-anim-timing')
    const trigger = timing.locator('[data-tip="Trigger (on click / with previous / after previous)"]')
    await showRibbonGroup(page, trigger, /^Timing$/)
    await trigger.click()
    await page.getByRole('option', { name: 'After Previous', exact: true }).click()
    await expect(rows.last()).toHaveAttribute('data-tip', /After Previous/)
    for (const [title, value, tooltip] of [
      ['Animation duration (seconds)', '0.80', /0\.80 s/],
      ['Delay after the trigger before starting (seconds)', '0.35', /delay 0\.35 s/],
    ] as const) {
      const input = timing.getByTitle(title)
      await input.fill(value)
      await input.press('Enter')
      await expect(rows.last()).toHaveAttribute('data-tip', tooltip)
    }
    await page.keyboard.press('Escape')
    await page.getByRole('button', { name: 'Play animation preview for this slide' }).click()
    const preview = page.locator('.anim-preview-overlay')
    await expect(preview).toBeVisible()
    await expect(preview).toHaveCount(0, { timeout: 15_000 })
    await page.getByRole('button', { name: /^Save \(/ }).click()

    await expect.poll(async () => (await openPptx(await readFile(path))).deck.slides[0].elements.length).toBe(2)
    const readBack = async () => getSlideAnimations((await openPptx(await readFile(path))).deck.slides[0]).map(
      ({ spid, effect, trigger, durationMs, delayMs, paragraph }) => ({ spid, effect, trigger, durationMs, delayMs, paragraph }),
    )
    await expect.poll(readBack).toEqual([
      { spid: ids.first, effect: 'fade', trigger: 'onClick', durationMs: 500, delayMs: 0, paragraph: 0 },
      { spid: ids.first, effect: 'fade', trigger: 'onClick', durationMs: 500, delayMs: 0, paragraph: 1 },
      { spid: ids.second, effect: 'flyIn', trigger: 'afterPrev', durationMs: 800, delayMs: 350, paragraph: undefined },
    ])
    const after = await openPptx(await readFile(path))
    expect(after.archive.readText('ppt/slides/slide2.xml')).toBe(before.archive.readText('ppt/slides/slide2.xml'))
    await closeAndSaveVideo(session, 'slides-animation-edited')
    session = undefined

    session = await start()
    const reopened = await waitForPageWithUrl(session.app, '://slides/')
    await selectSlide(reopened, 1)
    await openAnimationPane(reopened)
    await expect(reopened.locator('.anim-pane .anim-row-target')).toHaveText(order)
    await expect(reopened.locator('.anim-pane .anim-row').last()).toHaveAttribute('data-tip', /After Previous.*0\.80 s.*delay 0\.35 s/)
  } finally { if (session) await closeAndSaveVideo(session, 'slides-animation-reopened') }
})

test('slide-scoped comments retain both imported reviewers and the local author after reopening', async ({}, info) => {
  test.setTimeout(100_000)
  const path = info.outputPath('review-comments.pptx')
  await createFixture(path)
  const start = () => launchShell({ openFile: path, lang: 'en', onboardingSeen: true, videoDir: 'slides-comment-audit', settings: { authorName: 'Editor QA' } })
  const readComments = async () => {
    const deck = await openPptx(await readFile(path))
    return deck.deck.slides.map(slide => getSlideComments(deck.archive, slide.path))
  }
  const imported = await readComments()
  let session: LaunchedApp | undefined = await start()
  async function openComments(page: Page, slide: number) {
    await selectSlide(page, slide)
    await page.locator('[role="tab"][data-tab="review"]').click()
    const open = page.getByRole('button', { name: /^New Comment$/ })
    await showRibbonGroup(page, open, /^Comments$/)
    await open.click()
    const panel = page.locator('.comments-pane:not(.anim-pane)').filter({ has: page.locator('.comment-new') })
    await expect(panel.locator('.ai-panel-title')).toHaveText(`Comments · Slide ${slide}`)
    return panel
  }
  try {
    const page = await waitForPageWithUrl(session.app, '://slides/')
    const panel = await openComments(page, 2)
    await expect(panel.locator('.comment-author')).toHaveText(['Reviewer B'])
    await expect(panel.locator('.comment-text')).toHaveText([secondSlideComment])
    await panel.locator('textarea').fill(editorComment)
    await panel.getByRole('button', { name: 'Post', exact: true }).click()
    await expect(panel.locator('.comment-author')).toHaveText(['Reviewer B', 'Editor QA'])
    await expect(panel.locator('.comment-text')).toHaveText([secondSlideComment, editorComment])
    await selectSlide(page, 1)
    await expect(panel.locator('.comment-author')).toHaveText(['Reviewer A'])
    await expect(panel.getByText(editorComment, { exact: true })).toHaveCount(0)
    await page.getByRole('button', { name: /^Save \(/ }).click()
    await expect.poll(async () => (await readComments())[1].map(comment => comment.text)).toEqual([secondSlideComment, editorComment])
    const saved = await readComments()
    expect(saved[0]).toEqual(imported[0])
    expect(saved[1][0]).toEqual(imported[1][0])
    expect(saved[1][1]).toMatchObject({ author: 'Editor QA', initials: 'EQ', text: editorComment })
    expect(saved[1][1].authorId).not.toBe(saved[1][0].authorId)
    expect(Number.isNaN(Date.parse(saved[1][1].dt))).toBe(false)
    await closeAndSaveVideo(session, 'slides-comment-edited')
    session = undefined

    session = await start()
    const reopened = await waitForPageWithUrl(session.app, '://slides/')
    const after = await openComments(reopened, 2)
    await expect(after.locator('.comment-author')).toHaveText(['Reviewer B', 'Editor QA'])
    await expect(after.locator('.comment-text')).toHaveText([secondSlideComment, editorComment])
    await selectSlide(reopened, 1)
    await expect(after.locator('.comment-author')).toHaveText(['Reviewer A'])
  } finally { if (session) await closeAndSaveVideo(session, 'slides-comment-reopened') }
})
