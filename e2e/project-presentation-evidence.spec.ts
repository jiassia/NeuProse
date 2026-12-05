import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import type { Scene, TrustedLedger } from '../packages/pipelines/src/slides/scene-contract'
import { setSlideSourceExcerpts, slideSourceExcerpts } from '../packages/pipelines/src/slides/slide-evidence'
import { moveSlide, openPptx, savePptx } from '@neuprose/pptx-engine'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('source excerpts follow a reordered native chart page into speaker preparation', async ({}, info) => {
  test.setTimeout(130_000)
  const directory = info.outputPath('材料')
  await mkdir(directory, { recursive: true })
  const scene = JSON.parse(await readFile('packages/pipelines/examples/native-demo.scene.json', 'utf8')) as Scene
  const ledger = JSON.parse(await readFile('packages/pipelines/examples/trusted-content-ledger.json', 'utf8')) as TrustedLedger
  const manuscript = ledger.claims.map(claim => claim.text).join('\n')
  await writeFile(join(directory, '模拟调查.md'), manuscript)
  const source = ledger.sources[0]!
  Object.assign(source, { kind: 'document', label: '模拟调查.md', locator: 'source:training', snapshotRevision: 'training-1' })
  ledger.sourceStatus = 'source-grounded'
  const opened = await openPptx(await readFile('docs/agent-ppt-implementation/samples/native-editable-demo.pptx'))
  expect(opened.deck.slides.length).toBe(scene.slides.length)
  for (const [index, page] of scene.slides.entries()) {
    const slide = opened.deck.slides[index]!
    slide.bodySuffix = setSlideSourceExcerpts(slide.bodySuffix, slideSourceExcerpts(ledger, page))
    slide.structureDirty = true
  }
  moveSlide(opened, 1, 0)
  const path = info.outputPath('演练.pptx')
  await writeFile(path, await savePptx(opened))
  const reopen = () => launchShell({ openFile: path, userDataDir: info.outputPath('profile'), lang: 'en', onboardingSeen: true,
    videoDir: 'project-presentation-evidence' })
  let session = await reopen()
  try {
    const page = await waitForPageWithUrl(session.app, '://slides/')
    const practice = page.getByRole('button', { name: 'Sources and Q&A practice' })
    await expect(practice).toBeVisible()
    await expect(page.locator('.notes-estimate')).toContainText('Estimated speaking time')
    await practice.click()
    const dialog = page.getByRole('dialog')
    await expect(dialog).toBeVisible()
    await dialog.getByRole('checkbox').check()
    await expect(dialog).toContainText('What still needs verification?')
    await dialog.getByRole('textbox').fill('I will verify the sampling period.')
    await dialog.locator('summary').click()
    await expect(dialog).toContainText('模拟调查.md')
    await expect(dialog).toContainText('A组10个，B组20个，C组30个。')
    await expect(dialog).not.toContainText('用于校验结构，不是已生成的成品 PPT。')
    await page.screenshot({ path: info.outputPath('演示来源与练习.png') })
    await dialog.getByRole('button', { name: 'Close' }).click()
    await practice.click()
    await expect(page.getByRole('dialog').getByRole('textbox')).toHaveValue('I will verify the sampling period.')
    await closeAndSaveVideo(session, 'practice-before-restart')
    session = await reopen()
    const reopened = await waitForPageWithUrl(session.app, '://slides/')
    await reopened.getByRole('button', { name: 'Sources and Q&A practice' }).click()
    await expect(reopened.getByRole('dialog').getByRole('textbox')).toHaveValue('')
    await reopened.getByRole('dialog').getByRole('checkbox').check()
    await expect(reopened.getByRole('dialog').getByRole('textbox')).toHaveValue('I will verify the sampling period.')
  } finally { await closeAndSaveVideo(session, 'source-practice') }
})
