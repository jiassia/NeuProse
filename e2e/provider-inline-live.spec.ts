import { copyFile, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { AlignmentType, Document, Footer, Header, Packer, Paragraph, Table, TableCell, TableRow, TextRun } from 'docx'
import { parseDocx } from '@neuprose/docx-engine'
import { expect, test } from '@playwright/test'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'
import { placeCaretAfter, visibleDocumentText } from './markdown-inline-completion-helpers'

const settings = process.env.NEUPROSE_COMPLETION_TEST_SETTINGS
const seed = '每天整理完观察记录，我会把需要再查的材料列成一份清单。下一步，我准备'
const input = '先把'
const code = '\n\n```ts\nconst sample = 18\n```\n'

async function manuscript() {
  const sections = Array.from({ length: 2 }, (_, section) => {
    const children: (Paragraph | Table)[] = []
    for (let i = 0; i < 15; i++) {
      children.push(new Paragraph({ pageBreakBefore: i > 0, heading: 'Heading1', text: '观察记录 ' + (section * 15 + i + 1) }))
      children.push(new Paragraph('这是一份虚构的观察日志。小组先登记日期，再核对编号。'.repeat(14)))
      if (i === 0) children.push(new Table({ rows: [new TableRow({ children: [
        new TableCell({ children: [new Paragraph('样本编号')] }), new TableCell({ children: [new Paragraph('日期')] }),
      ] })] }))
    }
    if (section === 1) children.push(new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: seed, italics: true })] }))
    return { headers: { default: new Header({ children: [new Paragraph('合成测试稿')] }) },
      footers: { default: new Footer({ children: [new Paragraph('内部复核')] }) }, children }
  })
  return Packer.toBuffer(new Document({ sections }))
}

for (const mode of ['docs', 'visual', 'source'] as const) {
  test('live completion uses the selected provider in ' + mode, async () => {
    const info = test.info()
    test.skip(!settings, 'Requires explicitly supplied completion settings')
    test.setTimeout(180_000)
    const profile = await mkdtemp(join(tmpdir(), 'neu-live-completion-'))
    const doc = mode === 'docs'
    const file = info.outputPath(doc ? 'accepted.docx' : 'accepted.md')
    let session: LaunchedApp | undefined
    try {
      await copyFile(settings!, join(profile, 'ai-settings.json'))
      if (doc) {
        await writeFile(file, await manuscript())
        await copyFile(file, info.outputPath('original.docx'))
      } else await writeFile(file, '# 复核\n\n' + seed + code)
      const options = { userDataDir: profile, openFile: file, onboardingSeen: true, lang: 'zh', videoDir: 'provider-inline' }
      session = await launchShell(options)
      const view = doc ? 'docs' : 'markdown'
      const page = await waitForPageWithUrl(session.app, '://' + view + '/')
      const target = doc ? page.locator('.doc-live .doc-page.ProseMirror p', { hasText: seed }).last() : await placeCaretAfter(page, mode, seed)
      if (doc) { await target.click(); await page.keyboard.press('End') }
      await page.keyboard.insertText(input)
      const ghost = page.locator('.neuprose-inline-completion-ghost')
      await expect(ghost).toBeVisible({ timeout: 80_000 })
      const suggestion = (await ghost.textContent())!
      expect(suggestion).toMatch(/[\u3400-\u9fff]/)
      const bounds = await ghost.evaluate(el => {
        const r = el.getBoundingClientRect()
        return r.left >= 0 && r.right <= innerWidth + 1 && r.top >= 0 && r.bottom <= innerHeight + 1
      })
      expect(bounds).toBe(true)
      if (doc) {
        expect(await target.textContent()).toBe(seed + input)
        const box = await target.boundingBox(), overlay = await ghost.boundingBox()
        expect(overlay!.x).toBeGreaterThanOrEqual(box!.x - 1)
        expect(overlay!.x + overlay!.width).toBeLessThanOrEqual(box!.x + box!.width + 1)
      } else expect(await visibleDocumentText(page, mode)).not.toContain(seed + input + suggestion)
      await page.keyboard.press('ControlOrMeta+s')
      const textOnDisk = async () => doc ? (await parseDocx(await readFile(file))).blocks.flatMap(block =>
        block.runs?.map(run => run.text).join('') ?? []).at(-1) : await readFile(file, 'utf8')
      const expected = (end: string) => doc ? seed + input + end : '# 复核\n\n' + seed + input + end + code
      await expect.poll(textOnDisk).toBe(expected(''))
      if (doc) await copyFile(file, info.outputPath('manual-only.docx'))
      await page.keyboard.press('Tab')
      await page.keyboard.press('ControlOrMeta+z')
      if (doc) await expect(target).toHaveText(seed + input)
      else expect(await visibleDocumentText(page, mode)).not.toContain(seed + input + suggestion)
      await page.keyboard.press('ControlOrMeta+y')
      await page.keyboard.press('ControlOrMeta+s')
      await expect.poll(textOnDisk).toBe(expected(suggestion))
      await closeAndSaveVideo(session, 'provider-inline-accepted')
      session = await launchShell(options)
      const reopened = await waitForPageWithUrl(session.app, '://' + view + '/')
      const body = reopened.locator(doc ? '.doc-live .doc-page.ProseMirror' : '.doc-editor')
      if (doc) await expect(body).toContainText(seed + input + suggestion)
      else {
        await placeCaretAfter(reopened, mode, seed)
        expect(await visibleDocumentText(reopened, mode)).toContain(seed + input + suggestion)
      }
      await writeFile(info.outputPath('completion-status.json'), JSON.stringify({ mode, candidateLength: suggestion.length, inBounds: true, reopened: true }))
    } finally {
      try { if (session && session.app.process().exitCode === null) await closeAndSaveVideo(session, 'provider-inline-closed') }
      finally { await rm(profile, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 }) }
    }
  })
}
