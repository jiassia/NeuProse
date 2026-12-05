import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Document, Packer, Paragraph, TextRun } from 'docx'
import { parseDocx } from '@neuprose/docx-engine'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const original = '这次试验只覆盖了小组使用的旧设备。'
const revised = '这次试验只覆盖了小组使用的旧设备，温度来自连续三天的记录。'
const manual = '这是后来人工补写的独立说明。'
const question = '2024 年手机续航除了拼电池容量， 还能拼什么？'
const prefix = '\uFEFF---\r\ntitle: 样本\r\n---\r\n\r\n# 测试记录\r\n\r\n'
const tail =
  '\r\n\r\n' +
  [
    '~~~js',
    'const kept = "two  spaces";',
    '~~~',
    '',
    '![图](./img/a.png)',
    '',
    '| A | B |',
    '|---|---|',
    '| 1 | 2 |',
    '',
    '$$',
    'x = 259',
    '$$',
    '',
    '[已有链接](../a.md#go) 与脚注[^f]。',
    '',
    '[^f]: 保留原文。',
    '',
  ].join('\r\n')
async function wordLines(path: string) {
  const doc = await parseDocx(await readFile(path))
  return doc.blocks.map((b) => b.runs?.map((r) => r.text).join('')).filter(Boolean)
}
for (const kind of ['markdown', 'docs'] as const)
  test(
    kind + ' finishes a standalone author-supplied question, review, undo and answer file',
    async ({}, info) => {
      test.setTimeout(210000)
      const path = info.outputPath(kind === 'docs' ? 'author.docx' : 'author.md'),
        profile = info.outputPath('profile')
      await mkdir(info.outputDir, { recursive: true })
      await writeFile(
        path,
        kind === 'docs'
          ? await Packer.toBuffer(
              new Document({
                sections: [
                  {
                    children: [
                      new Paragraph({
                        children: [
                          new TextRun({ text: '这次试验', bold: true }),
                          new TextRun(original.slice(4)),
                        ],
                      }),
                      new Paragraph(manual),
                      new Paragraph({ children: [new TextRun({ text: '原有粗体', bold: true })] }),
                    ],
                  },
                ],
              }),
            )
          : prefix + original + '\r\n\r\n' + manual + tail,
      )
      const app = await launchShell({
        lang: 'zh',
        onboardingSeen: true,
        userDataDir: profile,
        openFile: path,
        videoDir: 'zhihu-writing',
      })
      try {
        const page = await waitForPageWithUrl(app.app, '://' + kind + '/')
        await page.getByRole('button', { name: '知乎写作', exact: true }).click()
        const panel = page.getByTestId('zhihu-writing-panel')
        await expect(panel.getByText(/联网检索未配置/)).toBeVisible()
        await panel.getByLabel('问题标题', { exact: true }).fill(question)
        await panel
          .getByLabel('问题链接', { exact: true })
          .fill('https://www.zhihu.com/question/657687676')
        await panel.getByRole('button', { name: '选用此问题' }).click()
        await panel.getByText('手工添加来源', { exact: true }).click()
        await panel.getByLabel('来源与依据', { exact: true }).fill('小组温度记录')
        await panel
          .getByLabel('摘录', { exact: true })
          .fill('资料为演示用作者记录。测量覆盖连续三天。')
        await panel.getByRole('button', { name: '添加', exact: true }).click()
        await panel.getByRole('checkbox', { name: '小组温度记录', exact: true }).check()
        await panel.getByRole('combobox').first().selectOption(original)
        await panel.getByLabel('作者证据或适用条件').fill('小组材料只覆盖旧设备。')
        await panel.getByLabel('修改后的段落').fill(revised)
        await panel.getByRole('button', { name: '保存为待审修订' }).click()
        const card = panel.getByTestId('zhihu-review').first()
        await expect(card).toContainText('待审阅')
        await card.getByRole('button', { name: '定位原文' }).click()
        await card.getByRole('button', { name: '接受', exact: true }).click()
        await expect(card).toContainText('已接受')
        await card.getByRole('button', { name: '撤销本条修改' }).click()
        await expect(card).toContainText('已撤销')
        await panel.getByRole('button', { name: '重读原稿并复核' }).click()
        await panel.getByRole('combobox').first().selectOption(original)
        await panel.getByLabel('修改后的段落').fill(revised)
        await panel.getByRole('button', { name: '保存为待审修订' }).click()
        await panel
          .getByTestId('zhihu-review')
          .filter({ hasText: '待审阅' })
          .getByRole('button', { name: '接受', exact: true })
          .click()
        await expect(panel.getByTestId('zhihu-review').filter({ hasText: '已接受' })).toHaveCount(1)
        await page.keyboard.press('Control+s')
        await expect
          .poll(async () =>
            kind === 'docs'
              ? (await wordLines(path)).includes(revised)
              : (await readFile(path, 'utf8')) === prefix + revised + '\r\n\r\n' + manual + tail,
          )
          .toBe(true)
        if (kind === 'docs') {
          const zip = await JSZip.loadAsync(await readFile(path))
          const xml = await zip.file('word/document.xml')!.async('string')
          const runs = xml.match(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g) ?? []
          expect(runs.find((r) => r.includes('这次试验'))).toMatch(/<w:b(?:\s|\/|>)/)
          expect(runs.find((r) => r.includes('连续三天'))).not.toMatch(/<w:b(?:\s|\/|>)/)
        }
        await panel.getByRole('checkbox', { name: revised, exact: true }).check()
        await panel.getByRole('button', { name: '保存答稿', exact: true }).click()
        await expect(panel.getByRole('button', { name: '打开答稿' })).toBeVisible()
        const output = await page.evaluate(async () => (await window.zhihuWriting!.load()).output!)
        expect(output).toMatch(kind === 'docs' ? /\.docx$/ : /\.md$/)
        const outputText =
          kind === 'docs' ? (await wordLines(output)).join('\n') : await readFile(output, 'utf8')
        expect(outputText).toContain(question)
        expect(outputText).toContain(revised + ' [1]')
        expect(outputText).toContain('小组温度记录')
        expect(outputText).not.toContain(manual)
        await panel.screenshot({ path: info.outputPath('writing-review.png') })
        await panel.getByRole('button', { name: '打开答稿' }).click()
        let dest: typeof page | undefined
        await expect(async () => {
          for (const candidate of app.app.context().pages()) {
            if (!candidate.url().includes('://' + kind + '/')) continue
            const context = await candidate
              .evaluate(async () => window.zhihuWriting?.load())
              .catch(() => undefined)
            if (context?.mirror && context.output === output) {
              dest = candidate
              return
            }
          }
          throw new Error(
            'No editor is displaying the saved answer. ' +
              (await panel.getByRole('alert').allTextContents()),
          )
        }).toPass({ timeout: 45000 })
        if (!dest) throw new Error('Answer editor closed')
        await dest.getByRole('button', { name: '知乎写作', exact: true }).click()
        await expect(dest.getByRole('button', { name: '返回原稿', exact: true })).toBeVisible()
        await expect(dest.getByTestId('zhihu-writing-panel')).toContainText(question)
      } finally {
        await closeAndSaveVideo(app, 'zhihu-writing-' + kind)
      }
      const cold = await launchShell({
        lang: 'zh',
        onboardingSeen: true,
        userDataDir: profile,
        openFile: path,
        videoDir: 'zhihu-cold',
      })
      try {
        const page = await waitForPageWithUrl(cold.app, '://' + kind + '/')
        await page.getByRole('button', { name: '知乎写作', exact: true }).click()
        const panel = page.getByTestId('zhihu-writing-panel')
        await expect(panel.getByTestId('zhihu-review').filter({ hasText: '已接受' })).toHaveCount(1)
        await expect(panel.getByRole('button', { name: '打开答稿', exact: true })).toBeVisible()
        await expect(
          panel.getByRole('checkbox', { name: '小组温度记录', exact: true }),
        ).toBeVisible()
        await panel.getByRole('combobox', { name: '原稿段落', exact: true }).selectOption(revised)
        await panel.getByLabel('修改后的段落').fill(revised + '待核对环境。')
        await panel.getByRole('button', { name: '保存为待审修订' }).click()
        const stale = panel.getByTestId('zhihu-review').filter({ hasText: '待核对环境。' })
        await page.locator('.tiptap').first().press('Control+End')
        await page.keyboard.insertText('（人工保留）')
        await stale.getByRole('button', { name: '接受', exact: true }).click()
        await expect(panel.getByRole('alert')).toContainText('原稿版本已变化')
        await stale.getByRole('button', { name: '拒绝', exact: true }).click()
        await expect(stale).toContainText('已拒绝')
        await panel
          .locator('article')
          .filter({ has: page.getByRole('checkbox', { name: '小组温度记录', exact: true }) })
          .getByRole('button', { name: '移除' })
          .click()
        await panel.getByRole('button', { name: '重读原稿并复核' }).click()
        await panel.getByRole('checkbox', { name: revised, exact: true }).check()
        await panel.getByRole('button', { name: '保存答稿', exact: true }).click()
        await expect
          .poll(
            async () =>
              await page.evaluate(async () => (await window.zhihuWriting!.load()).output!),
          )
          .toContain('(2)')
        const next = await page.evaluate(async () => (await window.zhihuWriting!.load()).output!)
        const text =
          kind === 'docs' ? (await wordLines(next)).join('\n') : await readFile(next, 'utf8')
        expect(text).toContain('待核实')
        expect(text).not.toContain('[1]')
      } finally {
        await closeAndSaveVideo(cold, 'zhihu-reopen-' + kind)
      }
    },
  )
