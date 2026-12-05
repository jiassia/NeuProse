import { test, expect } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { Document, Packer, Paragraph } from 'docx'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

for (const kind of ['docs', 'markdown'] as const) {
  test(
    kind +
      ' exports an editable comparison with traceable conditions and returns to normal after deselection',
    async ({}, info) => {
      const file = info.outputPath(kind === 'docs' ? 'comparison.docx' : 'comparison.md')
      const paragraph = '两份作者记录使用了不同测试条件。'
      await mkdir(info.outputDir, { recursive: true })
      await writeFile(
        file,
        kind === 'docs'
          ? await Packer.toBuffer(
              new Document({ sections: [{ children: [new Paragraph(paragraph)] }] }),
            )
          : paragraph,
      )
      const app = await launchShell({
        lang: 'zh',
        onboardingSeen: true,
        openFile: file,
        userDataDir: info.outputPath('profile'),
        videoDir: 'zhihu-comparison',
      })
      try {
        const page = await waitForPageWithUrl(app.app, '://' + kind + '/')
        await page.getByRole('button', { name: '知乎写作', exact: true }).click()
        const panel = page.getByTestId('zhihu-writing-panel')
        await panel.getByLabel('问题标题', { exact: true }).fill('演示问题：怎样比较两份记录？')
        await panel
          .getByLabel('问题链接', { exact: true })
          .fill('https://www.zhihu.com/question/23456789')
        await panel.getByRole('button', { name: '选用此问题' }).click()
        await panel.getByText('手工添加来源', { exact: true }).click()
        const sources = [
          ['室内记录', '作者在室内记录设备表现。', '室内静置'],
          ['外场记录', '作者在外场记录设备表现。', '户外移动'],
        ]
        for (const [title, excerpt] of sources) {
          await panel.getByLabel('来源与依据', { exact: true }).fill(title!)
          await panel.getByLabel('摘录', { exact: true }).fill(excerpt!)
          await panel.getByRole('button', { name: '添加', exact: true }).click()
          await panel.getByRole('checkbox', { name: title, exact: true }).check()
        }
        await panel.getByRole('checkbox', { name: paragraph, exact: true }).check()
        const compare = panel.getByRole('checkbox', { name: '观点与适用条件对照', exact: true })
        await compare.check()
        for (const [name, , condition] of sources)
          await panel.getByLabel(name + ' · 适用条件', { exact: true }).fill(condition!)
        await panel.getByRole('button', { name: '保存答稿', exact: true }).click()
        await expect(panel.getByRole('button', { name: '打开答稿' })).toBeVisible()
        const output = await page.evaluate(async () => (await window.zhihuWriting!.load()).output!)
        const content =
          kind === 'markdown'
            ? await readFile(output, 'utf8')
            : await (
                await JSZip.loadAsync(await readFile(output))
              )
                .file('word/document.xml')!
                .async('string')
        expect(content).toContain(
          kind === 'markdown' ? '| 来源 | 观点摘录 | 适用条件 |' : '<w:tbl>',
        )
        for (const [index, [title, excerpt, condition]] of sources.entries()) {
          expect(content).toContain(title + ' [' + (index + 1) + ']')
          expect(content).toContain(excerpt)
          expect(content).toContain(condition)
        }
        await panel.getByRole('checkbox', { name: '外场记录', exact: true }).uncheck()
        await expect(compare).toHaveCount(0)
        await panel.getByRole('button', { name: '保存答稿', exact: true }).click()
        await expect
          .poll(() => page.evaluate(async () => (await window.zhihuWriting!.load()).output))
          .not.toBe(output)
        await panel.getByRole('checkbox', { name: '外场记录', exact: true }).check()
        await expect(compare).not.toBeChecked()
      } finally {
        await closeAndSaveVideo(app, 'zhihu-comparison-' + kind)
      }
    },
  )
}
