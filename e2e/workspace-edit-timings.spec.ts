import { expect, test } from '@playwright/test'
import { readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Document, Packer, Paragraph } from 'docx'
import { applyCellEditsToXlsx } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('records same-machine editing and navigation times against a previous Windows build', async ({}, info) => {
  const baseline = process.env.NEUPROSE_BASELINE_EXE, current = process.env.NEUPROSE_E2E_PACKAGED_EXE
  test.skip(!baseline || !current, 'Requires both Windows builds on this machine.')
  test.setTimeout(240_000)
  const doc = info.outputPath('long.docx'), sheet = info.outputPath('large.xlsx')
  await writeFile(doc, await Packer.toBuffer(new Document({ sections: [{ children: Array.from({ length: 30 }, (_, page) =>
    new Paragraph({ pageBreakBefore: page > 0, text: 'Chapter ' + (page + 1) + ' · ' + '可复核的样本文字。'.repeat(28) })) }] })))
  const rows = Array.from({ length: 2500 }, (_, row) => Array.from({ length: 8 }, (_, column) => ({
    sheetName: 'Sheet1', row, column, writeValue: true, cell: { value: row * 10 + column } }))).flat()
  const cells = await applyCellEditsToXlsx(await readFile('apps/shell/build/shell-new/blank.xlsx'), rows)
  await writeFile(sheet, cells.buffer)
  const results = []
  try {
    for (const [build, exe] of [['baseline', baseline!], ['current', current!]]) {
      process.env.NEUPROSE_E2E_PACKAGED_EXE = exe
      for (const [app, file] of [['docs', doc], ['sheets', sheet]]) {
        const start = performance.now()
        const opened = await launchShell({ openFile: file, onboardingSeen: true, userDataDir: info.outputPath(build, app), videoDir: 'workspace-timings' })
        try {
          const page = await waitForPageWithUrl(opened.app, '://' + app + '/')
          const ready = app === 'docs' ? page.locator('.doc-page').first() : page.locator('[data-u-comp="defined-name"] input').first()
          await expect(ready).toBeVisible()
          const openMs = Math.round(performance.now() - start)
          const actions = []
          if (app === 'docs') {
            const editor = page.locator('.tiptap').first()
            await editor.click()
            for (const mark of ['甲', '乙', '丙']) {
              const at = performance.now()
              await page.keyboard.insertText(mark)
              await expect(editor).toContainText(mark)
              actions.push(Math.round(performance.now() - at))
            }
          } else {
            for (const address of ['F1400', 'D2000', 'B80']) {
              const at = performance.now()
              await ready.fill(address)
              await ready.press('Enter')
              await expect(ready).toHaveValue(address)
              actions.push(Math.round(performance.now() - at))
            }
          }
          results.push({ build, app, openMs, actionsMs: actions })
        } finally { await closeAndSaveVideo(opened, 'timing-' + build + app) }
      }
    }
  } finally { process.env.NEUPROSE_E2E_PACKAGED_EXE = current }
  await writeFile(join(info.outputDir, 'timings.json'), JSON.stringify(results, null, 2))
})
