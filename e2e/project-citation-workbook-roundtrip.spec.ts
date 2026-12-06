import { expect, test } from '@playwright/test'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import type { HomeApi } from '../apps/shell/src/shared/home-api'
import type { TabsApi } from '../apps/shell/src/shared/tabs-api'
import { projectCitationHref } from '../packages/agent-runtime/src/ui-contracts'
import { sheetCsvToXlsxBuffer } from '../packages/xlsx-gateway/src/gateway/csv-import-xlsx'
import { invoke, snapshot } from './agent-v3-helpers'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('a moved Markdown citation survives Save As and opens the recorded workbook range', async () => {
  const info = test.info()
  test.setTimeout(120_000)
  const root = info.outputPath('材料')
  await mkdir(root, { recursive: true })
  const workbook = join(root, '增长率.xlsx'), draft = join(root, '稿件.md'), output = join(root, '交付稿.md')
  const bytes = await sheetCsvToXlsxBuffer('Basis,Value\nNominal,9\nReal,5')
  const version = 'disk:' + createHash('sha256').update(bytes).digest('hex')
  const href = projectCitationHref('增长率.xlsx', version, 'Sheet1!B2:B3')
  const claim = '两种口径均保留。[数据 1](' + href + ')'
  const bibliography = '[数据 1：增长率.xlsx，Sheet1!B2:B3](' + href + ')'
  const original = ['# 报告', '', claim, '', '解释应区分价格影响。', '', '## 材料清单', '', bibliography, ''].join('\n')
  await Promise.all([writeFile(workbook, bytes), writeFile(draft, original)])

  const session = await launchShell({ userDataDir: info.outputPath('profile'), lang: 'zh', onboardingSeen: true, videoDir: 'workbook-citation' })
  try {
    const { app, page: home } = session
    await app.evaluate(({ dialog }, paths) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [paths.root] })
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: paths.output })
    }, { root, output })
    await home.getByTestId('open-project-folder').click()
    await expect(home.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('材料')
    const before = snapshot(await invoke(home, { type: 'bootstrap' }))
    await home.locator('.recent-name').filter({ hasText: '稿件.md' }).click()
    const editor = await waitForPageWithUrl(app, '://markdown/')
    await expect(editor.locator('.tiptap a').first()).toHaveAttribute('href', href)

    await editor.keyboard.press('ControlOrMeta+e')
    const source = editor.locator('.source-editor .cm-content, .source-textarea').filter({ visible: true }).first()
    await expect(source).toBeVisible()
    await source.focus()
    await editor.keyboard.press('ControlOrMeta+Home')
    await editor.keyboard.press('ArrowDown')
    await editor.keyboard.press('ArrowDown')
    await editor.keyboard.press('Home')
    await editor.keyboard.press('Shift+End')
    await editor.keyboard.press('ControlOrMeta+x')
    await editor.keyboard.press('Delete')
    await editor.keyboard.press('ArrowDown')
    await editor.keyboard.press('End')
    await editor.keyboard.press('Enter')
    await editor.keyboard.press('Enter')
    await editor.keyboard.press('ControlOrMeta+v')
    await editor.keyboard.press('ControlOrMeta+Shift+s')
    const saved = () => readFile(output, 'utf8').catch(() => '')
    await expect.poll(saved).toContain(bibliography)
    const contents = await saved()
    expect(contents.indexOf(claim)).toBeGreaterThan(contents.indexOf('解释应区分价格影响。'))
    expect(contents.indexOf(claim)).toBeLessThan(contents.indexOf('## 材料清单'))
    expect(await readFile(draft, 'utf8')).toBe(original)

    await home.evaluate(async path => {
      const tabs = (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs
      const current = (await tabs.list()).find(item => item.filePath === path)
      if (!current) throw new Error('Save As did not leave the output open')
      await tabs.close(current.id)
      await tabs.activate('home')
    }, output)
    await home.evaluate(path => (window as unknown as { aiOffice: HomeApi }).aiOffice.openPath(path), output)
    const reopened = await waitForPageWithUrl(app, '://markdown/')
    if (await reopened.locator('.source-editor .cm-content, .source-textarea').filter({ visible: true }).count())
      await reopened.keyboard.press('ControlOrMeta+e')
    const citation = reopened.locator('.tiptap a').filter({ hasText: /^数据 1$/ })
    await expect(citation).toHaveAttribute('href', href)
    await expect(reopened.locator('.tiptap a').filter({ hasText: '增长率.xlsx' })).toHaveAttribute('href', href)
    await citation.click({ modifiers: ['Control'] })
    const sheets = await waitForPageWithUrl(app, '://sheets/')
    await expect.poll(() => sheets.evaluate(() => (window as any).__neuproseControl?.({ cmd: 'selection' }))).toMatchObject({
      status: 'ok', result: { sheet: 'Sheet1', range: 'B2:B3', values: [[9], [5]] },
    })
    expect(snapshot(await invoke(sheets, { type: 'bootstrap' }))).toMatchObject({
      projectWorkspaceId: before.projectWorkspaceId, selectedConversationId: before.selectedConversationId,
    })
    await sheets.screenshot({ path: info.outputPath('引用定位.png') })
  } finally {
    await closeAndSaveVideo(session, 'workbook-citation')
  }
})
