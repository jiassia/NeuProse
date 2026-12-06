import { expect, test } from '@playwright/test'
import { mkdir, readFile, readdir, writeFile } from 'node:fs/promises'
import type { TabsApi } from '../apps/shell/src/shared/tabs-api'
import { join } from 'node:path'
import { createHash } from 'node:crypto'
import { PDFDocument, PDFName, PDFString, degrees } from 'pdf-lib'
import { Document, Packer, Paragraph } from 'docx'
import { applyCellEditsToXlsx } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'
import { invoke, snapshot } from './agent-v3-helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'

test('folder conversations persist, read multiple unstarred sources and save a real output', async ({}, info) => {
  test.setTimeout(180_000)
  const profile = info.outputPath('profile'), folder = info.outputPath('报告'), other = info.outputPath('空目录')
  const content = '# 本期记录\n\n材料甲与材料乙'
  for (const directory of [profile, join(folder, '材料'), other]) await mkdir(directory, { recursive: true })
  await writeFile(join(folder, '材料', '甲.md'), '甲的证据')
  await writeFile(join(folder, '材料', '底稿.docx'), await Packer.toBuffer(new Document({ sections: [
    { children: [new Paragraph('季度资料'), new Paragraph('试点覆盖259城，后续单独核对。')] },
  ] })))
  await writeFile(join(folder, '乙.tex'), '乙的证据')
  await writeFile(join(folder, '季度报告.md'), '# 季度报告\n商家口径：仅统计已支付与退款的商家\n商家口径：包括未支付商家\n历史商家口径：所有商家\n商家口径：历史对照样本')
  const pdf = await PDFDocument.create()
  pdf.addPage().drawText('Prior page')
  const citedPage = pdf.addPage()
  citedPage.setRotation(degrees(90))
  citedPage.drawText('Evidence on page two', { x: 30, y: 500 })
  citedPage.drawText('Other column', { x: 320, y: 500 })
  const bitmap = await pdf.embedPng(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+k1S8AAAAASUVORK5CYII=', 'base64'))
  pdf.addPage().drawImage(bitmap, { x: 20, y: 300, width: 100, height: 100 })
  pdf.catalog.set(PDFName.of('PageLabels'), pdf.context.obj({ Nums: [0, { S: 'r' }, 1, { S: 'D', P: PDFString.of('Appendix-'), St: 7 }] }))
  await writeFile(join(folder, '材料', '依据.pdf'), await pdf.save())
  const rows = [['记录ID', '商家ID', '状态', '金额'], ['R01', '001', '支付', 100], ['R02', '001', '支付', 50],
    ['R03', '002', '退款', -20], ['R04', '003', '未支付', 200], ['R05', '002', '支付', 80]]
  const { buffer } = await applyCellEditsToXlsx(await readFile('apps/shell/build/shell-new/blank.xlsx'),
    rows.flatMap((cells, row) => cells.map((value, column) => ({ sheetName: 'Sheet1', row, column, writeValue: true, cell: { value } }))))
  await writeFile(join(folder, '材料', '流水.xlsx'), buffer)
  await writeFile(join(folder, '材料', '旧流水.csv'), [
    '记录ID,商家ID,状态,金额', 'R01,001,支付,90', 'R02,001,支付,50', 'R03,002,退款,-20', 'R04,003,支付,200', 'R06,002,支付,20',
  ].join('\n'))
  const calculation = { path: '材料/流水.xlsx', sheet: 'Sheet1', range: 'A1:D6', idColumn: '记录ID',
    groupColumn: '商家ID', statusColumn: '状态', amountColumn: '金额', includeStatuses: ['支付', '退款'], previousTotal: 200 }
  const version = 'disk:' + createHash('sha256').update(buffer).digest('hex')
  let waiting = false, release!: () => void
  const gate = new Promise<void>(resolve => { release = resolve })
  let priorResults = ''
  let sharedFacts = '', scannedPage = ''
  let pdfCitation = ''
  const model = createAgentScriptedProvider({ nativePlans: [{
    marker: 'FOLDER_ACCEPTANCE', goal: 'folder-report', tools: [
      { name: 'folder_list', input: {} }, { name: 'folder_read', input: { path: '材料/甲.md' } },
      { name: 'folder_read', input: { path: '乙.tex' } },
      { name: 'folder_read', input: { path: '材料/依据.pdf', page: 2 } },
      { name: 'folder_table_summary', input: calculation },
      { name: 'folder_create_text', input: { path: '记录.md', text: content } },
      { name: 'folder_create_table_report', input: { ...calculation, version, language: 'zh', output: '流水汇总.md' } },
      { name: 'folder_read', input: { path: '材料/底稿.docx', quote: '试点覆盖259城' } },
    ], get completionText() { return 'FOLDER_SAVED [依据第 2 页](' + pdfCitation + ')' },
    async beforeTool(index, results) {
      if (index !== 5) return
      priorResults = results.map(result => typeof result === 'string' ? result : JSON.stringify(result)).join('\n')
      pdfCitation = /projectcite:[^"\s\\]+/.exec(priorResults)?.[0] ?? ''
      waiting = true
      await gate
    },
  }, {
    marker: 'RECALL_FACT', goal: 'recall', tools: [
      { name: 'folder_facts', input: { query: '商家' } },
      { name: 'folder_check_facts', input: { path: '季度报告.md', label: '商家口径' } },
      { name: 'folder_compare_tables', input: { ...calculation, oldPath: '材料/旧流水.csv', oldRange: 'A1:D6' } },
      { name: 'folder_read', input: { path: '材料/依据.pdf', page: 2 } },
      { name: 'folder_read', input: { path: '材料/依据.pdf', page: 3 } },
      { name: 'folder_list', input: {} },
    ], completionText: 'FACT_RECALLED',
    async beforeTool(index, results) {
      if (index === 4) sharedFacts = JSON.stringify(results)
      if (index === 5) scannedPage = String(results[4])
    },
  }, {
    marker: 'CLOSED_PDF_QUESTION', goal: 'read-pdf-only', tools: [
      { name: 'folder_read', input: { path: '材料/依据.pdf', page: 2 } },
    ], completionText: 'CLOSED_PAGE_TWO',
  }, {
    marker: 'CLOSED_WRITE', goal: 'continue-after-closing', tools: [
      { name: 'folder_create_text', input: { path: '续写.md', text: '# 续写' } },
    ], completionText: 'CLOSED_WRITE_SAVED',
  }, {
    marker: 'EMPTY_OUTLINE', goal: 'outline', tools: [
      { name: 'folder_create_text', input: { path: '提纲.md', text: '# 提纲\n\n第一章' } },
    ], completionText: 'OUTLINE_SAVED',
  }] })
  const port = await model.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  const launch = () => launchShell({ userDataDir: profile, lang: 'zh', videoDir: 'project-folder' })
  await writeFile(join(profile, 'app-settings.json'), JSON.stringify({ onboardingSeen: true, restoreLastSession: false, defaultSaveDir: info.outputPath('默认目录') }))
  let launched = await launch()
  async function open(dir: string) {
    await launched.app.evaluate(({ dialog }, path) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] })
    }, dir)
    await launched.page.getByTestId('open-project-folder').click()
    await expect(launched.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText(dir === folder ? '报告' : '空目录')
    return snapshot(await invoke(launched.page, { type: 'bootstrap' }))
  }
  try {
    const first = await open(folder)
    const id = first.projectWorkspaceId!, thread = first.selectedConversationId!
    expect(first.conversationView).toBe('workspace')
    expect(id).toBeTruthy()
    await launched.page.locator('.home-agent-companion .ai-v3-conversation-trigger').click()
    await launched.page.getByRole('textbox', { name: '工作区写作要求' }).fill('报告使用中文')
    await launched.page.getByRole('button', { name: '保存要求' }).click()
    await expect.poll(async () => snapshot(await invoke(launched.page, { type: 'bootstrap' })).workspaces?.find(w => w.projectWorkspaceId === id)?.brief).toBe('报告使用中文')
    await launched.page.keyboard.press('Escape')
    await launched.page.screenshot({ path: info.outputPath('工作区.png') })
    const reply = await invoke(launched.page, { type: 'run.start', requestId: 'folder-one', conversationId: thread, prompt: 'FOLDER_ACCEPTANCE 阅读两份资料并创建记录。' })
    expect(reply.ok, JSON.stringify(reply)).toBe(true)
    await expect.poll(() => waiting, { timeout: 60000 }).toBe(true)
    expect(priorResults).toContain('甲的证据')
    expect(priorResults).toContain('乙的证据')
    expect(priorResults).toContain('Evidence on page two')
    expect(priorResults).not.toContain('Prior page')
    expect(priorResults).toContain('calculated')
    expect(priorResults).toMatch(/"total"\s*:\s*210/)
    expect(priorResults).toMatch(/"changePercent"\s*:\s*5/)
    const during = await open(other)
    expect(during.messages.map(m => m.text)).not.toContain('FOLDER_ACCEPTANCE')
    release()
    await expect.poll(async () => readFile(join(folder, '记录.md'), 'utf8').catch(() => ''), { timeout: 30000 }).toBe(content)
    await expect(readFile(join(other, '记录.md'))).rejects.toMatchObject({ code: 'ENOENT' })
    await open(folder)
    await expect.poll(async () => {
      const state = snapshot(await invoke(launched.page, { type: 'bootstrap' }))
      const failure = state.tasks.find(task => task.status === 'failed' || task.status === 'interrupted')
      return failure?.detail ?? await readFile(join(folder, '记录.md'), 'utf8').catch(() => JSON.stringify(model.observations))
    }, { timeout: 70000 }).toBe(content)
    await expect.poll(async () => snapshot(await invoke(launched.page, { type: 'bootstrap' })).messages.map(m => m.text).join(' ')).toContain('FOLDER_SAVED')
    const report = await readFile(join(folder, '流水汇总.md'), 'utf8')
    for (const entry of ['合计 210', '环比5%', '| 001 | 150 |', '| 002 | 60 |', 'A1:D6', version.slice(5)]) expect(report).toContain(entry)
    const files = launched.page.locator('.home-agent-companion .ai-v3-project-files')
    await expect.poll(async () => {
      const view = snapshot(await invoke(launched.page, { type: 'bootstrap' }))
      return view.tasks.find(task => !task.parentTaskId)?.status
    }).toBe('completed')
    const history = snapshot(await invoke(launched.page, { type: 'bootstrap' })).messages.filter(m => m.role === 'user')
    expect(history.map(m => m.text)).toContain('FOLDER_ACCEPTANCE 阅读两份资料并创建记录。')
    expect(history.map(m => m.text).join(' ')).not.toContain('Discover files using folder_list')
    await files.locator('summary').click()
    await expect(files.getByRole('button', { name: '记录.md' })).toBeVisible()
    await expect(files.getByRole('button', { name: '材料/依据.pdf' })).toBeVisible()
    await files.getByRole('button', { name: '流水汇总.md' }).scrollIntoViewIfNeeded()
    await launched.page.screenshot({ path: info.outputPath('来源和成果.png') })
    await files.getByRole('button', { name: '材料/底稿.docx' }).click()
    const wordPage = await waitForPageWithUrl(launched.app, '://docs/')
    await expect.poll(() => wordPage.evaluate(() => (window as any).__neuproseControl?.({ cmd: 'selection' })?.result?.text),
      { timeout: 30000 }).toBe('试点覆盖259城')
    await launched.page.evaluate(() => (window as any).aiOfficeTabs.activate('home'))
    await launched.page.locator('.home-agent-companion .ai-v3-conversation-trigger').click()
    const cards = launched.page.locator('.ai-v3-workspace-facts').filter({ has: launched.page.locator('summary', { hasText: '事实与术语' }) })
    await cards.locator('summary').click()
    await cards.getByLabel('名称或术语').fill('商家口径')
    await cards.getByLabel('已确认的内容').fill('仅统计已支付与退款的商家')
    await cards.getByLabel('适用稿件（选填）').fill('季度报告')
    await cards.getByLabel(/保留的例外/).fill('季度报告.md | 商家口径：历史对照样本')
    const source = cards.getByLabel('材料来源')
    await source.selectOption(await source.locator('option', { hasText: '材料/流水.xlsx' }).getAttribute('value') ?? '')
    await cards.getByRole('button', { name: '确认并保存' }).click()
    await expect(cards.locator('summary')).toContainText('(1)')
    await cards.getByRole('combobox', { name: /事实与术语/ }).selectOption('商家口径')
    await expect(cards.getByLabel('已确认的内容')).toHaveValue('仅统计已支付与退款的商家')
    await expect(source.locator('option:checked')).toContainText('Sheet1!A1:D6')
    await launched.page.screenshot({ path: info.outputPath('事实与术语.png') })
    await launched.page.keyboard.press('Escape')
    const citation = launched.page.getByRole('link', { name: '依据第 2 页' })
    await expect(citation).toHaveAttribute('href', /^projectcite:/)
    await citation.click()
    const pdfPage = await waitForPageWithUrl(launched.app, '://pdf/')
    await expect.poll(() => pdfPage.evaluate(() => (window as any).__neuproseControl?.({ cmd: 'selection' })?.result?.page),
      { timeout: 30000 }).toBe(2)
    await launched.page.evaluate(() => (window as unknown as { aiOfficeTabs: { activate(id: string): Promise<void> } }).aiOfficeTabs.activate('home'))
    await launched.page.locator('.home-agent-companion .ai-v3-conversation-trigger').click()
    await launched.page.getByTestId('agent-conversation-new-in-menu').click()
    await expect.poll(async () => snapshot(await invoke(launched.page, { type: 'bootstrap' })).selectedConversationId).not.toBe(thread)
    await expect(launched.page.locator('.home-agent-companion').getByText('FOLDER_SAVED', { exact: true })).toHaveCount(0)
    const next = snapshot(await invoke(launched.page, { type: 'bootstrap' }))
    expect(next.messages).toEqual([])
    expect(next.selectedConversationId).not.toBe(thread)
    expect((await invoke(launched.page, { type: 'run.start', conversationId: next.selectedConversationId,
      requestId: 'recall', prompt: 'RECALL_FACT 核对商家口径。' })).ok).toBe(true)
    await expect.poll(() => sharedFacts, { timeout: 30000 }).toContain(version)
    await expect.poll(() => scannedPage, { timeout: 30000 }).toContain('Page 3 has no text layer or completed OCR')
    expect(scannedPage).not.toContain('citationHref')
    expect(sharedFacts).toContain('仅统计已支付与退款的商家')
    const evidence = JSON.parse(sharedFacts).map((result: unknown) => typeof result === 'string' ? result : JSON.stringify(result)).join(' ')
    expect(evidence).toMatch(/"paragraph"\s*:\s*3/)
    expect(evidence).toMatch(/"excepted"\s*:\s*1/)
    expect(evidence).toContain('包括未支付商家')
    expect(evidence).toMatch(/"difference"\s*:\s*-130/)
    expect(evidence).toMatch(/"changeCount"\s*:\s*4/)
    for (const kind of ['added', 'removed', 'changed', 'left-filter']) expect(evidence).toContain(kind)
    expect(evidence).toContain('Evidence on page two')
    expect(evidence).toContain('editor:')
    expect(evidence).not.toContain('Prior page')

    await expect.poll(async () => {
      const current = snapshot(await invoke(launched.page, { type: 'bootstrap' }))
      return current.tasks.flatMap(task => task.projectFiles ?? []).map(file => file.name)
    }).toContain('材料/旧流水.csv')
    const recallFiles = launched.page.locator('.home-agent-companion .ai-v3-project-files')
      .filter({ hasText: '材料/旧流水.csv' })
    await recallFiles.locator('summary').click()
    await expect(recallFiles.getByRole('button', { name: '材料/旧流水.csv' })).toBeVisible()
    await recallFiles.getByRole('button', { name: '材料/流水.xlsx' }).click()
    const sheetPage = await waitForPageWithUrl(launched.app, '://sheets/')
    await expect.poll(() => sheetPage.evaluate(() => (window as any).__neuproseControl?.({ cmd: 'selection' })?.result?.range),
      { timeout: 30000 }).toBe('A1:D6')
    for (const kind of ['docs', 'pdf', 'sheets']) {
      const active = await launched.page.evaluate(async kind => {
        const tabs = (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs
        const target = (await tabs.list()).find(tab => tab.kind === kind)!
        await tabs.activate(target.id)
        return (await tabs.list()).find(tab => tab.active)?.kind
      }, kind)
      expect(active).toBe(kind)
      expect(snapshot(await invoke(launched.page, { type: 'bootstrap' })).selectedConversationId).toBe(next.selectedConversationId)
    }
    const remaining = await launched.page.evaluate(async () => {
      const tabs = (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs
      await tabs.activate('home')
      for (const tab of await tabs.list()) if (tab.closable) await tabs.close(tab.id)
      return (await tabs.list()).map(tab => tab.kind)
    })
    expect(remaining).toEqual(['home'])
    const names = await readdir(folder, { recursive: true })
    for (const [prompt, reply] of [['CLOSED_PDF_QUESTION 只总结第二页，无需写文件。', 'CLOSED_PAGE_TWO'], ['CLOSED_WRITE 继续写一份新稿。', 'CLOSED_WRITE_SAVED']]) {
      expect((await invoke(launched.page, { type: 'run.start', conversationId: next.selectedConversationId,
        requestId: reply, prompt })).ok).toBe(true)
      await expect.poll(async () => snapshot(await invoke(launched.page, { type: 'bootstrap' })).messages.map(m => m.text),
        { timeout: 30000 }).toContain(reply)
      if (reply === 'CLOSED_PAGE_TWO') expect((await readdir(folder, { recursive: true })).sort()).toEqual(names.sort())
    }
    expect(await readFile(join(folder, '续写.md'), 'utf8')).toBe('# 续写')
    const second = await open(other)
    expect(second.projectWorkspaceId).not.toBe(id)
    expect(second.conversations).toHaveLength(1)
    expect(second.workspaces?.find(w => w.projectWorkspaceId === second.projectWorkspaceId)?.facts ?? []).toEqual([])
    expect((await invoke(launched.page, { type: 'run.start', conversationId: second.selectedConversationId,
      requestId: 'outline', prompt: 'EMPTY_OUTLINE 在空目录建提纲。' })).ok).toBe(true)
    await expect.poll(async () => readFile(join(other, '提纲.md'), 'utf8').catch(() => ''), { timeout: 30000 }).toBe('# 提纲\n\n第一章')
    const outline = launched.page.locator('.home-agent-companion .ai-v3-project-files').filter({ hasText: '提纲.md' })
    await expect(outline.locator('summary')).toBeVisible()
    if (!(await outline.evaluate(details => (details as HTMLDetailsElement).open))) await outline.locator('summary').click()
    await outline.getByRole('button', { name: '提纲.md', exact: true }).click()
    const outlinePage = await waitForPageWithUrl(launched.app, '://markdown/')
    await expect(outlinePage.locator('.tiptap').first()).toContainText('第一章')
    const outlineTab = await launched.page.evaluate(async () => {
      const tabs = (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs
      return (await tabs.list()).find(tab => tab.active)
    })
    expect(outlineTab?.filePath).toBe(join(other, '提纲.md'))
    await launched.page.evaluate(() => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.activate('home'))
    const returned = await open(folder)
    expect(returned.selectedConversationId).toBe(next.selectedConversationId)
    expect(returned.conversations).toHaveLength(2)
    await closeAndSaveVideo(launched, 'folder-first')
    launched = await launch()
    const restored = snapshot(await invoke(launched.page, { type: 'bootstrap' }))
    expect(restored.projectWorkspaceId).toBe(id)
    expect(restored.workspaces?.find(w => w.projectWorkspaceId === id)?.facts?.[0]?.source?.version).toBe(version)
    expect(restored.selectedConversationId).toBe(next.selectedConversationId)
    const old = snapshot(await invoke(launched.page, { type: 'conversations.select', conversationId: thread }))
    expect(old.messages.map(m => m.text).join(' ')).toContain('FOLDER_SAVED')
    expect(await readFile(join(folder, '记录.md'), 'utf8')).toBe(content)
  } finally {
    release()
    await closeAndSaveVideo(launched, 'folder-reopened')
    await model.close()
  }
})
