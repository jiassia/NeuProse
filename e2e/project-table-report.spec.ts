import { expect, test } from '@playwright/test'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { invoke, snapshot } from './agent-v3-helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'
import type { TabsApi } from '../apps/shell/src/shared/tabs-api'

const sourceVersion = (text: string) => 'disk:' + createHash('sha256').update(text).digest('hex')

test('folder report renders a grouped chart, finds a changed range, and saves a new period', async ({}, info) => {
  test.setTimeout(110_000)
  const folder = info.outputPath('报告工作区'), profile = info.outputPath('profile')
  await Promise.all([mkdir(join(folder, '材料'), { recursive: true }), mkdir(join(folder, '报告'), { recursive: true }), mkdir(profile, { recursive: true })])
  const path = '材料/旧期.csv', output = '上期报告.md', newPath = '材料/新期.csv', newOutput = '报告/本期报告.md'
  const csv = (n: number) => `id,merchant,status,amount\na,001,paid,150\nb,002,refund,${n}\n`
  await writeFile(join(folder, path), csv(-20))
  await writeFile(join(folder, newPath), csv(-10))
  const fields = { range: 'A1:D3', idColumn: 'id', groupColumn: 'merchant', statusColumn: 'status',
    amountColumn: 'amount', includeStatuses: ['paid', 'refund'] }
  const recheck = { path: output, version: '' }
  const period = { report: output, reportVersion: '', path: newPath, sourceVersion: sourceVersion(csv(-10)), range: fields.range,
    output: newOutput, period: '2026-12', fixedHeadings: ['固定说明'], comparison: 'year-over-year' }
  let results = ''
  const provider = createAgentScriptedProvider({ nativePlans: [
    { marker: 'TABLE_CREATE', goal: 'table-create', completionText: 'TABLE_CREATED', tools: [
      { name: 'folder_table_summary', input: { ...fields, path } },
      { name: 'folder_create_table_report', input: { ...fields, path, output, language: 'zh', version: sourceVersion(csv(-20)) } },
    ] },
    { marker: 'TABLE_RECHECK', goal: 'table-recheck', completionText: 'TABLE_CHECKED', tools: [
      { name: 'folder_recheck_table_report', input: recheck }, { name: 'folder_list', input: {} },
    ], async beforeTool(index, values) { if (index === 1) results = JSON.stringify(values) } },
    { marker: 'TABLE_PERIOD', goal: 'table-period', completionText: 'TABLE_PERIOD_SAVED', tools: [
      { name: 'folder_create_periodic_table_report', input: period },
    ] },
  ] })
  const port = await provider.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  const opened = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'project-table-report' })
  try {
    await opened.app.evaluate(({ dialog }, path) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] })
    }, folder)
    await opened.page.getByTestId('open-project-folder').click()
    await expect(opened.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('报告工作区')
    const initial = snapshot(await invoke(opened.page, { type: 'bootstrap' }))
    const conversationId = initial.selectedConversationId!
    const start = async (prompt: string, completed: string) => {
      const reply = await invoke(opened.page, { type: 'run.start', requestId: prompt, conversationId, prompt })
      expect(reply.ok, JSON.stringify(reply)).toBe(true)
      await expect.poll(async () => snapshot(await invoke(opened.page, { type: 'bootstrap' })).messages.map(message => message.text).join(' '),
        { timeout: 30000 }).toContain(completed)
    }
    await start('TABLE_CREATE 请保存上期数据报告。', 'TABLE_CREATED')
    const original = await readFile(join(folder, output), 'utf8')
    expect(original).toContain('合计 130')
    const files = opened.page.locator('.home-agent-companion .ai-v3-project-files').filter({ hasText: output })
    await files.locator('summary').click()
    await files.getByRole('button', { name: output }).click()
    const markdown = await waitForPageWithUrl(opened.app, '://markdown/')
    await expect(markdown.locator('.md-diagram-preview svg')).toBeVisible({ timeout: 30000 })
    await expect(markdown.locator('.md-diagram-preview svg')).toContainText('G1')
    await markdown.screenshot({ path: info.outputPath('图表与正文.png') })
    await opened.page.evaluate(async () => {
      const tabs = (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs
      await tabs.activate('home')
      for (const tab of await tabs.list()) if (tab.kind === 'markdown') await tabs.close(tab.id)
    })
    const annotated = original.replace('<!-- neuprose-table-v2 ', '## 固定说明\n\n保留经确认的口径。\n\n<!-- neuprose-table-v2 ')
    await writeFile(join(folder, output), annotated)
    recheck.version = period.reportVersion = sourceVersion(annotated)
    await writeFile(join(folder, path), csv(-30))
    await start('TABLE_RECHECK 请复核源数据变化。', 'TABLE_CHECKED')
    expect(results).toContain('needs-review')
    expect(results).toContain('bar [150, -30]')
    expect(results).toContain('合计 120')
    expect(await readFile(join(folder, output), 'utf8')).toBe(annotated)
    await writeFile(join(folder, path), csv(-20))
    await start('TABLE_PERIOD 用新一期表创建报告，保留固定说明。', 'TABLE_PERIOD_SAVED')
    const report = await readFile(join(folder, newOutput), 'utf8')
    for (const text of ['合计 140', '同比基期合计 130', 'bar [150, -10]', '保留经确认的口径。', '合计差额 · 10']) expect(report).toContain(text)
    expect(await readFile(join(folder, output), 'utf8')).toBe(annotated)
    await expect.poll(async () => snapshot(await invoke(opened.page, { type: 'bootstrap' })).tasks.flatMap(task => task.projectFiles ?? [])
      .some(file => file.saved && file.path.endsWith('本期报告.md'))).toBe(true)
  } finally {
    await closeAndSaveVideo(opened, 'project-table-report')
    await provider.close()
  }
})
