import { expect, test } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { applyCellEditsToXlsx, readBasicWorkbook } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { invoke, snapshot } from './agent-v3-helpers'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

function toolValue(input: unknown) {
  let value = input
  if (Array.isArray(value)) value = value.map(item => item?.text ?? '').join('\n')
  for (let attempt = 0; attempt < 3 && typeof value === 'string'; attempt++) value = JSON.parse(value)
  return value as Record<string, any>
}

test('live Sheets checks data, applies reviewed formulas, and reopens the saved workbook', async ({}, info) => {
  test.setTimeout(150_000)
  const profile = info.outputPath('profile'), workbook = info.outputPath('流水.xlsx')
  await mkdir(profile, { recursive: true })
  const longId = '0001234567890123456789'
  const rows = [['ID', 'Amount', 'Date', 'Unit', 'Note'], [longId, '12.30', '2024-02-29', 'CNY', '首笔'],
    [longId, -2, '2025-02-28', 'CNY', '退款'], ['001', 7, '2025-03-01', 'CNY', '人工说明'],
    ['009', 50, '2025-02-29', 'USD', '额外记录，单独复核']]
  const fixture = await applyCellEditsToXlsx(await readFile('apps/shell/build/shell-new/blank.xlsx'),
    rows.flatMap((cells, row) => cells.map((value, column) => ({ row, column, writeValue: true, sheetName: 'Sheet1', cell: { value } }))))
  await writeFile(workbook, fixture.buffer)
  const range = { sheetId: '', structureRevision: '', rowStart: 0, rowEnd: 5, columnStart: 0, columnEnd: 5 }
  const groupSource = { ...range, rowEnd: 4 }
  const destination = { ...range, rowEnd: 3, columnStart: 6, columnEnd: 8 }
  const groupInput = { range: groupSource, destination, idColumn: 0, amountColumn: 1, dateColumn: 2, unit: { column: 3, expected: 'CNY' } }
  const correction: Record<string, unknown> = {}, groupedPatch: Record<string, unknown> = {}
  const updateRange = (value: unknown) => {
    const context = toolValue(value)
    for (const area of [range, groupSource, destination]) {
      area.sheetId = context.sheets[0].id
      area.structureRevision = context.structureRevision
    }
  }
  let readback = '', reopened = '', receipt = ''
  const provider = createAgentScriptedProvider({ nativePlans: [
    { marker: 'SHEETS_DATA_PLAN', goal: 'sheets-data-plan', completionText: 'SHEETS_DATA_COMPLETED', tools: [
      { name: 'get_workbook_context', input: {} },
      { name: 'sheets_check_data_quality', input: { range, fields: [{ column: 0, kind: 'id', allowRepeated: true },
        { column: 1, kind: 'number' }, { column: 2, kind: 'date' }, { column: 3, kind: 'unit', expected: 'CNY' }] } },
      { name: 'patch_cells', input: correction },
      { name: 'sheets_plan_grouped_totals', input: groupInput },
      { name: 'patch_cells', input: groupedPatch },
      { name: 'read_range', input: destination },
      { name: 'office_save', input: {} },
      { name: 'get_workbook_context', input: {} },
    ], async beforeTool(index, values) {
      if (index === 1) updateRange(values[0])
      if (index === 2) {
        const quality = toolValue(values[1])
        expect(quality).toMatchObject({ affectedRows: 3, issues: expect.arrayContaining([
          expect.objectContaining({ address: 'B2', reason: 'text-number' }),
          expect.objectContaining({ address: 'A3', first: 'A2', reason: 'duplicate-id', example: longId }),
          expect.objectContaining({ address: 'C5', reason: 'invalid-date' }), expect.objectContaining({ address: 'D5', reason: 'unexpected-unit' }),
        ]), corrections: [{ address: 'B2', before: '12.30', after: 12.3 }] })
        Object.assign(correction, quality.patch)
      }
      if (index === 4) {
        const plan = toolValue(values[3])
        expect(plan).toMatchObject({ status: 'planned', groups: [{ id: longId, total: 10.3, formula: '=SUM($B$2,$B$3)' },
          { id: '001', total: 7, formula: '=SUM($B$4)' }] })
        Object.assign(groupedPatch, plan.patch)
      }
      if (index === 6) readback = JSON.stringify(values[5])
      if (index === 7) receipt = JSON.stringify(values[6])
    } },
    { marker: 'SHEETS_DATA_REOPEN', goal: 'sheets-data-reopen', completionText: 'SHEETS_DATA_REOPENED', tools: [
      { name: 'get_workbook_context', input: {} }, { name: 'read_range', input: destination }, { name: 'get_workbook_context', input: {} },
    ], async beforeTool(index, values) {
      if (index === 1) updateRange(values[0])
      if (index === 2) reopened = JSON.stringify(values[1])
    } },
  ] })
  const port = await provider.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  const launch = () => launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, openFile: workbook, videoDir: 'sheets-data-analysis' })
  let opened = await launch()
  const run = async (prompt: string, completed: string) => {
    const page = await waitForPageWithUrl(opened.app, '://sheets/')
    await expect.poll(async () => snapshot(await invoke(page, { type: 'bootstrap' })).selectedConversationId, { timeout: 25000 }).toBeTruthy()
    const conversationId = snapshot(await invoke(page, { type: 'bootstrap' })).selectedConversationId
    const reply = await invoke(page, { type: 'run.start', requestId: prompt, conversationId, prompt })
    expect(reply.ok, JSON.stringify(reply)).toBe(true)
    await expect.poll(async () => snapshot(await invoke(page, { type: 'bootstrap' })).messages.map(message => message.text).join(' '),
      { timeout: 55000, message: 'Scripted native sequence for ' + prompt }).toContain(completed)
    return page
  }
  try {
    const page = await run('SHEETS_DATA_PLAN 检查 A1:E5，只把 B2 转为数值。确认汇总 A1:E4 的人民币金额，按 ID 写入空白 G1:H3 并保存。', 'SHEETS_DATA_COMPLETED')
    expect(readback).toContain('=SUM($B$2,$B$3)')
    expect(receipt).toContain('saved')
    await page.screenshot({ path: info.outputPath('数据检查与原生公式.png') })
    const disk = await readBasicWorkbook(await readFile(workbook))
    expect(disk.snapshot.sheets[0]?.cells).toMatchObject({ A2: { value: longId }, A3: { value: longId }, B2: { value: 12.3 }, E4: { value: '人工说明' },
      G2: { value: longId }, H2: { formula: '=SUM($B$2,$B$3)' }, G3: { value: '001' }, H3: { formula: '=SUM($B$4)' } })
    await closeAndSaveVideo(opened, 'sheets-data-analysis-saved')
    opened = await launch()
    await run('SHEETS_DATA_REOPEN 重新打开并核对 G1:H3。', 'SHEETS_DATA_REOPENED')
    expect(reopened).toContain(longId)
    expect(reopened).toContain('=SUM($B$2,$B$3)')
  } finally {
    await closeAndSaveVideo(opened, 'sheets-data-analysis-reopened')
    await provider.close()
  }
})
