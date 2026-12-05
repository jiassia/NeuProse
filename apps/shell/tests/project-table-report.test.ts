import { createHash } from 'node:crypto'
import { mkdtemp, mkdir, readFile, rm, unlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, expect, it } from 'vitest'
import { projectFolderTools } from '../src/main/project-folder-tools'
import { readTableReportLink } from '../src/main/project-table-report-link'
import type { RuntimeToolContext } from '../../../packages/agent-runtime/src/types'

const folders: string[] = []
const sourceVersion = (text: string) => 'disk:' + createHash('sha256').update(text).digest('hex')
afterEach(async () => { await Promise.all(folders.splice(0).map(path => rm(path, { recursive: true, force: true }))) })

async function workspace() {
  const root = await mkdtemp(join(tmpdir(), 'np-table-report-'))
  folders.push(root)
  await Promise.all(['.stage', '报告', '材料'].map(path => mkdir(join(root, path))))
  const definitions = projectFolderTools({ directory: () => root, liveSource: async () => undefined,
    stagePath: (_, id) => join(root, '.stage', id), commit: async input => {
      await writeFile(String(input.destination), await readFile(String(input.source)), { flag: 'wx' })
      return { savedPath: input.destination }
    } })
  const ctx = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
  const run = (name: string, input: Record<string, unknown>) => definitions.find(def => def.name === name)!.execute(input, ctx)
  const write = async (path: string, text: string) => {
    await writeFile(join(root, path), text)
    return sourceVersion(text)
  }
  return { root, run, write, read: (path: string) => readFile(join(root, path), 'utf8') }
}

const headers = 'id,merchant,status,amount\n'
const table = (a: number, b: number) => headers + `a,001,paid,${a}\nb,002,refund,${b}\n`
const criteria = { range: 'A1:D3', idColumn: 'id', groupColumn: 'merchant', statusColumn: 'status',
  amountColumn: 'amount', includeStatuses: ['paid', 'refund'] }

it('continues to read a prior-format report after its summary is moved', () => {
  const raw = JSON.stringify({ source: '旧期.csv', version: sourceVersion(table(150, -20)), criteria, total: 130, paragraph: '合计 130。' })
  const marker = createHash('sha256').update(raw).digest('hex') + ' ' + Buffer.from(raw).toString('base64url')
  const text = '导言\r\n\r\n合计 130。\r\n\r\n<!-- neuprose-table-v1 ' + marker + ' -->\r\n'
  expect(readTableReportLink(text)).toMatchObject({ paragraphNumber: 3, total: 130, source: '旧期.csv' })
})

it('locates separate chart and text changes and preserves manual notes, including on missing source', async () => {
  const { root, run, write, read } = await workspace()
  const path = '材料/本期.csv', output = '报告/明细.md'
  const version = await write(path, table(150, -20))
  await run('folder_create_table_report', { ...criteria, path, version, output, language: 'zh' })
  const original = await read(output)
  expect(original).toContain('bar [150, -20]')
  const annotated = '## 人工注释\n\n待讨论为何退款增加。\n\n' + original
  const reportVersion = await write(output, annotated)
  const check = (reportVersion: string) => run('folder_recheck_table_report', { path: output, version: reportVersion })
  await expect(check(reportVersion)).resolves.toMatchObject({ status: 'current' })
  await write(path, table(150, -30))
  await expect(check(reportVersion)).resolves.toMatchObject({ status: 'needs-review', previousTotal: 130, currentTotal: 120,
    updates: expect.arrayContaining([
      { id: 'summary', line: 7, status: 'needs-review', previous: expect.stringContaining('130'), proposed: expect.stringContaining('120') },
      { id: 'chart', line: expect.any(Number), status: 'needs-review', previous: expect.stringContaining('bar [150, -20]'),
        proposed: expect.stringContaining('bar [150, -30]') },
    ]) })
  const manual = annotated.replace('bar [150, -20]', 'bar [150, -19]')
  const manualVersion = await write(output, manual)
  await expect(check(manualVersion)).resolves.toMatchObject({ updates: expect.arrayContaining([expect.objectContaining({ id: 'chart', status: 'manually-edited' })]) })
  await unlink(join(root, path))
  await expect(check(manualVersion)).resolves.toMatchObject({ status: 'missing-source', previousTotal: 130 })
  expect(await read(output)).toBe(manual)
})

it('creates an independent period report and marks a missing or empty period as pending', async () => {
  const { run, write, read } = await workspace()
  const oldSource = '材料/去年.csv', report = '旧报告.md', path = '材料/今年.csv'
  const oldVersion = await write(oldSource, table(150, -20))
  await run('folder_create_table_report', { ...criteria, path: oldSource, version: oldVersion, output: report, language: 'zh' })
  const oldReport = (await read(report)).replace('<!-- neuprose-table-v2 ', '## 固定说明\n\n指标定义已经确认。\n\n<!-- neuprose-table-v2 ')
  const reportVersion = await write(report, oldReport)
  const sourceVersion = await write(path, table(160, -20))
  const input = { report, reportVersion, path, sourceVersion, range: criteria.range, period: '2026 年 12 月', comparison: 'year-over-year',
    fixedHeadings: ['固定说明'], output: '报告/新报告.md' }
  await expect(run('folder_create_periodic_table_report', input)).resolves.toMatchObject({ status: 'saved', total: 140,
    baseline: { path: oldSource, version: oldVersion, kind: 'year-over-year', total: 130, criteria: { range: criteria.range } } })
  const fresh = await read(input.output)
  expect(fresh).toContain('2026 年 12 月')
  expect(fresh).toContain('指标定义已经确认。')
  expect(fresh).toContain('同比基期合计 130，同比7.692308%')
  expect(fresh).toContain('合计差额 · 10')
  expect(fresh).toContain('bar [160, -20]')
  expect(fresh).toContain('](<../%E6%9D%90%E6%96%99/%E5%8E%BB%E5%B9%B4.csv>)')
  expect(readTableReportLink(fresh)).toMatchObject({ source: path, version: sourceVersion, total: 140, paragraphNumber: 3 })
  await expect(run('folder_create_periodic_table_report', { ...input, output: report })).rejects.toThrow('new output')
  await expect(run('folder_create_periodic_table_report', { ...input, output: '不会覆盖.md', sourceVersion: oldVersion })).rejects.toThrow('version changed')
  expect(await read(report)).toBe(oldReport)

  const emptyVersion = await write(path, headers)
  await expect(run('folder_create_periodic_table_report', { ...input, sourceVersion: emptyVersion, output: '空表.md' }))
    .resolves.toMatchObject({ status: 'data-pending', reason: 'no-data' })
  await expect(run('folder_create_periodic_table_report', { ...input, path: '材料/尚未收到.csv', sourceVersion: undefined, output: '待补.md' }))
    .resolves.toMatchObject({ status: 'data-pending', reason: 'missing-source' })
  for (const output of ['空表.md', '待补.md']) {
    const draft = await read(output)
    expect(draft).toContain('本期数据待补')
    expect(draft).not.toMatch(/130|140|bar \[/)
  }
})
