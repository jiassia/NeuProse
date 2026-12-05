import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { describe, expect, it } from 'vitest'
import { applyCellEditsToXlsx } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import { summarizeProjectTable } from '../src/main/project-table-summary'

const headers = ['记录ID', '商家ID', '状态', '金额']
const rows = [headers, ['R01', '001', '支付', 100], ['R02', '001', '支付', 50], ['R03', '002', '退款', -20],
  ['R04', '003', '未支付', 200], ['R05', '002', '支付', 80]]
const criteria = { range: 'A1:D6', idColumn: headers[0], groupColumn: headers[1], statusColumn: headers[2],
  amountColumn: headers[3], includeStatuses: ['支付', '退款'], previousTotal: 200 }
const csv = (table: (string | number)[][]) => Buffer.from(table.map(row => row.join(',')).join('\r\n'))

describe('reproducible project table results', () => {
  it('reopens an XLSX and recalculates after a single native cell edit', async () => {
    const blank = readFileSync(resolve('build/shell-new/blank.xlsx'))
    const book = await applyCellEditsToXlsx(blank, rows.flatMap((cells, row) => cells.map((value, column) => (
      { row, column, sheetName: 'Sheet1', writeValue: true, cell: { value } }))))
    const options = { ...criteria, sheet: 'Sheet1' }
    expect(await summarizeProjectTable('test.xlsx', book.buffer, options)).toMatchObject({
      status: 'calculated', total: 210, groupCount: 2, includedRows: 4, excludedRows: 1, changePercent: 5,
      groups: [{ group: '001', total: 150 }, { group: '002', total: 60 }],
    })
    const next = await applyCellEditsToXlsx(book.buffer, [{ row: 5, column: 3, sheetName: 'Sheet1', writeValue: true, cell: { value: 90 } }])
    expect(await summarizeProjectTable('test.xlsx', next.buffer, options)).toMatchObject({ total: 220, changePercent: 10, groups: [{ group: '001', total: 150 }, { group: '002', total: 70 }] })
  })
  it('locates duplicate transaction IDs and invalid amounts without emitting totals', async () => {
    const result = await summarizeProjectTable('data.csv', csv([...rows, ['R02', '001', '支付', '待定']]), { ...criteria, range: 'A1:D7' })
    expect(result).toMatchObject({ status: 'needs-review', issueCount: 2, issues: [
      { address: 'A7', first: 'A3', reason: 'duplicate-record-id' }, { address: 'D7', reason: 'invalid-amount' },
    ] })
    expect(result).not.toHaveProperty('total')
  })
  it('uses decimal cents and leaves a zero-denominator comparison undefined', async () => {
    const result = await summarizeProjectTable('test.csv', csv([headers, ['A', '001', '支付', '0.10'], ['B', '001', '支付', '0.20']]),
      { ...criteria, range: 'A1:D3', previousTotal: 0 })
    expect(result).toMatchObject({ total: 0.3, changePercent: null })
  })
  it('preserves long text IDs and counts repeatable IDs only under an explicit policy', async () => {
    const id = '001234567890123456789'
    const options = { ...criteria, range: 'A1:F4', dateColumn: 'Date', unitColumn: 'Unit', expectedUnit: 'CNY' }
    const input = csv([[...headers, 'Date', 'Unit'], [id, '001', '支付', '12.30', '2024-02-29', 'CNY'],
      [id, '001', '退款', '-0.30', '2024-03-01', 'CNY'], [' ', '', '', '', '', '']])
    expect(await summarizeProjectTable('data.csv', input, options)).toMatchObject({ status: 'needs-review', issueCount: 1, affectedRows: 1 })
    const matched: string[] = []
    const result = await summarizeProjectTable('data.csv', input, { ...options, idMode: 'repeatable' })
    expect(result).toMatchObject({ status: 'calculated', total: 12, includedRows: 2, warningCount: 1,
      groups: [{ group: '001', total: 12, sharePercent: 100 }], findings: [{ reason: 'duplicate-record-id', occurrences: 1 }],
      issues: [{ address: 'A3', first: 'A2', example: id, severity: 'warning' }] })
    await expect(summarizeProjectTable('data.csv', input, { ...options, idMode: 'repeatable' }, row => matched.push(row.id)))
      .rejects.toThrow('unique record key')
    expect(matched).toEqual([])
  })
  it('reports mixed units and impossible dates with row counts and leaves an empty range uncalculated', async () => {
    const options = { ...criteria, range: 'A1:F3', dateColumn: 'Date', unitColumn: 'Unit', expectedUnit: 'CNY' }
    const heading = [...headers, 'Date', 'Unit']
    const result = await summarizeProjectTable('data.csv', csv([heading, ['A', '001', '支付', 10, '2025-02-29', 'USD'],
      ['B', '001', '支付', 20, '2025-03-01', 'USD']]), options)
    expect(result).toMatchObject({ status: 'needs-review', affectedRows: 2, issueCount: 3,
      findings: [{ reason: 'invalid-date', occurrences: 1, suggestion: expect.any(String) },
        { reason: 'unexpected-unit', occurrences: 2, suggestion: expect.any(String) }],
      issues: [{ address: 'E2', example: '2025-02-29' }, { address: 'F2', example: 'USD' }, { address: 'F3', example: 'USD' }] })
    expect(result).not.toHaveProperty('total')
    expect(await summarizeProjectTable('data.csv', csv([heading]), options)).toMatchObject({ status: 'no-data', affectedRows: 0 })
  })
  it('withholds totals when an included XLSX amount is a formula with a stored result', async () => {
    const blank = readFileSync(resolve('build/shell-new/blank.xlsx'))
    const book = await applyCellEditsToXlsx(blank, [headers, ['A', '001', '支付', 20]].flatMap((cells, row) => cells.map((value, column) => (
      { row, column, sheetName: 'Sheet1', writeValue: true, cell: row === 1 && column === 3 ? { value, formula: '=10+10' } : { value } }))))
    const result = await summarizeProjectTable('test.xlsx', book.buffer, { ...criteria, range: 'A1:D2', sheet: 'Sheet1' })
    expect(result).toMatchObject({ status: 'needs-review', affectedRows: 1,
      issues: expect.arrayContaining([expect.objectContaining({ address: 'D2', reason: 'unverified-formula' })]) })
    expect(result).not.toHaveProperty('total')
  })
})
