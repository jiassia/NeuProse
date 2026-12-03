import { readFile } from 'node:fs/promises'
import { basename, extname } from 'node:path'
import { mergeDataFromRows, type MergeRecord } from '@neuprose/docx-engine'
import { decodeCsvBuffer, parseCsv } from '@neuprose/xlsx-gateway/gateway/csv-import'
import { readSheetRows } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'

export interface MergeDataSource {

  path: string

  name: string

  fields: string[]

  records: MergeRecord[]
}

export const MERGE_DATA_SOURCE_EXTENSIONS = ['xlsx', 'csv'] as const

export async function readMergeDataSource(path: string): Promise<MergeDataSource> {
  const extension = extname(path).toLowerCase()
  const bytes = await readFile(path)
  const rows =
    extension === '.csv'
      ? parseCsv(decodeCsvBuffer(bytes))
      : extension === '.xlsx'
        ? await readSheetRows(bytes)
        : null
  if (!rows) throw new Error(`unsupported data source: ${extension || path}`)
  const data = mergeDataFromRows(namedHeaders(rows))
  return {
    path,
    name: basename(path),
    fields: [...data.fields],
    records: [...data.records],
  }
}

function namedHeaders(rows: readonly (readonly string[])[]): readonly (readonly string[])[] {
  const header = rows[0]
  if (!header) return []
  const seen = new Map<string, number>()
  const names = header.map((raw, index) => {
    const name = raw.trim() || `Column${index + 1}`
    const count = seen.get(name) ?? 0
    seen.set(name, count + 1)
    return count === 0 ? name : `${name}${count + 1}`
  })
  return [names, ...rows.slice(1)]
}
