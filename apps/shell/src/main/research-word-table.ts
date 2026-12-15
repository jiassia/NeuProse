import { createHash } from 'node:crypto'
import { sourceTableHash, type ResearchLocation } from '@neuprose/pipelines/slides'
import type { ParsedSourceTable } from './presentation-source-tables'
import type { ResearchWordTable } from './research-word-source'

/** Bind the authored grid to its manuscript revision. JSON rows carry whitespace and delimiters exactly. */
export function prepareResearchWordTable(
  word: { sourcePath: string; sha256: string; tables: ResearchWordTable[] },
  paragraph: number,
  tableIndex: number,
  sourceId: string,
): { parsed: ParsedSourceTable; research: ResearchLocation } {
  const table = word.tables.find(
    (candidate) => candidate.paragraph === paragraph && candidate.tableIndex === tableIndex,
  )
  if (!table) throw new Error('No Word table at the selected block and table index')
  if (table.nativeImportIssue) throw new Error(table.nativeImportIssue)
  const rows = structuredClone(table.rows)
  const rawRows = rows.map((row) => JSON.stringify(row))
  if (rawRows.some((row) => row.length > 16_000))
    throw new Error('A Word table row exceeds the source claim size limit')
  const tableHash = sourceTableHash(rows, 1)
  const digest = createHash('sha256')
    .update(
      JSON.stringify([sourceId, word.sourcePath, word.sha256, paragraph, tableIndex, tableHash]),
    )
    .digest('hex')
  return {
    parsed: {
      format: 'word',
      rawRows,
      table: {
        id: 'source-table:' + digest.slice(0, 24),
        sourceId,
        sourceHash: word.sha256,
        tableHash,
        headerRows: 1,
        rows,
        locator: { startLine: paragraph + 1, endLine: paragraph + 1 },
      },
    },
    research: {
      sourcePath: word.sourcePath,
      sha256: word.sha256,
      anchor: 'block: ' + paragraph,
      label: (table.caption ?? 'Table ' + (tableIndex + 1)).slice(0, 128),
    },
  }
}
