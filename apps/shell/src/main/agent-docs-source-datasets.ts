import { createHash } from 'node:crypto'
import type { SceneDataset } from '@neuprose/pipelines/slides'

type JsonNode = Record<string, unknown>
const node = (value: unknown): JsonNode | undefined =>
  value && typeof value === 'object' && !Array.isArray(value) ? (value as JsonNode) : undefined
const sha = (value: string) => createHash('sha256').update(value).digest('hex')
const numberLiteral = /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?$/
const formattingMarks = new Set(['bold', 'italic', 'underline', 'docTextStyle', 'link'])

function cellText(value: unknown): string | undefined {
  const cell = node(value)
  if (!cell || !['docTableCell', 'docTableHeader'].includes(String(cell.type))) return
  const attrs = node(cell.attrs)
  if (
    (cell.attrs != null && !attrs) ||
    (attrs?.colspan !== undefined && attrs.colspan !== 1) ||
    (attrs?.rowspan !== undefined && attrs.rowspan !== 1) ||
    attrs?.gridGap ||
    attrs?.mergeGap ||
    attrs?.cellMerge
  )
    return
  if (!Array.isArray(cell.content) || !cell.content.length) return
  const paragraphs: string[] = []
  for (const value of cell.content) {
    const paragraph = node(value)
    if (!paragraph || paragraph.type !== 'docParagraph') return
    if (paragraph.content === undefined) {
      paragraphs.push('')
      continue
    }
    if (!Array.isArray(paragraph.content)) return
    let text = ''
    for (const value of paragraph.content) {
      const run = node(value)
      if (!run || run.type !== 'text' || typeof run.text !== 'string') return
      if (/\{\{[^{}]*\}\}/.test(run.text)) return
      if (run.marks !== undefined) {
        if (!Array.isArray(run.marks)) return
        for (const value of run.marks) {
          const mark = node(value)
          const style = node(mark?.attrs)
          if (
            !mark ||
            !formattingMarks.has(String(mark.type)) ||
            style?.vanish === true ||
            style?.vanishOwn === true
          )
            return
        }
      }
      text += run.text
    }
    paragraphs.push(text)
  }
  return paragraphs.join('\n')
}

export function deriveDocsSourceDatasets(input: {
  documentId: string
  revision: string
  text: string
}): SceneDataset[] {
  if (!input.documentId || !input.revision) return []
  let source: JsonNode | undefined
  try {
    source = node(JSON.parse(input.text))
  } catch {
    return []
  }
  const body = node(source?.body)
  if (!body || body.type !== 'doc' || !Array.isArray(body.content)) return []
  const snapshotHash = sha(input.text)
  const sourceId = `source:docs:${sha(JSON.stringify([input.documentId, input.revision, snapshotHash]))}`
  const datasets: SceneDataset[] = []
  for (const [index, value] of body.content.entries()) {
    const table = node(value)
    if (!table || table.type !== 'docTable' || node(table.attrs)?.continuationCells) continue
    if (!Array.isArray(table.content) || table.content.length < 2 || table.content.length > 2001)
      continue
    const rows: string[][] = []
    for (const value of table.content) {
      const row = node(value)
      if (!row || row.type !== 'docTableRow' || !Array.isArray(row.content)) break
      const cells = row.content.map(cellText)
      if (cells.length < 2 || cells.length > 12 || cells.some((text) => text === undefined)) break
      rows.push(cells as string[])
    }
    if (rows.length !== table.content.length) continue
    const [header, ...values] = rows
    if (!header || header.some((value) => !value.trim())) continue

    const explicitHeader = node(node(table.content[0])?.attrs)?.repeatHeader === true
    if (!explicitHeader && header.some((value) => numberLiteral.test(value.trim()))) continue
    if (
      values.some(
        (row) =>
          row.length !== header.length ||
          !row[0]?.trim() ||
          row
            .slice(1)
            .some(
              (value) =>
                !numberLiteral.test(value.trim()) || !Number.isFinite(Number(value.trim())),
            ),
      )
    )
      continue
    const location = `body.content.${index}`
    datasets.push({
      id: `dataset:docs:${sha(JSON.stringify([input.documentId, input.revision, snapshotHash, location]))}`,
      categories: values.map((row) => row[0]!),
      series: header.slice(1).map((name, column) => ({
        name,
        values: values.map((row) => Number(row[column + 1]!.trim())),
      })),
      unit: '',
      sourceIds: [`${sourceId}:${location}`],
    })
  }
  return datasets
}
