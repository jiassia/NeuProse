import type { SheetsFocusRange } from './live-focus'

export interface SelectionPreviewCell {
  readonly address: string
  readonly formattedText: string
}

export interface SelectionPreviewStyle {
  readonly fontFamily?: string | undefined
  readonly fontSize?: number | undefined
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  readonly underline?: boolean | undefined
  readonly strike?: boolean | undefined
  readonly color?: string | undefined
  readonly background?: string | undefined
  readonly horizontal?: number | undefined
  readonly vertical?: number | undefined
  readonly wrap?: boolean | undefined
  readonly numeric?: boolean | undefined
  readonly boolean?: boolean | undefined
  readonly borders?: Partial<Record<'top' | 'bottom' | 'left' | 'right', { width: number; color: string }>> | undefined
}

export interface SelectionPreviewLayout {
  readonly rows: readonly { index: number; size: number; visible: boolean }[]
  readonly columns: readonly { index: number; size: number; visible: boolean }[]
  readonly merges: readonly {
    startRow: number
    endRow: number
    startColumn: number
    endColumn: number
  }[]
  readonly styles: readonly {
    row: number
    column: number
    style: SelectionPreviewStyle

    withheld?: boolean | undefined
  }[]
}

export interface SelectionPreviewSnapshot {
  readonly area: SheetsFocusRange
  readonly cells: readonly SelectionPreviewCell[]
  readonly excerpt: string
  readonly truncated: boolean
  readonly layout?: SelectionPreviewLayout | undefined
}

type PreviewReader = (area: SheetsFocusRange) => Promise<{
  cells: SelectionPreviewCell[]
  layout?: SelectionPreviewLayout | undefined
}>

export async function selectionPreviewSnapshot(
  area: SheetsFocusRange,
  read: PreviewReader,
): Promise<SelectionPreviewSnapshot> {
  const preview = {
    ...area,
    rowEnd: Math.min(area.rowEnd, area.rowStart + 20),
    columnEnd: Math.min(area.columnEnd, area.columnStart + 10),
  }
  const result = await read(preview)
  const cells: SelectionPreviewCell[] = []
  const lines: string[] = []
  let length = 0
  let truncated = preview.rowEnd < area.rowEnd || preview.columnEnd < area.columnEnd
  for (const cell of result.cells) {

    const formattedText = cell.formattedText.replaceAll('\0', '\uFFFD')
    const prefix = `${cell.address}: `
    const line = `${prefix}${formattedText}`
    const remaining = 4000 - length
    if (remaining <= 0) {
      truncated = true
      break
    }
    if (line.length > remaining) {
      lines.push(line.slice(0, remaining))

      if (remaining >= prefix.length) {
        cells.push({ address: cell.address, formattedText: formattedText.slice(0, remaining - prefix.length) })
      }
      truncated = true
      break
    }
    lines.push(line)
    cells.push({ address: cell.address, formattedText })
    length += line.length + 1
  }
  if (truncated) lines.push('…')
  return {
    area: preview,
    cells,
    excerpt: lines.join('\n'),
    truncated,
    ...(result.layout ? { layout: result.layout } : {}),
  }
}

export async function selectionPreview(area: SheetsFocusRange, read: PreviewReader): Promise<string> {
  return (await selectionPreviewSnapshot(area, read)).excerpt
}
