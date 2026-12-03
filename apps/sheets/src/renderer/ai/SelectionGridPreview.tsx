import type { CSSProperties } from 'react'
import { columnLabel, parseAddress } from '@neuprose/xlsx-gateway/domain/cell-address'
import { useI18n } from '../i18n/locale'
import type { SelectionPreviewSnapshot, SelectionPreviewStyle } from './selection-preview'
import './selection-grid-preview.css'

type Axis = { index: number; size: number; visible: boolean }
interface GridCell {
  row: number
  column: number
  rowSpan: number
  colSpan: number
  text: string
  omitted: boolean
  style?: SelectionPreviewStyle | undefined
}

const key = (row: number, column: number) => `${row}:${column}`
const dimension = (size: number, fallback: number, min: number, max: number) =>
  Math.max(min, Math.min(max, Number.isFinite(size) && size > 0 ? size * 0.76 : fallback))

export function selectionPreviewGrid(snapshot: SelectionPreviewSnapshot): {
  rows: Axis[]
  columns: Axis[]
  cells: Map<string, GridCell>
  hidden: boolean
  mergedOmitted: boolean
} {
  const { area, layout } = snapshot
  const allRows = layout?.rows ?? Array.from({ length: area.rowEnd - area.rowStart }, (_, i) => ({ index: area.rowStart + i, size: 20, visible: true }))
  const allColumns = layout?.columns ?? Array.from({ length: area.columnEnd - area.columnStart }, (_, i) => ({ index: area.columnStart + i, size: 64, visible: true }))
  const rows = allRows.filter((row) => row.visible)
  const columns = allColumns.filter((column) => column.visible)
  const values = new Map<string, string>()
  const valueEntries: { row: number; column: number; text: string }[] = []
  for (const cell of snapshot.cells) {
    try {
      const { row, column } = parseAddress(cell.address)
      if (row >= area.rowStart && row < area.rowEnd && column >= area.columnStart && column < area.columnEnd) {
        values.set(key(row, column), cell.formattedText)
        valueEntries.push({ row, column, text: cell.formattedText })
      }
    } catch {

    }
  }
  const styles = new Map((layout?.styles ?? []).map((cell) => [key(cell.row, cell.column), cell.style]))
  const cells = new Map<string, GridCell>()
  let mergedOmitted = false
  for (const row of rows) {
    for (const column of columns) {
      const merge = layout?.merges.find((m) => row.index >= m.startRow && row.index <= m.endRow && column.index >= m.startColumn && column.index <= m.endColumn)
      const visibleRows = merge ? rows.filter((r) => r.index >= merge.startRow && r.index <= merge.endRow) : [row]
      const visibleColumns = merge ? columns.filter((c) => c.index >= merge.startColumn && c.index <= merge.endColumn) : [column]
      if (visibleRows[0]?.index !== row.index || visibleColumns[0]?.index !== column.index) continue

      const anchorVisible = !merge || (merge.startRow === row.index && merge.startColumn === column.index)
      const position = key(row.index, column.index)

      const withheld = merge && layout?.styles.find((cell) => cell.withheld &&
        cell.row >= merge.startRow && cell.row <= merge.endRow &&
        cell.column >= merge.startColumn && cell.column <= merge.endColumn)
      const textPosition = withheld ? key(withheld.row, withheld.column) : anchorVisible ? position : null
      if (merge && valueEntries.some((cell) => cell.text &&
        cell.row >= merge.startRow && cell.row <= merge.endRow &&
        cell.column >= merge.startColumn && cell.column <= merge.endColumn &&
        key(cell.row, cell.column) !== textPosition)) mergedOmitted = true
      cells.set(position, {
        row: row.index,
        column: column.index,
        rowSpan: visibleRows.length,
        colSpan: visibleColumns.length,
        text: textPosition ? (values.get(textPosition) ?? '') : '',
        omitted: textPosition !== null && !values.has(textPosition),
        style: styles.get(position),
      })
    }
  }
  return { rows, columns, cells, hidden: rows.length !== allRows.length || columns.length !== allColumns.length, mergedOmitted }
}

function cellCss(style: SelectionPreviewStyle | undefined): CSSProperties {
  const horizontal = style?.horizontal === 1 ? 'left' : style?.horizontal === 2 ? 'center' :
    style?.horizontal === 3 ? 'right' : style?.numeric ? 'right' : style?.boolean ? 'center' : 'left'
  const vertical = style?.vertical === 1 ? 'top' : style?.vertical === 2 ? 'middle' : 'bottom'
  const decorations = [style?.underline ? 'underline' : '', style?.strike ? 'line-through' : ''].filter(Boolean).join(' ')
  const shadows: string[] = []
  for (const [side, edge] of Object.entries(style?.borders ?? {})) {
    if (!edge) continue
    const offset = side === 'top' ? `0 ${edge.width}px` : side === 'bottom' ? `0 -${edge.width}px` : side === 'left' ? `${edge.width}px 0` : `-${edge.width}px 0`
    shadows.push(`inset ${offset} 0 ${edge.color}`)
  }
  return {
    ...(style?.fontFamily ? { fontFamily: `"${style.fontFamily}", sans-serif` } : {}),
    ...(style?.fontSize && Number.isFinite(style.fontSize) ? { fontSize: `${Math.max(8, Math.min(24, style.fontSize))}px` } : {}),
    ...(style?.bold ? { fontWeight: 700 } : {}),
    ...(style?.italic ? { fontStyle: 'italic' } : {}),
    ...(decorations ? { textDecoration: decorations } : {}),
    ...(style?.color ? { color: style.color } : {}),
    ...(style?.background ? { backgroundColor: style.background } : {}),
    ...(shadows.length ? { boxShadow: shadows.join(', ') } : {}),
    textAlign: horizontal,
    verticalAlign: vertical,
    whiteSpace: style?.wrap ? 'pre-wrap' : 'pre',
    overflowWrap: style?.wrap ? 'anywhere' : 'normal',
  }
}

export function SelectionGridPreview({ snapshot }: { snapshot: SelectionPreviewSnapshot }) {
  const { lang } = useI18n()
  const grid = selectionPreviewGrid(snapshot)
  const columns = grid.columns.map((column) => ({ ...column, width: dimension(column.size, 49, 28, 250) }))
  const width = 26 + columns.reduce((sum, column) => sum + column.width, 0)
  const isChinese = lang === 'zh' || lang === 'zh-TW'
  const note = [
    snapshot.truncated ? (isChinese ? '部分选区或内容已省略' : 'Part of the selection or content is omitted') : '',
    grid.hidden ? (isChinese ? '隐藏行列未显示' : 'Hidden rows and columns are not shown') : '',
    grid.mergedOmitted ? (isChinese ? '合并单元格部分内容未显示' : 'Some merged-cell content is not shown') : '',
  ].filter(Boolean).join(' · ')
  return (
    <div className="sheet-quote-preview">
      <table className="sheet-quote-grid" data-doc-content style={{ width }} aria-label={isChinese ? '选区表格预览' : 'Selected cells preview'}>
        <colgroup>
          <col style={{ width: 26 }} />
          {columns.map((column) => <col key={column.index} style={{ width: column.width }} />)}
        </colgroup>
        <thead><tr><th aria-hidden="true" />{columns.map((column) => <th key={column.index} scope="col">{columnLabel(column.index)}</th>)}</tr></thead>
        <tbody>
          {grid.rows.map((row) => (
            <tr key={row.index} style={{ height: dimension(row.size, 18, 16, 100) }}>
              <th scope="row">{row.index + 1}</th>
              {columns.map((column) => {
                const cell = grid.cells.get(key(row.index, column.index))
                if (!cell) return null
                return <td key={column.index} rowSpan={cell.rowSpan} colSpan={cell.colSpan} style={cellCss(cell.style)} title={cell.text} className={cell.omitted ? 'sheet-quote-omitted' : undefined}><div>{cell.text}</div></td>
              })}
            </tr>
          ))}
        </tbody>
      </table>
      {note && <div className="sheet-quote-note">… {note}</div>}
    </div>
  )
}
