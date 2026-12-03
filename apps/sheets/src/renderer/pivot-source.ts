import type { LazyWorkbookState, UniverWorksheet } from './univer-state'
import { inferContinuousRegion, type TableRegion } from './table-actions'
import { shiftCellArea, StructuralShiftError } from '@neuprose/xlsx-gateway/gateway/xlsx-structure'

export function resolvePivotSource(
  worksheet: UniverWorksheet,
  selection: TableRegion,
  state: LazyWorkbookState | null,
): TableRegion {
  if (
    selection.startRow !== selection.endRow ||
    selection.startColumn !== selection.endColumn ||
    !state?.flags.preloadComplete
  ) {
    return selection
  }
  const sheetId = worksheet.getSheetId()
  const contains = (range: TableRegion) =>
    selection.startRow >= range.startRow &&
    selection.startRow <= range.endRow &&
    selection.startColumn >= range.startColumn &&
    selection.startColumn <= range.endColumn

  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  for (const table of state.file.sheets.find((sheet) => sheet.id === sheetId)?.tables ?? []) {
    try {

      const range = shiftCellArea(table.range, ops)
      if (!range || !contains(range)) continue
      if (table.headerRowCount !== 1) return selection

      const source = { ...range, endRow: range.endRow - (table.totalsRowCount ?? 0) }
      return source.endRow > source.startRow ? source : selection
    } catch (error) {
      if (error instanceof StructuralShiftError) return selection
      throw error
    }
  }
  for (const table of state.editJournal.tableAdds) {
    if (table.sheetId === sheetId && contains(table.area)) return table.area
  }
  return inferContinuousRegion(worksheet, selection.startRow, selection.startColumn) ?? selection
}
