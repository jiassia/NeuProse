import { NO_FILL_STYLE } from './edit-journal'
import type { UniverRuntime, UniverWorksheet } from './univer-state'
import type { MarkKey } from './redact-actions'
import { normalizeHexColor } from './selection-format'

export const MARK_FILL = '#E8E1F5'

type FacadeRange = ReturnType<UniverWorksheet['getRange']>

export function readCellFill(range: FacadeRange): string | null {
  try {
    return normalizeHexColor(range.getCellStyleData()?.bg?.rgb ?? null)
  } catch {

    return null
  }
}

export function tintRange(range: FacadeRange, fill: string = MARK_FILL): string | null {
  const previousFill = readCellFill(range)
  range.setBackground(fill)
  return previousFill
}

export function buildMark(
  worksheet: UniverWorksheet,
  area: string,
  label: string,
  bounds: { startRow: number; endRow: number; startColumn: number; endColumn: number },
): MarkKey & { readonly label: string; readonly previousFill: string | null } {
  const range = worksheet.getRange(area)
  const previousFill = tintRange(range)
  return { ...bounds, label, previousFill }
}

export function restoreCellFill(
  runtime: UniverRuntime,
  sheetId: string,
  range: FacadeRange,
  previousFill: string | null | undefined,
  workbookId: string,
): void {
  if (previousFill) {
    range.setBackground(previousFill)
    return
  }
  runtime.univerAPI.syncExecuteCommand('sheet.command.set-style', {
    unitId: workbookId,
    subUnitId: sheetId,
    range: range.getRange(),
    style: { type: 'bg', value: { ...NO_FILL_STYLE } },
  })
}
