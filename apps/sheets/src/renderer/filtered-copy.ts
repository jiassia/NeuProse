import { IUniverInstanceService, type IRange } from '@univerjs/core'
import { ISheetClipboardService } from '@univerjs/preset-sheets-core'

import { SheetsFilterService } from '@univerjs/sheets-filter'

import type { UniverRuntime } from './univer-state'

export function hiddenRowsInFilterRange(
  range: IRange,
  filterRange: IRange | null,
  isRowHidden: (row: number) => boolean,
): number[] {
  if (!filterRange) return []
  const start = Math.max(range.startRow, filterRange.startRow)
  const end = Math.min(range.endRow, filterRange.endRow)
  const rows: number[] = []
  for (let row = start; row <= end; row += 1) {
    if (isRowHidden(row)) rows.push(row)
  }
  return rows
}

export function installFilteredCopyHook(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const clipboardService = injector.get(ISheetClipboardService)
  const filterService = injector.get(SheetsFilterService)
  const instanceService = injector.get(IUniverInstanceService)
  return clipboardService.addClipboardHook({
    id: 'neuprose-filtered-copy',
    getFilteredOutRows: (unitId, subUnitId, range) => {
      const filterModel = filterService.getFilterModel(unitId, subUnitId)
      const worksheet = instanceService.getUniverSheetInstance(unitId)?.getSheetBySheetId(subUnitId)
      if (!filterModel || !worksheet) return []
      return hiddenRowsInFilterRange(
        range,
        filterModel.getRange(),

        (row) => !worksheet.getRowRawVisible(row),
      )
    },
  })
}
