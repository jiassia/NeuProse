import { SpreadsheetSkeleton } from '@univerjs/engine-render'

export const AUTOFIT_EXTRA_PX = 12

export interface AutofitSkeletonLike {
  _worksheetData: {
    columnData: Record<number, { w?: number } | undefined>
    defaultColumnWidth: number
  }
  calculateAutoHeightForCell(row: number, col: number): number | undefined
}

const patched = new WeakSet<AutofitSkeletonLike>()

export function installAutofitWrapBudget(
  proto: AutofitSkeletonLike = SpreadsheetSkeleton.prototype as unknown as AutofitSkeletonLike,
): void {
  if (patched.has(proto)) return
  patched.add(proto)
  const original = proto.calculateAutoHeightForCell
  proto.calculateAutoHeightForCell = function (this: AutofitSkeletonLike, row, col) {
    const { columnData, defaultColumnWidth } = this._worksheetData
    const entry = columnData[col]
    const width = entry?.w ?? defaultColumnWidth
    columnData[col] = { ...entry, w: width - AUTOFIT_EXTRA_PX }
    try {
      return original.call(this, row, col)
    } finally {
      if (entry === undefined) delete columnData[col]
      else columnData[col] = entry
    }
  }
}
