import { PX_PER_INCH } from './app-constants'

const EMU_PER_PT = 12700
export const TABLE_ROW_HEIGHT_PT = 29.2
export const TABLE_ROW_HEIGHT_EMU = Math.round(TABLE_ROW_HEIGHT_PT * EMU_PER_PT)
export const TABLE_ROW_HEIGHT_PX = (TABLE_ROW_HEIGHT_PT * PX_PER_INCH) / 72
export const TABLE_WIDTH_FRACTION = 2 / 3
export const TABLE_TOP_FRACTION = 0.105

export interface TableInsertSpec {
  x: number
  y: number
  w: number
  h: number
  rowHeightEmu: number
}

export function tableInsertSpec(
  slide: { widthPx: number; heightPx: number },
  rows: number,
): TableInsertSpec {
  const w = slide.widthPx * TABLE_WIDTH_FRACTION
  return {
    x: (slide.widthPx - w) / 2,
    y: slide.heightPx * TABLE_TOP_FRACTION,
    w,
    h: rows * TABLE_ROW_HEIGHT_PX,
    rowHeightEmu: TABLE_ROW_HEIGHT_EMU,
  }
}
