import { BorderStyleTypes } from '@univerjs/core'
import type { IRange } from '@univerjs/core'
import {
  Border,
  BORDER_TYPE,
  drawLineByBorderType,
  setLineType,
  type SpreadsheetSkeleton,
  type UniverRenderingContext,
} from '@univerjs/engine-render'

export const THICK_BORDER_DEVICE_PX = 4

export function borderStrokeDevicePx(style: BorderStyleTypes): number {
  switch (style) {
    case BorderStyleTypes.MEDIUM:
    case BorderStyleTypes.MEDIUM_DASHED:
    case BorderStyleTypes.MEDIUM_DASH_DOT:
    case BorderStyleTypes.MEDIUM_DASH_DOT_DOT:
      return 2
    case BorderStyleTypes.THICK:
      return THICK_BORDER_DEVICE_PX
    default:
      return 1
  }
}

export function borderStrokeCssPx(style: BorderStyleTypes, scale: number): number {
  return borderStrokeDevicePx(style) / Math.max(scale, Number.EPSILON)
}

const EDGE_TYPES: readonly string[] = [
  BORDER_TYPE.TOP,
  BORDER_TYPE.BOTTOM,
  BORDER_TYPE.LEFT,
  BORDER_TYPE.RIGHT,
]

interface BorderCacheItemLike {
  readonly type: string
  readonly style: BorderStyleTypes
  readonly color: string
}

type BorderCacheLike = Record<string, BorderCacheItemLike | Record<string, never>>

interface RenderBorderContextLike {
  readonly ctx: UniverRenderingContext
  readonly precisionScale: number
  readonly overflowCache: unknown
  readonly spreadsheetSkeleton: SpreadsheetSkeleton
  readonly diffRanges: IRange[]
}

interface BorderProtoLike {
  renderBorderByCell(
    context: RenderBorderContextLike,
    row: number,
    col: number,
    borderCacheItem: BorderCacheLike,
  ): true | undefined
  isRenderDiffRangesByRow(startRow: number, endRow: number, diffRanges?: IRange[]): boolean
  _getOverflowExclusion(overflowCache: unknown, type: string, row: number, col: number): boolean
}

function isThickEdge(
  item: BorderCacheItemLike | Record<string, never>,
): item is BorderCacheItemLike {
  return 'style' in item && item.style === BorderStyleTypes.THICK && EDGE_TYPES.includes(item.type)
}

let installed = false

export function installThickBorderFix(): void {
  if (installed) return
  installed = true
  const proto = Border.prototype as unknown as BorderProtoLike
  const original = proto.renderBorderByCell
  if (typeof original !== 'function') return
  proto.renderBorderByCell = function (
    this: BorderProtoLike,
    context: RenderBorderContextLike,
    row: number,
    col: number,
    borderCacheItem: BorderCacheLike,
  ): true | undefined {
    const thickKeys = Object.keys(borderCacheItem).filter((key) => {
      const item = borderCacheItem[key]
      return item !== undefined && isThickEdge(item)
    })
    if (thickKeys.length === 0) return original.call(this, context, row, col, borderCacheItem)

    const { ctx, spreadsheetSkeleton, precisionScale, diffRanges, overflowCache } = context
    const cellInfo = spreadsheetSkeleton.getCellWithCoordByIndex(row, col, false)
    const { isMerged, mergeInfo } = cellInfo
    if (!isMerged) {
      const worksheet = spreadsheetSkeleton.worksheet
      if (!worksheet.getRowVisible(row) || !worksheet.getColVisible(col)) return true
    }
    if (!this.isRenderDiffRangesByRow(mergeInfo.startRow, mergeInfo.endRow, diffRanges)) {
      return true
    }
    const rest: BorderCacheLike = {}
    for (const key of Object.keys(borderCacheItem)) {
      if (!thickKeys.includes(key)) rest[key] = borderCacheItem[key] as BorderCacheItemLike
    }
    if (Object.keys(rest).length > 0) original.call(this, context, row, col, rest)
    const width = THICK_BORDER_DEVICE_PX
    ctx.save()

    ctx.translateWithPrecisionRatio(-0.5, -0.5)
    setLineType(ctx, BorderStyleTypes.THICK)
    ctx.setLineWidthByPrecision(width)
    const position = {
      startX: cellInfo.startX,
      startY: cellInfo.startY,
      endX: cellInfo.endX,
      endY: cellInfo.endY,
    }
    for (const key of thickKeys) {
      const { type, color } = borderCacheItem[key] as BorderCacheItemLike

      if (this._getOverflowExclusion(overflowCache, type, row, col)) continue
      ctx.strokeStyle = color || 'rgb(0,0,0)'
      drawLineByBorderType(ctx, type as BORDER_TYPE, (width - 1) / 2 / precisionScale, position)
    }
    ctx.restore()
    return undefined
  }
}
