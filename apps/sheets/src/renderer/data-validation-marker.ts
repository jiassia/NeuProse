import { InterceptorEffectEnum } from '@univerjs/core'
import type { ICellDataForSheetInterceptor, Nullable } from '@univerjs/core'
import {
  INTERCEPTOR_POINT,
  InterceptCellContentPriority,
  SheetInterceptorService,
} from '@univerjs/sheets'

import type { UniverRuntime } from './univer-state'

const INVALID_MARK_COLOR = '#fe4b4b'

export function stripInvalidDataMarker(
  cell: Nullable<ICellDataForSheetInterceptor>,
): Nullable<ICellDataForSheetInterceptor> {
  const marker = cell?.markers?.tr
  if (!marker || marker.color.toLowerCase() !== INVALID_MARK_COLOR) return cell
  const { tr: _dropped, ...rest } = cell.markers ?? {}
  return { ...cell, markers: rest }
}

export function installInvalidDataMarkerSuppression(runtime: UniverRuntime): {
  dispose(): void
} {
  return runtime.univer
    .__getInjector()
    .get(SheetInterceptorService)
    .intercept(INTERCEPTOR_POINT.CELL_CONTENT, {

      priority: InterceptCellContentPriority.DATA_VALIDATION - 1,
      effect: InterceptorEffectEnum.Style,
      handler: (cell, _position, next) => next(stripInvalidDataMarker(cell)),
    })
}
