import { InterceptorEffectEnum } from '@univerjs/core'
import { INTERCEPTOR_POINT, SheetInterceptorService } from '@univerjs/sheets'
import type { UniverRuntime } from './univer-state'

export function installTableFillDisplay(runtime: UniverRuntime): { dispose(): void } {
  const service = runtime.univer.__getInjector().get(SheetInterceptorService)
  return service.intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
    // Univer runs handlers in descending order. The range theme attaches at 0
    // and the terminating handler runs at -1.
    priority: -0.5,
    effect: InterceptorEffectEnum.Style,
    handler: (cell, location, next) => {
      const fill = cell?.themeStyle?.bg
      if (!cell || !fill?.rgb) return next(cell)
      const style = location.workbook.getStyles().getStyleByCell(cell)
      if (style?.bg?.rgb !== '') return next(cell)
      // NO_FILL_STYLE blocks inherited row/column fills. Let the table theme
      // show through on this display copy only, preserving authored fills.
      return next({ ...cell, interceptorStyle: { ...cell.interceptorStyle, bg: fill } })
    },
  })
}
