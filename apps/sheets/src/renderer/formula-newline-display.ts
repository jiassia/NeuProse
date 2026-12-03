import { type ICellData, type IStyleData, type Nullable, WrapStrategy } from '@univerjs/core'
import { INTERCEPTOR_POINT, SheetInterceptorService } from '@univerjs/sheets'

import { fontTextStyleOf, toRichTextDocument } from './univer-sync'
import type { UniverRuntime } from './univer-state'

export function isFormulaDriven(cell: Nullable<ICellData>): boolean {
  return (
    (typeof cell?.f === 'string' && cell.f.length > 0) ||
    (typeof cell?.si === 'string' && cell.si.length > 0)
  )
}

export function multilineFormulaDisplayCell(
  cell: ICellData | null | undefined,
  formulaDriven: boolean,
  style: IStyleData | null | undefined,
): ICellData | null | undefined {
  if (!cell || cell.p || !formulaDriven || typeof cell.v !== 'string' || !/[\r\n]/.test(cell.v)) {
    return cell
  }
  if (style?.tb !== WrapStrategy.WRAP) return cell
  return { ...cell, p: toRichTextDocument(cell.v, [], fontTextStyleOf(style)) }
}

export function installFormulaNewlineDisplay(runtime: UniverRuntime): { dispose(): void } {
  const interceptorService = runtime.univer.__getInjector().get(SheetInterceptorService)
  return interceptorService.intercept(INTERCEPTOR_POINT.CELL_CONTENT, {

    priority: 9,
    handler: (cell, location, next) => {
      const formulaDriven = isFormulaDriven(cell) || isFormulaDriven(location.rawData)
      if (!formulaDriven || typeof cell?.v !== 'string') return next(cell)

      const style = location.worksheet.getComposedCellStyleByCellData(
        location.row,
        location.col,
        cell,
      )
      return next(multilineFormulaDisplayCell(cell, formulaDriven, style))
    },
  })
}
