import {
  CellValueType,
  DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY,
  ICommandService,
  IContextService,
  IUniverInstanceService,
  UniverInstanceType,
  type DocumentDataModel,
} from '@univerjs/core'
import { CoverContentCommand } from '@univerjs/docs-ui'
import { RENDER_RAW_FORMULA_KEY } from '@univerjs/preset-sheets-core'
import { BEFORE_CELL_EDIT, INTERCEPTOR_POINT, SheetInterceptorService } from '@univerjs/sheets'
import { IEditorBridgeService } from '@univerjs/sheets-ui'

import type { LazyWorkbookState, UniverRuntime } from './univer-state'

const demoFormulaViewSheets = new Set<string>()

export function formulaViewSheets(state: LazyWorkbookState | null): Set<string> {
  return state ? state.showFormulaSheets : demoFormulaViewSheets
}

export function applyShowFormulasView(
  runtime: UniverRuntime,
  state: LazyWorkbookState | null,
  sheetId: string,
): void {
  const contextService = runtime.univer.__getInjector().get(IContextService)
  const next = formulaViewSheets(state).has(sheetId)
  if (Boolean(contextService.getContextValue(RENDER_RAW_FORMULA_KEY)) !== next) {
    contextService.setContextValue(RENDER_RAW_FORMULA_KEY, next)
  }
}

export function indexedFormulaText(
  state: LazyWorkbookState | null,
  sheetId: string,
  row: number,
  column: number,
): string | undefined {
  if (!state) return undefined
  if ((state.editJournal.structuralOps.get(sheetId)?.length ?? 0) > 0) return undefined
  if (state.editJournal.cells.get(sheetId)?.has(`${row}:${column}`)) return undefined
  return (
    state.formulaText.get(sheetId)?.get(`${row}:${column}`) ??
    state.sharedFormulaGroups.get(sheetId)?.textAt(row, column)
  )
}

export function installFormulaViewInterceptor(
  runtime: UniverRuntime,
  lazyWorkbookRef: { readonly current: LazyWorkbookState | null },
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const interceptorService = injector.get(SheetInterceptorService)
  return interceptorService.intercept(INTERCEPTOR_POINT.CELL_CONTENT, {

    priority: 9999,
    handler: (cell, location, next) => {
      const state = lazyWorkbookRef.current
      if (!formulaViewSheets(state).has(location.subUnitId)) {
        return next(cell)
      }
      const formula =
        location.rawData?.f ??
        indexedFormulaText(state, location.subUnitId, location.row, location.col)
      if (typeof formula !== 'string' || formula === '') return next(cell)
      return { ...(cell ?? {}), v: formula, t: CellValueType.STRING, p: null }
    },
  })
}

export function installFormulaTextInterceptor(
  runtime: UniverRuntime,
  lazyWorkbookRef: { readonly current: LazyWorkbookState | null },
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const interceptorService = injector.get(SheetInterceptorService)
  const cellContent = interceptorService.intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
    priority: 9998,
    handler: (cell, location, next) => {
      if (location.rawData?.f) return next(cell)
      const formula = indexedFormulaText(
        lazyWorkbookRef.current,
        location.subUnitId,
        location.row,
        location.col,
      )
      if (!formula) return next(cell)
      return next({ ...(cell ?? {}), f: formula })
    },
  })

  const beforeEdit = interceptorService.writeCellInterceptor.intercept(BEFORE_CELL_EDIT, {
    handler: (value, context, next) => {
      if (value?.f) return next(value)
      const formula = indexedFormulaText(
        lazyWorkbookRef.current,
        context.subUnitId,
        context.row,
        context.col,
      )
      if (!formula) return next(value)
      return next({ ...(value ?? {}), f: formula })
    },
  })

  const bridge = injector.get(IEditorBridgeService)
  const commandService = injector.get(ICommandService)
  const univerInstanceService = injector.get(IUniverInstanceService)
  let generation = 0
  const barSync = bridge.currentEditCellState$.subscribe((state) => {

    const token = ++generation
    const cellState = state as {
      sheetId?: string
      row?: number
      column?: number
    } | null
    if (!cellState || cellState.row === undefined || cellState.column === undefined) return
    const sheetId =
      cellState.sheetId ?? runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!sheetId) return
    const formula = indexedFormulaText(
      lazyWorkbookRef.current,
      sheetId,
      cellState.row,
      cellState.column,
    )
    if (!formula) return
    setTimeout(() => {
      if (token !== generation) return

      if (bridge.isVisible().visible) return

      const latest = bridge.getEditCellState() as { row?: number; column?: number } | null
      if (!latest || latest.row !== cellState.row || latest.column !== cellState.column) return
      const doc = univerInstanceService.getUnit<DocumentDataModel>(
        DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY,
        UniverInstanceType.UNIVER_DOC,
      )
      const stream = doc?.getBody()?.dataStream ?? ''
      if (stream.replace(/\r\n$/, '') === formula) return
      commandService.syncExecuteCommand(CoverContentCommand.id, {
        unitId: DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY,
        body: { dataStream: formula },
        segmentId: '',
      })
    }, 0)
  })
  return {
    dispose() {
      cellContent.dispose()
      beforeEdit()
      barSync.unsubscribe()
    },
  }
}
