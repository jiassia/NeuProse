import { IRenderManagerService } from '@univerjs/engine-render'
import { SheetSkeletonManagerService } from '@univerjs/sheets-ui'

import type { UniverRuntime } from './univer-state'

const LAST_COLUMN_INDEX = 16_383
const LAST_ROW_INDEX = 1_048_575

const COLUMN_LOOKAHEAD = 20
const ROW_LOOKAHEAD = 200

const COLUMN_STEP = 26
const ROW_STEP = 200

export interface GridEdge {

  readonly startColumn: number
  readonly startRow: number

  readonly columnCount: number
  readonly rowCount: number
}

export interface GridGrowth {
  readonly columnCount: number
  readonly rowCount: number
}

export function nextGridGrowth(edge: GridEdge): GridGrowth | null {
  let columnCount = edge.columnCount
  if (columnCount < LAST_COLUMN_INDEX + 1 && edge.startColumn + COLUMN_LOOKAHEAD >= columnCount) {
    columnCount = Math.min(columnCount + COLUMN_STEP, LAST_COLUMN_INDEX + 1)
  }
  let rowCount = edge.rowCount
  if (rowCount < LAST_ROW_INDEX + 1 && edge.startRow + ROW_LOOKAHEAD >= rowCount) {
    rowCount = Math.min(rowCount + ROW_STEP, LAST_ROW_INDEX + 1)
  }
  if (columnCount === edge.columnCount && rowCount === edge.rowCount) return null
  return { columnCount, rowCount }
}

interface ScrollCommandParams {
  readonly sheetViewStartColumn?: number
  readonly sheetViewStartRow?: number
}

interface SkeletonLike {
  readonly scrollX: number
  getColWidth(index: number): number
}

interface SkeletonManagerLike {
  getCurrentSkeleton(): SkeletonLike | null
  reCalculate(): void
}

interface RenderUnitLike {
  with<T>(token: unknown): T
}

interface InjectorLike {
  get<T>(token: unknown): T
}

const SET_SCROLL_COMMAND = 'sheet.operation.set-scroll'
const SET_ACTIVE_SHEET_OPERATION = 'sheet.operation.set-worksheet-active'

export function installGridGrowth(runtime: UniverRuntime): () => void {
  let disposed = false

  let skeletonManager: SkeletonManagerLike | null = null

  const currentSkeletonManager = (): SkeletonManagerLike | null => {
    if (skeletonManager) return skeletonManager
    try {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      if (!workbook) return null
      const injector = (
        runtime.univer as unknown as { __getInjector(): InjectorLike }
      ).__getInjector()
      const render = injector
        .get<{ getRenderById(id: string): RenderUnitLike | null }>(IRenderManagerService)
        .getRenderById(workbook.getId())
      if (!render) return null
      skeletonManager = render.with<SkeletonManagerLike>(SheetSkeletonManagerService)
      return skeletonManager
    } catch {
      return null
    }
  }

  const growIfNearEdge = (startColumn: number, startRow: number): void => {
    if (disposed) return
    const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
    if (!worksheet) return
    const growth = nextGridGrowth({
      startColumn,
      startRow,
      columnCount: worksheet.getMaxColumns(),
      rowCount: worksheet.getMaxRows(),
    })
    if (!growth) return

    const unitId = worksheet.getSheet().getUnitId()
    const subUnitId = worksheet.getSheetId()
    if (growth.columnCount !== worksheet.getMaxColumns()) {
      runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-worksheet-column-count', {
        unitId,
        subUnitId,
        columnCount: growth.columnCount,
      })
    }
    if (growth.rowCount !== worksheet.getMaxRows()) {
      runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-worksheet-row-count', {
        unitId,
        subUnitId,
        rowCount: growth.rowCount,
      })
    }

    currentSkeletonManager()?.reCalculate()
  }

  let lastColumn = 0
  let lastRow = 0

  const firstVisibleColumn = (skeleton: SkeletonLike, columnCount: number): number => {
    let x = 0
    for (let i = 0; i < columnCount; i++) {
      x += skeleton.getColWidth(i)
      if (x > skeleton.scrollX) return i
    }
    return Math.max(0, columnCount - 1)
  }

  const onCommand = runtime.univerAPI.onCommandExecuted(
    (command: { id?: string; params?: unknown }) => {
      if (command?.id === SET_ACTIVE_SHEET_OPERATION) {

        lastColumn = 0
        lastRow = 0
        return
      }
      if (command?.id !== SET_SCROLL_COMMAND) return
      const params = command.params as ScrollCommandParams | undefined
      if (!params) return
      lastColumn = params.sheetViewStartColumn ?? lastColumn
      lastRow = params.sheetViewStartRow ?? lastRow
      growIfNearEdge(lastColumn, lastRow)
    },
  )

  const timer = window.setInterval(() => {
    if (disposed) return
    const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
    const manager = currentSkeletonManager()
    if (!worksheet || !manager) return
    const skeleton = manager.getCurrentSkeleton()
    if (!skeleton) return
    const columnCount = worksheet.getMaxColumns()

    if (lastColumn + COLUMN_LOOKAHEAD < columnCount) return
    const walked = firstVisibleColumn(skeleton, columnCount)
    growIfNearEdge(walked, lastRow)
  }, 250)

  return () => {
    disposed = true
    window.clearInterval(timer)
    onCommand?.dispose?.()
  }
}
