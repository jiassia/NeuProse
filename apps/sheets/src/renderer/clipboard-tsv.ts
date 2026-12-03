import {
  CellModeEnum,
  CellValueType,
  IUniverInstanceService,
  extractPureTextFromCell,
  type ICellData,
} from '@univerjs/core'
import { ISheetClipboardService } from '@univerjs/preset-sheets-core'

import type { UniverRuntime } from './univer-state'

type ClipboardCell = ICellData & { displayV?: string }

export function clipboardField(cell: ClipboardCell | null | undefined): string {
  if (!cell) return ''
  if (
    cell.t === CellValueType.BOOLEAN &&
    (cell.v === null || cell.v === undefined || cell.v === '')
  ) {
    return ''
  }
  const text =
    cell.t === CellValueType.BOOLEAN
      ? Number(cell.v) === 0
        ? 'FALSE'
        : 'TRUE'
      : (cell.displayV ??

        (typeof cell.v === 'string' ? cell.v : extractPureTextFromCell(cell)))

  const normalized = text.replace(/\r\n|\r/g, '\n')
  return /[\t\n"]/.test(normalized) ? `"${normalized.replace(/"/g, '""')}"` : normalized
}

export function plainTextFromCells(
  rows: readonly number[],
  columns: readonly number[],
  cellAt: (row: number, column: number) => ClipboardCell | null | undefined,
): string {
  return rows
    .map((row) => columns.map((column) => clipboardField(cellAt(row, column))).join('\t'))
    .join('\n')
}

interface CopyContent {
  plain: string
  discreteRange: { rows: number[]; cols: number[] }
}

export function installTsvClipboardFix(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const instanceService = injector.get(IUniverInstanceService)
  const clipboardService = injector.get(ISheetClipboardService) as {
    generateCopyContent(
      workbookId: string,
      worksheetId: string,
      range: unknown,
      options?: { copyHookType?: string },
    ): CopyContent | null | undefined
  }
  const original = clipboardService.generateCopyContent.bind(clipboardService)
  clipboardService.generateCopyContent = (workbookId, worksheetId, range, options) => {
    const content = original(workbookId, worksheetId, range, options)

    if (!content || (options?.copyHookType && options.copyHookType !== 'default-copy')) {
      return content
    }
    try {
      const worksheet = instanceService
        .getUniverSheetInstance(workbookId)
        ?.getSheetBySheetId(worksheetId)
      if (!worksheet) return content
      const { rows, cols } = content.discreteRange
      const bounds = {
        startRow: Math.min(...rows),
        endRow: Math.max(...rows),
        startColumn: Math.min(...cols),
        endColumn: Math.max(...cols),
      }
      const matrix = worksheet.getMatrixWithMergedCells(
        bounds.startRow,
        bounds.startColumn,
        bounds.endRow,
        bounds.endColumn,
        CellModeEnum.Both,
      )
      const plain = plainTextFromCells(
        rows,
        cols,
        (row, column) => matrix.getValue(row, column) ?? null,
      )
      return { ...content, plain }
    } catch {
      return content
    }
  }
  return {
    dispose: () => {
      clipboardService.generateCopyContent = original
    },
  }
}
