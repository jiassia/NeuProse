import { suggestFileName } from '@neuprose/ui'
import {
  modelTextOf,
  type ModelViewCell,
  type ModelViewSheet,
  type ModelViewWorkbook,
} from './ai/redact-view'
import { redactionsOf, type WorkbookReadContext } from './ai/workbook-readers'
import { lazyCellReader } from './univer-sync'
import { lazySheetScreenExtent } from './univer-state'
import { columnLabel } from '@neuprose/xlsx-gateway/domain/cell-address'

const NAME_TEXT_BUDGET = { maxLines: 200, maxChars: 8000 } as const

const NAME_GRID_CAP = { rows: 60, columns: 30, cells: 400 } as const

function modelViewOf(ctx: WorkbookReadContext): ModelViewWorkbook {
  const state = ctx.lazyWorkbookRef.current
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  if (!state || !workbook) return ctx.adapterRef.current.getSnapshot()
  let budget = NAME_GRID_CAP.cells
  const sheets: ModelViewSheet[] = []
  for (const worksheet of workbook.getSheets()) {
    const id = worksheet.getSheetId()
    const extent = lazySheetScreenExtent(state, id)
    const rows = Math.min(extent?.rows ?? NAME_GRID_CAP.rows, NAME_GRID_CAP.rows)
    const columns = Math.min(extent?.columns ?? NAME_GRID_CAP.columns, NAME_GRID_CAP.columns)
    const read = lazyCellReader(worksheet)
    const cells: Record<string, ModelViewCell> = {}
    for (let row = 0; row < rows && budget > 0; row += 1) {
      for (let column = 0; column < columns && budget > 0; column += 1) {
        const cell = read(`${columnLabel(column)}${row + 1}`)

        const value = cell.value ?? cell.rawValue ?? null
        if (!cell.formula && (value === null || value === '')) continue
        cells[`${columnLabel(column)}${row + 1}`] = { value }
        budget -= 1
      }
    }
    sheets.push({ id, name: worksheet.getSheetName(), cells })
    if (budget <= 0) break
  }
  return { sheets }
}

function modelTextOfWorkbook(ctx: WorkbookReadContext): string {
  return modelTextOf(modelViewOf(ctx), redactionsOf(ctx), NAME_TEXT_BUDGET)
}

export async function modelSaveAsName(ctx: WorkbookReadContext): Promise<string> {
  return suggestFileName({ content: modelTextOfWorkbook(ctx) })
}
