import { CellValueType, numfmt } from '@univerjs/core'
import { ISheetClipboardService } from '@univerjs/sheets-ui'

import { formatAddress } from '@neuprose/xlsx-gateway/domain/cell-address'
import { FULL_LOAD_MAX_CELLS } from './app-constants'
import { clipboardField } from './clipboard-tsv'
import { t } from './i18n/locale'
import { ensureLazyRangeLoaded, readCopySourceDirect, type RawCopyCell } from './univer-sync'
import {
  lazySheetMeta,
  lazySheetScreenExtent,
  type LazyWorkbookState,
  type UniverRuntime,
} from './univer-state'

export const COPY_MATERIALIZE_MAX_CELLS = FULL_LOAD_MAX_CELLS

type CopyOutcome = 'grid' | 'done' | 'refused'

export function directCopyField(cell: RawCopyCell | undefined): string {
  if (!cell || cell.v === null || cell.v === undefined) return ''
  const pattern = (cell.s as { n?: { pattern?: string } } | null)?.n?.pattern
  if (typeof cell.v === 'number' && pattern && pattern !== 'General') {
    const text = numfmt.format(pattern, cell.v, { throws: false })
    if (typeof text === 'string') return clipboardField({ v: text, t: CellValueType.STRING })
  }
  return clipboardField({
    v: cell.v,
    t: cell.t === CellValueType.BOOLEAN ? CellValueType.BOOLEAN : undefined,
  })
}

export function directCopyPlainText(rows: readonly (readonly RawCopyCell[])[]): string {
  return rows.map((row) => row.map((cell) => directCopyField(cell)).join('\t')).join('\n')
}

async function materializeSelection(
  runtime: UniverRuntime,
  lazyWorkbookRef: { readonly current: LazyWorkbookState | null },
  setMessage: (message: string) => void,
  kind: 'copy' | 'cut',
): Promise<CopyOutcome> {
  const state = lazyWorkbookRef.current
  if (!state || state.formulaMode) return 'grid'
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  const selection = workbook?.getActiveRange()
  if (!workbook || !worksheet || !selection) return 'grid'
  const sheetMeta = lazySheetMeta(state, worksheet.getSheetId())
  if (!sheetMeta) return 'grid'

  const extent = lazySheetScreenExtent(state, worksheet.getSheetId()) ?? {
    rows: sheetMeta.rowCount,
    columns: sheetMeta.columnCount,
  }
  const range = {
    startRow: selection.getRow(),
    startColumn: selection.getColumn(),
    endRow: Math.min(selection.getRow() + selection.getHeight() - 1, extent.rows - 1),
    endColumn: Math.min(selection.getColumn() + selection.getWidth() - 1, extent.columns - 1),
  }

  if (range.endRow < range.startRow || range.endColumn < range.startColumn) return 'grid'
  const loaded = state.loadedRanges.get(worksheet.getSheetId())
  if (
    loaded &&
    range.startRow >= loaded.startRow &&
    range.endRow <= loaded.endRow &&
    range.startColumn >= loaded.startColumn &&
    range.endColumn <= loaded.endColumn
  ) {
    return 'grid'
  }
  const cells = (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1)
  const rangeText = `${formatAddress(range.startRow, range.startColumn)}:${formatAddress(range.endRow, range.endColumn)}`
  if (cells > COPY_MATERIALIZE_MAX_CELLS) {

    if (kind === 'cut') {
      setMessage(t('appRangeTooManyCells', { range: rangeText, max: COPY_MATERIALIZE_MAX_CELLS }))
      return 'refused'
    }
    setMessage(t('appCopyLoadingRange', { range: rangeText }))
    const source = await readCopySourceDirect(
      lazyWorkbookRef,
      worksheet.getSheetId(),
      range,
      setMessage,
    )
    if (!source || lazyWorkbookRef.current !== state) {
      setMessage(t('appRangeTooManyCells', { range: rangeText, max: COPY_MATERIALIZE_MAX_CELLS }))
      return 'refused'
    }
    try {
      await navigator.clipboard.writeText(directCopyPlainText(source))
    } catch {
      setMessage(t('appRangeTooManyCells', { range: rangeText, max: COPY_MATERIALIZE_MAX_CELLS }))
      return 'refused'
    }
    setMessage(
      t('appCopyValuesOnly', {
        range: rangeText,
        cells: cells.toLocaleString(),
        max: COPY_MATERIALIZE_MAX_CELLS.toLocaleString(),
      }),
    )
    return 'done'
  }
  if (cells > 20_000) setMessage(t('appCopyLoadingRange', { range: rangeText }))
  try {
    await ensureLazyRangeLoaded(runtime, lazyWorkbookRef, worksheet, range, setMessage)
  } catch {

  }
  return 'grid'
}

export function installCopyMaterialize(
  runtime: UniverRuntime,
  lazyWorkbookRef: { readonly current: LazyWorkbookState | null },
  setMessage: (message: string) => void,
): { dispose(): void } {
  const clipboardService = runtime.univer.__getInjector().get(ISheetClipboardService) as {
    copy(options?: unknown): Promise<boolean>
    cut(): Promise<boolean>
  }
  const originalCopy = clipboardService.copy.bind(clipboardService)
  const originalCut = clipboardService.cut.bind(clipboardService)
  clipboardService.copy = async (options?: unknown) => {
    const outcome = await materializeSelection(runtime, lazyWorkbookRef, setMessage, 'copy')
    return outcome === 'grid' ? originalCopy(options) : outcome === 'done'
  }
  clipboardService.cut = async () => {
    const outcome = await materializeSelection(runtime, lazyWorkbookRef, setMessage, 'cut')
    return outcome === 'grid' ? originalCut() : false
  }
  return {
    dispose() {
      clipboardService.copy = originalCopy
      clipboardService.cut = originalCut
    },
  }
}
