import type { IFindMatch, IFindReplaceService, IFindReplaceState } from '@univerjs/find-replace'
import type { IRange, Nullable, Workbook } from '@univerjs/core'
import { formatAddress, type RangeBounds } from '@neuprose/xlsx-gateway/domain/cell-address'
import { scalarToText } from './lazy-find'

interface FindReplaceServiceInternals {
  _state?: { changeState(update: { replaceRevealed: boolean }): void }
  _toggleRevealReplace?: (revealed: boolean) => void
  _model?: Nullable<{ _matches?: IFindMatch[] }>
}

export function hideReplace(service: IFindReplaceService): void {
  const internals = service as unknown as FindReplaceServiceInternals
  internals._toggleRevealReplace?.(false)
  internals._state?.changeState({ replaceRevealed: false })
}

export function hasUncommittedQuery(
  state: Pick<IFindReplaceState, 'findString' | 'inputtingFindString'>,
): boolean {
  return state.inputtingFindString !== state.findString
}

export function getSessionMatches(service: IFindReplaceService): IFindMatch[] {
  const internals = service as unknown as FindReplaceServiceInternals
  const matches = internals._model?._matches
  return Array.isArray(matches) ? matches : []
}

export interface FindAllRow {
  readonly sheetId: string
  readonly sheetName: string
  readonly address: string
  readonly content: string
  readonly bounds: RangeBounds
}

interface SheetCellMatchLike {
  unitId: string
  range?: { subUnitId?: string; range?: IRange }

  matchedText?: string | null
}

const asCellMatch = (match: IFindMatch): SheetCellMatchLike =>
  match as unknown as SheetCellMatchLike

export function currentMatchAddress(match: Nullable<IFindMatch>): string {
  const range = match && asCellMatch(match).range?.range
  return range ? formatAddress(range.startRow, range.startColumn) : ''
}

function cellContent(workbook: Workbook, sheetId: string, row: number, column: number): string {
  const worksheet = workbook.getSheetBySheetId(sheetId)
  const cell = worksheet?.getCellRaw(row, column)
  if (!cell) return ''
  const value = scalarToText(cell.v ?? null)
  return value ?? cell.f ?? ''
}

export function buildFindAllRows(
  matches: readonly IFindMatch[],
  workbook: Workbook,
  limit: number,
): { rows: FindAllRow[]; total: number } {
  const unitId = workbook.getUnitId()
  const rows: FindAllRow[] = []
  let total = 0
  for (const match of matches) {
    const cell = asCellMatch(match)
    const subUnitId = cell.range?.subUnitId
    const range = cell.range?.range
    if (cell.unitId !== unitId || !subUnitId || !range) continue
    total += 1
    if (rows.length >= limit) continue
    const sheetName = workbook.getSheetBySheetId(subUnitId)?.getName() ?? ''
    rows.push({
      sheetId: subUnitId,
      sheetName,
      address: formatAddress(range.startRow, range.startColumn),
      content:
        cell.matchedText ?? cellContent(workbook, subUnitId, range.startRow, range.startColumn),
      bounds: {
        startRow: range.startRow,
        startColumn: range.startColumn,
        endRow: range.endRow,
        endColumn: range.endColumn,
      },
    })
  }
  return { rows, total }
}

export const FIND_HISTORY_KEY = 'neuprose.sheets.findHistory'
export const REPLACE_HISTORY_KEY = 'neuprose.sheets.replaceHistory'
export const HISTORY_LIMIT = 10

type StorageLike = Pick<Storage, 'getItem' | 'setItem'>

export function loadHistory(storage: StorageLike | undefined, key: string): string[] {
  try {
    const raw = storage?.getItem(key)
    if (!raw) return []
    const parsed: unknown = JSON.parse(raw)
    if (!Array.isArray(parsed)) return []
    return parsed
      .filter((entry): entry is string => typeof entry === 'string')
      .slice(0, HISTORY_LIMIT)
  } catch {
    return []
  }
}

export function pushHistory(
  storage: StorageLike | undefined,
  key: string,
  value: string,
): string[] {
  const trimmed = value.trim()
  const current = loadHistory(storage, key)
  if (trimmed === '') return current
  const next = [trimmed, ...current.filter((entry) => entry !== trimmed)].slice(0, HISTORY_LIMIT)
  try {
    storage?.setItem(key, JSON.stringify(next))
  } catch {

  }
  return next
}
