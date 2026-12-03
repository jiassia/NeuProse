import {
  buildRedactionIndex,
  NO_REDACTIONS,
  type RedactionIndex,
  type SheetRefLike,
  type CellMark,
} from './redact'
import type { WorkbookRedactionsResult } from '../../shared/desktop-api'
import type { TFunc } from '../i18n/locale'

export const UNKNOWN_REDACTION_LABEL = 'private'

const WHOLE_SHEET_MARK: CellMark = {
  startRow: 0,
  endRow: Number.MAX_SAFE_INTEGER,
  startColumn: 0,
  endColumn: Number.MAX_SAFE_INTEGER,
  label: UNKNOWN_REDACTION_LABEL,
}

export const WITHHELD_UNKNOWN: RedactionIndex = {
  isEmpty: false,
  sheetIds: [],
  labelAt: () => UNKNOWN_REDACTION_LABEL,
  labelsFor: () => [UNKNOWN_REDACTION_LABEL],
  marksFor: () => [WHOLE_SHEET_MARK],
}

export interface RedactionSession {
  readonly index: RedactionIndex

  readonly error: string | null

  readonly notice: string | null
}

export function redactionSessionFor(
  result: WorkbookRedactionsResult,
  sheets: readonly SheetRefLike[],
  t: TFunc,
): RedactionSession {
  if (result.status === 'unreadable') {
    return { index: WITHHELD_UNKNOWN, error: result.error, notice: null }
  }
  if (result.status === 'absent') return { index: NO_REDACTIONS, error: null, notice: null }
  return {
    index: buildRedactionIndex(result.states, sheets),
    error: null,
    notice: result.source === 'mirror' ? t('redactRecoveredFromNames') : null,
  }
}
