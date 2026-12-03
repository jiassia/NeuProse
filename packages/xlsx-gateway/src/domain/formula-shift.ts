import { MAX_GRID_COLUMNS, MAX_GRID_ROWS } from '../shared/grid-bounds'
import { columnIndex, columnLabel } from './cell-address'
import type { StructuralOperation } from './workbook-dsl'

export interface ShiftSpec {
  readonly axis: 'row' | 'column'

  readonly start: number

  readonly delta: number
}

export function shiftSpecForOp(op: StructuralOperation): ShiftSpec | null {
  switch (op.op) {
    case 'insert_rows':
      return { axis: 'row', start: op.row - 1, delta: op.count }
    case 'delete_rows':
      return { axis: 'row', start: op.row - 1, delta: -op.count }
    case 'insert_cols':
      return { axis: 'column', start: columnIndex(op.column), delta: op.count }
    case 'delete_cols':
      return { axis: 'column', start: columnIndex(op.column), delta: -op.count }
    case 'add_sheet':
    case 'delete_sheet':
    case 'duplicate_sheet':
    case 'set_sheet_hidden':
    case 'move_sheet':
      return null
  }
}

export function shiftIndex(index: number, spec: ShiftSpec): number | null {
  if (index < spec.start) return index
  if (spec.delta > 0) return index + spec.delta
  if (index < spec.start - spec.delta) return null
  return index + spec.delta
}

interface RefPart {
  readonly colAbs: string
  readonly col: number
  readonly rowAbs: string
  readonly row: number
}

function formatRef(part: RefPart): string {
  return `${part.colAbs}${columnLabel(part.col)}${part.rowAbs}${part.row + 1}`
}

function shiftRefPart(part: RefPart, spec: ShiftSpec): RefPart | null | undefined {
  const value = spec.axis === 'row' ? part.row : part.col
  const shifted = shiftIndex(value, spec)
  if (shifted === null) return null
  if (shifted >= (spec.axis === 'row' ? MAX_GRID_ROWS : MAX_GRID_COLUMNS)) return undefined
  return spec.axis === 'row' ? { ...part, row: shifted } : { ...part, col: shifted }
}

function clampRefPart(part: RefPart, spec: ShiftSpec, side: 'start' | 'end'): RefPart {
  const clamped = side === 'start' ? spec.start : spec.start - 1
  return spec.axis === 'row' ? { ...part, row: clamped } : { ...part, col: clamped }
}

const REF_RE =
  /(?<![A-Za-z0-9_.$!])(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.]+))!)?(\$?)([A-Z]{1,3})(\$?)([0-9]{1,7})(?::(\$?)([A-Z]{1,3})(\$?)([0-9]{1,7}))?(?![A-Za-z0-9(])/gi

const REWRITE_SKIP_RE = /((?:"(?:[^"]|"")*")|(?:(?<=[A-Za-z0-9_.])\[(?:[^\][]|\[[^\][]*\])*\]))/

function decodeQuotedSheetName(quoted: string): string {
  return quoted.replaceAll("''", "'")
}

export interface FormulaShiftResult {
  readonly formula: string
  readonly changed: boolean
  readonly hasRefError: boolean
}

/**
 * @param formulaSheetMatchesOp true when the cell holding this formula lives
 *        on the sheet the structural op targets (bare refs are rewritten)
 * @param opSheetName name of the op's target sheet (matches explicit prefixes)
 */
function offsetRefPart(part: RefPart, rowDelta: number, columnDelta: number): RefPart | null {
  const row = part.rowAbs === '$' ? part.row : part.row + rowDelta
  const col = part.colAbs === '$' ? part.col : part.col + columnDelta
  if (row < 0 || row >= MAX_GRID_ROWS || col < 0 || col >= MAX_GRID_COLUMNS) return null
  return { ...part, row, col }
}

const COLUMN_SPAN_RE =
  /(?<![A-Za-z0-9_.$!:])(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.]+))!)?(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})(?![A-Za-z0-9($!:])/gi

function sheetPrefixApplies(
  quoted: string | undefined,
  bare: string | undefined,
  formulaSheetMatchesOp: boolean,
  opSheetName: string,
): boolean {
  if (quoted === undefined && bare === undefined) return formulaSheetMatchesOp
  const prefixSheet = quoted !== undefined ? decodeQuotedSheetName(quoted) : bare
  if (prefixSheet === undefined) return false
  return prefixSheet.toLowerCase() === opSheetName.toLowerCase()
}

const ROW_SPAN_RE =
  /(?<![A-Za-z0-9_.$!:])(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.]+))!)?(\$?)([0-9]{1,7}):(\$?)([0-9]{1,7})(?![A-Za-z0-9($!:])/g

export function offsetFormulaRefs(formula: string, rowDelta: number, columnDelta: number): string {
  if (rowDelta === 0 && columnDelta === 0) return formula
  const segments = formula.split(REWRITE_SKIP_RE)
  const rewritten = segments.map((segment, index) => {
    if (index % 2 === 1) return segment
    let out = segment.replace(
      REF_RE,
      (match, quoted, bare, aAbsC, aCol, aAbsR, aRow, bAbsC, bCol, bAbsR, bRow) => {
        const prefix = quoted !== undefined ? `'${quoted}'!` : bare !== undefined ? `${bare}!` : ''
        const first = offsetRefPart(
          {
            colAbs: aAbsC as string,
            col: columnIndex(aCol as string),
            rowAbs: aAbsR as string,
            row: Number(aRow) - 1,
          },
          rowDelta,
          columnDelta,
        )
        if (bCol === undefined) {
          return first ? `${prefix}${formatRef(first)}` : `${prefix}#REF!`
        }
        const second = offsetRefPart(
          {
            colAbs: bAbsC as string,
            col: columnIndex(bCol as string),
            rowAbs: bAbsR as string,
            row: Number(bRow) - 1,
          },
          rowDelta,
          columnDelta,
        )
        if (!first || !second) return `${prefix}#REF!`
        return `${prefix}${formatRef(first)}:${formatRef(second)}`
      },
    )
    if (columnDelta !== 0) {
      out = out.replace(COLUMN_SPAN_RE, (match, quoted, bare, aAbs, aCol, bAbs, bCol) => {
        const prefix = quoted !== undefined ? `'${quoted}'!` : bare !== undefined ? `${bare}!` : ''

        const shift = (abs: string, letters: string): string | null => {
          if (abs === '$') return `$${letters.toUpperCase()}`
          const shifted = columnIndex(letters) + columnDelta
          return shifted < 0 || shifted >= MAX_GRID_COLUMNS ? null : columnLabel(shifted)
        }
        const first = shift(aAbs as string, aCol as string)
        const second = shift(bAbs as string, bCol as string)
        if (first === null || second === null) return `${prefix}#REF!`
        return `${prefix}${first}:${second}`
      })
    }

    if (rowDelta !== 0) {
      out = out.replace(ROW_SPAN_RE, (match, quoted, bare, aAbs, aRow, bAbs, bRow) => {
        const prefix = quoted !== undefined ? `'${quoted}'!` : bare !== undefined ? `${bare}!` : ''

        const shift = (abs: string, digits: string): string | null => {
          if (abs === '$') return `$${digits}`
          const shifted = Number(digits) - 1 + rowDelta
          return shifted < 0 || shifted >= MAX_GRID_ROWS ? null : String(shifted + 1)
        }
        const first = shift(aAbs as string, aRow as string)
        const second = shift(bAbs as string, bRow as string)
        if (first === null || second === null) return `${prefix}#REF!`
        return `${prefix}${first}:${second}`
      })
    }
    return out
  })
  return rewritten.join('')
}

export function shiftFormulaRefs(
  formula: string,
  op: StructuralOperation,
  formulaSheetMatchesOp: boolean,
  opSheetName: string,
): FormulaShiftResult {
  const spec = shiftSpecForOp(op)
  if (!spec) return { formula, changed: false, hasRefError: false }

  let changed = false
  let hasRefError = false

  const segments = formula.split(REWRITE_SKIP_RE)
  const rewritten = segments.map((segment, index) => {
    if (index % 2 === 1) return segment
    let out = segment.replace(
      REF_RE,
      (match, quoted, bare, aAbsC, aCol, aAbsR, aRow, bAbsC, bCol, bAbsR, bRow) => {
        const applies = sheetPrefixApplies(
          quoted as string | undefined,
          bare as string | undefined,
          formulaSheetMatchesOp,
          opSheetName,
        )
        if (!applies) return match

        const prefix =
          quoted === undefined && bare === undefined
            ? ''
            : `${quoted !== undefined ? `'${quoted}'` : bare}!`
        const first: RefPart = {
          colAbs: aAbsC as string,
          col: columnIndex(aCol as string),
          rowAbs: aAbsR as string,
          row: Number(aRow) - 1,
        }
        if (bCol === undefined) {
          const shifted = shiftRefPart(first, spec)
          if (!shifted) {
            changed = true
            hasRefError = true
            return `${prefix}#REF!`
          }
          const next = `${prefix}${formatRef(shifted)}`
          if (next !== match) changed = true
          return next
        }

        const second: RefPart = {
          colAbs: bAbsC as string,
          col: columnIndex(bCol as string),
          rowAbs: bAbsR as string,
          row: Number(bRow) - 1,
        }
        let shiftedFirst = shiftRefPart(first, spec)
        let shiftedSecond = shiftRefPart(second, spec)
        if (shiftedFirst === undefined || shiftedSecond === undefined) {
          changed = true
          hasRefError = true
          return `${prefix}#REF!`
        }
        if (!shiftedFirst && !shiftedSecond) {
          changed = true
          hasRefError = true
          return `${prefix}#REF!`
        }
        if (!shiftedFirst) shiftedFirst = clampRefPart(first, spec, 'start')
        if (!shiftedSecond) shiftedSecond = clampRefPart(second, spec, 'end')
        const next = `${prefix}${formatRef(shiftedFirst)}:${formatRef(shiftedSecond)}`
        if (next !== match) changed = true
        return next
      },
    )

    if (spec.axis === 'column') {
      out = out.replace(COLUMN_SPAN_RE, (match, quoted, bare, aAbs, aCol, bAbs, bCol) => {
        const applies = sheetPrefixApplies(
          quoted as string | undefined,
          bare as string | undefined,
          formulaSheetMatchesOp,
          opSheetName,
        )
        if (!applies) return match
        const prefix =
          quoted === undefined && bare === undefined
            ? ''
            : `${quoted !== undefined ? `'${quoted}'` : bare}!`
        const part = (abs: string, letters: string): RefPart => ({
          colAbs: abs,
          col: columnIndex(letters),
          rowAbs: '',
          row: 0,
        })
        const formatCol = (p: RefPart): string => `${p.colAbs}${columnLabel(p.col)}`
        let shiftedFirst = shiftRefPart(part(aAbs as string, aCol as string), spec)
        let shiftedSecond = shiftRefPart(part(bAbs as string, bCol as string), spec)
        if (shiftedFirst === undefined || shiftedSecond === undefined) {
          changed = true
          hasRefError = true
          return `${prefix}#REF!`
        }
        if (!shiftedFirst && !shiftedSecond) {
          changed = true
          hasRefError = true
          return `${prefix}#REF!`
        }
        if (!shiftedFirst)
          shiftedFirst = clampRefPart(part(aAbs as string, aCol as string), spec, 'start')
        if (!shiftedSecond)
          shiftedSecond = clampRefPart(part(bAbs as string, bCol as string), spec, 'end')
        const next = `${prefix}${formatCol(shiftedFirst)}:${formatCol(shiftedSecond)}`
        if (next !== match) changed = true
        return next
      })
    }

    if (spec.axis === 'row') {
      out = out.replace(ROW_SPAN_RE, (match, quoted, bare, aAbs, aRow, bAbs, bRow) => {
        const applies = sheetPrefixApplies(
          quoted as string | undefined,
          bare as string | undefined,
          formulaSheetMatchesOp,
          opSheetName,
        )
        if (!applies) return match
        const prefix =
          quoted === undefined && bare === undefined
            ? ''
            : `${quoted !== undefined ? `'${quoted}'` : bare}!`
        const part = (abs: string, rowText: string): RefPart => ({
          colAbs: '',
          col: 0,
          rowAbs: abs,
          row: Number(rowText) - 1,
        })
        const formatRow = (p: RefPart): string => `${p.rowAbs}${p.row + 1}`
        let shiftedFirst = shiftRefPart(part(aAbs as string, aRow as string), spec)
        let shiftedSecond = shiftRefPart(part(bAbs as string, bRow as string), spec)
        if (shiftedFirst === undefined || shiftedSecond === undefined) {
          changed = true
          hasRefError = true
          return `${prefix}#REF!`
        }
        if (!shiftedFirst && !shiftedSecond) {
          changed = true
          hasRefError = true
          return `${prefix}#REF!`
        }
        if (!shiftedFirst)
          shiftedFirst = clampRefPart(part(aAbs as string, aRow as string), spec, 'start')
        if (!shiftedSecond)
          shiftedSecond = clampRefPart(part(bAbs as string, bRow as string), spec, 'end')
        const next = `${prefix}${formatRow(shiftedFirst)}:${formatRow(shiftedSecond)}`
        if (next !== match) changed = true
        return next
      })
    }
    return out
  })

  return { formula: rewritten.join(''), changed, hasRefError }
}
