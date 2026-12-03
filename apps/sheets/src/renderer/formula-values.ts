import type { CellState } from '@neuprose/xlsx-gateway/domain/workbook.types'
import { EXCEL_ERROR_LITERALS, modelCellValue } from './univer-sync'

export interface FormulaTarget {
  readonly sheetId: string
  readonly address: string
}

export interface FormulaValue {
  readonly sheetId: string
  readonly address: string
  readonly value: unknown
  readonly formula?: string
}

export function formulaTargetsFromOps(ops: readonly unknown[]): FormulaTarget[] {
  const targets: FormulaTarget[] = []
  const seen = new Set<string>()
  for (const raw of ops) {
    if (!raw || typeof raw !== 'object') continue
    const op = raw as { op?: unknown; sheetId?: unknown; address?: unknown; formula?: unknown }
    if (op.op !== 'set_formula') continue
    if (typeof op.sheetId !== 'string' || typeof op.address !== 'string') continue
    if (typeof op.formula !== 'string' || !op.formula.startsWith('=')) continue
    const key = `${op.sheetId}!${op.address}`
    if (seen.has(key)) continue
    seen.add(key)
    targets.push({ sheetId: op.sheetId, address: op.address })
  }
  return targets
}

const VALUE_TIMEOUT_MS = 4_000
const VALUE_POLL_MS = 25

export async function awaitFormulaValues(
  targets: readonly FormulaTarget[],
  read: (addresses: readonly string[], sheetId: string) => Record<string, CellState>,
): Promise<FormulaValue[]> {
  if (targets.length === 0) return []
  const bySheet = new Map<string, string[]>()
  for (const t of targets) {
    const list = bySheet.get(t.sheetId)
    if (list) list.push(t.address)
    else bySheet.set(t.sheetId, [t.address])
  }

  const resolved = new Map<string, FormulaValue>()
  const deadline = Date.now() + VALUE_TIMEOUT_MS
  for (;;) {
    for (const [sheetId, addresses] of bySheet) {
      let cells: Record<string, CellState>
      try {
        cells = read(addresses, sheetId)
      } catch {

        continue
      }
      for (const address of addresses) {
        const key = `${sheetId}!${address}`
        if (resolved.has(key)) continue
        const cell = cells[address]

        if (!cell || cell.value === null) continue
        const value = modelCellValue(cell)
        if (value === null) continue
        resolved.set(key, {
          sheetId,
          address,
          value,
          ...(cell.formula === undefined ? {} : { formula: cell.formula }),
        })
      }
    }
    if (resolved.size === targets.length || Date.now() >= deadline) break
    await new Promise((resolve) => setTimeout(resolve, VALUE_POLL_MS))
  }
  return [...resolved.values()]
}

export interface VerifiedFormulaValue {
  readonly formula: string
}

const verified = new Map<string, VerifiedFormulaValue>()

export function clearVerifiedFormulaValues(): void {
  verified.clear()
}

export function rememberFormulaValue(
  sheetId: string,
  address: string,
  entry: VerifiedFormulaValue,
): void {
  verified.set(`${sheetId}!${address}`, entry)
}

export interface CachedFormulaValue {
  readonly sheetId: string
  readonly row: number
  readonly column: number
  readonly value: string | number | boolean | { error: string } | null
}

export function verifiedFormulaValues(
  read: (addresses: string[], sheetId: string) => Record<string, CellState>,
): CachedFormulaValue[] {
  if (verified.size === 0) return []
  const bySheet = new Map<string, Map<string, VerifiedFormulaValue>>()
  for (const [key, entry] of verified) {
    const at = key.lastIndexOf('!')
    if (at <= 0) continue
    const sheetId = key.slice(0, at)
    const cells = bySheet.get(sheetId) ?? new Map<string, VerifiedFormulaValue>()
    cells.set(key.slice(at + 1), entry)
    bySheet.set(sheetId, cells)
  }
  const out: CachedFormulaValue[] = []
  for (const [sheetId, entries] of bySheet) {
    let cells: Record<string, CellState>
    try {
      cells = read([...entries.keys()], sheetId)
    } catch {
      continue
    }
    for (const [address, entry] of entries) {
      const parsed = parseAddressParts(address)
      const cell = cells[address]
      if (!parsed || !cell || cell.formula !== entry.formula) continue

      const live = modelCellValue(cell)

      if (live === null || live === '#ERROR!') continue
      out.push({
        sheetId,
        row: parsed.row,
        column: parsed.column,
        value: isErrorResult(live) ? { error: live } : live,
      })
    }
  }
  return out
}

export function parseAddressParts(address: string): { row: number; column: number } | null {
  const match = /^([A-Z]+)(\d+)$/.exec(address.toUpperCase())
  if (!match) return null
  const letters = match[1]!
  const digits = match[2]!
  let column = 0
  for (const ch of letters) column = column * 26 + (ch.charCodeAt(0) - 64)
  return { row: Number(digits) - 1, column: column - 1 }
}

export function isErrorResult(value: unknown): value is string {
  return typeof value === 'string' && EXCEL_ERROR_LITERALS.has(value)
}
