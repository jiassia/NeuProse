export interface SheetRef {
  readonly id: string
  readonly name: string
}

const NAME_TO_ID_FIELDS: ReadonlyArray<readonly [name: string, id: string]> = [
  ['sheet', 'sheetId'],
  ['sourceSheet', 'sourceSheetId'],
  ['targetSheet', 'targetSheetId'],
]

const NAME_FIELDS = NAME_TO_ID_FIELDS.map(([name]) => name)
const ID_FIELDS = NAME_TO_ID_FIELDS.map(([, id]) => id)

export type SheetRefRewrite =
  { readonly ok: true; readonly ops: unknown[] } | { readonly ok: false; readonly error: string }

export function normalizeSheetRefs(
  ops: readonly unknown[],
  sheets: readonly SheetRef[],
): SheetRefRewrite {
  if (!ops.some((op) => namesASheet(op))) return { ok: true, ops: [...ops] }
  const byName = new Map<string, string>()
  const byId = new Set<string>()
  for (const sheet of sheets) {

    const key = sheet.name.trim().toLowerCase()
    if (!byName.has(key)) byName.set(key, sheet.id)
    byId.add(sheet.id)
  }
  const known = sheets.length === 0 ? 'none' : sheets.map((sheet) => sheet.name).join(', ')
  const resolved: unknown[] = []
  for (let index = 0; index < ops.length; index += 1) {
    const rewritten = rewriteOne(ops[index], byName, byId, known)
    if (!rewritten.ok) return { ok: false, error: `op #${index} ${rewritten.error}` }
    resolved.push(rewritten.value)
  }
  return { ok: true, ops: resolved }
}

function namesASheet(value: unknown): boolean {
  if (Array.isArray(value)) return value.some(namesASheet)
  if (typeof value !== 'object' || value === null) return false
  const record = value as Record<string, unknown>

  if (NAME_FIELDS.some((field) => typeof record[field] === 'string')) return true
  return Object.values(record).some(namesASheet)
}

type RewriteStep =
  { readonly ok: true; readonly value: unknown } | { readonly ok: false; readonly error: string }

function rewriteOne(
  value: unknown,
  byName: ReadonlyMap<string, string>,
  byId: ReadonlySet<string>,
  known: string,
): RewriteStep {
  if (Array.isArray(value)) {
    const items: unknown[] = []
    for (const item of value) {
      const step = rewriteOne(item, byName, byId, known)
      if (!step.ok) return step
      items.push(step.value)
    }
    return { ok: true, value: items }
  }
  if (typeof value !== 'object' || value === null) return { ok: true, value }
  const record = { ...(value as Record<string, unknown>) }
  for (const [nameField, idField] of NAME_TO_ID_FIELDS) {
    const given = record[nameField]
    if (typeof given !== 'string') continue

    if (given.trim() === '') {
      delete record[nameField]
      continue
    }
    delete record[nameField]

    if (byId.has(given)) {
      record[idField] ??= given
      continue
    }
    const id = byName.get(given.trim().toLowerCase())
    if (id === undefined) {
      return {
        ok: false,
        error: `addresses worksheet "${given}", which is not in this workbook (sheets: ${known}); call read_sheet for the current sheets`,
      }
    }

    record[idField] ??= id
  }
  for (const [key, nested] of Object.entries(record)) {
    if (key === 'op') continue
    const step = rewriteOne(nested, byName, byId, known)
    if (!step.ok) return step
    record[key] = step.value
  }
  return { ok: true, value: record }
}

export function primarySheetId(ops: readonly unknown[]): string | undefined {
  for (const op of ops) {
    const found = findSheetId(op)
    if (found !== undefined) return found
  }
  return undefined
}

function findSheetId(value: unknown): string | undefined {
  if (Array.isArray(value)) {
    for (const item of value) {
      const found = findSheetId(item)
      if (found !== undefined) return found
    }
    return undefined
  }
  if (typeof value !== 'object' || value === null) return undefined
  const record = value as Record<string, unknown>
  for (const idField of ID_FIELDS) {
    const id = record[idField]
    if (typeof id === 'string' && id !== '') return id
  }
  for (const [key, nested] of Object.entries(record)) {
    if (key === 'op') continue
    const found = findSheetId(nested)
    if (found !== undefined) return found
  }
  return undefined
}

export function primaryCellOf(ops: readonly unknown[]): string | undefined {
  for (const op of ops) {
    if (typeof op !== 'object' || op === null) continue
    const record = op as Record<string, unknown>
    if (!addressesAnySheet(record)) continue
    for (const key of ['address', 'range', 'target', 'source']) {
      const value = record[key]
      if (typeof value !== 'string' || value.trim() === '') continue
      const start = primaryCellStart(value)
      if (start !== undefined) return start
    }
  }
  return undefined
}

function addressesAnySheet(record: Record<string, unknown>): boolean {
  for (const field of [
    'sheet',
    'sheetId',
    'sourceSheet',
    'sourceSheetId',
    'targetSheet',
    'targetSheetId',
  ]) {
    const value = record[field]
    if (typeof value === 'string' && value.trim() !== '') return true
  }
  return false
}

function primaryCellStart(value: string): string | undefined {
  const trimmed = value.trim()
  if (trimmed === '') return undefined
  const parts = trimmed.split(':')
  const firstRaw = parts[0]?.trim() ?? ''
  const first = firstRaw.includes('!') ? (firstRaw.split('!').pop()?.trim() ?? '') : firstRaw
  if (first === '') return undefined

  if (/^\$?[A-Za-z]+\$?\d+$/.test(first)) return first

  if (parts.length === 2) {
    const secondRaw = parts[1]?.trim() ?? ''
    const second = secondRaw.includes('!') ? (secondRaw.split('!').pop()?.trim() ?? '') : secondRaw
    const firstCol = /^\$?([A-Za-z]{1,3})$/.exec(first)?.[1]
    const secondCol = /^\$?([A-Za-z]{1,3})$/.exec(second)?.[1]
    if (firstCol && secondCol) return `${firstCol}1`
  }
  return undefined
}
