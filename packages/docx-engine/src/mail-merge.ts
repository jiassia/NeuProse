import type { Block, Run } from './types'

export type MergeRecord = Record<string, string>

export interface MergeData {

  readonly fields: readonly string[]
  readonly records: readonly MergeRecord[]
}

const PLACEHOLDER = /«([^»]*)»/g

export function splitInstruction(instr: string): [keyword: string, rest: string] {
  const trimmed = instr.trim()
  const space = trimmed.search(/\s/)
  return space === -1
    ? [trimmed.toUpperCase(), '']
    : [trimmed.slice(0, space).toUpperCase(), trimmed.slice(space + 1).trim()]
}

export function mergeFieldName(instr: string): string | null {
  const [keyword, rest] = splitInstruction(instr)
  if (keyword !== 'MERGEFIELD' || !rest) return null
  const quoted = /^"([^"]*)"/.exec(rest)
  return quoted ? quoted[1]! : (rest.split(/\s/)[0] ?? null)
}

export function placeholderText(name: string): string {
  return `«${name}»`
}

export function mergeFieldInstruction(name: string): string {
  return `MERGEFIELD "${name.replace(/"/g, '')}" \\* MERGEFORMAT`
}

const ILLEGAL_FILE_NAME_CHARS = /[\\/:*?"<>|]/g

export function mergeOutputFileName(
  pattern: string,
  record: MergeRecord,
  fields: readonly string[],
): string {
  const trimmed = pattern.trim()
  const source = trimmed === '' ? (fields[0] ?? '') : trimmed

  const literal = fields.includes(source) ? valueOf(record, source) : source
  const filled = literal.replace(/\{([^{}]*)\}/g, (_match, name: string) =>
    valueOf(record, name.trim()),
  )
  const cleaned = filled
    .replace(ILLEGAL_FILE_NAME_CHARS, '_')

    .replace(/\p{Cc}/gu, '')
    .replace(/\s+/g, ' ')
    .trim()

    .replace(/^\.+/, '')
    .trim()
  if (cleaned === '') return 'document'
  return cleaned.slice(0, 120)
}

export interface MergeFieldSwitches {

  before: string

  after: string

  caseFormat: string | null
}

export function mergeFieldSwitches(instr: string): MergeFieldSwitches {
  const out: MergeFieldSwitches = { before: '', after: '', caseFormat: null }
  const re = /\\([bf*])\s+(?:"([^"]*)"|(\S+))/g
  for (const m of instr.matchAll(re)) {
    const arg = m[2] ?? m[3] ?? ''
    if (m[1] === 'b') out.before = arg
    else if (m[1] === 'f') out.after = arg
    else if (!/^MERGEFORMAT$/i.test(arg) && !/^CHARFORMAT$/i.test(arg)) out.caseFormat = arg
  }
  return out
}

function applyCaseFormat(value: string, format: string | null): string {
  switch (format?.toLowerCase()) {
    case 'upper':
      return value.toUpperCase()
    case 'lower':
      return value.toLowerCase()
    case 'firstcap':
      return value.charAt(0).toUpperCase() + value.slice(1).toLowerCase()
    case 'caps':
      return value
        .toLowerCase()
        .replace(/(^|[\s-])(\p{L})/gu, (_, sep, ch) => sep + ch.toUpperCase())
    default:
      return value
  }
}

export function mergeFieldText(instr: string, record: MergeRecord): string {
  const name = mergeFieldName(instr)
  if (!name) return ''
  const value = applyCaseFormat(valueOf(record, name), mergeFieldSwitches(instr).caseFormat)
  if (value === '') return ''
  const { before, after } = mergeFieldSwitches(instr)
  return before + value + after
}

function recordAt(data: MergeData, index: number): MergeRecord {
  return data.records[Math.max(index, 0)] ?? {}
}

export function valueOf(record: MergeRecord, name: string): string {
  return record[name] ?? ''
}

function isTruthyOperand(text: string, record: MergeRecord): boolean {
  const value = resolveOperand(text, record)
  return value !== '' && value !== '0'
}

export function compareOperands(
  left: string,
  op: string,
  right: string,
  record: MergeRecord,
): boolean {
  const a = resolveOperand(left, record)
  const b = resolveOperand(right, record)

  const na = numeric(a)
  const nb = numeric(b)
  if (na !== null && nb !== null) return compareValues(na, nb, op)
  return compareValues(a, b, op)
}

function numeric(text: string): number | null {
  const t = text.trim()
  if (t === '' || !/^[-+]?(\d+\.?\d*|\.\d+)$/.test(t)) return null
  return Number(t)
}

function compareValues<T extends string | number>(a: T, b: T, op: string): boolean {
  switch (op) {
    case '=':
    case '<>':
      return (a === b) === (op === '=')
    case '<':
      return a < b
    case '<=':
      return a <= b
    case '>':
      return a > b
    case '>=':
      return a >= b
    default:
      return false
  }
}

function resolveOperand(token: string, record: MergeRecord): string {
  const trimmed = token.trim()
  const quoted = /^"(.*)"$/s.exec(trimmed)
  if (quoted) return quoted[1] ?? ''
  const guillemet = /^«([^»]*)»$/.exec(trimmed)
  if (guillemet) return valueOf(record, guillemet[1] ?? '')
  const instruction = /^MERGEFIELD\s+(?:"([^"]*)"|(\S+))/i.exec(trimmed)
  if (instruction) return valueOf(record, instruction[1] ?? instruction[2] ?? '')
  return trimmed
}

function parseComparison(
  instr: string,
): { left: string; op: string; right: string; rest: string } | null {
  const m = /^(.+?)\s*(<>|=|<=|>=|<|>)\s*("(?:[^"]*)"|\S+)(?:\s+([\s\S]*))?$/.exec(instr.trim())
  return m ? { left: m[1]!, op: m[2]!, right: m[3]!, rest: m[4] ?? '' } : null
}

export function conditionHolds(instr: string, record: MergeRecord): boolean {
  const [, rest] = splitInstruction(instr)
  const cmp = parseComparison(rest)
  if (!cmp) {

    return isTruthyOperand(tokenizeOperands(rest)[0] ?? '', record)
  }
  return compareOperands(cmp.left, cmp.op, cmp.right, record)
}

export function ifBranch(instr: string, record: MergeRecord): string {
  const [, rest] = splitInstruction(instr)
  const branches = branchesAfterCondition(rest)
  const chosen = conditionHolds(instr, record) ? (branches[0] ?? '') : (branches[1] ?? '')
  return chosen.replace(/^"(.*)"$/s, '$1').replace(PLACEHOLDER, (_, name) => valueOf(record, name))
}

function branchesAfterCondition(rest: string): string[] {

  const cmp = parseComparison(rest)
  const operands = tokenizeOperands(cmp ? cmp.rest : rest)
  return cmp ? operands : operands.slice(1)
}

function tokenizeOperands(rest: string): string[] {
  const out: string[] = []
  let current = ''
  let quoted = false
  for (let i = 0; i < rest.length; i += 1) {
    const ch = rest[i]!
    if (ch === '"') {
      quoted = !quoted
      current += ch
      continue
    }
    if (!quoted && /\s/.test(ch)) {
      if (current) out.push(current)
      current = ''
      continue
    }
    current += ch
  }
  if (current) out.push(current)
  return out
}

export type ControlEffect =
  | { readonly kind: 'next' }
  | { readonly kind: 'skip' }
  | { readonly kind: 'skipNoop' }
  | { readonly kind: 'if'; readonly text: string }

export function controlEffect(instr: string, record: MergeRecord): ControlEffect | null {
  const [keyword] = splitInstruction(instr)
  if (keyword === 'NEXT') return { kind: 'next' }
  if (keyword === 'SKIPIF')
    return conditionHolds(instr, record) ? { kind: 'skip' } : { kind: 'skipNoop' }
  if (keyword === 'IF') return { kind: 'if', text: ifBranch(instr, record) }
  return null
}

function mergeRun(
  run: Run,
  record: MergeRecord,
): { run: Run; effect: ControlEffect | null; untouched: boolean } {
  const instr = run.instrField
  if (!instr) return { run, effect: null, untouched: false }
  const [keyword] = splitInstruction(instr)

  const { instrField: _dropped, fldDirty: _dirty, ...rest } = run
  if (keyword === 'MERGEFIELD') {
    return {
      run: { ...rest, text: mergeFieldText(instr, record) },
      effect: null,
      untouched: false,
    }
  }
  const effect = controlEffect(instr, record)

  if (!effect) return { run, effect: null, untouched: true }
  return {
    run: { ...rest, text: effect.kind === 'if' ? effect.text : '' },
    effect,
    untouched: false,
  }
}

export interface MergeCursorState {

  index: number

  next: boolean

  skipped: boolean
}

function consumedByControlField(runs: readonly Run[] | undefined): boolean {
  if (!runs || runs.length === 0) return false
  return runs.every((run) => {
    if (!run.instrField) return false
    const [keyword] = splitInstruction(run.instrField)
    return keyword === 'NEXT' || keyword === 'SKIPIF'
  })
}

function mergeRuns(
  runs: readonly Run[] | undefined,
  data: MergeData,
  cursor: MergeCursorState,
): Run[] {
  if (!runs || runs.length === 0) return []
  const out: Run[] = []
  for (const run of runs) {

    if (!run.instrField) {
      out.push(run)
      continue
    }
    const record = recordAt(data, cursor.index)
    const { run: merged, effect, untouched } = mergeRun(run, record)

    if (untouched) {
      out.push(run)
      continue
    }
    if (effect === null) {

      out.push(merged)
      continue
    }
    if (effect.kind === 'next') {
      cursor.next = true
      cursor.index += 1
      continue
    }
    if (effect.kind === 'skip') {
      cursor.skipped = true
      continue
    }

    if (effect.kind === 'skipNoop') continue

    if (effect.text) out.push(merged)
  }
  return out
}

export function mergeRecords(
  blocks: readonly Block[],
  data: MergeData,
  startIndex = 0,
): { blocks: Block[]; cursor: MergeCursorState } {
  const cursor: MergeCursorState = { index: startIndex, next: false, skipped: false }

  const walk = (list: readonly Block[]): Block[] => {
    const out: Block[] = []
    for (const block of list) {
      const controlOnly = consumedByControlField(block.runs)
      const runs = mergeRuns(block.runs, data, cursor)
      if (controlOnly) continue
      const copy: Block = { ...block, runs }

      if (block.table) copy.table = mergeTable(block.table, data, cursor)
      out.push(copy)
    }
    return out
  }
  return { blocks: walk(blocks), cursor }
}

function mergeTable(
  table: NonNullable<Block['table']>,
  data: MergeData,
  cursor: MergeCursorState,
): NonNullable<Block['table']> {
  return {
    ...table,

    rows: table.rows.map((row) =>
      row.map((cell) => {
        const next = { ...cell }
        if (cell.richParas) {
          next.richParas = cell.richParas.map((para) => ({
            ...para,
            runs: mergeRuns(para.runs, data, cursor),
          }))
          next.paras = next.richParas.map((para) => (para.runs ?? []).map((r) => r.text).join(''))
        }

        return next
      }),
    ),
  }
}

export function mergeBlockTree(blocks: readonly Block[], data: MergeData): Block[][] {
  const out: Block[][] = []
  let index = 0
  for (let round = 0; index < data.records.length && round <= data.records.length; round += 1) {
    const { blocks: merged, cursor } = mergeRecords(blocks, data, index)
    if (!cursor.skipped) out.push(merged)

    index = cursor.index + 1
  }
  return out
}

export function mergeDataFromRows(rows: readonly (readonly string[])[]): MergeData {
  if (rows.length === 0) return { fields: [], records: [] }
  const header = (rows[0] ?? []).map((h) => h.trim())
  const records = rows.slice(1).map((row) => {
    const record: MergeRecord = {}
    header.forEach((name, i) => {
      record[name] = row[i] ?? ''
    })
    return record
  })
  return { fields: header, records }
}
