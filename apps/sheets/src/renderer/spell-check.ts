import { formatAddress } from '@neuprose/xlsx-gateway/domain/cell-address'

export interface SpellEngine {
  isWordMisspelled(word: string): boolean
  getWordSuggestions(word: string): string[]
}

export interface SpellCellRef {
  readonly sheetId: string
  readonly sheetName: string
  readonly address: string
  readonly row: number
  readonly column: number
  readonly text: string
}

export interface SpellFinding {
  readonly cell: SpellCellRef
  readonly word: string
  readonly suggestions: readonly string[]
}

export interface SpellSnapshotCell {
  readonly v?: unknown
  readonly f?: unknown
  readonly p?: unknown
}

export interface SpellSnapshotSheet {
  readonly name?: string | undefined
  readonly cellData?:
    | Readonly<
        Record<string, Readonly<Record<string, SpellSnapshotCell | null | undefined>> | undefined>
      >
    | undefined
}

export interface SpellSnapshot {
  readonly sheets: Readonly<Record<string, SpellSnapshotSheet | undefined>>
}

const HAS_LETTER = /\p{L}/u

export const MAX_CELLS_PER_RUN = 5000

export const MAX_SUGGESTIONS = 5

const MAX_WORD_CHARS = 64

function cellText(cell: SpellSnapshotCell | null | undefined): string | null {

  if (!cell || (cell.f !== undefined && cell.f !== null && cell.f !== '')) return null
  const value = cell.v
  if (typeof value !== 'string') return null
  if (value.trim().length === 0 || !HAS_LETTER.test(value)) return null
  return value
}

export function collectWorkbookTextCells(
  snapshot: SpellSnapshot,
  sheetOrder: readonly { sheetId: string; sheetName: string }[],
  isWithheld?: (sheetId: string, row: number, column: number) => boolean,
  maxCells = MAX_CELLS_PER_RUN,
): { cells: SpellCellRef[]; truncated: boolean } {
  const cells: SpellCellRef[] = []
  let truncated = false
  for (const sheet of sheetOrder) {
    const cellData = snapshot.sheets[sheet.sheetId]?.cellData
    if (!cellData) continue
    const rows = Object.keys(cellData)
      .map(Number)
      .filter((row) => Number.isInteger(row) && row >= 0)
      .sort((a, b) => a - b)
    for (const row of rows) {
      const rowCells = cellData[String(row)]
      if (!rowCells) continue
      const columns = Object.keys(rowCells)
        .map(Number)
        .filter((column) => Number.isInteger(column) && column >= 0)
        .sort((a, b) => a - b)
      for (const column of columns) {
        const text = cellText(rowCells[String(column)])
        if (text === null) continue
        if (isWithheld?.(sheet.sheetId, row, column)) continue
        if (cells.length >= maxCells) {
          truncated = true
          return { cells, truncated }
        }
        cells.push({
          sheetId: sheet.sheetId,
          sheetName: sheet.sheetName,
          address: formatAddress(row, column),
          row,
          column,
          text,
        })
      }
    }
  }
  return { cells, truncated }
}

export function tokenizeCellText(text: string): string[] {
  const seen = new Set<string>()
  const words: string[] = []
  for (const match of text.matchAll(/\p{L}[\p{L}\p{M}'’-]*/gu)) {
    const raw = match[0]
    if (raw.length < 2 || raw.length > MAX_WORD_CHARS) continue
    const key = raw.toLowerCase()
    if (seen.has(key)) continue
    seen.add(key)
    words.push(raw)
  }
  return words
}

export function isWhiteListed(
  word: string,
  learned: ReadonlySet<string>,
  ignored: ReadonlySet<string>,
): boolean {
  const key = word.toLowerCase()
  const contains = (set: ReadonlySet<string>): boolean => {
    for (const entry of set) {
      if (entry.toLowerCase() === key) return true
    }
    return false
  }
  return contains(learned) || contains(ignored)
}

export function replaceSuggestion(text: string, word: string, suggestion: string): string {
  const at = indexOfWordOf(text, word)
  if (at === -1) return text

  let replacement = suggestion
  if (/^[\p{Lu}][\p{Ll}]*$/u.test(word) && /^[\p{Ll}]/u.test(suggestion)) {
    replacement = suggestion[0]!.toUpperCase() + suggestion.slice(1)
  } else if (/^[\p{Lu}\p{Lt}]+$/u.test(word) && /^[\p{Ll}]/u.test(suggestion)) {
    replacement = suggestion.toUpperCase()
  }
  return text.slice(0, at) + replacement + text.slice(at + word.length)
}

export function indexOfWordOf(text: string, word: string): number {
  const isWordChar = (ch: string | undefined): boolean =>
    ch !== undefined && /[\p{L}\p{N}\p{M}'’_-]/u.test(ch)
  let at = text.indexOf(word)
  while (at !== -1) {
    if (!isWordChar(text[at - 1]) && !isWordChar(text[at + word.length])) return at
    at = text.indexOf(word, at + 1)
  }
  return -1
}

export interface RichDoc {
  readonly body?: {
    readonly dataStream?: string | undefined
    readonly textRuns?: readonly { st: number; ed: number; readonly ts?: unknown }[] | undefined
    readonly paragraphs?: readonly { startIndex: number }[] | undefined
    readonly customRanges?: readonly { startIndex: number; endIndex: number }[] | undefined
  } | null
}

export function replaceInRichDoc(doc: RichDoc, word: string, suggestion: string): RichDoc | null {
  const stream = doc.body?.dataStream
  if (stream === undefined) return null

  const at = indexOfWordOf(stream, word)
  if (at === -1) return null
  const end = at + word.length
  const delta = suggestion.length - word.length
  const nextStream = stream.slice(0, at) + suggestion + stream.slice(end)
  const runs: { st: number; ed: number; ts?: unknown }[] = []
  for (const run of doc.body?.textRuns ?? []) {
    let { st, ed } = run
    if (st > at && st >= end) st += delta
    else if (st > at) st = at
    if (ed >= end) ed += delta
    else if (ed > at) ed = at
    if (ed <= st) continue
    runs.push({ st, ed, ...(run.ts !== undefined ? { ts: run.ts } : {}) })
  }
  const shift = (index: number): number => (index >= end ? index + delta : index)
  const body = doc.body ?? {}
  const paragraphs = body.paragraphs?.map((p) => ({ ...p, startIndex: shift(p.startIndex) }))
  const customRanges = body.customRanges?.map((r) => ({
    ...r,
    startIndex: shift(r.startIndex),
    endIndex: shift(r.endIndex),
  }))
  return {
    ...doc,
    body: {
      ...body,
      dataStream: nextStream,
      textRuns: runs,
      ...(paragraphs ? { paragraphs } : {}),
      ...(customRanges ? { customRanges } : {}),
    },
  }
}

export function runSheetSpellCheck(
  cells: readonly SpellCellRef[],
  engine: SpellEngine,
  learnedWords: ReadonlySet<string>,
  ignoredWords: ReadonlySet<string>,
): SpellFinding[] {
  const verdicts = new Map<string, string[] | null>()
  const findings: SpellFinding[] = []
  for (const cell of cells) {
    for (const word of tokenizeCellText(cell.text)) {
      if (isWhiteListed(word, learnedWords, ignoredWords)) continue
      let cached = verdicts.get(word)
      if (cached === undefined) {
        if (!engine.isWordMisspelled(word)) {
          verdicts.set(word, null)
          continue
        }
        const seen = new Set<string>([word])
        const suggestions: string[] = []
        for (const item of engine.getWordSuggestions(word)) {
          if (item.length === 0 || seen.has(item)) continue
          seen.add(item)
          suggestions.push(item)
          if (suggestions.length >= MAX_SUGGESTIONS) break
        }
        cached = suggestions
        verdicts.set(word, cached)
      }
      if (cached === null) continue
      findings.push({ cell, word, suggestions: cached })
    }
  }
  return findings
}
