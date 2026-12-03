import type { MarkdownTokenizer } from '@tiptap/core'

type Tokenize = MarkdownTokenizer['tokenize']

const ORDERED_ITEM = /^\s*\w+[.)]\s/
const TASK_ITEM = /^\s*[-+*]\s+\[[ xX]\]\s/

function firstNonBlankLine(src: string): string {
  let pos = 0
  while (pos < src.length) {
    const nl = src.indexOf('\n', pos)
    const line = nl < 0 ? src.slice(pos) : src.slice(pos, nl)
    if (line.trim()) return line
    if (nl < 0) break
    pos = nl + 1
  }
  return ''
}

function listExtent(src: string, item: RegExp): string {
  let pos = 0
  let prevBlank = false
  while (pos < src.length) {
    const nl = src.indexOf('\n', pos)
    const line = nl < 0 ? src.slice(pos) : src.slice(pos, nl)
    const blank = line.trim() === ''
    if (prevBlank && !blank && !/^\s/.test(line) && !item.test(line)) return src.slice(0, pos)
    prevBlank = blank
    if (nl < 0) break
    pos = nl + 1
  }
  return src
}

function boundList(base: MarkdownTokenizer, item: RegExp): MarkdownTokenizer {
  const tokenize: Tokenize = function (this: unknown, src, tokens, lexer) {
    if (!item.test(firstNonBlankLine(src))) return undefined
    return base.tokenize.call(this, listExtent(src, item), tokens, lexer)
  }
  return { ...base, tokenize }
}

export function boundOrderedList(base: MarkdownTokenizer): MarkdownTokenizer {
  return boundList(base, ORDERED_ITEM)
}

export function boundTaskList(base: MarkdownTokenizer): MarkdownTokenizer {
  return boundList(base, TASK_ITEM)
}

function rowCells(line: string): string[] {
  const cells: string[] = []
  let cell = ''
  const body = line.trim().replace(/^\||\|$/g, '')
  for (let i = 0; i < body.length; i++) {
    const ch = body[i]!
    if (ch === '\\' && i + 1 < body.length) {
      cell += ch + body[++i]
    } else if (ch === '|') {
      cells.push(cell)
      cell = ''
    } else cell += ch
  }
  cells.push(cell)
  return cells
}

function isTableHead(header: string, delimiter: string): boolean {
  if (!header.includes('|') || !delimiter.includes('|')) return false
  const cells = rowCells(delimiter)
  if (!cells.every((cell) => /^\s*:?-+:?\s*$/.test(cell))) return false
  return cells.length === rowCells(header).length
}

function tableExtent(src: string): string {
  let pos = 0
  while (pos < src.length) {
    const nl = src.indexOf('\n', pos)
    const line = nl < 0 ? src.slice(pos) : src.slice(pos, nl)
    if (line.trim() === '') return src.slice(0, pos)
    if (nl < 0) break
    pos = nl + 1
  }
  return src
}

export function boundTable(base: MarkdownTokenizer): MarkdownTokenizer {
  const firstTwoLines = (src: string): [string, string] | null => {
    const a = src.indexOf('\n')
    if (a < 0) return null
    const b = src.indexOf('\n', a + 1)
    return [src.slice(0, a), src.slice(a + 1, b < 0 ? undefined : b)]
  }
  const start = (src: string): number => {
    const lines = firstTwoLines(src)
    return lines && isTableHead(...lines) ? 0 : -1
  }
  const tokenize: Tokenize = function (this: unknown, src, tokens, lexer) {
    const lines = firstTwoLines(src)
    if (!lines || !isTableHead(...lines)) return undefined
    return base.tokenize.call(this, tableExtent(src), tokens, lexer)
  }
  return { ...base, start, tokenize }
}
