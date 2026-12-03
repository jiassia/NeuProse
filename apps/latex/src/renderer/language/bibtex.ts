export interface BibTexEntry {
  key: string
  type: string
  /** 键在原始文本中的 UTF-16 半开区间。 */
  from: number
  to: number
}

export interface BibTexParseOptions {
  maxEntries?: number
  shouldStop?: () => boolean
}

const nonCitations = new Set(['comment', 'string', 'preamble'])
const whitespace = /\s/u
const headerPattern = /\s*([\p{L}][\p{L}\p{N}_-]*)\s*([({])/uy
const keyBreak = /[\s,{}()"#=%]/u

function headerAt(text: string, at: number) {
  headerPattern.lastIndex = at + 1
  const match = headerPattern.exec(text)
  return match && { type: match[1].toLowerCase(), open: match[2], body: headerPattern.lastIndex }
}

function skipSpace(text: string, start: number): number {
  let cursor = start
  while (cursor < text.length) {
    if (whitespace.test(text[cursor])) cursor++
    else if (text[cursor] === '%') {
      while (cursor < text.length && text[cursor] !== '\n' && text[cursor] !== '\r') cursor++
    } else break
  }
  return cursor
}

/** 仅提取可引用条目的键；不会解释 BibTeX 表达式或访问外部文件。 */
export function parseBibTex(text: string, options: BibTexParseOptions = {}): BibTexEntry[] {
  const entries: BibTexEntry[] = []
  const maxEntries = options.maxEntries ?? Number.POSITIVE_INFINITY
  const limit = text.length
  let cursor = 0
  // 异常输入可能反复触发同步；限制总扫描工作量，避免退化为二次复杂度。
  let retryBudget = limit
  const aborted = options.shouldStop ?? (() => false)
  while (cursor < limit && entries.length < maxEntries && !aborted()) {
    if (text[cursor] === '%') {
      while (cursor < limit && text[cursor] !== '\n' && text[cursor] !== '\r') cursor++
      continue
    }
    if (text[cursor] === '\\') {
      cursor += 2
      continue
    }
    if (text[cursor] !== '@') {
      cursor++
      continue
    }
    const header = headerAt(text, cursor)
    if (!header) {
      cursor++
      continue
    }
    const from = skipSpace(text, header.body)
    let to = from
    while (to < limit && !keyBreak.test(text[to])) to++
    const delimiter = header.open === '{' ? '}' : ')'
    const afterKey = skipSpace(text, to)
    const candidate =
      !nonCitations.has(header.type) &&
      to > from &&
      !text.slice(from, to).includes('\\') &&
      (text[afterKey] === ',' || text[afterKey] === delimiter)
    let pos = header.body
    let braceDepth = 0
    let parenDepth = 0
    let quoted = false
    let lineStart = false
    let recovery = -1
    let closed = false
    while (pos < limit && !aborted()) {
      const ch = text[pos]
      if (ch === '\n' || ch === '\r') lineStart = true
      else if (ch === '@' && lineStart && headerAt(text, pos)) {
        if (!quoted && !braceDepth && !parenDepth && header.type !== 'comment') break
        if (recovery < 0) recovery = pos
        lineStart = false
      } else if (ch !== ' ' && ch !== '\t') lineStart = false
      if (ch === '\\') {
        pos += 2
        continue
      }
      if (ch === '%' && !braceDepth && !quoted && header.type !== 'comment') {
        while (pos < limit && text[pos] !== '\n' && text[pos] !== '\r') pos++
        continue
      }
      if (ch === '"' && !braceDepth && header.type !== 'comment') quoted = !quoted
      else if (ch === '{') braceDepth++
      else if (ch === '}' && braceDepth > 0) braceDepth--
      else if (!quoted && !braceDepth && ch === '(' && header.open === '(') parenDepth++
      else if (!quoted && !braceDepth && ch === ')' && parenDepth > 0) parenDepth--
      else if (!quoted && !braceDepth && !parenDepth && ch === delimiter) {
        closed = true
        pos++
        break
      }
      pos++
    }
    if (closed && candidate)
      entries.push({ key: text.slice(from, to), type: header.type, from, to })
    if (!closed && recovery >= 0 && retryBudget >= pos - recovery) {
      retryBudget -= pos - recovery
      cursor = recovery
    } else cursor = pos
  }
  return entries
}
