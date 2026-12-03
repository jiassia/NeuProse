import { frontmatterInner } from '../markdown/docText'

export interface StructuredFrontmatter {
  present: boolean
  raw: string
  inner?: string
  data: Record<string, unknown> | null
  parseError?: string
}

export interface MarkdownSearchMatch {
  blockIndex: number | null
  line: number
  column: number
  matchText: string
  lineText: string
  contextBefore: string[]
  contextAfter: string[]
}

export interface MarkdownSearchResult {
  query: string
  regex: boolean
  matchCase: boolean
  totalMatches: number
  truncated: boolean
  matches: MarkdownSearchMatch[]
}

export interface BlockLineRange {
  blockIndex: number
  startLine: number
  endLine: number
}

// 去除行尾注释（仅处理引号外的 # 注释）
function stripYamlComment(text: string): string {
  let quote: '"' | "'" | null = null
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!
    if (quote) {
      if (ch === '\\' && quote === '"') {
        i++
        continue
      }
      if (ch === quote) quote = null
    } else {
      if (ch === '"' || ch === "'") quote = ch
      else if (ch === '#' && (i === 0 || /\s/.test(text[i - 1]!))) {
        return text.slice(0, i).trimEnd()
      }
    }
  }
  return text.trimEnd()
}

// 拆分内联数组元素（尊重引号）
function splitInlineItems(body: string): string[] {
  const items: string[] = []
  let current = ''
  let quote: '"' | "'" | null = null
  let depth = 0
  for (let i = 0; i < body.length; i++) {
    const ch = body[i]!
    if (quote) {
      current += ch
      if (ch === '\\' && quote === '"') {
        if (i + 1 < body.length) current += body[++i]!
        continue
      }
      if (ch === quote) quote = null
      continue
    }
    if (ch === '"' || ch === "'") {
      quote = ch
      current += ch
      continue
    }
    if (ch === '[' || ch === '{') depth++
    else if (ch === ']' || ch === '}') depth = Math.max(0, depth - 1)
    if (ch === ',' && depth === 0) {
      if (current.trim()) items.push(current.trim())
      current = ''
      continue
    }
    current += ch
  }
  if (current.trim()) items.push(current.trim())
  return items
}

// 解析常见 YAML 标量与行内数组
function parseYamlScalar(raw: string): unknown {
  const trimmed = stripYamlComment(raw).trim()
  if (trimmed === '' || trimmed === 'null' || trimmed === '~') return null
  if (trimmed === 'true') return true
  if (trimmed === 'false') return false
  if (/^-?\d+(?:\.\d+)?$/.test(trimmed)) {
    const num = Number(trimmed)
    if (Number.isFinite(num)) return num
  }
  if (
    (trimmed.startsWith('"') && trimmed.endsWith('"') && trimmed.length >= 2) ||
    (trimmed.startsWith("'") && trimmed.endsWith("'") && trimmed.length >= 2)
  ) {
    const unquoted = trimmed.slice(1, -1)
    return trimmed.startsWith('"')
      ? unquoted.replace(/\\"/g, '"').replace(/\\\\/g, '\\').replace(/\\n/g, '\n')
      : unquoted.replace(/''/g, "'")
  }
  if (trimmed.startsWith('[') && trimmed.endsWith(']')) {
    const inner = trimmed.slice(1, -1).trim()
    if (!inner) return []
    return splitInlineItems(inner).map((item) => parseYamlScalar(item))
  }
  if (trimmed.startsWith('{') && trimmed.endsWith('}')) {
    const inner = trimmed.slice(1, -1).trim()
    if (!inner) return {}
    const obj: Record<string, unknown> = {}
    for (const entry of splitInlineItems(inner)) {
      const colon = entry.indexOf(':')
      if (colon > 0) {
        const k = entry.slice(0, colon).trim().replace(/^["']|["']$/g, '')
        const v = entry.slice(colon + 1).trim()
        obj[k] = parseYamlScalar(v)
      }
    }
    return obj
  }
  return trimmed
}

// 轻量解析 YAML Frontmatter 块为结构化对象（保留原始文本兜底，不抛异常）
export function parseFrontmatterStructured(rawFrontmatter: string): StructuredFrontmatter {
  if (!rawFrontmatter) {
    return { present: false, raw: '', data: null }
  }
  const inner = frontmatterInner(rawFrontmatter)
  if (!inner.trim()) {
    return { present: true, raw: rawFrontmatter, inner, data: {} }
  }
  try {
    const lines = inner.split(/\r?\n/)
    const root: Record<string, unknown> = {}
    let idx = 0

    const parseBlock = (minIndent: number): Record<string, unknown> => {
      const obj: Record<string, unknown> = {}
      while (idx < lines.length) {
        const line = lines[idx]!
        if (!line.trim() || /^\s*#/.test(line)) {
          idx++
          continue
        }
        const indent = line.match(/^(\s*)/)![1]!.length
        if (indent < minIndent) break
        const trimmed = line.slice(indent)
        const kv = /^([A-Za-z0-9_.-]+|"[^"]+"|'[^']+')\s*:(.*)$/.exec(trimmed)
        if (!kv) {
          idx++
          continue
        }
        const key = kv[1]!.replace(/^["']|["']$/g, '')
        const rest = kv[2]!.trim()
        idx++

        if (rest === '|' || rest === '>') {
          const blockLines: string[] = []
          let blockIndent: number | null = null
          while (idx < lines.length) {
            const nextLine = lines[idx]!
            if (!nextLine.trim()) {
              blockLines.push('')
              idx++
              continue
            }
            const nextIndent = nextLine.match(/^(\s*)/)![1]!.length
            if (nextIndent <= indent) break
            if (blockIndent === null) blockIndent = nextIndent
            blockLines.push(nextLine.slice(Math.min(blockIndent, nextLine.length)))
            idx++
          }
          obj[key] = rest === '>' ? blockLines.join(' ').trim() : blockLines.join('\n')
          continue
        }

        if (rest !== '' && !rest.startsWith('#')) {
          obj[key] = parseYamlScalar(rest)
          continue
        }

        // 检查后续缩进行是否为块列表或嵌套对象
        let look = idx
        while (look < lines.length && (!lines[look]!.trim() || /^\s*#/.test(lines[look]!))) look++
        if (look >= lines.length) {
          obj[key] = null
          continue
        }
        const nextLine = lines[look]!
        const nextIndent = nextLine.match(/^(\s*)/)![1]!.length
        if (nextIndent <= indent) {
          obj[key] = null
          continue
        }
        if (/^\s*-\s*(.*)$/.test(nextLine)) {
          const arr: unknown[] = []
          while (idx < lines.length) {
            const cur = lines[idx]!
            if (!cur.trim() || /^\s*#/.test(cur)) {
              idx++
              continue
            }
            const curIndent = cur.match(/^(\s*)/)![1]!.length
            if (curIndent < nextIndent) break
            const itemMatch = /^\s*-\s*(.*)$/.exec(cur)
            if (!itemMatch) break
            arr.push(parseYamlScalar(itemMatch[1]!))
            idx++
          }
          obj[key] = arr
        } else {
          obj[key] = parseBlock(nextIndent)
        }
      }
      return obj
    }

    Object.assign(root, parseBlock(0))
    return { present: true, raw: rawFrontmatter, inner, data: root }
  } catch (err) {
    return {
      present: true,
      raw: rawFrontmatter,
      inner,
      data: null,
      parseError: err instanceof Error ? err.message : String(err),
    }
  }
}

// 从结构化 Frontmatter 中提取标签列表
export function extractFrontmatterTags(data: Record<string, unknown> | null): string[] {
  if (!data) return []
  const raw = data.tags ?? data.tag
  const list = Array.isArray(raw) ? raw : typeof raw === 'string' ? raw.split(/[,\s]+/) : []
  const out: string[] = []
  const seen = new Set<string>()
  for (const item of list) {
    const clean = String(item ?? '').trim().replace(/^#/, '')
    if (clean && !seen.has(clean)) {
      seen.add(clean)
      out.push(clean)
    }
  }
  return out
}

// 按行号范围检索文本或正则表达式命中，附带 1-based 行号、块索引与上下文行
export function searchMarkdownSource(
  source: string,
  query: string,
  options: {
    regex?: boolean
    matchCase?: boolean
    maxResults?: number
    contextLines?: number
    blockLineRanges?: BlockLineRange[]
  } = {},
): MarkdownSearchResult {
  const regex = options.regex === true
  const matchCase = options.matchCase === true
  const maxResults = Math.max(1, Math.min(200, options.maxResults ?? 50))
  const contextLines = Math.max(0, Math.min(5, options.contextLines ?? 1))
  const lines = source.split(/\r?\n/)

  let pattern: RegExp | null = null
  if (regex) {
    pattern = new RegExp(query, matchCase ? 'g' : 'gi')
  }
  const needle = matchCase ? query : query.toLowerCase()

  const blockAtLine = (lineNo: number): number | null => {
    if (!options.blockLineRanges?.length) return null
    for (const r of options.blockLineRanges) {
      if (lineNo >= r.startLine && lineNo <= r.endLine) return r.blockIndex
    }
    return null
  }

  const matches: MarkdownSearchMatch[] = []
  let totalMatches = 0
  let truncated = false

  for (let i = 0; i < lines.length; i++) {
    const lineText = lines[i]!
    const lineNo = i + 1
    if (pattern) {
      pattern.lastIndex = 0
      let hit: RegExpExecArray | null
      while ((hit = pattern.exec(lineText)) !== null) {
        totalMatches++
        if (matches.length < maxResults) {
          matches.push({
            blockIndex: blockAtLine(lineNo),
            line: lineNo,
            column: hit.index + 1,
            matchText: hit[0] ?? '',
            lineText,
            contextBefore: contextLines > 0 ? lines.slice(Math.max(0, i - contextLines), i) : [],
            contextAfter: contextLines > 0 ? lines.slice(i + 1, i + 1 + contextLines) : [],
          })
        } else {
          truncated = true
        }
        if (hit[0] === '') {
          pattern.lastIndex = hit.index + 1
          if (pattern.lastIndex > lineText.length) break
        }
      }
    } else {
      const hay = matchCase ? lineText : lineText.toLowerCase()
      let at = hay.indexOf(needle)
      while (at !== -1) {
        totalMatches++
        if (matches.length < maxResults) {
          matches.push({
            blockIndex: blockAtLine(lineNo),
            line: lineNo,
            column: at + 1,
            matchText: lineText.slice(at, at + query.length),
            lineText,
            contextBefore: contextLines > 0 ? lines.slice(Math.max(0, i - contextLines), i) : [],
            contextAfter: contextLines > 0 ? lines.slice(i + 1, i + 1 + contextLines) : [],
          })
        } else {
          truncated = true
        }
        at = hay.indexOf(needle, at + Math.max(1, needle.length))
      }
    }
  }

  return {
    query,
    regex,
    matchCase,
    totalMatches,
    truncated,
    matches,
  }
}
