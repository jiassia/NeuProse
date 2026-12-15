export type MarkdownCompletionKind = 'paragraph' | 'heading' | 'list' | 'quote' | 'code' | 'math' | 'link' | 'image' | 'table'

export interface MarkdownCompletionContext {
  kind: MarkdownCompletionKind
  text: string
  pos: number
  lineBefore: string
  lineAfter: string
  fence?: string
  language?: string
  mathDelimiter?: string
  listIndent?: string
  headingPath: string[]
}

function escaped(text: string, index: number): boolean {
  let count = 0
  for (let i = index - 1; i >= 0 && text[i] === '\\'; i--) count++
  return count % 2 === 1
}

/** Classify the actual Markdown source at the cursor, including incomplete syntax. */
export function markdownCompletionContext(text: string, pos: number): MarkdownCompletionContext | null {
  if (pos < 0 || pos > text.length) return null
  const before = text.slice(0, pos)
  const lineStart = before.lastIndexOf('\n') + 1
  const lineEnd = text.indexOf('\n', pos)
  const lineBefore = text.slice(lineStart, pos).replace(/\r$/, '')
  const lineAfter = text.slice(pos, lineEnd < 0 ? text.length : lineEnd).replace(/\r$/, '')
  if (!lineBefore.trim()) return null
  const withoutBom = text.replace(/^\uFEFF/, '')
  if (/^---\r?\n/.test(withoutBom)) {
    const close = /\r?\n---(?:\r?\n|$)/g
    const found = close.exec(withoutBom.slice(3))
    if (!found || pos <= found.index + 3 + found[0].length) return null
  }

  let fence: { marker: string; language: string } | undefined
  let comment = false
  let math: string | undefined
  let inlineCode: string | undefined
  const headings: string[] = []
  const recentLines: string[] = []
  const lines = before.split(/\r?\n/)
  for (let lineIndex = 0; lineIndex < lines.length; lineIndex++) {
    const line = lines[lineIndex]!
    const current = lineIndex === lines.length - 1
    const match = /^ {0,3}(`{3,}|~{3,})([^\r\n]*)$/.exec(line)
    if (match && !comment && !math && !current) {
      if (!fence) fence = { marker: match[1]!, language: match[2]!.trim().split(/\s+/)[0] ?? '' }
      else if (match[1]![0] === fence.marker[0] && match[1]!.length >= fence.marker.length && !match[2]!.trim()) fence = undefined
      continue
    }
    if (fence) continue
    if (!comment && !math && !current) {
      const heading = /^ {0,3}(#{1,6})\s+(.+?)\s*#*\s*$/.exec(line)
      if (heading) { headings.length = heading[1]!.length - 1; headings.push(heading[2]!) }
      recentLines.push(line)
      if (recentLines.length > 20) recentLines.shift()
    }
    for (let i = 0; i < line.length; i++) {
      if (comment) {
        if (line.startsWith('-->', i)) { comment = false; i += 2 }
        continue
      }
      if (line.startsWith('<!--', i)) { comment = true; i += 3; continue }
      if (line[i] === '`' && !escaped(line, i)) {
        let end = i + 1
        while (line[end] === '`') end++
        const marker = line.slice(i, end)
        const close = line.indexOf(marker, end)
        if (close < 0) { if (current) inlineCode = marker; break }
        i = close + marker.length - 1
        continue
      }
      if (line[i] === '\\' && !escaped(line, i) && /[()[\]]/.test(line[i + 1] ?? '')) {
        const pair = line.slice(i, i + 2)
        if (!math && (pair === '\\(' || pair === '\\[')) math = pair
        else if ((math === '\\(' && pair === '\\)') || (math === '\\[' && pair === '\\]')) math = undefined
        i++
      } else if (line[i] === '$' && !escaped(line, i)) {
        const delimiter = line[i + 1] === '$' ? '$$' : '$'
        if (!math) math = delimiter
        else if (math === delimiter) math = undefined
        if (delimiter === '$$') i++
      }
    }
    if (!current && (math === '$' || math === '\\(')) math = undefined
  }
  if (fence) {
    if (/^\s*(?:`{3,}|~{3,})/.test(lineBefore + lineAfter)) return null
    return { kind: 'code', text, pos, lineBefore, lineAfter, fence: fence.marker, language: fence.language, headingPath: headings }
  }
  if (inlineCode) return { kind: 'code', text, pos, lineBefore, lineAfter, fence: inlineCode, language: '', headingPath: headings }
  if (/^\s*(?:`{3,}|~{3,})/.test(lineBefore + lineAfter)) return null
  if (comment || /<\/?[a-zA-Z][^>]*$/.test(lineBefore)) return null
  let kind: MarkdownCompletionKind = 'paragraph'
  let listIndent: string | undefined
  if (math) kind = 'math'
  else if (/!?\[[^\]\n]*\]\([^)]*$/.test(lineBefore) || /!?\[[^\]\n]*$/.test(lineBefore)) {
    kind = /!\[[^\]\n]*(?:\]\([^)]*)?$/.test(lineBefore) ? 'image' : 'link'
  } else if (/^ {0,3}#{1,6}\s/.test(lineBefore)) kind = 'heading'
  else {
    const list = /^(\s*(?:>\s*)*)(?:[-+*]|\d+[.)])\s+(?:\[[ xX]\]\s+)?/.exec(lineBefore)
    if (list) { kind = 'list'; listIndent = list[1] }
    else if (/^\s*>/.test(lineBefore)) kind = 'quote'
    else if ((lineBefore + lineAfter).includes('|')) {
      const nextLineEnd = text.indexOf('\n', lineEnd + 1)
      const nextLine = lineEnd < 0 ? '' : text.slice(lineEnd + 1, nextLineEnd < 0 ? undefined : nextLineEnd)
      if ([...recentLines, nextLine].some(line => /^\s*\|?\s*:?-{3,}[\s:|-]*$/.test(line))) kind = 'table'
    }
  }
  return { kind, text, pos, lineBefore, lineAfter, mathDelimiter: math, listIndent, headingPath: headings }
}

export function describeMarkdownCompletion(context: MarkdownCompletionContext): string {
  const parts = [`Markdown structure: ${context.kind}.`]
  if (context.headingPath.length) parts.push(`Heading path: ${context.headingPath.join(' / ')}.`)
  if (context.fence) parts.push(`Code fence: ${context.fence}; language: ${context.language || 'unspecified'}. Preserve the existing closing fence.`)
  if (context.mathDelimiter) parts.push(`Math delimiter: ${context.mathDelimiter}. Preserve the existing delimiter.`)
  if (context.listIndent !== undefined) parts.push(`List indentation: ${JSON.stringify(context.listIndent)}. Continue the current item and preserve its level.`)
  if (context.kind === 'table') parts.push('Complete the current cell without changing the number of columns.')
  if (context.kind === 'link' || context.kind === 'image') parts.push('Only use paths or URLs already present in the document; do not invent a destination.')
  return parts.join('\n')
}

function bracketErrors(text: string): number {
  const stack: string[] = []
  let errors = 0
  const pairs: Record<string, string> = { ')': '(', ']': '[', '}': '{' }
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!
    if (ch === '\\') { i++; continue }
    if ('([{'.includes(ch)) stack.push(ch)
    else if (pairs[ch]) { if (stack.at(-1) === pairs[ch]) stack.pop(); else errors++ }
  }
  return errors + stack.length
}

/** Reject wrappers, duplicate suffixes, unsafe destinations and structural changes. */
export function normalizeMarkdownCompletion(raw: string, context: MarkdownCompletionContext): string {
  // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
  if (!raw || raw.length > 24_000 || /[\0\u0001-\u0008\u000b\u000c\u000e-\u001f]/.test(raw)) return ''
  let result = raw.replace(/\r\n?/g, '\n')
  if (!result.trim() || /^\s*(?:```|~~~|here(?:'s| is)\b|以下是|当然[，,:：])/i.test(result)) return ''
  const prefix = context.text.slice(0, context.pos)
  const suffix = context.text.slice(context.pos)
  const max = Math.min(result.length, suffix.length, 2048)
  for (let n = max; n > 0; n--) {
    if (!result.endsWith(suffix.slice(0, n))) continue
    if (n === 1 && !/[)\]}$`]/.test(suffix[0]!) && !(['paragraph', 'list', 'quote'].includes(context.kind) &&
      (suffix[0] === '.' ? /^\.(?:\s|$)/ : /^\u3002(?![.\u3002\u2026])/).test(suffix) &&
      !/[.\u3002\u2026]$/.test((prefix + result).slice(0, -1)))) continue
    const shortened = result.slice(0, -n)
    if (bracketErrors(prefix.slice(-4000) + shortened + suffix.slice(0, 4000)) <= bracketErrors(prefix.slice(-4000) + result + suffix.slice(0, 4000))) result = shortened
    break
  }
  if (!result.trim()) return ''
  if (context.kind === 'code') {
    const marker = context.fence![0]!
    if (context.fence!.length < 3 && (result.includes(context.fence!) || result.includes('\n'))) return ''
    if (result.split('\n').some(line => new RegExp(`^\\s*${marker === '`' ? '`' : '~'}{${context.fence!.length},}\\s*$`).test(line))) return ''
  } else if (context.kind === 'table') {
    if (/[|\n]/.test(result)) return ''
  } else if (context.kind === 'heading' || context.kind === 'link' || context.kind === 'image' || (context.kind === 'math' && context.mathDelimiter === '$')) {
    if (result.includes('\n')) return ''
  } else if (context.kind === 'list' && result.includes('\n')) {
    const indent = context.listIndent ?? ''
    if (result.split('\n').slice(1).some(line => line.trim() && !line.startsWith(indent))) return ''
  }
  if (context.kind !== 'code' && context.kind !== 'math') {
    const baseline = bracketErrors(prefix.slice(-4000) + suffix.slice(0, 4000))
    if (bracketErrors(prefix.slice(-4000) + result + suffix.slice(0, 4000)) > baseline) return ''
  }
  const existingTargets = new Set([...context.text.matchAll(/!?\[[^\]\n]*\]\(([^\s)]*)/g)].map(match => match[1]))
  const added = prefix.slice(-1000) + result + suffix.slice(0, 1000)
  for (const match of added.matchAll(/!?\[[^\]\n]*\]\(([^\s)]+)\)/g)) {
    if (!existingTargets.has(match[1]) && !context.text.includes(match[1]!)) return ''
  }
  return result
}
