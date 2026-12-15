import type { SnapshotFile } from '../project-authority'

/** Columns use the same UTF-16 units as the editor, with an exclusive end. */
export interface PlainMacroCandidate {
  fileId: string
  definitionLine: number
  valueColumn: number
  valueEndColumn: number
  callLine: number
}

interface Definition {
  fileId: string
  line: number
  start: number
  end: number
}

interface Location { fileId: string; line: number }

// Macro support must never make the ordinary SyncTeX index unavailable or unbounded.
const MAX_SOURCE_BYTES = 8 * 1024 * 1024
const MAX_SOURCE_LINES = 150_000
const MAX_LINE_LENGTH = 16_384
const MAX_COMMANDS = 500_000
const MAX_DEFINITIONS = 4096
const ALLOWED_ENVIRONMENTS = new Set(['document', 'titlepage', 'center', 'flushleft', 'flushright'])
const LITERAL_ENVIRONMENTS = new Set(['verbatim', 'verbatim*', 'Verbatim', 'Verbatim*', 'lstlisting', 'minted', 'comment'])
const FORMATTING_COMMANDS = new Set([
  'bfseries', 'mdseries', 'itshape', 'slshape', 'upshape', 'normalfont', 'rmfamily', 'sffamily', 'ttfamily',
  'centering', 'raggedright', 'raggedleft', 'par', 'small', 'normalsize', 'large', 'Large', 'LARGE',
  'huge', 'Huge', 'footnotesize', 'scriptsize', 'tiny', 'textbf', 'textit', 'textrm', 'textsf',
  'texttt', 'textnormal', 'emph',
])

/** Strip TeX comments, preserving positions and escaped percent signs. */
function uncomment(line: string): string {
  for (let i = 0; i < line.length; i++) {
    if (line[i] !== '%') continue
    let escapes = 0
    for (let j = i - 1; j >= 0 && line[j] === '\\'; j--) escapes++
    if (escapes % 2 === 0) return line.slice(0, i)
  }
  return line
}

function definition(line: string): { name: string; start: number; end: number } | null {
  const match = /^\s*\\(newcommand|def)(\*)?\s*(?:\{\s*\\([A-Za-z]+)\s*\}|\\([A-Za-z]+))\s*(?:\[0\]\s*)?\{([^{}\\%$#&_^~]*)\}\s*$/u.exec(line)
  if (!match || (match[1] === 'def' && (match[2] || match[3] || /\[0\]/.test(line))) || !match[5].trim()) return null
  // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
  if (match[5].length > 1024 || /[\x00-\x1f\x7f]/u.test(match[5])) return null
  const start = line.lastIndexOf('{') + 1
  return { name: match[3] ?? match[4], start: start + 1, end: start + match[5].length + 1 }
}

/** An output line may contain exactly one macro and known non-text formatting commands. */
function invocation(line: string): string | null {
  let depth = 0
  let macro: string | null = null
  for (let i = 0; i < line.length;) {
    const ch = line[i]
    if (/\s/u.test(ch)) { i++; continue }
    if (ch === '{') { depth++; i++; continue }
    if (ch === '}') { if (--depth < 0) return null; i++; continue }
    if (ch !== '\\') return null
    const command = /^\\([A-Za-z]+)/.exec(line.slice(i))
    if (!command) return null
    const name = command[1]
    i += command[0].length
    if (name === 'zihao') {
      const arg = /^\s*\{\s*-?\d+\s*\}/.exec(line.slice(i))
      if (!arg) return null
      i += arg[0].length
    } else if (!FORMATTING_COMMANDS.has(name)) {
      if (macro) return null
      macro = name
    }
  }
  return depth === 0 ? macro : null
}

// An earlier source line may otherwise contribute text to the same TeX paragraph.
function startsParagraph(lines: readonly string[], at: number): boolean {
  for (let i = at - 1; i >= 0; i--) {
    if (!lines[i].trim()) return true
    const line = uncomment(lines[i]).trim()
    if (!line) continue
    if (/\\par\s*\}*\s*$/u.test(line)) return true
    if (/^\\(?:begin|end)\s*\{(?:document|titlepage|center|flushleft|flushright)\}\s*$/u.test(line)) return true
    if (/^\\(?:centering|raggedleft|raggedright|vfill|vspace\*?\s*\{[^{}]*\})\s*$/u.test(line)) continue
    return false
  }
  return false
}

/**
 * Recognise a deliberately small subset of TeX. Ambiguous definitions, control flow,
 * dynamic control-sequence names and unfamiliar output environments keep ordinary SyncTeX.
 */
export function plainMacroCandidates(files: readonly SnapshotFile[], indexedFiles: ReadonlySet<string>): PlainMacroCandidate[] {
  let totalBytes = 0
  let lineCount = 0
  let commandCount = 0
  const definitions = new Map<string, Definition[]>()
  const calls = new Map<string, Location[]>()
  const references = new Map<string, Location[]>()
  for (const file of files) {
    if (file.kind !== 'text' || !indexedFiles.has(file.fileId)) continue
    totalBytes += file.bytes.length
    if (totalBytes > MAX_SOURCE_BYTES) return []
    let content: string
    try { content = new TextDecoder('utf-8', { fatal: true }).decode(file.bytes).replace(/\r\n?/g, '\n') } catch { return [] }
    if (content.includes('\0') || content.includes('^^')) return []
    const lines = content.split('\n')
    lineCount += lines.length
    if (lineCount > MAX_SOURCE_LINES) return []
    const environments: string[] = []
    let depth = 0
    let math: 'single' | 'double' | 'paren' | 'bracket' | null = null
    for (let i = 0; i < lines.length; i++) {
      if (lines[i].length > MAX_LINE_LENGTH) return []
      const literal = environments.at(-1)
      if (literal && LITERAL_ENVIRONMENTS.has(literal)) {
        const end = /^\s*\\end\s*\{([A-Za-z*]+)\}\s*(?:%.*)?$/u.exec(lines[i])
        if (end?.[1] === literal) environments.pop()
        continue
      }
      const line = uncomment(lines[i])
      const atTopLevel = depth === 0 && !math
      const loc = { fileId: file.fileId, line: i + 1 }
      const macro = atTopLevel && environments.every((name) => ALLOWED_ENVIRONMENTS.has(name)) ? definition(line) : null
      if (macro && indexedFiles.has(file.fileId)) {
        const list = definitions.get(macro.name) ?? []
        list.push({ ...loc, start: macro.start, end: macro.end })
        definitions.set(macro.name, list)
        if (definitions.size > MAX_DEFINITIONS) return []
      }
      const safeEnvironment = environments.includes('document') && environments.every((name) => ALLOWED_ENVIRONMENTS.has(name))
      const potentialCall = atTopLevel && safeEnvironment ? invocation(line) : null
      const call = potentialCall && startsParagraph(lines, i) ? potentialCall : null
      if (call && indexedFiles.has(file.fileId)) {
        const list = calls.get(call) ?? []
        list.push(loc)
        calls.set(call, list)
      }

      // Count all occurrences, including unsupported uses and redefinitions, so they
      // disqualify an otherwise plausible candidate instead of being silently ignored.
      for (const match of line.matchAll(/\\([A-Za-z]+|.)/gu)) {
        if (++commandCount > MAX_COMMANDS) return []
        const name = match[1]
        if (/^(?:catcode|makeatletter|makeatother|ExplSyntaxOn|ExplSyntaxOff|csname|endcsname|expandafter|scantokens|directlua|verb|newif|if[A-Za-z]*|else|fi|or|unless|loop|repeat|foreach|newenvironment|renewenvironment|NewDocumentEnvironment|RenewDocumentEnvironment|DefineVerbatimEnvironment|lstnewenvironment)$/iu.test(name)) return []
        if (name === 'begin' || name === 'end') {
          const env = /^\s*\{([A-Za-z*]+)\}/u.exec(line.slice(match.index! + match[0].length))
          if (!env) return []
          if (name === 'begin') environments.push(env[1])
          else if (environments.pop() !== env[1]) return []
        }
        if (/^[A-Za-z]+$/u.test(name)) {
          const list = references.get(name) ?? []
          list.push(loc)
          references.set(name, list)
        }
      }

      // Braces and math spanning lines can hide a call in another command's argument.
      for (let j = 0; j < line.length; j++) {
        const ch = line[j]
        if (ch === '\\') {
          const token = /^\\([A-Za-z]+|.)/u.exec(line.slice(j))
          if (!token) return []
          if (token[1] === '(') math = 'paren'
          if (token[1] === '[') math = 'bracket'
          if (token[1] === ')' && math === 'paren') math = null
          if (token[1] === ']' && math === 'bracket') math = null
          j += token[0].length - 1
        } else if (ch === '$') {
          const delimiter = line[j + 1] === '$' ? 'double' : 'single'
          if (delimiter === 'double') j++
          if (!math) math = delimiter
          else if (math === delimiter) math = null
        }
        else if (ch === '{') depth++
        else if (ch === '}' && --depth < 0) return []
      }
    }
    if (depth !== 0 || math || environments.length) return []
  }
  const results: PlainMacroCandidate[] = []
  for (const [name, defs] of definitions) {
    const uses = calls.get(name)
    const refs = references.get(name)
    if (defs.length !== 1 || uses?.length !== 1 || refs?.length !== 2) continue
    const def = defs[0]
    const call = uses[0]
    if (def.fileId !== call.fileId || def.line >= call.line) continue
    if (!refs.some((ref) => ref.fileId === def.fileId && ref.line === def.line) ||
        !refs.some((ref) => ref.fileId === call.fileId && ref.line === call.line)) continue
    results.push({ fileId: def.fileId, definitionLine: def.line, valueColumn: def.start,
      valueEndColumn: def.end, callLine: call.line })
  }
  return results
}
