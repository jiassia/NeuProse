import { indexLatexProject, type LatexProjectIndex, type LatexSourceFile, type LatexSymbol } from '../language/project-index'
import { LATEX_CITE_COMMANDS, LATEX_REF_COMMANDS } from '../language/vocabulary'

export type RenameKind = 'label' | 'citation'
export interface RenameFile extends LatexSourceFile {
  diskRevision: string
  dirty: boolean
  readOnly: boolean
  problem?: string
  bufferVersion?: object
  generation?: number
}
export interface RenameSnapshot {
  files: RenameFile[]
  index: LatexProjectIndex
  scope: Set<string>
  problems: string[]
}
export interface RenameOccurrence {
  fileId: string
  path: string
  from: number
  to: number
  line: number
  column: number
  before: string
  after: string
  expected: string
  insert: string
  command: string
  definition: boolean
}
export interface RenameTarget { kind: RenameKind; name: string }
export interface RenamePlan {
  target: RenameTarget
  newName: string
  occurrences: RenameOccurrence[]
  problems: string[]
  warnings: string[]
}

const dependencyCommands = new Set(['input', 'include', 'subfile', 'bibliography', 'addbibresource'])
const knownCommands = new Set(['label', ...LATEX_REF_COMMANDS, ...LATEX_CITE_COMMANDS])

/** A project scope follows only explicit source and bibliography dependencies. */
export function createRenameSnapshot(files: RenameFile[], rootId: string, existingIndex?: LatexProjectIndex): RenameSnapshot {
  const index = existingIndex ?? indexLatexProject(files, {
    maxFiles: 1024, maxDocumentLength: 8_000_000, maxTotalLength: 32_000_000,
    maxEntries: 50_000, maxDurationMs: 5000,
  })
  const scope = new Set<string>()
  const queue = rootId ? [rootId] : []
  while (queue.length) {
    const id = queue.pop()!
    if (scope.has(id)) continue
    scope.add(id)
    for (const edge of index.edges) {
      if (edge.fileId === id && edge.kind !== 'graphic' && edge.targetFileId) queue.push(edge.targetFileId)
    }
  }
  const problems: string[] = []
  if (!rootId || !files.some(file => file.fileId === rootId)) problems.push('root')
  if (!index.complete) problems.push('partial')
  for (const file of files) if (scope.has(file.fileId) && file.problem) problems.push(`file:${file.relativePath}: ${file.problem}`)
  for (const issue of index.unresolved) {
    if (scope.has(issue.fileId) && dependencyCommands.has(issue.command)) {
      const path = files.find(file => file.fileId === issue.fileId)?.relativePath ?? issue.fileId
      problems.push(`dependency:${path}: \\${issue.command} (${issue.value || issue.reason})`)
    }
  }
  return { files, index, scope, problems }
}

/** Index in a worker so a large project cannot stall the editor while the preview opens. */
export async function prepareRenameSnapshot(files: RenameFile[], rootId: string): Promise<RenameSnapshot> {
  const worker = new Worker(new URL('./rename-worker.ts', import.meta.url), { type: 'module' })
  try {
    const index = await new Promise<LatexProjectIndex>((resolve, reject) => {
      const timeout = setTimeout(() => reject(new Error('Index timed out')), 10000)
      worker.onmessage = (event: MessageEvent<{ index?: LatexProjectIndex; error?: string }>) => {
        clearTimeout(timeout)
        if (event.data.index) resolve(event.data.index)
        else reject(new Error(event.data.error || 'Index failed'))
      }
      worker.onerror = () => { clearTimeout(timeout); reject(new Error('Index worker failed')) }
      worker.postMessage(files.map(({ fileId, relativePath, revision, text }) => ({ fileId, relativePath, revision, text })))
    })
    return createRenameSnapshot(files, rootId, index)
  } finally { worker.terminate() }
}

function skipSpace(text: string, start: number, end: number): number {
  let pos = start
  while (pos < end) {
    if (/\s/u.test(text[pos])) pos++
    else if (text[pos] === '%') {
      while (pos < end && text[pos] !== '\n' && text[pos] !== '\r') pos++
    } else break
  }
  return pos
}

function groupEnd(text: string, start: number, end: number, open: string, close: string): number {
  if (text[start] !== open) return -1
  let depth = 1, braces = 0
  for (let pos = start + 1; pos < end; pos++) {
    const char = text[pos]
    if (char === '\\') { pos++; continue }
    if (char === '%') { while (pos < end && text[pos] !== '\n' && text[pos] !== '\r') pos++; continue }
    if (open === '[' && char === '{') braces++
    else if (open === '[' && char === '}' && braces) braces--
    else if (!braces && char === open) depth++
    else if (!braces && char === close && --depth === 0) return pos
  }
  return -1
}

/** Locate a literal argument without treating comments, optional notes or other keys as the key. */
function argumentRanges(text: string, from: number, to: number, command: string, name: string): Array<{ from: number; to: number }> {
  let pos = from + 1 + command.length
  if (text[pos] === '*') pos++
  pos = skipSpace(text, pos, to)
  while (text[pos] === '[') {
    const end = groupEnd(text, pos, to, '[', ']')
    if (end < 0) return []
    pos = skipSpace(text, end + 1, to)
  }
  const end = groupEnd(text, pos, to, '{', '}')
  if (end < 0) return []
  let clean = ''
  const offsets: number[] = []
  for (let i = pos + 1; i < end; i++) {
    if (text[i] === '%') {
      while (i < end && text[i] !== '\n' && text[i] !== '\r') i++
      if (text[i] === '\r' && text[i + 1] === '\n') i++
      while (text[i + 1] === ' ' || text[i + 1] === '\t') i++
      continue
    }
    clean += text[i]; offsets.push(i)
  }
  const multi = LATEX_CITE_COMMANDS.has(command) || command === 'cref' || command === 'Cref'
  const parts = multi ? clean.split(',') : [clean]
  const results: Array<{ from: number; to: number }> = []
  let base = 0
  for (const part of parts) {
    const left = part.length - part.trimStart().length
    const value = part.trim()
    if (value === name) {
      const first = base + left, last = first + value.length - 1
      // Replacing a name split across a comment would also erase that comment.
      if (offsets[last] - offsets[first] + 1 === value.length) results.push({ from: offsets[first], to: offsets[last] + 1 })
    }
    base += part.length + 1
  }
  return results
}

function details(file: RenameFile, from: number, to: number, command: string, definition: boolean, newName: string): RenameOccurrence {
  const start = file.text.lastIndexOf('\n', from - 1) + 1
  let end = file.text.indexOf('\n', to)
  if (end < 0) end = file.text.length
  const before = file.text.slice(start, end).replace(/\r$/, '')
  return { fileId: file.fileId, path: file.relativePath, from, to, line: file.text.slice(0, start).split('\n').length,
    column: from - start + 1, before, after: before.slice(0, from - start) + newName + before.slice(to - start), expected: file.text.slice(from, to), insert: newName, command, definition }
}

function occurrences(snapshot: RenameSnapshot, target: RenameTarget, newName: string): { hits: RenameOccurrence[]; missing: boolean } {
  const files = new Map(snapshot.files.map(file => [file.fileId, file]))
  const symbols: LatexSymbol[] = target.kind === 'label'
    ? [...snapshot.index.labels, ...snapshot.index.references.filter(item => item.kind === 'reference')]
    : snapshot.index.references.filter(item => item.kind === 'citation')
  const hits: RenameOccurrence[] = []
  const seen = new Set<string>()
  let missing = false
  for (const symbol of symbols) {
    if (symbol.name !== target.name || !snapshot.scope.has(symbol.fileId)) continue
    const file = files.get(symbol.fileId)
    if (!file) { missing = true; continue }
    const ranges = argumentRanges(file.text, symbol.from, symbol.to, symbol.command, symbol.name)
    if (!ranges.length) missing = true
    for (const range of ranges) {
      const key = `${symbol.fileId}:${range.from}:${range.to}`
      if (seen.has(key)) continue
      seen.add(key)
      hits.push(details(file, range.from, range.to, symbol.command, symbol.kind === 'label', newName))
    }
  }
  if (target.kind === 'citation') {
    for (const entry of snapshot.index.bibliography) {
      if (entry.key !== target.name || !snapshot.scope.has(entry.fileId)) continue
      const file = files.get(entry.fileId)
      if (!file || file.text.slice(entry.from, entry.to) !== target.name) { missing = true; continue }
      hits.push(details(file, entry.from, entry.to, `@${entry.type}`, true, newName))
    }
  }
  hits.sort((a, b) => a.path.localeCompare(b.path) || a.from - b.from)
  return { hits, missing }
}

export function targetAt(snapshot: RenameSnapshot, fileId: string, offset: number): RenameTarget | null {
  if (!snapshot.scope.has(fileId)) return null
  const targets: RenameTarget[] = []
  for (const symbol of [...snapshot.index.labels, ...snapshot.index.references]) {
    if (symbol.fileId !== fileId || offset < symbol.from || offset > symbol.to) continue
    const target: RenameTarget = { kind: symbol.kind === 'citation' ? 'citation' : 'label', name: symbol.name }
    const file = snapshot.files.find(item => item.fileId === fileId)!
    const ranges = argumentRanges(file.text, symbol.from, symbol.to, symbol.command, symbol.name)
    if (ranges.some(range => offset >= range.from && offset <= range.to)) return target
    targets.push(target)
  }
  for (const entry of snapshot.index.bibliography) {
    if (entry.fileId === fileId && offset >= entry.from && offset <= entry.to) return { kind: 'citation', name: entry.key }
  }
  const unique = targets.filter((target, i) => targets.findIndex(item => item.kind === target.kind && item.name === target.name) === i)
  return unique.length === 1 ? unique[0] : null
}

const warningCache = new WeakMap<RenameSnapshot, Map<string, string[]>>()

/** Identify simple custom command arguments for explicit review; never rewrite them automatically. */
function customWarnings(snapshot: RenameSnapshot, target: RenameTarget): string[] {
  const cacheKey = `${target.kind}\0${target.name}`
  const cached = warningCache.get(snapshot)?.get(cacheKey)
  if (cached) return cached
  const warnings: string[] = []
  const indexed = new Set(occurrences(snapshot, target, target.name).hits.map(hit => `${hit.fileId}:${hit.from}:${hit.to}`))
  for (const file of snapshot.files) {
    if (!snapshot.scope.has(file.fileId) || /\.bib$/i.test(file.relativePath)) continue
    const text = file.text
    for (let i = 0; i < text.length; i++) {
      if (text[i] === '%') { while (i < text.length && text[i] !== '\n' && text[i] !== '\r') i++; continue }
      if (text[i] !== '\\') continue
      const match = /^\\([A-Za-z@]+)/.exec(text.slice(i, i + 256))
      if (!match) { i++; continue }
      const command = match[1]
      if (command === 'verb') {
        let pos = i + match[0].length
        if (text[pos] === '*') pos++
        const delimiter = text[pos++]
        if (delimiter && !/\s/u.test(delimiter)) {
          const end = text.indexOf(delimiter, pos)
          if (end >= 0) { i = end; continue }
        }
      }
      if (command === 'begin') {
        const environment = /^\\begin\s*\{\s*(verbatim\*?|Verbatim|lstlisting|minted|comment)\s*\}/.exec(text.slice(i, i + 256))
        if (environment) {
          const closing = `\\end{${environment[1]}}`
          const end = text.indexOf(closing, i + environment[0].length)
          if (end >= 0) { i = end + closing.length - 1; continue }
        }
      }
      let pos = i + match[0].length
      if (text[pos] === '*') pos++
      pos = skipSpace(text, pos, text.length)
      while (text[pos] === '[') {
        const end = groupEnd(text, pos, Math.min(text.length, pos + 4096), '[', ']')
        if (end < 0) break
        pos = skipSpace(text, end + 1, text.length)
      }
      const end = groupEnd(text, pos, Math.min(text.length, pos + 4096), '{', '}')
      if (end < 0) continue
      const matching = argumentRanges(text, i, end + 1, command, target.name)
      const unindexed = matching.some(range => !indexed.has(`${file.fileId}:${range.from}:${range.to}`))
      const possible = text.slice(pos + 1, end).split(',').some(item => item.trim() === target.name)
      if (possible && (!knownCommands.has(command) || !matching.length || unindexed)) {
        const line = text.slice(0, i).split('\n').length
        warnings.push(`${file.relativePath}:${line} \\${command}{${target.name}}`)
      }
    }
  }
  const result = [...new Set(warnings)]
  const cache = warningCache.get(snapshot) ?? new Map<string, string[]>()
  cache.set(cacheKey, result)
  warningCache.set(snapshot, cache)
  return result
}

export function createRenamePlan(snapshot: RenameSnapshot, target: RenameTarget, newName: string): RenamePlan {
  const { hits, missing } = occurrences(snapshot, target, newName)
  const problems = [...snapshot.problems]
  if (!newName || /[\s,{}\\%#$"'()=]/u.test(newName)) problems.push('invalid-name')
  if (newName === target.name) problems.push('same-name')
  if (missing) problems.push('unrepresentable')
  const definitions = hits.filter(hit => hit.definition)
  if (definitions.length !== 1) problems.push(definitions.length ? 'duplicate-definition' : 'missing-definition')
  if (newName && newName !== target.name && occurrences(snapshot, { ...target, name: newName }, newName).hits.length) problems.push('name-conflict')
  for (const hit of hits) {
    const file = snapshot.files.find(item => item.fileId === hit.fileId)
    if (file?.readOnly) problems.push(`read-only:${file.relativePath}`)
  }
  const warnings = customWarnings(snapshot, target)
  for (const issue of snapshot.index.unresolved) {
    if (!snapshot.scope.has(issue.fileId) || !knownCommands.has(issue.command)) continue
    const file = snapshot.files.find(item => item.fileId === issue.fileId)
    warnings.push(`${file?.relativePath ?? issue.fileId} \\${issue.command}: ${issue.reason}`)
  }
  return { target, newName, occurrences: hits, problems: [...new Set(problems)], warnings: [...new Set(warnings)] }
}
