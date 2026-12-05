import { parseBibTex, type BibTexEntry } from './bibtex'
import {
  LATEX_CITE_COMMANDS,
  LATEX_REF_COMMANDS,
  LATEX_SECTION_LEVELS,
  LATEX_VERBATIM_ENVIRONMENTS,
} from './vocabulary'

/** 语言层只索引项目已授权的缓冲区。 */
export interface LatexSourceFile {
  fileId: string
  relativePath: string
  revision: string
  text: string
}

export interface LatexLocation {
  fileId: string
  revision: string
  /** UTF-16 code-unit offsets, as used by CodeMirror. */
  from: number
  to: number
}
export interface LatexSection extends LatexLocation {
  command: string
  title: string
  level: number
}
export type LatexEdgeKind = 'source' | 'graphic' | 'bibliography'
export interface LatexEdge extends LatexLocation {
  command: string
  kind: LatexEdgeKind
  target: string
  targetFileId?: string
  status: 'resolved' | 'not-indexed' | 'dynamic' | 'invalid' | 'ambiguous'
  /** Heuristic path basis; TeX resolves input from the build's working directory. */
  resolutionBasis?: 'project' | 'source' | 'both'
}
export interface LatexMacro extends LatexLocation {
  name: string
  command: string
}
export interface LatexSymbol extends LatexLocation {
  name: string
  command: string
  kind: 'label' | 'reference' | 'citation'
}
export interface LatexRootCandidate extends LatexLocation {
  reason: 'magic-comment' | 'document'
  fromFileId?: string
  includesSource?: boolean
  directiveFrom?: number
  directiveTo?: number
}
export interface LatexUnresolved extends LatexLocation {
  command: string
  reason:
    | 'dynamic'
    | 'incomplete'
    | 'not-indexed'
    | 'invalid'
    | 'ambiguous'
    | 'cycle'
    | 'limit'
    | 'cancelled'
  value?: string
}
export interface LatexBibliographyEntry extends LatexLocation, BibTexEntry {
  relativePath: string
}
export interface LatexProjectIndex {
  bibliography: LatexBibliographyEntry[]
  sections: LatexSection[]
  edges: LatexEdge[]
  macros: LatexMacro[]
  labels: LatexSymbol[]
  references: LatexSymbol[]
  rootCandidates: LatexRootCandidate[]
  unresolved: LatexUnresolved[]
  /** Source cycles repeat their first file ID at the end. */
  cycles: string[][]
  complete: boolean
}
export interface LatexIndexOptions {
  maxFiles?: number
  maxDocumentLength?: number
  maxTotalLength?: number
  maxDepth?: number
  maxDurationMs?: number
  maxEntries?: number
  signal?: AbortSignal
}

const sectionLevels = LATEX_SECTION_LEVELS
const edgeKinds: Record<string, LatexEdgeKind> = {
  input: 'source',
  include: 'source',
  subfile: 'source',
  includegraphics: 'graphic',
  bibliography: 'bibliography',
  addbibresource: 'bibliography',
}
const referenceCommands = LATEX_REF_COMMANDS
const citationCommands = LATEX_CITE_COMMANDS
const macroCommands = new Set([
  'newcommand',
  'renewcommand',
  'providecommand',
  'DeclareRobustCommand',
  'DeclareMathOperator',
])
const plainMacroCommands = new Set(['def', 'gdef', 'edef', 'xdef'])
const verbatimEnvironments = LATEX_VERBATIM_ENVIRONMENTS

interface Group {
  value: string
  end: number
  closed: boolean
  tooDeep: boolean
}
interface PendingEdge extends LatexEdge {
  sourcePath: string
}
interface PendingRoot extends LatexLocation {
  sourcePath: string
  target: string
}
type ScanTarget = 'bibliography' | 'sections' | 'macros' | 'labels' | 'references' |
  'rootCandidates' | 'unresolved' | 'pendingEdges' | 'pendingRoots'
interface ScanEvent { target: ScanTarget; item: unknown }
interface CachedScan { file: LatexSourceFile; maxDepth: number; events: ScanEvent[] }
export interface LatexIndexStats { parsedFiles: number; reusedFiles: number }

/** 保留文件解析结果；路径关系和根文件仍按每次输入的完整文件集重新计算。 */
export class LatexProjectIndexer {
  private cache = new Map<string, CachedScan>()
  private counts: LatexIndexStats = { parsedFiles: 0, reusedFiles: 0 }

  get stats(): LatexIndexStats { return { ...this.counts } }

  index(files: readonly LatexSourceFile[], options: LatexIndexOptions = {}): LatexProjectIndex {
    this.counts = { parsedFiles: 0, reusedFiles: 0 }
    return scanLatexProject(files, options, this.cache, this.counts)
  }

  clear(): void { this.cache.clear() }
}

function bounded(value: number | undefined, fallback: number, upper: number): number {
  return Number.isFinite(value) ? Math.max(0, Math.min(upper, Math.floor(value!))) : fallback
}
function isLetter(char: string | undefined): boolean {
  return char !== undefined && /[A-Za-z@]/.test(char)
}
function readControl(text: string, from: number): { name: string; end: number } {
  let end = from + 1
  if (isLetter(text[end])) {
    while (isLetter(text[end])) end++
  } else if (end < text.length) end++
  return { name: text.slice(from + 1, end), end }
}
function uncomment(value: string): string {
  let output = ''
  for (let i = 0; i < value.length; i++) {
    if (value[i] === '\\' && i + 1 < value.length) {
      output += value[i] + value[++i]
    } else if (value[i] === '%') {
      while (i < value.length && value[i] !== '\n' && value[i] !== '\r') i++
      if (value[i] === '\r' && value[i + 1] === '\n') i++
      while (value[i + 1] === ' ' || value[i + 1] === '\t') i++
    } else output += value[i]
  }
  return output
}
function literal(value: string): boolean {
  if (!value || /[\\{}#$]/.test(value)) return false
  for (let index = 0; index < value.length; index++) {
    if (value.charCodeAt(index) < 32) return false
  }
  return true
}
function normalizePath(path: string): string | undefined {
  const normalized = path.replace(/\\/g, '/')
  if (
    !normalized ||
    normalized.startsWith('/') ||
    /^[A-Za-z]:/.test(normalized) ||
    normalized.startsWith('~')
  )
    return undefined
  const parts: string[] = []
  for (const part of normalized.split('/')) {
    if (!part || part === '.') continue
    if (part === '..') {
      if (!parts.length) return undefined
      parts.pop()
    } else parts.push(part)
  }
  return parts.length ? parts.join('/') : undefined
}
export function resolveLatexDependency(
  fromPath: string,
  target: string,
  kind: LatexEdgeKind,
  paths: Map<string, string[]>,
  magicRoot = false,
): { status: LatexEdge['status']; fileId?: string; basis?: LatexEdge['resolutionBasis'] } {
  if (!literal(target)) return { status: 'dynamic' }
  const source = normalizePath(fromPath)
  if (
    !source ||
    target.startsWith('/') ||
    target.startsWith('\\') ||
    /^[A-Za-z]:/.test(target) ||
    target.startsWith('~')
  )
    return { status: 'invalid' }
  const slash = source.lastIndexOf('/')
  const local = normalizePath((slash < 0 ? '' : source.slice(0, slash + 1)) + target)
  const project = magicRoot ? undefined : normalizePath(target)
  if (!local && !project) return { status: 'invalid' }
  const extensions =
    kind === 'source'
      ? ['.tex']
      : kind === 'bibliography'
        ? ['.bib']
        : ['.pdf', '.png', '.jpg', '.jpeg', '.eps']
  const matches = (path: string | undefined): string[] => {
    if (!path) return []
    const exact = paths.get(path)
    if (exact?.length) return exact
    return /\.[^/]+$/.test(path)
      ? []
      : extensions.flatMap((extension) => paths.get(path + extension) ?? [])
  }
  const fromProject = matches(project)
  const fromSource = matches(local)
  const ids = [...new Set([...fromProject, ...fromSource])]
  if (ids.length > 1) return { status: 'ambiguous' }
  if (ids.length === 1) {
    return {
      status: 'resolved',
      fileId: ids[0],
      basis:
        fromProject.length && fromSource.length
          ? 'both'
          : fromProject.length
            ? 'project'
            : 'source',
    }
  }
  return { status: 'not-indexed' }
}

/** Never reads disk; a target outside the supplied buffers is not-indexed. */
export function indexLatexProject(
  files: readonly LatexSourceFile[],
  options: LatexIndexOptions = {},
): LatexProjectIndex {
  return scanLatexProject(files, options)
}

function scanLatexProject(
  files: readonly LatexSourceFile[],
  options: LatexIndexOptions,
  cache?: Map<string, CachedScan>,
  counts?: LatexIndexStats,
): LatexProjectIndex {
  const result: LatexProjectIndex = {
    bibliography: [],
    sections: [],
    edges: [],
    macros: [],
    labels: [],
    references: [],
    rootCandidates: [],
    unresolved: [],
    cycles: [],
    complete: true,
  }
  const maxFiles = bounded(options.maxFiles, 256, 1024)
  const maxDocumentLength = bounded(options.maxDocumentLength, 2_000_000, 8_000_000)
  const maxTotalLength = bounded(options.maxTotalLength, 8_000_000, 32_000_000)
  const maxDepth = bounded(options.maxDepth, 48, 128)
  const maxEntries = bounded(options.maxEntries, 10_000, 50_000)
  const deadline = Date.now() + bounded(options.maxDurationMs, 1000, 5000)
  const pendingEdges: PendingEdge[] = []
  const pendingRoots: PendingRoot[] = []
  const scanTargets: Record<ScanTarget, unknown[]> = {
    bibliography: result.bibliography, sections: result.sections, macros: result.macros,
    labels: result.labels, references: result.references, rootCandidates: result.rootCandidates,
    unresolved: result.unresolved, pendingEdges, pendingRoots,
  }
  const targetNames = cache ? new Map(Object.entries(scanTargets).map(([key, value]) => [value, key as ScanTarget])) : null
  let recording: ScanEvent[] | null = null
  const paths = new Map<string, string[]>()
  const indexedFiles = files.slice(0, maxFiles)
  if (cache) {
    const present = new Set(indexedFiles.map(file => file.fileId))
    if (present.size !== indexedFiles.length) {
      cache.clear()
      cache = undefined
    } else {
      for (const id of cache.keys()) if (!present.has(id)) cache.delete(id)
    }
  }
  for (const file of indexedFiles) {
    const path = normalizePath(file.relativePath)
    if (path) paths.set(path, [...(paths.get(path) ?? []), file.fileId])
  }
  let totalLength = 0
  let stopped = false
  let outputLimited = false
  let entryCount = 0
  let lastLocation: LatexLocation | undefined
  const emit = <T>(items: T[], item: T): boolean => {
    if (entryCount >= maxEntries) {
      outputLimited = true
      result.complete = false
      stopped = true
      return false
    }
    items.push(item)
    const target = recording && targetNames?.get(items)
    if (target) recording!.push({ target, item })
    entryCount++
    return true
  }
  let ticks = 0
  const shouldStop = () => {
    if (stopped) return true
    if ((++ticks & 1023) !== 0) return false
    stopped = !!options.signal?.aborted || Date.now() > deadline
    return stopped
  }

  for (const file of indexedFiles) {
    const location = (from: number, to: number): LatexLocation => ({
      fileId: file.fileId,
      revision: file.revision,
      from,
      to,
    })
    lastLocation = location(0, 0)
    const issue = (
      command: string,
      reason: LatexUnresolved['reason'],
      from: number,
      to: number,
      value?: string,
    ) => {
      emit(result.unresolved, {
        ...location(from, to),
        command,
        reason,
        ...(value === undefined ? {} : { value }),
      })
      if (reason === 'limit' || reason === 'cancelled') result.complete = false
    }
    if (options.signal?.aborted || Date.now() > deadline || stopped) {
      issue('index', options.signal?.aborted ? 'cancelled' : 'limit', 0, 0)
      result.complete = false
      break
    }
    const available = Math.max(0, Math.min(maxDocumentLength, maxTotalLength - totalLength))
    const text = file.text.slice(0, available)
    totalLength += text.length
    if (text.length < file.text.length) {
      result.complete = false
      issue('index', 'limit', text.length, text.length)
    }
    if (!text.length && file.text.length) continue
    const previous = cache?.get(file.fileId)
    if (previous && text.length === file.text.length && previous.maxDepth === maxDepth &&
        previous.file.relativePath === file.relativePath && previous.file.revision === file.revision &&
        previous.file.text === file.text) {
      if (counts) counts.reusedFiles++
      for (const event of previous.events) {
        if (shouldStop() || !emit(scanTargets[event.target], event.item)) break
      }
      if (stopped) {
        result.complete = false
        issue('index', options.signal?.aborted ? 'cancelled' : 'limit', 0, 0)
        break
      }
      continue
    }
    if (counts) counts.parsedFiles++
    recording = cache && text.length === file.text.length && result.complete ? [] : null
    const finishFile = () => {
      if (recording && cache && result.complete && !stopped) {
        cache.set(file.fileId, { file: { ...file }, maxDepth, events: recording })
      }
      recording = null
    }
    if (/\.bib$/i.test(file.relativePath)) {
      const entries = parseBibTex(text, { maxEntries: maxEntries - entryCount + 1, shouldStop })
      for (const entry of entries) {
        if (
          !emit(result.bibliography, {
            ...location(entry.from, entry.to),
            ...entry,
            relativePath: file.relativePath,
          })
        )
          break
      }
      if (stopped) {
        recording = null
        issue('index', options.signal?.aborted ? 'cancelled' : 'limit', 0, 0)
        result.complete = false
        break
      }
      finishFile()
      continue
    }

    const skipIgnored = (start: number): number => {
      let cursor = start
      while (cursor < text.length && !shouldStop()) {
        if (/\s/.test(text[cursor])) cursor++
        else if (text[cursor] === '%') {
          while (
            cursor < text.length &&
            text[cursor] !== '\n' &&
            text[cursor] !== '\r' &&
            !shouldStop()
          )
            cursor++
        } else break
      }
      return cursor
    }
    const readGroup = (start: number, open = '{', close = '}'): Group | undefined => {
      const from = skipIgnored(start)
      if (text[from] !== open) return undefined
      let depth = 1
      let braces = 0
      let cursor = from + 1
      while (cursor < text.length && !shouldStop()) {
        const char = text[cursor]
        if (char === '\\') cursor = readControl(text, cursor).end
        else if (char === '%') {
          while (
            cursor < text.length &&
            text[cursor] !== '\n' &&
            text[cursor] !== '\r' &&
            !shouldStop()
          )
            cursor++
        } else {
          if (open === '[' && char === '{') braces++
          else if (open === '[' && char === '}' && braces) braces--
          else if (!braces && char === open) depth++
          else if (!braces && char === close && --depth === 0) {
            return {
              value: uncomment(text.slice(from + 1, cursor)),
              end: cursor + 1,
              closed: true,
              tooDeep: false,
            }
          }
          if (depth + braces > maxDepth)
            return { value: '', end: text.length, closed: false, tooDeep: true }
          cursor++
        }
      }
      return { value: '', end: cursor, closed: false, tooDeep: false }
    }
    const groupFor = (start: number, command: string, commandFrom: number): Group | undefined => {
      const group = readGroup(start)
      if (!group) issue(command, 'incomplete', commandFrom, Math.min(text.length, start))
      else if (!group.closed)
        issue(command, group.tooDeep || stopped ? 'limit' : 'incomplete', commandFrom, group.end)
      return group
    }
    const skipOptionals = (start: number): { end: number; failed: boolean; tooDeep?: boolean } => {
      let end = start
      for (let count = 0; count < 3; count++) {
        const next = skipIgnored(end)
        if (text[next] !== '[') break
        const group = readGroup(next, '[', ']')!
        end = group.end
        if (!group.closed) return { end, failed: true, tooDeep: group.tooDeep }
      }
      return { end, failed: false }
    }
    const documentRoot = (from: number, to: number) => {
      if (
        !result.rootCandidates.some(
          (candidate) => candidate.fileId === file.fileId && candidate.reason === 'document',
        )
      ) {
        emit(result.rootCandidates, { ...location(from, to), reason: 'document' })
      }
    }

    let cursor = 0
    while (cursor < text.length && !shouldStop()) {
      if (text[cursor] === '%') {
        const commentFrom = cursor
        while (
          cursor < text.length &&
          text[cursor] !== '\n' &&
          text[cursor] !== '\r' &&
          !shouldStop()
        )
          cursor++
        const lineStart =
          Math.max(
            text.lastIndexOf('\n', commentFrom - 1),
            text.lastIndexOf('\r', commentFrom - 1),
          ) + 1
        const match = /^%\s*!TEX\s+root\s*=\s*(.*?)\s*$/i.exec(text.slice(commentFrom, cursor))
        if (match && /^\s*$/.test(text.slice(lineStart, commentFrom))) {
          if (match[1])
            emit(pendingRoots, {
              ...location(commentFrom, cursor),
              sourcePath: file.relativePath,
              target: match[1],
            })
          else issue('root', 'incomplete', commentFrom, cursor)
        }
        continue
      }
      if (text[cursor] !== '\\') {
        cursor++
        continue
      }
      const from = cursor
      const control = readControl(text, cursor)
      const command = control.name
      cursor = control.end
      if (command === 'verb') {
        if (text[cursor] === '*') cursor++
        const delimiter = text[cursor]
        if (!delimiter || /\s/.test(delimiter)) {
          issue(command, 'incomplete', from, cursor)
          continue
        }
        cursor++
        while (
          cursor < text.length &&
          text[cursor] !== delimiter &&
          text[cursor] !== '\n' &&
          text[cursor] !== '\r' &&
          !shouldStop()
        )
          cursor++
        if (text[cursor] === delimiter) cursor++
        else issue(command, 'incomplete', from, cursor)
        continue
      }
      if (command === 'begin') {
        const group = readGroup(cursor)
        if (!group) continue
        cursor = group.end
        if (!group.closed) {
          issue(command, group.tooDeep ? 'limit' : 'incomplete', from, cursor)
          continue
        }
        const environment = group.value.trim()
        if (environment === 'document') documentRoot(from, cursor)
        if (verbatimEnvironments.has(environment)) {
          const escaped = environment.replace('*', '\\*')
          const close = new RegExp('\\\\end\\s*\\{\\s*' + escaped + '\\s*\\}', 'g')
          close.lastIndex = cursor
          const match = close.exec(text)
          if (match) cursor = close.lastIndex
          else {
            issue(command, 'incomplete', from, text.length, environment)
            cursor = text.length
          }
        }
        continue
      }
      if (command === 'documentclass') {
        documentRoot(from, cursor)
        continue
      }
      if (Object.hasOwn(sectionLevels, command)) {
        if (text[cursor] === '*') cursor++
        const optional = skipOptionals(cursor)
        cursor = optional.end
        if (optional.failed) {
          issue(command, optional.tooDeep ? 'limit' : 'incomplete', from, cursor)
          continue
        }
        const group = groupFor(cursor, command, from)
        if (!group) continue
        cursor = group.end
        if (group.closed)
          emit(result.sections, {
            ...location(from, group.end),
            command,
            title: group.value.trim().replace(/\s+/g, ' '),
            level: sectionLevels[command],
          })
        continue
      }
      if (macroCommands.has(command) || plainMacroCommands.has(command)) {
        if (text[cursor] === '*') cursor++
        let start = skipIgnored(cursor)
        let name = ''
        if (text[start] === '{') {
          const group = groupFor(start, command, from)!
          cursor = group.end
          if (!group.closed) continue
          const match = /^\s*\\([A-Za-z@]+|[^A-Za-z\s])\s*$/.exec(group.value)
          if (match) name = '\\' + match[1]
        } else if (text[start] === '\\') {
          const controlName = readControl(text, start)
          name = '\\' + controlName.name
          cursor = controlName.end
        }
        if (!name || name === '\\') {
          issue(command, 'dynamic', from, cursor)
          continue
        }
        emit(result.macros, { ...location(from, cursor), name, command })
        if (plainMacroCommands.has(command)) {
          start = skipIgnored(cursor)
          while (
            start < text.length &&
            text[start] !== '{' &&
            text[start] !== '\n' &&
            !shouldStop()
          )
            start++
          cursor = start
        } else {
          const optional = skipOptionals(cursor)
          cursor = optional.end
          if (optional.failed) {
            issue(command, optional.tooDeep ? 'limit' : 'incomplete', from, cursor)
            continue
          }
        }
        const body = readGroup(cursor)
        if (body) {
          cursor = body.end
          if (!body.closed) issue(command, body.tooDeep ? 'limit' : 'incomplete', from, cursor)
        } else issue(command, 'incomplete', from, cursor)
        continue
      }
      const edgeKind = Object.hasOwn(edgeKinds, command) ? edgeKinds[command] : undefined
      const symbolKind =
        command === 'label'
          ? 'label'
          : referenceCommands.has(command)
            ? 'reference'
            : citationCommands.has(command)
              ? 'citation'
              : undefined
      if (!edgeKind && !symbolKind) continue
      if (text[cursor] === '*') cursor++
      const optional = skipOptionals(cursor)
      cursor = optional.end
      if (optional.failed) {
        issue(command, optional.tooDeep ? 'limit' : 'incomplete', from, cursor)
        continue
      }
      let group = readGroup(cursor)
      if (!group && command === 'input') {
        const start = skipIgnored(cursor)
        let end = start
        while (end < text.length && !/[\s%{}]/.test(text[end]) && !shouldStop()) end++
        if (end > start)
          group = { value: text.slice(start, end), end, closed: true, tooDeep: false }
      }
      if (!group) {
        issue(command, 'incomplete', from, cursor)
        continue
      }
      cursor = group.end
      if (!group.closed) {
        issue(command, group.tooDeep ? 'limit' : 'incomplete', from, cursor)
        continue
      }
      const value = group.value.trim()
      if (!literal(value)) {
        issue(command, value ? 'dynamic' : 'incomplete', from, cursor, value)
        continue
      }
      const values =
        command === 'bibliography' ||
        symbolKind === 'citation' ||
        command === 'cref' ||
        command === 'Cref'
          ? value.split(',').map((item) => item.trim())
          : [value]
      for (const item of values) {
        if (!item) {
          issue(command, 'incomplete', from, cursor, item)
          continue
        }
        if (edgeKind) {
          emit(pendingEdges, {
            ...location(from, cursor),
            sourcePath: file.relativePath,
            command,
            kind: edgeKind,
            target: item,
            status: 'not-indexed',
          })
        } else if (symbolKind) {
          const symbol: LatexSymbol = {
            ...location(from, cursor),
            command,
            kind: symbolKind,
            name: item,
          }
          if (symbolKind === 'label') emit(result.labels, symbol)
          else emit(result.references, symbol)
        }
      }
    }
    if (stopped) {
      recording = null
      result.complete = false
      issue('index', options.signal?.aborted ? 'cancelled' : 'limit', cursor, cursor)
      break
    }
    finishFile()
  }
  if (files.length > maxFiles) {
    result.complete = false
    const file = files[maxFiles]
    emit(result.unresolved, {
      fileId: file.fileId,
      revision: file.revision,
      from: 0,
      to: 0,
      command: 'index',
      reason: 'limit',
    })
  }

  for (const edge of pendingEdges) {
    const resolved = resolveLatexDependency(edge.sourcePath, edge.target, edge.kind, paths)
    const { sourcePath: _sourcePath, ...publicEdge } = edge
    publicEdge.status = resolved.status
    if (resolved.fileId) publicEdge.targetFileId = resolved.fileId
    if (resolved.basis) publicEdge.resolutionBasis = resolved.basis
    result.edges.push(publicEdge)
    if (resolved.status !== 'resolved') {
      emit(result.unresolved, {
        fileId: edge.fileId,
        revision: edge.revision,
        from: edge.from,
        to: edge.to,
        command: edge.command,
        reason: resolved.status,
        value: edge.target,
      })
    }
  }

  const adjacency = new Map<string, string[]>()
  for (const edge of result.edges) {
    if (edge.kind === 'source' && edge.targetFileId) {
      const targets = adjacency.get(edge.fileId)
      if (targets) targets.push(edge.targetFileId)
      else adjacency.set(edge.fileId, [edge.targetFileId])
    }
  }
  const visited = new Set<string>()
  const active = new Set<string>()
  const stack: string[] = []
  const cycleKeys = new Set<string>()
  const visit = (id: string) => {
    if (active.has(id)) {
      const cycle = [...stack.slice(stack.indexOf(id)), id]
      const key = cycle.slice(0, -1).sort().join('\u0000')
      if (!cycleKeys.has(key)) {
        cycleKeys.add(key)
        emit(result.cycles, cycle)
      }
      return
    }
    if (visited.has(id)) return
    active.add(id)
    stack.push(id)
    for (const next of adjacency.get(id) ?? []) visit(next)
    stack.pop()
    active.delete(id)
    visited.add(id)
  }
  for (const file of indexedFiles) visit(file.fileId)

  const rootTargets = new Map<string, { root: PendingRoot; targetId: string }>()
  for (const root of pendingRoots) {
    const resolved = resolveLatexDependency(root.sourcePath, root.target, 'source', paths, true)
    if (!resolved.fileId) {
      emit(result.unresolved, {
        fileId: root.fileId,
        revision: root.revision,
        from: root.from,
        to: root.to,
        command: 'root',
        reason: resolved.status === 'resolved' ? 'not-indexed' : resolved.status,
        value: root.target,
      })
    } else rootTargets.set(root.fileId, { root, targetId: resolved.fileId })
  }
  const includes = (start: string, wanted: string): boolean => {
    const queue = [start]
    const seen = new Set<string>()
    while (queue.length) {
      const id = queue.pop()!
      if (id === wanted) return true
      if (seen.has(id)) continue
      seen.add(id)
      queue.push(...(adjacency.get(id) ?? []))
    }
    return false
  }
  for (const { root, targetId } of rootTargets.values()) {
    let target = targetId
    const seen = new Set([root.fileId])
    while (rootTargets.has(target) && !seen.has(target)) {
      seen.add(target)
      target = rootTargets.get(target)!.targetId
    }
    if (seen.has(target)) {
      emit(result.unresolved, {
        fileId: root.fileId,
        revision: root.revision,
        from: root.from,
        to: root.to,
        command: 'root',
        reason: 'cycle',
        value: root.target,
      })
      continue
    }
    const targetFile = indexedFiles.find((file) => file.fileId === target)
    if (targetFile) {
      emit(result.rootCandidates, {
        fileId: target,
        revision: targetFile.revision,
        from: 0,
        to: 0,
        reason: 'magic-comment',
        fromFileId: root.fileId,
        directiveFrom: root.from,
        directiveTo: root.to,
        includesSource: includes(target, root.fileId),
      })
    }
  }
  if (outputLimited && lastLocation) {
    result.unresolved.push({ ...lastLocation, command: 'index', reason: 'limit' })
  }
  return result
}
