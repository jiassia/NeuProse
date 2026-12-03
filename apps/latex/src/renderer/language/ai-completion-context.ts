import type { EditorState } from '@codemirror/state'
import { hasLatexLocalCompletion } from './codemirror'
import { isLatexIgnored, latexStructure } from './structure'
import type { LatexProjectIndex, LatexSourceFile } from './project-index'
import { LATEX_CITE_COMMANDS, LATEX_REF_COMMANDS, LATEX_VERBATIM_ENVIRONMENTS } from './vocabulary'

export interface LatexAiSnapshot {
  prefix: string
  suffix: string
  context: string
  mode: 'source' | 'prose'
  /** 只有已核实索引完整时才使用这些键限制模型输出。 */
  knownReferences: { citations: ReadonlySet<string>; labels: ReadonlySet<string> } | null
}
export interface LatexAiContextInput {
  state: EditorState
  fileId: string
  rootId: string
  files: readonly LatexSourceFile[]
  index: LatexProjectIndex
  indexRevisions: ReadonlyMap<string, string>
  partial: boolean
  manual: boolean
  allowStaleFallback?: boolean
}

const codeEnvironments = new Set(['equation', 'align', 'alignat', 'gather', 'multline', 'flalign', 'math', 'displaymath', 'tabular', 'tabularx', 'array', 'matrix', 'pmatrix', 'bmatrix', 'cases', 'tikzpicture'])
const instructionComment = /(?:生成|写出|补全|编写|列出|创建|构造|推导|\b(?:generate|write|create|complete|construct)\b)/i

/** 返回 null 表示应等待更明确的输入或索引同步。 */
export function buildLatexAiSnapshot(input: LatexAiContextInput): LatexAiSnapshot | null {
  const { state, fileId, rootId, index } = input
  if (state.selection.ranges.length !== 1 || !state.selection.main.empty) return null
  const pos = state.selection.main.head
  if (hasLatexLocalCompletion(state, pos)) return null
  const line = state.doc.lineAt(pos)
  const beforeLine = state.sliceDoc(line.from, pos)
  const commentAt = findComment(beforeLine)
  const open: string[] = []
  for (const token of latexStructure(state.doc).environmentTokens) {
    if (token.to > pos) break
    if (token.kind === 'begin') open.push(token.name)
    else if (open.at(-1) === token.name) open.pop()
  }
  if (open.some(name => LATEX_VERBATIM_ENVIRONMENTS.has(name))) return null
  if (isLatexIgnored(state.doc, pos)) {
    // 仅允许明确的生成注释；逐字环境与普通注释不发送请求。
    if (commentAt < 0 || beforeLine.slice(0, commentAt).trim() || !instructionComment.test(beforeLine.slice(commentAt + 1))) return null
  }
  const before = state.sliceDoc(Math.max(0, pos - 12_000), pos)
  const after = state.sliceDoc(pos, Math.min(state.doc.length, pos + 4_000))
  if (!input.manual && !beforeLine.trim() && !/\\begin\s*\{[^{}]+\}\s*$/.test(before.slice(-300))) return null
  if (!input.manual && !before.trim()) return null

  // 一致性校验覆盖所有参与索引的文件，包括当前尚未保存的缓冲区。
  const files = new Map(input.files.map(file => [file.fileId, file]))
  const stale = [...input.indexRevisions].some(([id, rev]) => files.get(id)?.revision !== rev) ||
    input.files.some(file => input.indexRevisions.get(file.fileId) !== file.revision)
  if (stale && !input.allowStaleFallback) return null
  const trusted = !stale
  const scope = new Set<string>()
  const addClosure = (start: string) => {
    const queue = [start]
    while (queue.length) {
      const id = queue.pop()!
      if (scope.has(id)) continue
      scope.add(id)
      for (const edge of index.edges) if (edge.fileId === id && edge.targetFileId &&
        (edge.kind === 'source' || edge.kind === 'bibliography')) queue.push(edge.targetFileId)
    }
  }
  if (trusted && rootId && files.has(rootId)) addClosure(rootId)
  if (!scope.has(fileId)) { scope.clear(); if (trusted) addClosure(fileId); else scope.add(fileId) }
  const inCode = open.some(name => codeEnvironments.has(name.replace(/\*$/, ''))) || inInlineMath(before)
  const mode = inCode || commentAt >= 0 ? 'source' : 'prose'
  const parts: string[] = []
  const currentSection = trusted ? index.sections.filter(item => item.fileId === fileId && item.from <= pos).at(-1) : undefined
  if (currentSection) parts.push(`当前章节：${currentSection.title}`)
  if (open.length) parts.push(`当前环境：${open.slice(-5).join(' / ')}`)
  if (trusted) {
    const nearby = before.slice(-4_000) + after.slice(0, 1_000)
    const macros = index.macros.filter(item => scope.has(item.fileId) && files.get(item.fileId)?.revision === item.revision)
      .sort((a, b) => Number(nearby.includes(b.name)) - Number(nearby.includes(a.name)))
      .slice(0, 32)
    const definitions = macros.map(item => {
      const file = files.get(item.fileId)!
      const excerpt = macroExcerpt(file.text, item.from, item.to)
      return `${file.relativePath}: ${excerpt}`
    })
    if (definitions.length) parts.push(`项目宏定义：\n${definitions.join('\n')}`)
    const labels = [...new Set(index.labels.filter(item => scope.has(item.fileId) && files.get(item.fileId)?.revision === item.revision).map(item => item.name))]
    const citations = [...new Set(index.bibliography.filter(item => scope.has(item.fileId) && files.get(item.fileId)?.revision === item.revision).map(item => item.key))]
    if (labels.length) parts.push(`已有标签：${labels.slice(0, 80).join(', ')}`)
    if (citations.length) parts.push(`已有文献键：${citations.slice(0, 80).join(', ')}`)
    const uncertainDependencies = index.edges.some(edge => scope.has(edge.fileId) &&
      (edge.kind === 'source' || edge.kind === 'bibliography') && edge.status !== 'resolved')
    return { prefix: before, suffix: after, context: parts.join('\n').slice(0, 6_000), mode,
      knownReferences: index.complete && !input.partial && !uncertainDependencies ? { labels: new Set(labels), citations: new Set(citations) } : null }
  }
  return { prefix: before, suffix: after, context: parts.join('\n'), mode, knownReferences: null }
}

function macroExcerpt(text: string, from: number, nameEnd: number): string {
  const limit = Math.min(text.length, from + 600)
  let depth = 0, options = 0, body = false, comment = false
  for (let i = nameEnd; i < limit; i++) {
    const ch = text[i]
    if (comment) { if (ch === '\n') comment = false; continue }
    if (ch === '%') { comment = true; continue }
    if (ch === '\\') { i++; continue }
    if (!body && ch === '[') { options++; continue }
    if (!body && ch === ']' && options) { options--; continue }
    if (options) continue
    if (ch === '{') { body = true; depth++ }
    else if (ch === '}' && body && --depth === 0) return text.slice(from, i + 1).trim()
  }
  return text.slice(from, limit).trim() + (limit < text.length ? ' …' : '')
}

function findComment(text: string): number {
  for (let i = 0; i < text.length; i++) if (text[i] === '%') {
    let slashes = 0
    for (let j = i - 1; j >= 0 && text[j] === '\\'; j--) slashes++
    if (!(slashes % 2)) return i
  }
  return -1
}
function inInlineMath(text: string): boolean {
  let dollars = 0, parens = 0, brackets = 0
  for (const line of text.split('\n')) {
    const end = findComment(line)
    const clean = end < 0 ? line : line.slice(0, end)
    for (let i = 0; i < clean.length; i++) {
      if (clean[i] === '\\') {
        const next = clean[++i]
        if (next === '(') parens++
        else if (next === ')') parens = Math.max(0, parens - 1)
        else if (next === '[') brackets++
        else if (next === ']') brackets = Math.max(0, brackets - 1)
      } else if (clean[i] === '$') dollars++
    }
  }
  return !!(dollars % 2 || parens || brackets)
}

/** 去除接口外包装与明确重复的后缀，并拒绝未核实的引用。 */
export function normalizeLatexAiSuggestion(raw: string, snapshot: LatexAiSnapshot): string | null {
  if (!raw || raw.length > 24_000 || raw.includes('\0')) return null
  let text = raw.replace(/\r\n?/g, '\n')
  const fenced = /^\s*```(?:latex|tex)?[ \t]*\n([\s\S]*?)\n```\s*$/i.exec(text)
  if (fenced) text = fenced[1]
  if (/^\s*```/.test(text) || /^\s*(?:here(?:'s| is) (?:the|a)|以下是|当然[，,:：])/i.test(text)) return null
  const max = Math.min(text.length, snapshot.suffix.length, 2_048)
  const originalErrors = structuralErrors(snapshot.prefix + text + snapshot.suffix)
  let checks = 0
  for (let n = max; n > 0; n--) if (text.endsWith(snapshot.suffix.slice(0, n))) {
    if (++checks > 16) break
    const shortened = text.slice(0, -n)
    const errors = structuralErrors(snapshot.prefix + shortened + snapshot.suffix)
    // 相同的右花括号可能分别闭合新命令与已有命令，不能只按字符重合删除。
    if (errors.braces <= originalErrors.braces && errors.environments <= originalErrors.environments) {
      text = shortened
      break
    }
  }
  if (!text || !text.trim()) return null
  if (snapshot.knownReferences) {
    const command = /\\([A-Za-z@]+)\s*(?:\[[^\]]*\]\s*)?\{([^{}]*)\}/g
    for (const match of text.matchAll(command)) {
      const known = LATEX_CITE_COMMANDS.has(match[1]) ? snapshot.knownReferences.citations : LATEX_REF_COMMANDS.has(match[1]) ? snapshot.knownReferences.labels : null
      if (known && match[2].split(',').some(key => key.trim() && !known.has(key.trim()))) return null
    }
  }
  const baseline = structuralErrors(snapshot.prefix + snapshot.suffix)
  const combined = structuralErrors(snapshot.prefix + text + snapshot.suffix)
  if (combined.braces > baseline.braces || combined.environments > baseline.environments) return null
  return text
}

function structuralErrors(text: string): { braces: number; environments: number } {
  let depth = 0, unmatched = 0
  const environments: string[] = []
  let badEnvironments = 0
  for (const line of text.split('\n')) {
    const end = findComment(line)
    const clean = end < 0 ? line : line.slice(0, end)
    for (const match of clean.matchAll(/\\(begin|end)\s*\{\s*([^{}\s]+)\s*\}/g)) {
      if (match[1] === 'begin') environments.push(match[2])
      else if (environments.at(-1) === match[2]) environments.pop()
      else badEnvironments++
    }
    for (let i = 0; i < clean.length; i++) {
      if (clean[i] === '\\') { i++; continue }
      if (clean[i] === '{') depth++
      else if (clean[i] === '}') { if (depth) depth--; else unmatched++ }
    }
  }
  return { braces: unmatched + depth, environments: badEnvironments + environments.length }
}
