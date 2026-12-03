import type { Text } from '@codemirror/state'
import { LATEX_SECTION_LEVELS, LATEX_VERBATIM_ENVIRONMENTS } from './vocabulary'

interface Range {
  from: number
  to: number
}
interface EnvironmentToken extends Range {
  kind: 'begin' | 'end'
  name: string
}
interface SectionToken {
  line: number
  level: number
}
export interface LatexFormula extends Range {
  bodyFrom: number
  bodyTo: number
  displayMode: boolean
}
interface Structure {
  ignored: Range[]
  environmentTokens: EnvironmentToken[]
  folds: Map<number, Range>
  formulas: LatexFormula[]
  bounded: boolean
}

const SCAN_LIMIT = 1_000_000
export const MAX_FORMULA_LENGTH = 1024
const cache = new WeakMap<Text, Structure>()
const controlPattern = /\\([A-Za-z@]+|[^\r\n])/gy
const envPattern = /[ \t]*\{[ \t]*([A-Za-z][A-Za-z0-9@*_.:-]*)[ \t]*\}/gy
const mathEnvironments = new Set([
  'equation',
  'align',
  'alignat',
  'gather',
  'multline',
  'flalign',
  'displaymath',
  'math',
])

function buildStructure(doc: Text): Structure {
  const text = doc.sliceString(0, Math.min(doc.length, SCAN_LIMIT))
  const result: Structure = {
    ignored: [],
    environmentTokens: [],
    folds: new Map(),
    formulas: [],
    bounded: text.length < doc.length,
  }
  const environments: EnvironmentToken[] = []
  const sections: SectionToken[] = []
  let documentEnd: number | undefined
  let math: { from: number; bodyFrom: number; close: string; displayMode: boolean } | undefined
  const setFold = (line: number, to: number) => {
    const from = doc.line(line).to
    if (to > from && (result.folds.get(line)?.to ?? 0) < to) result.folds.set(line, { from, to })
  }
  let pos = 0
  while (pos < text.length) {
    const at = pos++
    const ch = text[at]
    let delimiter: string | undefined
    if (ch === '%') {
      const line = doc.lineAt(at)
      pos = line.to
      // 包含行尾光标，但不遮挡下一行。
      result.ignored.push({ from: at, to: Math.min(line.to + 1, doc.length + 1) })
      if (math) math = undefined
    } else if (ch === '\\') {
      controlPattern.lastIndex = at
      const match = controlPattern.exec(text)
      if (!match) continue
      const command = match[1]
      pos = controlPattern.lastIndex
      if (command === 'verb') {
        const line = doc.lineAt(pos)
        if (text[pos] === '*') pos++
        const marker = text[pos]
        if (marker && !/\s/.test(marker)) {
          const end = text.indexOf(marker, pos + 1)
          pos = end >= 0 && end < line.to ? end + 1 : line.to
          result.ignored.push({ from: at, to: end >= 0 && end < line.to ? pos : pos + 1 })
        }
        continue
      }
      if (Object.hasOwn(LATEX_SECTION_LEVELS, command) && !math) {
        sections.push({ line: doc.lineAt(at).number, level: LATEX_SECTION_LEVELS[command] })
      }
      if (command === 'begin' || command === 'end') {
        envPattern.lastIndex = pos
        const args = envPattern.exec(text)
        if (!args) continue
        pos = envPattern.lastIndex
        const name = args[1]
        const token = { kind: command, name, from: at, to: pos } as const
        result.environmentTokens.push(token)
        if (command === 'end' && name === 'document') documentEnd ??= at
        if (command === 'begin' && LATEX_VERBATIM_ENVIRONMENTS.has(name)) {
          // 优先使用独立的结束行；兼容旧项目索引允许的同一行结束标签。
          const escaped = name.replace('*', '\\*')
          const close = `\\\\end[ \\t]*\\{[ \\t]*${escaped}[ \\t]*\\}`
          const sameLine = new RegExp(close).exec(text.slice(pos, doc.lineAt(pos).to))
          const closePattern = new RegExp(`^[ \\t]*${close}[ \\t]*(?:%[^\\r\\n]*)?$`, 'gm')
          closePattern.lastIndex = pos
          const end = sameLine ?? closePattern.exec(text)
          if (!end) {
            result.ignored.push({ from: pos, to: text.length + 1 })
            break
          }
          const endFrom = (sameLine ? pos : 0) + end.index
          const endTo = endFrom + end[0].length
          result.ignored.push({ from: pos, to: endFrom })
          result.environmentTokens.push({ kind: 'end', name, from: endFrom, to: endTo })
          setFold(doc.lineAt(at).number, endFrom)
          pos = endTo
          continue
        }
        if (command === 'begin') environments.push(token)
        else if (environments.at(-1)?.name === name) {
          const start = environments.pop()!
          const line = doc.lineAt(at)
          setFold(
            doc.lineAt(start.from).number,
            /^[ \t]*$/.test(text.slice(line.from, at)) ? line.from : at,
          )
        }
        if (mathEnvironments.has(name.replace(/\*$/, ''))) delimiter = `\\${command}{${name}}`
      } else if ('()[]'.includes(command)) delimiter = `\\${command}`
    } else if (ch === '$') {
      if (text[pos] === '$') pos++
      delimiter = text.slice(at, pos)
    }
    if (math && at - math.bodyFrom > MAX_FORMULA_LENGTH) math = undefined
    if (!delimiter) continue
    if (math?.close === delimiter) {
      if (at > math.bodyFrom && at - math.bodyFrom <= MAX_FORMULA_LENGTH) {
        result.formulas.push({
          from: math.from,
          to: pos,
          bodyFrom: math.bodyFrom,
          bodyTo: at,
          displayMode: math.displayMode,
        })
      }
      math = undefined
    } else if (!math) {
      const close =
        delimiter === '\\('
          ? '\\)'
          : delimiter === '\\['
            ? '\\]'
            : delimiter === '$' || delimiter === '$$'
              ? delimiter
              : delimiter.startsWith('\\begin')
                ? delimiter.replace('begin', 'end')
                : undefined
      if (close)
        math = {
          from: at,
          bodyFrom: pos,
          close,
          displayMode: delimiter !== '$' && delimiter !== '\\(' && delimiter !== '\\begin{math}',
        }
    }
  }
  const next: SectionToken[] = []
  for (let index = sections.length - 1; index >= 0; index--) {
    const section = sections[index]
    while (next.length && next.at(-1)!.level > section.level) next.pop()
    const following = next.at(-1)
    const end = following
      ? doc.line(Math.max(1, following.line - 1)).to
      : documentEnd !== undefined && documentEnd >= doc.line(section.line).to
        ? documentEnd
        : result.bounded
          ? undefined
          : doc.length
    if (end !== undefined) setFold(section.line, end)
    next.push(section)
  }
  return result
}

export function latexStructure(doc: Text): Structure {
  let value = cache.get(doc)
  if (!value) {
    value = buildStructure(doc)
    cache.set(doc, value)
  }
  return value
}

function rangeAt<T extends Range>(ranges: readonly T[], pos: number): T | undefined {
  let lo = 0
  let hi = ranges.length
  while (lo < hi) {
    const mid = (lo + hi) >>> 1
    if (ranges[mid].from <= pos) lo = mid + 1
    else hi = mid
  }
  const range = ranges[lo - 1]
  return range && pos < range.to ? range : undefined
}

export function isLatexIgnored(doc: Text, pos: number): boolean {
  return pos >= SCAN_LIMIT || !!rangeAt(latexStructure(doc).ignored, pos)
}

export function latexFormulaAt(doc: Text, pos: number): LatexFormula | undefined {
  return rangeAt(latexStructure(doc).formulas, pos)
}

export function latexFoldAt(doc: Text, lineFrom: number): Range | null {
  return latexStructure(doc).folds.get(doc.lineAt(lineFrom).number) ?? null
}

export function hasFollowingEnvironmentEnd(doc: Text, pos: number, name: string): boolean {
  const structure = latexStructure(doc)
  if (structure.bounded) return true
  let depth = 0
  for (const token of structure.environmentTokens) {
    if (token.from < pos || token.name !== name) continue
    if (token.kind === 'begin') depth++
    else if (depth === 0) return true
    else depth--
  }
  return false
}
