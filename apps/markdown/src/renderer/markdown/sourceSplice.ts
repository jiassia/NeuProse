import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import {
  type MarkedToken,
  resolveMarkdownStyle,
  type StyleHints,
  styleHintsFromTokens,
  withMarkdownStyle,
} from './markdownStyle'

interface Unit {

  core: string

  glue: string

  space: boolean

  first: number

  count: number

  style: StyleHints
}

export interface SourceMap {

  units: Unit[]

  keys: string[]

  finalNewline: boolean

  style: StyleHints
}

const TRAILING_BLANK_LINES = /\n[^\S\n]*(?:\n[^\S\n]*)+$/
const MAX_LCS_CELLS = 4_000_000

function isEmptyParagraph(node: PmNode): boolean {
  return node.type.name === 'paragraph' && node.childCount === 0
}

function nodeKey(node: PmNode): string {
  return JSON.stringify(node.toJSON())
}

export function lexMarkdownSource(editor: Editor, source: string): MarkedToken[] | null {
  const manager = editor.markdown
  if (!manager) return null
  const marked = manager.instance as unknown as {
    Lexer: new (options: unknown) => { lex(src: string): MarkedToken[] }
    defaults: unknown
  }
  try {
    return new marked.Lexer(marked.defaults).lex(source)
  } catch {
    return null
  }
}

function splitAbsorbedBlankLines(tokens: MarkedToken[]): MarkedToken[] {
  return tokens.flatMap((token, index) => {
    if (token.type === 'space' || tokens[index + 1]?.type === 'space') return [token]
    const trailing = TRAILING_BLANK_LINES.exec(token.raw)
    if (!trailing) return [token]
    return [
      { ...token, raw: token.raw.slice(0, -trailing[0].length) },
      { type: 'space', raw: trailing[0] },
    ]
  })
}

function implicitParagraphs(raw: string, hasPrevious: boolean, hasNext: boolean): number {
  const separators = (raw.replace(/\r\n/g, '\n').match(/\n\n/g) ?? []).length
  return Math.max(separators - (hasPrevious && hasNext ? 1 : 0), 0)
}

function normalizeReferenceTag(value: string): string {
  return value.replace(/\s+/g, ' ').toLowerCase()
}

function referenceTag(raw: string): string | null {
  const start = raw[0] === '!' ? 1 : 0
  if (raw[start] !== '[') return null
  let depth = 0
  let firstClose = -1
  for (let i = start; i < raw.length; i++) {
    if (raw[i] === '\\') {
      i++
      continue
    }
    if (raw[i] === '[') depth++
    else if (raw[i] === ']') {
      depth--
      if (depth === 0) {
        firstClose = i
        break
      }
    }
  }
  if (firstClose < 0) return null
  let label: string
  if (raw[firstClose + 1] === '[' && raw.endsWith(']')) {
    label = raw.slice(firstClose + 2, -1)
    if (!label.trim()) label = raw.slice(start + 1, firstClose)
  } else if (raw.length === firstClose + 1) {
    label = raw.slice(start + 1, firstClose)
  } else {
    return null
  }
  return label.trim() ? normalizeReferenceTag(label) : null
}

function collectReferenceTags(token: MarkedToken, tags: Set<string>): void {
  if (token.type === 'link' || token.type === 'image') {
    const tag = referenceTag(token.raw)
    if (tag) tags.add(tag)
    return
  }
  for (const child of token.tokens ?? []) collectReferenceTags(child, tags)
  for (const child of token.nestedTokens ?? []) collectReferenceTags(child, tags)
  for (const item of token.items ?? []) collectReferenceTags(item, tags)
  for (const cell of token.header ?? []) {
    for (const child of cell.tokens ?? []) collectReferenceTags(child, tags)
  }
  for (const row of token.rows ?? []) {
    for (const cell of row) {
      for (const child of cell.tokens ?? []) collectReferenceTags(child, tags)
    }
  }
}

export function buildSourceMap(editor: Editor, doc: PmNode, source: string): SourceMap | null {
  const manager = editor.markdown
  if (!manager) return null
  const rawTokens = lexMarkdownSource(editor, source)
  if (!rawTokens) return null
  let offset = 0
  for (const token of rawTokens) {
    if (!source.startsWith(token.raw, offset)) return null
    offset += token.raw.length
  }
  if (offset !== source.length) return null

  const tokens = splitAbsorbedBlankLines(rawTokens)
  const firstNonSpace = tokens.findIndex((token) => token.type !== 'space')
  let lastNonSpace = tokens.length - 1
  while (lastNonSpace >= 0 && tokens[lastNonSpace]!.type === 'space') lastNonSpace--
  const definitions = new Map<string, string>()
  for (const token of tokens) {
    if (token.type !== 'def') continue
    if (!token.tag) return null
    if (!definitions.has(token.tag)) definitions.set(token.tag, token.raw.trimEnd())
  }
  const units: Unit[] = [{ core: '', glue: '', space: false, first: 0, count: 0, style: {} }]
  const types: string[] = []
  let parseWork = 0
  const parseBudget = source.length * 4 + 64 * 1024
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i]!
    let produced: string[]
    let space = false
    if (token.type === 'space') {
      const hasPrevious = firstNonSpace >= 0 && firstNonSpace < i
      const hasNext = lastNonSpace > i
      produced = new Array<string>(implicitParagraphs(token.raw, hasPrevious, hasNext)).fill(
        'paragraph',
      )
      space = true
    } else {
      let parsed
      const core = token.raw.replace(TRAILING_BLANK_LINES, '')
      parseWork += core.length
      if (parseWork > parseBudget) return null
      let alone = core
      if (token.type !== 'def' && definitions.size > 0) {
        const tags = new Set<string>()
        collectReferenceTags(token, tags)
        for (const tag of tags) {
          const definition = definitions.get(tag)
          if (!definition) continue
          const addition = `\n\n${definition}`
          parseWork += addition.length
          if (parseWork > parseBudget) return null
          alone += addition
        }
      }
      try {
        parsed = manager.parse(alone).content ?? []
      } catch {
        return null
      }
      produced = parsed.map((json) => String(json.type))
    }
    if (produced.length === 0) {
      units[units.length - 1]!.glue += token.raw
      continue
    }
    units.push({
      core: token.raw,
      glue: '',
      space,
      first: types.length,
      count: produced.length,
      style: space ? {} : styleHintsFromTokens([token]),
    })
    types.push(...produced)
  }

  const last = doc.childCount > 0 ? doc.child(doc.childCount - 1) : null
  if (last && doc.childCount === types.length + 1 && isEmptyParagraph(last)) {
    units.push({ core: '', glue: '', space: true, first: types.length, count: 1, style: {} })
    types.push('paragraph')
  }
  if (types.length !== doc.childCount) return null
  const keys: string[] = []
  for (let i = 0; i < doc.childCount; i++) {
    const child = doc.child(i)
    if (child.type.name !== types[i]) return null
    keys.push(nodeKey(child))
  }
  return {
    units,
    keys,
    finalNewline: source.endsWith('\n'),
    style: styleHintsFromTokens(rawTokens),
  }
}

function matchNodes(oldKeys: string[], newKeys: string[]): Int32Array {
  const n = oldKeys.length
  const m = newKeys.length
  const match = new Int32Array(n).fill(-1)
  let prefix = 0
  while (prefix < n && prefix < m && oldKeys[prefix] === newKeys[prefix]) {
    match[prefix] = prefix
    prefix++
  }
  let suffix = 0
  while (
    suffix < n - prefix &&
    suffix < m - prefix &&
    oldKeys[n - 1 - suffix] === newKeys[m - 1 - suffix]
  ) {
    match[n - 1 - suffix] = m - 1 - suffix
    suffix++
  }
  const rows = n - prefix - suffix
  const cols = m - prefix - suffix
  if (rows === 0 || cols === 0 || rows * cols > MAX_LCS_CELLS) return match

  const width = cols + 1
  const table = new Int32Array((rows + 1) * width)
  for (let i = rows - 1; i >= 0; i--) {
    const oldKey = oldKeys[prefix + i]
    for (let j = cols - 1; j >= 0; j--) {
      table[i * width + j] =
        oldKey === newKeys[prefix + j]
          ? table[(i + 1) * width + j + 1]! + 1
          : Math.max(table[(i + 1) * width + j]!, table[i * width + j + 1]!)
    }
  }
  let i = 0
  let j = 0
  while (i < rows && j < cols) {
    if (oldKeys[prefix + i] === newKeys[prefix + j]) {
      match[prefix + i] = prefix + j
      i++
      j++
    } else if (table[(i + 1) * width + j]! >= table[i * width + j + 1]!) {
      i++
    } else {
      j++
    }
  }
  return match
}

function keptAt(unit: Unit, match: Int32Array): number {
  const target = match[unit.first]!
  if (target < 0) return -1
  for (let k = 1; k < unit.count; k++) {
    if (match[unit.first + k] !== target + k) return -1
  }
  return target
}

function serializeRun(
  manager: NonNullable<Editor['markdown']>,
  nodes: PmNode[],
  replaced: Unit[],
  oldKeys: string[],
  documentStyle: StyleHints,
): string {
  const serialize = (group: PmNode[], style: StyleHints[]): string =>
    withMarkdownStyle(resolveMarkdownStyle(...style, documentStyle), () =>
      manager.serialize({ type: 'doc', content: group.map((n) => n.toJSON()) }),
    )
  const replacedCount = replaced.reduce((sum, unit) => sum + unit.count, 0)
  let checkedNodes = 0
  const aligned =
    replaced.length >= 2 &&
    replacedCount === nodes.length &&
    replaced.every((unit) => {
      const before = checkedNodes
      checkedNodes += unit.count
      for (let k = 0; k < unit.count; k++) {
        const oldType = (JSON.parse(oldKeys[unit.first + k]!) as { type: string }).type
        if (nodes[before + k]!.type.name !== oldType) return false
      }
      return true
    })
  if (!aligned) {
    return serialize(
      nodes,
      replaced.map((unit) => unit.style),
    )
  }
  const parts: string[] = []
  let offset = 0
  for (const unit of replaced) {
    parts.push(serialize(nodes.slice(offset, offset + unit.count), [unit.style]))
    offset += unit.count
  }
  return parts.join('\n\n')
}

/** Rebase one unit after an exact inline edit has been verified by a full
 * ProseMirror parse. Keep unrelated tokens and style hints intact. */
export function rebaseVerifiedSourceMapEdit(
  map: SourceMap, body: string, before: PmNode, after: PmNode, topLevel: number,
  offset: number, removed: number, inserted: string,
): SourceMap | null {
  if (before.childCount !== after.childCount || /[\r\n]/.test(inserted) ||
      /[\r\n]/.test(body.slice(offset, offset + removed)) ||
      map.units.map(unit => unit.core + unit.glue).join('') !== body) return null
  let start = 0
  for (let i = 0; i < map.units.length; i++) {
    const unit = map.units[i]!
    const local = offset - start
    if (!unit.space && topLevel >= unit.first && topLevel < unit.first + unit.count &&
        local >= 0 && local + removed <= unit.core.length) {
      // The proven inline transaction cannot add/remove units or touch the glue.
      const units = [...map.units]
      units[i] = { ...unit, core: unit.core.slice(0, local) + inserted + unit.core.slice(local + removed) }
      const keys = [...map.keys]
      keys[topLevel] = nodeKey(after.child(topLevel))
      return { ...map, units, keys }
    }
    start += unit.core.length + unit.glue.length
  }
  return null
}

export function spliceMarkdown(editor: Editor, doc: PmNode, map: SourceMap): string {
  const manager = editor.markdown
  if (!manager) return editor.getMarkdown()
  const newNodes: PmNode[] = []
  for (let i = 0; i < doc.childCount; i++) newNodes.push(doc.child(i))
  const match = matchNodes(map.keys, newNodes.map(nodeKey))

  let out = ''
  let needSeparator = false
  let pending: PmNode[] = []
  let pendingGlue: string[] = []

  let pendingUnits: Unit[] = []
  let next = 0

  const separate = (): void => {
    if (out === '' || out.endsWith('\n\n')) return
    out += out.endsWith('\n') ? '\n' : '\n\n'
  }
  const flush = (): void => {
    if (pending.length > 0) {
      const text = serializeRun(manager, pending, pendingUnits, map.keys, map.style)
      if (text) {
        separate()
        out += text
        needSeparator = true
      }
      pending = []
    }
    pendingUnits = []
    for (const glue of pendingGlue) {
      separate()
      out += glue
      needSeparator = true
    }
    pendingGlue = []
  }

  for (const unit of map.units) {
    if (unit.count === 0) {
      out += unit.glue
      continue
    }
    const target = keptAt(unit, match)
    if (target < 0) {

      if (unit.glue.trim() !== '') pendingGlue.push(unit.glue.replace(/^\n+/, ''))
      pendingUnits.push(unit)
      needSeparator = true
      continue
    }
    while (next < target) pending.push(newNodes[next++]!)
    flush()
    if (needSeparator && !unit.space) separate()
    out += unit.core + unit.glue
    needSeparator = false
    next = target + unit.count
  }
  while (next < newNodes.length) pending.push(newNodes[next++]!)

  while (pending.length > 0 && isEmptyParagraph(pending[pending.length - 1]!)) pending.pop()
  flush()

  if (map.finalNewline && out !== '' && !out.endsWith('\n')) out += '\n'
  return out
}
