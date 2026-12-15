import { Text } from '@codemirror/state'
import { LATEX_VERBATIM_ENVIRONMENTS } from './vocabulary'

const inline = {
  bold: 'textbf', italic: 'textit', underline: 'underline', strike: 'sout', mono: 'texttt',
  emphasis: 'emph', serif: 'textrm', sans: 'textsf', subscript: 'textsubscript', superscript: 'textsuperscript',
} as const
const headings = {
  section: 'section', subsection: 'subsection', subsubsection: 'subsubsection', paragraphHeading: 'paragraph',
} as const
const blocks = {
  left: 'flushleft', center: 'center', right: 'flushright', bullets: 'itemize', numbered: 'enumerate', quote: 'quote',
} as const
const sizes = {
  tiny: 'tiny', small: 'small', normal: 'normalsize', large: 'large', larger: 'Large', huge: 'huge',
} as const
const colors = { red: 'red', blue: 'blue', green: 'green', black: 'black' } as const
export type LatexFormatAction = keyof typeof inline | keyof typeof headings | keyof typeof blocks |
  keyof typeof sizes | `color:${keyof typeof colors}` | 'body' | 'title' | 'inlineMath' | 'displayMath' | 'pageBreak'
export type LatexFormatFailure = 'unsafe' | 'title-context' | 'title-exists' | 'package-xcolor' | 'package-ulem'
type Change = { from: number; to: number; insert: string }
export type LatexFormatResult = { changes: Change[]; anchor: number; head: number } | { reason: LatexFormatFailure }
type Span = { from: number; to: number }
type Wrapper = Span & { bodyFrom: number; bodyTo: number; action: LatexFormatAction; locked?: boolean }
type Token = Span & { name: string }
type Environment = Token & { kind: 'begin' | 'end' }
type Scan = { text: string; protected: Span[]; mathRegions: Span[]; wrappers: Wrapper[]; tokens: Token[]; environments: Environment[]; packages: Set<string>; braces: Map<number, number> }

const LIMIT = 500_000
const cache = new WeakMap<Text, Scan>()
const command = /\\([a-zA-Z@]+|[^\n])/gy
const environment = /[ \t]*\{([A-Za-z][A-Za-z0-9*_.:-]*)\}/gy
const mathEnv = /^(?:math|displaymath|equation|align|alignat|gather|multline|flalign|eqnarray|split|aligned|cases|matrix|[pbBvV]matrix)\*?$/
const byValue = (map: Record<string, string>, name: string) => Object.keys(map).find((key) => map[key] === name)
const list = (action: LatexFormatAction) => action === 'bullets' || action === 'numbered'
const overlaps = (r: Span, from: number, to: number) => from === to ? r.from <= from && from < r.to : r.from < to && from < r.to
const skipSpace = (s: string, n: number) => { while (s[n] === ' ' || s[n] === '\t') n++; return n }

function getScan(doc: Text): Scan | null {
  if (doc.length > LIMIT) return null
  const cached = cache.get(doc)
  if (cached) return cached
  const text = doc.toString()
  const scan: Scan = { text, protected: [], mathRegions: [], wrappers: [], tokens: [], environments: [], packages: new Set(), braces: new Map() }
  const groups: number[] = []
  const envs: Environment[] = []
  let math: { from: number; bodyFrom: number; close: string; action?: LatexFormatAction; insideArgument: boolean } | undefined
  const startOrEndMath = (from: number, to: number, delimiter: string, close?: string, action?: LatexFormatAction) => {
    if (math?.close === delimiter) {
      scan.protected.push({ from: math.from, to })
      if (!math.insideArgument && (math.action !== 'inlineMath' || doc.lineAt(math.bodyFrom).number === doc.lineAt(from).number)) {
        scan.mathRegions.push({ from: math.bodyFrom, to: from })
      }
      if (math.action) scan.wrappers.push({ from: math.from, to, bodyFrom: math.bodyFrom, bodyTo: from, action: math.action })
      math = undefined
    } else if (!math && close) math = { from, bodyFrom: to, close, action, insideArgument: groups.length > 0 }
    else if (!math) scan.protected.push({ from, to })
  }
  for (let pos = 0; pos < text.length;) {
    const from = pos++
    const ch = text[from]
    if (ch === '%') {
      pos = doc.lineAt(from).to
      scan.protected.push({ from, to: pos + 1 })
      continue
    }
    if (ch === '$') {
      if (text[pos] === '$') pos++
      const marker = text.slice(from, pos)
      startOrEndMath(from, pos, marker, marker, marker === '$' ? 'inlineMath' : 'displayMath')
      continue
    }
    if (ch === '\\') {
      command.lastIndex = from
      const match = command.exec(text)
      if (!match) { scan.protected.push({ from, to: pos + 1 }); continue }
      const name = match[1]!
      pos = command.lastIndex
      if (name === '(' || name === ')' || name === '[' || name === ']') {
        startOrEndMath(from, pos, name, name === '(' ? ')' : name === '[' ? ']' : undefined,
          name === '(' ? 'inlineMath' : 'displayMath')
        continue
      }
      if (name === 'verb') {
        if (text[pos] === '*') pos++
        const endOfLine = doc.lineAt(from).to
        const end = text[pos] && !/\s/.test(text[pos]!) ? text.indexOf(text[pos]!, pos + 1) : -1
        pos = end >= 0 && end < endOfLine ? end + 1 : endOfLine
        scan.protected.push({ from, to: pos === endOfLine ? pos + 1 : pos })
        continue
      }
      if (name === 'begin' || name === 'end') {
        environment.lastIndex = pos
        const env = environment.exec(text)
        if (env) {
          const label = env[1]!
          pos = environment.lastIndex
          if (mathEnv.test(label)) {
            startOrEndMath(from, pos, `${name}:${label}`, name === 'begin' ? `end:${label}` : undefined)
            continue
          }
          if (math) continue
          if (name === 'begin' && LATEX_VERBATIM_ENVIRONMENTS.has(label)) {
            const end = new RegExp(`^[ \\t]*\\\\end[ \\t]*\\{${label.replace('*', '\\*')}\\}[ \\t]*(?:%[^\\n]*)?$`, 'gm')
            end.lastIndex = pos
            const closing = end.exec(text)
            pos = closing ? end.lastIndex : text.length
            scan.protected.push({ from, to: closing ? pos : pos + 1 })
            continue
          }
          const token: Environment = { name: label, kind: name, from, to: pos }
          scan.environments.push(token)
          if (name === 'begin') envs.push(token)
          else if (envs.at(-1)?.name === label) {
            const start = envs.pop()!
            const action = byValue(blocks, label) as LatexFormatAction | undefined
            if (action) {
              let bodyFrom = start.to + Number(text[start.to] === '\n')
              const bodyTo = from - Number(from > bodyFrom && text[from - 1] === '\n')
              if (!list(action) || /^\\item(?: |$)/.test(text.slice(bodyFrom, bodyTo))) {
                if (list(action)) bodyFrom += text.startsWith('\\item ', bodyFrom) ? 6 : 5
                const body = text.slice(bodyFrom, bodyTo)
                scan.wrappers.push({ action, from: start.from, to: pos, bodyFrom, bodyTo,
                  locked: bodyFrom > bodyTo || /\\item\b/.test(body) || (action === 'quote' && body.startsWith('[')) })
              }
            }
          }
          continue
        }
      }
      if (!math) scan.tokens.push({ name, from, to: pos })
      continue
    }
    if (math) continue
    if (ch === '{') groups.push(from)
    if (ch === '}') {
      const start = groups.pop()
      if (start === undefined) scan.protected.push({ from, to: pos })
      else scan.braces.set(start, from)
    }
  }
  if (math) scan.protected.push({ from: math.from, to: text.length + 1 })
  // 未闭合花括号里可能是命令参数；不猜测其语义。
  if (groups.length) scan.protected.push({ from: groups[0]!, to: text.length + 1 })
  const documentStart = scan.environments.find((t) => t.kind === 'begin' && t.name === 'document')
  for (const token of scan.tokens) {
    const { name, from, to } = token
    const action = byValue(inline, name) ?? byValue(headings, name) ?? (name === 'title' ? 'title' : undefined)
    const size = text[from - 1] === '{' ? byValue(sizes, name) : undefined
    if (!action && !size && name !== 'textcolor' && name !== 'usepackage' && name !== 'RequirePackage') continue
    let open = skipSpace(text, to)
    const starred = text[open] === '*'
    if (starred) open = skipSpace(text, open + 1)
    const optional = text[open] === '['
    if (optional) {
      const end = text.indexOf(']', open + 1)
      open = end === -1 ? -1 : skipSpace(text, end + 1)
    }
    const close = scan.braces.get(open)
    if (close !== undefined) {
      if ((name === 'usepackage' || name === 'RequirePackage') && documentStart && from < documentStart.from) {
        for (const pkg of text.slice(open + 1, close).split(',')) scan.packages.add(pkg.trim())
      }
      if (action) scan.wrappers.push({ action: action as LatexFormatAction, from, to: close + 1,
        bodyFrom: open + 1, bodyTo: close, locked: starred || optional })
      if (name === 'textcolor') {
        const color = text.slice(open + 1, close)
        const colorOpen = skipSpace(text, close + 1)
        const colorClose = scan.braces.get(colorOpen)
        if (colorClose !== undefined) scan.wrappers.push({ action: `color:${color}` as LatexFormatAction, from, to: colorClose + 1,
          bodyFrom: colorOpen + 1, bodyTo: colorClose, locked: starred || optional || !Object.hasOwn(colors, color) })
      }
    }
    if (size) {
      const end = scan.braces.get(from - 1)
      if (size && end !== undefined && text[to] === ' ') {
        scan.wrappers.push({ action: size as LatexFormatAction, from: from - 1, to: end + 1, bodyFrom: to + 1, bodyTo: end })
      }
    }
  }
  cache.set(doc, scan)
  return scan
}

export function latexMathRegions(text: string): ReadonlyArray<Span> {
  return text.length <= LIMIT ? getScan(Text.of(text.split('\n')))?.mathRegions ?? [] : []
}

/** Bare letters have no intrinsic project-wide binding. Only list literal uses in simple, delimited formulae. */
export function bareMathUses(text: string, caret: number) {
  if (text.length > LIMIT) return []
  const doc = Text.of(text.split('\n'))
  const math = getScan(doc)?.wrappers.filter(w => (w.action === 'inlineMath' || w.action === 'displayMath') &&
    !/[\\%{}]/.test(text.slice(w.bodyFrom, w.bodyTo))) ?? []
  const region = math.find(w => caret >= w.bodyFrom && caret <= w.bodyTo)
  if (!region) return []
  const pos = /[a-zA-Z]/.test(text[caret] ?? '') ? caret : caret - 1
  const letter = text[pos]
  if (!letter || !/^[a-zA-Z]$/.test(letter) || pos < region.bodyFrom || pos >= region.bodyTo || /[a-zA-Z]/.test(text[pos - 1] ?? '') || /[a-zA-Z]/.test(text[pos + 1] ?? '')) return []
  return math.flatMap(w => {
    const expression = text.slice(w.bodyFrom, w.bodyTo)
    return [...expression.matchAll(/[a-zA-Z]+/g)].some(m => m[0] === letter)
      ? [{ line: doc.lineAt(w.bodyFrom).number, expression, from: w.bodyFrom }] : []
  }).slice(0, 120)
}

const family = (a: LatexFormatAction) => a === 'body' || Object.hasOwn(headings, a) ? 'heading' :
  Object.hasOwn(sizes, a) ? 'size' : a.startsWith('color:') ? 'color' :
  a === 'left' || a === 'right' || a === 'center' ? 'align' : list(a) ? 'list' :
  a === 'serif' || a === 'sans' || a === 'mono' ? 'font' :
  a === 'inlineMath' || a === 'displayMath' ? 'math' : a
const contains = (w: Wrapper, from: number, to: number) =>
  (w.bodyFrom <= from && to <= w.bodyTo) || (w.from === from && w.to === to)
const isInlineStyle = (action: LatexFormatAction) =>
  Object.hasOwn(inline, action) || Object.hasOwn(sizes, action) || action.startsWith('color:')

function expandInline(wrappers: Wrapper[], from: number, to: number): Span {
  // 只越过完整选中的已知样式，不扩大部分选区或跨越未知命令。
  const byBodyStart = new Map<number, Wrapper[]>()
  for (const wrapper of wrappers) {
    if (wrapper.locked || !isInlineStyle(wrapper.action)) continue
    const candidates = byBodyStart.get(wrapper.bodyFrom)
    if (candidates) candidates.push(wrapper)
    else byBodyStart.set(wrapper.bodyFrom, [wrapper])
  }
  for (;;) {
    const wrapper = byBodyStart.get(from)?.find((w) => w.bodyTo === to)
    if (!wrapper) return { from, to }
    from = wrapper.from
    to = wrapper.to
  }
}

export function detectActiveLatexFormats(doc: Text, from: number, to: number): ReadonlySet<LatexFormatAction> {
  const scan = getScan(doc)
  return new Set(scan?.wrappers.filter((w) => !w.locked && contains(w, from, to)).map((w) => w.action))
}

export function formatLatex(doc: Text, anchor: number, head: number, action: LatexFormatAction, documentRoot = false): LatexFormatResult {
  const unsafe = { reason: 'unsafe' } as const
  if (![anchor, head].every((pos) => Number.isInteger(pos) && pos >= 0 && pos <= doc.length)) return unsafe
  const scan = getScan(doc)
  if (!scan) return unsafe
  const { text } = scan
  const origFrom = Math.min(anchor, head), origTo = Math.max(anchor, head)
  let from = origFrom, to = origTo
  const insideSurrogate = (pos: number) => /[\uD800-\uDBFF]/.test(text[pos - 1] ?? '') && /[\uDC00-\uDFFF]/.test(text[pos] ?? '')
  if (insideSurrogate(from) || insideSurrogate(to)) return unsafe
  const result = (changes: Change[], start: number, end = start): LatexFormatResult => ({ changes,
    anchor: anchor <= head ? start : end, head: anchor <= head ? end : start })
  const kind = family(action)
  const isBlock = Object.hasOwn(blocks, action) || kind === 'heading' || action === 'displayMath' || action === 'title' || action === 'pageBreak'
  if (isBlock && action !== 'pageBreak' && from !== to) {
    const span = expandInline(scan.wrappers, from, to)
    from = span.from
    to = span.to
  }
  const expanded = from !== origFrom || to !== origTo
  const wrapper = scan.wrappers.filter((w) => family(w.action) === kind && contains(w, from, to))
    .sort((a, b) => (a.to - a.from) - (b.to - b.from))[0]
  // The display template adds a newline on each side of the selection.
  // Strip only that pair, preserving whitespace authored inside the formula.
  let innerFrom = wrapper?.bodyFrom ?? from, innerTo = wrapper?.bodyTo ?? to
  if (wrapper?.action === 'displayMath' && innerTo - innerFrom >= 2 &&
      text[innerFrom] === '\n' && text[innerTo - 1] === '\n') {
    innerFrom++
    innerTo--
  }
  if (wrapper && (wrapper.locked || (from !== to &&
    !(innerFrom === from && innerTo === to) &&
    !(wrapper.bodyFrom === from && wrapper.bodyTo === to) &&
    !(wrapper.from === from && wrapper.to === to)))) return unsafe
  const removing = wrapper?.action === action && action !== 'title' || action === 'body'
  if (action === 'body' && !wrapper) return unsafe
  if (!removing && action === 'strike' && !scan.packages.has('ulem')) return { reason: 'package-ulem' }
  if (!removing && kind === 'color' && !scan.packages.has('xcolor')) return { reason: 'package-xcolor' }
  if (!wrapper && isBlock) {
    if (from === to && action !== 'pageBreak') {
      const line = doc.lineAt(from)
      const leading = line.text.match(/^\s*/)?.[0].length ?? 0
      from = line.from + leading
      to = Math.max(from, line.to - (line.text.match(/\s*$/)?.[0].length ?? 0))
    }
    if (text.slice(doc.lineAt(from).from, from).trim() || (action !== 'pageBreak' && text.slice(to, doc.lineAt(to).to).trim())) return unsafe
    if (action === 'pageBreak' && from !== to) return unsafe
  }
  const body = text.slice(innerFrom, innerTo)
  const editFrom = wrapper?.from ?? from, editTo = wrapper?.to ?? to
  const mathWrapper = wrapper && family(wrapper.action) === 'math'
  if (!mathWrapper && scan.protected.some((r) => overlaps(r, editFrom, editTo))) return unsafe
  if (!wrapper) {
    // 不从命令名中间切开，也不在命令名与其参数之间插入。
    if (scan.tokens.some((t) => (t.from < from && from < t.to) || (t.from < to && to < t.to) ||
      (from === to && t.to <= from && text[skipSpace(text, t.to)] === '{' && from <= skipSpace(text, t.to)))) return unsafe
    if (scan.environments.some((t) => overlaps(t, from, to))) return unsafe
    if ([...scan.braces].some(([open, close]) => (open >= from && open < to) !== (close >= from && close < to))) return unsafe
    if (isBlock && [...scan.braces].some(([open, close]) => open < from && to <= close)) return unsafe
  }
  const headingTarget = expanded ? text.slice(origFrom, origTo) : body
  if (kind === 'heading' && (body.includes('\n') || (!wrapper && /\\[a-zA-Z@]+\*?(?:\[|\{)/.test(headingTarget)))) return unsafe
  const keepSelection = origFrom !== origTo && origFrom >= innerFrom && origTo <= innerTo
  const selectionFrom = keepSelection ? origFrom - innerFrom : 0
  const selectionTo = keepSelection ? origTo - innerFrom : body.length
  if (action === 'title') {
    if (!documentRoot || !body.trim() || body.includes('\n')) return { reason: 'title-context' }
    if (scan.tokens.some((t) => t.name === 'title' || t.name === 'maketitle')) return { reason: 'title-exists' }
    const starts = scan.environments.filter((t) => t.name === 'document' && t.kind === 'begin')
    const ends = scan.environments.filter((t) => t.name === 'document' && t.kind === 'end')
    const start = starts[0], end = ends[0]
    if (starts.length !== 1 || ends.length !== 1 || !start || !end || start.to > from || to > end.from ||
      !scan.tokens.some((t) => t.name === 'documentclass' && t.from < start.from)) return { reason: 'title-context' }
    const insertAt = doc.lineAt(start.from).from
    return result([{ from: insertAt, to: insertAt, insert: `\\title{${body}}\n` }, { from, to, insert: '\\maketitle' }],
      insertAt + 7 + selectionFrom, insertAt + 7 + selectionTo)
  }
  let prefix = '', suffix = ''
  if (!removing) {
    if (Object.hasOwn(inline, action)) { prefix = `\\${inline[action as keyof typeof inline]}{`; suffix = '}' }
    else if (Object.hasOwn(headings, action)) { prefix = `\\${headings[action as keyof typeof headings]}{`; suffix = '}' }
    else if (Object.hasOwn(sizes, action)) { prefix = `{\\${sizes[action as keyof typeof sizes]} `; suffix = '}' }
    else if (Object.hasOwn(blocks, action)) {
      const name = blocks[action as keyof typeof blocks]
      prefix = `\\begin{${name}}\n${list(action) ? '\\item ' : ''}`; suffix = `\n\\end{${name}}`
    } else if (kind === 'color') { prefix = `\\textcolor{${action.slice(6)}}{`; suffix = '}' }
    else if (action === 'inlineMath' && !body.includes('\n')) { prefix = '\\('; suffix = '\\)' }
    else if (action === 'displayMath') { prefix = '\\[\n'; suffix = '\n\\]' }
    else if (action === 'pageBreak') return result([{ from, to, insert: '\\newpage\n' }], from + 9)
    else return unsafe
  }
  const start = editFrom + prefix.length
  const cursor = wrapper && origFrom === origTo ? Math.min(body.length, Math.max(0, origFrom - innerFrom)) : undefined
  return result([{ from: editFrom, to: editTo, insert: prefix + body + suffix }],
    start + (cursor ?? selectionFrom), start + (cursor ?? selectionTo))
}
