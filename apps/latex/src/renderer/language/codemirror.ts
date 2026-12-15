import {
  autocompletion,
  pickedCompletion,
  snippetCompletion,
  type Completion,
  type CompletionContext,
  type CompletionSource,
} from '@codemirror/autocomplete'
import {  toggleComment } from '@codemirror/commands'
import {
  foldGutter,
  foldKeymap,
  foldService,
  HighlightStyle,
  indentUnit,
  StreamLanguage,
  syntaxHighlighting,
  type StreamParser,
} from '@codemirror/language'
import { stex } from '@codemirror/legacy-modes/mode/stex'
import {
  EditorSelection,
  EditorState,
  Prec,
  Transaction,
  type Extension,
  type Text,
} from '@codemirror/state'
import { EditorView, keymap } from '@codemirror/view'
import { tags } from '@lezer/highlight'
import type { BibTexEntry } from './bibtex'
import { latexDiagnosticExtensions } from './diagnostics'
import { createLatexGhostExtension, type LocalGhostResolver } from './ghost-completion'
import { latexFindExtensions } from './find-target'
import { latexMathHover } from './math-hover'
import type { LatexProjectIndex } from './project-index'
import {
  hasFollowingEnvironmentEnd,
  isLatexIgnored,
  latexFoldAt,
  latexStructure,
} from './structure'
import {
  LATEX_CITE_COMMANDS,
  LATEX_COMMANDS,
  LATEX_ENVIRONMENTS,
  LATEX_PACKAGES,
  LATEX_REF_COMMANDS,
} from './vocabulary'

export { LATEX_VOCABULARY_VERSION } from './vocabulary'

export interface LatexCompletionData {
  index?: LatexProjectIndex | null
  citations?: readonly (string | BibTexEntry)[]
  paths?: readonly (string | { relativePath: string })[]
  currentPath?: string
}

export interface LatexLanguageOptions {
  getCompletionData?: () => LatexCompletionData
  mathHover?: boolean
}

const snippets = {
  section: '\\section{\x24{1}}',
  subsection: '\\subsection{\x24{1}}',
  frac: '\\frac{\x24{1}}{\x24{2}}',
  sqrt: '\\sqrt{\x24{1}}',
  begin: '\\begin{\x24{1:equation}}\n\t\x24{2}\n\\end{\x24{1:equation}}',
} as const
const commandOptions: Completion[] = [...new Set(LATEX_COMMANDS)].map((name) => {
  const completion = { label: '\\' + name, type: 'keyword' }
  if (!Object.hasOwn(snippets, name)) return completion
  const option = snippetCompletion(snippets[name as keyof typeof snippets], { ...completion, detail: '片段' })
  if (name !== 'begin') return option
  const apply = option.apply
  return {
    ...option,
    apply(view, picked, from, to) {
      if (typeof apply === 'function' && environmentClosure(view.state.doc, to, 'equation')) {
        apply(view, picked, from, to)
        return
      }
      view.dispatch(
        view.state.update({
          changes: { from, to, insert: picked.label },
          selection: EditorSelection.cursor(from + picked.label.length),
          annotations: [pickedCompletion.of(picked), Transaction.userEvent.of('input.complete')],
        }),
      )
    },
  }
})
const packageOptions: Completion[] = LATEX_PACKAGES.map((label) => ({
  label,
  type: 'module',
}))
const pathCommand = new Set([
  'input',
  'include',
  'subfile',
  'includegraphics',
  'bibliography',
  'addbibresource',
])
const pathExtensions = {
  source: /\.tex$/i,
  graphic: /\.(pdf|png|jpe?g|eps|svg|bmp|gif|webp)$/i,
  bibliography: /\.bib$/i,
}

function findArgument(
  text: string,
): { command: string; value: string; relativeFrom: number } | undefined {
  const pattern = /\\([A-Za-z@]+)\*?/g
  for (const match of text.matchAll(pattern)) {
    let before = match.index
    while (before > 0 && text[before - 1] === '\\') before--
    if ((match.index - before) % 2) continue
    let pos = match.index + match[0].length
    while (/\s/.test(text[pos] ?? '')) pos++
    while (text[pos] === '[') {
      pos++
      let braces = 0
      let brackets = 1
      while (pos < text.length && brackets) {
        const ch = text[pos++]
        if (ch === '\\') pos++
        else if (ch === '{') braces++
        else if (ch === '}' && braces > 0) braces--
        else if (!braces && ch === '[') brackets++
        else if (!braces && ch === ']') brackets--
      }
      if (brackets) break
      while (/\s/.test(text[pos] ?? '')) pos++
    }
    if (text[pos] !== '{') continue
    const value = text.slice(pos + 1)
    if (/[{}\\%\r\n]/.test(value)) continue
    return { command: match[1], value, relativeFrom: pos + 1 }
  }
  return undefined
}

function getNames(names: Iterable<string>, type: string, detail?: string): Completion[] {
  const options: Completion[] = []
  const seen = new Set<string>()
  for (const label of names) {
    if (!label || seen.has(label)) continue
    seen.add(label)
    options.push({ label, type, ...(detail ? { detail } : {}) })
    if (options.length >= 5000) break
  }
  return options
}

function* pathNames(data: LatexCompletionData, command: string): Iterable<string> {
  const extension =
    command === 'includegraphics'
      ? pathExtensions.graphic
      : command === 'addbibresource' || command === 'bibliography'
        ? pathExtensions.bibliography
        : pathExtensions.source
  const directory = data.currentPath?.replace(/[^/]*$/, '')
  for (const file of data.paths ?? []) {
    let path = typeof file === 'string' ? file : file.relativePath
    if (
      !extension.test(path) ||
      path.startsWith('/') ||
      /^[A-Za-z]:/.test(path) ||
      // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
      /[\\{}%#\x00-\x1f]/.test(path) ||
      path.split('/').includes('..')
    )
      continue
    if (command === 'include' || command === 'bibliography') path = path.replace(extension, '')
    yield path
    if (directory && path.startsWith(directory)) yield path.slice(directory.length)
  }
}

function* citeNames(data: LatexCompletionData): Iterable<string> {
  for (const citation of data.citations ?? [])
    yield typeof citation === 'string' ? citation : citation.key
  for (const citation of data.index?.bibliography ?? []) yield citation.key
}

export function environmentClosure(doc: Text, position: number, name: string): string | null {
  if (
    !/^[A-Za-z][A-Za-z0-9@*_.:-]*$/.test(name) ||
    !/^[ \t]*$/.test(doc.sliceString(position, doc.lineAt(position).to)) ||
    hasFollowingEnvironmentEnd(doc, position, name)
  )
    return null
  const indent = /^[ \t]*/.exec(doc.lineAt(position).text)?.[0] ?? ''
  return `\n${indent}  \n${indent}\\end{${name}}`
}

function applyEnvironment(
  view: EditorView,
  completion: Completion,
  from: number,
  to: number,
): void {
  if (view.state.readOnly || !view.state.facet(EditorView.editable)) return
  const existingBrace = view.state.sliceDoc(to, to + 1) === '}'
  const end = to + Number(existingBrace)
  const insert = completion.label + '}'
  const closure = environmentClosure(view.state.doc, end, completion.label)
  const newline = closure ? closure.indexOf('\n', 1) : -1
  view.dispatch({
    changes: { from, to: end, insert: insert + (closure ?? '') },
    selection: EditorSelection.cursor(from + insert.length + Math.max(0, newline)),
    annotations: [pickedCompletion.of(completion), Transaction.userEvent.of('input.complete')],
    scrollIntoView: true,
  })
}

function applyEnvironmentEnd(
  view: EditorView,
  completion: Completion,
  from: number,
  to: number,
): void {
  if (view.state.readOnly || !view.state.facet(EditorView.editable)) return
  const existingBrace = view.state.sliceDoc(to, to + 1) === '}'
  view.dispatch({
    changes: { from, to: to + Number(existingBrace), insert: completion.label + '}' },
    selection: EditorSelection.cursor(from + completion.label.length + 1),
    annotations: [pickedCompletion.of(completion), Transaction.userEvent.of('input.complete')],
    scrollIntoView: true,
  })
}

function completionRange(state: EditorState, pos: number) {
  const line = state.doc.lineAt(pos)
  const start = Math.max(line.from, pos - 2048)
  const before = state.sliceDoc(start, pos)
  const argument = findArgument(before)
  if (argument) {
    const { command } = argument
    const isCitation = LATEX_CITE_COMMANDS.has(command)
    const isReference = LATEX_REF_COMMANDS.has(command)
    const isPackage = command === 'usepackage' || command === 'RequirePackage'
    const isPaths = pathCommand.has(command)
    const list =
      isCitation ||
      isPackage ||
      command.toLowerCase() === 'cref' ||
      command.toLowerCase() === 'cpageref' ||
      command === 'bibliography'
    const tailFrom = list ? argument.value.lastIndexOf(',') + 1 : 0
    const tail = argument.value.slice(tailFrom)
    const value = tail.trimStart()
    const from = start + argument.relativeFrom + tailFrom + tail.length - value.length
    const after = state.sliceDoc(pos, Math.min(line.to, pos + 2048))
    const suffix = isPaths ? /^[^{}\\%\r\n,]*/.exec(after)?.[0] : /^[^\s{}\\%,]*/.exec(after)?.[0]
    if (command === 'begin' || command === 'end' || isCitation || isReference || isPackage || isPaths) {
      const validFor = isPaths && !list ? /^[^{}\\%\r\n]*$/ : isPaths ? /^[^{}\\%\r\n,]*$/ : /^[^\s{}\\%,]*$/
      return { from, to: pos + (suffix?.trimEnd().length ?? 0), command, validFor }
    }
  }
  const command = /\\[A-Za-z@]*$/.exec(before)
  if (!command) return null
  let slash = command.index
  while (slash > 0 && before[slash - 1] === '\\') slash--
  if ((command.index - slash) % 2) return null
  return { from: start + command.index, to: pos, command: null, validFor: /^\\[A-Za-z@]*$/ }
}

/** 命令、引用和路径由本地候选处理，避免模型与菜单争用按键。 */
export function hasLatexLocalCompletion(state: EditorState, pos: number): boolean {
  return completionRange(state, pos) !== null
}

const resolveLatexLocalGhost: LocalGhostResolver = (state, option) => {
  const pos = state.selection.main.head
  const range = completionRange(state, pos)
  if (!range || range.to !== pos || isLatexIgnored(state.doc, pos)) return null
  const prefix = state.sliceDoc(range.from, pos)
  if (!option.label.startsWith(prefix)) return null
  let inline = option.label, blockText = ''
  const next = state.sliceDoc(pos, pos + 1)
  if (!range.command) {
    if (/[A-Za-z@]/.test(next)) return null
    const name = option.label.slice(1)
    if (Object.hasOwn(snippets, name)) {
      if (name === 'begin') {
        if (environmentClosure(state.doc, pos, 'equation')) {
          inline += '{equation}'
          const indent = /^[ \t]*/.exec(state.doc.lineAt(pos).text)?.[0] ?? ''
          blockText = `${indent}${state.facet(indentUnit)}\n${indent}\\end{equation}`
        }
      } else inline += name === 'frac' ? '{}{}' : '{}'
    }
  } else if (range.command === 'begin' || range.command === 'end') {
    if (next !== '}') inline += '}'
    if (range.command === 'begin') blockText = environmentClosure(state.doc, pos + Number(next === '}'), option.label)?.slice(1) ?? ''
  }
  const inlineText = inline.slice(prefix.length)
  return inlineText || blockText ? { pos, inlineText, blockText } : null
}

function complete(context: CompletionContext, data: LatexCompletionData) {
  const { state, pos } = context
  if (state.readOnly || isLatexIgnored(state.doc, pos)) return null
  const found = completionRange(state, pos)
  if (!found) return null
  const { command, ...range } = found
  const { from } = range
  if (command) {
    if (command === 'begin' || command === 'end') {
      const open: string[] = []
      for (const token of latexStructure(state.doc).environmentTokens) {
        if (token.to > from) break
        if (token.kind === 'begin') open.push(token.name)
        else if (open.at(-1) === token.name) open.pop()
      }
      const names =
        command === 'end'
          ? [...new Set([...open.reverse(), ...LATEX_ENVIRONMENTS])]
          : LATEX_ENVIRONMENTS
      const options: Completion[] = names.map((label) => ({
        label,
        type: 'type',
        apply: command === 'begin' ? applyEnvironment : applyEnvironmentEnd,
        ...(command === 'end' && label === open[0] ? { boost: 15, detail: '闭合' } : null),
      }))
      return { ...range, options }
    }
    if (command === 'usepackage' || command === 'RequirePackage') return { ...range, options: packageOptions }
    if (LATEX_CITE_COMMANDS.has(command)) return { ...range, options: getNames(citeNames(data), 'constant', '文献') }
    if (LATEX_REF_COMMANDS.has(command))
      return {
        ...range,
        options: getNames(
          (data.index?.labels ?? []).map(({ name }) => name),
          'reference',
        ),
      }
    if (pathCommand.has(command)) return { ...range, options: getNames(pathNames(data, command), 'file') }
  }
  const macros = getNames(
    (data.index?.macros ?? []).map(({ name }) => name),
    'function',
    '项目宏',
  ).filter(({ label }) => !commandOptions.some((option) => option.label === label))
  return { ...range, options: [...macros, ...commandOptions] }
}

/** 保留旧的无项目上下文补全源。 */
export const latexCompletion: CompletionSource = (context) => complete(context, {})
export function createLatexCompletion(getData?: () => LatexCompletionData): CompletionSource {
  return getData ? (context) => complete(context, getData()) : latexCompletion
}

function closeEnvironmentOnEnter(view: EditorView): boolean {
  const { state } = view
  if (
    state.readOnly ||
    !state.facet(EditorView.editable) ||
    state.selection.ranges.length !== 1 ||
    !state.selection.main.empty
  )
    return false
  const pos = state.selection.main.head
  const range = state.doc.lineAt(pos)
  const before = state.sliceDoc(range.from, pos)
  const start = /^\s*\\begin\s*\{\s*([A-Za-z][A-Za-z0-9@*_.:-]*)\s*\}\s*(?:\[[^[\]{}]*\])?$/.exec(
    before,
  )
  if (!start) return false
  // 逐字环境将开标签后的所有文字视为正文，故只检查开标签所在位置。
  if (isLatexIgnored(state.doc, range.from + before.indexOf('\\'))) return false
  const closure = environmentClosure(state.doc, pos, start[1])
  if (!closure) return false
  view.dispatch({
    changes: { from: pos, insert: closure },
    selection: EditorSelection.cursor(pos + closure.indexOf('\n', 1)),
    annotations: Transaction.userEvent.of('input'),
    scrollIntoView: true,
  })
  return true
}

// 旧版模式仍以旧包类型声明这个结构兼容的流解析器。
export const latexLanguage = StreamLanguage.define(stex as unknown as StreamParser<unknown>)
const latexHighlight = HighlightStyle.define([
  { tag: [tags.tagName, tags.keyword, tags.controlKeyword], color: 'var(--accent)' },
  { tag: tags.comment, color: 'var(--text-muted)', fontStyle: 'italic' },
  { tag: [tags.atom, tags.string], color: 'var(--success)' },
  { tag: tags.number, color: 'var(--danger)' },
  { tag: [tags.bracket, tags.punctuation], color: 'var(--text-muted)' },
  { tag: tags.invalid, color: 'var(--danger)' },
])

export { latexMathHover }
export function createLatexLanguageExtensions(options: LatexLanguageOptions = {}): Extension {
  return [
    EditorState.allowMultipleSelections.of(true),
    latexLanguage,
    syntaxHighlighting(latexHighlight),
    autocompletion({
      override: [createLatexCompletion(options.getCompletionData)], icons: false,
      activateOnTypingDelay: 30, interactionDelay: 0, maxRenderedOptions: 40,
      tooltipClass: () => 'latex-autocomplete-tooltip',
    }),
    createLatexGhostExtension(resolveLatexLocalGhost),
    foldService.of((state, lineStart) => latexFoldAt(state.doc, lineStart)),
    foldGutter(),
    keymap.of(foldKeymap),
    Prec.high(
      keymap.of([
        { key: 'Mod-/', run: toggleComment },
        { key: 'Enter', run: (view) => !view.composing && closeEnvironmentOnEnter(view) },
      ]),
    ),
    latexDiagnosticExtensions,
    latexFindExtensions,
    options.mathHover === false ? [] : latexMathHover,
  ]
}
