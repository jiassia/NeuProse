import type { Text } from '@codemirror/state'

const classEn = '\\documentclass[11pt]{article}'
const classZh = '\\documentclass[UTF8,fontset=fandol]{ctexart}'
const begin = '\\begin{document}'
const end = '\\end{document}'

// m 是必需分组，o 是可选分组，n 是宏名（允许不带花括号）。只消耗已知的参数。
const declarations: Record<string, string> = {
  documentclass: 'om', documentstyle: 'om', usepackage: 'om', RequirePackage: 'om',
  PassOptionsToPackage: 'mm', PassOptionsToClass: 'mm',
  title: 'om', author: 'om', date: 'm', thanks: 'm', subtitle: 'm', institute: 'om',
  newcommand: 'noom', renewcommand: 'noom', providecommand: 'noom', DeclareRobustCommand: 'noom',
  NewDocumentCommand: 'nmm', RenewDocumentCommand: 'nmm', ProvideDocumentCommand: 'nmm',
  newenvironment: 'moomm', renewenvironment: 'moomm', NewDocumentEnvironment: 'mmmm',
  newtheorem: 'momo', DeclareMathOperator: 'nm', DeclarePairedDelimiter: 'nmm',
  setlength: 'mm', newlength: 'n', setcounter: 'mm', newcounter: 'mo',
  geometry: 'm', hypersetup: 'm', graphicspath: 'm', addbibresource: 'om',
  bibliographystyle: 'm', linespread: 'm',
  setmainfont: 'omo', setsansfont: 'omo', setmonofont: 'omo', setCJKmainfont: 'omo',
  definecolor: 'mmm', colorlet: 'mom', AtBeginDocument: 'm', AtEndDocument: 'm',
  usetikzlibrary: 'm', tikzset: 'm', lstset: 'm', ctexset: 'm',
  pagestyle: 'm', includeonly: 'm', theoremstyle: 'm', numberwithin: 'mm',
  usecolortheme: 'om', usetheme: 'om', setbeamertemplate: 'mm',
}
const names = [...Object.keys(declarations), 'begin', 'end']
const beforeClass = new Set(['PassOptionsToPackage', 'PassOptionsToClass', 'RequirePackage'])
const literal = new Set(['verbatim', 'verbatim*', 'Verbatim', 'BVerbatim', 'LVerbatim', 'lstlisting', 'minted', 'comment', 'filecontents', 'filecontents*'])
// 没有显式正文起点时，不猜测未知宏究竟是导言配置，还是正文的第一个命令。
const bodyCommand = /^(?:part|chapter|(?:sub){0,2}section|(?:sub)?paragraph|maketitle|tableofcontents|noindent|indent|par|item|text(?:normal|up|it|sl|sc|bf|md|rm|sf|tt|superscript|subscript|color)|emph|footnote|label|ref|cite\w*|includegraphics|centering|LaTeX|TeX|bibliography|printbibliography|vspace|hspace|frontmatter|mainmatter|backmatter)$/
const opaqueSyntax = /^(?:if\w*|else|fi|catcode|csname|endcsname|makeatletter|makeatother|ExplSyntaxOn|ExplSyntaxOff|def|edef|gdef|xdef|let|endinput|Provides\w+|LoadClass\w*)$/
type Kind = 'class' | 'pre' | 'beforeClass' | 'begin' | 'end' | 'body' | 'unknown'

function afterLine(s: string, i: number) {
  const nl = s.indexOf('\n', i)
  return nl === -1 ? s.length : nl + 1
}
function trivia(s: string, i: number) {
  while (i < s.length) {
    if (/\s/.test(s[i])) i++
    else if (s[i] === '%') i = afterLine(s, i)
    else break
  }
  return i
}
function commandEnd(s: string, slash: number) {
  let i = slash + 1
  while (i < s.length && /[a-zA-Z@]/.test(s[i])) i++
  return i === slash + 1 ? Math.min(i + 1, s.length) : i
}
function verbEnd(s: string, i: number) {
  if (s[i] === '*') i++
  if (!s[i] || /\s/.test(s[i])) return -1
  const close = s.indexOf(s[i], i + 1)
  return close !== -1 && close < afterLine(s, i) ? close + 1 : -1
}
// TeX 可选参数内的花括号屏蔽右方括号；注释、转义和逐字内容均不参与配对。
function groupEnd(s: string, at: number) {
  const optional = s[at] === '['
  let depth = optional ? 0 : 1
  for (let i = at + 1; i < s.length;) {
    const ch = s[i++]
    if (ch === '%') i = afterLine(s, i - 1)
    else if (ch === '\\') {
      const next = commandEnd(s, i - 1)
      i = s.slice(i, next) === 'verb' ? verbEnd(s, next) : next
      if (i < 0) return -1
    } else if (ch === '{') depth++
    else if (ch === '}') {
      if (--depth < 0) return -1
      if (!optional && !depth) return i
    } else if (optional && ch === ']' && !depth) return i
  }
  return -1
}
function argumentsEnd(s: string, i: number, signature: string) {
  if (s[i] === '*') i++
  for (const type of signature) {
    const at = trivia(s, i)
    if (type === 'o' && s[at] !== '[') continue
    if (type === 'n' && s[at] === '\\') i = commandEnd(s, at)
    else if (s[at] === (type === 'o' ? '[' : '{')) i = groupEnd(s, at)
    else return -1
    if (i < 0) return -1
  }
  return i
}
function inspect(s: string, cursor = -1) {
  const stack: string[] = []
  let safe = true, root = false, i = 0, typingCommand = false, hasContent = false
  let cls = -1, open = -1, close = -1, firstBody = -1, firstNonOption = -1
  let unknownFirst = false, knownBeforeBegin = false, hasBody = false, boundaryAmbiguous = false
  // 只累计结构位置和状态；正文词数不会增加分析结果的内存占用。
  const span = (from: number, to: number, complete: boolean) => {
    if (cursor > from && (complete ? cursor < to : cursor <= to)) typingCommand = true
  }
  const add = (kind: Kind, at: number) => {
    if (stack.length) return
    hasContent = true
    if (firstNonOption < 0 && kind !== 'beforeClass') firstNonOption = at
    if (kind === 'class') {
      if (cls >= 0 || open >= 0 || close >= 0 || firstBody >= 0) safe = false
      cls = at
    } else if (kind === 'begin') {
      if (open >= 0 || close >= 0 || knownBeforeBegin) safe = false
      open = at; hasBody = false
    } else if (kind === 'end') {
      if (close >= 0) safe = false
      close = at
    } else if (kind === 'pre' || kind === 'beforeClass') {
      if (open < 0 && firstBody >= 0) boundaryAmbiguous = true
      if (kind === 'beforeClass' && cls < 0 && open < 0 && firstNonOption >= 0) safe = false
    } else if (close < 0) {
      hasBody = true
      if (open < 0) {
        if (kind === 'body') knownBeforeBegin = true
        if (firstBody < 0) { firstBody = at; unknownFirst = kind === 'unknown' }
      }
    }
  }
  while (i < s.length && safe) {
    const at = i, ch = s[i++]
    if (/\s/.test(ch)) continue
    if (ch === '%') {
      i = afterLine(s, at)
      if (!hasContent && /^%\s*!\s*tex\s+root\s*=/i.test(s.slice(at, i))) root = true
      continue
    }
    if (ch !== '\\') {
      add('body', at)
      if (ch === '{') { i = groupEnd(s, at); safe = i !== -1 }
      else if (ch === '}') safe = false
      else while (i < s.length && !/[\\{}%\s]/.test(s[i])) i++
      continue
    }
    i = commandEnd(s, at)
    const name = s.slice(at + 1, i)
    if (name === 'verb') { add('body', at); i = verbEnd(s, i); safe = i !== -1; continue }
    if (opaqueSyntax.test(name)) { safe = false; break }
    if (Object.hasOwn(declarations, name)) {
      const to = argumentsEnd(s, i, declarations[name])
      span(at, to < 0 ? s.length : to, to >= 0)
      safe = to >= 0
      add(name === 'documentclass' || name === 'documentstyle' ? 'class' : beforeClass.has(name) ? 'beforeClass' : 'pre', at)
      i = to; continue
    }
    if (name === 'begin' || name === 'end') {
      const open = trivia(s, i), close = s[open] === '{' ? groupEnd(s, open) : -1
      const env = close < 0 ? '' : s.slice(open + 1, close - 1).trim()
      if (!env || !/^[\w@*-]+$/.test(env) || (env !== 'document' && 'document'.startsWith(env))) {
        span(at, close < 0 ? s.length : close, false); safe = false; break
      }
      i = close
      if (env === 'document') {
        span(at, i, true)
        if (stack.length) safe = false
        else add(name, at)
      } else if (name === 'end') {
        if (stack.pop() !== env) safe = false
      } else {
        // filecontents 常在文档类之前执行，不能当作正文移入 document。
        if (env === 'filecontents' || env === 'filecontents*') { safe = false; break }
        add('body', at)
        if (literal.has(env)) {
          const delimiter = `\\end{${env}}`
          let line = afterLine(s, i), found = false
          while (line < s.length) {
            const next = afterLine(s, line), text = s.slice(line, next).trimStart()
            if (text.startsWith(delimiter) && /^(?:\s|%|$)/.test(text.slice(delimiter.length))) {
              i = next - text.length + delimiter.length; found = true; break
            }
            line = next
          }
          safe = found
        } else stack.push(env)
      }
      continue
    }
    const knownBody = bodyCommand.test(name)
    if (!knownBody && names.some(n => n.startsWith(name))) {
      span(at, i, false); safe = false; break
    }
    add(name.length === 1 || knownBody ? 'body' : 'unknown', at)
    // 宏的参数中的示例命令只作文字处理，不能当作真正的结构标记。
    if (s[i] === '*') i++
    while (i < s.length) {
      const open = trivia(s, i)
      if (s[open] !== '[' && s[open] !== '{') break
      i = groupEnd(s, open)
      if (i < 0) { safe = false; break }
    }
  }
  const bodyAt = firstBody >= 0 ? firstBody : close >= 0 ? close : s.length
  return {
    hasDocumentClass: cls >= 0, hasBeginDocument: open >= 0, hasEndDocument: close >= 0,
    isSafe: safe && !stack.length && (open >= 0 || (!unknownFirst && !boundaryAmbiguous)),
    isSubfile: root, hasBody, hasContent, typingCommand,
    classAt: firstNonOption < 0 ? s.length : lineBoundary(s, firstNonOption),
    beginAt: bodyAt === s.length ? bodyAt : lineBoundary(s, bodyAt),
  }
}
function lineBoundary(s: string, pos: number) {
  const start = pos ? s.lastIndexOf('\n', pos - 1) + 1 : 0
  return /^[\t ]*$/.test(s.slice(start, pos)) ? start : pos
}
export function analyzeDocumentStructure(text: string) {
  const { hasDocumentClass, hasBeginDocument, hasEndDocument, isSafe, isSubfile, hasBody } = inspect(text)
  return { hasDocumentClass, hasBeginDocument, hasEndDocument, isSafe, isSubfile, hasBody }
}
export function isTypingPreambleCommand(text: string, cursorOffset = text.length) {
  return inspect(text, cursorOffset).typingCommand
}
export interface DocumentScaffoldPlan {
  changes: { from: number; to: number; insert: string }[]
  addedDocumentClass: boolean
  addedBeginDocument: boolean
  addedEndDocument: boolean
  mapSelection(anchor: number, head: number): { anchor: number; head: number }
}
export function planDocumentScaffold(doc: Text, options: { trigger: 'idle' | 'compile'; cursorOffset?: number }): DocumentScaffoldPlan | null {
  const s = doc.toString(), a = inspect(s, options.cursorOffset ?? s.length)
  const addedDocumentClass = !a.hasDocumentClass, addedBeginDocument = !a.hasBeginDocument, addedEndDocument = !a.hasEndDocument
  if ((!addedDocumentClass && !addedBeginDocument && !addedEndDocument) || !a.isSafe || a.isSubfile || !a.hasContent) return null
  if (options.trigger === 'idle' && ((!a.hasBody && addedBeginDocument && addedEndDocument) || a.typingCommand)) return null
  const parts: { pos: number; value: string; prefix: boolean }[] = []
  function insertLine(pos: number, line: string) {
    const needsBreak = pos > 0 && s[pos - 1] !== '\n' && parts.at(-1)?.pos !== pos
    parts.push({ pos, value: (needsBreak ? '\n' : '') + line + '\n', prefix: true })
  }
  if (addedDocumentClass) {
    // 只从实际源码判断中文，不让模板开头的中文说明注释左右类选择。
    const chinese = /\p{Script=Han}/u.test(s.replace(/\\[\s\S]|%[^\n]*/g, match => match.startsWith('%') ? '' : match))
    insertLine(a.classAt, chinese ? classZh : classEn)
  }
  if (addedBeginDocument) insertLine(a.beginAt, begin)
  if (addedEndDocument) parts.push({ pos: s.length, value: '\n' + end, prefix: false })
  const changes: DocumentScaffoldPlan['changes'] = []
  for (const { pos, value } of parts) {
    const last = changes.at(-1)
    if (last && last.from === pos) last.insert += value
    else changes.push({ from: pos, to: pos, insert: value })
  }
  // 同一旧偏移可同时插入 begin 和 end：选区应位于二者中间，而非统一左靠或右靠。
  const map = (offset: number) => parts.reduce((n, p) => n + (p.pos < offset || (p.pos === offset && p.prefix) ? p.value.length : 0), offset)
  return { changes, addedDocumentClass, addedBeginDocument, addedEndDocument, mapSelection: (anchor, head) => ({ anchor: map(anchor), head: map(head) }) }
}
