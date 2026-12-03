import type { ProjectSnapshot, SnapshotFile } from '../project-authority'
import { posix } from 'node:path'

// These classes do not select a CJK font themselves. Other classes may do so
// through code outside the project, which cannot safely be inferred here.
const plainClasses = new Set(['article', 'report', 'book', 'amsart', 'amsbook', 'amsproc'])
const ownFontSetup = /\\(?:setCJK\w*|newCJK\w*|CJK(?:fontspec|family|encoding|rmdefault|sfdefault|ttdefault)\w*|xeCJK\w*|ctexset|fontspec|set(?:main|sans|mono)font|newfont(?:family|face)|defaultfontfeatures|XeTeX(?:interchartoks|charclass)|font\s*\\)/
const opaquePreamble = /^(?:catcode|endlinechar|escapechar|ExplSyntaxOn|csname|expandafter|def|edef|gdef|xdef|let|futurelet|endinput|if[a-zA-Z@]*|else|fi)$/

function afterLine(text: string, start: number): number {
  const end = text.indexOf('\n', start)
  return end < 0 ? text.length : end + 1
}

function trivia(text: string, start: number): number {
  let i = start
  while (i < text.length) {
    if (/\s/.test(text[i])) i++
    else if (text[i] === '%') i = afterLine(text, i)
    else break
  }
  return i
}

function commandEnd(text: string, slash: number): number {
  let i = slash + 1
  while (i < text.length && /[a-zA-Z@]/.test(text[i])) i++
  return i === slash + 1 ? Math.min(i + 1, text.length) : i
}

// Read a normal TeX group without interpreting control sequences inside it.
function group(text: string, start: number, open: '{' | '['): { end: number; value: string } | null {
  if (text[start] !== open) return null
  let braces = 0
  for (let i = start + 1; i < text.length;) {
    const ch = text[i]
    if (ch === '%') { i = afterLine(text, i); continue }
    if (ch === '\\') { i = commandEnd(text, i); continue }
    if (ch === '{') braces++
    else if (ch === '}') {
      if (open === '{' && braces === 0) return { end: i + 1, value: text.slice(start + 1, i) }
      if (--braces < 0) return null
    } else if (ch === ']' && open === '[' && braces === 0) {
      return { end: i + 1, value: text.slice(start + 1, i) }
    }
    i++
  }
  return null
}

function skipVerb(text: string, start: number): number {
  let i = start
  if (text[i] === '*') i++
  const delimiter = text[i]
  if (!delimiter || /\s/.test(delimiter)) return -1
  const close = text.indexOf(delimiter, i + 1)
  return close < 0 || close >= afterLine(text, i) ? -1 : close + 1
}

/** Find an unambiguous top-level document start in a conventional root file. */
function documentStart(text: string): number | null {
  let depth = 0, foundClass = false
  for (let i = 0; i < text.length;) {
    const ch = text[i]
    if (ch === '%') { i = afterLine(text, i); continue }
    if (ch === '{') { depth++; i++; continue }
    if (ch === '}') { if (--depth < 0) return null; i++; continue }
    if (ch !== '\\') { i++; continue }
    const at = i
    i = commandEnd(text, i)
    const name = text.slice(at + 1, i)
    if (name === 'verb' || name === 'lstinline') {
      i = skipVerb(text, i)
      if (i < 0) return null
      continue
    }
    if (depth || !name) continue
    if (opaquePreamble.test(name)) return null
    if (name === 'documentclass') {
      if (foundClass) return null
      let next = trivia(text, i)
      if (text[next] === '[') {
        const options = group(text, next, '[')
        if (!options) return null
        next = trivia(text, options.end)
      }
      const cls = group(text, next, '{')
      if (!cls || !plainClasses.has(cls.value.trim())) return null
      foundClass = true
      i = cls.end
    } else if (name === 'begin') {
      const env = group(text, trivia(text, i), '{')
      if (!env) return null
      const value = env.value.trim()
      if (value === 'document') return foundClass ? at : null
      if (value !== 'filecontents' && value !== 'filecontents*') return null
      const end = new RegExp(`\\\\end\\s*\\{\\s*${value.replace('*', '\\*')}\\s*\\}`, 'g')
      end.lastIndex = env.end
      const match = end.exec(text)
      if (!match) return null
      i = match.index + match[0].length
    } else if (name === 'end') return null
  }
  return null
}

function visibleHan(text: string): boolean {
  const tokens = /%|\\(?:verb|lstinline)\*?(?![a-zA-Z])|\\[\s\S]|\p{Script=Han}/gu
  let match: RegExpExecArray | null
  while ((match = tokens.exec(text))) {
    if (match[0] === '%') tokens.lastIndex = afterLine(text, match.index)
    else if (/^\\(?:verb|lstinline)/.test(match[0])) {
      const end = skipVerb(text, tokens.lastIndex - (match[0].endsWith('*') ? 1 : 0))
      if (end < 0) return false
      tokens.lastIndex = end
    } else if (!match[0].startsWith('\\')) return true
  }
  return false
}

function withoutComments(text: string): string {
  return text.replace(/\\[^\r\n]|%[^\r\n]*/g, (match) => match[0] === '%' ? '' : match)
}

function utf8(file: SnapshotFile): string | null {
  try { return new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(file.bytes) } catch { return null }
}

interface Dependency { target: string; package: boolean }
function dependencies(text: string): { files: Dependency[]; dynamic: boolean } {
  const files: Dependency[] = []
  let dynamic = false
  // Only follow literal includes and project-local packages. Ignore comments,
  // verbatim text and escaped backslashes when reading the dependency graph.
  const tokens = /%|\\(?:verb|lstinline)\*?(?![a-zA-Z])|\\(begin|input|include|subfile|usepackage|RequirePackage)(?![a-zA-Z@])|\\[\s\S]/gu
  let match: RegExpExecArray | null
  while ((match = tokens.exec(text))) {
    if (match[0] === '%') { tokens.lastIndex = afterLine(text, match.index); continue }
    if (/^\\(?:verb|lstinline)/.test(match[0])) {
      const end = skipVerb(text, tokens.lastIndex - (match[0].endsWith('*') ? 1 : 0))
      if (end < 0) { dynamic = true; break }
      tokens.lastIndex = end
      continue
    }
    const name = match[1]
    if (!name) continue
    let next = trivia(text, tokens.lastIndex)
    if (name === 'begin') {
      const env = group(text, next, '{')
      if (!env) continue
      const value = env.value.trim()
      if (/^(?:verbatim\*?|Verbatim|lstlisting|minted|comment|filecontents\*?)$/.test(value)) {
        const end = new RegExp(`\\\\end\\s*\\{\\s*${value.replace('*', '\\*')}\\s*\\}`, 'g')
        end.lastIndex = env.end
        const close = end.exec(text)
        if (!close) { dynamic = true; break }
        tokens.lastIndex = close.index + close[0].length
      }
      continue
    }
    const packageCommand = name === 'usepackage' || name === 'RequirePackage'
    if (packageCommand && text[next] === '[') {
      const options = group(text, next, '[')
      if (!options) { dynamic = true; break }
      next = trivia(text, options.end)
    }
    const argument = group(text, next, '{')
    const raw = argument?.value ?? (!packageCommand ? /^[^\s%{}\\]+/.exec(text.slice(next))?.[0] : undefined)
    if (argument) tokens.lastIndex = argument.end
    else if (raw) tokens.lastIndex = next + raw.length
    if (!raw) { if (!packageCommand) dynamic = true; continue }
    for (const target of raw.split(',').map((value) => value.trim())) {
      if (!target || /[\\{}#$%~]|^[\/]|^[a-z]:/i.test(target)) { if (!packageCommand) dynamic = true; continue }
      files.push({ target, package: packageCommand })
    }
  }
  return { files, dynamic }
}

/** The offset is in the original byte buffer; the source and its line numbers stay intact. */
export function cjkFallbackOffset(snapshot: ProjectSnapshot): number | null {
  const root = snapshot.files.find((file) => file.fileId === snapshot.rootId)
  if (!root) return null
  const rootText = utf8(root)
  if (rootText === null) return null
  const start = documentStart(rootText)
  if (start === null) return null
  const paths = new Map(snapshot.files.map((file) => [file.relativePath.toLowerCase(), file]))
  const queue = [root]
  const visited = new Set<string>()
  let hasHan = false
  while (queue.length) {
    const file = queue.pop()!
    if (visited.has(file.fileId)) continue
    visited.add(file.fileId)
    const text = file === root ? rootText : utf8(file)
    if (text === null) return null
    if (ownFontSetup.test(withoutComments(text))) return null
    if (!hasHan && visibleHan(text)) hasHan = true
    const parsed = dependencies(text)
    if (parsed.dynamic) return null
    for (const dependency of parsed.files) {
      const path = posix.normalize(dependency.target)
      if (path === '..' || path.startsWith('../')) return null
      const ext = dependency.package ? '.sty' : '.tex'
      const candidates = /\.[^/]+$/.test(path) ? [path] : [path, path + ext]
      // XeTeX starts in the project build directory, so project-relative paths
      // take precedence even when the referring source is in a subdirectory.
      const child = candidates.map((candidate) => paths.get(candidate.toLowerCase())).find(Boolean)
      if (child?.kind === 'text') queue.push(child)
      else if (!dependency.package) return null
    }
  }
  return hasHan ? Buffer.byteLength(rootText.slice(0, start), 'utf8') : null
}

export interface CjkFallbackFonts { regular: boolean; bold: boolean; italic: boolean }

/** Inject only into the disposable build copy, on the same line as document start. */
export function addCjkFallback(source: Buffer, offset: number, fonts: CjkFallbackFonts): Buffer {
  const options = [fonts.bold ? 'BoldFont=FandolSong-Bold.otf' : '', fonts.italic ? 'ItalicFont=FandolKai-Regular.otf' : ''].filter(Boolean)
  const select = `\\setCJKmainfont${options.length ? `[${options.join(',')}]` : ''}{FandolSong-Regular.otf}`
  const setup = fonts.regular
    ? `\\IfFileExists{xeCJK.sty}{\\RequirePackage{xeCJK}${select}\\typeout{NeuProse: automatic Chinese font fallback enabled.}}{\\typeout{Package NeuProse Warning: The xeCJK package is unavailable for Chinese text.}}`
    : '\\typeout{Package NeuProse Warning: The Fandol Chinese font is unavailable.}'
  // The preamble may have loaded its font setup indirectly through a class or package.
  // Avoid loading xeCJK late if fontspec, CJK, babel or polyglossia is already active.
  const injection = `\\ifdefined\\fontspec\\else\\ifdefined\\setCJKmainfont\\else\\ifdefined\\CJKfamily\\else\\csname @ifpackageloaded\\endcsname{babel}{}{\\csname @ifpackageloaded\\endcsname{polyglossia}{}{${setup}}}\\fi\\fi\\fi`
  return Buffer.concat([source.subarray(0, offset), Buffer.from(injection, 'utf8'), source.subarray(offset)])
}
