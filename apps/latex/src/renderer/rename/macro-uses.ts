import { LATEX_VERBATIM_ENVIRONMENTS } from '../language/vocabulary'

export interface MacroUse { name: string; start: number; depth: number }

/** Positions of literal control words, excluding comments, inline verbatim and code environments. */
export function scanMacroUses(text: string) {
  const uses: MacroUse[] = []
  const word = /[a-zA-Z@]+/y
  let depth = 0, complete = true, documentStart = text.length
  const unsafe = new Set(['catcode', 'csname', 'let', 'futurelet', 'begingroup', 'endgroup', 'ExplSyntaxOn',
    'scantokens', 'obeylines', 'string', 'detokenize', 'newenvironment', 'renewenvironment'])
  for (let i = 0; i < text.length;) {
    const char = text[i++]
    if (char === '%') { while (i < text.length && text[i] !== '\n' && text[i] !== '\r') i++; continue }
    if (char === '{') { depth++; continue }
    if (char === '}') { if (--depth < 0) complete = false; continue }
    if (char !== '\\') continue
    const start = i
    word.lastIndex = start
    const match = word.exec(text)
    if (!match) { i++; continue }
    const name = match[0]
    i = word.lastIndex
    if (name === 'verb') {
      if (text[i] === '*') i++
      const delim = text[i++]
      while (i < text.length && text[i] !== delim && text[i] !== '\n' && text[i] !== '\r') i++
      if (!delim || text[i] !== delim) complete = false
      else i++
      continue
    }
    if (name === 'begin') {
      const env = /^\s*\{([^}\s]+)\}/.exec(text.slice(i, i + 160))
      if (env?.[1] === 'document') documentStart = Math.min(documentStart, start - 1)
      if (env && (LATEX_VERBATIM_ENVIRONMENTS.has(env[1]) || /^(?:BVerbatim|LVerbatim|filecontents\*?)$/.test(env[1]))) {
        const closing = '\\end{' + env[1] + '}', at = text.indexOf(closing, i + env[0].length)
        if (at < 0) { complete = false; break }
        i = at + closing.length
        continue
      }
    }
    if (unsafe.has(name) || /^if/.test(name) || ['else', 'fi', 'unless', 'newif'].includes(name)) complete = false
    uses.push({ name, start, depth })
    if (uses.length > 50000) { complete = false; break }
  }
  return { uses, documentStart, complete: complete && depth === 0 }
}
