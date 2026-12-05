import type { Text } from '@codemirror/state'
import { latexStructure } from './structure'

/** Suggest one insertion only when the engine's diagnostic and both source positions agree. */
export function environmentRepair(doc: Text, message: string, errorLine: number) {
  const diagnostic = /\\begin\{([\w@*_.:-]+)\} on input line (\d+) ended by \\end\{([\w@*_.:-]+)\}/.exec(message)
  if (!diagnostic || !Number.isSafeInteger(errorLine) || errorLine < 1 || errorLine > doc.lines) return
  const [, missing, start, closing] = diagnostic
  if (missing === closing || Number(start) >= errorLine) return
  const structure = latexStructure(doc)
  if (structure.bounded) return
  const stack: typeof structure.environmentTokens = []
  for (const token of structure.environmentTokens) {
    if (token.kind === 'begin') { stack.push(token); continue }
    if (stack.at(-1)?.name === token.name) { stack.pop(); continue }
    const opener = stack.at(-1), line = doc.lineAt(token.from)
    if (line.number !== errorLine || token.name !== closing || opener?.name !== missing ||
        doc.lineAt(opener.from).number !== Number(start) || stack.at(-2)?.name !== closing) return
    const indent = doc.sliceString(line.from, token.from)
    if (!/^[ \t]*$/.test(indent)) return
    const insertion = indent + '\\end{' + missing + '}'
    return { from: line.from, to: line.from, insert: insertion + '\n', preview: insertion }
  }
}
