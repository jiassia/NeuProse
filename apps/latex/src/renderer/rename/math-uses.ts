import { latexMathRegions } from '../language/latex-format'

export interface MathUse {
  name: string
  from: number
  formulaStart: number
}

const literalArgument = new Set(['text', 'textnormal', 'textrm', 'textsf', 'texttt', 'textup', 'textit', 'textbf', 'mbox', 'hbox', 'operatorname', 'label', 'tag', 'ref', 'eqref'])
const mathCommands = new Set([
  'frac', 'dfrac', 'tfrac', 'sqrt', 'binom', 'left', 'right', 'big', 'Big', 'bigg', 'Bigg', 'bigl', 'bigr',
  'mathrm', 'mathbf', 'mathit', 'mathsf', 'mathtt', 'mathbb', 'mathcal', 'mathfrak', 'boldsymbol', 'mathop',
  'overline', 'underline', 'overbrace', 'underbrace', 'hat', 'widehat', 'bar', 'dot', 'ddot', 'vec', 'tilde',
  'cdot', 'times', 'div', 'pm', 'mp', 'le', 'leq', 'ge', 'geq', 'ne', 'neq', 'approx', 'equiv', 'in', 'notin',
  'sum', 'prod', 'int', 'iint', 'lim', 'sin', 'cos', 'tan', 'log', 'ln', 'exp', 'min', 'max', 'det', 'infty',
  'alpha', 'beta', 'gamma', 'delta', 'epsilon', 'theta', 'lambda', 'mu', 'nu', 'pi', 'rho', 'sigma', 'tau', 'phi', 'omega',
  'Gamma', 'Delta', 'Theta', 'Lambda', 'Pi', 'Sigma', 'Phi', 'Omega', 'quad', 'qquad', 'nonumber', 'notag',
  'ldots', 'cdots', 'dots', 'to', 'rightarrow', 'leftarrow', 'mapsto', 'partial', 'nabla',
])
const escapedMathSymbols = new Set(['\\', '{', '}', '%', '&', '_', ',', ';', ':', '!', ' ', '[', ']', '|'])
const wordCharacter = /[\p{L}\p{N}]/u
const controlSequence = /\\([A-Za-z]+|[^\r\n])/y

function skipComment(text: string, from: number, end: number): number {
  let index = from + 1
  while (index < end && text[index] !== '\r' && text[index] !== '\n') index++
  return index
}

function skipLiteralArgument(text: string, start: number, end: number): number {
  let index = start + Number(text[start] === '*')
  while (index < end) {
    if (text[index] === '%') index = skipComment(text, index, end)
    else if (/\s/u.test(text[index]!)) index++
    else break
  }
  if (text[index] !== '{') return -1
  let depth = 1
  for (index++; index < end;) {
    const char = text[index++]
    if (char === '\\') index++
    else if (char === '%') index = skipComment(text, index - 1, end)
    else if (char === '{') depth++
    else if (char === '}' && --depth === 0) return index
  }
  return -1
}

export function scanMathUses(text: string): MathUse[] {
  return latexMathRegions(text).flatMap(({ from, to }) => {
    const uses: MathUse[] = []
    let depth = 0
    for (let index = from; index < to;) {
      const char = text[index]!
      if (char === '%') { index = skipComment(text, index, to); continue }
      if (char === '\\') {
        controlSequence.lastIndex = index
        const command = controlSequence.exec(text)?.[1]
        if (!command || controlSequence.lastIndex > to) return []
        index = controlSequence.lastIndex
        if (literalArgument.has(command)) {
          index = skipLiteralArgument(text, index, to)
          if (index < 0) return []
        } else if (!mathCommands.has(command) && !escapedMathSymbols.has(command)) return []
        continue
      }
      if (char === '{') depth++
      if (char === '}' && --depth < 0) return []
      if (char === '$' || char === '#') return []
      if (/^[A-Za-z]$/.test(char) && !wordCharacter.test(text[index - 1] ?? '') && !wordCharacter.test(text[index + 1] ?? '')) {
        uses.push({ name: char, from: index, formulaStart: from })
      }
      index++
    }
    return depth === 0 ? uses : []
  })
}
