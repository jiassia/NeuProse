const INLINE_MATH_RE = /\$(?!\s)([^$\n]*[^\\\s$])\$(?![$\d])/g
const CURRENCY_SPAN_RE = /^\d[\d.,]*(?:\s+[\p{L}\p{N}]+)*\s+\d[\d.,]*$/u

const UNESCAPED_DOLLAR_RE = /(?<!\\)(?:\\\\)*\$/
const UNESCAPED_PAREN_RE = /(?<!\\)(?:\\\\)*\\\(/

export function strictInlineMathStart(src: string): number {
  const dollar = UNESCAPED_DOLLAR_RE.exec(src)
  const paren = UNESCAPED_PAREN_RE.exec(src)
  const positions = [
    dollar ? dollar.index + dollar[0].length - 1 : -1,
    paren ? paren.index + paren[0].length - 2 : -1,
  ].filter((position) => position >= 0)
  return positions.length ? Math.min(...positions) : -1
}

export function matchInlineMath(src: string): { raw: string; latex: string; delimiter?: string } | undefined {
  if (src.startsWith('\\(')) {
    const match = /^\\\(([^\n]+?)\\\)/.exec(src)
    if (!match || !match[1].trim()) return undefined
    return { raw: match[0], latex: match[1].trim(), delimiter: 'paren' }
  }
  INLINE_MATH_RE.lastIndex = 0
  const match = INLINE_MATH_RE.exec(src)
  if (!match || match.index !== 0 || CURRENCY_SPAN_RE.test(match[1])) return undefined
  return { raw: match[0], latex: match[1].trim() }
}

export function containsMathSyntax(text: string): boolean {
  for (let i = strictInlineMathStart(text); i >= 0;) {
    const rest = text.slice(i)
    if (rest.startsWith('$$') || matchInlineMath(rest)) return true
    const next = strictInlineMathStart(text.slice(i + 1))
    i = next < 0 ? -1 : i + 1 + next
  }
  return false
}
