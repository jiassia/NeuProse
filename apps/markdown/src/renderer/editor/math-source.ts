export function mathSource(type: string | undefined, attrs: Record<string, unknown>): string | null {
  if (type !== 'inlineMath' && type !== 'blockMath') return null
  const latex = typeof attrs.latex === 'string' ? attrs.latex : ''
  if (type === 'inlineMath')
    return attrs.delimiter === 'paren' ? `\\(${latex}\\)` : `$${latex}$`
  return attrs.delimiter === 'bracket' ? `\\[\n${latex}\n\\]` : `$$\n${latex}\n$$`
}
