const texTextEscapes: Record<string, string> = {
  '\\': '\\textbackslash{}', '{': '\\{', '}': '\\}', '#': '\\#', '$': '\\$', '%': '\\%',
  '&': '\\&', '_': '\\_', '^': '\\textasciicircum{}', '~': '\\textasciitilde{}',
}

export const texText = (text: string) => text.trim().replace(/[\\{}#$%&_^~]/g, char => texTextEscapes[char]!)
export const validLabel = (value: string) => /^[a-zA-Z0-9:_.-]+$/.test(value)

export function relativePath(value: string): string | null {
  const clean = value.trim().replace(/\\/g, '/')
  // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
  if (!clean || /[\u0000-\u001f:*?"<>|]/.test(clean) || clean.split('/').some(part => !part || part === '.' || part === '..')) return null
  return clean
}

export function figurePath(value: string): string | null {
  const clean = relativePath(value)
  // 在 TeX 读取 detokenize 参数前，部分符号已被解释，不能直接用于文件名。
  return clean && !/[{}%#^]/.test(clean) ? clean : null
}

export function tableSnippet(cells: readonly (readonly string[])[], caption: string, label: string): string {
  const lines = [String.raw`\begin{table}[htbp]`, String.raw`  \centering`]
  if (caption.trim() || label) lines.push(`  \\caption{${texText(caption)}}`)
  if (label) lines.push(`  \\label{${label}}`)
  lines.push(`  \\begin{tabular}{${'l'.repeat(cells[0]?.length ?? 1)}}`, String.raw`    \toprule`)
  cells.forEach((row, index) => {
    lines.push(`    ${row.map(texText).join(' & ')} ${String.raw`\\`}`)
    if (index === 0 && cells.length > 1) lines.push(String.raw`    \midrule`)
  })
  lines.push(String.raw`    \bottomrule`, String.raw`  \end{tabular}`, String.raw`\end{table}`)
  return `\n${lines.join('\n')}\n`
}

export function figureSnippet(path: string, width: number, caption: string, label: string): string {
  const lines = [String.raw`\begin{figure}[htbp]`, String.raw`  \centering`,
    String.raw`  \includegraphics[width=${width / 100}\linewidth]{\detokenize{${path}}}`]
  if (caption.trim() || label) lines.push(`  \\caption{${texText(caption)}}`)
  if (label) lines.push(`  \\label{${label}}`)
  lines.push(String.raw`\end{figure}`)
  return `\n${lines.join('\n')}\n`
}

export const BIB_TYPES = ['article', 'book', 'inproceedings', 'misc'] as const
export type BibType = typeof BIB_TYPES[number]
export type BibField = 'title' | 'author' | 'year' | 'journal' | 'publisher' | 'booktitle' | 'url' | 'doi'

export function bibSnippet(type: BibType, key: string, fields: readonly (readonly [BibField, string])[]): string {
  const lines = fields.flatMap(([field, value]) => {
    if (!value.trim()) return []
    const content = field === 'url' || field === 'doi'
      ? value.trim().replace(/[{}]/g, char => char === '{' ? '%7B' : '%7D')
      : texText(value)
    return [`  ${field} = {${content}},`]
  })
  return `\n@${type}{${key},\n${lines.join('\n')}\n}\n`
}
