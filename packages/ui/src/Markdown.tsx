import { Fragment, useEffect, useState, type ReactNode } from 'react'
import katex from 'katex'

export interface MarkdownNav {

  scheme: string
  onNavigate: (href: string) => void
}

export interface MarkdownImage {

  resolve?: (href: string) => string | undefined
}

function matchNav(navs: readonly MarkdownNav[], href: string): MarkdownNav | undefined {
  return navs.find((n) => href.startsWith(n.scheme))
}

const HREF = /(?:[^\s()]|\([^\s()]*\))+/.source
const INLINE_RE = new RegExp(
  `(\`[^\`\\n]+\`|(?<!\\\\)\\\\\\([^\\n]+?\\\\\\)|(?<![\\\\$])\\$(?![\\s$])[^$\\n]*?[^\\s$]\\$(?![\\d$])|~~[^~\\n]+?~~|\\*\\*[^*\\n]+?\\*\\*|\\*[^*\\n]+?\\*|!\\[[^\\]\\n]*\\]\\(${HREF}\\)|\\[[^\\]\\n]+\\]\\(${HREF}\\))`,
  'g',
)
const LINK_RE = new RegExp(`^\\[([^\\]]+)\\]\\((${HREF})\\)$`)
const IMG_RE = new RegExp(`^!\\[([^\\]]*)\\]\\((${HREF})\\)$`)

const IMG_LINE_RE = new RegExp(`^\\s*!\\[([^\\]]*)\\]\\((${HREF})\\)$`)
const CURRENCY_SPAN_RE = /^\d[\d.,]*(?:\s+[\p{L}\p{N}]+)*\s+\d[\d.,]*$/u

function MathFormula({ latex, block = false }: { latex: string; block?: boolean }) {
  const html = katex.renderToString(latex, {
    displayMode: block,
    throwOnError: false,
    trust: false,
    strict: 'ignore',
    maxExpand: 1000,
  })
  return <span className={block ? 'ai-md-math-block' : 'ai-md-math-inline'} dangerouslySetInnerHTML={{ __html: html }} />
}

function Diagram({ language, source }: { language: string; source: string }) {
  const [result, setResult] = useState<{ source: string; svg?: string; error?: string }>()
  useEffect(() => {
    let cancelled = false
    setResult(undefined)
    void import('./markdown-diagrams').then(({ renderDiagram }) => renderDiagram(language, source))
      .then((next) => { if (!cancelled) setResult({ source, ...next }) })
      .catch((error: unknown) => {
        if (!cancelled) setResult({ source, error: error instanceof Error ? error.message : String(error) })
      })
    return () => { cancelled = true }
  }, [language, source])
  if (result?.source === source && result.svg) {
    return <div className="ai-md-diagram"><img src={`data:image/svg+xml;charset=utf-8,${encodeURIComponent(result.svg)}`} alt={`${language} 图表`} /></div>
  }
  return <div className="ai-md-diagram-fallback">
    <pre className="ai-md-pre"><code>{source}</code></pre>
    {result?.error && <span className="ai-md-diagram-error">图表暂时无法渲染：{result.error}</span>}
  </div>
}

function renderInline(
  text: string,
  navs: readonly MarkdownNav[],
  images?: MarkdownImage,
): ReactNode[] {
  const out: ReactNode[] = []
  let last = 0
  let key = 0
  for (const m of text.matchAll(INLINE_RE)) {
    const i = m.index ?? 0
    if (i > last) out.push(text.slice(last, i))
    const tok = m[0] ?? ''
    if (tok.startsWith('`')) out.push(<code key={key++}>{tok.slice(1, -1)}</code>)
    else if (tok.startsWith('\\(')) out.push(<MathFormula key={key++} latex={tok.slice(2, -2)} />)
    else if (tok.startsWith('$')) {
      const latex = tok.slice(1, -1)
      if (CURRENCY_SPAN_RE.test(latex)) out.push(tok)
      else out.push(<MathFormula key={key++} latex={latex} />)
    }
    else if (tok.startsWith('~~')) out.push(<del key={key++}>{renderInline(tok.slice(2, -2), navs, images)}</del>)
    else if (tok.startsWith('**'))

      out.push(<strong key={key++}>{renderInline(tok.slice(2, -2), navs, images)}</strong>)
    else if (tok.startsWith('![')) {

      const img = IMG_RE.exec(tok)
      const src = img ? images?.resolve?.(img[2] ?? '') : undefined
      if (img && src) {
        out.push(
          <img key={key++} className="ai-md-img" src={src} alt={img[1] ?? ''} loading="lazy" />,
        )
      } else out.push(tok)
    } else if (tok.startsWith('[')) {
      const link = LINK_RE.exec(tok)
      const href = link?.[2] ?? ''
      const hit = link ? matchNav(navs, href) : undefined
      if (link && hit) {
        out.push(
          <a
            key={key++}
            className="ai-md-nav"
            href={href}
            onClick={(e) => {
              e.preventDefault()
              hit.onNavigate(href)
            }}
          >
            {link[1]}
          </a>,
        )
      } else {
        out.push(tok)
      }
    } else out.push(<em key={key++}>{renderInline(tok.slice(1, -1), navs, images)}</em>)
    last = i + tok.length
  }
  if (last < text.length) out.push(text.slice(last))
  return out
}

type CellAlign = 'left' | 'center' | 'right' | undefined

type MdBlock =
  | { kind: 'p'; lines: string[] }
  | { kind: 'ul'; items: string[] }
  | { kind: 'ol'; items: string[] }
  | { kind: 'h'; text: string; level: number }
  | { kind: 'table'; align: CellAlign[]; head: string[]; rows: string[][] }
  | { kind: 'code'; lines: string[]; language: string; fence: string; closed: boolean }
  | { kind: 'math'; lines: string[]; delimiter: string; closed: boolean }
  | { kind: 'quote'; lines: string[] }
  | { kind: 'rule' }
  | { kind: 'img'; alt: string; href: string }

const DELIM_CELL_RE = /^\s*:?-+:?\s*$/

function splitCells(line: string): string[] {
  const cells: string[] = []
  let cur = ''
  let inCode = false
  for (let i = 0; i < line.length; i++) {
    const ch = line[i]
    if (ch === '\\' && line[i + 1] === '|') {
      cur += '|'
      i++
    } else if (ch === '`') {
      inCode = !inCode
      cur += ch
    } else if (ch === '|' && !inCode) {
      cells.push(cur)
      cur = ''
    } else cur += ch
  }
  cells.push(cur)
  if (cells.length && !cells[0]?.trim()) cells.shift()
  if (cells.length && !cells[cells.length - 1]?.trim()) cells.pop()
  return cells.map((c) => c.trim())
}

function parseDelimiterRow(line: string): CellAlign[] | null {
  if (!line.includes('-')) return null
  const cells = splitCells(line)
  if (!cells.length || !cells.every((c) => DELIM_CELL_RE.test(c))) return null
  return cells.map((c) => {
    const l = c.startsWith(':')
    const r = c.endsWith(':')
    if (l && r) return 'center'
    if (r) return 'right'
    if (l) return 'left'
    return undefined
  })
}

function parseBlocks(text: string): MdBlock[] {
  const blocks: MdBlock[] = []
  let cur: MdBlock | null = null
  const flush = (): void => {
    if (cur) {
      blocks.push(cur)
      cur = null
    }
  }
  const lines = text.split('\n')
  for (let idx = 0; idx < lines.length; idx++) {
    const raw = lines[idx] ?? ''
    const line = raw.trimEnd()
    if (cur?.kind === 'code') {
      const closing = /^\s*(`{3,}|~{3,})\s*$/.exec(line)
      if (closing && closing[1]![0] === cur.fence[0] && closing[1]!.length >= cur.fence.length) {
        cur.closed = true
        flush()
      }
      else cur.lines.push(raw)
      continue
    }
    if (cur?.kind === 'math') {
      const end = line.indexOf(cur.delimiter)
      if (end >= 0 && !line.slice(end + cur.delimiter.length).trim()) {
        if (line.slice(0, end).trim()) cur.lines.push(line.slice(0, end))
        cur.closed = true
        flush()
      } else cur.lines.push(raw)
      continue
    }
    if (!line.trim()) {
      flush()
      continue
    }

    const img = IMG_LINE_RE.exec(line)
    if (img) {
      flush()
      blocks.push({ kind: 'img', alt: img[1] ?? '', href: img[2] ?? '' })
      continue
    }
    const fence = /^\s*(`{3,}|~{3,})\s*([^\s`~]*)[^\n]*$/.exec(line)
    if (fence) {
      flush()
      cur = { kind: 'code', lines: [], language: (fence[2] ?? '').toLowerCase(), fence: fence[1]!, closed: false }
      continue
    }
    const math = /^\s*(\$\$|\\\[)(.*)$/.exec(line)
    if (math) {
      flush()
      const delimiter = math[1] === '$$' ? '$$' : '\\]'
      const rest = math[2] ?? ''
      const end = rest.indexOf(delimiter)
      if (end >= 0 && !rest.slice(end + delimiter.length).trim()) {
        blocks.push({ kind: 'math', lines: [rest.slice(0, end)], delimiter, closed: true })
      } else cur = { kind: 'math', lines: rest.trim() ? [rest] : [], delimiter, closed: false }
      continue
    }
    const quote = /^\s*>\s?(.*)$/.exec(line)
    if (quote) {
      if (cur?.kind !== 'quote') { flush(); cur = { kind: 'quote', lines: [] } }
      cur.lines.push(quote[1] ?? '')
      continue
    }
    if (/^\s*(?:(?:\*\s*){3,}|(?:-\s*){3,}|(?:_\s*){3,})$/.test(line)) {
      flush()
      blocks.push({ kind: 'rule' })
      continue
    }
    if (cur?.kind === 'table') {
      if (line.includes('|')) {
        const width = cur.head.length
        const cells = splitCells(line).slice(0, width)
        while (cells.length < width) cells.push('')
        cur.rows.push(cells)
        continue
      }
      flush()
    }
    if (line.includes('|')) {
      const align = parseDelimiterRow(lines[idx + 1] ?? '')
      if (align) {
        const head = splitCells(line)
        if (head.length === align.length) {
          flush()
          cur = { kind: 'table', align, head, rows: [] }
          idx++
          continue
        }
      }
    }
    const h = /^(#{1,6})\s+(.*)$/.exec(line)
    if (h) {
      flush()
      blocks.push({ kind: 'h', text: h[2] ?? '', level: (h[1] ?? '#').length })
      continue
    }
    const ul = /^\s*[-*•]\s+(.*)$/.exec(line)
    if (ul) {
      if (cur?.kind !== 'ul') {
        flush()
        cur = { kind: 'ul', items: [] }
      }
      cur.items.push(ul[1] ?? '')
      continue
    }
    const ol = /^\s*\d+[.、)]\s+(.*)$/.exec(line)
    if (ol) {
      if (cur?.kind !== 'ol') {
        flush()
        cur = { kind: 'ol', items: [] }
      }
      cur.items.push(ol[1] ?? '')
      continue
    }
    if (cur?.kind !== 'p') {
      flush()
      cur = { kind: 'p', lines: [] }
    }
    cur.lines.push(line)
  }
  flush()
  return blocks
}

export function Markdown({
  text,
  nav,
  navs,
  images,
}: {
  text: string
  nav?: MarkdownNav
  navs?: readonly MarkdownNav[]
  images?: MarkdownImage
}): React.JSX.Element {

  const navList: readonly MarkdownNav[] = nav ? [nav, ...(navs ?? [])] : (navs ?? [])
  return (
    <div className="ai-md">
      {parseBlocks(text).map((b, i) => {
        if (b.kind === 'h') {

          return (
            <p key={i} className={`ai-md-h ai-md-h${b.level}`}>
              {renderInline(b.text, navList, images)}
            </p>
          )
        }
        if (b.kind === 'img') {
          const src = images?.resolve?.(b.href)

          if (!src) return <p key={i}>{`![${b.alt}](${b.href})`}</p>
          return <img key={i} className="ai-md-img" src={src} alt={b.alt} loading="lazy" />
        }
        if (b.kind === 'ul' || b.kind === 'ol') {
          const items = b.items.map((it, j) => {
            const task = /^\[([ xX])\]\s+(.*)$/.exec(it)
            return <li key={j}>{task ? <><input type="checkbox" checked={task[1]!.toLowerCase() === 'x'} readOnly /> {renderInline(task[2]!, navList, images)}</> : renderInline(it, navList, images)}</li>
          })
          return b.kind === 'ul' ? <ul key={i}>{items}</ul> : <ol key={i}>{items}</ol>
        }
        if (b.kind === 'rule') return <hr key={i} />
        if (b.kind === 'quote') return <blockquote key={i}>{b.lines.map((line, j) => <Fragment key={j}>{j > 0 && <br />}{renderInline(line, navList, images)}</Fragment>)}</blockquote>
        if (b.kind === 'math') {
          if (b.closed) return <MathFormula key={i} latex={b.lines.join('\n').trim()} block />
          return <p key={i}>{(b.delimiter === '$$' ? '$$' : '\\[') + b.lines.join('\n')}</p>
        }
        if (b.kind === 'code') {
          if (b.closed && (b.language === 'mermaid' || b.language === 'wavedrom')) {
            return <Diagram key={i} language={b.language} source={b.lines.join('\n')} />
          }
          return (
            <pre key={i} className="ai-md-pre">
              <code>{b.lines.join('\n')}</code>
            </pre>
          )
        }
        if (b.kind === 'table') {
          const cellStyle = (j: number): React.CSSProperties | undefined =>
            b.align[j] ? { textAlign: b.align[j] } : undefined
          return (
            <div key={i} className="ai-md-table-wrap">
              <table className="ai-md-table">
                <thead>
                  <tr>
                    {b.head.map((c, j) => (
                      <th key={j} style={cellStyle(j)}>
                        {renderInline(c, navList, images)}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {b.rows.map((row, r) => (
                    <tr key={r}>
                      {row.map((c, j) => (
                        <td key={j} style={cellStyle(j)}>
                          {renderInline(c, navList, images)}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )
        }
        return (
          <p key={i}>
            {b.lines.map((ln, j) => (
              <Fragment key={j}>
                {j > 0 && <br />}
                {renderInline(ln, navList, images)}
              </Fragment>
            ))}
          </p>
        )
      })}
    </div>
  )
}
