import { getTextSerializersFromSchema, type Editor } from '@tiptap/core'
import type { Mark, Node } from '@tiptap/pm/model'
import type { CSSProperties, ReactNode } from 'react'
import katex from 'katex'
import {
  AGENT_SELECTION_QUOTE_MAX_CHARACTERS,
  prepareAgentSelectionQuote,
} from '../../../../../packages/agent-runtime/src/ui-contracts'
import { placeholderSource } from '../editor/redact'
import { projectedMarkdownMath, projectedMarkdownPicture } from './selection-quote'
import './selection-preview.css'

interface Run { text: string; style?: CSSProperties; withheld?: boolean; math?: { latex: string; block: boolean } }
interface Block {
  runs: Run[]
  kind?: 'heading' | 'code' | 'paragraph'
  level?: number
  quote?: boolean
  marker?: string
  table?: number
  row?: number
  cell?: number
}
interface Picture { offset: number; length: number; dataUrl?: string }

function runStyle(marks: readonly Mark[]): CSSProperties {
  const style: CSSProperties = {}
  for (const mark of marks) {
    if (mark.type.name === 'bold') style.fontWeight = 'bold'
    if (mark.type.name === 'italic') style.fontStyle = 'italic'
    if (mark.type.name === 'strike') style.textDecorationLine = 'line-through'
    if (mark.type.name === 'code') { style.fontFamily = 'monospace'; style.background = '#edf0f3' }
    if (mark.type.name === 'link') { style.color = '#326fc0'; style.textDecorationLine = 'underline' }
    if (mark.type.name === 'highlight') style.background = '#fff0a5'
  }
  return style
}

function blockInfo(editor: Editor, node: Node, pos: number): Omit<Block, 'runs'> {
  const result: Omit<Block, 'runs'> = { kind: 'paragraph' }
  if (node.type.name === 'heading') {
    result.kind = 'heading'
    const level = Number(node.attrs.level)
    result.level = Number.isInteger(level) && level >= 1 && level <= 6 ? level : 1
  } else if (node.type.name === 'codeBlock') result.kind = 'code'
  const resolved = editor.state.doc.resolve(pos)
  let listMarker: string | undefined
  for (let depth = 1; depth <= resolved.depth; depth++) {
    const ancestor = resolved.node(depth)
    const start = resolved.before(depth)
    if (ancestor.type.name === 'blockquote') result.quote = true
    if (ancestor.type.name === 'bulletList' || ancestor.type.name === 'taskList') listMarker = '•'
    if (ancestor.type.name === 'orderedList') {
      const first = Number(ancestor.attrs.start)
      listMarker = `${(Number.isSafeInteger(first) && first > 0 ? first : 1) + resolved.index(depth)}.`
    }
    if ((ancestor.type.name === 'listItem' || ancestor.type.name === 'taskItem') && resolved.index(depth) === 0) result.marker = listMarker
    if (ancestor.type.name === 'table') {
      result.table = start
      delete result.row
      delete result.cell
    } else if (ancestor.type.name === 'tableRow') result.row = start
    else if (ancestor.type.name === 'tableCell' || ancestor.type.name === 'tableHeader') result.cell = start
  }
  return result
}

function renderBlock(block: Block, key: number): ReactNode {
  const classes = ['markdown-quote-block', `markdown-quote-${block.kind ?? 'paragraph'}`]
  if (block.quote) classes.push('markdown-quote-blockquote')
  if (block.marker) classes.push('markdown-quote-list-item')
  return <div key={key} className={classes.join(' ')} data-level={block.level} data-marker={block.marker}>
    {block.runs.map((run, index) => run.math
      ? <span key={index} className="markdown-quote-math" dangerouslySetInnerHTML={{ __html: katex.renderToString(run.math.latex, { displayMode: run.math.block, throwOnError: false, trust: false }) }} />
      : <span key={index} className={run.withheld ? 'markdown-quote-withheld' : undefined} style={run.style}>{run.text}</span>)}
  </div>
}

function renderBlocks(blocks: Block[]): ReactNode[] {
  const result: ReactNode[] = []
  let index = 0
  while (index < blocks.length) {
    const block = blocks[index]!
    if (block.table === undefined || block.row === undefined || block.cell === undefined) {
      result.push(renderBlock(block, index++))
      continue
    }
    const table = block.table
    const rows: { key: number; cells: { key: number; blocks: { block: Block; key: number }[] }[] }[] = []
    while (index < blocks.length && blocks[index]!.table === table && blocks[index]!.row !== undefined && blocks[index]!.cell !== undefined) {
      const current = blocks[index]!
      let row = rows[rows.length - 1]
      if (!row || row.key !== current.row) rows.push(row = { key: current.row!, cells: [] })
      let cell = row.cells[row.cells.length - 1]
      if (!cell || cell.key !== current.cell) row.cells.push(cell = { key: current.cell!, blocks: [] })
      cell.blocks.push({ block: current, key: index++ })
    }
    result.push(<table key={`table-${table}`} className="markdown-quote-table"><tbody>
      {rows.map((row) => <tr key={row.key}>{row.cells.map((cell) => <td key={cell.key}>
        {cell.blocks.map(({ block: item, key }) => renderBlock(item, key))}
      </td>)}</tr>)}
    </tbody></table>)
  }
  return result
}

export function markdownSourceSelectionPreview(projected: string): ReactNode {
  const text = prepareAgentSelectionQuote({ label: '选区', excerpt: projected }).excerpt ?? ''
  return <pre className="markdown-source-selection-preview"><code>{text}</code></pre>
}

export function markdownVisualSelectionPreview(editor: Editor, from: number, to: number, projected: string): ReactNode {
  const serializers = getTextSerializersFromSchema(editor.schema)
  const range = { from, to }
  const blocks: Block[] = []
  const pictures: Picture[] = []
  let current: Block | undefined
  let firstBlock = true
  let offset = 0
  editor.state.doc.nodesBetween(from, to, (node, pos, parent, index) => {
    const mark = node.marks.find((item) => item.type.name === 'redaction')
    const hidden = node.attrs.redact
    const picture = !mark && !hidden ? projectedMarkdownPicture(node) : null
    const math = !mark && !hidden ? projectedMarkdownMath(node) : null
    const serializer = serializers[node.type.name]
    let value = ''
    let skipChildren = false
    if (mark || hidden) {
      const label = mark?.attrs.label ?? hidden
      value = placeholderSource(typeof label === 'string' ? label : 'private')
      skipChildren = true
    } else if (picture !== null) {
      value = picture
      skipChildren = true
    } else if (math !== null) {
      value = math
      skipChildren = true
    } else if (node.type.name === 'hardBreak') {
      value = '\n'
      skipChildren = true
    } else if (serializer && parent) {
      value = serializer({ node, pos, parent, index, range })
      skipChildren = true
    } else if (node.isText) {
      value = node.text?.slice(Math.max(from, pos) - pos, to - pos) ?? ''
    }
    if (node.isBlock && (node.isTextblock || (node.isLeaf && value))) {
      if (!firstBlock) offset++
      firstBlock = false
      current = { ...blockInfo(editor, node, pos), runs: [] }
      blocks.push(current)
    }
    if (picture !== null) {
      const src = node.attrs.src
      pictures.push({ offset, length: value.length, ...(typeof src === 'string' && /^data:image\/(?:png|jpeg|gif|webp);base64,[a-z0-9+/=\r\n]+$/i.test(src) ? { dataUrl: src } : {}) })
    }
    if (value) {
      if (!current) { current = { runs: [] }; blocks.push(current) }
      current.runs.push({ text: value, ...(mark || hidden ? { withheld: true } : { style: runStyle(node.marks) }), ...(math !== null ? { math: { latex: String(node.attrs.latex ?? ''), block: node.type.name === 'blockMath' } } : {}) })
      offset += value.length
    }
    if (skipChildren) return false
  })
  const normalized = projected.replaceAll('\0', '\uFFFD')
  const prepared = prepareAgentSelectionQuote({ label: '选区', excerpt: projected }).excerpt ?? ''
  let prefix = ''
  let count = 0
  for (const character of normalized) {
    if (count === AGENT_SELECTION_QUOTE_MAX_CHARACTERS) break
    prefix += character
    count++
  }
  const truncated = normalized.length > prefix.length
  const computed = blocks.map((block) => block.runs.map((run) => run.text).join('')).join('\n')
  if (computed !== projected) return <div className="markdown-selection-preview">{prepared}</div>
  let remaining = prefix.length
  const visible: Block[] = []
  for (const [index, block] of blocks.entries()) {
    if (index > 0) {
      if (remaining <= 0) break
      remaining--
    }
    const runs: Run[] = []
    for (const run of block.runs) {
      if (remaining <= 0) break
      const text = run.text.replaceAll('\0', '\uFFFD').slice(0, remaining)
      remaining -= text.length
      runs.push({ ...run, text, ...(text.length < run.text.length ? { math: undefined } : {}) })
    }
    visible.push({ ...block, runs })
    if (remaining <= 0) break
  }
  const notice = prepared.slice(prefix.length)
  if (notice) visible.push({ runs: [{ text: notice.replace(/^\n/, '') }] })
  const visiblePictures = pictures.filter((picture) => !truncated || picture.offset + picture.length <= prefix.length).slice(0, 4)
  return <div className="markdown-selection-preview">
    {renderBlocks(visible)}
    {visiblePictures.map((picture, index) => <figure className="markdown-quote-picture" key={index}>
      {picture.dataUrl ? <img src={picture.dataUrl} alt="所选图片" /> : <div className="markdown-quote-picture-missing">图片预览不可用</div>}
      <figcaption>图片本身未发送，文字引用包含图片标识及可用替代文字</figcaption>
    </figure>)}
  </div>
}
