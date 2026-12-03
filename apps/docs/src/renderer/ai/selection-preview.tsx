import { getTextSerializersFromSchema, type Editor } from '@tiptap/core'
import type { Mark, Node } from '@tiptap/pm/model'
import type { CSSProperties, ReactNode } from 'react'
import {
  AGENT_SELECTION_QUOTE_MAX_CHARACTERS,
  prepareAgentSelectionQuote,
} from '../../../../../packages/agent-runtime/src/ui-contracts'
import { placeholderSource } from './redact'
import { projectedWordPicture } from './selection-quote'
import type { Block as DocBlock } from '@neuprose/docx-engine'
import './selection-preview.css'

interface Run { text: string; style?: CSSProperties; withheld?: boolean }
interface Block {
  runs: Run[]
  style?: CSSProperties
  heading?: boolean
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
    if (mark.type.name === 'underline') style.textDecorationLine = 'underline'
    if (mark.type.name === 'strike') style.textDecorationLine = style.textDecorationLine ? 'underline line-through' : 'line-through'
    if (mark.type.name !== 'docTextStyle') continue
    const { color, sizeHalfPoints, font, vertAlign } = mark.attrs
    if (typeof color === 'string' && /^[0-9a-f]{6}$/i.test(color)) style.color = `#${color}`
    if (typeof sizeHalfPoints === 'number' && Number.isFinite(sizeHalfPoints) && sizeHalfPoints > 0) {
      style.fontSize = `${Math.min(1000, sizeHalfPoints / 2)}pt`
    }
    if (typeof font === 'string' && /^[\p{L}\p{N} ._-]{1,80}$/u.test(font)) style.fontFamily = `"${font}", serif`
    if (vertAlign === 'superscript') style.verticalAlign = 'super'
    if (vertAlign === 'subscript') style.verticalAlign = 'sub'
  }
  return style
}

function blockInfo(editor: Editor, node: Node, pos: number): Omit<Block, 'runs'> {
  const result: Omit<Block, 'runs'> = {}
  const align = node.attrs.align
  if (align === 'left' || align === 'center' || align === 'right' || align === 'justify') result.style = { textAlign: align }
  result.heading = node.type.name === 'docHeading'
  const resolved = editor.state.doc.resolve(pos)
  for (let depth = 1; depth <= resolved.depth; depth++) {
    const ancestor = resolved.node(depth).type.name
    const start = resolved.before(depth)
    if (ancestor === 'docTable' || ancestor === 'docNestedTable') {
      result.table = start
      delete result.row
      delete result.cell
    } else if (ancestor === 'docTableRow') result.row = start
    else if (ancestor === 'docTableCell' || ancestor === 'docTableHeader') result.cell = start
  }
  return result
}

function pictureSource(node: Node): string | undefined {
  const source = node.type.name === 'docInlineImage' ? node.attrs.dataUrl : node.attrs.imageDataUrl
  return typeof source === 'string' && /^data:image\/(?:png|jpeg|gif|webp);base64,[a-z0-9+/=\r\n]+$/i.test(source)
    ? source
    : undefined
}

function renderBlock(block: Block, key: number): ReactNode {
  return <div key={key} className={block.heading ? 'word-quote-heading' : 'word-quote-paragraph'} style={block.style}>
    {block.runs.map((run, index) => <span key={index} className={run.withheld ? 'word-quote-withheld' : undefined} style={run.style}>{run.text}</span>)}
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
    result.push(<table key={`table-${table}`} className="word-quote-table"><tbody>
      {rows.map((row) => <tr key={row.key}>{row.cells.map((cell) => <td key={cell.key}>
        {cell.blocks.map(({ block: item, key }) => renderBlock(item, key))}
      </td>)}</tr>)}
    </tbody></table>)
  }
  return result
}

export function wordSelectionPreview(editor: Editor, from: number, to: number, projected: string, originals: readonly DocBlock[] = []): ReactNode {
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
    const picture = !mark && !hidden ? projectedWordPicture(node, originals) : null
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
    if (picture !== null) pictures.push({ offset, length: value.length, dataUrl: pictureSource(node) })
    if (value) {
      if (!current) { current = { runs: [] }; blocks.push(current) }
      current.runs.push({ text: value, ...(mark || hidden ? { withheld: true } : { style: runStyle(node.marks) }) })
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
  if (computed !== projected) return <div className="word-selection-preview">{prepared}</div>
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
      runs.push({ ...run, text })
    }
    visible.push({ ...block, runs })
    if (remaining <= 0) break
  }
  const notice = prepared.slice(prefix.length)
  if (notice) visible.push({ runs: [{ text: notice.replace(/^\n/, '') }] })
  const visiblePictures = pictures.filter((picture) => !truncated || picture.offset + picture.length <= prefix.length).slice(0, 4)
  return <div className="word-selection-preview">
    {renderBlocks(visible)}
    {visiblePictures.map((picture, index) => <figure className="word-quote-picture" key={index}>
      {picture.dataUrl ? <img src={picture.dataUrl} alt="所选图片" /> : <div className="word-quote-picture-missing">图片预览不可用</div>}
      <figcaption>图片本身未发送，文字引用包含图片标识及可用替代文字</figcaption>
    </figure>)}
  </div>
}
