import type { RenderNode } from '@neuprose/pptx-render'
import { placeholderSource } from './redact'
import { runTextForModel } from './redact-view'
import { populateEditorDom } from '../TextEditOverlay'
import { chartSelectionDescription, pictureSelectionDescription } from './selection-media'
import { selectedGroupHeading, selectedPlaceholderText, selectedShapeText, selectedTableText, withheldSelectionText } from '../../shared/selection-object'

export const selectionLabel = (slideIndex: number, count: number): string =>
  `第 ${slideIndex + 1} 页 · 选中 ${count} 个对象`

export function slideSelectionQuoteKind(options: {
  hasTextSelection: boolean
  hasValidSelectedText: boolean
  editing: boolean
  editorChanged: boolean
}): 'text' | 'object' | null {
  if (options.hasTextSelection) return options.hasValidSelectedText ? 'text' : null
  return options.editing && options.editorChanged ? null : 'object'
}

export function selectionOffsets(selection: Selection, root: HTMLElement): { start: number; end: number } | null {
  if (!selection.rangeCount || selection.isCollapsed) return null
  const range = selection.getRangeAt(0)
  if (!root.contains(range.startContainer) || !root.contains(range.endContainer)) return null
  const before = root.ownerDocument.createRange()
  before.selectNodeContents(root)
  before.setEnd(range.startContainer, range.startOffset)
  const through = root.ownerDocument.createRange()
  through.selectNodeContents(root)
  through.setEnd(range.endContainer, range.endOffset)
  return { start: before.toString().length, end: through.toString().length }
}

export function findSelectionNode(nodes: readonly RenderNode[], id: string, hidden?: string): { node: RenderNode; hidden?: string | undefined } | null {
  for (const node of nodes) {
    const mark = hidden ?? node.redact
    if (node.sourceId === id) return { node, hidden: mark }
    if (node.type === 'group') {
      const match = findSelectionNode(node.children, id, mark)
      if (match) return match
    }
  }
  return null
}

export function nodeSelectionText(node: RenderNode, hidden?: string): string {
  const mark = hidden ?? node.redact
  if (mark) return withheldSelectionText(mark)
  if (node.type === 'group') {
    const heading = selectedGroupHeading(node.selectionSourceKind === 'smartart')
    return [heading, ...node.children.map((child) => nodeSelectionText(child))].join('\n')
  }
  const textOf = (body: { lines: Array<{ runs: Parameters<typeof runTextForModel>[0][]; paraStart?: boolean }> } | undefined): string => {
    let previousMark: string | undefined
    return (body?.lines ?? []).map((line, index) => {
      if (index && line.paraStart !== false) previousMark = undefined
      return [...line.runs]
        .filter((run) => !run.isBullet)
        .sort((a, b) => (a.logicalOrder ?? Number.MAX_SAFE_INTEGER) - (b.logicalOrder ?? Number.MAX_SAFE_INTEGER))
        .map((run) => {
          const duplicate = !!run.redact && run.redact === previousMark
          previousMark = run.redact
          return duplicate ? '' : runTextForModel(run)
        }).join('')
    }).join('\n')
  }
  if (node.type === 'shape' || node.type === 'text')
    return selectedShapeText(node.type, node.presetGeometry, textOf(node.text).trim())
  if (node.type === 'table') {
    const rows = new Map<number, string[]>()
    for (const cell of node.cells) {
      const key = cell.row ?? cell.y
      const row = rows.get(key) ?? []
      row.push(textOf(cell.text))
      rows.set(key, row)
    }
    const content = [...rows.entries()].sort((a, b) => a[0] - b[0]).map(([, row]) => row.join('\t')).join('\n').trim()
    return selectedTableText(content)
  }
  if (node.type === 'picture') return pictureSelectionDescription(node.media ?? 'picture', node.name, node.descr)
  if (node.type === 'chart') return chartSelectionDescription(node.styleInfo?.title, node.styleInfo?.catAxisTitle, node.styleInfo?.valAxisTitle)
  if (node.type === 'placeholder-chip') return selectedPlaceholderText(node.kind)
  return '幻灯片对象'
}

export function selectionRedactionFingerprint(node: RenderNode, hidden?: string): string {
  const marks: unknown[] = [hidden ?? node.redact ?? null]
  const collect = (item: RenderNode): void => {
    marks.push(item.redact ?? null)
    if (item.type === 'shape' || item.type === 'text')
      marks.push(item.text?.lines.map((line) => line.runs.map((run) => run.redact ?? null)))
    else if (item.type === 'table')
      marks.push(item.cells.map((cell) => cell.text?.lines.map((line) => line.runs.map((run) => run.redact ?? null))))
    else if (item.type === 'group') item.children.forEach(collect)
  }
  collect(node)
  return JSON.stringify(marks)
}

function rangeTextForModel(range: Range, root: HTMLElement, hidden?: string): string | null {
  if (range.collapsed) return null
  if (!root.contains(range.startContainer) || !root.contains(range.endContainer)) return null
  if (hidden) return placeholderSource(hidden)
  const walker = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT)
  const parts: string[] = []
  let priorMark: string | undefined
  let priorBlock: Node | null = null
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    const text = n as Text
    if (!range.intersectsNode(text)) continue
    const start = text === range.startContainer ? range.startOffset : 0
    const end = text === range.endContainer ? range.endOffset : text.length
    if (end <= start) continue
    let block: Node = text
    while (block.parentNode && block.parentNode !== root) block = block.parentNode
    if (priorBlock && block !== priorBlock &&
      ((priorBlock instanceof HTMLElement && /^(DIV|P)$/.test(priorBlock.tagName)) ||
        (block instanceof HTMLElement && /^(DIV|P)$/.test(block.tagName)))) {
      parts.push('\n')
      priorMark = undefined
    }
    priorBlock = block
    const mark = text.parentElement?.closest<HTMLElement>('[data-redact]')?.dataset.redact
    if (mark) {
      if (mark !== priorMark) parts.push(placeholderSource(mark))
    } else parts.push(text.data.slice(start, end))
    priorMark = mark
  }
  return parts.join('') || null
}

export function selectedTextForModel(selection: Selection, root: HTMLElement, hidden?: string): string | null {
  if (!selection.rangeCount || selection.isCollapsed) return null
  return rangeTextForModel(selection.getRangeAt(0), root, hidden)
}

export function remapSelectedText(
  node: RenderNode,
  start: number,
  end: number,
  hidden?: string,
  cell?: { row: number; col: number },
): { raw: string; excerpt: string } | null {
  const body = node.type === 'shape' || node.type === 'text'
    ? node.text
    : node.type === 'table' && cell
      ? node.cells.find((item) => item.row === cell.row && item.col === cell.col)?.text
      : undefined
  if (!body || start < 0 || end <= start) return null
  const root = document.createElement('div')
  populateEditorDom(root, body.lines, 0, undefined, !!body.vert)
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
  let offset = 0
  let first: { node: Text; offset: number } | undefined
  let last: { node: Text; offset: number } | undefined
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    const text = n as Text
    const next = offset + text.length
    if (!first && start >= offset && start < next) first = { node: text, offset: start - offset }
    if (end > offset && end <= next) { last = { node: text, offset: end - offset }; break }
    offset = next
  }
  if (!first || !last) return null
  const range = document.createRange()
  range.setStart(first.node, first.offset)
  range.setEnd(last.node, last.offset)
  const excerpt = rangeTextForModel(range, root, hidden ?? node.redact)
  return excerpt === null ? null : { raw: range.toString(), excerpt }
}
