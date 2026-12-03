import type { RenderNode } from '@neuprose/pptx-render'
import { AGENT_SELECTION_QUOTE_MAX_CHARACTERS, prepareAgentSelectionQuote } from '../../../../../packages/agent-runtime/src/ui-contracts'

export function prepareSlidePreviewExcerpt(excerpt: string): { excerpt: string; content: string; notice: string; truncated: boolean } {
  const normalized = excerpt.replaceAll('\0', '\uFFFD')
  const prepared = prepareAgentSelectionQuote({ label: '选区', excerpt }).excerpt ?? ''
  const truncated = prepared !== normalized
  const content = truncated ? Array.from(normalized).slice(0, AGENT_SELECTION_QUOTE_MAX_CHARACTERS).join('') : normalized
  return { excerpt: prepared, content, notice: prepared.slice(content.length), truncated }
}

export function nodeHasPreviewRedaction(node: RenderNode): boolean {
  if (node.redact) return true
  if (node.type === 'group') return node.children.some(nodeHasPreviewRedaction)
  const hasMarks = (body: { lines: Array<{ runs: Array<{ redact?: string }> }> } | undefined) =>
    !!body?.lines.some((line) => line.runs.some((run) => !!run.redact))
  if (node.type === 'shape' || node.type === 'text') return hasMarks(node.text)
  if (node.type === 'table') return node.cells.some((cell) => hasMarks(cell.text))
  return false
}

export function selectedPreviewNodes(nodes: readonly RenderNode[], ids: readonly string[]): RenderNode[] | null {
  const wanted = new Set(ids)
  const found = new Set<string>()
  let unsafe = false
  const pick = (node: RenderNode, hidden: boolean): RenderNode | undefined => {
    const concealed = hidden || !!node.redact
    if (wanted.has(node.sourceId)) {
      found.add(node.sourceId)
      if (concealed || nodeHasPreviewRedaction(node)) unsafe = true
      return node
    }
    if (node.type !== 'group') return undefined
    const children = node.children.map((child) => pick(child, concealed)).filter((child): child is RenderNode => !!child)
    return children.length ? { ...node, children } : undefined
  }
  const result = nodes.map((node) => pick(node, false)).filter((node): node is RenderNode => !!node)
  return !wanted.size || unsafe || found.size !== wanted.size ? null : result
}

export interface SlideTextPreviewRun {
  text: string
  fontFamily: string
  fontSize: string
  fontWeight: string
  fontStyle: string
  color: string
  textDecoration: string
}
export interface SlideTextPreviewData {
  runs: SlideTextPreviewRun[]
  notice: string
}

export function captureSlideTextPreview(selection: Selection, root: HTMLElement, expectedExcerpt?: string): SlideTextPreviewData | null {
  if (!selection.rangeCount || selection.isCollapsed || root.closest('[data-redact]') || root.querySelector('[data-redact]')) return null
  const range = selection.getRangeAt(0)
  if (!root.contains(range.startContainer) || !root.contains(range.endContainer)) return null
  const walker = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT)
  const runs: SlideTextPreviewRun[] = []
  let previousBlock: Node | null = null
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const text = node as Text
    if (!range.intersectsNode(text)) continue
    const start = text === range.startContainer ? range.startOffset : 0
    const end = text === range.endContainer ? range.endOffset : text.length
    if (end <= start || !text.parentElement) continue
    let block: Node = text
    while (block.parentNode && block.parentNode !== root) block = block.parentNode
    if (previousBlock && block !== previousBlock &&
      ((previousBlock instanceof HTMLElement && /^(DIV|P)$/.test(previousBlock.tagName)) ||
       (block instanceof HTMLElement && /^(DIV|P)$/.test(block.tagName)))) {
      const first = runs.at(-1)
      if (first) runs.push({ ...first, text: '\n' })
    }
    const style = getComputedStyle(text.parentElement)
    runs.push({
      text: text.data.slice(start, end), fontFamily: style.fontFamily, fontSize: style.fontSize,
      fontWeight: style.fontWeight, fontStyle: style.fontStyle, color: style.color,
      textDecoration: style.textDecoration,
    })
    previousBlock = block
  }
  if (!runs.length) return null
  const source = runs.map((run) => run.text).join('').replaceAll('\0', '\uFFFD')
  if (expectedExcerpt !== undefined && source !== expectedExcerpt.replaceAll('\0', '\uFFFD')) return null
  const prepared = prepareSlidePreviewExcerpt(expectedExcerpt ?? source)
  const normalizedRuns = runs.map((run) => ({ ...run, text: run.text.replaceAll('\0', '\uFFFD') }))
  const clipped: SlideTextPreviewRun[] = []
  let runIndex = 0
  let offset = 0
  for (const character of prepared.content) {
    while (runIndex < normalizedRuns.length && offset >= normalizedRuns[runIndex]!.text.length) {
      runIndex++
      offset = 0
    }
    const style = normalizedRuns[runIndex]
    if (!style) return null
    const last = clipped.at(-1)
    if (last && last.fontFamily === style.fontFamily && last.fontSize === style.fontSize &&
        last.fontWeight === style.fontWeight && last.fontStyle === style.fontStyle &&
        last.color === style.color && last.textDecoration === style.textDecoration) last.text += character
    else clipped.push({ ...style, text: character })
    let count = character.length
    while (count > 0) {
      const available = normalizedRuns[runIndex]!.text.length - offset
      const consumed = Math.min(available, count)
      offset += consumed
      count -= consumed
      if (count > 0) { runIndex++; offset = 0 }
    }
  }
  return { runs: clipped, notice: prepared.notice }
}
