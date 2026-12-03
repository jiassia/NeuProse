import {
  redactTextBetween as redactRangeTextBetween,
  withheldNodeSize,
  type WithheldMark,
  type WithheldNode,
} from '@neuprose/agent-core/redact-range'
import { REDACT_MARK, placeholderSource } from './redact'

export type RedactableNode = WithheldNode
export type RedactableMark = WithheldMark

function markName(mark: RedactableMark | undefined): string {
  const type = mark?.type
  if (typeof type === 'string') return type
  return type?.name ?? ''
}

function nameOf(node: RedactableNode): string {
  const type = node.type
  if (typeof type === 'string') return type
  return type?.name ?? ''
}

function redactionMarkOf(node: RedactableNode): RedactableMark | undefined {
  return node.marks?.find((m) => markName(m) === REDACT_MARK)
}

function isWithheld(node: RedactableNode): boolean {
  return redactionMarkOf(node) !== undefined ||
    (nameOf(node) === 'docProtected' && typeof node.attrs?.redact === 'string' && node.attrs.redact !== '')
}

function labelOf(node: RedactableNode): string {
  const label = redactionMarkOf(node)?.attrs?.label ?? node.attrs?.redact
  return typeof label === 'string' ? label : 'private'
}

function isPicture(node: RedactableNode): boolean {
  const name = nameOf(node)
  return name === 'docInlineImage' || name === 'image'
}

const ATOM_TYPES = new Set([
  'hardBreak',
  'docNoteRef',
  'docXeMark',
  'docRuby',
  'docInlineImage',
  'docInlineMath',
  'docCellBoxes',
  'docNestedTable',
  'docProtected',
])

export function projectedNodeText(node: RedactableNode): string {
  if (isWithheld(node)) return placeholderSource(labelOf(node))
  return typeof node.text === 'string' ? node.text : ''
}

export function modelTextOf(node: RedactableNode, limit?: { maxChars: number }): string {
  return modelTextWalk(node, limit ? { chars: limit.maxChars } : null)
}

interface TextBudget {
  chars: number
}

function modelTextWalk(node: RedactableNode, budget: TextBudget | null): string {
  if (budget !== null && budget.chars <= 0) return ''
  if (isWithheld(node)) return placeholderSource(labelOf(node))
  if (typeof node.text === 'string') {
    if (budget !== null) budget.chars -= node.text.length
    return node.text
  }
  const children = node.content
  if (!Array.isArray(children)) return ''
  let out = ''
  for (const child of children) {
    out += modelTextWalk(child, budget)

    if (Array.isArray(child.content) && child !== children[children.length - 1]) out += '\n'
    if (budget !== null && budget.chars <= 0) break
  }
  return out
}

export function redactTextBetween(
  node: RedactableNode,
  from: number,
  to: number,
  blockSeparator = '\n',
): string {
  const options = {
    markName: REDACT_MARK,
    marker: placeholderSource,
    blockSeparator,

    isLeaf: (n: RedactableNode) => ATOM_TYPES.has(nameOf(n) ?? ''),
  }
  const blocks = node.content ?? []
  if (!blocks.some((block) => nameOf(block) === 'docProtected' && isWithheld(block)))
    return redactRangeTextBetween(node, from, to, options)
  if (to <= from) return ''
  let position = 0
  let text = ''
  for (const block of blocks) {
    const size = withheldNodeSize(block, options.isLeaf)
    if (position > from && position < to) text += blockSeparator
    if (position < to && position + size > from) {
      text += nameOf(block) === 'docProtected' && isWithheld(block)
        ? placeholderSource(labelOf(block))
        : redactRangeTextBetween({ type: 'doc', content: [block] }, Math.max(0, from - position), Math.min(size, to - position), options)
    }
    position += size
  }
  return text
}

export function redactNode<T extends RedactableNode>(node: T): T {
  if (isWithheld(node)) {
    if (nameOf(node) === 'docProtected') {
      return { type: 'docParagraph', content: [{ type: 'text', text: placeholderSource(labelOf(node)) }] } as unknown as T
    }
    if (isPicture(node)) {

      return { type: 'docInlineImage', attrs: { redact: labelOf(node) } } as unknown as T
    }
    return { type: 'text', text: placeholderSource(labelOf(node)) } as unknown as T
  }
  if (Array.isArray(node.content)) {
    return { ...node, content: node.content.map((c) => redactNode(c)) }
  }
  return node
}

export function redactLabelsOf(node: RedactableNode): string[] {
  const out: string[] = []
  const visit = (n: RedactableNode) => {
    if (isWithheld(n)) out.push(labelOf(n))
    if (Array.isArray(n.content)) n.content.forEach(visit)
  }
  visit(node)
  return out
}

export function redactionCount(node: RedactableNode): number {
  let n = 0
  const visit = (x: RedactableNode) => {
    if (isWithheld(x)) n++
    if (Array.isArray(x.content)) x.content.forEach(visit)
  }
  visit(node)
  return n
}
