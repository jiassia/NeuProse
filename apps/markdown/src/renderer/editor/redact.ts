import {
  placeholderInstruction as buildInstruction,
  placeholderSource,
  type PlaceholderSpec,
} from '@neuprose/agent-core/redact-core'

import {
  redactTextBetween as sharedRedactTextBetween,
  type WithheldNode,
} from '@neuprose/agent-core/redact-range'
import { mathSource } from './math-source'
import { isHtmlCommentJson } from './htmlComment'

export const REDACT_MARK = 'redaction'

const MARKDOWN_SPEC: PlaceholderSpec = {
  subject: 'document',
  opening:
    'Each one stands in for text the reader has deliberately withheld from you; you cannot see what is inside and that is the point.',
  boundary: 'a line break',
  middle: [
    'Write the prose around them as if each stood for the words it replaces, so "call {{client phone}}" reads as a natural instruction to phone someone.',
    'If a request needs what a placeholder hides, write around it rather than guessing.',
  ],
}

export function placeholderInstruction(labels: readonly string[]): string {
  return buildInstruction(labels, MARKDOWN_SPEC)
}

export function redactJson<T>(json: T): T {
  return walk(json, false) as T
}

function walk(node: unknown, insideMarked: boolean): unknown {
  if (Array.isArray(node)) {
    return node.filter((child) => !isHtmlCommentJson(child)).map((child) => walk(child, insideMarked))
  }
  if (!node || typeof node !== 'object') return node
  const obj = node as Record<string, unknown>

  const marks = obj.marks as Array<{ type?: string; attrs?: Record<string, unknown> }> | undefined
  const marked = marks?.some((m) => m?.type === REDACT_MARK)
  if (insideMarked) {

    if (typeof obj.text === 'string') return { ...obj, text: '' }
  }
  if (marked && typeof obj.text === 'string') {
    const label = String(marks?.find((m) => m?.type === REDACT_MARK)?.attrs?.label ?? 'private')
    return { ...obj, text: placeholderSource(label), marks: withoutRedact(marks) }
  }
  const out: Record<string, unknown> = {}
  for (const [key, value] of Object.entries(obj)) {
    out[key] = key === 'content' ? walk(value, insideMarked) : value
  }
  return out
}

function withoutRedact(marks: Array<{ type?: string }> | undefined) {
  if (!marks) return undefined
  const kept = marks.filter((m) => m?.type !== REDACT_MARK)
  return kept.length ? kept : undefined
}

export function redactLabels(node: unknown): string[] {
  const out: string[] = []
  const visit = (n: unknown) => {
    if (Array.isArray(n)) {
      n.forEach(visit)
      return
    }
    if (!n || typeof n !== 'object') return
    const obj = n as Record<string, unknown>
    const marks = obj.marks as Array<{ type?: string; attrs?: Record<string, unknown> }> | undefined
    const hit = marks?.find((m) => m?.type === REDACT_MARK)
    if (hit) out.push(String(hit.attrs?.label ?? 'private'))
    if (Array.isArray(obj.content)) obj.content.forEach(visit)
  }
  visit(node)
  return out
}

export function modelTextOf(node: ProseNode): string {

  if (isWithheld(node)) return redactionLabelOf(node) ?? ''
  if (node.attrs?.redact) return placeholderSource(typeof node.attrs.redact === 'string' ? node.attrs.redact : 'private')
  const type = typeof node.type === 'string' ? node.type : node.type?.name
  const math = mathSource(type, node.attrs ?? {})
  if (math !== null) return math
  if (isLeafText(node)) return String(node.text ?? '')
  const children = node.content
  if (!Array.isArray(children)) return ''
  let out = ''
  for (const child of children as ProseNode[]) {
    out += modelTextOf(child)

    if (isBlock(child) && child !== children[children.length - 1]) out += '\n'
  }
  return out
}

export function redactTextBetween(node: ProseNode, from: number, to: number): string {
  return sharedRedactTextBetween(node as unknown as WithheldNode, from, to, {
    markName: REDACT_MARK,
    marker: placeholderSource,
  })
}

export function redactionLabelOf(node: ProseNode): string | null {
  if (!isWithheld(node)) return null
  const mark = (node.marks ?? []).find((m) => markName(m) === REDACT_MARK)
  const label =
    mark && 'attrs' in mark ? (mark.attrs as { label?: unknown } | undefined)?.label : undefined
  return placeholderSource(typeof label === 'string' ? label : 'private')
}

export function redactLabelsOf(node: ProseNode): string[] {
  const out: string[] = []
  const visit = (n: ProseNode) => {
    if (isWithheld(n)) {
      const mark = (n.marks ?? []).find((m) => markName(m) === REDACT_MARK)
      const label =
        mark && 'attrs' in mark ? (mark.attrs as { label?: unknown } | undefined)?.label : undefined
      out.push(typeof label === 'string' && label.trim() !== '' ? label : 'private')
    }
    const children = n.content
    if (Array.isArray(children)) (children as ProseNode[]).forEach(visit)
  }
  visit(node)
  return out
}

interface ProseMark {
  type?: string | { name?: string }
  attrs?: Record<string, unknown>
}
export interface ProseNode {
  type?: string | { name: string }
  attrs?: Record<string, unknown>
  text?: string
  marks?: ProseMark[]
  content?: ProseNode[]
}

function markName(mark: ProseMark | undefined): string | undefined {
  const type = mark?.type
  if (typeof type === 'string') return type
  return type?.name
}

function isWithheld(node: ProseNode): boolean {
  return Boolean(node.marks?.some((m) => markName(m) === REDACT_MARK))
}
function isLeafText(node: ProseNode): boolean {
  return typeof node.text === 'string'
}
function isBlock(node: ProseNode): boolean {
  return Array.isArray(node.content)
}

export {
  MAX_LABEL_LENGTH,
  checkPlaceholders,
  collectPlaceholders,
  isWholePlaceholder,
  placeholderSource,
  readPlaceholderLabel,
  sanitizeLabel,
  type PlaceholderIssue,
} from '@neuprose/agent-core/redact-core'
