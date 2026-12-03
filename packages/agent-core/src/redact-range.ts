export interface WithheldMark {

  type?: string | { name?: string }
  attrs?: Record<string, unknown>
}

export interface WithheldNode {
  type?: string | { name?: string }
  text?: string

  attrs?: Record<string, unknown>
  marks?: readonly WithheldMark[]
  content?: readonly WithheldNode[]
}

export interface RedactRangeOptions {

  markName: string

  marker: (label: string) => string

  blockSeparator?: string

  leafText?: string

  isLeaf?: (node: WithheldNode) => boolean
}

const DEFAULT_BLOCK_SEPARATOR = '\n'
const DEFAULT_LEAF_TEXT = ' '

function nameOf(value: string | { name?: string } | undefined): string | undefined {
  return typeof value === 'string' ? value : value?.name
}

function markNameOf(mark: WithheldMark, wanted: string): boolean {
  return nameOf(mark.type) === wanted
}

function labelOf(node: WithheldNode, wanted: string): string {
  const mark = (node.marks ?? []).find((m: WithheldMark) => markNameOf(m, wanted))
  const label = mark?.attrs?.label
  return typeof label === 'string' ? label : 'private'
}

export function withheldNodeSize(node: WithheldNode, isLeaf: (n: WithheldNode) => boolean): number {
  if (typeof node.text === 'string') return node.text.length
  if (isLeaf(node)) return 1

  return (
    2 +
    (Array.isArray(node.content)
      ? node.content.reduce((sum, child) => sum + withheldNodeSize(child, isLeaf), 0)
      : 0)
  )
}

export function redactTextBetween(
  node: WithheldNode,
  from: number,
  to: number,
  options: RedactRangeOptions,
): string {
  const {
    markName,
    marker,
    blockSeparator = DEFAULT_BLOCK_SEPARATOR,
    leafText = DEFAULT_LEAF_TEXT,
    isLeaf = () => false,
  } = options
  if (to <= from) return ''
  const blocks = node.content
  if (!Array.isArray(blocks)) return ''

  const resolved: Required<RedactRangeOptions> = {
    markName,
    marker,
    blockSeparator,
    leafText,
    isLeaf,
  }
  const size = (n: WithheldNode) => withheldNodeSize(n, resolved.isLeaf)
  const out: string[] = []

  let blockPos = 0
  blocks.forEach((block) => {

    if (blockPos > from && blockPos < to) out.push(blockSeparator)

    if (blockPos + 1 < to) walkInline(block, blockPos + 1, from, to, out, resolved, size)
    blockPos += size(block)
  })
  return out.join('')
}

function walkInline(
  block: WithheldNode,
  contentStart: number,
  from: number,
  to: number,
  out: string[],
  options: Required<RedactRangeOptions>,
  size: (n: WithheldNode) => number,
): void {
  const { markName, marker, leafText, isLeaf } = options

  const selfStart = contentStart - 1
  if ((block.marks ?? []).some((m: WithheldMark) => markNameOf(m, markName))) {

    if (selfStart < to && selfStart + size(block) > from) out.push(marker(labelOf(block, markName)))
    return
  }
  const children = block.content
  if (!Array.isArray(children)) {
    if (typeof block.text === 'string' && contentStart < to) {
      out.push(
        block.text.slice(
          Math.max(0, from - contentStart),
          Math.min(block.text.length, to - contentStart),
        ),
      )
    }
    return
  }

  let pos = contentStart
  for (const child of children) {
    const start = pos
    if ((child.marks ?? []).some((m: WithheldMark) => markNameOf(m, markName))) {
      if (start < to && start + size(child) > from) out.push(marker(labelOf(child, markName)))
    } else if (isLeaf(child)) {

      if (start < to && start + size(child) > from) out.push(leafText)
    } else if (typeof child.text === 'string') {
      if (start + child.text.length > from && start < to) {
        out.push(
          child.text.slice(Math.max(0, from - start), Math.min(child.text.length, to - start)),
        )
      }
    } else {

      walkInline(child, start + 1, from, to, out, options, size)
    }
    pos = start + size(child)
  }
}

export const REDACT_NS = 'urn:neuprose:redaction:2026'
export const REDACT_PREFIX = 'go'
export const REDACT_EL = `${REDACT_PREFIX}:redact`
