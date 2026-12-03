import type { Editor } from '@tiptap/core'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'

export function blockRangePositions(
  editor: Editor,
  startIndex: number,
  endIndex: number,
): { from: number; to: number } {
  const doc = editor.state.doc
  let from = 0
  let to = 0
  let index = 0
  doc.forEach((node, offset) => {
    if (index === startIndex) from = offset
    if (index === endIndex) to = offset + node.nodeSize
    index++
  })
  return { from, to }
}

const hasDelMark = (node: ProseMirrorNode) => node.marks.some((m) => m.type.name === 'del')

export function liveText(
  node: ProseMirrorNode,
  forDisplay = false,
  options: {

    blockSeparator?: string

    leafText?: (leaf: ProseMirrorNode) => string
  } = {},
): string {
  if ((node.attrs?.blockRevision as { kind?: string } | null)?.kind === 'del') return ''
  const leafText =
    options.leafText ?? ((leaf: ProseMirrorNode) => leaf.type.spec.leafText?.(leaf) ?? '')
  let out = ''

  let firstTextblock = true
  const walk = (child: ProseMirrorNode): void => {
    if (hasDelMark(child)) return
    if (!forDisplay && hasRedactMark(child)) {
      out += redactMarkerFor(child)
      return
    }
    if (child.isText) out += child.text ?? ''
    else if (child.isLeaf) {

      out += leafText(child)
    } else {

      if (child.isTextblock) {
        if (options.blockSeparator !== undefined && !firstTextblock) out += options.blockSeparator
        firstTextblock = false
      }
      child.forEach(walk)
    }
  }
  node.forEach(walk)
  return out
}

const hasRedactMark = (node: ProseMirrorNode): boolean =>
  node.marks.some((m) => m.type.name === 'redaction')

const redactMarkerFor = (node: ProseMirrorNode): string => {
  const attrs = node.marks.find((m) => m.type.name === 'redaction')?.attrs as
    { label?: unknown } | undefined
  return typeof attrs?.label === 'string' && attrs.label.trim() !== ''
    ? `{{${attrs.label.trim()}}}`
    : '{{private}}'
}

export function isTrackedDeleted(node: ProseMirrorNode): boolean {
  if ((node.attrs?.blockRevision as { kind?: string } | null)?.kind === 'del') return true
  let hasContent = false
  let hasLive = false
  node.descendants((child) => {
    if (child.isText || (child.isInline && child.isLeaf)) {
      hasContent = true
      if (!hasDelMark(child)) hasLive = true
    }
  })
  return hasContent && !hasLive
}
