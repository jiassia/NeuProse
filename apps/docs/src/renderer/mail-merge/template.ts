import {
  ifBranch,
  mergeFieldName,
  mergeFieldText,
  splitInstruction,
  type MergeRecord,
} from '@neuprose/docx-engine'
import type { PmNode } from '../editor/convert'

const FIELD_MARK = 'instrField'

function fieldValue(instr: string, record: MergeRecord): string | null {
  if (mergeFieldName(instr)) return mergeFieldText(instr, record)
  const [keyword] = splitInstruction(instr)
  if (keyword === 'IF') return ifBranch(instr, record)
  return null
}

export function substituteMergeFields(doc: PmNode, record: MergeRecord): PmNode {
  return { ...doc, content: substituteContent(doc.content, record) }
}

function substituteContent(
  content: readonly PmNode[] | undefined,
  record: MergeRecord,
): PmNode[] | undefined {
  if (!content) return undefined
  const out: PmNode[] = []

  let fieldInstr: string | null = null
  let fieldSeen = false
  for (const node of content) {
    const mark = node.marks?.find((m) => m.type === FIELD_MARK)
    const instr = mark ? String(mark.attrs?.instr ?? '') : ''
    const value = mark ? fieldValue(instr, record) : null
    if (value === null) {
      fieldInstr = null
      fieldSeen = false
      out.push(substituteNode(node, record))
      continue
    }
    if (instr !== fieldInstr) {
      fieldInstr = instr
      fieldSeen = false
    }

    const text = fieldSeen ? '' : value
    fieldSeen = true
    out.push({
      ...node,
      text,

      marks: (node.marks ?? []).filter((m) => m.type !== FIELD_MARK),
      content: substituteContent(node.content, record),
    })
  }
  return out
}

function substituteNode(node: PmNode, record: MergeRecord): PmNode {
  if (!node.content) return node
  return { ...node, content: substituteContent(node.content, record) }
}

export function documentText(doc: PmNode): string {
  const lines: string[] = []
  for (const block of doc.content ?? []) {
    const text = blockText(block)
    if (text !== '' || lines.length > 0) lines.push(text)
  }
  return lines.join('\n')
}

function blockText(node: PmNode): string {
  if (node.type === 'text') return node.text ?? ''
  if (!node.content) return ''
  return node.content.map(blockText).join('')
}

export function mergeFieldNames(doc: PmNode): string[] {
  const names: string[] = []
  const walk = (node: PmNode): void => {
    for (const mark of node.marks ?? []) {
      const name = mergeFieldName(String(mark.attrs?.instr ?? ''))
      if (name && !names.includes(name)) names.push(name)
    }
    for (const child of node.content ?? []) walk(child)
  }
  walk(doc)
  return names
}

export function mergeAllRecords(doc: PmNode, records: readonly MergeRecord[]): PmNode {
  const blocks = doc.content ?? []
  const content: PmNode[] = []
  records.forEach((record, index) => {
    const merged = substituteContent(blocks, record) ?? []
    merged.forEach((block, blockIndex) => {

      const copy = index === 0 ? block : withoutUniqueAnchors(block)
      if (index === 0 || blockIndex !== 0) {
        content.push(copy)
        return
      }
      content.push({ ...copy, attrs: { ...(copy.attrs ?? {}), pageBreakBefore: true } })
    })
  })
  return { ...doc, content }
}

function withoutUniqueAnchors(node: PmNode): PmNode {
  const out: PmNode = { ...node }
  if (out.attrs && 'bookmarks' in out.attrs && out.attrs.bookmarks) {
    out.attrs = { ...out.attrs, bookmarks: null }
  }
  if (out.marks?.some((m) => m.type === 'comment')) {
    out.marks = out.marks.filter((m) => m.type !== 'comment')
  }
  if (node.content) {
    out.content = node.content
      .filter((child) => child.type !== 'docNoteRef')
      .map(withoutUniqueAnchors)
  }
  return out
}
