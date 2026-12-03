import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import {
  AI_REVIEW_COMMIT_WINDOW_MS,
  AI_REVIEW_KEY,
  armAiReview,
  type AiReviewArmMeta,
  type AiReviewRange,
} from '@neuprose/ui/ai-review'
import {
  blockIndexRange,
  blockRange,
  parseMarkdownToNodes,
  selectionBlockRange,
  type BlockTarget,
  type MdOp,
} from '../editor/ops'

export interface SourcePatchCandidate {
  readonly from?: number | undefined
  readonly to?: number | undefined
  readonly oldText?: string | undefined
}

export interface MarkdownReviewHint {
  readonly replace: boolean
  readonly replaceRanges: readonly AiReviewRange[]
  readonly replaceRange?: AiReviewRange | undefined
}

const MAX_PLAIN_MATCHES = 200
const BLOCK_MARKDOWN_PREFIX = /^\s*(?:#{1,6}\s|>\s|[-*+]\s|\d+\.\s|```|~~~|\|)/

function buildTextIndex(doc: PmNode, from: number, to: number): { text: string; pos: number[] } {
  let text = ''
  const pos: number[] = []
  doc.nodesBetween(from, to, (node, p) => {
    if (node.isText && node.text) {
      const start = Math.max(from, p)
      const end = Math.min(to, p + node.text.length)
      for (let i = start; i < end; i++) {
        text += node.text[i - p]
        pos.push(i)
      }
    } else if (node.isLeaf) {
      text += ' '
      pos.push(-1)
    } else if (node.isBlock && text.length > 0 && !text.endsWith('\n')) {
      text += '\n'
      pos.push(-1)
    }
    return true
  })
  return { text, pos }
}

export function findPlainTextMatchesInDoc(
  doc: PmNode,
  range: AiReviewRange,
  find: string,
): AiReviewRange[] {
  if (!find) return []
  const safeFrom = Math.max(0, Math.min(doc.content.size, range.from))
  const safeTo = Math.max(safeFrom, Math.min(doc.content.size, range.to))
  if (safeFrom >= safeTo) return []
  const index = buildTextIndex(doc, safeFrom, safeTo)
  const ranges: AiReviewRange[] = []
  let at = index.text.indexOf(find)
  while (at !== -1 && ranges.length < MAX_PLAIN_MATCHES) {
    const first = index.pos[at]!
    const last = index.pos[at + find.length - 1]!
    let contiguous = first !== -1 && last - first === find.length - 1
    for (let i = at; contiguous && i < at + find.length; i++) {
      if (index.pos[i] === -1) contiguous = false
    }
    if (contiguous) ranges.push({ from: first, to: last + 1 })
    at = index.text.indexOf(find, at + find.length)
  }
  return ranges
}

function mergeBoundingRange(ranges: readonly AiReviewRange[]): AiReviewRange | undefined {
  if (ranges.length === 0) return undefined
  let from = ranges[0]!.from
  let to = ranges[0]!.to
  for (let i = 1; i < ranges.length; i++) {
    from = Math.min(from, ranges[i]!.from)
    to = Math.max(to, ranges[i]!.to)
  }
  return from < to ? { from, to } : undefined
}

function matchSingleSnippetInDoc(
  editor: Editor,
  oldText: string,
): AiReviewRange | undefined {
  const doc = editor.state.doc
  const docSize = doc.content.size
  if (docSize === 0 || !oldText) return undefined

  const trimmed = oldText.trim()
  const looksLikeBlockSyntax = BLOCK_MARKDOWN_PREFIX.test(oldText) || oldText.includes('\n')

  if (!looksLikeBlockSyntax) {
    const direct = findPlainTextMatchesInDoc(doc, { from: 0, to: docSize }, oldText)
    if (direct.length > 0) {
      const first = direct[0]!
      const $from = doc.resolve(first.from)
      if (
        $from.parent.isTextblock &&
        $from.parent.type.name !== 'paragraph' &&
        $from.parent.textContent === oldText
      ) {
        const { startIndex, endIndex } = blockIndexRange(doc, first.from, first.to)
        return blockRange(doc, startIndex, endIndex)
      }
      return first
    }
  }

  let parsedNodes: PmNode[] = []
  if (trimmed) {
    try {
      parsedNodes = parseMarkdownToNodes(editor, oldText)
    } catch {
      parsedNodes = []
    }
  }

  if (parsedNodes.length === 1) {
    const targetText = parsedNodes[0]!.textContent
    if (targetText) {
      const matches = findPlainTextMatchesInDoc(doc, { from: 0, to: docSize }, targetText)
      if (matches.length > 0) {
        const first = matches[0]!
        const $from = doc.resolve(first.from)
        if (
          looksLikeBlockSyntax ||
          parsedNodes[0]!.type.name !== 'paragraph' ||
          ($from.parent.isTextblock && $from.parent.textContent === targetText && oldText.includes('\n'))
        ) {
          const { startIndex, endIndex } = blockIndexRange(doc, first.from, first.to)
          return blockRange(doc, startIndex, endIndex)
        }
        return first
      }
    }
  } else if (parsedNodes.length > 1 && doc.childCount >= parsedNodes.length) {
    const wanted = parsedNodes.map((n) => n.textContent.trim())
    for (let start = 0; start <= doc.childCount - parsedNodes.length; start++) {
      let allMatch = true
      for (let offset = 0; offset < parsedNodes.length; offset++) {
        if (doc.child(start + offset).textContent.trim() !== wanted[offset]) {
          allMatch = false
          break
        }
      }
      if (allMatch) {
        return blockRange(doc, start, start + parsedNodes.length - 1)
      }
    }
  }

  if (trimmed) {
    const fallback = findPlainTextMatchesInDoc(doc, { from: 0, to: docSize }, trimmed)
    if (fallback.length > 0) {
      const first = fallback[0]!
      if (looksLikeBlockSyntax) {
        const { startIndex, endIndex } = blockIndexRange(doc, first.from, first.to)
        return blockRange(doc, startIndex, endIndex)
      }
      return first
    }
  }

  return undefined
}

export function locateSourcePatchRangesInDoc(
  editor: Editor,
  edits: readonly SourcePatchCandidate[],
): AiReviewRange[] {
  const doc = editor.state.doc
  if (doc.content.size === 0) return []
  const out: AiReviewRange[] = []
  for (const edit of edits) {
    if (edit.oldText && edit.oldText.length > 0) {
      const found = matchSingleSnippetInDoc(editor, edit.oldText)
      if (found && found.from < found.to) out.push(found)
    }
  }
  if (
    out.length === 0 &&
    edits.some((e) => e.from !== undefined && e.to !== undefined && e.from < e.to) &&
    editor.state.selection.from < editor.state.selection.to
  ) {
    out.push({ from: editor.state.selection.from, to: editor.state.selection.to })
  }
  return out
}

function resolveBlockTargetRange(
  editor: Editor,
  target: BlockTarget,
  selectionOverride?: AiReviewRange,
): AiReviewRange | undefined {
  const doc = editor.state.doc
  if (doc.childCount === 0) return undefined
  if (target === 'selection') {
    if (selectionOverride) {
      const { startIndex, endIndex } = blockIndexRange(
        doc,
        selectionOverride.from,
        selectionOverride.to,
      )
      return blockRange(doc, startIndex, endIndex)
    }
    return selectionBlockRange(editor)
  }
  if (target && typeof target === 'object' && 'start' in target) {
    const s = Math.max(0, Math.min(doc.childCount - 1, target.start))
    const e = Math.max(s, Math.min(doc.childCount - 1, target.end ?? target.start))
    return blockRange(doc, s, e)
  }
  return undefined
}

export function resolveOpsReviewHint(
  editor: Editor,
  ops: readonly MdOp[],
  selectionOverride?: AiReviewRange,
): MarkdownReviewHint {
  const replaceRanges: AiReviewRange[] = []
  let replace = false

  for (const op of ops) {
    if (op.op === 'replaceBlocks' || op.op === 'deleteBlocks') {
      replace = true
      const range = resolveBlockTargetRange(editor, op.target, selectionOverride)
      if (range && range.from < range.to) replaceRanges.push(range)
    } else if (op.op === 'replaceText') {
      replace = true
      const targetRange = resolveBlockTargetRange(editor, op.target, selectionOverride)
      if (targetRange && targetRange.from < targetRange.to) {
        const matches = findPlainTextMatchesInDoc(editor.state.doc, targetRange, op.find)
        if (matches.length > 0) replaceRanges.push(...matches)
        else replaceRanges.push(targetRange)
      }
    }
  }

  return {
    replace,
    replaceRanges,
    replaceRange: mergeBoundingRange(replaceRanges),
  }
}

export function armMarkdownCommitReview(
  editor: Editor,
  callOrRunId: string | undefined,
  replace: boolean,
  replaceRange?: AiReviewRange,
  meta?: AiReviewArmMeta,
): void {
  const reviewState = AI_REVIEW_KEY.getState(editor.state)
  if (!reviewState) return
  if (reviewState.phase === 'armed') {
    armAiReview(
      editor.view,
      reviewState.callId ?? callOrRunId ?? 'md-commit',
      reviewState.replace || replace,
      replaceRange ?? reviewState.replaceRange,
      meta,
    )
    return
  }
  if (
    reviewState.phase === 'review' &&
    Date.now() - reviewState.committedAt < AI_REVIEW_COMMIT_WINDOW_MS
  ) {
    return
  }
  armAiReview(editor.view, callOrRunId ?? `md-${Date.now()}`, replace, replaceRange, meta)
}
