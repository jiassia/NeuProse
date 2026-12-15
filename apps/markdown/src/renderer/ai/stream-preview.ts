import type { Editor } from '@tiptap/core'
import { DOMSerializer } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { useEffect, useRef } from 'react'
import katex from 'katex'
import {
  SmoothStreamPacer,
  StreamDeltaAnimator,
  extractAllStreamingJsonStrings,
  extractStreamingJsonInt,
  extractStreamingJsonString,
  type AgentToolArgumentProjection,
} from '@neuprose/ui'
import {
  AI_REVIEW_KEY,
  armAiReview,
  clearHighlightTextRuns,
  createAiReviewPlugin,
  disarmAiReview,
  emitAiChange,
  highlightTextRuns,
  subscribeAiReviewHighlightEnabled,
  type AiReviewRange,
} from '@neuprose/ui/ai-review'
import { clearAiHighlights } from '../editor/aiHighlight'
import { blockRange, parseMarkdownToNodes, selectionBlockRange } from '../editor/ops'
import { diagramLanguage, renderDiagram, type DiagramResult } from '../editor/diagrams'
import {
  findPlainTextMatchesInDoc,
  locateSourcePatchRangesInDoc,
  type SourcePatchCandidate,
} from './review-bridge'

const MARKDOWN_STREAM_PREVIEW_KEY = new PluginKey<MarkdownStreamPreviewState>('markdownAiStreamPreview')

interface MarkdownStreamPreviewState {
  active: boolean
  callId: string
  pos: number
  replaceRanges: readonly AiReviewRange[]
  dom: HTMLElement | null
  completing: boolean
}

export interface MarkdownAnchorTarget {
  readonly pos: number
  readonly replace: boolean
  readonly replaceRanges: readonly AiReviewRange[]
  readonly replaceRange?: AiReviewRange | undefined
}

const EMPTY_STATE: MarkdownStreamPreviewState = {
  active: false,
  callId: '',
  pos: 0,
  replaceRanges: [],
  dom: null,
  completing: false,
}

export interface MarkdownSourcePreviewState {
  readonly callId: string
  readonly text: string
  readonly closed: boolean
}

let currentSourcePreview: MarkdownSourcePreviewState | null = null
const sourcePreviewListeners = new Set<(state: MarkdownSourcePreviewState | null) => void>()

export function subscribeMarkdownSourcePreview(
  listener: (state: MarkdownSourcePreviewState | null) => void,
): () => void {
  sourcePreviewListeners.add(listener)
  listener(currentSourcePreview)
  return () => {
    sourcePreviewListeners.delete(listener)
  }
}

function publishSourcePreview(next: MarkdownSourcePreviewState | null): void {
  if (
    next?.callId === currentSourcePreview?.callId &&
    next?.text === currentSourcePreview?.text &&
    next?.closed === currentSourcePreview?.closed
  ) {
    return
  }
  currentSourcePreview = next
  for (const listener of sourcePreviewListeners) listener(next)
}

const MARKDOWN_STREAM_TOOL_NAMES = new Set(['apply_ops', 'source_patch', 'write_document'])
const REPLACE_OP_NAMES = new Set([
  'replaceblocks',
  'replace_blocks',
  'replacetext',
  'replace_text',
  'replace_selection',
  'deleteblocks',
  'delete_blocks',
  'rewrite',
])

function normalizeToolName(rawName: string | undefined): string {
  const lower = (rawName ?? '').toLowerCase()
  const idx = lower.lastIndexOf(':')
  return idx >= 0 ? lower.slice(idx + 1) : lower
}

function scanArrayObjectSlices(partialJson: string, arrayKey: string): string[] {
  const slices: string[] = []
  const n = partialJson.length
  let i = 0

  const skipString = (startAfterQuote: number): { end: number; value: string; closed: boolean } => {
    let j = startAfterQuote
    let val = ''
    while (j < n) {
      const ch = partialJson[j]!
      if (ch === '"') return { end: j + 1, value: val, closed: true }
      if (ch === '\\') {
        if (j + 1 >= n) return { end: n, value: val, closed: false }
        val += partialJson[j + 1]!
        j += 2
        continue
      }
      val += ch
      j += 1
    }
    return { end: n, value: val, closed: false }
  }

  while (i < n) {
    if (partialJson[i] !== '"') {
      i += 1
      continue
    }
    const keyToken = skipString(i + 1)
    i = keyToken.end
    if (!keyToken.closed) break
    let j = i
    while (j < n && /\s/.test(partialJson[j]!)) j += 1
    if (j >= n || partialJson[j] !== ':') continue
    j += 1
    while (j < n && /\s/.test(partialJson[j]!)) j += 1
    if (keyToken.value !== arrayKey || j >= n || partialJson[j] !== '[') {
      i = j
      continue
    }

    j += 1
    let bracketDepth = 1
    let braceDepth = 0
    let itemStart = -1
    while (j < n && bracketDepth > 0) {
      const ch = partialJson[j]!
      if (ch === '"') {
        j = skipString(j + 1).end
        continue
      }
      if (ch === '{') {
        if (bracketDepth === 1 && braceDepth === 0) itemStart = j
        braceDepth += 1
      } else if (ch === '}') {
        if (braceDepth > 0) braceDepth -= 1
        if (bracketDepth === 1 && braceDepth === 0 && itemStart !== -1) {
          slices.push(partialJson.slice(itemStart, j + 1))
          itemStart = -1
        }
      } else if (ch === '[' && braceDepth === 0) {
        bracketDepth += 1
      } else if (ch === ']' && braceDepth === 0) {
        bracketDepth -= 1
        if (bracketDepth === 0) break
      }
      j += 1
    }
    if (itemStart !== -1) {
      slices.push(partialJson.slice(itemStart))
    }
    return slices
  }

  return slices
}

function boundingRange(ranges: readonly AiReviewRange[]): AiReviewRange | undefined {
  if (ranges.length === 0) return undefined
  let from = ranges[0]!.from
  let to = ranges[0]!.to
  for (let i = 1; i < ranges.length; i++) {
    from = Math.min(from, ranges[i]!.from)
    to = Math.max(to, ranges[i]!.to)
  }
  return from < to ? { from, to } : undefined
}

function clampBeforeTrailingEmptyParagraph(doc: Editor['state']['doc'], pos: number): number {
  if (doc.childCount <= 1) return pos
  const last = doc.lastChild
  if (!last || last.type.name !== 'paragraph' || last.childCount !== 0) return pos
  const lastFrom = doc.content.size - last.nodeSize
  return pos >= lastFrom ? lastFrom : pos
}

export function resolveMarkdownStreamTarget(
  editor: Editor,
  toolName: string,
  partialJson: string,
): MarkdownAnchorTarget {
  const doc = editor.state.doc
  const docSize = doc.content.size

  if (toolName === 'source_patch') {
    const editSlices = scanArrayObjectSlices(partialJson, 'edits')
    const candidates: SourcePatchCandidate[] = (editSlices.length > 0 ? editSlices : [partialJson]).map(
      (slice) => ({
        from: extractStreamingJsonInt(slice, ['from']),
        to: extractStreamingJsonInt(slice, ['to']),
        oldText: extractStreamingJsonString(slice, ['oldText'])?.value,
      }),
    )
    const replace = candidates.some(
      (c) =>
        (c.oldText !== undefined && c.oldText.length > 0) ||
        (c.from !== undefined && c.to !== undefined && c.from < c.to),
    )
    if (replace) {
      const replaceRanges = locateSourcePatchRangesInDoc(editor, candidates)
      const bound = boundingRange(replaceRanges)
      const anchorPos =
        replaceRanges.length > 0
          ? Math.min(docSize, replaceRanges[replaceRanges.length - 1]!.to)
          : docSize
      return {
        pos: anchorPos,
        replace: true,
        replaceRanges,
        replaceRange: bound,
      }
    }
    const firstFrom = candidates[0]?.from
    return {
      pos: firstFrom === 0 ? 0 : docSize,
      replace: false,
      replaceRanges: [],
    }
  }

  if (toolName === 'write_document') {
    const replaceDoc = /"replaceDocument"\s*:\s*true/i.test(partialJson)
    if (replaceDoc && doc.childCount > 0 && docSize > 0) {
      const whole = { from: 0, to: docSize }
      return { pos: docSize, replace: true, replaceRanges: [whole], replaceRange: whole }
    }
    const afterIdx = extractStreamingJsonInt(partialJson, ['afterIndex', 'afterBlockIndex', 'after'])
    if (afterIdx !== undefined && doc.childCount > 0) {
      if (afterIdx < 0) return { pos: 0, replace: false, replaceRanges: [] }
      const clamped = Math.min(afterIdx, doc.childCount - 1)
      return {
        pos: clampBeforeTrailingEmptyParagraph(
          doc,
          Math.min(docSize, blockRange(doc, clamped, clamped).to),
        ),
        replace: false,
        replaceRanges: [],
      }
    }
    return {
      pos: clampBeforeTrailingEmptyParagraph(doc, docSize),
      replace: false,
      replaceRanges: [],
    }
  }

  const opSlices = scanArrayObjectSlices(partialJson, 'ops')
  const slices = opSlices.length > 0 ? opSlices : [partialJson]
  const replaceRanges: AiReviewRange[] = []
  let replace = false
  let pos = docSize

  for (const slice of slices) {
    const opName = (extractStreamingJsonString(slice, ['op'])?.value ?? '').toLowerCase()
    const isReplaceOp = REPLACE_OP_NAMES.has(opName)
    if (isReplaceOp) {
      replace = true
      let targetRange: AiReviewRange | undefined
      const targetStr = extractStreamingJsonString(slice, ['target', 'scope'])?.value
      if (targetStr === 'selection' || opName === 'replace_selection') {
        if (opName === 'replace_selection' && editor.state.selection.from < editor.state.selection.to) {
          targetRange = {
            from: Math.max(0, editor.state.selection.from),
            to: Math.min(docSize, editor.state.selection.to),
          }
        } else if (doc.childCount > 0) {
          targetRange = selectionBlockRange(editor)
        }
      } else if (doc.childCount > 0) {
        const rawStart = extractStreamingJsonInt(slice, [
          'start',
          'startBlockIndex',
          'startBlock',
          'startIndex',
          'blockIndex',
        ])
        const rawEnd = extractStreamingJsonInt(slice, [
          'end',
          'endBlockIndex',
          'endBlock',
          'endIndex',
        ])
        const sVal = rawStart ?? rawEnd
        const eVal = rawEnd ?? rawStart
        if (sVal !== undefined && eVal !== undefined) {
          const s = Math.max(0, Math.min(doc.childCount - 1, Math.min(sVal, eVal)))
          const e = Math.max(0, Math.min(doc.childCount - 1, Math.max(sVal, eVal)))
          targetRange = blockRange(doc, s, e)
        }
      }

      if (targetRange && targetRange.from < targetRange.to) {
        if (opName === 'replacetext' || opName === 'replace_text') {
          const findTok = extractStreamingJsonString(slice, ['find'])
          if (findTok?.closed && findTok.value.length > 0) {
            const matches = findPlainTextMatchesInDoc(doc, targetRange, findTok.value)
            if (matches.length > 0) {
              replaceRanges.push(...matches)
              pos = Math.min(docSize, matches[matches.length - 1]!.to)
              continue
            }
          }
        }
        replaceRanges.push(targetRange)
        pos = Math.min(docSize, targetRange.to)
      }
      continue
    }

    const blockIndex = extractStreamingJsonInt(slice, [
      'after',
      'afterIndex',
      'afterBlockIndex',
      'endIndex',
      'afterBlock',
      'after_block',
      'end',
      'to',
      'blockIndex',
      'startIndex',
      'at',
    ])
    if (blockIndex !== undefined && doc.childCount > 0) {
      if (blockIndex < 0) {
        pos = 0
      } else {
        const clamped = Math.min(blockIndex, doc.childCount - 1)
        pos = Math.min(docSize, blockRange(doc, clamped, clamped).to)
      }
      continue
    }

    const anchorStr = extractStreamingJsonString(slice, ['after', 'target', 'scope', 'position'])
    if (anchorStr?.value === 'selection') {
      pos =
        doc.childCount > 0
          ? Math.min(docSize, selectionBlockRange(editor).to)
          : Math.min(docSize, editor.state.selection.to)
    } else if (anchorStr?.value === 'start') {
      pos = 0
    } else {
      pos = docSize
    }
  }

  return {
    pos: replace ? pos : clampBeforeTrailingEmptyParagraph(doc, pos),
    replace,
    replaceRanges,
    replaceRange: boundingRange(replaceRanges),
  }
}

const previewDiagrams = new Map<string, Promise<DiagramResult>>()

function hydratePreview(out: DocumentFragment, markdown: string): void {
  for (const math of out.querySelectorAll<HTMLElement>('[data-type="inline-math"], [data-type="block-math"]')) {
    const latex = math.dataset.latex ?? ''
    if (!latex) continue
    katex.render(latex, math, { displayMode: math.dataset.type === 'block-math', throwOnError: false, trust: false })
    math.classList.add('tiptap-mathematics-render')
  }

  const completed = new Set<string>()
  const fences = /^ {0,3}(`{3,}|~{3,})[ \t]*(mermaid|wavedrom)[^\n]*\n([\s\S]*?)^ {0,3}\1[ \t]*(?=\n|$)/gm
  for (const match of markdown.matchAll(fences)) completed.add(`${match[2]}\0${match[3].trim()}`)
  for (const code of out.querySelectorAll<HTMLElement>('pre > code')) {
    const lang = diagramLanguage([...code.classList].find((item) => item.startsWith('language-'))?.slice(9))
    const source = code.textContent?.trim() ?? ''
    const key = `${lang}\0${source}`
    if (!lang || !source || !completed.has(key)) continue
    let pending = previewDiagrams.get(key)
    if (!pending) {
      pending = renderDiagram(lang, source).catch(() => ({ ok: false, error: 'render failed' }))
      previewDiagrams.set(key, pending)
      if (previewDiagrams.size > 24) previewDiagrams.delete(previewDiagrams.keys().next().value!)
    }
    const pre = code.parentElement!
    void pending.then((result) => {
      if (!result.ok || !pre.isConnected) return
      const diagram = document.createElement('div')
      diagram.className = 'md-diagram-preview ai-stream-diagram'
      diagram.innerHTML = result.svg
      pre.replaceWith(diagram)
      if (diagram.querySelector('svg.mindmapDiagram')) {
        diagram.scrollLeft = Math.max(0, (diagram.scrollWidth - diagram.clientWidth) / 2)
      }
    })
  }
}

export function renderMarkdownPreviewFragment(
  editor: Editor,
  markdown: string,
  closed: boolean,
): DocumentFragment | null {
  if (!markdown.trim()) return null

  const out = document.createDocumentFragment()
  let rendered = false
  try {
    const serializer = DOMSerializer.fromSchema(editor.schema)
    const nodes = parseMarkdownToNodes(editor, markdown)
    const inner = document.createDocumentFragment()
    for (const pmNode of nodes) {
      inner.appendChild(serializer.serializeNode(pmNode))
    }
    if (inner.childNodes.length > 0) {
      out.appendChild(inner)
      rendered = true
    }
  } catch {
    try {
      const json = editor.markdown?.parse(markdown)
      const content = json?.content ?? []
      if (content.length > 0) {
        const serializer = DOMSerializer.fromSchema(editor.schema)
        const inner = document.createDocumentFragment()
        for (const rawNode of content) {
          inner.appendChild(serializer.serializeNode(editor.schema.nodeFromJSON(rawNode)))
        }
        out.appendChild(inner)
        rendered = true
      }
    } catch {
      rendered = false
    }
  }

  if (!rendered) {
    const pre = document.createElement('pre')
    pre.className = 'ai-stream-fallback-pre'
    pre.textContent = markdown
    out.appendChild(pre)
  }

  highlightTextRuns(out)
  hydratePreview(out, markdown)

  if (!closed) {
    const caret = document.createElement('span')
    caret.className = 'ai-stream-caret'
    caret.setAttribute('aria-hidden', 'true')
    const target = out.lastElementChild ?? out
    target.appendChild(caret)
  }

  return out
}

function sameReplaceRanges(a: readonly AiReviewRange[], b: readonly AiReviewRange[]): boolean {
  if (a.length !== b.length) return false
  for (let i = 0; i < a.length; i++) {
    if (a[i]!.from !== b[i]!.from || a[i]!.to !== b[i]!.to) return false
  }
  return true
}

function createMarkdownStreamPreviewPlugin(): Plugin<MarkdownStreamPreviewState> {
  return new Plugin<MarkdownStreamPreviewState>({
    key: MARKDOWN_STREAM_PREVIEW_KEY,
    state: {
      init: () => EMPTY_STATE,
      apply: (tr, prev) => {
        const meta = tr.getMeta(MARKDOWN_STREAM_PREVIEW_KEY) as MarkdownStreamPreviewState | undefined
        if (meta) return meta
        if (!prev.active) return prev

        if (tr.docChanged) return EMPTY_STATE
        const mappedPos = Math.max(0, Math.min(tr.doc.content.size, tr.mapping.map(prev.pos)))
        return mappedPos === prev.pos ? prev : { ...prev, pos: mappedPos }
      },
    },
    props: {
      decorations: (state) => {
        const preview = MARKDOWN_STREAM_PREVIEW_KEY.getState(state)
        if (!preview?.active) return DecorationSet.empty
        const docSize = state.doc.content.size
        const decos: Decoration[] = []

        if (preview.dom) {
          // Drafts contain block markup. Keep inline replacements next to their
          // paragraph without splitting it or writing to the document.
          const anchor = state.doc.resolve(Math.max(0, Math.min(docSize, preview.pos)))
          const pos = anchor.parent.isTextblock ? anchor.after() : anchor.pos
          decos.push(Decoration.widget(pos, preview.dom, { side: 1, ignoreSelection: true }))
        }

        const decoratedBlockOffsets = new Set<number>()
        for (const range of preview.replaceRanges) {
          const safeFrom = Math.max(0, Math.min(docSize, range.from))
          const safeTo = Math.max(safeFrom, Math.min(docSize, range.to))
          if (safeFrom >= safeTo) continue
          const $from = state.doc.resolve(safeFrom)
          const $to = state.doc.resolve(safeTo)
          if ($from.sameParent($to) && $from.parent.isTextblock) {
            decos.push(Decoration.inline(safeFrom, safeTo, { class: 'ai-stream-replacing-inline' }))
          } else {
            state.doc.forEach((node, offset) => {
              const nodeEnd = offset + node.nodeSize
              if (nodeEnd > safeFrom && offset < safeTo && !decoratedBlockOffsets.has(offset)) {
                decoratedBlockOffsets.add(offset)
                decos.push(Decoration.node(offset, nodeEnd, { class: 'ai-stream-replacing-block' }))
              }
            })
          }
        }

        return decos.length > 0 ? DecorationSet.create(state.doc, decos) : DecorationSet.empty
      },
    },
  })
}

export function useMarkdownStreamPreview(
  editor: Editor | null | undefined,
  streams: readonly AgentToolArgumentProjection[],
): void {
  const lastRenderedSig = useRef('')
  const containerRef = useRef<{ callId: string; el: HTMLDivElement } | null>(null)
  const activeCallRef = useRef<string | null>(null)
  const completeTimerRef = useRef<number | null>(null)
  const completedCallRef = useRef<string | null>(null)
  const renderedCallsRef = useRef(new Set<string>())
  const deltaAnimatorRef = useRef<StreamDeltaAnimator | null>(null)
  if (!deltaAnimatorRef.current) deltaAnimatorRef.current = new StreamDeltaAnimator()
  const pacerRef = useRef<SmoothStreamPacer | null>(null)
  if (!pacerRef.current) pacerRef.current = new SmoothStreamPacer({ mode: 'text' })

  // The source pane can be opened while the visual editor is hidden. Retire
  // its preview at the same time as the widget, even before the next delta.
  useEffect(() => {
    const clearSource = () => {
      if (currentSourcePreview?.callId === activeCallRef.current) publishSourcePreview(null)
    }
    editor?.on('update', clearSource)
    return () => {
      editor?.off('update', clearSource)
      clearSource()
    }
  }, [editor])

  useEffect(() => {
    if (!editor || editor.isDestroyed) return
    const plugin = createMarkdownStreamPreviewPlugin()
    editor.registerPlugin(plugin)
    editor.registerPlugin(createAiReviewPlugin())
    const unsubscribeHighlight = subscribeAiReviewHighlightEnabled((enabled) => {
      const liveEl = containerRef.current?.el
      if (liveEl) {
        if (enabled) highlightTextRuns(liveEl)
        else clearHighlightTextRuns(liveEl)
      }
      if (!enabled && !editor.isDestroyed) {
        try {
          clearAiHighlights(editor)
        } catch {

        }
      }
    })
    return () => {
      pacerRef.current?.reset()
      unsubscribeHighlight()
      if (completeTimerRef.current !== null) {
        window.clearTimeout(completeTimerRef.current)
        completeTimerRef.current = null
      }
      try {
        if (!editor.isDestroyed) {
          editor.unregisterPlugin(MARKDOWN_STREAM_PREVIEW_KEY)
          editor.unregisterPlugin(AI_REVIEW_KEY)
        }
      } catch {

      }
    }
  }, [editor])

  useEffect(() => {
    const clearPreview = () => {
      if (completeTimerRef.current !== null) {
        window.clearTimeout(completeTimerRef.current)
        completeTimerRef.current = null
      }
      if (activeCallRef.current) emitAiChange({ phase: 'stream-end', callId: activeCallRef.current })
      activeCallRef.current = null
      containerRef.current = null
      pacerRef.current?.reset()
      deltaAnimatorRef.current?.reset()
      publishSourcePreview(null)
      if (!editor || editor.isDestroyed) return

      try {
        if (editor.view) disarmAiReview(editor.view)
      } catch {

      }
      if (lastRenderedSig.current === '') return
      lastRenderedSig.current = ''
      try {
        if (editor.view && MARKDOWN_STREAM_PREVIEW_KEY.getState(editor.state)?.active) {
          editor.view.dispatch(
            editor.state.tr.setMeta('addToHistory', false).setMeta(MARKDOWN_STREAM_PREVIEW_KEY, EMPTY_STATE),
          )
        }
      } catch {

      }
    }

    let activeStream: AgentToolArgumentProjection | undefined
    for (let i = streams.length - 1; i >= 0; i -= 1) {
      const candidate = streams[i]!
      if (candidate.status !== 'streaming') continue
      if (MARKDOWN_STREAM_TOOL_NAMES.has(normalizeToolName(candidate.toolName))) {
        activeStream = candidate
        break
      }
    }

    if (!activeStream && !activeCallRef.current) {
      activeStream = [...streams]
        .reverse()
        .find(
          (s) =>
            s.status === 'complete' &&
            !renderedCallsRef.current.has(s.toolCallId) &&
            MARKDOWN_STREAM_TOOL_NAMES.has(normalizeToolName(s.toolName)),
        )
    }

    if (!activeStream) {
      const prevCallId = activeCallRef.current
      const prevCompleted = prevCallId
        ? streams.find((s) => s.toolCallId === prevCallId && s.status === 'complete')
        : undefined
      if (prevCompleted) completedCallRef.current = prevCallId

      if (prevCallId && completedCallRef.current !== prevCallId) {
        clearPreview()
        return
      }
      if (
        prevCallId &&
        editor &&
        !editor.isDestroyed &&
        MARKDOWN_STREAM_PREVIEW_KEY.getState(editor.state)?.active
      ) {
        const curState = MARKDOWN_STREAM_PREVIEW_KEY.getState(editor.state)!
        const targetEl = containerRef.current?.el

        if (prevCompleted && targetEl) {
          const doneToolName = normalizeToolName(prevCompleted.toolName)
          const doneItems =
            doneToolName === 'source_patch'
              ? extractAllStreamingJsonStrings(prevCompleted.argumentsText, ['newText', 'text'])
              : extractAllStreamingJsonStrings(prevCompleted.argumentsText, ['markdown', 'replace', 'newText', 'text'])
          const doneText = doneItems.map((item) => item.value).join('\n\n')
          const doneSig = `${prevCallId}:done:${doneText.length}`
          if (doneText.trim() && doneSig !== lastRenderedSig.current) {
            lastRenderedSig.current = doneSig
            pacerRef.current?.push(prevCallId, doneText, true, (pacedText, pacedClosed) => {
              if (editor.isDestroyed || containerRef.current?.el !== targetEl) return
              const doneFrag = renderMarkdownPreviewFragment(editor, pacedText, pacedClosed)
              if (!doneFrag) return
              deltaAnimatorRef.current?.apply(doneFrag, prevCallId)
              targetEl.replaceChildren(doneFrag)
            })
          }
        } else {
          pacerRef.current?.flushNow()
          targetEl?.querySelectorAll('.ai-stream-caret').forEach((caret) => caret.remove())
        }
        if (!curState.completing) {
          try {
            editor.view.dispatch(
              editor.state.tr
                .setMeta('addToHistory', false)
                .setMeta(MARKDOWN_STREAM_PREVIEW_KEY, { ...curState, completing: true }),
            )
          } catch {

          }
        }
        if (completeTimerRef.current === null) {
          completeTimerRef.current = window.setTimeout(() => {
            completeTimerRef.current = null
            clearPreview()
          }, 8000)
        }
        return
      }
      clearPreview()
      return
    }

    if (completeTimerRef.current !== null) {
      window.clearTimeout(completeTimerRef.current)
      completeTimerRef.current = null
    }
    activeCallRef.current = activeStream.toolCallId
    renderedCallsRef.current.add(activeStream.toolCallId)
    while (renderedCallsRef.current.size > 64)
      renderedCallsRef.current.delete(renderedCallsRef.current.values().next().value!)
    if (activeStream.status === 'complete') completedCallRef.current = activeStream.toolCallId

    const toolName = normalizeToolName(activeStream.toolName)
    let previewText = ''
    let closed = true

    if (toolName === 'source_patch') {
      const items = extractAllStreamingJsonStrings(activeStream.argumentsText, ['newText', 'text'])
      if (items.length > 0) {
        previewText = items.map((item) => item.value).join('\n\n')
        closed = items[items.length - 1]!.closed
      }
    } else {
      const items = extractAllStreamingJsonStrings(activeStream.argumentsText, [
        'markdown',
        'replace',
        'newText',
        'text',
      ])
      if (items.length > 0) {
        previewText = items.map((item) => item.value).join('\n\n')
        closed = items[items.length - 1]!.closed
      }
    }

    if (!previewText.trim()) {
      publishSourcePreview(null)
      if (editor && !editor.isDestroyed) {
        const emptyTarget = resolveMarkdownStreamTarget(editor, toolName, activeStream.argumentsText)
        if (emptyTarget.replace) {
          try {
            armAiReview(editor.view, activeStream.toolCallId, true, emptyTarget.replaceRange, {
              runId: activeStream.runId,
              operationId: activeStream.toolCallId,
              summary: activeStream.toolName,
            })
          } catch {

          }
          if (emptyTarget.replaceRanges.length > 0) {
            const rangeSig = `${activeStream.toolCallId}:del:${emptyTarget.replaceRanges.map((r) => `${r.from}-${r.to}`).join(',')}`
            if (rangeSig !== lastRenderedSig.current) {
              lastRenderedSig.current = rangeSig
              try {
                editor.view.dispatch(
                  editor.state.tr.setMeta('addToHistory', false).setMeta(MARKDOWN_STREAM_PREVIEW_KEY, {
                    active: true,
                    callId: activeStream.toolCallId,
                    pos: emptyTarget.pos,
                    replaceRanges: emptyTarget.replaceRanges,
                    dom: null,
                    completing: activeStream.status === 'complete',
                  } satisfies MarkdownStreamPreviewState),
                )
              } catch {

              }
            }
          }
          return
        }
      }
      clearPreview()
      return
    }

    publishSourcePreview({
      callId: activeStream.toolCallId,
      text: previewText,
      closed,
    })

    if (!editor || editor.isDestroyed) return

    const target = resolveMarkdownStreamTarget(editor, toolName, activeStream.argumentsText)
    const pos = target.pos
    const rangesKey = target.replaceRanges.map((r) => `${r.from}-${r.to}`).join(',')
    const sig = `${activeStream.toolCallId}:${pos}:${target.replace ? 1 : 0}:${rangesKey}:${previewText.length}:${closed ? 1 : 0}`
    if (sig === lastRenderedSig.current) return

    const isNewContainer = containerRef.current?.callId !== activeStream.toolCallId
    try {
      armAiReview(editor.view, activeStream.toolCallId, target.replace, target.replaceRange, {
        runId: activeStream.runId,
        operationId: activeStream.toolCallId,
        summary: activeStream.toolName,
      })
    } catch {

    }
    if (isNewContainer) {
      emitAiChange({
        phase: 'stream-start',
        callId: activeStream.toolCallId,
        replace: target.replace,
      })
    }
    emitAiChange({
      phase: 'stream-progress',
      callId: activeStream.toolCallId,
      chars: previewText.length,
    })
    let el = isNewContainer ? undefined : containerRef.current?.el
    if (!el) {
      el = editor.view.dom.ownerDocument.createElement('div')
      el.className = 'ai-stream-draft-widget'
      el.contentEditable = 'false'
      el.setAttribute('aria-live', 'polite')
      containerRef.current = { callId: activeStream.toolCallId, el }
    }
    const widgetEl = el
    const callId = activeStream.toolCallId
    lastRenderedSig.current = sig

    pacerRef.current?.push(callId, previewText, closed, (pacedText, pacedClosed) => {
      if (editor.isDestroyed || containerRef.current?.el !== widgetEl) return
      const fragment = renderMarkdownPreviewFragment(editor, pacedText, pacedClosed)
      if (!fragment) return
      deltaAnimatorRef.current?.apply(fragment, callId)
      // A streaming update must not pull the reader back to an off-screen edit.
      widgetEl.replaceChildren(fragment)
    })

    const pluginState = MARKDOWN_STREAM_PREVIEW_KEY.getState(editor.state)
    const needsDispatch =
      isNewContainer ||
      !pluginState?.active ||
      pluginState.pos !== pos ||
      !sameReplaceRanges(pluginState.replaceRanges, target.replaceRanges) ||
      pluginState.dom !== widgetEl

    if (needsDispatch) {
      try {
        const tr = editor.state.tr
          .setMeta('addToHistory', false)
          .setMeta(MARKDOWN_STREAM_PREVIEW_KEY, {
            active: true,
            callId,
            pos,
            replaceRanges: target.replaceRanges,
            dom: widgetEl,
            completing: false,
          } satisfies MarkdownStreamPreviewState)
        editor.view.dispatch(tr)
      } catch {

      }
    }
  }, [editor, streams])
}
