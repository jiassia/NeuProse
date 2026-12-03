import type { Editor } from '@tiptap/core'
import { DOMSerializer } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { useEffect, useRef } from 'react'
import {
  SmoothStreamPacer,
  StreamDeltaAnimator,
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
} from '@neuprose/ui/ai-review'
import { blockRangePositions, parseHtmlFragment, type NumIds } from './protocol'

const DOCS_STREAM_PREVIEW_KEY = new PluginKey<DocsStreamPreviewState>('docsAiStreamPreview')

interface DocsStreamPreviewState {
  active: boolean
  callId: string
  pos: number
  replaceFrom?: number | undefined
  replaceTo?: number | undefined
  dom: HTMLElement | null
  completing: boolean
}

interface DocsAnchorTarget {
  pos: number
  replaceFrom?: number
  replaceTo?: number
}

const EMPTY_STATE: DocsStreamPreviewState = {
  active: false,
  callId: '',
  pos: 0,
  dom: null,
  completing: false,
}

const DOCS_STREAM_TOOL_NAMES = new Set([
  'insert_content',
  'replace_blocks',
  'replace_selection',
  'write_document',
])

function normalizeToolName(rawName: string | undefined): string {
  const lower = (rawName ?? '').toLowerCase()
  const idx = lower.lastIndexOf(':')
  return idx >= 0 ? lower.slice(idx + 1) : lower
}

function sanitizePartialHtml(raw: string): string {
  let text = raw
  text = text.replace(/^```(?:html)?\s*/i, '')
  const lastOpenFormula = text.lastIndexOf('<formula>')
  const lastCloseFormula = text.lastIndexOf('</formula>')
  if (lastOpenFormula > lastCloseFormula) {
    text = text.slice(0, lastOpenFormula)
  }
  const lastLt = text.lastIndexOf('<')
  const lastGt = text.lastIndexOf('>')
  if (lastLt > lastGt) {
    text = text.slice(0, lastLt)
  }
  return text
}

function resolveAnchorTarget(editor: Editor, toolName: string, partialJson: string): DocsAnchorTarget {
  const doc = editor.state.doc
  const docSize = doc.content.size
  if (toolName === 'replace_selection') {
    const { from, to } = editor.state.selection
    const safeTo = Math.min(docSize, to)
    return from < safeTo
      ? { pos: safeTo, replaceFrom: Math.max(0, from), replaceTo: safeTo }
      : { pos: safeTo }
  }
  if (toolName === 'replace_blocks') {
    const startBlock = extractStreamingJsonInt(partialJson, ['startBlockIndex', 'startBlock', 'startIndex'])
    const endBlock = extractStreamingJsonInt(partialJson, ['endBlockIndex', 'endBlock', 'endIndex'])
    const rawStart = startBlock ?? endBlock
    const rawEnd = endBlock ?? startBlock
    if (rawStart !== undefined && rawEnd !== undefined && doc.childCount > 0) {
      const s = Math.max(0, Math.min(doc.childCount - 1, Math.min(rawStart, rawEnd)))
      const e = Math.max(0, Math.min(doc.childCount - 1, Math.max(rawStart, rawEnd)))
      const range = blockRangePositions(editor, s, e)
      return {
        pos: Math.min(docSize, range.to),
        replaceFrom: Math.max(0, range.from),
        replaceTo: Math.min(docSize, range.to),
      }
    }
    return { pos: docSize }
  }
  const afterIdx = extractStreamingJsonInt(partialJson, [
    'afterBlockIndex',
    'afterIndex',
    'afterBlock',
    'position',
  ])
  if (afterIdx !== undefined) {
    if (afterIdx < 0 || doc.childCount === 0) return { pos: 0 }
    const clamped = Math.min(afterIdx, doc.childCount - 1)
    return { pos: Math.min(docSize, blockRangePositions(editor, clamped, clamped).to) }
  }
  const posStr = extractStreamingJsonString(partialJson, ['position'])
  if (posStr?.value === 'start') return { pos: 0 }

  if (doc.childCount === 0 || (doc.childCount === 1 && doc.firstChild?.textContent === '')) {
    return { pos: 0 }
  }
  const cursorPos = editor.state.selection.from
  let cursorBlockTo = docSize
  doc.forEach((node, offset) => {
    if (cursorPos >= offset && cursorPos <= offset + node.nodeSize) {
      cursorBlockTo = Math.min(docSize, offset + node.nodeSize)
    }
  })
  return { pos: cursorBlockTo }
}

function renderPreviewFragment(
  editor: Editor,
  rawHtml: string,
  numIds: NumIds,
  closed: boolean,
): DocumentFragment | null {
  const safeHtml = sanitizePartialHtml(rawHtml)
  if (!safeHtml.trim()) return null

  const serializer = DOMSerializer.fromSchema(editor.schema)
  const out = document.createDocumentFragment()
  let rendered = false

  const tryParse = (htmlSource: string): boolean => {
    const nodes = parseHtmlFragment(htmlSource, numIds)
    if (!nodes.length) return false
    const inner = document.createDocumentFragment()
    for (const pmJson of nodes) {
      try {
        const pmNode = editor.schema.nodeFromJSON(pmJson)
        inner.appendChild(serializer.serializeNode(pmNode))
      } catch {

      }
    }
    if (inner.childNodes.length === 0) return false
    out.appendChild(inner)
    return true
  }

  try {
    rendered = tryParse(safeHtml)
  } catch {
    try {
      const strippedFormula = safeHtml.replace(/<formula>[\s\S]*?<\/formula>/g, '<p><em>[公式]</em></p>')
      rendered = tryParse(strippedFormula)
    } catch {
      rendered = false
    }
  }

  if (!rendered) {
    const fallbackText = safeHtml.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim()
    if (!fallbackText) return null
    const p = document.createElement('p')
    p.textContent = fallbackText
    out.appendChild(p)
  }

  highlightTextRuns(out)

  if (!closed) {
    const caret = document.createElement('span')
    caret.className = 'ai-stream-caret'
    caret.setAttribute('aria-hidden', 'true')
    const target = out.lastElementChild ?? out
    target.appendChild(caret)
  }

  return out
}

function createDocsStreamPreviewPlugin(): Plugin<DocsStreamPreviewState> {
  return new Plugin<DocsStreamPreviewState>({
    key: DOCS_STREAM_PREVIEW_KEY,
    state: {
      init: () => EMPTY_STATE,
      apply: (tr, prev) => {
        const meta = tr.getMeta(DOCS_STREAM_PREVIEW_KEY) as DocsStreamPreviewState | undefined
        if (meta) return meta
        if (!prev.active) return prev

        if (tr.docChanged) return EMPTY_STATE
        const mappedPos = Math.max(0, Math.min(tr.doc.content.size, tr.mapping.map(prev.pos)))
        return mappedPos === prev.pos ? prev : { ...prev, pos: mappedPos }
      },
    },
    props: {
      decorations: (state) => {
        const preview = DOCS_STREAM_PREVIEW_KEY.getState(state)
        if (!preview?.active || !preview.dom) return DecorationSet.empty
        const docSize = state.doc.content.size
        const safePos = Math.max(0, Math.min(docSize, preview.pos))
        const dom = preview.dom
        const decos: Decoration[] = [
          Decoration.widget(safePos, () => dom, {
            side: 1,

            key: `docs-stream-${preview.callId}`,
          }),
        ]
        if (
          preview.replaceFrom !== undefined &&
          preview.replaceTo !== undefined &&
          preview.replaceFrom < preview.replaceTo
        ) {
          const safeFrom = Math.max(0, Math.min(docSize, preview.replaceFrom))
          const safeTo = Math.max(safeFrom, Math.min(docSize, preview.replaceTo))
          if (safeFrom < safeTo) {
            const $from = state.doc.resolve(safeFrom)
            const $to = state.doc.resolve(safeTo)
            if ($from.sameParent($to) && $from.parent.isTextblock) {
              decos.push(Decoration.inline(safeFrom, safeTo, { class: 'ai-stream-replacing-inline' }))
            } else {
              state.doc.forEach((node, offset) => {
                const nodeEnd = offset + node.nodeSize
                if (nodeEnd > safeFrom && offset < safeTo) {
                  decos.push(Decoration.node(offset, nodeEnd, { class: 'ai-stream-replacing-block' }))
                }
              })
            }
          }
        }
        return DecorationSet.create(state.doc, decos)
      },
    },
  })
}

export function useDocsStreamPreview(
  editor: Editor | null | undefined,
  streams: readonly AgentToolArgumentProjection[],
  numIds: NumIds,
): void {
  const numIdsRef = useRef(numIds)
  numIdsRef.current = numIds
  const lastScrollAt = useRef(0)
  const lastRenderedSig = useRef('')
  const containerRef = useRef<{ callId: string; el: HTMLDivElement } | null>(null)
  const activeCallRef = useRef<string | null>(null)
  const completeTimerRef = useRef<number | null>(null)
  const completedCallRef = useRef<string | null>(null)
  const renderedCallsRef = useRef(new Set<string>())
  const deltaAnimatorRef = useRef<StreamDeltaAnimator | null>(null)
  if (!deltaAnimatorRef.current) deltaAnimatorRef.current = new StreamDeltaAnimator()
  const pacerRef = useRef<SmoothStreamPacer | null>(null)
  if (!pacerRef.current) pacerRef.current = new SmoothStreamPacer({ mode: 'html' })

  useEffect(() => {
    if (!editor || editor.isDestroyed) return
    const plugin = createDocsStreamPreviewPlugin()
    editor.registerPlugin(plugin)
    editor.registerPlugin(createAiReviewPlugin())
    const unsubscribeHighlight = subscribeAiReviewHighlightEnabled((enabled) => {
      const liveEl = containerRef.current?.el
      if (!liveEl) return
      if (enabled) highlightTextRuns(liveEl)
      else clearHighlightTextRuns(liveEl)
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
          editor.unregisterPlugin(DOCS_STREAM_PREVIEW_KEY)
          editor.unregisterPlugin(AI_REVIEW_KEY)
        }
      } catch {

      }
    }
  }, [editor])

  useEffect(() => {
    if (!editor || editor.isDestroyed) return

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

      try {
        if (editor.view) disarmAiReview(editor.view)
      } catch {

      }
      if (lastRenderedSig.current === '') return
      lastRenderedSig.current = ''
      try {
        if (editor.view && DOCS_STREAM_PREVIEW_KEY.getState(editor.state)?.active) {
          editor.view.dispatch(
            editor.state.tr.setMeta('addToHistory', false).setMeta(DOCS_STREAM_PREVIEW_KEY, EMPTY_STATE),
          )
        }
      } catch {

      }
    }

    let activeStream: AgentToolArgumentProjection | undefined
    for (let i = streams.length - 1; i >= 0; i -= 1) {
      const candidate = streams[i]!
      if (candidate.status !== 'streaming') continue
      if (DOCS_STREAM_TOOL_NAMES.has(normalizeToolName(candidate.toolName))) {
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
            DOCS_STREAM_TOOL_NAMES.has(normalizeToolName(s.toolName)),
        )
    }

    if (!activeStream) {

      const prevCallId = activeCallRef.current
      const curState = DOCS_STREAM_PREVIEW_KEY.getState(editor.state)
      const prevCompleted = prevCallId
        ? streams.find((s) => s.toolCallId === prevCallId && s.status === 'complete')
        : undefined
      if (prevCompleted) completedCallRef.current = prevCallId

      if (prevCallId && completedCallRef.current !== prevCallId) {
        clearPreview()
        return
      }
      if (prevCallId && curState?.active) {
        if (prevCompleted) {
          const doneExtracted = extractStreamingJsonString(prevCompleted.argumentsText, [
            'html',
            'content',
            'markdown',
            'text',
          ])
          if (doneExtracted?.value.trim()) {
            const doneTarget = resolveAnchorTarget(
              editor,
              normalizeToolName(prevCompleted.toolName),
              prevCompleted.argumentsText,
            )
            const doneSig = `${prevCallId}:${doneTarget.pos}:${doneTarget.replaceFrom ?? ''}:${doneTarget.replaceTo ?? ''}:${doneExtracted.value.length}:1`
            if (doneSig !== lastRenderedSig.current && containerRef.current?.el) {
              const targetEl = containerRef.current.el
              lastRenderedSig.current = doneSig
              pacerRef.current?.push(prevCallId, doneExtracted.value, true, (pacedHtml, pacedClosed) => {
                if (editor.isDestroyed || containerRef.current?.el !== targetEl) return
                const doneFrag = renderPreviewFragment(editor, pacedHtml, numIdsRef.current, pacedClosed)
                if (!doneFrag) return
                deltaAnimatorRef.current?.apply(doneFrag, prevCallId)
                targetEl.replaceChildren(doneFrag)
              })
            }
          }
        }
        if (!curState.completing) {
          try {
            editor.view.dispatch(
              editor.state.tr
                .setMeta('addToHistory', false)
                .setMeta(DOCS_STREAM_PREVIEW_KEY, { ...curState, completing: true }),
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
    const extracted = extractStreamingJsonString(activeStream.argumentsText, [
      'html',
      'content',
      'markdown',
      'text',
    ])
    if (!extracted || !extracted.value.trim()) {
      clearPreview()
      return
    }

    const target = resolveAnchorTarget(editor, toolName, activeStream.argumentsText)
    const pos = target.pos
    const sig = `${activeStream.toolCallId}:${pos}:${target.replaceFrom ?? ''}:${target.replaceTo ?? ''}:${extracted.value.length}:${extracted.closed ? 1 : 0}`
    if (sig === lastRenderedSig.current) return

    const isReplace = target.replaceFrom !== undefined
    const replaceRange =
      target.replaceFrom !== undefined && target.replaceTo !== undefined
        ? { from: target.replaceFrom, to: target.replaceTo }
        : undefined
    const isNewContainer = containerRef.current?.callId !== activeStream.toolCallId
    try {
      armAiReview(editor.view, activeStream.toolCallId, isReplace, replaceRange, {
        runId: activeStream.runId,
        operationId: activeStream.toolCallId,
        summary: activeStream.toolName,
      })
    } catch {

    }
    if (isNewContainer) {
      emitAiChange({ phase: 'stream-start', callId: activeStream.toolCallId, replace: isReplace })
    }
    emitAiChange({ phase: 'stream-progress', callId: activeStream.toolCallId, chars: extracted.value.length })
    let el = isNewContainer ? undefined : containerRef.current?.el
    if (!el) {
      el = document.createElement('div')
      el.className = 'ai-stream-draft-widget'
      el.contentEditable = 'false'
      el.setAttribute('aria-live', 'polite')
      containerRef.current = { callId: activeStream.toolCallId, el }
    }
    const widgetEl = el
    const callId = activeStream.toolCallId
    lastRenderedSig.current = sig

    pacerRef.current?.push(callId, extracted.value, extracted.closed, (pacedHtml, pacedClosed) => {
      if (editor.isDestroyed || containerRef.current?.el !== widgetEl) return
      const fragment = renderPreviewFragment(editor, pacedHtml, numIdsRef.current, pacedClosed)
      if (!fragment) return
      deltaAnimatorRef.current?.apply(fragment, callId)
      widgetEl.replaceChildren(fragment)

      const now = Date.now()
      if (now - lastScrollAt.current >= 160) {
        lastScrollAt.current = now
        const anchor = widgetEl.querySelector('.ai-stream-caret') ?? widgetEl.lastElementChild ?? widgetEl
        const rect = anchor.getBoundingClientRect?.()
        if (rect && (rect.bottom > window.innerHeight - 64 || rect.top < 72)) {
          const reduced = window.matchMedia?.('(prefers-reduced-motion: reduce)')?.matches
          anchor.scrollIntoView?.({ block: 'nearest', behavior: reduced ? 'auto' : 'smooth' })
        }
      }
    })

    const pluginState = DOCS_STREAM_PREVIEW_KEY.getState(editor.state)
    const needsDispatch =
      isNewContainer ||
      !pluginState?.active ||
      pluginState.pos !== pos ||
      pluginState.replaceFrom !== target.replaceFrom ||
      pluginState.replaceTo !== target.replaceTo ||
      pluginState.dom !== widgetEl

    if (needsDispatch) {
      try {
        const tr = editor.state.tr
          .setMeta('addToHistory', false)
          .setMeta(DOCS_STREAM_PREVIEW_KEY, {
            active: true,
            callId,
            pos,
            replaceFrom: target.replaceFrom,
            replaceTo: target.replaceTo,
            dom: widgetEl,
            completing: false,
          } satisfies DocsStreamPreviewState)
        editor.view.dispatch(tr)
      } catch {

      }
    }
  }, [editor, streams])
}
