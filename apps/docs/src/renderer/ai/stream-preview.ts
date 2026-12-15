import type { Editor } from '@tiptap/core'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { useEffect } from 'react'
import { extractStreamingJsonInt, type AgentToolArgumentProjection } from '@neuprose/ui'
import { AI_REVIEW_KEY, createAiReviewPlugin } from '@neuprose/ui/ai-review'
import { blockRangePositions } from './protocol'
import { installWordInk } from './word-ink'

type Range = { from: number; to: number }
const key = new PluginKey<Range | null>('docsAiStreamPreview')

// Only mark the existing range. The editor paints the actual text once, on
// commit. Tool arguments must never become a second document in the sidebar.
function replacement(editor: Editor, streams: readonly AgentToolArgumentProjection[]): Range | null {
  for (let i = streams.length - 1; i >= 0; i--) {
    const stream = streams[i]!
    if (stream.status !== 'streaming') continue
    const name = stream.toolName?.toLowerCase().split(':').pop()
    if (name === 'replace_selection') {
      const { from, to } = editor.state.selection
      return from < to ? { from, to } : null
    }
    if (name !== 'replace_blocks') continue
    const partialJson = stream.argumentsText
    const doc = editor.state.doc
    const startBlock = extractStreamingJsonInt(partialJson, ['startBlockIndex', 'startBlock', 'startIndex'])
    const endBlock = extractStreamingJsonInt(partialJson, ['endBlockIndex', 'endBlock', 'endIndex'])
    const rawStart = startBlock ?? endBlock
    const rawEnd = endBlock ?? startBlock
    if (rawStart !== undefined && rawEnd !== undefined && doc.childCount > 0) {
      const s = Math.max(0, Math.min(doc.childCount - 1, Math.min(rawStart, rawEnd)))
      const e = Math.max(0, Math.min(doc.childCount - 1, Math.max(rawStart, rawEnd)))
      return blockRangePositions(editor, s, e)
    }
  }
  return null
}

function createRangePlugin() {
  return new Plugin<Range | null>({
    key,
    state: {
      init: () => null,
      apply: (tr, previous) => {
        if (tr.docChanged) return null
        const next = tr.getMeta(key)
        return next === undefined ? previous : next
      },
    },
    props: {
      decorations(state) {
        const range = key.getState(state)
        if (!range || range.from >= range.to) return DecorationSet.empty
        const { doc } = state
        const { from, to } = range
        const start = doc.resolve(from)
        if (start.parent.isTextblock && start.sameParent(doc.resolve(to)))
          return DecorationSet.create(doc, [Decoration.inline(from, to, { class: 'ai-stream-replacing-inline' })])
        const blocks: Decoration[] = []
        doc.nodesBetween(from, to, (node, pos) => {
          blocks.push(Decoration.node(pos, pos + node.nodeSize, { class: 'ai-stream-replacing-block' }))
          return false
        })
        return DecorationSet.create(doc, blocks)
      },
    },
  })
}

export function useDocsStreamPreview(
  editor: Editor | null | undefined,
  streams: readonly AgentToolArgumentProjection[],
): void {
  useEffect(() => {
    if (!editor || editor.isDestroyed) return
    editor.registerPlugin(createRangePlugin())
    editor.registerPlugin(createAiReviewPlugin())
    const stopInk = installWordInk(editor)
    return () => {
      stopInk?.()
      if (!editor.isDestroyed) {
        editor.unregisterPlugin(key)
        editor.unregisterPlugin(AI_REVIEW_KEY)
      }
    }
  }, [editor])

  useEffect(() => {
    if (!editor || editor.isDestroyed) return
    const previous = key.getState(editor.state)
    const next = replacement(editor, streams)
    if (previous?.from === next?.from && previous?.to === next?.to) return
    editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false).setMeta(key, next))
  }, [editor, streams])
}
