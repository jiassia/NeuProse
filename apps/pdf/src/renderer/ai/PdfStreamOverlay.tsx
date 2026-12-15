import React, { useEffect, useState } from 'react'
import {
  extractAllStreamingJsonStrings,
  extractStreamingJsonInt,
  type AgentToolArgumentProjection,
} from '@neuprose/ui'

let currentPdfPreview: PdfStreamPreviewState | null = null
const pdfStreamListeners = new Set<(state: PdfStreamPreviewState | null) => void>()

export function publishPdfStreams(streams: readonly AgentToolArgumentProjection[]): void {
  const next = extractPdfStreamPreview(streams)
  if (
    next?.callId === currentPdfPreview?.callId &&
    next?.text === currentPdfPreview?.text &&
    next?.pageNumber === currentPdfPreview?.pageNumber &&
    next?.operationLabel === currentPdfPreview?.operationLabel &&
    next?.closed === currentPdfPreview?.closed
  ) {
    return
  }
  currentPdfPreview = next
  for (const listener of pdfStreamListeners) listener(next)
}

export interface PdfStreamPreviewState {
  readonly callId: string
  readonly toolName: string
  readonly pageNumber?: number
  readonly operationLabel: string
  readonly text: string
  readonly closed: boolean
}

const PDF_STREAM_TOOLS = new Set(['pdf_apply_ops', 'pdf_add_note'])

function normalizeToolName(raw: string | undefined): string {
  const lower = (raw ?? '').toLowerCase()
  const idx = lower.lastIndexOf(':')
  return idx >= 0 ? lower.slice(idx + 1) : lower
}

export function extractPdfStreamPreview(
  streams: readonly AgentToolArgumentProjection[],
): PdfStreamPreviewState | null {
  let activeStream: AgentToolArgumentProjection | undefined
  for (let i = streams.length - 1; i >= 0; i -= 1) {
    const candidate = streams[i]!
    if (candidate.status !== 'streaming') continue
    if (PDF_STREAM_TOOLS.has(normalizeToolName(candidate.toolName))) {
      activeStream = candidate
      break
    }
  }
  if (!activeStream) return null

  const toolName = normalizeToolName(activeStream.toolName)
  const raw = activeStream.argumentsText
  const pageIndex = extractStreamingJsonInt(raw, ['pageIndex'])
  const opItems = extractAllStreamingJsonStrings(raw, ['contents', 'text', 'newText', 'op'])
  const textEntries = opItems.filter((item) => item.key !== 'op' && item.value.trim().length > 0)
  if (textEntries.length === 0) return null

  const latest = textEntries[textEntries.length - 1]!
  const lastOp = [...opItems].reverse().find((item) => item.key === 'op')?.value
  const operationLabel =
    toolName === 'pdf_add_note'
      ? '正在添加批注'
      : lastOp === 'editText' || lastOp === 'editBlock'
        ? '正在修订文本'
        : lastOp === 'insertText'
          ? '正在插入文本'
          : '正在生成 PDF 修改'

  return {
    callId: activeStream.toolCallId,
    toolName,
    ...(pageIndex !== undefined ? { pageNumber: pageIndex + 1 } : {}),
    operationLabel,
    text: textEntries.map((item) => item.value).join('\n'),
    closed: latest.closed,
  }
}

export function PdfStreamOverlay(): React.JSX.Element | null {
  const [preview, setPreview] = useState<PdfStreamPreviewState | null>(currentPdfPreview)
  useEffect(() => {
    pdfStreamListeners.add(setPreview)
    setPreview(currentPdfPreview)
    return () => {
      pdfStreamListeners.delete(setPreview)
    }
  }, [])
  if (!preview) return null

  return (
    <aside className="pdf-stream-hud" role="status" aria-live="polite">
      <div className="pdf-stream-hud-header">
        <span className="pdf-stream-dot" aria-hidden="true" />
        <span className="pdf-stream-title">{preview.operationLabel}</span>
        {preview.pageNumber !== undefined && (
          <span className="pdf-stream-page">第 {preview.pageNumber} 页</span>
        )}
      </div>
      <div className="pdf-stream-body" aria-live="off">
        {preview.text}
        {!preview.closed && <span className="pdf-stream-caret" aria-hidden="true" />}
      </div>
    </aside>
  )
}
