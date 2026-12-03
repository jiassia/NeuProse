import React, { useEffect, useRef, useState } from 'react'
import type { Lang } from '@neuprose/i18n'
import { ActivityRing, PanelIcon } from './panel-icons'
import { AiV3ToolCallRow, resolveToolPhase, StepGlyph } from './AiV3ToolCallRow'
import { formatToolDisplay, type ToolStepCategory } from './tool-summary'
import type { AiToolActivity } from './types'

export const LIVE_TITLE_MIN_MS = 150

export interface ProcessGroupSummary {
  readonly state: 'running' | 'done' | 'failed'
  readonly total: number
  readonly failed: number
  readonly title: string
  readonly detail?: string | undefined
  readonly category: ToolStepCategory
}

export function summarizeProcessGroup(tools: readonly AiToolActivity[]): ProcessGroupSummary {
  const total = tools.length
  let failed = 0
  const categories = new Map<ToolStepCategory, number>()
  let active: AiToolActivity | undefined
  for (const tool of tools) {
    const phase = resolveToolPhase(tool)
    if (phase === 'failed') failed++
    if (phase === 'running' || phase === 'preparing') active = tool
    const category = formatToolDisplay({ name: tool.name }).category
    categories.set(category, (categories.get(category) ?? 0) + 1)
  }
  const dominant = [...categories.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 'system'
  if (active) {
    const phase = resolveToolPhase(active)
    const display = formatToolDisplay({
      name: active.name,
      running: true,
      arguments: active.arguments,
      argumentsStreaming: phase === 'preparing',
    })
    return {
      state: 'running',
      total,
      failed,
      title: active.label && !display.detail ? active.label : display.action,
      ...(display.detail ? { detail: display.detail } : {}),
      category: display.category,
    }
  }
  if (failed > 0)
    return { state: 'failed', total, failed, title: `${total} 个步骤 · ${failed} 个失败`, category: dominant }
  return { state: 'done', total, failed, title: `已完成 ${total} 个步骤`, category: dominant }
}

function useStableTitle(value: string, live: boolean): string {
  const [shown, setShown] = useState(value)
  const since = useRef(Date.now())
  useEffect(() => {
    if (value === shown) return
    const wait = live ? LIVE_TITLE_MIN_MS - (Date.now() - since.current) : 0
    const apply = () => {
      since.current = Date.now()
      setShown(value)
    }
    if (wait <= 0) {
      apply()
      return
    }
    const timer = window.setTimeout(apply, wait)
    return () => window.clearTimeout(timer)
  }, [value, shown, live])
  return live || value === shown ? shown : value
}

export interface AiV3ProcessGroupProps {
  readonly groupKey: string
  readonly tools: readonly AiToolActivity[]
  readonly expandedToolId: string | null
  readonly onToggleTool: (toolKey: string) => void
  readonly onCopy: (text: string) => void
  readonly onOpenFile?: ((filePath: string) => void) | undefined
  readonly lang?: Lang | undefined
}

export function AiV3ProcessGroup({
  groupKey,
  tools,
  expandedToolId,
  onToggleTool,
  onCopy,
  onOpenFile,
  lang = 'zh',
}: AiV3ProcessGroupProps): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const summary = summarizeProcessGroup(tools)
  const liveText = summary.detail ? `${summary.title} · ${summary.detail}` : summary.title
  const stable = useStableTitle(liveText, summary.state === 'running')
  const [titleText, detailText] = (() => {
    const at = stable.indexOf(' · ')
    return summary.state === 'running' && at > 0 ? [stable.slice(0, at), stable.slice(at + 3)] : [stable, '']
  })()
  const bodyId = `${groupKey}-steps`

  return (
    <div className={`ai-work-group asp-process state-${summary.state}`} data-state={summary.state}>
      <button
        type="button"
        className={`ai-work-group-summary asp-process-row${summary.state === 'running' ? ' running' : ''}${summary.state === 'failed' ? ' has-error' : ''}`}
        aria-expanded={open}
        aria-controls={bodyId}
        onClick={() => setOpen((v) => !v)}
      >
        <span className="asp-lead-slot" aria-hidden="true">
          <span className="asp-lead-glyph">
            {summary.state === 'running' ? (
              <ActivityRing size={14} />
            ) : summary.state === 'failed' ? (
              <PanelIcon name="exclaim-circle" size={15} />
            ) : (
              <StepGlyph phase="done" category={summary.category} />
            )}
          </span>
          <span className={`asp-lead-chevron${open ? ' is-open' : ''}`}>
            <PanelIcon name="chevron-right" size={12} />
          </span>
        </span>
        <span className={`asp-process-title${summary.state === 'running' ? ' asp-shimmer' : ''}`}>
          <span className="ai-work-group-label">{titleText}</span>
          {detailText && <span className="asp-process-detail"> · {detailText}</span>}
        </span>
        {summary.state === 'running' && summary.total > 1 && (
          <span className="asp-process-count">{summary.total} 步</span>
        )}
      </button>
      <span className="asp-sr-live" role="status" aria-live="polite">
        {summary.state === 'running' ? '' : summary.title}
      </span>
      {open && (
        <div className="ai-work-group-body asp-process-body" id={bodyId}>
          {tools.map((tool, idx) => {
            const toolKey = `${groupKey}-tool-${tool.id ?? idx}`
            return (
              <AiV3ToolCallRow
                key={toolKey}
                rowKey={toolKey}
                tool={tool}
                expandedToolId={expandedToolId}
                onToggleTool={onToggleTool}
                onCopy={onCopy}
                onOpenFile={onOpenFile}
                lang={lang}
              />
            )
          })}
        </div>
      )}
    </div>
  )
}
