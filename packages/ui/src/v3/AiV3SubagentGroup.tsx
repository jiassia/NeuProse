import React, { useEffect, useState } from 'react'
import type { Lang } from '@neuprose/i18n'
import { ActivityRing, PanelIcon } from './panel-icons'
import { AiV3SubagentCard } from './AiV3SubagentCard'
import { formatSubagentDuration, formatTokenCount } from './subagent-format'
import {
  sortSubagentsForDisplay,
  subagentDisplayName,
  summarizeSubagentGroup,
  type SubagentGroupSummary,
} from './subagent-group'
import type { SubagentTask } from './types'

export function subagentGroupTitle(summary: SubagentGroupSummary, subs: readonly SubagentTask[]): string {
  const { total, counts } = summary
  if (total === 1) {
    const name = subagentDisplayName(subs[0]!)
    const state =
      counts.running > 0
        ? '运行中'
        : counts.starting > 0
          ? '准备中'
          : counts.failed > 0
            ? '失败'
            : counts.stopped > 0
              ? '已停止'
              : '已完成'
    return `${name} · ${state}`
  }
  if (summary.state === 'running' && counts.running === 0) return `正在启动 ${total} 个子代理`
  if (summary.state === 'completed' && counts.completed === total) return `${total} 个子代理已完成`

  const parts = [
    counts.failed ? `${counts.failed} 失败` : '',
    counts.running ? `${counts.running} 运行中` : '',
    counts.starting ? `${counts.starting} 准备中` : '',
    counts.completed ? `${counts.completed} 完成` : '',
    counts.stopped ? `${counts.stopped} 已停止` : '',
  ].filter(Boolean)
  return [`${total} 个子代理`, ...parts].join(' · ')
}

export interface AiV3SubagentGroupProps {
  readonly groupId: string
  readonly subagents: readonly SubagentTask[]
  readonly lang?: Lang | undefined
  readonly expandedToolId: string | null
  readonly onToggleTool: (toolKey: string) => void
  readonly onCopy?: ((text: string) => void) | undefined
  readonly onStopSubtask?: ((subagent: SubagentTask) => Promise<void> | void) | undefined
  readonly onOpenTranscript?: ((subagent: SubagentTask) => void) | undefined
  readonly onOpenFile?: ((filePath: string) => void) | undefined
}

export function AiV3SubagentGroup({
  groupId,
  subagents,
  lang = 'zh',
  expandedToolId,
  onToggleTool,
  onCopy,
  onStopSubtask,
  onOpenTranscript,
  onOpenFile,
}: AiV3SubagentGroupProps): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const [openChild, setOpenChild] = useState<string | null>(null)
  const [nowMs, setNowMs] = useState(() => Date.now())
  const summary = summarizeSubagentGroup(subagents, nowMs)
  const running = summary.state === 'running'

  useEffect(() => {
    if (!running) return
    setNowMs(Date.now())
    const timer = window.setInterval(() => setNowMs(Date.now()), 1000)
    return () => window.clearInterval(timer)
  }, [running])

  const title = subagentGroupTitle(summary, subagents)
  const tokens = formatTokenCount(summary.totalTokens)
  const span = summary.spanMs !== undefined ? formatSubagentDuration(summary.spanMs) : undefined
  const listId = `${groupId}-subagents`
  const ordered = sortSubagentsForDisplay(subagents)

  return (
    <div
      className={`asp-agent-group state-${summary.state}`}
      data-testid={`subagent-group-${groupId}`}
      data-state={summary.state}
    >
      <button
        type="button"
        className="asp-agent-group-row"
        aria-expanded={open}
        aria-controls={listId}
        aria-label={`${title}${span ? `，用时 ${span}` : ''}`}
        onClick={() => setOpen((v) => !v)}
      >
        <span className="asp-lead-slot" aria-hidden="true">
          <span className={`asp-lead-glyph asp-status is-${summary.state}`}>
            {running ? (
              <ActivityRing size={14} />
            ) : summary.state === 'failed' ? (
              <PanelIcon name="exclaim-circle" size={15} />
            ) : summary.state === 'stopped' ? (
              <PanelIcon name="stop-circle" size={15} />
            ) : (
              <PanelIcon name="person-2" size={15} />
            )}
          </span>
          <span className={`asp-lead-chevron${open ? ' is-open' : ''}`}>
            <PanelIcon name="chevron-right" size={12} />
          </span>
        </span>
        <span className="asp-agent-group-text">
          <span className={`asp-agent-group-title${running ? ' asp-shimmer' : ''}`}>{title}</span>
          {running && summary.latest && (
            <span className="asp-agent-group-live">
              {summary.latest.name}：{summary.latest.label}
            </span>
          )}
        </span>
        {summary.counts.failed > 0 && (
          <span className="ai-v3-tool-error-capsule">
            <span className="ai-v3-tool-error-dot" aria-hidden="true" />
            <span>失败</span>
          </span>
        )}
        <span className="asp-metrics">
          {tokens && <span>{tokens}</span>}
          {span && <span>{span}</span>}
        </span>
      </button>
      <span className="asp-sr-live" role="status" aria-live="polite">
        {running ? '' : title}
      </span>
      {open && (
        <div className="asp-agent-list" id={listId} role="list" data-testid="turn-inline-subagents">
          {ordered.map((sub) => (
            <AiV3SubagentCard
              key={sub.id}
              subagent={sub}
              lang={lang}
              expandedToolId={expandedToolId}
              onToggleTool={onToggleTool}
              onCopy={onCopy}
              onStopSubtask={onStopSubtask}
              onOpenTranscript={onOpenTranscript}
              onOpenFile={onOpenFile}
              expanded={openChild === sub.id}
              onToggleExpanded={() => setOpenChild((cur) => (cur === sub.id ? null : sub.id))}
            />
          ))}
        </div>
      )}
    </div>
  )
}
