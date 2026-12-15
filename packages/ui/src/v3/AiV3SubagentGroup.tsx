import React, { useLayoutEffect, useMemo, useRef, useState } from 'react'
import { useAgentClock } from './useAgentClock'
import { tV3Panel } from './i18n/strings-panel'
import type { Lang } from '@neuprose/i18n'
import { ActivityRing, PanelIcon } from './panel-icons'
import { AiV3SubagentCard } from './AiV3SubagentCard'
import { formatSubagentDuration, formatTokenCount } from './subagent-format'
import {
  subagentBucket,
  subagentDisplayName,
  summarizeSubagentGroup,
  type SubagentGroupSummary,
} from './subagent-group'
import type { SubagentTask } from './types'

export function subagentGroupTitle(summary: SubagentGroupSummary, subs: readonly SubagentTask[], lang: Lang = 'zh'): string {
  const { total, counts } = summary
  if (total === 1) {
    const key = counts.running ? 'subagentActive' : counts.starting ? 'subagentReady'
      : counts.failed ? 'toolErrorBadge' : counts.stopped ? 'subagentStopped' : 'subagentDone'
    return `${subagentDisplayName(subs[0]!)} · ${tV3Panel(lang, key)}`
  }
  return tV3Panel(lang, 'subagentProgress', { done: counts.completed, total })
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
  const [expanded, setExpanded] = useState<boolean>()
  const [openChild, setOpenChild] = useState<string | null>(null)
  const running = subagents.some(sub => {
    const state = subagentBucket(sub)
    return state === 'running' || state === 'starting'
  })
  const nowMs = useAgentClock(running)
  const summary = useMemo(() => summarizeSubagentGroup(subagents, nowMs, lang), [subagents, nowMs, lang])
  const open = expanded ?? (running && subagents.length > 1)
  const title = subagentGroupTitle(summary, subagents, lang)
  const { failed, stopped } = summary.counts
  const stoppedText = stopped && summary.total > 1 ? `${tV3Panel(lang, 'subagentStopped')} ${stopped}` : ''
  const progress = stoppedText ? `${title} · ${stoppedText}` : title
  const accessible = failed && summary.total > 1 ? `${progress} · ${tV3Panel(lang, 'toolErrorBadge')} ${failed}` : progress
  const listRef = useRef<HTMLDivElement>(null)
  useLayoutEffect(() => {
    const list = listRef.current
    if (!list || !failed || openChild || list.scrollTop || list.contains(document.activeElement)) return
    const error = list.querySelector('.status-failed, .status-interrupted')
    if (error) list.scrollTop += Math.max(0, error.getBoundingClientRect().bottom - list.getBoundingClientRect().bottom)
  }, [failed, open, openChild])
  const tokens = formatTokenCount(summary.totalTokens)
  const span = summary.spanMs !== undefined ? formatSubagentDuration(summary.spanMs) : undefined
  const listId = `${groupId}-subagents`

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
        aria-label={span ? `${accessible} · ${tV3Panel(lang, 'subagentRunTime', { time: span })}` : accessible}
        onClick={() => setExpanded(!open)}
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
          <span className="asp-agent-group-title">{progress}</span>
          {!open && running && summary.latest && (
            <span className="asp-agent-group-live">
              {summary.latest.name} · {summary.latest.label}
            </span>
          )}
        </span>
        {summary.counts.failed > 0 && (
          <span className="ai-v3-tool-error-capsule">
            <span className="ai-v3-tool-error-dot" aria-hidden="true" />
            <span>{tV3Panel(lang, 'toolErrorBadge')} {summary.counts.failed}</span>
          </span>
        )}
        <span className="asp-metrics">
          {tokens && <span>{tokens}</span>}
          {span && <span>{span}</span>}
        </span>
      </button>
      <span className="asp-sr-live" role="status" aria-live="polite">
        {running && !failed ? '' : accessible}
      </span>
      {open && (
        <div ref={listRef} className="asp-agent-list" id={listId} role="list" data-testid="turn-inline-subagents">
          {subagents.map((sub) => (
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
              onToggleExpanded={() => {
                setExpanded(true)
                setOpenChild(cur => cur === sub.id ? null : sub.id)
              }}
            />
          ))}
        </div>
      )}
    </div>
  )
}
